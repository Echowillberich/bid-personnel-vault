import io
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import cv2
import fitz  # PyMuPDF
import numpy as np
from PIL import Image

from .ocr_extractor import (
    SUPPORTED_EXTS,
    _pil_to_bgr,
    _resize_for_ocr,
    clean_extracted_text,
    detect_red_seal_score,
    get_ocr_engine,
)

HEADER_KEYWORDS = ["参保单位名称", "参保单位:", "参保单位：", "单位名称:", "单位名称：", "缴费单位", "单位社保编号", "单位编号"]
SEAL_KEYWORDS = ["专用章", "电子印章", "社保局", "社会保险基金", "签章", "盖章有效"]


def _render_pdf_page_bgr(doc: Any, page_idx: int, dpi: int = 180) -> Tuple[np.ndarray, float]:
    page = doc[page_idx]
    scale = dpi / 72.0
    pix = page.get_pixmap(dpi=dpi, alpha=False)
    pil_img = Image.open(io.BytesIO(pix.tobytes("png")))
    return _pil_to_bgr(pil_img), scale


def _index_social_security_file(file_path: Path, dpi: int = 180) -> Dict[str, Any]:
    """
    Indexes all pages of a multi-person social security PDF or image:
    stores text lines/boxes in pixel coordinates at `dpi`, plus whether each page has unit header & official seal.
    """
    ext = file_path.suffix.lower()
    pages_meta: List[Dict[str, Any]] = []

    if ext == ".pdf":
        doc = fitz.open(str(file_path))
        total_pages = len(doc)
        for idx in range(total_pages):
            bgr, scale = _render_pdf_page_bgr(doc, idx, dpi=dpi)
            page = doc[idx]
            raw_text = clean_extracted_text(page.get_text("text")).strip()
            line_boxes: List[Dict[str, Any]] = []

            if len(re.sub(r"\s+", "", raw_text)) >= 15:
                # Extract word/line level boxes scaled to rendered image pixels
                td = page.get_text("dict")
                for blk in td.get("blocks", []):
                    for ln in blk.get("lines", []):
                        spans_txt = clean_extracted_text("".join(sp.get("text", "") for sp in ln.get("spans", []))).strip()
                        if spans_txt:
                            bx = ln.get("bbox", [0, 0, 0, 0])
                            line_boxes.append(
                                {
                                    "text": spans_txt,
                                    "bbox": [
                                        int(bx[0] * scale),
                                        int(bx[1] * scale),
                                        int(bx[2] * scale),
                                        int(bx[3] * scale),
                                    ],
                                }
                            )
                page_text = raw_text
            else:
                engine = get_ocr_engine()
                texts = []
                if engine is not None:
                    resized, r_scale = _resize_for_ocr(bgr)
                    ocr_res, _ = engine(resized)
                    if ocr_res:
                        for box, txt, _ in ocr_res:
                            xs = [int(pt[0] / r_scale) for pt in box]
                            ys = [int(pt[1] / r_scale) for pt in box]
                            line_boxes.append(
                                {
                                    "text": txt,
                                    "bbox": [min(xs), min(ys), max(xs), max(ys)],
                                }
                            )
                            texts.append(txt)
                page_text = "\n".join(texts)

            seal_score = detect_red_seal_score(bgr)
            has_header = any(hk in page_text for hk in HEADER_KEYWORDS)
            has_seal = seal_score >= 0.42 or any(sk in page_text for sk in SEAL_KEYWORDS)

            pages_meta.append(
                {
                    "page_no": idx + 1,
                    "bgr": bgr,
                    "text": page_text,
                    "lines": line_boxes,
                    "has_header": has_header,
                    "has_seal": has_seal,
                    "seal_score": seal_score,
                }
            )
        doc.close()
    else:
        pil_img = Image.open(file_path)
        bgr = _pil_to_bgr(pil_img)
        engine = get_ocr_engine()
        line_boxes = []
        texts = []
        if engine is not None:
            resized, r_scale = _resize_for_ocr(bgr)
            ocr_res, _ = engine(resized)
            if ocr_res:
                for box, txt, _ in ocr_res:
                    xs = [int(pt[0] / r_scale) for pt in box]
                    ys = [int(pt[1] / r_scale) for pt in box]
                    line_boxes.append(
                        {
                            "text": txt,
                            "bbox": [min(xs), min(ys), max(xs), max(ys)],
                        }
                    )
                    texts.append(txt)
        page_text = "\n".join(texts)
        seal_score = detect_red_seal_score(bgr)
        pages_meta.append(
            {
                "page_no": 1,
                "bgr": bgr,
                "text": page_text,
                "lines": line_boxes,
                "has_header": any(hk in page_text for hk in HEADER_KEYWORDS),
                "has_seal": seal_score >= 0.42 or any(sk in page_text for sk in SEAL_KEYWORDS),
                "seal_score": seal_score,
            }
        )

    return {
        "file_path": file_path,
        "page_count": len(pages_meta),
        "pages": pages_meta,
    }


def _compute_full_row_bbox(
    hit_bbox: List[int], all_lines: List[Dict[str, Any]], img_w: int, img_h: int
) -> Tuple[int, int, int, int]:
    """
    Expands the hit name bounding box horizontally across all cells on the same horizontal row,
    adding comfortable padding so the red box frames the person's full row without covering text.
    """
    hx0, hy0, hx1, hy1 = hit_bbox
    h_height = max(14, hy1 - hy0)
    y_center = (hy0 + hy1) / 2.0

    row_x0, row_y0, row_x1, row_y1 = hx0, hy0, hx1, hy1
    for ln in all_lines:
        bx0, by0, bx1, by1 = ln["bbox"]
        c_y = (by0 + by1) / 2.0
        if abs(c_y - y_center) <= h_height * 0.72:
            row_x0 = min(row_x0, bx0)
            row_y0 = min(row_y0, by0)
            row_x1 = max(row_x1, bx1)
            row_y1 = max(row_y1, by1)

    pad_x = 12
    pad_y = 7
    x0 = max(6, row_x0 - pad_x)
    y0 = max(6, row_y0 - pad_y)
    x1 = min(img_w - 6, row_x1 + pad_x)
    y1 = min(img_h - 6, row_y1 + pad_y)
    return x0, y0, x1, y1


def match_and_box_social_security(
    social_folder: Path,
    target_persons: List[Dict[str, Any]],
    temp_output_dir: Path,
) -> Dict[str, Any]:
    """
    Temporary per-project social security processor (never writes to Master Library):
    1. Scans all PDFs/images in `social_folder`
    2. Finds each person's row (disambiguating duplicate names via ID number digits)
    3. Draws a crisp 3px red rectangle (#E53935) around the full row
    4. Cross-page protection: if roster spans multiple pages (header on P1, person on Pk, seal on Pn),
       bundles [P1_header, Pk_red_boxed, Pn_seal] in order to prevent bid disqualification.
    """
    temp_output_dir.mkdir(parents=True, exist_ok=True)
    files = sorted(
        [f for f in social_folder.rglob("*") if f.is_file() and f.suffix.lower() in SUPPORTED_EXTS]
    )

    indexed_files = [_index_social_security_file(f) for f in files]

    matched_results: List[Dict[str, Any]] = []
    unmatched_names: List[str] = []

    for person in target_persons:
        pid = person["id"]
        pname = person["name"].strip()
        id_num = (person.get("id_number") or "").strip().upper()
        id_tail = id_num[-4:] if len(id_num) >= 4 else ""
        id_head = id_num[:6] if len(id_num) >= 6 else ""

        found_file_meta: Optional[Dict[str, Any]] = None
        found_page_meta: Optional[Dict[str, Any]] = None
        found_row_bbox: Optional[Tuple[int, int, int, int]] = None

        for fmeta in indexed_files:
            for pmeta in fmeta["pages"]:
                # Search line boxes for person's name
                candidate_hits = [
                    ln for ln in pmeta["lines"] if pname in ln["text"].replace(" ", "")
                ]
                if not candidate_hits:
                    continue

                chosen_hit = candidate_hits[0]
                # Disambiguate if multiple hits or verify ID snippet on the same row
                if len(candidate_hits) > 1 and (id_tail or id_head):
                    for ch in candidate_hits:
                        cy = (ch["bbox"][1] + ch["bbox"][3]) / 2.0
                        hh = max(14, ch["bbox"][3] - ch["bbox"][1])
                        row_txt = "".join(
                            l["text"]
                            for l in pmeta["lines"]
                            if abs(((l["bbox"][1] + l["bbox"][3]) / 2.0) - cy) <= hh * 0.75
                        )
                        if (id_tail and id_tail in row_txt) or (id_head and id_head in row_txt):
                            chosen_hit = ch
                            break

                bgr = pmeta["bgr"]
                img_h, img_w = bgr.shape[:2]
                found_row_bbox = _compute_full_row_bbox(
                    chosen_hit["bbox"], pmeta["lines"], img_w, img_h
                )
                found_file_meta = fmeta
                found_page_meta = pmeta
                break
            if found_page_meta:
                break

        if not found_file_meta or not found_page_meta or not found_row_bbox:
            unmatched_names.append(pname)
            matched_results.append(
                {
                    "person_id": pid,
                    "name": pname,
                    "matched": False,
                    "source_file": "",
                    "hit_page": 0,
                    "bundled_pages_desc": "未在社保文件夹中检索到该人员",
                    "output_images": [],
                }
            )
            continue

        total_p = found_file_meta["page_count"]
        hit_pno = found_page_meta["page_no"]
        pages_list = found_file_meta["pages"]

        # Draw red rectangle on cloned copy of hit page (BGR for #E53935 is (53, 57, 229))
        boxed_bgr = found_page_meta["bgr"].copy()
        x0, y0, x1, y1 = found_row_bbox
        cv2.rectangle(boxed_bgr, (x0, y0), (x1, y1), (53, 57, 229), thickness=3)

        # Determine cross-page header & seal bundle
        bundle_seq: List[Tuple[str, int, np.ndarray]] = []
        if hit_pno > 1 and not found_page_meta["has_header"] and pages_list[0]["has_header"]:
            bundle_seq.append(("首页单位表头", 1, pages_list[0]["bgr"]))

        bundle_seq.append(("本人红框标注页", hit_pno, boxed_bgr))

        if (
            hit_pno < total_p
            and not found_page_meta["has_seal"]
            and pages_list[-1]["has_seal"]
        ):
            bundle_seq.append(("尾页公章页", total_p, pages_list[-1]["bgr"]))

        saved_paths: List[str] = []
        desc_parts: List[str] = []
        for tag, pno, img_arr in bundle_seq:
            out_name = f"社保_{pid}_{pname}_P{pno}_{tag}.png"
            out_path = temp_output_dir / out_name
            rgb_arr = cv2.cvtColor(img_arr, cv2.COLOR_BGR2RGB)
            Image.fromarray(rgb_arr).save(out_path, format="PNG", optimize=True)
            saved_paths.append(str(out_path))
            desc_parts.append(f"第{pno}页({tag})")

        matched_results.append(
            {
                "person_id": pid,
                "name": pname,
                "matched": True,
                "source_file": found_file_meta["file_path"].name,
                "hit_page": hit_pno,
                "total_pages": total_p,
                "cross_page_bundled": len(bundle_seq) > 1,
                "bundled_pages_desc": " + ".join(desc_parts),
                "output_images": saved_paths,
            }
        )

    return {
        "scanned_files_count": len(files),
        "matched_count": sum(1 for r in matched_results if r["matched"]),
        "unmatched_names": unmatched_names,
        "results": matched_results,
    }

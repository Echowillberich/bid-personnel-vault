import copy
import io
import re
from datetime import date
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt
from PIL import Image

from .config import get_vault_root, load_boot_settings
from .verification_engine import calc_years_until, parse_iso_date

# Standard objective field keys supported in resume tables & summary tables
OBJECTIVE_FIELD_SYNONYMS: Dict[str, List[str]] = {
    "seq_no": ["序号", "编号"],
    "role_name": ["拟任职务", "拟任岗位", "本项目拟任职务", "拟派岗位", "项目职务", "担任职务", "岗位"],
    "name": ["姓名", "人员姓名", "员工姓名"],
    "gender": ["性别"],
    "age": ["年龄", "周岁"],
    "birth_date": ["出生年月", "出生日期"],
    "id_number": ["身份证号", "身份证号码", "公民身份号码"],
    "edu_level": ["学历", "最高学历", "文化程度"],
    "degree_name": ["学位", "最高学位"],
    "major_raw": ["专业", "所学专业", "毕业专业"],
    "school_name": ["毕业院校", "毕业学校"],
    "grad_date": ["毕业时间", "毕业日期", "毕业年月"],
    "work_years": ["工作年限", "参加工作年限", "从业年限", "毕业年限", "总工作年限"],
    "cert_name": ["职称", "技术职称", "职称/资格", "资格名称", "证书名称", "执业或职业资格", "执业资格"],
    "cert_level": ["级别", "证书级别", "职称等级", "等级"],
    "cert_no": ["证号", "证书编号", "资格证号", "执业证号", "注册编号"],
    "cert_major": ["注册专业", "证书专业", "评审专业"],
    "employer_name": ["工作单位", "现工作单位", "签约单位", "所属单位"],
    "region_name": ["参保地", "所属地区", "常驻地", "分公司"],
}

LEAVE_BLANK_KEYWORDS = [
    "主要工作经历",
    "工作履历",
    "工作简历",
    "个人履历",
    "近年完成的类似项目",
    "类似项目业绩",
    "主要业绩",
    "项目经验",
    "项目经历",
]

ATTACHMENT_HEADING_PATTERNS: List[Tuple[str, List[str]]] = [
    ("ID_CARD", ["身份证", "身份证明"]),
    ("DIPLOMA", ["毕业证", "学历证", "学历学位", "学信网"]),
    ("DEGREE", ["学位证"]),
    ("CONTRACT", ["劳动合同", "聘用合同"]),
    ("SOCIAL_SECURITY", ["社保", "社会保险", "参保证明", "缴费证明"]),
    ("CERT", ["职称", "资格证", "执业证", "注册证", "技能证", "证书"]),
]


def _clean_label(txt: str) -> str:
    return re.sub(r"[\s:：*（）()\r\n\t]+", "", txt)


def _match_field_key(raw_label: str) -> Optional[str]:
    cleaned = _clean_label(raw_label)
    if not cleaned:
        return None
    if any(k in cleaned for k in LEAVE_BLANK_KEYWORDS):
        return "__LEAVE_BLANK__"
    # Exact match priority
    for fkey, syns in OBJECTIVE_FIELD_SYNONYMS.items():
        for s in syns:
            if cleaned == _clean_label(s):
                return fkey
    # Substring match fallback
    for fkey, syns in OBJECTIVE_FIELD_SYNONYMS.items():
        for s in syns:
            sc = _clean_label(s)
            if len(sc) >= 2 and sc in cleaned and len(cleaned) <= len(sc) + 5:
                return fkey
    return None


def _classify_attachment_heading(heading_text: str) -> Optional[str]:
    cleaned = heading_text.strip()
    for doc_key, kw_list in ATTACHMENT_HEADING_PATTERNS:
        if any(kw in cleaned for kw in kw_list):
            return doc_key
    return None


def analyze_word_template(docx_path: Path) -> Dict[str, Any]:
    """
    Parses an uploaded tender Word template (.docx):
    1. Identifies optional Summary Roster Table (拟投入人员汇总表)
    2. Identifies Single-Person Resume Table (人员简历表) & maps objective cells while marking experience areas blank
    3. Identifies numbered attachment subheadings (e.g., 1.1.1 身份证, 1.1.2 毕业证, 1.1.3 社保证明)
    4. Returns the template-driven required_docs checklist!
    """
    doc = Document(str(docx_path))

    summary_table_cfg: Optional[Dict[str, Any]] = None
    resume_table_cfg: Optional[Dict[str, Any]] = None

    for t_idx, tbl in enumerate(doc.tables):
        if not tbl.rows:
            continue
        first_row_texts = [_clean_label(c.text) for c in tbl.rows[0].cells]
        header_hits = {}
        for c_idx, c_txt in enumerate(first_row_texts):
            fk = _match_field_key(c_txt)
            if fk and fk != "__LEAVE_BLANK__":
                header_hits[c_idx] = fk

        # Check if horizontal summary table (first row has >= 3 distinct objective headers like 序号/姓名/岗位/学历)
        distinct_header_keys = set(header_hits.values())
        if (
            summary_table_cfg is None
            and len(distinct_header_keys) >= 3
            and ("name" in distinct_header_keys or "role_name" in distinct_header_keys)
            and len(tbl.rows) <= 6
            and not any("工作经历" in _clean_label(r.cells[0].text) for r in tbl.rows)
        ):
            summary_table_cfg = {
                "table_index": t_idx,
                "columns": [
                    {
                        "col_index": ci,
                        "header_text": tbl.rows[0].cells[ci].text.strip(),
                        "field_key": header_hits.get(ci, ""),
                    }
                    for ci in range(len(tbl.rows[0].cells))
                ],
            }
            continue

        # Otherwise analyze as Label-Value Resume Grid Table
        cell_mappings: List[Dict[str, Any]] = []
        leave_blank_zones: List[str] = []
        seen_target_coords = set()

        for r_idx, row in enumerate(tbl.rows):
            cells = row.cells
            c_idx = 0
            while c_idx < len(cells):
                c_text = cells[c_idx].text.strip()
                fk = _match_field_key(c_text)
                if fk == "__LEAVE_BLANK__":
                    if c_text not in leave_blank_zones:
                        leave_blank_zones.append(c_text)
                    c_idx += 1
                    continue

                if fk:
                    # Find next distinct merged cell to the right
                    val_col = c_idx + 1
                    while val_col < len(cells) and cells[val_col]._tc is cells[c_idx]._tc:
                        val_col += 1
                    if val_col < len(cells):
                        val_txt = _clean_label(cells[val_col].text)
                        # Only bind if right cell isn't itself another distinct label
                        if not _match_field_key(val_txt) and (r_idx, val_col) not in seen_target_coords:
                            seen_target_coords.add((r_idx, val_col))
                            cell_mappings.append(
                                {
                                    "row": r_idx,
                                    "label_col": c_idx,
                                    "value_col": val_col,
                                    "label_text": c_text.replace("\n", ""),
                                    "field_key": fk,
                                }
                            )
                            c_idx = val_col + 1
                            continue
                c_idx += 1

        if cell_mappings and resume_table_cfg is None:
            resume_table_cfg = {
                "table_index": t_idx,
                "mappings": cell_mappings,
                "leave_blank_zones": leave_blank_zones or ["工作履历与项目业绩栏（保留空白供手写）"],
            }

    # Scan paragraphs for person section heading (e.g. 1.1 人员简历) and numbered attachment subheadings (1.1.1 身份证)
    heading_re = re.compile(r"^(\d+(?:\.\d+)+)\s*(.+)$")
    attachment_headings: List[Dict[str, Any]] = []
    person_heading_para: Optional[Dict[str, Any]] = None

    for p_idx, para in enumerate(doc.paragraphs):
        txt = para.text.strip()
        if not txt:
            continue
        m = heading_re.match(txt)
        if m:
            num_str, title_str = m.group(1), m.group(2).strip()
            doc_cat = _classify_attachment_heading(title_str)
            dots = num_str.count(".")
            if doc_cat:
                attachment_headings.append(
                    {
                        "paragraph_index": p_idx,
                        "number_prefix": num_str,
                        "title_text": title_str,
                        "full_text": txt,
                        "doc_category": doc_cat,
                    }
                )
            elif dots >= 1 and person_heading_para is None and any(
                k in title_str for k in ["简历", "人员", "岗位", "成员", "项目经理", "姓名"]
            ):
                person_heading_para = {
                    "paragraph_index": p_idx,
                    "number_prefix": num_str,
                    "title_text": title_str,
                    "full_text": txt,
                }
        else:
            # Also catch unnumbered explicit attachment lines like "附：身份证、毕业证" if no numbered headings exist
            doc_cat = _classify_attachment_heading(txt)
            if doc_cat and any(w in txt for w in ["附", "扫描件", "复印件", "证明"]):
                attachment_headings.append(
                    {
                        "paragraph_index": p_idx,
                        "number_prefix": "",
                        "title_text": txt,
                        "full_text": txt,
                        "doc_category": doc_cat,
                    }
                )

    # Derive template-driven required_docs
    derived_docs: List[str] = []
    for ah in attachment_headings:
        cat = ah["doc_category"]
        if cat not in derived_docs:
            derived_docs.append(cat)

    if not derived_docs:
        derived_docs = ["ID_CARD", "DIPLOMA"]

    return {
        "template_filename": docx_path.name,
        "has_summary_table": summary_table_cfg is not None,
        "summary_table": summary_table_cfg,
        "has_resume_table": resume_table_cfg is not None,
        "resume_table": resume_table_cfg,
        "person_heading": person_heading_para,
        "attachment_headings": attachment_headings,
        "derived_required_docs": derived_docs,
    }


def _increment_numbering(num_prefix: str, person_seq_1based: int, is_subheading: bool) -> str:
    """
    Rewrites multi-level section numbers for person `i` (1..N):
    - Person heading `1.1` -> person 2 becomes `1.2`, person 3 becomes `1.3`
    - Attachment subheading `1.1.1` -> person 2 becomes `1.2.1`, `1.1.2` -> `1.2.2`
    - Deeper prefix `4.3.1.2` (subheading) -> person 2 becomes `4.3.2.2`
    """
    if not num_prefix:
        return ""
    parts = num_prefix.split(".")
    if len(parts) < 2:
        return str(person_seq_1based)
    if is_subheading and len(parts) >= 3:
        base_person_idx = int(parts[-2]) if parts[-2].isdigit() else 1
        parts[-2] = str(base_person_idx + (person_seq_1based - 1))
    else:
        base_idx = int(parts[-1]) if parts[-1].isdigit() else 1
        parts[-1] = str(base_idx + (person_seq_1based - 1))
    return ".".join(parts)


def _format_person_field_value(
    field_key: str,
    person: Dict[str, Any],
    role_name: str,
    seq_no: int,
    benchmark_date_str: str,
) -> str:
    edus = person.get("educations", [])
    top_edu = edus[0] if edus else {}
    certs = [c for c in person.get("certificates", []) if c.get("is_current", True)]
    top_cert = certs[0] if certs else {}
    contracts = [c for c in person.get("contracts", []) if c.get("is_current", True)]
    top_contract = contracts[0] if contracts else {}

    if field_key == "seq_no":
        return str(seq_no)
    if field_key == "role_name":
        return role_name
    if field_key == "name":
        return person.get("name", "")
    if field_key == "gender":
        return person.get("gender", "")
    if field_key == "birth_date":
        return (person.get("birth_date") or "")[:7]
    if field_key == "age":
        b_dt = parse_iso_date(person.get("birth_date", ""))
        ref_dt = parse_iso_date(benchmark_date_str) or date.today()
        if b_dt:
            age = ref_dt.year - b_dt.year - ((ref_dt.month, ref_dt.day) < (b_dt.month, b_dt.day))
            return f"{age}"
        return ""
    if field_key == "id_number":
        return person.get("id_number", "")
    if field_key == "edu_level":
        return top_edu.get("edu_level") or person.get("highest_education", "")
    if field_key == "degree_name":
        return top_edu.get("degree_name", "")
    if field_key == "major_raw":
        return top_edu.get("major_raw", "")
    if field_key == "school_name":
        return top_edu.get("school_name", "")
    if field_key == "grad_date":
        return top_edu.get("grad_date", "")
    if field_key == "work_years":
        gd = person.get("earliest_grad_date") or top_edu.get("grad_date", "")
        if gd:
            yrs = calc_years_until(gd, benchmark_date_str)
            return f"{int(yrs)}年" if yrs >= 1 else f"{yrs:.1f}年"
        return ""
    if field_key == "cert_name":
        return top_cert.get("cert_name", "")
    if field_key == "cert_level":
        return top_cert.get("cert_level", "")
    if field_key == "cert_no":
        return top_cert.get("cert_no", "")
    if field_key == "cert_major":
        return top_cert.get("cert_major", "")
    if field_key == "employer_name":
        return top_contract.get("employer_name") or person.get("region_entity_name", "")
    if field_key == "region_name":
        return person.get("region_name", "")
    return ""


def _set_cell_text_preserve_style(cell: Any, text: str) -> None:
    if not cell.paragraphs:
        cell.text = text
        return
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for extra_run in p.runs[1:]:
            extra_run.text = ""
    else:
        run = p.add_run(text)
        run.font.size = Pt(10.5)


def _render_attachment_to_images(
    file_path: Path,
    selected_pages: Optional[List[int]] = None,
    dpi: int = 180,
) -> List[io.BytesIO]:
    """Converts a PDF (all pages or specific selected pages like [1,3,9]) or image into compressed PNG streams."""
    streams: List[io.BytesIO] = []
    if not file_path.exists():
        return streams

    ext = file_path.suffix.lower()
    if ext == ".pdf":
        doc = fitz.open(str(file_path))
        total = len(doc)
        if selected_pages:
            pages_to_get = [p for p in selected_pages if 1 <= p <= total]
            if not pages_to_get:
                pages_to_get = [1, total] if total > 1 else [1]
        else:
            pages_to_get = list(range(1, total + 1))

        for pno in pages_to_get:
            pix = doc[pno - 1].get_pixmap(dpi=dpi, alpha=False)
            pil_img = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
            if pil_img.width > 1650:
                ratio = 1650.0 / pil_img.width
                pil_img = pil_img.resize((1650, int(pil_img.height * ratio)), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            pil_img.save(buf, format="JPEG", quality=86, optimize=True)
            buf.seek(0)
            streams.append(buf)
        doc.close()
    else:
        pil_img = Image.open(file_path).convert("RGB")
        if pil_img.width > 1650:
            ratio = 1650.0 / pil_img.width
            pil_img = pil_img.resize((1650, int(pil_img.height * ratio)), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        pil_img.save(buf, format="JPEG", quality=88, optimize=True)
        buf.seek(0)
        streams.append(buf)
    return streams


def _collect_person_category_images(
    person: Dict[str, Any],
    doc_category: str,
    contract_pages_override: Optional[List[int]],
    social_security_images: List[str],
    dpi: int = 180,
) -> List[Tuple[io.BytesIO, float]]:
    """
    Returns list of (image_stream, width_cm) for a given attachment category.
    ID card sides use compact 9.2cm width so front & back fit cleanly on one page; full certs/contracts use 14.2cm.
    """
    vault_root = get_vault_root()
    active_atts = [a for a in person.get("attachments", []) if not a.get("is_archived")]
    out: List[Tuple[io.BytesIO, float]] = []

    if doc_category == "ID_CARD":
        id_atts = [a for a in active_atts if a["doc_type"] in {"ID_FRONT", "ID_BACK", "ID_CARD"}]
        # Sort front before back
        id_atts.sort(key=lambda a: 0 if a["doc_type"] == "ID_FRONT" else (1 if a["doc_type"] == "ID_BACK" else 2))
        for a in id_atts:
            width_cm = 9.5 if a["doc_type"] in {"ID_FRONT", "ID_BACK"} else 13.8
            for st in _render_attachment_to_images(vault_root / a["file_rel_path"], dpi=dpi):
                out.append((st, width_cm))

    elif doc_category in {"DIPLOMA", "DEGREE"}:
        target_types = {"DIPLOMA", "DEGREE", "CHSI"} if doc_category == "DIPLOMA" else {"DEGREE"}
        for a in active_atts:
            if a["doc_type"] in target_types:
                for st in _render_attachment_to_images(vault_root / a["file_rel_path"], dpi=dpi):
                    out.append((st, 14.2))

    elif doc_category == "CONTRACT":
        c_atts = [a for a in active_atts if a["doc_type"] == "CONTRACT"]
        pages = contract_pages_override
        if not pages:
            cur_contracts = [c for c in person.get("contracts", []) if c.get("is_current", True)]
            if cur_contracts:
                pages = cur_contracts[0].get("extract_pages") or [1, 3, 9]
            else:
                pages = load_boot_settings().get("default_contract_pages", [1, 3, 9])
        for a in c_atts[:1]:
            for st in _render_attachment_to_images(
                vault_root / a["file_rel_path"], selected_pages=pages, dpi=dpi
            ):
                out.append((st, 14.2))

    elif doc_category == "CERT":
        for a in active_atts:
            if a["doc_type"] == "CERT":
                for st in _render_attachment_to_images(vault_root / a["file_rel_path"], dpi=dpi):
                    out.append((st, 14.2))

    elif doc_category == "SOCIAL_SECURITY":
        for img_p in social_security_images:
            p_obj = Path(img_p)
            if p_obj.exists():
                for st in _render_attachment_to_images(p_obj, dpi=dpi):
                    out.append((st, 14.6))

    return out


def _insert_paragraph_after(paragraph: Any, text: str = "") -> Any:
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    from docx.text.paragraph import Paragraph

    para_obj = Paragraph(new_p, paragraph._parent)
    if text:
        para_obj.add_run(text)
    return para_obj


def export_project_word_documents(
    template_path: Path,
    template_cfg: Dict[str, Any],
    candidates_bundle: List[Dict[str, Any]],
    benchmark_date_str: str,
    output_dir: Path,
    export_separate: bool = True,
) -> Dict[str, Any]:
    """
    Generates:
    1. Combined multi-person bid Word document:
       - Fills optional Summary Roster Table
       - Clones Single-Person Resume Table + numbered attachment headings (1.1 -> 1.1.1.. -> 1.2 -> 1.2.1..)
       - Fills 100% verified objective fields, keeps Work Experience / Project History blank for user authoring
       - Inserts corresponding scanned images (including Contract p.1,3,9 & Red-Boxed Social Security) directly under each 1.i.x subheading
    2. Optional per-person standalone Word files.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    dpi = int(load_boot_settings().get("export_dpi", 180))

    doc = Document(str(template_path))

    # 1. Fill optional Summary Table
    sum_cfg = template_cfg.get("summary_table")
    if sum_cfg and sum_cfg.get("table_index") is not None and sum_cfg["table_index"] < len(doc.tables):
        stbl = doc.tables[sum_cfg["table_index"]]
        template_row_xml = copy.deepcopy(stbl.rows[-1]._tr) if len(stbl.rows) >= 2 else None
        # Remove sample blank rows beyond header row 0
        while len(stbl.rows) > 1:
            stbl._tbl.remove(stbl.rows[-1]._tr)

        for idx, item in enumerate(candidates_bundle, start=1):
            person = item["person"]
            role_name = item["role_name"]
            if template_row_xml is not None:
                new_tr = copy.deepcopy(template_row_xml)
                stbl._tbl.append(new_tr)
                row_cells = stbl.rows[-1].cells
            else:
                row_cells = stbl.add_row().cells

            for col_map in sum_cfg.get("columns", []):
                ci = col_map["col_index"]
                fk = col_map.get("field_key", "")
                if ci < len(row_cells) and fk:
                    val = _format_person_field_value(fk, person, role_name, idx, benchmark_date_str)
                    _set_cell_text_preserve_style(row_cells[ci], val)

    # 2. Capture prototype Single-Person Resume Table XML & Attachment Headings definition
    res_cfg = template_cfg.get("resume_table")
    prototype_tbl_xml = None
    if res_cfg and res_cfg.get("table_index") is not None and res_cfg["table_index"] < len(doc.tables):
        orig_res_tbl = doc.tables[res_cfg["table_index"]]
        prototype_tbl_xml = copy.deepcopy(orig_res_tbl._tbl)
        # Remove prototype table and trailing template subheadings from body so we can append N clean person blocks
        orig_res_tbl._tbl.getparent().remove(orig_res_tbl._tbl)

    person_heading_cfg = template_cfg.get("person_heading")
    att_headings_cfg: List[Dict[str, Any]] = template_cfg.get("attachment_headings", [])

    # Remove original sample heading paragraphs from template body to avoid duplicate empty prototype block
    remove_p_indices = set()
    if person_heading_cfg and "paragraph_index" in person_heading_cfg:
        remove_p_indices.add(person_heading_cfg["paragraph_index"])
    for ah in att_headings_cfg:
        if "paragraph_index" in ah:
            remove_p_indices.add(ah["paragraph_index"])
    for pidx in sorted(remove_p_indices, reverse=True):
        if pidx < len(doc.paragraphs):
            p_el = doc.paragraphs[pidx]._p
            p_el.getparent().remove(p_el)

    # 3. Append N person blocks into combined Word document
    from docx.table import Table

    for idx, item in enumerate(candidates_bundle, start=1):
        person = item["person"]
        role_name = item["role_name"]
        contract_pages = item.get("contract_pages_override")
        ss_images = item.get("social_security_images", [])

        if idx > 1:
            doc.add_page_break()

        # Person main heading (e.g. 1.1 -> 1.2)
        if person_heading_cfg:
            new_p_num = _increment_numbering(
                person_heading_cfg.get("number_prefix", "1.1"), idx, is_subheading=False
            )
            p_title = f"{new_p_num} {role_name} — {person['name']}简历及证明材料".strip()
        else:
            p_title = f"1.{idx} {role_name} — {person['name']}简历及证明材料"

        h_para = doc.add_paragraph()
        h_run = h_para.add_run(p_title)
        h_run.bold = True
        h_run.font.size = Pt(13)

        # Clone and populate Single-Person Resume Table
        if prototype_tbl_xml is not None and res_cfg:
            cloned_tbl_el = copy.deepcopy(prototype_tbl_xml)
            doc._body._body.append(cloned_tbl_el)
            person_tbl = Table(cloned_tbl_el, doc._body)
            for mp in res_cfg.get("mappings", []):
                r_i, v_c, fk = mp["row"], mp["value_col"], mp["field_key"]
                if fk and fk != "__LEAVE_BLANK__" and r_i < len(person_tbl.rows):
                    row_cells = person_tbl.rows[r_i].cells
                    if v_c < len(row_cells):
                        val = _format_person_field_value(fk, person, role_name, idx, benchmark_date_str)
                        _set_cell_text_preserve_style(row_cells[v_c], val)

        # Render each template-specified numbered attachment subheading & insert images directly beneath it
        for sub_idx, ah in enumerate(att_headings_cfg, start=1):
            orig_num = ah.get("number_prefix", "")
            if orig_num:
                sub_num = _increment_numbering(orig_num, idx, is_subheading=True)
                sub_heading_str = f"{sub_num} {ah['title_text']}"
            else:
                sub_heading_str = f"1.{idx}.{sub_idx} {ah['title_text']}"

            sub_p = doc.add_paragraph()
            sub_p.paragraph_format.space_before = Pt(8)
            sub_p.paragraph_format.space_after = Pt(4)
            sub_run = sub_p.add_run(sub_heading_str)
            sub_run.bold = True
            sub_run.font.size = Pt(11)

            imgs = _collect_person_category_images(
                person,
                ah["doc_category"],
                contract_pages_override=contract_pages,
                social_security_images=ss_images,
                dpi=dpi,
            )
            if imgs:
                for stream, width_cm in imgs:
                    img_p = doc.add_paragraph()
                    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    img_p.add_run().add_picture(stream, width=Cm(width_cm))
            else:
                miss_p = doc.add_paragraph()
                miss_r = miss_p.add_run(f"（注：{person['name']} 暂缺此项扫描件，请核对补附）")
                miss_r.font.size = Pt(9.5)

    combined_path = output_dir / "拟派人员简历及证明材料_合并编号版.docx"
    doc.save(str(combined_path))

    # 4. Optional per-person standalone Word files
    separate_files: List[str] = []
    if export_separate and len(candidates_bundle) > 0:
        sep_dir = output_dir / "单人独立简历Word包"
        sep_dir.mkdir(parents=True, exist_ok=True)
        for idx, item in enumerate(candidates_bundle, start=1):
            p_name = item["person"]["name"]
            r_name = item["role_name"]
            single_res = export_project_word_documents(
                template_path=template_path,
                template_cfg=template_cfg,
                candidates_bundle=[item],
                benchmark_date_str=benchmark_date_str,
                output_dir=sep_dir / f"_tmp_{idx}",
                export_separate=False,
            )
            src_single = Path(single_res["combined_docx_path"])
            final_single = sep_dir / f"{idx:02d}_{r_name}_{p_name}.docx"
            src_single.replace(final_single)
            try:
                src_single.parent.rmdir()
            except OSError:
                pass
            separate_files.append(str(final_single))

    return {
        "combined_docx_path": str(combined_path),
        "separate_docx_paths": separate_files,
        "exported_count": len(candidates_bundle),
    }

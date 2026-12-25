import io
import re
import unicodedata
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import cv2
try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore
import numpy as np
from PIL import Image

try:
    from rapidocr_onnxruntime import RapidOCR

    _OCR_ENGINE: Optional[RapidOCR] = None
except ImportError:
    RapidOCR = None  # type: ignore
    _OCR_ENGINE = None

SUPPORTED_EXTS = {".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".webp"}


def clean_extracted_text(text: str) -> str:
    """Normalizes NFKC compatibility CJK glyphs, non-breaking spaces, and Unicode hyphen variants."""
    if not text:
        return ""
    norm = unicodedata.normalize("NFKC", text)
    norm = norm.replace("\xa0", " ").replace("\u3000", " ")
    norm = re.sub(r"[\u2010-\u2015\u2212\ufe63\uff0d]", "-", norm)
    return norm


def get_ocr_engine() -> Any:
    global _OCR_ENGINE
    if _OCR_ENGINE is None and RapidOCR is not None:
        _OCR_ENGINE = RapidOCR()
    return _OCR_ENGINE


def validate_chinese_id_number(id_num: str) -> bool:
    """ISO 7064:1983.MOD 11-2 checksum validation for 18-digit Chinese ID numbers."""
    s = id_num.strip().upper()
    if not re.match(r"^\d{17}[\dX]$", s):
        return False
    weights = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
    check_map = "10X98765432"
    total = sum(int(s[i]) * weights[i] for i in range(17))
    return check_map[total % 11] == s[17]


def derive_from_id_number(id_num: str) -> Tuple[str, str]:
    """Returns (birth_date YYYY-MM-DD, gender 男/女) from an 18-digit ID number."""
    s = id_num.strip().upper()
    if len(s) != 18 or not s[:17].isdigit():
        return "", ""
    y, m, d = s[6:10], s[10:12], s[12:14]
    birth = f"{y}-{m}-{d}"
    gender = "男" if int(s[16]) % 2 == 1 else "女"
    return birth, gender


def normalize_date_str(raw: str) -> str:
    """Normalizes Chinese/dot/slash date strings like 2021年07月01日 or 2021.7.1 to YYYY-MM-DD."""
    if not raw:
        return ""
    raw = clean_extracted_text(raw)
    m = re.search(r"(19\d{2}|20\d{2})\s*[年./\-]\s*(\d{1,2})(?:\s*[月./\-]\s*(\d{1,2}))?", raw)
    if not m:
        m8 = re.search(r"\b(19\d{2}|20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\b", raw)
        if m8:
            return f"{m8.group(1)}-{m8.group(2)}-{m8.group(3)}"
        return ""
    year = int(m.group(1))
    month = max(1, min(12, int(m.group(2))))
    day = max(1, min(31, int(m.group(3)))) if m.group(3) else 1
    return f"{year:04d}-{month:02d}-{day:02d}"


def detect_red_seal_score(bgr_img: np.ndarray) -> float:
    """
    Offline red-seal detector in HSV color space.
    Returns confidence score in [0.0, 1.0].
    """
    if bgr_img is None or bgr_img.size == 0:
        return 0.0
    hsv = cv2.cvtColor(bgr_img, cv2.COLOR_BGR2HSV)
    lower1 = np.array([0, 55, 50], dtype=np.uint8)
    upper1 = np.array([10, 255, 255], dtype=np.uint8)
    lower2 = np.array([156, 55, 50], dtype=np.uint8)
    upper2 = np.array([180, 255, 255], dtype=np.uint8)
    mask = cv2.bitwise_or(cv2.inRange(hsv, lower1, upper1), cv2.inRange(hsv, lower2, upper2))

    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5))
    closed = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel)
    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    img_area = float(bgr_img.shape[0] * bgr_img.shape[1])
    best_score = 0.0
    for cnt in contours:
        area = cv2.contourArea(cnt)
        if area < max(400.0, img_area * 0.0005):
            continue
        x, y, w, h = cv2.boundingRect(cnt)
        if w < 25 or h < 25:
            continue
        aspect = min(w, h) / float(max(w, h))
        red_pixels = float(cv2.countNonZero(mask[y : y + h, x : x + w]))
        density = red_pixels / float(w * h)
        # Official circular/oval stamps usually have aspect 0.55~1.0 and moderate ink density
        if aspect >= 0.45 and 0.05 <= density <= 0.85:
            cand_score = min(1.0, 0.45 + aspect * 0.35 + min(red_pixels / 2500.0, 0.25))
            best_score = max(best_score, cand_score)
    return round(best_score, 2)


def _pil_to_bgr(pil_img: Image.Image) -> np.ndarray:
    rgb = np.array(pil_img.convert("RGB"))
    return cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR)


def _resize_for_ocr(bgr: np.ndarray, max_side: int = 1800) -> Tuple[np.ndarray, float]:
    h, w = bgr.shape[:2]
    longest = max(h, w)
    if longest <= max_side:
        return bgr, 1.0
    scale = max_side / float(longest)
    resized = cv2.resize(bgr, (int(w * scale), int(h * scale)), interpolation=cv2.INTER_AREA)
    return resized, scale


def extract_file_text_and_boxes(
    file_path: Path,
    sample_pages: Optional[Set[int]] = None,
    check_seal: bool = False,
) -> Dict[str, Any]:
    """
    Dual-channel offline text/box extraction:
    - Native electronic PDF: PyMuPDF direct text extraction (<10ms/page) + optional seal check
    - Scanned PDF or Image: RapidOCR ONNX CPU inference
    """
    ext = file_path.suffix.lower()
    pages_data: List[Dict[str, Any]] = []
    max_seal_score = 0.0
    total_pages = 1

    if ext == ".pdf":
        doc = fitz.open(str(file_path))
        total_pages = len(doc)
        # For long files (like 12-page contracts), only inspect targeted pages if specified
        target_indices = (
            sorted(p - 1 for p in sample_pages if 1 <= p <= total_pages)
            if sample_pages
            else list(range(total_pages))
        )
        for idx in target_indices:
            page = doc[idx]
            raw_text = clean_extracted_text(page.get_text("text")).strip()
            blocks_out = []
            # Render image if needed for OCR or red seal check
            need_render = len(re.sub(r"\s+", "", raw_text)) < 18 or check_seal
            bgr_img = None
            if need_render:
                pix = page.get_pixmap(dpi=160, alpha=False)
                pil_img = Image.open(io.BytesIO(pix.tobytes("png")))
                bgr_img = _pil_to_bgr(pil_img)
                if check_seal:
                    max_seal_score = max(max_seal_score, detect_red_seal_score(bgr_img))

            if len(re.sub(r"\s+", "", raw_text)) >= 18:
                for b in page.get_text("blocks"):
                    if len(b) >= 5 and str(b[4]).strip():
                        blocks_out.append(
                            {
                                "text": clean_extracted_text(str(b[4])).strip(),
                                "bbox": [round(b[0], 1), round(b[1], 1), round(b[2], 1), round(b[3], 1)],
                            }
                        )
                page_text = raw_text
            else:
                engine = get_ocr_engine()
                lines = []
                if engine is not None and bgr_img is not None:
                    resized, scale = _resize_for_ocr(bgr_img)
                    ocr_res, _ = engine(resized)
                    if ocr_res:
                        for box, txt, score in ocr_res:
                            clean_t = clean_extracted_text(txt)
                            xs = [pt[0] / scale for pt in box]
                            ys = [pt[1] / scale for pt in box]
                            blocks_out.append(
                                {
                                    "text": clean_t,
                                    "bbox": [round(min(xs), 1), round(min(ys), 1), round(max(xs), 1), round(max(ys), 1)],
                                    "conf": round(float(score), 3),
                                }
                            )
                            lines.append(clean_t)
                page_text = "\n".join(lines)

            pages_data.append(
                {
                    "page_no": idx + 1,
                    "text": page_text,
                    "blocks": blocks_out,
                }
            )
        doc.close()
    else:
        pil_img = Image.open(file_path)
        bgr_img = _pil_to_bgr(pil_img)
        if check_seal:
            max_seal_score = detect_red_seal_score(bgr_img)
        engine = get_ocr_engine()
        blocks_out = []
        lines = []
        if engine is not None:
            resized, scale = _resize_for_ocr(bgr_img)
            ocr_res, _ = engine(resized)
            if ocr_res:
                for box, txt, score in ocr_res:
                    clean_t = clean_extracted_text(txt)
                    xs = [pt[0] / scale for pt in box]
                    ys = [pt[1] / scale for pt in box]
                    blocks_out.append(
                        {
                            "text": clean_t,
                            "bbox": [round(min(xs), 1), round(min(ys), 1), round(max(xs), 1), round(max(ys), 1)],
                            "conf": round(float(score), 3),
                        }
                    )
                    lines.append(clean_t)
        pages_data.append({"page_no": 1, "text": "\n".join(lines), "blocks": blocks_out})

    combined_text = clean_extracted_text("\n".join(p["text"] for p in pages_data if p["text"]))
    return {
        "page_count": total_pages,
        "pages": pages_data,
        "full_text": combined_text,
        "seal_score": max_seal_score,
    }


def classify_document_by_name_and_text(filename: str, text: str) -> str:
    fname = filename.lower()
    compact = re.sub(r"\s+", "", text)

    # Filename fast hints combined with content confirmation
    if "合同" in fname or "劳动合同" in compact or "用人单位" in compact or "甲方" in compact and "乙方" in compact and "期限" in compact:
        return "CONTRACT"
    if "学信" in fname or "教育部学历证书电子注册备案表" in compact or "在线验证码" in compact:
        return "CHSI"
    if "学位" in fname or ("学位证书" in compact or "授予" in compact and "学位" in compact):
        return "DEGREE"
    if "毕业" in fname or ("毕业证书" in compact or "修完教学计划规定的全部课程" in compact or "准予毕业" in compact):
        return "DIPLOMA"
    if "公民身份号码" in compact and ("有效期限" in compact or "签发机关" in compact):
        return "ID_CARD"
    if "公民身份号码" in compact or ("正面" in fname and "身份" in fname):
        return "ID_FRONT"
    if "签发机关" in compact or "有效期限" in compact or "居民身份证" in compact or ("反面" in fname and "身份" in fname) or ("国徽" in fname):
        return "ID_BACK"
    if "身份" in fname:
        return "ID_CARD"
    return "CERT"


def parse_id_card_fields(text: str) -> Dict[str, Any]:
    compact = text.replace(" ", "")
    out: Dict[str, Any] = {}

    m_name = re.search(r"姓名[:：\s]*([\u4e00-\u9fa5]{2,4}?)(?=性别|民族|出生|\n|$)", compact)
    if m_name:
        out["name"] = m_name.group(1)

    m_id = re.search(r"(?:公民身份号码[:：\s]*)?(\d{17}[\dXx])", compact)
    if m_id:
        id_val = m_id.group(1).upper()
        out["id_number"] = id_val
        out["id_checksum_ok"] = validate_chinese_id_number(id_val)
        birth, gender = derive_from_id_number(id_val)
        if birth:
            out["birth_date"] = birth
        if gender:
            out["gender"] = gender

    m_valid = re.search(
        r"有效期限[:：\s]*(\d{4}[.\-/年]\d{1,2}[.\-/月]\d{1,2}日?)\s*[\-—~至到]\s*(长期|\d{4}[.\-/年]\d{1,2}[.\-/月]\d{1,2}日?)",
        compact,
    )
    if not m_valid:
        m_valid = re.search(
            r"(\d{4}\.\d{2}\.\d{2})\s*[\-—~至]\s*(长期|\d{4}\.\d{2}\.\d{2})",
            compact,
        )
    if m_valid:
        out["id_valid_from"] = normalize_date_str(m_valid.group(1))
        end_raw = m_valid.group(2)
        if "长期" in end_raw:
            out["id_is_permanent"] = True
            out["id_valid_until"] = "9999-12-31"
        else:
            out["id_is_permanent"] = False
            out["id_valid_until"] = normalize_date_str(end_raw)
    elif "长期" in compact and ("有效期限" in compact or "居民身份证" in compact):
        out["id_is_permanent"] = True
        out["id_valid_until"] = "9999-12-31"
    return out


def parse_education_fields(text: str, doc_type: str) -> Dict[str, Any]:
    compact = re.sub(r"[ \t]+", "", text)
    out: Dict[str, Any] = {
        "has_chsi_proof": doc_type == "CHSI",
        "is_full_time": True,
    }

    # Name
    for pat in [
        r"姓名[:：]([\u4e00-\u9fa5]{2,4}?)(?=性别|出生|民族|\n|$)",
        r"学生([\u4e00-\u9fa5]{2,4}?)(?=性别|[，,])",
    ]:
        m = re.search(pat, compact)
        if m:
            out["name"] = m.group(1)
            break

    # Full-time check
    if any(k in compact for k in ["非全日制", "函授", "业余", "网络教育", "成人高等教育", "自学考试"]):
        out["is_full_time"] = False
    elif any(k in compact for k in ["全日制", "普通全日制", "普通高等学校"]):
        out["is_full_time"] = True

    # Education level
    if "博士" in compact:
        out["edu_level"] = "博士"
    elif "硕士" in compact or "研究生" in compact:
        out["edu_level"] = "硕士"
    elif "本科" in compact:
        out["edu_level"] = "本科"
    elif "专科" in compact or "大专" in compact or "高职" in compact:
        out["edu_level"] = "专科"

    # Degree
    m_deg = re.search(r"([\u4e00-\u9fa5]{2,6}(?:学士|硕士|博士))学位", compact)
    if m_deg:
        out["degree_name"] = m_deg.group(1) + "学位"
    elif doc_type == "DEGREE":
        out["degree_name"] = "学士学位"

    # School
    m_sch = re.search(r"(?:院校名称|学校名称|毕业院校)[:：]([\u4e00-\u9fa5]{3,20}(?:大学|学院))", compact)
    if not m_sch:
        m_sch = re.search(r"([\u4e00-\u9fa5]{2,15}(?:大学|学院))", compact)
    if m_sch:
        out["school_name"] = m_sch.group(1)

    # Major
    for pat in [
        r"专业[:：]([\u4e00-\u9fa5A-Za-z()（）]{2,20})(?:\n|学制|层次|毕业|学习)",
        r"在([\u4e00-\u9fa5]{2,18})专业",
        r"修完[\u4e00-\u9fa50-9年]+([\u4e00-\u9fa5]{2,16})专业",
    ]:
        m_maj = re.search(pat, compact)
        if m_maj:
            cand_maj = re.sub(r"^(本科|专科|四年制|三年制|全日制)", "", m_maj.group(1))
            out["major_raw"] = cand_maj.strip()
            break

    # Graduation date
    for pat in [
        r"(?:毕业日期|毕业时间|发证日期|获学位日期)[:：](\d{4}[年.\-/]\d{1,2}(?:[月.\-/]\d{1,2}日?)?)",
        r"至(\d{4}年\d{1,2}月)[\u4e00-\u9fa5]*?(?:修完|毕业)",
        r"(\d{4}年\d{1,2}月\d{1,2}日)\s*$",
    ]:
        m_gd = re.search(pat, compact, re.MULTILINE)
        if m_gd:
            out["grad_date"] = normalize_date_str(m_gd.group(1))
            break
    if not out.get("grad_date"):
        all_dates = re.findall(r"(?:19|20)\d{2}[年.\-/]\d{1,2}[月.\-/]\d{1,2}日?", compact)
        if all_dates:
            out["grad_date"] = normalize_date_str(all_dates[-1])

    # Certificate number
    m_no = re.search(r"(?:证书编号|编号)[:：]?(\d{10,20})", compact)
    if m_no:
        out["cert_no"] = m_no.group(1)
    return out


def parse_contract_fields(text: str, seal_score: float) -> Dict[str, Any]:
    compact = re.sub(r"[ \t]+", "", text)
    out: Dict[str, Any] = {
        "seal_detect_score": seal_score,
        "is_open_ended": "无固定期限" in compact,
    }

    m_emp = re.search(
        r"(?:甲方|用人单位)(?:[(（][\u4e00-\u9fa5]+[)）])?[:：]([\u4e00-\u9fa5()（）]{4,35}公司[\u4e00-\u9fa5()（）]{0,12})",
        compact,
    )
    if m_emp:
        out["employer_name"] = m_emp.group(1).strip()

    m_worker = re.search(
        r"(?:乙方|劳动者|员工姓名)(?:[(（][\u4e00-\u9fa5]+[)）])?[:：]([\u4e00-\u9fa5]{2,5})",
        compact,
    )
    if m_worker:
        out["name"] = m_worker.group(1).strip()

    m_term = re.search(
        r"(?:合同期限|固定期限|期限)[:：\s]*[自从]?\s*(\d{4}[年.\-/]\d{1,2}[月.\-/]\d{1,2}日?)[\u4e00-\u9fa5\s~—\-至到]*?(无固定期限|\d{4}[年.\-/]\d{1,2}[月.\-/]\d{1,2}日?)",
        compact,
    )
    if m_term:
        out["start_date"] = normalize_date_str(m_term.group(1))
        if "无固定期限" in m_term.group(2):
            out["is_open_ended"] = True
            out["end_date"] = "9999-12-31"
        else:
            out["end_date"] = normalize_date_str(m_term.group(2))
    elif out["is_open_ended"]:
        out["end_date"] = "9999-12-31"
    return out


def parse_certificate_fields(text: str, fallback_stem: str) -> Dict[str, Any]:
    compact = re.sub(r"[ \t]+", "", text)
    out: Dict[str, Any] = {
        "cert_category": "职称/资格证",
        "is_permanent": False,
    }

    m_name = re.search(r"(?:姓名|持证人)[:：]([\u4e00-\u9fa5]{2,5})", compact)
    if m_name:
        out["name"] = m_name.group(1)

    # Known certificate title extraction
    known_certs = [
        "正高级工程师",
        "高级工程师",
        "中级工程师",
        "工程师",
        "信息系统项目管理师",
        "系统分析师",
        "系统架构设计师",
        "网络规划设计师",
        "系统集成项目管理工程师",
        "软件设计师",
        "网络工程师",
        "信息安全工程师",
        "一级建造师",
        "一级注册建造师",
        "二级建造师",
        "二级注册建造师",
        "注册安全工程师",
        "PMP",
    ]
    for kc in known_certs:
        if kc in compact or kc in fallback_stem:
            out["cert_name"] = kc
            break

    if not out.get("cert_name"):
        m_cn = re.search(r"(?:资格名称|职称名称|证书名称)[:：]([\u4e00-\u9fa5A-Za-z]{2,20})", compact)
        if m_cn:
            out["cert_name"] = m_cn.group(1)
        else:
            out["cert_name"] = re.sub(r"^[\u4e00-\u9fa5]{2,3}[_\-\s]+", "", fallback_stem)

    # Level
    for lvl in ["正高级", "高级", "中级", "初级", "一级", "二级"]:
        if lvl in compact or lvl in out.get("cert_name", ""):
            out["cert_level"] = lvl
            break

    # Major
    m_maj = re.search(r"(?:专业名称|专业类别|专业方向|评审专业)[:：]([\u4e00-\u9fa5A-Za-z]{2,18})", compact)
    if m_maj:
        out["cert_major"] = m_maj.group(1)

    # Number
    m_no = re.search(r"(?:证书编号|管理号|注册编号|编号)[:：]?([A-Za-z0-9\-]{6,25})", compact)
    if m_no:
        out["cert_no"] = m_no.group(1)

    # Issue date
    m_iss = re.search(
        r"(?:批准日期|发证日期|签发日期|通过日期|授予日期)[:：](\d{4}[年.\-/]\d{1,2}(?:[月.\-/]\d{1,2}日?)?)",
        compact,
    )
    if m_iss:
        out["issue_date"] = normalize_date_str(m_iss.group(1))

    # Validity
    m_val = re.search(r"有效期(?:至|截止)[:：]?(长期有效|长期|\d{4}[年.\-/]\d{1,2}[月.\-/]\d{1,2}日?)", compact)
    if m_val:
        v_raw = m_val.group(1)
        if "长期" in v_raw:
            out["is_permanent"] = True
            out["valid_until"] = "9999-12-31"
        else:
            out["is_permanent"] = False
            out["valid_until"] = normalize_date_str(v_raw)
    elif "长期有效" in compact or "长期" in compact:
        out["is_permanent"] = True
        out["valid_until"] = "9999-12-31"
    elif any(
        k in out.get("cert_name", "")
        for k in ["工程师", "信息系统项目管理师", "系统分析师", "系统架构设计师", "系统集成项目管理工程师", "软件设计师", "网络工程师"]
    ):
        # Professional titles & national computer rank/soft-exam certs without expiry date are permanently valid
        out["is_permanent"] = True
        out["valid_until"] = "9999-12-31"

    return out


def match_region_by_employer(employer_name: str, regions: List[Dict[str, Any]], folder_hint: str = "") -> Optional[int]:
    """Matches a person's region from outer folder hint or labor contract employer entity name."""
    if folder_hint:
        for r in regions:
            if r["region_name"] in folder_hint or folder_hint in r["region_name"]:
                return int(r["id"])

    if not employer_name:
        return None
    best_id = None
    best_ratio = 0.0
    for r in regions:
        candidates = [r.get("entity_full_name", ""), r.get("region_name", "")]
        try:
            import json

            candidates.extend(json.loads(r.get("entity_aliases_json") or "[]"))
        except Exception:
            pass
        for cand in candidates:
            if not cand:
                continue
            if cand == employer_name:
                return int(r["id"])
            ratio = SequenceMatcher(None, employer_name, cand).ratio()
            if ratio > best_ratio:
                best_ratio = ratio
                best_id = int(r["id"])
    if best_ratio >= 0.78:
        return best_id
    return None


def scan_person_folder(
    person_folder: Path,
    regions: List[Dict[str, Any]],
    default_region_id: Optional[int] = None,
    hr_claim: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Scans a single person's raw folder offline, classifies every file, extracts structured fields,
    and flags any discrepancies across files or against HR's error-prone roster info.
    """
    folder_person_name = re.sub(r"[_\-\s]*\d+$", "", person_folder.name).strip()
    outer_parent_name = person_folder.parent.name if person_folder.parent else ""

    files = sorted(
        [f for f in person_folder.rglob("*") if f.is_file() and f.suffix.lower() in SUPPORTED_EXTS]
    )

    person_draft: Dict[str, Any] = {
        "folder_name": folder_person_name,
        "source_folder": str(person_folder),
        "name": folder_person_name,
        "id_number": "",
        "id_checksum_ok": False,
        "gender": "",
        "birth_date": "",
        "id_valid_from": "",
        "id_valid_until": "",
        "id_is_permanent": False,
        "region_id": default_region_id or (regions[0]["id"] if regions else 1),
        "educations": [],
        "contracts": [],
        "certificates": [],
        "attachments": [],
        "detected_names_by_doc": {"文件夹名": folder_person_name},
        "hr_claim": hr_claim or {},
        "hr_discrepancies": [],
    }

    edu_merged: Dict[str, Any] = {}

    for fpath in files:
        # Pre-check if likely multi-page contract to accelerate page sampling
        is_likely_contract = "合同" in fpath.name
        sample_set: Optional[Set[int]] = None
        if fpath.suffix.lower() == ".pdf" and is_likely_contract:
            try:
                tmp_doc = fitz.open(str(fpath))
                n_pages = len(tmp_doc)
                tmp_doc.close()
                if n_pages > 6:
                    sample_set = {1, 2, 3, 9, max(1, n_pages - 2), max(1, n_pages - 1), n_pages}
            except Exception:
                sample_set = None

        extracted = extract_file_text_and_boxes(
            fpath,
            sample_pages=sample_set,
            check_seal=is_likely_contract or fpath.suffix.lower() == ".pdf",
        )
        full_text = extracted["full_text"]
        doc_type = classify_document_by_name_and_text(fpath.name, full_text)

        # Re-run seal check if classified as CONTRACT and not checked yet
        if doc_type == "CONTRACT" and extracted["seal_score"] == 0.0:
            n_p = extracted["page_count"]
            seal_pages = {1, 3, 9, max(1, n_p - 1), n_p}
            re_ext = extract_file_text_and_boxes(fpath, sample_pages=seal_pages, check_seal=True)
            extracted["seal_score"] = re_ext["seal_score"]

        if doc_type in {"ID_FRONT", "ID_BACK", "ID_CARD"}:
            id_info = parse_id_card_fields(full_text)
            if id_info.get("name"):
                person_draft["name"] = id_info["name"]
                person_draft["detected_names_by_doc"][f"身份证({fpath.name})"] = id_info["name"]
            for k in ["id_number", "id_checksum_ok", "gender", "birth_date", "id_valid_from", "id_valid_until", "id_is_permanent"]:
                if k in id_info and id_info[k] not in ("", None):
                    person_draft[k] = id_info[k]

        elif doc_type in {"DIPLOMA", "DEGREE", "CHSI"}:
            edu_info = parse_education_fields(full_text, doc_type)
            if edu_info.get("name"):
                person_draft["detected_names_by_doc"][f"学历学位({fpath.name})"] = edu_info["name"]
            for k, v in edu_info.items():
                if v not in ("", None, False) or k not in edu_merged:
                    if k == "is_full_time" and k in edu_merged:
                        edu_merged[k] = edu_merged[k] and bool(v)
                    elif k == "has_chsi_proof":
                        edu_merged[k] = edu_merged.get(k, False) or bool(v)
                    elif v not in ("", None):
                        edu_merged[k] = v

        elif doc_type == "CONTRACT":
            c_info = parse_contract_fields(full_text, extracted["seal_score"])
            if c_info.get("name"):
                person_draft["detected_names_by_doc"][f"劳动合同({fpath.name})"] = c_info["name"]
            total_p = extracted["page_count"]
            default_pages = [p for p in [1, 3, 9] if p <= total_p]
            if total_p not in default_pages and total_p > 1:
                default_pages.append(total_p)
            default_pages = sorted(set(default_pages))[:3] or [1]

            person_draft["contracts"].append(
                {
                    "employer_name": c_info.get("employer_name", ""),
                    "start_date": c_info.get("start_date", ""),
                    "end_date": c_info.get("end_date", ""),
                    "is_open_ended": bool(c_info.get("is_open_ended")),
                    "seal_detect_score": c_info.get("seal_detect_score", 0.0),
                    "seal_human_confirmed": c_info.get("seal_detect_score", 0.0) >= 0.72,
                    "extract_pages": default_pages,
                }
            )
            matched_reg = match_region_by_employer(
                c_info.get("employer_name", ""), regions, folder_hint=outer_parent_name
            )
            if matched_reg and not default_region_id:
                person_draft["region_id"] = matched_reg

        elif doc_type == "CERT":
            cert_info = parse_certificate_fields(full_text, fpath.stem)
            if cert_info.get("name"):
                person_draft["detected_names_by_doc"][f"证书({fpath.name})"] = cert_info["name"]
            person_draft["certificates"].append(
                {
                    "cert_category": cert_info.get("cert_category", "职称/资格证"),
                    "cert_name": cert_info.get("cert_name", fpath.stem),
                    "cert_level": cert_info.get("cert_level", ""),
                    "cert_major": cert_info.get("cert_major", ""),
                    "cert_no": cert_info.get("cert_no", ""),
                    "issue_date": cert_info.get("issue_date", ""),
                    "valid_until": cert_info.get("valid_until", "9999-12-31"),
                    "is_permanent": bool(cert_info.get("is_permanent", True)),
                }
            )

        person_draft["attachments"].append(
            {
                "doc_type": doc_type,
                "label": fpath.stem,
                "filename": fpath.name,
                "source_path": str(fpath),
                "page_count": extracted["page_count"],
                "seal_score": extracted["seal_score"],
                "ocr_cache": {
                    "pages": extracted["pages"],
                },
            }
        )

    if edu_merged:
        person_draft["educations"].append(
            {
                "edu_level": edu_merged.get("edu_level", "本科"),
                "degree_name": edu_merged.get("degree_name", ""),
                "major_raw": edu_merged.get("major_raw", ""),
                "is_full_time": bool(edu_merged.get("is_full_time", True)),
                "school_name": edu_merged.get("school_name", ""),
                "grad_date": edu_merged.get("grad_date", ""),
                "cert_no": edu_merged.get("cert_no", ""),
                "has_chsi_proof": bool(edu_merged.get("has_chsi_proof", False)),
            }
        )

    # Outer folder hint fallback if no contract matched region
    if not default_region_id and outer_parent_name:
        hinted = match_region_by_employer("", regions, folder_hint=outer_parent_name)
        if hinted:
            person_draft["region_id"] = hinted

    # Keep latest contract first if multiple renewals exist
    if len(person_draft["contracts"]) > 1:
        person_draft["contracts"].sort(key=lambda c: c.get("end_date") or "", reverse=True)

    # Compare HR claim (company-provided info that often has errors) against original certificates
    if hr_claim:
        diffs = []
        actual_edu = person_draft["educations"][0] if person_draft["educations"] else {}
        checks = [
            ("姓名", hr_claim.get("name"), person_draft.get("name")),
            ("身份证号", hr_claim.get("id_number"), person_draft.get("id_number")),
            ("学历层次", hr_claim.get("edu_level"), actual_edu.get("edu_level")),
            ("所学专业", hr_claim.get("major_raw"), actual_edu.get("major_raw")),
            ("毕业日期", hr_claim.get("grad_date"), actual_edu.get("grad_date")),
            (
                "职称/证书",
                hr_claim.get("cert_name"),
                person_draft["certificates"][0]["cert_name"] if person_draft["certificates"] else "",
            ),
        ]
        for label, claimed_v, actual_v in checks:
            if claimed_v and actual_v and str(claimed_v).strip() != str(actual_v).strip():
                diffs.append(
                    {
                        "field": label,
                        "hr_value": str(claimed_v).strip(),
                        "original_doc_value": str(actual_v).strip(),
                    }
                )
        person_draft["hr_discrepancies"] = diffs

    return person_draft

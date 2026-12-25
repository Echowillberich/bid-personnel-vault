import csv
import io
import json
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from openpyxl import Workbook, load_workbook

from .config import BASE_DIR, get_vault_root
from .database import get_conn
from .ocr_extractor import (
    SUPPORTED_EXTS,
    clean_extracted_text,
    extract_file_text_and_boxes,
    match_region_by_employer,
    scan_person_folder,
)
from .storage_manager import sanitize_folder_name, upsert_verified_person

NAME_COL_SYNONYMS = ["姓名", "员工姓名", "人员姓名", "参保人", "参保人姓名", "持证人"]
SS_LOC_COL_SYNONYMS = [
    "社保缴纳地",
    "参保地",
    "社保所在地",
    "社保城市",
    "参保城市",
    "缴纳地",
    "缴费地",
    "社保地区",
    "所属地区",
    "地区",
    "参保分公司",
    "所属分公司",
    "分公司",
]
ID_COL_SYNONYMS = ["身份证号", "身份证号码", "公民身份号码", "证件号码", "身份证"]
ENTITY_COL_SYNONYMS = ["参保单位", "缴纳单位", "签约单位", "用人单位", "所属公司", "劳动合同主体", "公司名称"]

CITY_BRANCH_PATTERNS = [
    "深圳", "广州", "北京", "上海", "成都", "武汉", "杭州", "南京", "西安",
    "重庆", "天津", "苏州", "长沙", "郑州", "济南", "青岛", "合肥", "福州",
    "厦门", "南宁", "昆明", "贵阳", "南昌", "太原", "石家庄", "沈阳", "大连",
    "长春", "哈尔滨", "海口", "兰州", "乌鲁木齐", "呼和浩特", "银川", "西宁",
]

SYSTEM_RESERVED_DIRS = {
    ".system",
    "_项目工作区",
    "_upload_staging",
    "__pycache__",
    "99_历史归档",
    "01_身份证",
    "02_学历学位",
    "03_劳动合同",
    "04_职称与资格证",
    "05_历史简历与原件",
}


def _clean_col_header(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"[\s*（）()_\-\r\n\t:：]+", "", str(val))


def _match_header_index(headers: List[str], synonyms: List[str]) -> Optional[int]:
    # Exact match first
    for idx, h in enumerate(headers):
        for syn in synonyms:
            if h == _clean_col_header(syn):
                return idx
    # Substring match second
    for idx, h in enumerate(headers):
        for syn in synonyms:
            sc = _clean_col_header(syn)
            if sc and sc in h:
                return idx
    return None


def parse_excel_social_security_map(excel_path: Path) -> Dict[str, Any]:
    """
    Parses an Excel (.xlsx / .xlsm) or CSV (.csv) roster containing employee names and 社保缴纳地.
    Supports multi-sheet scanning, automatic header row discovery (within top 10 rows),
    and duplicate-name disambiguation via optional ID card number column!
    Returns:
      {
        "excel_filename": ...,
        "sheet_name": ...,
        "matched_columns": {"name": ..., "ss_location": ..., "id_number": ..., "entity": ...},
        "total_rows": N,
        "by_name": { "张三": [ {"name": "张三", "ss_location": "广州", "id_number": "...", "entity": "..."} ] },
        "distinct_locations": ["广州", "深圳", ...]
      }
    """
    if not excel_path.exists():
        raise ValueError(f"未找到 Excel 文件：{excel_path}")

    ext = excel_path.suffix.lower()
    records: List[Dict[str, str]] = []
    used_sheet = ""
    matched_cols_desc: Dict[str, str] = {}

    if ext == ".csv":
        raw_bytes = excel_path.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "gbk", "utf-8"):
            try:
                text = raw_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError("CSV 文件编码无法识别，请另存为 UTF-8 或 .xlsx")
        rows = list(csv.reader(io.StringIO(text)))
        sheets_rows = [("CSV", rows)]
    elif ext in {".xlsx", ".xlsm"}:
        wb = load_workbook(filename=str(excel_path), read_only=True, data_only=True)
        sheets_rows = []
        for sname in wb.sheetnames:
            ws = wb[sname]
            s_rows = [[cell for cell in row] for row in ws.iter_rows(values_only=True)]
            sheets_rows.append((sname, s_rows))
        wb.close()
    else:
        raise ValueError(f"不支持的表格格式 {ext}（请使用 .xlsx 或 .csv；若是旧版 .xls 请在 Excel 中另存为 .xlsx）")

    for sname, s_rows in sheets_rows:
        if not s_rows:
            continue
        # Scan top 10 rows to find the actual header row
        header_row_idx = None
        name_col = None
        loc_col = None
        id_col = None
        ent_col = None

        for r_i in range(min(10, len(s_rows))):
            cleaned_headers = [_clean_col_header(c) for c in s_rows[r_i]]
            nc = _match_header_index(cleaned_headers, NAME_COL_SYNONYMS)
            lc = _match_header_index(cleaned_headers, SS_LOC_COL_SYNONYMS)
            if nc is not None and lc is not None and nc != lc:
                header_row_idx = r_i
                name_col = nc
                loc_col = lc
                id_col = _match_header_index(cleaned_headers, ID_COL_SYNONYMS)
                ent_col = _match_header_index(cleaned_headers, ENTITY_COL_SYNONYMS)
                used_sheet = sname
                matched_cols_desc = {
                    "name": str(s_rows[r_i][nc]).strip(),
                    "ss_location": str(s_rows[r_i][lc]).strip(),
                    "id_number": str(s_rows[r_i][id_col]).strip() if id_col is not None else "",
                    "entity": str(s_rows[r_i][ent_col]).strip() if ent_col is not None else "",
                }
                break

        if header_row_idx is None or name_col is None or loc_col is None:
            continue

        for data_row in s_rows[header_row_idx + 1 :]:
            if name_col >= len(data_row) or loc_col >= len(data_row):
                continue
            raw_name = str(data_row[name_col] or "").strip()
            raw_loc = str(data_row[loc_col] or "").strip()
            raw_name_clean = re.sub(r"\s+", "", raw_name)
            if not raw_name_clean or raw_name_clean in {"姓名", "合计", "总计"}:
                continue
            if not raw_loc or raw_loc in {"None", "-", "/"}:
                continue

            raw_id = ""
            if id_col is not None and id_col < len(data_row) and data_row[id_col] is not None:
                raw_id = str(data_row[id_col]).strip().upper()
            raw_ent = ""
            if ent_col is not None and ent_col < len(data_row) and data_row[ent_col] is not None:
                raw_ent = str(data_row[ent_col]).strip()

            records.append(
                {
                    "name": raw_name_clean,
                    "ss_location": sanitize_folder_name(raw_loc),
                    "id_number": raw_id,
                    "entity": raw_ent,
                }
            )
        if records:
            break

    if not records:
        raise ValueError(
            "未能在 Excel 中识别到【姓名】与【社保缴纳地/参保地/地区】列，请检查表头名称（如：姓名、社保缴纳地）。"
        )

    by_name: Dict[str, List[Dict[str, str]]] = {}
    locations_set = set()
    for rec in records:
        by_name.setdefault(rec["name"], []).append(rec)
        locations_set.add(rec["ss_location"])

    return {
        "excel_path": str(excel_path),
        "excel_filename": excel_path.name,
        "sheet_name": used_sheet,
        "matched_columns": matched_cols_desc,
        "total_rows": len(records),
        "by_name": by_name,
        "distinct_locations": sorted(locations_set),
    }


def extract_docx_all_text(docx_path: Path) -> str:
    """Extracts all paragraph and table cell text from a historical .docx resume."""
    try:
        doc = Document(str(docx_path))
    except Exception:
        return ""
    chunks: List[str] = []
    for p in doc.paragraphs:
        if p.text.strip():
            chunks.append(p.text.strip())
    for tbl in doc.tables:
        for row in tbl.rows:
            row_cells = []
            prev_tc = None
            for cell in row.cells:
                if cell._tc is prev_tc:
                    continue
                prev_tc = cell._tc
                t = cell.text.strip().replace("\n", " ")
                if t:
                    row_cells.append(t)
            if row_cells:
                chunks.append(" | ".join(row_cells))
    return clean_extracted_text("\n".join(chunks))


def _match_person_in_excel_map(
    raw_label: str,
    excel_map: Dict[str, Any],
    entry_path: Path,
) -> Optional[Dict[str, Any]]:
    """
    Matches a folder name or resume filename against the parsed Excel `by_name` dictionary.
    Handles names embedded in filenames (e.g. `03_苏文博_项目经理简历.docx` -> `苏文博`)
    and disambiguates duplicate names by checking 18-digit ID number inside the folder if needed!
    """
    by_name: Dict[str, List[Dict[str, str]]] = excel_map.get("by_name", {})
    if not by_name:
        return None

    clean_label = re.sub(r"[（(].*?[)）]", "", raw_label)
    clean_label = re.sub(r"^\d+[_\-.\s]*", "", clean_label).strip()

    candidates: Optional[List[Dict[str, str]]] = None
    matched_person_name = ""

    if clean_label in by_name:
        candidates = by_name[clean_label]
        matched_person_name = clean_label
    else:
        # Check if any known employee name from Excel appears in the folder/file name (longest match first)
        for emp_name in sorted(by_name.keys(), key=len, reverse=True):
            if len(emp_name) >= 2 and emp_name in raw_label:
                candidates = by_name[emp_name]
                matched_person_name = emp_name
                break

    if not candidates:
        return None

    chosen = candidates[0]
    evidence_extra = ""

    # If multiple employees share the exact same name in Excel, disambiguate using ID number inside their files!
    if len(candidates) > 1:
        blob_texts = []
        if entry_path.is_dir():
            for f in sorted(entry_path.rglob("*"))[:5]:
                if f.is_file() and f.suffix.lower() == ".docx":
                    blob_texts.append(extract_docx_all_text(f))
                elif f.is_file() and f.suffix.lower() in SUPPORTED_EXTS:
                    blob_texts.append(extract_file_text_and_boxes(f, check_seal=False)["full_text"])
        elif entry_path.is_file():
            if entry_path.suffix.lower() == ".docx":
                blob_texts.append(extract_docx_all_text(entry_path))
            elif entry_path.suffix.lower() in SUPPORTED_EXTS:
                blob_texts.append(extract_file_text_and_boxes(entry_path, check_seal=False)["full_text"])

        combined = "\n".join(blob_texts).upper()
        for cand in candidates:
            cid = cand.get("id_number", "").upper()
            if cid and (cid in combined or (len(cid) >= 6 and cid[-6:] in combined)):
                chosen = cand
                evidence_extra = f"（同名人员已通过身份证号尾号 {cid[-4:]} 精准区分）"
                break

    return {
        "person_name": matched_person_name,
        "target_region_name": chosen["ss_location"],
        "suggested_entity_name": chosen.get("entity", ""),
        "confidence": "EXCEL_EXACT",
        "evidence": f"命中 Excel《{excel_map['excel_filename']}》社保缴纳地：{chosen['ss_location']}{evidence_extra}",
    }


def _infer_region_from_texts_fallback(
    item_name: str,
    doc_texts: List[Tuple[str, str]],
    regions: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Fallback region detector when no Excel is supplied or a person is absent from Excel."""
    reg_by_id = {int(r["id"]): r for r in regions}

    for r in regions:
        rname = r["region_name"]
        short_city = rname.replace("分公司", "").replace("总部", "").replace("办事处", "").strip()
        if rname in item_name or (len(short_city) >= 2 and short_city in item_name):
            return {
                "target_region_name": rname,
                "suggested_entity_name": r.get("entity_full_name", ""),
                "confidence": "HIGH",
                "evidence": f"文件名/文件夹名含地区词“{short_city or rname}”",
            }

    for fname, txt in doc_texts:
        compact = re.sub(r"[ \t]+", "", txt)
        for pat in [
            r"(?:甲方|用人单位|参保单位名称|参保单位|工作单位|现工作单位|签约单位)(?:[(（][\u4e00-\u9fa5]+[)）])?[:：|]\s*([\u4e00-\u9fa5()（）]{4,38}(?:公司|分公司|办事处)[\u4e00-\u9fa5()（）]{0,12})",
            r"([\u4e00-\u9fa5]{2,20}有限公司[\u4e00-\u9fa5]{2,10}分公司)",
        ]:
            m_ent = re.search(pat, compact)
            if m_ent:
                ent_str = m_ent.group(1).strip()
                rid = match_region_by_employer(ent_str, regions)
                if rid and rid in reg_by_id:
                    return {
                        "target_region_name": reg_by_id[rid]["region_name"],
                        "suggested_entity_name": ent_str,
                        "confidence": "HIGH",
                        "evidence": f"Excel未收录，从《{fname}》识别到单位：{ent_str}",
                    }
                m_bc = re.search(r"有限公司([\u4e00-\u9fa5]{2,6})分公司", ent_str)
                if m_bc:
                    return {
                        "target_region_name": m_bc.group(1),
                        "suggested_entity_name": ent_str,
                        "confidence": "HIGH",
                        "evidence": f"Excel未收录，从《{fname}》识别到分公司：{ent_str}",
                    }

        for pat in [
            r"(?:参保地|社保缴纳地|社保所在地|参保城市|常驻地)[:：|]\s*([\u4e00-\u9fa5]{2,10})",
            r"([\u4e00-\u9fa5]{2,6})市社会保险",
        ]:
            m_loc = re.search(pat, compact)
            if m_loc:
                loc_str = m_loc.group(1).strip()
                for city in CITY_BRANCH_PATTERNS:
                    if city in loc_str:
                        return {
                            "target_region_name": city,
                            "suggested_entity_name": "",
                            "confidence": "MEDIUM",
                            "evidence": f"Excel未收录，从《{fname}》识别到参保城市：{city}",
                        }

    return {
        "target_region_name": "待确认地区",
        "suggested_entity_name": "",
        "confidence": "NONE",
        "evidence": "Excel 名单中未查到该姓名，且文件夹内无分公司/社保线索（归入待确认）",
    }


def _extract_person_name_clean(raw_stem: str) -> str:
    s = re.sub(r"[（(].*?[)）]", "", raw_stem)
    s = re.sub(r"^\d+[_\-.\s]*", "", s)
    s = re.sub(r"[_\-\s]*(个人简历|投标简历|简历表|简历|项目经理|技术负责人|软件工程师|工程师|资料|\d+)+$", "", s).strip()
    return s or raw_stem


def preview_legacy_vault_classification(
    target_root: Path,
    excel_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Dry-run scanner for `D:\\投标人员资料库` (zero files moved during preview!):
    1. If `excel_path` is provided (or auto-discovered inside `target_root/*.xlsx`), loads `姓名 -> 社保缴纳地` fast map!
       (When matched via Excel, no heavy OCR is even needed — 200+ personnel folders preview in < 0.5 seconds!)
    2. Only runs document text fallback for folders/files NOT found in the Excel sheet.
    3. Skips folders that are already regional directories (matching Excel `distinct_locations` or existing `regions`).
    """
    if not target_root.exists() or not target_root.is_dir():
        raise ValueError(f"目标资料库路径不存在：{target_root}")

    # Auto-discover Excel roster inside target_root if excel_path not explicitly specified
    discovered_excels = sorted(
        [
            f
            for f in target_root.iterdir()
            if f.is_file()
            and f.suffix.lower() in {".xlsx", ".xlsm", ".csv"}
            and not f.name.startswith("~$")
        ]
    )
    active_excel = excel_path if (excel_path and excel_path.exists()) else (discovered_excels[0] if discovered_excels else None)

    excel_map: Optional[Dict[str, Any]] = None
    if active_excel:
        excel_map = parse_excel_social_security_map(active_excel)

    with get_conn() as conn:
        regions = [dict(r) for r in conn.execute("SELECT * FROM regions ORDER BY id ASC").fetchall()]

    known_region_dirs = (
        {r["region_name"] for r in regions}
        | (set(excel_map["distinct_locations"]) if excel_map else set())
        | set(CITY_BRANCH_PATTERNS)
        | {"待确认地区"}
    )

    already_classified_dirs: List[str] = []
    plan_items: List[Dict[str, Any]] = []

    for entry in sorted(target_root.iterdir()):
        if entry.name.startswith((".", "_", "~$")) or entry.name in SYSTEM_RESERVED_DIRS:
            continue
        # Skip the Excel roster file itself so we don't move the roster table as a person's resume!
        if active_excel and entry.resolve() == active_excel.resolve():
            continue
        if entry.is_file() and entry.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}:
            continue

        # Skip top-level folders that are ALREADY regional folders (e.g. D:\投标人员资料库\广州\)
        if entry.is_dir() and (
            entry.name in known_region_dirs
            or entry.name.endswith(("分公司", "总部", "办事处", "片区", "省", "市"))
        ):
            already_classified_dirs.append(entry.name)
            continue

        # Case A: Per-person folder (e.g. D:\投标人员资料库\张三\)
        if entry.is_dir():
            file_names = [f.name for f in sorted(entry.rglob("*")) if f.is_file()]
            excel_hit = _match_person_in_excel_map(entry.name, excel_map, entry) if excel_map else None

            if excel_hit:
                plan_items.append(
                    {
                        "source_type": "PERSON_FOLDER",
                        "source_path": str(entry),
                        "source_name": entry.name,
                        "person_name": excel_hit["person_name"],
                        "file_count": len(file_names),
                        "files_preview": file_names[:6],
                        "target_region_name": excel_hit["target_region_name"],
                        "suggested_entity_name": excel_hit["suggested_entity_name"],
                        "confidence": "EXCEL_EXACT",
                        "evidence": excel_hit["evidence"],
                    }
                )
            else:
                # Fallback: inspect .docx / .pdf / images inside folder
                doc_texts: List[Tuple[str, str]] = []
                for f in sorted(entry.rglob("*"))[:6]:
                    if not f.is_file():
                        continue
                    if f.suffix.lower() == ".docx":
                        doc_texts.append((f.name, extract_docx_all_text(f)))
                    elif f.suffix.lower() in SUPPORTED_EXTS:
                        sample_p = {1, 2, 3, 9} if ("合同" in f.name and f.suffix.lower() == ".pdf") else None
                        doc_texts.append((f.name, extract_file_text_and_boxes(f, sample_pages=sample_p)["full_text"]))

                fb = _infer_region_from_texts_fallback(entry.name, doc_texts, regions)
                plan_items.append(
                    {
                        "source_type": "PERSON_FOLDER",
                        "source_path": str(entry),
                        "source_name": entry.name,
                        "person_name": _extract_person_name_clean(entry.name),
                        "file_count": len(file_names),
                        "files_preview": file_names[:6],
                        "target_region_name": fb["target_region_name"],
                        "suggested_entity_name": fb["suggested_entity_name"],
                        "confidence": fb["confidence"],
                        "evidence": fb["evidence"],
                    }
                )

        # Case B: Loose Word/PDF resume sitting directly in D:\投标人员资料库\张三简历.docx
        elif entry.is_file() and entry.suffix.lower() in ({".docx"} | SUPPORTED_EXTS):
            excel_hit = _match_person_in_excel_map(entry.stem, excel_map, entry) if excel_map else None
            if excel_hit:
                plan_items.append(
                    {
                        "source_type": "LOOSE_FILE",
                        "source_path": str(entry),
                        "source_name": entry.name,
                        "person_name": excel_hit["person_name"],
                        "file_count": 1,
                        "files_preview": [entry.name],
                        "target_region_name": excel_hit["target_region_name"],
                        "suggested_entity_name": excel_hit["suggested_entity_name"],
                        "confidence": "EXCEL_EXACT",
                        "evidence": excel_hit["evidence"],
                    }
                )
            else:
                txt = (
                    extract_docx_all_text(entry)
                    if entry.suffix.lower() == ".docx"
                    else extract_file_text_and_boxes(entry)["full_text"]
                )
                # Second chance: check if person's name extracted from resume text hits Excel!
                pname = _extract_person_name_clean(entry.stem)
                m_nm = re.search(r"姓名[:：|\s]+([\u4e00-\u9fa5]{2,4})(?=\s|\||性别|出生|$)", txt)
                if m_nm:
                    pname = m_nm.group(1)
                excel_hit2 = _match_person_in_excel_map(pname, excel_map, entry) if excel_map else None
                if excel_hit2:
                    plan_items.append(
                        {
                            "source_type": "LOOSE_FILE",
                            "source_path": str(entry),
                            "source_name": entry.name,
                            "person_name": excel_hit2["person_name"],
                            "file_count": 1,
                            "files_preview": [entry.name],
                            "target_region_name": excel_hit2["target_region_name"],
                            "suggested_entity_name": excel_hit2["suggested_entity_name"],
                            "confidence": "EXCEL_EXACT",
                            "evidence": excel_hit2["evidence"],
                        }
                    )
                else:
                    fb = _infer_region_from_texts_fallback(entry.stem, [(entry.name, txt)], regions)
                    plan_items.append(
                        {
                            "source_type": "LOOSE_FILE",
                            "source_path": str(entry),
                            "source_name": entry.name,
                            "person_name": pname,
                            "file_count": 1,
                            "files_preview": [entry.name],
                            "target_region_name": fb["target_region_name"],
                            "suggested_entity_name": fb["suggested_entity_name"],
                            "confidence": fb["confidence"],
                            "evidence": fb["evidence"],
                        }
                    )

    summary_by_region: Dict[str, int] = {}
    excel_matched_cnt = 0
    for it in plan_items:
        r = it["target_region_name"]
        summary_by_region[r] = summary_by_region.get(r, 0) + 1
        if it["confidence"] == "EXCEL_EXACT":
            excel_matched_cnt += 1

    return {
        "target_root": str(target_root),
        "excel_info": {
            "used": excel_map is not None,
            "excel_filename": excel_map["excel_filename"] if excel_map else "",
            "sheet_name": excel_map["sheet_name"] if excel_map else "",
            "matched_columns": excel_map["matched_columns"] if excel_map else {},
            "total_excel_rows": excel_map["total_rows"] if excel_map else 0,
            "distinct_locations": excel_map["distinct_locations"] if excel_map else [],
        },
        "already_classified_regions": already_classified_dirs,
        "total_to_migrate": len(plan_items),
        "excel_matched_count": excel_matched_cnt,
        "unmatched_count": sum(1 for x in plan_items if x["confidence"] == "NONE"),
        "summary_by_region": summary_by_region,
        "items": plan_items,
    }


def execute_legacy_vault_migration(
    target_root: Path,
    confirmed_items: List[Dict[str, Any]],
    also_index_to_db: bool = True,
) -> Dict[str, Any]:
    """
    Moves unorganized folders/files into `target_root / <社保缴纳地> / <姓名> /`
    and writes a lossless rollback JSON log under `target_root / .system / migration_logs /`.
    """
    if not target_root.exists():
        raise ValueError(f"目录不存在：{target_root}")

    sys_log_dir = target_root / ".system" / "migration_logs"
    sys_log_dir.mkdir(parents=True, exist_ok=True)

    with get_conn() as conn:
        existing_regions = {
            r["region_name"]: dict(r)
            for r in conn.execute("SELECT * FROM regions").fetchall()
        }

    def ensure_region_record(r_name: str, ent_hint: str = "") -> int:
        r_clean = sanitize_folder_name(r_name)
        if r_clean in existing_regions:
            return int(existing_regions[r_clean]["id"])
        with get_conn() as conn:
            cur = conn.execute(
                "INSERT INTO regions (region_name, entity_full_name, entity_aliases_json) VALUES (?, ?, '[]')",
                (r_clean, ent_hint),
            )
            new_id = cur.lastrowid
        existing_regions[r_clean] = {"id": new_id, "region_name": r_clean, "entity_full_name": ent_hint}
        return int(new_id)

    rollback_moves: List[Dict[str, str]] = []
    migrated_count = 0
    indexed_count = 0

    for item in confirmed_items:
        src = Path(item["source_path"])
        if not src.exists():
            continue
        r_name = sanitize_folder_name(item.get("target_region_name") or "待确认地区")
        p_name = sanitize_folder_name(item.get("person_name") or src.stem)
        reg_id = ensure_region_record(r_name, item.get("suggested_entity_name", ""))

        region_dir = target_root / r_name
        region_dir.mkdir(parents=True, exist_ok=True)

        dest_person_dir = region_dir / p_name
        if item["source_type"] == "PERSON_FOLDER":
            if src.resolve() == dest_person_dir.resolve():
                continue
            idx = 2
            while dest_person_dir.exists():
                dest_person_dir = region_dir / f"{p_name}_{idx}"
                idx += 1
            shutil.move(str(src), str(dest_person_dir))
            rollback_moves.append({"type": "FOLDER", "from": str(src), "to": str(dest_person_dir)})
            migrated_count += 1
        else:
            dest_person_dir.mkdir(parents=True, exist_ok=True)
            dest_file = dest_person_dir / src.name
            idx = 2
            while dest_file.exists():
                dest_file = dest_person_dir / f"{src.stem}_{idx}{src.suffix}"
                idx += 1
            shutil.move(str(src), str(dest_file))
            rollback_moves.append({"type": "FILE", "from": str(src), "to": str(dest_file)})
            migrated_count += 1

        if also_index_to_db and target_root.resolve() == get_vault_root().resolve():
            try:
                with get_conn() as conn:
                    all_regs = [dict(r) for r in conn.execute("SELECT * FROM regions").fetchall()]
                draft = scan_person_folder(dest_person_dir, regions=all_regs, default_region_id=reg_id)
                if draft.get("id_number") and draft.get("id_checksum_ok"):
                    upsert_verified_person(draft)
                    indexed_count += 1
            except Exception:
                pass

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_file = sys_log_dir / f"migration_rollback_{stamp}.json"
    log_file.write_text(
        json.dumps(
            {
                "executed_at": stamp,
                "target_root": str(target_root),
                "moves": rollback_moves,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )

    return {
        "ok": True,
        "migrated_count": migrated_count,
        "indexed_to_db_count": indexed_count,
        "rollback_log_path": str(log_file),
    }


def rollback_legacy_migration(rollback_log_path: Path) -> Dict[str, Any]:
    if not rollback_log_path.exists():
        raise ValueError(f"未找到回滚日志：{rollback_log_path}")
    data = json.loads(rollback_log_path.read_text(encoding="utf-8"))
    restored = 0
    for mv in reversed(data.get("moves", [])):
        cur_p = Path(mv["to"])
        orig_p = Path(mv["from"])
        if cur_p.exists() and not orig_p.exists():
            orig_p.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(cur_p), str(orig_p))
            restored += 1
    return {"ok": True, "restored_count": restored}


def ensure_sample_legacy_unclassified_folder() -> Dict[str, str]:
    """Creates a realistic sample flat directory + Excel `人员社保缴纳地台账.xlsx` simulating `D:\\投标人员资料库`."""
    legacy_dir = BASE_DIR / "示例测试数据" / "模拟D盘旧资料库_未分地区"
    excel_file = legacy_dir / "公司人员社保缴纳地台账.xlsx"

    if not legacy_dir.exists() or not excel_file.exists():
        legacy_dir.mkdir(parents=True, exist_ok=True)

        # Create realistic Excel file with 姓名 + 社保缴纳地 + 身份证号 + 参保单位
        wb = Workbook()
        ws = wb.active
        ws.title = "员工社保台账"
        ws.append(["序号", "姓名", "身份证号码", "社保缴纳地", "参保单位名称"])
        ws.append([1, "苏文博", "440106199104123318", "广州分公司", "深圳市华智数字技术有限公司广州分公司"])
        ws.append([2, "韩雪梅", "110108199309214521", "北京分公司", "深圳市华智数字技术有限公司北京分公司"])
        ws.append([3, "唐振华", "420106199011052714", "武汉分公司", "深圳市华智数字技术有限公司武汉分公司"])
        ws.append([4, "许嘉琪", "440305199706191225", "深圳总部", "深圳市华智数字技术有限公司"])
        wb.save(str(excel_file))

        # 1. Per-person folders
        for pname, title in [("苏文博", "高级工程师"), ("唐振华", "项目经理"), ("许嘉琪", "软件工程师")]:
            pdir = legacy_dir / pname
            pdir.mkdir(parents=True, exist_ok=True)
            d = Document()
            d.add_paragraph(f"{pname} — 历史投标简历（{title}）")
            d.save(str(pdir / f"{pname}简历.docx"))

        # 2. Loose Word resume directly in root
        d2 = Document()
        d2.add_paragraph("姓名：韩雪梅    岗位：技术负责人")
        d2.save(str(legacy_dir / "韩雪梅-技术负责人简历.docx"))

        # 3. One person missing from Excel to demonstrate safe fallback to 待确认地区
        p_miss = legacy_dir / "罗嘉诚"
        p_miss.mkdir(parents=True, exist_ok=True)
        dm = Document()
        dm.add_paragraph("姓名：罗嘉诚（测试不在Excel台账中的旧档案兜底保护）")
        dm.save(str(p_miss / "罗嘉诚简历.docx"))

    return {
        "legacy_dir": str(legacy_dir),
        "legacy_excel": str(excel_file),
    }

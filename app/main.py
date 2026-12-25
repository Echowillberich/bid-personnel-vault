import io
import json
import shutil
import uuid
from datetime import date
from pathlib import Path
from typing import Any, Dict, List, Optional

import fitz  # PyMuPDF
from fastapi import FastAPI, File, Form, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles
from PIL import Image
from pydantic import BaseModel

from .config import (
    BASE_DIR,
    get_vault_root,
    load_boot_settings,
    load_dictionaries,
    save_boot_settings,
    save_dictionaries,
)
from .database import fetch_person_full, get_conn, init_db, list_all_persons
from .legacy_migrator import (
    ensure_sample_legacy_unclassified_folder,
    execute_legacy_vault_migration,
    preview_legacy_vault_classification,
    rollback_legacy_migration,
)
from .ocr_extractor import SUPPORTED_EXTS, scan_person_folder
from .sample_generator import ensure_demo_environment
from .social_security import match_and_box_social_security
from .storage_manager import move_person_to_region, sanitize_folder_name, upsert_verified_person
from .template_engine import (
    OBJECTIVE_FIELD_SYNONYMS,
    analyze_word_template,
    export_project_word_documents,
)
from .verification_engine import (
    export_issues_excel,
    parse_tender_requirements_text,
    scan_expiry_warnings,
    verify_person_against_role,
)

app = FastAPI(
    title="投标人员资料离线核验、地区建库与标书套打系统",
    version="1.0.0",
)

STATIC_DIR = BASE_DIR / "static"
UPLOAD_STAGING_DIR = BASE_DIR / "_upload_staging"
UPLOAD_STAGING_DIR.mkdir(parents=True, exist_ok=True)


@app.on_event("startup")
def on_startup() -> None:
    load_boot_settings()
    init_db()
    load_dictionaries()
    ensure_demo_environment()


# --- Pydantic Request Schemas ---
class RegionPayload(BaseModel):
    region_name: str
    entity_full_name: str = ""
    entity_aliases: List[str] = []


class MoveRegionPayload(BaseModel):
    new_region_id: int


class ParseReqPayload(BaseModel):
    raw_text: str


class ProjectSavePayload(BaseModel):
    id: Optional[int] = None
    project_name: str
    benchmark_date: str
    validity_mode: str = "BENCHMARK_DAY"
    validity_buffer_months: int = 0
    service_end_date: str = ""
    required_region_id: Optional[int] = None
    required_entity_name: str = ""
    template_path: str = ""
    template_config: Dict[str, Any] = {}
    raw_requirements_text: str = ""
    roles: List[Dict[str, Any]] = []


class ScanLocalDirPayload(BaseModel):
    folder_path: str
    project_id: Optional[int] = None
    default_region_id: Optional[int] = None
    default_role_id: Optional[int] = None


class AdmitBatchItemPayload(BaseModel):
    batch_id: int
    item_index: int
    person_data: Dict[str, Any]
    assign_to_project_role_id: Optional[int] = None


class SelectCandidatesPayload(BaseModel):
    selections: List[Dict[str, Any]]


class SocialSecurityLocalPayload(BaseModel):
    social_folder_path: str


class ExportDocxPayload(BaseModel):
    export_separate: bool = True
    template_config_override: Optional[Dict[str, Any]] = None


# --- Overview & Settings Endpoints ---
@app.get("/api/overview")
def get_overview() -> Dict[str, Any]:
    persons = list_all_persons()
    warnings = scan_expiry_warnings(persons, days_horizon=90)
    with get_conn() as conn:
        regions = [dict(r) for r in conn.execute("SELECT * FROM regions ORDER BY id ASC").fetchall()]
        projects_cnt = conn.execute("SELECT COUNT(*) FROM projects").fetchone()[0]

    region_counts: Dict[int, int] = {}
    for p in persons:
        rid = p["region_id"]
        region_counts[rid] = region_counts.get(rid, 0) + 1

    for r in regions:
        r["person_count"] = region_counts.get(r["id"], 0)
        try:
            r["entity_aliases"] = json.loads(r.get("entity_aliases_json") or "[]")
        except Exception:
            r["entity_aliases"] = []

    demo_info = ensure_demo_environment()
    legacy_demo = ensure_sample_legacy_unclassified_folder()
    return {
        "vault_root": str(get_vault_root()),
        "settings": load_boot_settings(),
        "total_persons": len(persons),
        "total_projects": projects_cnt,
        "regions": regions,
        "expiry_warnings": warnings,
        "demo_info": demo_info,
        "legacy_demo": legacy_demo,
        "supported_template_fields": [
            {"key": k, "label": syns[0]} for k, syns in OBJECTIVE_FIELD_SYNONYMS.items()
        ],
    }


@app.get("/api/settings")
def api_get_settings() -> Dict[str, Any]:
    return load_boot_settings()


@app.post("/api/settings")
def api_update_settings(payload: Dict[str, Any]) -> Dict[str, Any]:
    updated = save_boot_settings(payload)
    init_db()
    return updated


# --- Dictionary Endpoints ---
@app.get("/api/dictionaries")
def api_get_dictionaries() -> Dict[str, Any]:
    return load_dictionaries()


@app.post("/api/dictionaries")
def api_save_dictionaries(payload: Dict[str, Dict[str, List[str]]]) -> Dict[str, Any]:
    save_dictionaries(payload)
    return {"ok": True, "dictionaries": payload}


# --- Region Management Endpoints ---
@app.get("/api/regions")
def api_list_regions() -> List[Dict[str, Any]]:
    with get_conn() as conn:
        rows = [dict(r) for r in conn.execute("SELECT * FROM regions ORDER BY id ASC").fetchall()]
        counts = {
            r["region_id"]: r["cnt"]
            for r in conn.execute("SELECT region_id, COUNT(*) AS cnt FROM persons GROUP BY region_id").fetchall()
        }
    for r in rows:
        r["person_count"] = counts.get(r["id"], 0)
        try:
            r["entity_aliases"] = json.loads(r.get("entity_aliases_json") or "[]")
        except Exception:
            r["entity_aliases"] = []
    return rows


@app.post("/api/regions")
def api_create_region(payload: RegionPayload) -> Dict[str, Any]:
    rname = payload.region_name.strip()
    if not rname:
        raise HTTPException(400, "地区名称不能为空")
    with get_conn() as conn:
        try:
            cur = conn.execute(
                "INSERT INTO regions (region_name, entity_full_name, entity_aliases_json) VALUES (?, ?, ?)",
                (
                    rname,
                    payload.entity_full_name.strip(),
                    json.dumps(payload.entity_aliases, ensure_ascii=False),
                ),
            )
            rid = cur.lastrowid
        except Exception as e:
            raise HTTPException(400, f"地区保存失败（可能已存在同名地区）：{e}")
    (get_vault_root() / sanitize_folder_name(rname)).mkdir(parents=True, exist_ok=True)
    return {"id": rid, "region_name": rname, "entity_full_name": payload.entity_full_name}


@app.put("/api/regions/{region_id}")
def api_update_region(region_id: int, payload: RegionPayload) -> Dict[str, Any]:
    with get_conn() as conn:
        old = conn.execute("SELECT * FROM regions WHERE id = ?", (region_id,)).fetchone()
        if not old:
            raise HTTPException(404, "地区不存在")
        old_name = old["region_name"]
        new_name = payload.region_name.strip()
        conn.execute(
            "UPDATE regions SET region_name = ?, entity_full_name = ?, entity_aliases_json = ? WHERE id = ?",
            (
                new_name,
                payload.entity_full_name.strip(),
                json.dumps(payload.entity_aliases, ensure_ascii=False),
                region_id,
            ),
        )
        if old_name != new_name:
            vault_root = get_vault_root()
            old_dir = vault_root / sanitize_folder_name(old_name)
            new_dir = vault_root / sanitize_folder_name(new_name)
            if old_dir.exists() and not new_dir.exists():
                shutil.move(str(old_dir), str(new_dir))
                old_prefix = sanitize_folder_name(old_name) + "/"
                new_prefix = sanitize_folder_name(new_name) + "/"
                for p in conn.execute("SELECT id, folder_rel_path FROM persons WHERE region_id = ?", (region_id,)).fetchall():
                    if p["folder_rel_path"].startswith(old_prefix):
                        conn.execute(
                            "UPDATE persons SET folder_rel_path = ? WHERE id = ?",
                            (new_prefix + p["folder_rel_path"][len(old_prefix):], p["id"]),
                        )
                for a in conn.execute(
                    "SELECT a.id, a.file_rel_path FROM attachments a JOIN persons p ON a.person_id = p.id WHERE p.region_id = ?",
                    (region_id,),
                ).fetchall():
                    if a["file_rel_path"].startswith(old_prefix):
                        conn.execute(
                            "UPDATE attachments SET file_rel_path = ? WHERE id = ?",
                            (new_prefix + a["file_rel_path"][len(old_prefix):], a["id"]),
                        )
    return {"ok": True}


# --- Master Personnel Library Endpoints ---
@app.get("/api/persons")
def api_list_persons(region_id: Optional[int] = None, keyword: str = "") -> List[Dict[str, Any]]:
    return list_all_persons(region_id=region_id, keyword=keyword)


@app.get("/api/persons/{person_id}")
def api_get_person(person_id: int) -> Dict[str, Any]:
    p = fetch_person_full(person_id)
    if not p:
        raise HTTPException(404, "人员不存在")
    return p


@app.post("/api/persons/{person_id}/move-region")
def api_move_person_region(person_id: int, payload: MoveRegionPayload) -> Dict[str, Any]:
    try:
        return move_person_to_region(person_id, payload.new_region_id)
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.put("/api/persons/{person_id}/contract-pages")
def api_update_contract_pages(person_id: int, payload: Dict[str, Any]) -> Dict[str, Any]:
    pages = [int(x) for x in payload.get("extract_pages", [1, 3, 9]) if str(x).isdigit() and int(x) >= 1]
    if not pages:
        pages = [1, 3, 9]
    with get_conn() as conn:
        conn.execute(
            "UPDATE person_contracts SET extract_pages_json = ? WHERE person_id = ? AND is_current = 1",
            (json.dumps(pages), person_id),
        )
    return fetch_person_full(person_id)  # type: ignore


@app.delete("/api/persons/{person_id}")
def api_delete_person(person_id: int) -> Dict[str, Any]:
    full = fetch_person_full(person_id)
    if not full:
        raise HTTPException(404, "未找到该人员")
    with get_conn() as conn:
        conn.execute("DELETE FROM persons WHERE id = ?", (person_id,))
    folder = get_vault_root() / full["folder_rel_path"]
    if folder.exists() and folder != get_vault_root():
        shutil.rmtree(folder, ignore_errors=True)
    return {"ok": True}


# --- Document Page Preview Renderer (100% offline PNG page rendering for split-screen viewer) ---
@app.get("/api/preview/page")
def api_preview_page(
    path: str = Query(..., description="Relative to vault root or absolute staging path"),
    page: int = Query(1, ge=1),
    dpi: int = Query(150, ge=72, le=300),
) -> Response:
    p_obj = Path(path)
    if not p_obj.is_absolute():
        p_obj = get_vault_root() / path
    if not p_obj.exists():
        raise HTTPException(404, f"文件不存在: {path}")

    ext = p_obj.suffix.lower()
    buf = io.BytesIO()
    if ext == ".pdf":
        doc = fitz.open(str(p_obj))
        idx = min(max(0, page - 1), len(doc) - 1)
        pix = doc[idx].get_pixmap(dpi=dpi, alpha=False)
        img_bytes = pix.tobytes("png")
        doc.close()
        return Response(content=img_bytes, media_type="image/png")
    else:
        pil_img = Image.open(p_obj).convert("RGB")
        pil_img.save(buf, format="PNG")
        return Response(content=buf.getvalue(), media_type="image/png")


# --- Word Template Analysis & Project Management ---
@app.post("/api/templates/upload-analyze")
async def api_upload_analyze_template(file: UploadFile = File(...)) -> Dict[str, Any]:
    fname = sanitize_folder_name(file.filename or "template.docx")
    if not fname.lower().endswith(".docx"):
        raise HTTPException(400, "请上传 Word (.docx) 格式的模板文件")
    tpl_dir = get_vault_root() / "_项目工作区" / "_templates"
    tpl_dir.mkdir(parents=True, exist_ok=True)
    dest = tpl_dir / f"{uuid.uuid4().hex[:8]}_{fname}"
    content = await file.read()
    dest.write_bytes(content)
    analysis = analyze_word_template(dest)
    analysis["template_path"] = str(dest)
    return analysis


@app.post("/api/templates/analyze-local")
def api_analyze_local_template(payload: Dict[str, str]) -> Dict[str, Any]:
    p = Path(payload.get("template_path", ""))
    if not p.exists() or p.suffix.lower() != ".docx":
        raise HTTPException(400, f"未找到有效的 .docx 模板文件：{p}")
    analysis = analyze_word_template(p)
    analysis["template_path"] = str(p)
    return analysis


@app.post("/api/projects/parse-requirements")
def api_parse_requirements(payload: ParseReqPayload) -> Dict[str, Any]:
    return parse_tender_requirements_text(payload.raw_text)


def _hydrate_project(project_id: int) -> Dict[str, Any]:
    with get_conn() as conn:
        prow = conn.execute("SELECT * FROM projects WHERE id = ?", (project_id,)).fetchone()
        if not prow:
            raise HTTPException(404, "项目不存在")
        proj = dict(prow)
        try:
            proj["template_config"] = json.loads(proj.get("template_config_json") or "{}")
        except Exception:
            proj["template_config"] = {}

        roles = [
            dict(r)
            for r in conn.execute(
                "SELECT * FROM project_roles WHERE project_id = ? ORDER BY id ASC", (project_id,)
            ).fetchall()
        ]
        for r in roles:
            r["require_full_time"] = bool(r["require_full_time"])
            r["require_degree"] = bool(r["require_degree"])
            r["allowed_majors"] = json.loads(r.get("allowed_majors_json") or "[]")
            r["required_certs"] = json.loads(r.get("required_certs_json") or "[]")
            r["required_docs"] = json.loads(r.get("required_docs_json") or '["ID_CARD","DIPLOMA"]')
        proj["roles"] = roles

        cands = [
            dict(c)
            for r_c in [
                conn.execute(
                    "SELECT * FROM project_candidates WHERE project_id = ? ORDER BY sort_order ASC, id ASC",
                    (project_id,),
                ).fetchall()
            ]
            for c in r_c
        ]
        hydrated_cands = []
        role_name_map = {r["id"]: r["role_name"] for r in roles}
        for c in cands:
            p_full = fetch_person_full(c["person_id"])
            if p_full:
                c["person"] = p_full
                c["role_name"] = role_name_map.get(c["role_id"], "项目成员")
                c["social_security_pages"] = json.loads(c.get("social_security_pages_json") or "[]")
                c["contract_pages_override"] = json.loads(c.get("contract_pages_override_json") or "[]")
                hydrated_cands.append(c)
        proj["selected_candidates"] = hydrated_cands
        return proj


@app.get("/api/projects")
def api_list_projects() -> List[Dict[str, Any]]:
    with get_conn() as conn:
        ids = [r["id"] for r in conn.execute("SELECT id FROM projects ORDER BY id DESC").fetchall()]
    return [_hydrate_project(pid) for pid in ids]


@app.get("/api/projects/{project_id}")
def api_get_project(project_id: int) -> Dict[str, Any]:
    return _hydrate_project(project_id)


@app.post("/api/projects")
def api_save_project(payload: ProjectSavePayload) -> Dict[str, Any]:
    tpl_required_docs = payload.template_config.get("derived_required_docs")
    with get_conn() as conn:
        if payload.id:
            project_id = payload.id
            conn.execute(
                """
                UPDATE projects
                SET project_name = ?, benchmark_date = ?, validity_mode = ?, validity_buffer_months = ?,
                    service_end_date = ?, required_region_id = ?, required_entity_name = ?,
                    template_path = ?, template_config_json = ?, raw_requirements_text = ?
                WHERE id = ?
                """,
                (
                    payload.project_name.strip(),
                    payload.benchmark_date,
                    payload.validity_mode,
                    payload.validity_buffer_months,
                    payload.service_end_date,
                    payload.required_region_id,
                    payload.required_entity_name.strip(),
                    payload.template_path,
                    json.dumps(payload.template_config, ensure_ascii=False),
                    payload.raw_requirements_text,
                    project_id,
                ),
            )
            conn.execute("DELETE FROM project_roles WHERE project_id = ?", (project_id,))
        else:
            cur = conn.execute(
                """
                INSERT INTO projects (
                    project_name, benchmark_date, validity_mode, validity_buffer_months,
                    service_end_date, required_region_id, required_entity_name,
                    template_path, template_config_json, raw_requirements_text
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    payload.project_name.strip(),
                    payload.benchmark_date,
                    payload.validity_mode,
                    payload.validity_buffer_months,
                    payload.service_end_date,
                    payload.required_region_id,
                    payload.required_entity_name.strip(),
                    payload.template_path,
                    json.dumps(payload.template_config, ensure_ascii=False),
                    payload.raw_requirements_text,
                ),
            )
            project_id = cur.lastrowid

        for r in payload.roles:
            r_docs = r.get("required_docs")
            if not r_docs:
                r_docs = tpl_required_docs or ["ID_CARD", "DIPLOMA"]
            conn.execute(
                """
                INSERT INTO project_roles (
                    project_id, role_name, headcount, min_education, require_full_time,
                    require_degree, allowed_majors_json, min_work_years, min_cert_years,
                    required_certs_json, required_docs_json
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    project_id,
                    r.get("role_name", "项目成员"),
                    int(r.get("headcount", 1)),
                    r.get("min_education", "本科"),
                    1 if r.get("require_full_time") else 0,
                    1 if r.get("require_degree") else 0,
                    json.dumps(r.get("allowed_majors", []), ensure_ascii=False),
                    float(r.get("min_work_years", 0)),
                    float(r.get("min_cert_years", 0)),
                    json.dumps(r.get("required_certs", []), ensure_ascii=False),
                    json.dumps(r_docs, ensure_ascii=False),
                ),
            )

    return _hydrate_project(project_id)


@app.post("/api/projects/{project_id}/match-library")
def api_match_library_for_project(project_id: int) -> Dict[str, Any]:
    """
    Screens all Master Library personnel against each role in the project:
    Separates into:
    - `fully_qualified`: Conditions met AND all template-required documents on file
    - `missing_docs_only`: Conditions met (degree/major/years/certs valid!), only missing a specific newly required attachment (e.g. Labor Contract)
    """
    proj = _hydrate_project(project_id)
    all_persons = list_all_persons()
    role_matches = []

    for role in proj["roles"]:
        fully_qualified = []
        missing_docs_only = []
        disqualified = []

        for person in all_persons:
            ver = verify_person_against_role(person, role, proj)
            entry = {
                "person": person,
                "verification": ver,
            }
            if ver["overall_status"] in {"QUALIFIED", "NEEDS_CONFIRM"}:
                fully_qualified.append(entry)
            elif ver["overall_status"] == "MISSING_DOCS":
                missing_docs_only.append(entry)
            else:
                disqualified.append(entry)

        role_matches.append(
            {
                "role": role,
                "fully_qualified": fully_qualified,
                "missing_docs_only": missing_docs_only,
                "disqualified_count": len(disqualified),
            }
        )

    return {
        "project": proj,
        "role_matches": role_matches,
    }


@app.post("/api/projects/{project_id}/select-candidates")
def api_select_project_candidates(project_id: int, payload: SelectCandidatesPayload) -> Dict[str, Any]:
    with get_conn() as conn:
        existing_ss = {
            r["person_id"]: r["social_security_pages_json"]
            for r in conn.execute(
                "SELECT person_id, social_security_pages_json FROM project_candidates WHERE project_id = ?",
                (project_id,),
            ).fetchall()
        }
        conn.execute("DELETE FROM project_candidates WHERE project_id = ?", (project_id,))
        for idx, sel in enumerate(payload.selections, start=1):
            pid = int(sel["person_id"])
            rid = int(sel["role_id"])
            c_pages = sel.get("contract_pages_override") or []
            ss_json = existing_ss.get(pid, "[]")
            conn.execute(
                """
                INSERT INTO project_candidates (
                    project_id, role_id, person_id, match_status,
                    social_security_pages_json, contract_pages_override_json, sort_order
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    project_id,
                    rid,
                    pid,
                    sel.get("match_status", "QUALIFIED"),
                    ss_json,
                    json.dumps(c_pages),
                    idx,
                ),
            )
    return _hydrate_project(project_id)


# --- Batch New Folder Verification & Split-Screen Review Workbench ---
def _discover_person_subfolders(root_folder: Path) -> List[Path]:
    """
    Discovers per-person folders inside an uploaded/local batch directory:
    Supports both:
    - BatchRoot / 张三 / *.jpg  (2 levels)
    - BatchRoot / 深圳总部 / 张三 / *.jpg (3 levels with outer region directory!)
    - Single person folder directly containing images/PDFs
    """
    direct_files = [
        f for f in root_folder.iterdir() if f.is_file() and f.suffix.lower() in SUPPORTED_EXTS
    ]
    if direct_files:
        return [root_folder]

    person_dirs: List[Path] = []
    for child in sorted(root_folder.iterdir()):
        if not child.is_dir() or child.name.startswith(".") or child.name.startswith("_"):
            continue
        child_media = [
            f for f in child.iterdir() if f.is_file() and f.suffix.lower() in SUPPORTED_EXTS
        ]
        if child_media:
            person_dirs.append(child)
        else:
            # Check one level deeper (Region / PersonName /)
            for grand in sorted(child.iterdir()):
                if grand.is_dir() and not grand.name.startswith("."):
                    g_media = [
                        f for f in grand.rglob("*") if f.is_file() and f.suffix.lower() in SUPPORTED_EXTS
                    ]
                    if g_media:
                        person_dirs.append(grand)
    return person_dirs


def _run_batch_scan(
    root_dir: Path,
    project_id: Optional[int],
    default_region_id: Optional[int],
    default_role_id: Optional[int],
) -> Dict[str, Any]:
    with get_conn() as conn:
        regions = [dict(r) for r in conn.execute("SELECT * FROM regions ORDER BY id ASC").fetchall()]
    reg_map = {r["id"]: r for r in regions}

    proj = _hydrate_project(project_id) if project_id else {
        "benchmark_date": date.today().isoformat(),
        "validity_mode": "BENCHMARK_DAY",
        "validity_buffer_months": 0,
        "roles": [],
    }
    roles = proj.get("roles", [])
    target_role = None
    if default_role_id:
        target_role = next((r for r in roles if r["id"] == default_role_id), None)
    if not target_role and roles:
        target_role = roles[0]

    # Check if an HR claims JSON exists in root_dir
    hr_claims_map: Dict[str, Any] = {}
    for jf in root_dir.glob("*.json"):
        try:
            hr_claims_map.update(json.loads(jf.read_text(encoding="utf-8")))
        except Exception:
            pass

    person_folders = _discover_person_subfolders(root_dir)
    if not person_folders:
        raise HTTPException(400, f"在目录 {root_dir} 下未发现包含图片或 PDF 的人员文件夹")

    items: List[Dict[str, Any]] = []
    for p_dir in person_folders:
        hr_claim = hr_claims_map.get(p_dir.name, {})
        draft = scan_person_folder(
            p_dir,
            regions=regions,
            default_region_id=default_region_id,
            hr_claim=hr_claim,
        )
        r_obj = reg_map.get(draft["region_id"], regions[0] if regions else {})
        draft["region_name"] = r_obj.get("region_name", "")
        draft["region_entity_name"] = r_obj.get("entity_full_name", "")
        draft["role_id"] = target_role["id"] if target_role else None
        draft["role_name"] = target_role["role_name"] if target_role else "通用入库核验"
        draft["admitted"] = False

        # Auto-pick best matching role in project if multiple roles exist
        chosen_ver = verify_person_against_role(draft, target_role, proj)
        if not default_role_id and len(roles) > 1 and chosen_ver["overall_status"] != "QUALIFIED":
            for alt_role in roles:
                alt_ver = verify_person_against_role(draft, alt_role, proj)
                if alt_ver["overall_status"] in {"QUALIFIED", "NEEDS_CONFIRM"}:
                    draft["role_id"] = alt_role["id"]
                    draft["role_name"] = alt_role["role_name"]
                    chosen_ver = alt_ver
                    break

        draft["verification"] = chosen_ver
        items.append(draft)

    with get_conn() as conn:
        cur = conn.execute(
            "INSERT INTO verification_batches (project_id, region_id, status, items_json) VALUES (?, ?, 'PENDING_REVIEW', ?)",
            (project_id, default_region_id, json.dumps(items, ensure_ascii=False)),
        )
        batch_id = cur.lastrowid

    return {
        "batch_id": batch_id,
        "project_id": project_id,
        "total_scanned": len(items),
        "qualified_count": sum(1 for x in items if x["verification"]["overall_status"] in {"QUALIFIED", "NEEDS_CONFIRM"}),
        "disqualified_count": sum(1 for x in items if x["verification"]["overall_status"] == "DISQUALIFIED"),
        "items": items,
    }


@app.post("/api/verify/scan-local-dir")
def api_verify_scan_local_dir(payload: ScanLocalDirPayload) -> Dict[str, Any]:
    p = Path(payload.folder_path.strip())
    if not p.exists() or not p.is_dir():
        raise HTTPException(400, f"本地文件夹路径不存在：{p}")
    return _run_batch_scan(
        p,
        project_id=payload.project_id,
        default_region_id=payload.default_region_id,
        default_role_id=payload.default_role_id,
    )


@app.post("/api/verify/upload-folders")
async def api_verify_upload_folders(
    files: List[UploadFile] = File(...),
    relative_paths: str = Form("[]"),
    project_id: Optional[int] = Form(None),
    default_region_id: Optional[int] = Form(None),
    default_role_id: Optional[int] = Form(None),
) -> Dict[str, Any]:
    batch_stage = UPLOAD_STAGING_DIR / f"batch_{uuid.uuid4().hex[:10]}"
    batch_stage.mkdir(parents=True, exist_ok=True)
    try:
        rel_list = json.loads(relative_paths)
    except Exception:
        rel_list = []

    for idx, uf in enumerate(files):
        rel = rel_list[idx] if idx < len(rel_list) and rel_list[idx] else (uf.filename or f"file_{idx}")
        rel_clean = Path(*[sanitize_folder_name(part) for part in Path(rel).parts if part not in {"..", "/", "\\"}])
        dest = batch_stage / rel_clean
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(await uf.read())

    return _run_batch_scan(
        batch_stage,
        project_id=project_id,
        default_region_id=default_region_id,
        default_role_id=default_role_id,
    )


@app.get("/api/verify/{batch_id}")
def api_get_verification_batch(batch_id: int) -> Dict[str, Any]:
    with get_conn() as conn:
        row = conn.execute("SELECT * FROM verification_batches WHERE id = ?", (batch_id,)).fetchone()
        if not row:
            raise HTTPException(404, "核验批次不存在")
    items = json.loads(row["items_json"] or "[]")
    return {
        "batch_id": row["id"],
        "project_id": row["project_id"],
        "items": items,
    }


@app.post("/api/verify/recheck-item")
def api_recheck_draft_item(payload: Dict[str, Any]) -> Dict[str, Any]:
    """Re-evaluates 6-dimension verification rules live as the user edits/corrects fields in the split-screen workbench."""
    person_data = payload["person_data"]
    project_id = payload.get("project_id")
    role_id = payload.get("role_id")

    with get_conn() as conn:
        regions = {r["id"]: dict(r) for r in conn.execute("SELECT * FROM regions").fetchall()}
    r_obj = regions.get(int(person_data.get("region_id") or 1), {})
    person_data["region_name"] = r_obj.get("region_name", "")
    person_data["region_entity_name"] = r_obj.get("entity_full_name", "")

    # Once user explicitly confirms/edits name in workbench, clear cross-doc name mismatch if user checked override
    if payload.get("override_name_consistency"):
        person_data["detected_names_by_doc"] = {"人工复核确认": person_data.get("name", "")}

    proj = _hydrate_project(project_id) if project_id else {
        "benchmark_date": date.today().isoformat(),
        "validity_mode": "BENCHMARK_DAY",
        "validity_buffer_months": 0,
        "roles": [],
    }
    role = next((r for r in proj.get("roles", []) if r["id"] == role_id), None)
    ver = verify_person_against_role(person_data, role, proj)
    person_data["verification"] = ver

    batch_id = payload.get("batch_id")
    item_index = payload.get("item_index")
    if batch_id is not None and item_index is not None:
        with get_conn() as conn:
            brow = conn.execute("SELECT items_json FROM verification_batches WHERE id = ?", (batch_id,)).fetchone()
            if brow:
                items = json.loads(brow["items_json"] or "[]")
                if 0 <= int(item_index) < len(items):
                    items[int(item_index)] = person_data
                    conn.execute(
                        "UPDATE verification_batches SET items_json = ? WHERE id = ?",
                        (json.dumps(items, ensure_ascii=False), batch_id),
                    )
    return person_data


@app.post("/api/verify/admit")
def api_admit_verified_item(payload: AdmitBatchItemPayload) -> Dict[str, Any]:
    with get_conn() as conn:
        brow = conn.execute("SELECT * FROM verification_batches WHERE id = ?", (payload.batch_id,)).fetchone()
        if not brow:
            raise HTTPException(404, "核验批次不存在")
    project_id = brow["project_id"]
    proj = _hydrate_project(project_id) if project_id else {
        "benchmark_date": date.today().isoformat(),
        "validity_mode": "BENCHMARK_DAY",
        "validity_buffer_months": 0,
        "roles": [],
    }
    pdata = payload.person_data
    role_id = payload.assign_to_project_role_id or pdata.get("role_id")
    role = next((r for r in proj.get("roles", []) if r["id"] == role_id), None)

    # Re-run verification guardrail: block hard disqualified candidates from entering Master Library
    ver = verify_person_against_role(pdata, role, proj)
    if ver["overall_status"] == "DISQUALIFIED":
        raise HTTPException(
            400,
            "该人员存在硬性不达标项，已拦截禁止入主库：" + "；".join(ver["hard_errors"]),
        )
    if ver["overall_status"] == "MISSING_DOCS":
        raise HTTPException(
            400,
            "缺少本次模板要求的必交材料，请补齐后再入库：" + "、".join(ver["missing_docs"]),
        )

    saved_person = upsert_verified_person(pdata)

    # Update batch item status & optionally auto-add to current project's selected candidates
    with get_conn() as conn:
        items = json.loads(brow["items_json"] or "[]")
        if 0 <= payload.item_index < len(items):
            items[payload.item_index] = pdata
            items[payload.item_index]["admitted"] = True
            items[payload.item_index]["admitted_person_id"] = saved_person["id"]
            items[payload.item_index]["verification"] = ver
            conn.execute(
                "UPDATE verification_batches SET items_json = ? WHERE id = ?",
                (json.dumps(items, ensure_ascii=False), payload.batch_id),
            )

        if project_id and role_id:
            dup = conn.execute(
                "SELECT id FROM project_candidates WHERE project_id = ? AND person_id = ?",
                (project_id, saved_person["id"]),
            ).fetchone()
            if not dup:
                max_ord = conn.execute(
                    "SELECT COALESCE(MAX(sort_order), 0) FROM project_candidates WHERE project_id = ?",
                    (project_id,),
                ).fetchone()[0]
                conn.execute(
                    """
                    INSERT INTO project_candidates (project_id, role_id, person_id, match_status, sort_order)
                    VALUES (?, ?, ?, 'QUALIFIED', ?)
                    """,
                    (project_id, role_id, saved_person["id"], max_ord + 1),
                )

    return {"ok": True, "person": saved_person}


@app.get("/api/verify/{batch_id}/issues-excel")
def api_export_batch_issues_excel(batch_id: int) -> FileResponse:
    with get_conn() as conn:
        brow = conn.execute("SELECT * FROM verification_batches WHERE id = ?", (batch_id,)).fetchone()
        if not brow:
            raise HTTPException(404, "核验批次不存在")
    items = json.loads(brow["items_json"] or "[]")
    out_dir = get_vault_root() / "_项目工作区" / "_reports"
    out_path = export_issues_excel(items, out_dir / f"核验问题与补件清单_批次{batch_id}.xlsx")
    return FileResponse(
        str(out_path),
        filename=out_path.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# --- Temporary Multi-Person Social Security Matching & Red-Box Extraction ---
def _process_project_social_security(project_id: int, social_folder: Path) -> Dict[str, Any]:
    proj = _hydrate_project(project_id)
    selected = proj["selected_candidates"]
    if not selected:
        raise HTTPException(400, "请先为本项目选定拟派人员，再匹配多人社保证明文件夹")

    work_dir = (
        get_vault_root()
        / "_项目工作区"
        / f"{project_id}_{sanitize_folder_name(proj['project_name'])}"
        / "_temp_social_security"
    )
    target_persons = [c["person"] for c in selected]
    res = match_and_box_social_security(social_folder, target_persons, work_dir)

    # Save temporary image paths on project_candidates (never touches Master Library!)
    img_map = {r["person_id"]: r["output_images"] for r in res["results"]}
    with get_conn() as conn:
        for pid, imgs in img_map.items():
            conn.execute(
                "UPDATE project_candidates SET social_security_pages_json = ? WHERE project_id = ? AND person_id = ?",
                (json.dumps(imgs, ensure_ascii=False), project_id, pid),
            )
    return res


@app.post("/api/projects/{project_id}/social-security/local")
def api_match_social_security_local(project_id: int, payload: SocialSecurityLocalPayload) -> Dict[str, Any]:
    p = Path(payload.social_folder_path.strip())
    if not p.exists() or not p.is_dir():
        raise HTTPException(400, f"未找到该社保文件夹路径：{p}")
    return _process_project_social_security(project_id, p)


@app.post("/api/projects/{project_id}/social-security/upload")
async def api_match_social_security_upload(
    project_id: int,
    files: List[UploadFile] = File(...),
) -> Dict[str, Any]:
    stage_ss = UPLOAD_STAGING_DIR / f"ss_{project_id}_{uuid.uuid4().hex[:8]}"
    stage_ss.mkdir(parents=True, exist_ok=True)
    for idx, uf in enumerate(files):
        dest = stage_ss / sanitize_folder_name(uf.filename or f"ss_{idx}.pdf")
        dest.write_bytes(await uf.read())
    return _process_project_social_security(project_id, stage_ss)


# --- Final Word Bid Document Export ---
@app.post("/api/projects/{project_id}/export-docx")
def api_export_project_docx(project_id: int, payload: ExportDocxPayload) -> Dict[str, Any]:
    proj = _hydrate_project(project_id)
    selected = proj["selected_candidates"]
    if not selected:
        raise HTTPException(400, "本项目尚未选定任何拟派人员")

    tpl_path_str = proj.get("template_path") or ""
    if not tpl_path_str or not Path(tpl_path_str).exists():
        # Fallback to demo sample template if user didn't upload a custom template
        demo = ensure_demo_environment()
        tpl_path = Path(demo["sample_template_path"])
        tpl_cfg = analyze_word_template(tpl_path)
    else:
        tpl_path = Path(tpl_path_str)
        tpl_cfg = payload.template_config_override or proj.get("template_config") or analyze_word_template(tpl_path)

    out_dir = (
        get_vault_root()
        / "_项目工作区"
        / f"{project_id}_{sanitize_folder_name(proj['project_name'])}"
    )

    bundle = []
    for c in selected:
        bundle.append(
            {
                "person": c["person"],
                "role_name": c["role_name"],
                "contract_pages_override": c.get("contract_pages_override") or None,
                "social_security_images": c.get("social_security_pages") or [],
            }
        )

    exp_res = export_project_word_documents(
        template_path=tpl_path,
        template_cfg=tpl_cfg,
        candidates_bundle=bundle,
        benchmark_date_str=proj["benchmark_date"],
        output_dir=out_dir,
        export_separate=payload.export_separate,
    )
    return exp_res


@app.post("/api/legacy/upload-excel")
async def api_legacy_upload_excel(file: UploadFile = File(...)) -> Dict[str, Any]:
    fname = sanitize_folder_name(file.filename or "roster.xlsx")
    dest = UPLOAD_STAGING_DIR / f"excel_{uuid.uuid4().hex[:8]}_{fname}"
    dest.write_bytes(await file.read())
    return {"excel_path": str(dest), "filename": fname}


@app.post("/api/legacy/preview")
def api_legacy_preview(payload: Dict[str, Any]) -> Dict[str, Any]:
    target_str = (payload.get("target_root") or "").strip()
    excel_str = (payload.get("excel_path") or "").strip()
    if not target_str:
        raise HTTPException(400, "请输入要整理的旧资料库路径（例如 D:\\投标人员资料库）")
    try:
        return preview_legacy_vault_classification(
            Path(target_str),
            excel_path=Path(excel_str) if excel_str else None,
        )
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post("/api/legacy/execute")
def api_legacy_execute(payload: Dict[str, Any]) -> Dict[str, Any]:
    target_str = (payload.get("target_root") or "").strip()
    items = payload.get("items") or []
    set_as_vault_root = bool(payload.get("set_as_vault_root", False))
    if not target_str or not items:
        raise HTTPException(400, "缺少目标目录或待归类人员清单")
    try:
        target_p = Path(target_str)
        if set_as_vault_root:
            save_boot_settings({"vault_root": str(target_p)})
            init_db()
        return execute_legacy_vault_migration(
            target_p,
            confirmed_items=items,
            also_index_to_db=True,
        )
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post("/api/legacy/rollback")
def api_legacy_rollback(payload: Dict[str, str]) -> Dict[str, Any]:
    log_str = (payload.get("rollback_log_path") or "").strip()
    if not log_str:
        raise HTTPException(400, "缺少回滚日志路径")
    try:
        return rollback_legacy_migration(Path(log_str))
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.get("/api/download")
def api_download_generated_file(path: str = Query(...)) -> FileResponse:
    p = Path(path)
    if not p.exists() or not p.is_file():
        raise HTTPException(404, "待下载文件不存在")
    return FileResponse(str(p), filename=p.name)


# Mount static frontend last
STATIC_DIR.mkdir(parents=True, exist_ok=True)
app.mount("/", StaticFiles(directory=str(STATIC_DIR), html=True), name="static")

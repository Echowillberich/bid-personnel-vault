import hashlib
import json
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from .config import DOC_CATEGORY_SUBFOLDERS, EDU_LEVEL_RANK, get_vault_root
from .database import create_db_backup, fetch_person_full, get_conn


def sanitize_folder_name(raw: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", raw.strip())
    return cleaned or "未命名"


def compute_sha256(file_path: Path) -> str:
    h = hashlib.sha256()
    with open(file_path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def ensure_region_folder(region_name: str) -> Path:
    root = get_vault_root()
    r_dir = root / sanitize_folder_name(region_name)
    r_dir.mkdir(parents=True, exist_ok=True)
    return r_dir


def resolve_person_folder(region_name: str, person_name: str, id_number: str) -> Path:
    """
    Physical layout: 资料库 / 地区 / 姓名 /
    Only appends _身份证后4位 when another person with the same name already exists in that region.
    """
    region_dir = ensure_region_folder(region_name)
    clean_name = sanitize_folder_name(person_name)
    candidate = region_dir / clean_name

    if candidate.exists():
        profile_file = candidate / "profile.json"
        if profile_file.exists():
            try:
                existing_meta = json.loads(profile_file.read_text(encoding="utf-8"))
                if existing_meta.get("id_number") and existing_meta.get("id_number") != id_number:
                    suffix = id_number[-4:] if len(id_number) >= 4 else "DUP"
                    candidate = region_dir / f"{clean_name}_{suffix}"
            except Exception:
                pass
        else:
            # Check in DB if another id_number owns this folder_rel_path
            rel_str = candidate.relative_to(get_vault_root()).as_posix()
            with get_conn() as conn:
                row = conn.execute(
                    "SELECT id_number FROM persons WHERE folder_rel_path = ?", (rel_str,)
                ).fetchone()
                if row and row["id_number"] != id_number:
                    suffix = id_number[-4:] if len(id_number) >= 4 else "DUP"
                    candidate = region_dir / f"{clean_name}_{suffix}"

    candidate.mkdir(parents=True, exist_ok=True)
    for sub in ["01_身份证", "02_学历学位", "03_劳动合同", "04_职称与资格证", "99_历史归档"]:
        (candidate / sub).mkdir(parents=True, exist_ok=True)
    return candidate


def compute_completeness_mask(person_dict: Dict[str, Any]) -> Dict[str, Any]:
    active_atts = [a for a in person_dict.get("attachments", []) if not a.get("is_archived")]
    doc_types = {a["doc_type"] for a in active_atts}
    has_id_front = "ID_FRONT" in doc_types or "ID_CARD" in doc_types
    has_id_back = "ID_BACK" in doc_types or "ID_CARD" in doc_types
    has_diploma = "DIPLOMA" in doc_types or "CHSI" in doc_types or bool(person_dict.get("educations"))
    has_degree = "DEGREE" in doc_types or any(
        bool(e.get("degree_name") and e.get("degree_name") != "无学位")
        for e in person_dict.get("educations", [])
    )
    has_contract = "CONTRACT" in doc_types or any(
        c.get("is_current") for c in person_dict.get("contracts", [])
    )
    cert_names = [
        c["cert_name"]
        for c in person_dict.get("certificates", [])
        if c.get("is_current") and c.get("cert_name")
    ]
    return {
        "id_card": has_id_front and has_id_back,
        "id_front": has_id_front,
        "id_back": has_id_back,
        "diploma": has_diploma,
        "degree": has_degree,
        "contract": has_contract,
        "certificates": cert_names,
        "has_certificate": len(cert_names) > 0,
    }


def sync_profile_json(person_id: int) -> None:
    full = fetch_person_full(person_id)
    if not full:
        return
    vault_root = get_vault_root()
    folder_path = vault_root / full["folder_rel_path"]
    folder_path.mkdir(parents=True, exist_ok=True)

    completeness = compute_completeness_mask(full)
    with get_conn() as conn:
        conn.execute(
            "UPDATE persons SET completeness_mask_json = ?, updated_at = datetime('now', 'localtime') WHERE id = ?",
            (json.dumps(completeness, ensure_ascii=False), person_id),
        )
    full["completeness"] = completeness
    profile_path = folder_path / "profile.json"
    profile_path.write_text(json.dumps(full, ensure_ascii=False, indent=2), encoding="utf-8")


def upsert_verified_person(payload: Dict[str, Any]) -> Dict[str, Any]:
    """
    Admits or merges a verified person into the Master Library keyed by id_number.
    - Copies source files into 资料库/地区/姓名/01..04_*
    - Archives superseded contracts/IDs into 99_历史归档/
    - Dual-writes SQLite + profile.json
    """
    create_db_backup()
    vault_root = get_vault_root()
    id_number = payload["id_number"].strip().upper()
    name = payload["name"].strip()
    region_id = int(payload["region_id"])

    with get_conn() as conn:
        r_row = conn.execute("SELECT * FROM regions WHERE id = ?", (region_id,)).fetchone()
        if not r_row:
            raise ValueError(f"未找到指定的地区 ID: {region_id}")
        region_name = r_row["region_name"]

        existing = conn.execute(
            "SELECT * FROM persons WHERE id_number = ?", (id_number,)
        ).fetchone()

    person_dir = resolve_person_folder(region_name, name, id_number)
    folder_rel_path = person_dir.relative_to(vault_root).as_posix()

    # Determine highest education & earliest graduation date
    edus: List[Dict[str, Any]] = payload.get("educations", [])
    highest_edu = payload.get("highest_education", "")
    earliest_grad = payload.get("earliest_grad_date", "")
    if edus:
        sorted_by_rank = sorted(
            edus, key=lambda e: EDU_LEVEL_RANK.get(e.get("edu_level", ""), 0), reverse=True
        )
        highest_edu = sorted_by_rank[0].get("edu_level", highest_edu)
        grad_dates = [e["grad_date"] for e in edus if e.get("grad_date")]
        if grad_dates:
            earliest_grad = min(grad_dates)

    with get_conn() as conn:
        if existing:
            person_id = existing["id"]
            old_rel_path = existing["folder_rel_path"]
            # If region changed during re-admission, migrate physical folder first
            if old_rel_path and old_rel_path != folder_rel_path:
                old_abs = vault_root / old_rel_path
                if old_abs.exists() and old_abs != person_dir:
                    for item in old_abs.iterdir():
                        dest_item = person_dir / item.name
                        if item.is_dir():
                            dest_item.mkdir(parents=True, exist_ok=True)
                            for sub_f in item.iterdir():
                                shutil.move(str(sub_f), str(dest_item / sub_f.name))
                        else:
                            shutil.move(str(item), str(dest_item))
                    shutil.rmtree(old_abs, ignore_errors=True)
                    # Update existing attachment relative paths
                    old_atts = conn.execute(
                        "SELECT id, file_rel_path FROM attachments WHERE person_id = ?",
                        (person_id,),
                    ).fetchall()
                    for oa in old_atts:
                        if oa["file_rel_path"].startswith(old_rel_path):
                            updated_rel = folder_rel_path + oa["file_rel_path"][len(old_rel_path):]
                            conn.execute(
                                "UPDATE attachments SET file_rel_path = ? WHERE id = ?",
                                (updated_rel, oa["id"]),
                            )

            conn.execute(
                """
                UPDATE persons
                SET name = ?, gender = ?, birth_date = ?, id_valid_from = ?, id_valid_until = ?,
                    id_is_permanent = ?, region_id = ?, folder_rel_path = ?,
                    highest_education = COALESCE(NULLIF(?, ''), highest_education),
                    earliest_grad_date = COALESCE(NULLIF(?, ''), earliest_grad_date),
                    notes = COALESCE(NULLIF(?, ''), notes),
                    updated_at = datetime('now', 'localtime')
                WHERE id = ?
                """,
                (
                    name,
                    payload.get("gender", existing["gender"]),
                    payload.get("birth_date", existing["birth_date"]),
                    payload.get("id_valid_from", existing["id_valid_from"]),
                    payload.get("id_valid_until", existing["id_valid_until"]),
                    1 if payload.get("id_is_permanent") else 0,
                    region_id,
                    folder_rel_path,
                    highest_edu,
                    earliest_grad,
                    payload.get("notes", ""),
                    person_id,
                ),
            )
        else:
            cur = conn.execute(
                """
                INSERT INTO persons (
                    id_number, name, gender, birth_date, id_valid_from, id_valid_until,
                    id_is_permanent, region_id, folder_rel_path, highest_education,
                    earliest_grad_date, notes
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    id_number,
                    name,
                    payload.get("gender", ""),
                    payload.get("birth_date", ""),
                    payload.get("id_valid_from", ""),
                    payload.get("id_valid_until", ""),
                    1 if payload.get("id_is_permanent") else 0,
                    region_id,
                    folder_rel_path,
                    highest_edu,
                    earliest_grad,
                    payload.get("notes", ""),
                ),
            )
            person_id = cur.lastrowid

        # Upsert educations
        if edus:
            conn.execute("DELETE FROM person_educations WHERE person_id = ?", (person_id,))
            for edu in edus:
                conn.execute(
                    """
                    INSERT INTO person_educations (
                        person_id, edu_level, degree_name, major_raw, is_full_time,
                        school_name, grad_date, cert_no, has_chsi_proof
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        person_id,
                        edu.get("edu_level", ""),
                        edu.get("degree_name", ""),
                        edu.get("major_raw", ""),
                        1 if edu.get("is_full_time", True) else 0,
                        edu.get("school_name", ""),
                        edu.get("grad_date", ""),
                        edu.get("cert_no", ""),
                        1 if edu.get("has_chsi_proof") else 0,
                    ),
                )

        # Upsert contracts (mark old active contract as historical if new contract incoming)
        contracts = payload.get("contracts", [])
        if contracts:
            conn.execute(
                "UPDATE person_contracts SET is_current = 0 WHERE person_id = ?", (person_id,)
            )
            for c in contracts:
                conn.execute(
                    """
                    INSERT INTO person_contracts (
                        person_id, employer_name, start_date, end_date, is_open_ended,
                        seal_detect_score, seal_human_confirmed, extract_pages_json, is_current
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1)
                    """,
                    (
                        person_id,
                        c.get("employer_name", ""),
                        c.get("start_date", ""),
                        c.get("end_date", ""),
                        1 if c.get("is_open_ended") else 0,
                        float(c.get("seal_detect_score", 0.0)),
                        1 if c.get("seal_human_confirmed") else 0,
                        json.dumps(c.get("extract_pages", [1, 3, 9])),
                    ),
                )

        # Upsert certificates (merge by cert_name + cert_no)
        certs = payload.get("certificates", [])
        for cert in certs:
            if not cert.get("cert_name"):
                continue
            dup_cert = conn.execute(
                "SELECT id FROM person_certificates WHERE person_id = ? AND cert_name = ? AND cert_no = ?",
                (person_id, cert.get("cert_name", ""), cert.get("cert_no", "")),
            ).fetchone()
            if dup_cert:
                conn.execute(
                    """
                    UPDATE person_certificates
                    SET cert_level = ?, cert_major = ?, issue_date = ?, valid_until = ?,
                        is_permanent = ?, is_current = 1
                    WHERE id = ?
                    """,
                    (
                        cert.get("cert_level", ""),
                        cert.get("cert_major", ""),
                        cert.get("issue_date", ""),
                        cert.get("valid_until", ""),
                        1 if cert.get("is_permanent", True) else 0,
                        dup_cert["id"],
                    ),
                )
            else:
                conn.execute(
                    """
                    INSERT INTO person_certificates (
                        person_id, cert_category, cert_name, cert_level, cert_major,
                        cert_no, issue_date, valid_until, is_permanent, is_current
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 1)
                    """,
                    (
                        person_id,
                        cert.get("cert_category", "职称/资格证"),
                        cert.get("cert_name", ""),
                        cert.get("cert_level", ""),
                        cert.get("cert_major", ""),
                        cert.get("cert_no", ""),
                        cert.get("issue_date", ""),
                        cert.get("valid_until", ""),
                        1 if cert.get("is_permanent", True) else 0,
                    ),
                )

        # Copy & register incoming attachments, archiving superseded single-instance docs (ID/Contract)
        incoming_atts = payload.get("attachments", [])
        incoming_types = {a["doc_type"] for a in incoming_atts if a.get("source_path")}
        single_slot_types = {"ID_FRONT", "ID_BACK", "ID_CARD", "CONTRACT"} & incoming_types

        if single_slot_types and existing:
            placeholders = ",".join("?" for _ in single_slot_types)
            old_rows = conn.execute(
                f"SELECT * FROM attachments WHERE person_id = ? AND is_archived = 0 AND doc_type IN ({placeholders})",
                [person_id, *single_slot_types],
            ).fetchall()
            for orow in old_rows:
                old_file = vault_root / orow["file_rel_path"]
                incoming_hashes = {
                    compute_sha256(Path(a["source_path"]))
                    for a in incoming_atts
                    if a.get("source_path") and Path(a["source_path"]).exists()
                }
                if orow["sha256"] in incoming_hashes:
                    continue
                if old_file.exists():
                    stamp = datetime.now().strftime("%Y%m%d%H%M%S")
                    arch_dest = person_dir / "99_历史归档" / f"{stamp}_{old_file.name}"
                    shutil.move(str(old_file), str(arch_dest))
                    arch_rel = arch_dest.relative_to(vault_root).as_posix()
                    conn.execute(
                        "UPDATE attachments SET is_archived = 1, file_rel_path = ? WHERE id = ?",
                        (arch_rel, orow["id"]),
                    )

        for att in incoming_atts:
            src_str = att.get("source_path")
            if not src_str:
                continue
            src_path = Path(src_str)
            if not src_path.exists():
                continue
            sha = compute_sha256(src_path)
            already = conn.execute(
                "SELECT id FROM attachments WHERE person_id = ? AND sha256 = ? AND is_archived = 0",
                (person_id, sha),
            ).fetchone()
            if already:
                continue

            doc_type = att.get("doc_type", "CERT")
            sub_dir_name = DOC_CATEGORY_SUBFOLDERS.get(doc_type, "04_职称与资格证")
            target_sub = person_dir / sub_dir_name
            target_sub.mkdir(parents=True, exist_ok=True)

            std_label = {
                "ID_FRONT": "身份证_正面",
                "ID_BACK": "身份证_反面",
                "ID_CARD": "身份证_正反面",
                "DIPLOMA": "毕业证",
                "DEGREE": "学位证",
                "CHSI": "学信网学历证明",
                "CONTRACT": "劳动合同",
                "CERT": sanitize_folder_name(att.get("label") or src_path.stem),
            }.get(doc_type, sanitize_folder_name(src_path.stem))

            dest_file = target_sub / f"{std_label}{src_path.suffix.lower()}"
            idx = 2
            while dest_file.exists() and compute_sha256(dest_file) != sha:
                dest_file = target_sub / f"{std_label}_{idx}{src_path.suffix.lower()}"
                idx += 1
            if not dest_file.exists():
                shutil.copy2(src_path, dest_file)

            rel_file = dest_file.relative_to(vault_root).as_posix()
            conn.execute(
                """
                INSERT INTO attachments (
                    person_id, doc_type, file_rel_path, original_filename,
                    sha256, page_count, ocr_cache_json, is_archived
                ) VALUES (?, ?, ?, ?, ?, ?, ?, 0)
                """,
                (
                    person_id,
                    doc_type,
                    rel_file,
                    src_path.name,
                    sha,
                    int(att.get("page_count", 1)),
                    json.dumps(att.get("ocr_cache", {}), ensure_ascii=False),
                ),
            )

    sync_profile_json(person_id)
    result = fetch_person_full(person_id)
    if not result:
        raise RuntimeError("人员入库后读取失败")
    return result


def move_person_to_region(person_id: int, new_region_id: int) -> Dict[str, Any]:
    """Atomically moves a person's physical directory across regional folders and updates SQLite."""
    vault_root = get_vault_root()
    with get_conn() as conn:
        p_row = conn.execute("SELECT * FROM persons WHERE id = ?", (person_id,)).fetchone()
        if not p_row:
            raise ValueError("未找到该人员档案")
        r_row = conn.execute("SELECT * FROM regions WHERE id = ?", (new_region_id,)).fetchone()
        if not r_row:
            raise ValueError("目标地区不存在")

        if p_row["region_id"] == new_region_id:
            return fetch_person_full(person_id)  # type: ignore

        old_rel = p_row["folder_rel_path"]
        old_abs = vault_root / old_rel
        new_region_dir = ensure_region_folder(r_row["region_name"])
        base_name = sanitize_folder_name(p_row["name"])
        new_abs = new_region_dir / base_name
        if new_abs.exists() and new_abs != old_abs:
            suffix = p_row["id_number"][-4:] if len(p_row["id_number"]) >= 4 else str(person_id)
            new_abs = new_region_dir / f"{base_name}_{suffix}"

        if old_abs.exists() and old_abs != new_abs:
            shutil.move(str(old_abs), str(new_abs))
        else:
            new_abs.mkdir(parents=True, exist_ok=True)

        new_rel = new_abs.relative_to(vault_root).as_posix()
        conn.execute(
            "UPDATE persons SET region_id = ?, folder_rel_path = ?, updated_at = datetime('now', 'localtime') WHERE id = ?",
            (new_region_id, new_rel, person_id),
        )
        atts = conn.execute(
            "SELECT id, file_rel_path FROM attachments WHERE person_id = ?", (person_id,)
        ).fetchall()
        for a in atts:
            if a["file_rel_path"].startswith(old_rel):
                updated_path = new_rel + a["file_rel_path"][len(old_rel):]
                conn.execute(
                    "UPDATE attachments SET file_rel_path = ? WHERE id = ?",
                    (updated_path, a["id"]),
                )

    sync_profile_json(person_id)
    return fetch_person_full(person_id)  # type: ignore

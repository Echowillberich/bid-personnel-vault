import json
import shutil
import sqlite3
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Generator, List, Optional

from .config import get_system_dir, load_boot_settings


def get_db_path() -> Path:
    return get_system_dir() / "vault.db"


@contextmanager
def get_conn() -> Generator[sqlite3.Connection, None, None]:
    db_path = get_db_path()
    conn = sqlite3.connect(str(db_path), timeout=30.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA foreign_keys=ON;")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def create_db_backup() -> Optional[Path]:
    db_path = get_db_path()
    if not db_path.exists():
        return None
    backup_dir = get_system_dir() / "backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = backup_dir / f"vault_{stamp}.db"
    shutil.copy2(db_path, dest)
    # Rolling keep latest 10 backups
    backups = sorted(backup_dir.glob("vault_*.db"), key=lambda p: p.stat().st_mtime)
    for old_b in backups[:-10]:
        try:
            old_b.unlink()
        except OSError:
            pass
    return dest


def init_db() -> None:
    with get_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS regions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                region_name TEXT NOT NULL UNIQUE,
                entity_full_name TEXT NOT NULL DEFAULT '',
                entity_aliases_json TEXT NOT NULL DEFAULT '[]',
                created_at TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
            );

            CREATE TABLE IF NOT EXISTS persons (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                id_number TEXT NOT NULL UNIQUE,
                name TEXT NOT NULL,
                gender TEXT NOT NULL DEFAULT '',
                birth_date TEXT NOT NULL DEFAULT '',
                id_valid_from TEXT NOT NULL DEFAULT '',
                id_valid_until TEXT NOT NULL DEFAULT '',
                id_is_permanent INTEGER NOT NULL DEFAULT 0,
                region_id INTEGER NOT NULL,
                folder_rel_path TEXT NOT NULL DEFAULT '',
                highest_education TEXT NOT NULL DEFAULT '',
                earliest_grad_date TEXT NOT NULL DEFAULT '',
                completeness_mask_json TEXT NOT NULL DEFAULT '{}',
                notes TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL DEFAULT (datetime('now', 'localtime')),
                FOREIGN KEY (region_id) REFERENCES regions(id)
            );

            CREATE TABLE IF NOT EXISTS person_educations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                person_id INTEGER NOT NULL,
                edu_level TEXT NOT NULL DEFAULT '',
                degree_name TEXT NOT NULL DEFAULT '',
                major_raw TEXT NOT NULL DEFAULT '',
                is_full_time INTEGER NOT NULL DEFAULT 1,
                school_name TEXT NOT NULL DEFAULT '',
                grad_date TEXT NOT NULL DEFAULT '',
                cert_no TEXT NOT NULL DEFAULT '',
                has_chsi_proof INTEGER NOT NULL DEFAULT 0,
                FOREIGN KEY (person_id) REFERENCES persons(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS person_contracts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                person_id INTEGER NOT NULL,
                employer_name TEXT NOT NULL DEFAULT '',
                start_date TEXT NOT NULL DEFAULT '',
                end_date TEXT NOT NULL DEFAULT '',
                is_open_ended INTEGER NOT NULL DEFAULT 0,
                seal_detect_score REAL NOT NULL DEFAULT 0.0,
                seal_human_confirmed INTEGER NOT NULL DEFAULT 0,
                extract_pages_json TEXT NOT NULL DEFAULT '[1, 3, 9]',
                is_current INTEGER NOT NULL DEFAULT 1,
                FOREIGN KEY (person_id) REFERENCES persons(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS person_certificates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                person_id INTEGER NOT NULL,
                cert_category TEXT NOT NULL DEFAULT '职称/资格证',
                cert_name TEXT NOT NULL DEFAULT '',
                cert_level TEXT NOT NULL DEFAULT '',
                cert_major TEXT NOT NULL DEFAULT '',
                cert_no TEXT NOT NULL DEFAULT '',
                issue_date TEXT NOT NULL DEFAULT '',
                valid_until TEXT NOT NULL DEFAULT '',
                is_permanent INTEGER NOT NULL DEFAULT 1,
                is_current INTEGER NOT NULL DEFAULT 1,
                FOREIGN KEY (person_id) REFERENCES persons(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS attachments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                person_id INTEGER NOT NULL,
                doc_type TEXT NOT NULL,
                ref_record_id INTEGER,
                file_rel_path TEXT NOT NULL,
                original_filename TEXT NOT NULL DEFAULT '',
                sha256 TEXT NOT NULL DEFAULT '',
                page_count INTEGER NOT NULL DEFAULT 1,
                ocr_cache_json TEXT NOT NULL DEFAULT '{}',
                is_archived INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL DEFAULT (datetime('now', 'localtime')),
                FOREIGN KEY (person_id) REFERENCES persons(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS projects (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                project_name TEXT NOT NULL,
                benchmark_date TEXT NOT NULL,
                validity_mode TEXT NOT NULL DEFAULT 'BENCHMARK_DAY',
                validity_buffer_months INTEGER NOT NULL DEFAULT 0,
                service_end_date TEXT NOT NULL DEFAULT '',
                required_region_id INTEGER,
                required_entity_name TEXT NOT NULL DEFAULT '',
                template_path TEXT NOT NULL DEFAULT '',
                template_config_json TEXT NOT NULL DEFAULT '{}',
                raw_requirements_text TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
            );

            CREATE TABLE IF NOT EXISTS project_roles (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                project_id INTEGER NOT NULL,
                role_name TEXT NOT NULL,
                headcount INTEGER NOT NULL DEFAULT 1,
                min_education TEXT NOT NULL DEFAULT '本科',
                require_full_time INTEGER NOT NULL DEFAULT 0,
                require_degree INTEGER NOT NULL DEFAULT 0,
                allowed_majors_json TEXT NOT NULL DEFAULT '[]',
                min_work_years REAL NOT NULL DEFAULT 0,
                min_cert_years REAL NOT NULL DEFAULT 0,
                required_certs_json TEXT NOT NULL DEFAULT '[]',
                required_docs_json TEXT NOT NULL DEFAULT '["ID_CARD", "DIPLOMA"]',
                FOREIGN KEY (project_id) REFERENCES projects(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS project_candidates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                project_id INTEGER NOT NULL,
                role_id INTEGER NOT NULL,
                person_id INTEGER NOT NULL,
                match_status TEXT NOT NULL DEFAULT 'QUALIFIED',
                missing_docs_json TEXT NOT NULL DEFAULT '[]',
                social_security_pages_json TEXT NOT NULL DEFAULT '[]',
                contract_pages_override_json TEXT NOT NULL DEFAULT '[]',
                sort_order INTEGER NOT NULL DEFAULT 0,
                FOREIGN KEY (project_id) REFERENCES projects(id) ON DELETE CASCADE,
                FOREIGN KEY (role_id) REFERENCES project_roles(id) ON DELETE CASCADE,
                FOREIGN KEY (person_id) REFERENCES persons(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS verification_batches (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                project_id INTEGER,
                region_id INTEGER,
                status TEXT NOT NULL DEFAULT 'PENDING_REVIEW',
                items_json TEXT NOT NULL DEFAULT '[]',
                created_at TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
            );
            """
        )

        # Seed default regions if empty
        cnt = conn.execute("SELECT COUNT(*) FROM regions").fetchone()[0]
        if cnt == 0:
            base_co = load_boot_settings().get(
                "company_default_name", "深圳市华智数字技术有限公司"
            )
            default_regions = [
                ("深圳总部", base_co, json.dumps([base_co, "华智数字总部"], ensure_ascii=False)),
                (
                    "广州分公司",
                    f"{base_co}广州分公司",
                    json.dumps([f"{base_co}广州分公司", "广州分部"], ensure_ascii=False),
                ),
                (
                    "北京分公司",
                    f"{base_co}北京分公司",
                    json.dumps([f"{base_co}北京分公司", "北京分部"], ensure_ascii=False),
                ),
                (
                    "成都分公司",
                    f"{base_co}成都分公司",
                    json.dumps([f"{base_co}成都分公司", "西南分部"], ensure_ascii=False),
                ),
            ]
            conn.executemany(
                "INSERT INTO regions (region_name, entity_full_name, entity_aliases_json) VALUES (?, ?, ?)",
                default_regions,
            )


def row_to_dict(row: Optional[sqlite3.Row]) -> Optional[Dict[str, Any]]:
    if row is None:
        return None
    return dict(row)


def fetch_person_full(person_id: int) -> Optional[Dict[str, Any]]:
    with get_conn() as conn:
        p_row = conn.execute(
            """
            SELECT p.*, r.region_name, r.entity_full_name AS region_entity_name
            FROM persons p
            LEFT JOIN regions r ON p.region_id = r.id
            WHERE p.id = ?
            """,
            (person_id,),
        ).fetchone()
        if not p_row:
            return None
        person = dict(p_row)
        person["id_is_permanent"] = bool(person["id_is_permanent"])
        try:
            person["completeness"] = json.loads(person.get("completeness_mask_json") or "{}")
        except Exception:
            person["completeness"] = {}

        edus = [
            dict(r)
            for r in conn.execute(
                "SELECT * FROM person_educations WHERE person_id = ? ORDER BY grad_date DESC",
                (person_id,),
            ).fetchall()
        ]
        for e in edus:
            e["is_full_time"] = bool(e["is_full_time"])
            e["has_chsi_proof"] = bool(e["has_chsi_proof"])
        person["educations"] = edus

        contracts = [
            dict(r)
            for r in conn.execute(
                "SELECT * FROM person_contracts WHERE person_id = ? ORDER BY is_current DESC, end_date DESC",
                (person_id,),
            ).fetchall()
        ]
        for c in contracts:
            c["is_open_ended"] = bool(c["is_open_ended"])
            c["seal_human_confirmed"] = bool(c["seal_human_confirmed"])
            c["is_current"] = bool(c["is_current"])
            try:
                c["extract_pages"] = json.loads(c.get("extract_pages_json") or "[1,3,9]")
            except Exception:
                c["extract_pages"] = [1, 3, 9]
        person["contracts"] = contracts

        certs = [
            dict(r)
            for r in conn.execute(
                "SELECT * FROM person_certificates WHERE person_id = ? ORDER BY is_current DESC, issue_date DESC",
                (person_id,),
            ).fetchall()
        ]
        for cert in certs:
            cert["is_permanent"] = bool(cert["is_permanent"])
            cert["is_current"] = bool(cert["is_current"])
        person["certificates"] = certs

        atts = [
            dict(r)
            for r in conn.execute(
                "SELECT * FROM attachments WHERE person_id = ? ORDER BY is_archived ASC, id ASC",
                (person_id,),
            ).fetchall()
        ]
        for a in atts:
            a["is_archived"] = bool(a["is_archived"])
        person["attachments"] = atts
        return person


def list_all_persons(region_id: Optional[int] = None, keyword: str = "") -> List[Dict[str, Any]]:
    with get_conn() as conn:
        sql = "SELECT id FROM persons WHERE 1=1"
        params: List[Any] = []
        if region_id:
            sql += " AND region_id = ?"
            params.append(region_id)
        if keyword.strip():
            kw = f"%{keyword.strip()}%"
            sql += " AND (name LIKE ? OR id_number LIKE ? OR highest_education LIKE ?)"
            params.extend([kw, kw, kw])
        sql += " ORDER BY region_id ASC, updated_at DESC"
        ids = [r["id"] for r in conn.execute(sql, params).fetchall()]
    results = []
    for pid in ids:
        full = fetch_person_full(pid)
        if full:
            results.append(full)
    return results

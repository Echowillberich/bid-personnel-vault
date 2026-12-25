import json
import os
from pathlib import Path
from typing import Any, Dict, List

BASE_DIR = Path(__file__).resolve().parent.parent
SETTINGS_BOOT_PATH = BASE_DIR / "local_settings.json"

DEFAULT_VAULT_ROOT = BASE_DIR / "投标人员资料库"

DEFAULT_MAJOR_CATEGORIES: Dict[str, List[str]] = {
    "计算机类": [
        "计算机科学与技术",
        "软件工程",
        "网络工程",
        "信息安全",
        "物联网工程",
        "数据科学与大数据技术",
        "人工智能",
        "数字媒体技术",
        "计算机应用技术",
        "计算机网络技术",
        "计算机及应用",
        "空间信息与数字技术",
    ],
    "电子信息与通信类": [
        "电子信息工程",
        "通信工程",
        "电子科学与技术",
        "微电子科学与工程",
        "光电信息科学与工程",
        "信息工程",
        "自动化",
        "电气工程及其自动化",
        "智能电网信息工程",
    ],
    "土木与建筑工程类": [
        "土木工程",
        "建筑学",
        "工程管理",
        "工程造价",
        "给排水科学与工程",
        "建筑环境与能源应用工程",
        "道路桥梁与渡河工程",
        "水利水电工程",
        "建筑工程技术",
    ],
    "机械与机电工程类": [
        "机械工程",
        "机械设计制造及其自动化",
        "机械电子工程",
        "机电一体化技术",
        "车辆工程",
        "测控技术与仪器",
    ],
    "管理与财经类": [
        "信息管理与信息系统",
        "工程管理",
        "工商管理",
        "会计学",
        "财务管理",
        "项目管理",
        "行政管理",
    ],
}

DEFAULT_EQUIV_CERTS: Dict[str, List[str]] = {
    "高级工程师（信息/IT等效）": [
        "高级工程师",
        "正高级工程师",
        "信息系统项目管理师",
        "系统分析师",
        "系统架构设计师",
        "网络规划设计师",
        "系统规划与管理师",
    ],
    "中级工程师及以上（信息/IT等效）": [
        "工程师",
        "中级工程师",
        "高级工程师",
        "正高级工程师",
        "系统集成项目管理工程师",
        "软件设计师",
        "网络工程师",
        "信息安全工程师",
        "数据库系统工程师",
        "信息系统监理师",
        "信息系统项目管理师",
        "系统分析师",
        "系统架构设计师",
    ],
    "项目管理资格证书（等效）": [
        "信息系统项目管理师",
        "系统集成项目管理工程师",
        "PMP",
        "项目管理专业人士资格认证",
        "一级建造师",
        "二级建造师",
    ],
    "一级建造师": [
        "一级建造师",
        "一级注册建造师",
    ],
    "二级建造师及以上": [
        "二级建造师",
        "二级注册建造师",
        "一级建造师",
        "一级注册建造师",
    ],
    "注册安全工程师": [
        "注册安全工程师",
        "中级注册安全工程师",
        "高级注册安全工程师",
    ],
}

EDU_LEVEL_RANK: Dict[str, int] = {
    "其他": 0,
    "高中": 1,
    "中专": 1,
    "大专": 2,
    "专科": 2,
    "本科": 3,
    "硕士": 4,
    "硕士研究生": 4,
    "研究生": 4,
    "博士": 5,
    "博士研究生": 5,
}

DOC_CATEGORY_SUBFOLDERS: Dict[str, str] = {
    "ID_FRONT": "01_身份证",
    "ID_BACK": "01_身份证",
    "ID_CARD": "01_身份证",
    "DIPLOMA": "02_学历学位",
    "DEGREE": "02_学历学位",
    "CHSI": "02_学历学位",
    "CONTRACT": "03_劳动合同",
    "CERT": "04_职称与资格证",
    "ARCHIVE": "99_历史归档",
}


def load_boot_settings() -> Dict[str, Any]:
    default_cfg = {
        "vault_root": str(DEFAULT_VAULT_ROOT),
        "export_dpi": 180,
        "default_contract_pages": [1, 3, 9],
        "company_default_name": "深圳市华智数字技术有限公司",
    }
    if SETTINGS_BOOT_PATH.exists():
        try:
            data = json.loads(SETTINGS_BOOT_PATH.read_text(encoding="utf-8"))
            default_cfg.update(data)
        except Exception:
            pass
    vault_path = Path(default_cfg["vault_root"])
    vault_path.mkdir(parents=True, exist_ok=True)
    (vault_path / ".system" / "backups").mkdir(parents=True, exist_ok=True)
    (vault_path / "_项目工作区").mkdir(parents=True, exist_ok=True)
    return default_cfg


def save_boot_settings(updates: Dict[str, Any]) -> Dict[str, Any]:
    cfg = load_boot_settings()
    cfg.update(updates)
    vault_path = Path(cfg["vault_root"])
    vault_path.mkdir(parents=True, exist_ok=True)
    (vault_path / ".system" / "backups").mkdir(parents=True, exist_ok=True)
    (vault_path / "_项目工作区").mkdir(parents=True, exist_ok=True)
    SETTINGS_BOOT_PATH.write_text(
        json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return cfg


def get_vault_root() -> Path:
    return Path(load_boot_settings()["vault_root"])


def get_system_dir() -> Path:
    sys_dir = get_vault_root() / ".system"
    sys_dir.mkdir(parents=True, exist_ok=True)
    return sys_dir


def get_dictionaries_path() -> Path:
    return get_system_dir() / "dictionaries.json"


def load_dictionaries() -> Dict[str, Dict[str, List[str]]]:
    dict_path = get_dictionaries_path()
    if dict_path.exists():
        try:
            return json.loads(dict_path.read_text(encoding="utf-8"))
        except Exception:
            pass
    payload = {
        "major_categories": DEFAULT_MAJOR_CATEGORIES,
        "equiv_certs": DEFAULT_EQUIV_CERTS,
    }
    save_dictionaries(payload)
    return payload


def save_dictionaries(payload: Dict[str, Dict[str, List[str]]]) -> None:
    dict_path = get_dictionaries_path()
    dict_path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )

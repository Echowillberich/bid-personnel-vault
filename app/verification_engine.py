import calendar
import json
import re
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from .config import EDU_LEVEL_RANK, load_dictionaries
from .ocr_extractor import validate_chinese_id_number


def parse_iso_date(d_str: str) -> Optional[date]:
    if not d_str:
        return None
    s = d_str.strip()[:10]
    try:
        return datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        return None


def add_months(d: date, months: int) -> date:
    if months <= 0:
        return d
    month = d.month - 1 + months
    year = d.year + month // 12
    month = month % 12 + 1
    day = min(d.day, calendar.monthrange(year, month)[1])
    return date(year, month, day)


def compute_effective_cutoff_date(
    benchmark_date_str: str,
    validity_mode: str = "BENCHMARK_DAY",
    buffer_months: int = 0,
    service_end_date_str: str = "",
) -> date:
    base = parse_iso_date(benchmark_date_str) or date.today()
    if validity_mode == "BUFFER_MONTHS" and buffer_months > 0:
        return add_months(base, buffer_months)
    if validity_mode == "SERVICE_END" and service_end_date_str:
        srv = parse_iso_date(service_end_date_str)
        if srv and srv >= base:
            return srv
    return base


def calc_years_until(start_date_str: str, benchmark_date_str: str) -> float:
    s_dt = parse_iso_date(start_date_str)
    b_dt = parse_iso_date(benchmark_date_str) or date.today()
    if not s_dt or s_dt > b_dt:
        return 0.0
    days = (b_dt - s_dt).days
    return round(days / 365.25, 2)


def is_major_matched(person_major: str, allowed_majors: List[str], major_dict: Dict[str, List[str]]) -> Tuple[bool, str]:
    if not allowed_majors:
        return True, "不限专业"
    if not person_major:
        return False, "未提取到毕业专业"
    pm = person_major.strip()
    expanded: List[str] = []
    for req in allowed_majors:
        req_clean = req.strip()
        if not req_clean or req_clean in {"不限", "不限专业"}:
            return True, "不限专业"
        expanded.append(req_clean)
        if req_clean in major_dict:
            expanded.extend(major_dict[req_clean])
        # Also allow fuzzy category suffix like "计算机相关专业" -> lookup "计算机类"
        for cat_key, members in major_dict.items():
            core_prefix = re.sub(r"(相关专业|专业|大类|类)$", "", req_clean)
            if core_prefix and len(core_prefix) >= 2 and core_prefix in cat_key:
                expanded.extend(members)

    for target in set(expanded):
        if target == pm or target in pm or pm in target:
            return True, f"命中允许范围（{pm}）"
    return False, f"专业“{pm}”不在要求范围（{', '.join(allowed_majors)}）内"


def is_cert_matched(
    person_certs: List[Dict[str, Any]],
    required_certs: List[str],
    equiv_dict: Dict[str, List[str]],
    cutoff_dt: date,
    benchmark_date_str: str,
    min_cert_years: float = 0.0,
) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
    if not required_certs:
        return True, "无强制资格证书要求", None
    active_certs = [c for c in person_certs if c.get("is_current", True) and c.get("cert_name")]
    if not active_certs:
        return False, f"缺少要求证书：{', '.join(required_certs)}", None

    # Every required slot in required_certs must be satisfied (each slot can map to equivalent certs)
    matched_cert_obj = None
    reasons = []
    for req_slot in required_certs:
        slot = req_slot.strip()
        if not slot:
            continue
        # Support "A或B" inline OR expression as well as dictionary lookup
        alternatives = [x.strip() for x in re.split(r"[或/｜|]", slot) if x.strip()]
        allowed_names: List[str] = []
        for alt in alternatives:
            allowed_names.append(alt)
            if alt in equiv_dict:
                allowed_names.extend(equiv_dict[alt])
            for eq_key, members in equiv_dict.items():
                if alt in eq_key:
                    allowed_names.extend(members)

        slot_ok = False
        slot_fail_detail = f"未找到符合“{slot}”的证书"
        for pc in active_certs:
            cname = pc.get("cert_name", "").strip()
            name_hit = any(an == cname or an in cname or cname in an for an in set(allowed_names))
            if not name_hit:
                continue
            # Check validity
            is_perm = bool(pc.get("is_permanent"))
            v_dt = parse_iso_date(pc.get("valid_until", ""))
            if not is_perm and v_dt and v_dt < cutoff_dt:
                slot_fail_detail = f"证书《{cname}》于 {pc.get('valid_until')} 到期，不满足有效期口径（需至 {cutoff_dt.isoformat()}）"
                continue
            # Check cert issue years if required
            if min_cert_years > 0:
                iss = pc.get("issue_date", "")
                if not iss:
                    slot_fail_detail = f"证书《{cname}》缺少发证/批准日期，无法核验取证满 {min_cert_years} 年"
                    continue
                c_years = calc_years_until(iss, benchmark_date_str)
                if c_years < min_cert_years:
                    slot_fail_detail = f"证书《{cname}》取证年限 {c_years:.1f} 年，不足要求的 {min_cert_years} 年"
                    continue
            slot_ok = True
            matched_cert_obj = pc
            reasons.append(f"《{cname}》达标")
            break

        if not slot_ok:
            return False, slot_fail_detail, None

    return True, "；".join(reasons), matched_cert_obj


def verify_person_against_role(
    person: Dict[str, Any],
    role: Optional[Dict[str, Any]],
    project: Dict[str, Any],
) -> Dict[str, Any]:
    """
    Executes the 6-dimension verification rules tailored to the project's benchmark date,
    validity criteria, region/entity rules, and template-driven required documents.
    """
    dicts = load_dictionaries()
    major_dict = dicts.get("major_categories", {})
    equiv_dict = dicts.get("equiv_certs", {})

    benchmark_str = project.get("benchmark_date") or date.today().isoformat()
    cutoff_dt = compute_effective_cutoff_date(
        benchmark_str,
        project.get("validity_mode", "BENCHMARK_DAY"),
        int(project.get("validity_buffer_months") or 0),
        project.get("service_end_date", ""),
    )

    required_docs: List[str] = ["ID_CARD"]
    if role:
        try:
            rd = role.get("required_docs") or json.loads(role.get("required_docs_json") or '["ID_CARD","DIPLOMA"]')
            required_docs = list(rd)
        except Exception:
            required_docs = ["ID_CARD", "DIPLOMA"]

    checks: List[Dict[str, Any]] = []
    hard_errors: List[str] = []
    missing_docs: List[str] = []
    warnings: List[str] = []

    # Active attachment types present
    att_types = {
        a.get("doc_type")
        for a in person.get("attachments", [])
        if not a.get("is_archived", False)
    }

    # --- 1. 人员身份 ---
    detected_names = person.get("detected_names_by_doc", {})
    unique_names = {v.strip() for v in detected_names.values() if v and v.strip()}
    id_num = (person.get("id_number") or "").strip().upper()
    id_checksum = validate_chinese_id_number(id_num) if id_num else False
    id_perm = bool(person.get("id_is_permanent"))
    id_until_dt = parse_iso_date(person.get("id_valid_until", ""))

    has_id_doc = bool(att_types & {"ID_FRONT", "ID_BACK", "ID_CARD"}) or bool(id_num)
    if "ID_CARD" in required_docs and not has_id_doc:
        missing_docs.append("身份证扫描件")

    if len(unique_names) > 1:
        detail_pairs = "、".join(f"{k}:{v}" for k, v in detected_names.items())
        msg = f"跨材料姓名不一致（{detail_pairs}）"
        hard_errors.append(msg)
        checks.append({"dimension": "人员身份", "status": "FAIL", "detail": msg})
    elif not id_num or not id_checksum:
        msg = f"身份证号码缺失或18位校验位错误（当前：{id_num or '未识别'}）"
        hard_errors.append(msg)
        checks.append({"dimension": "人员身份", "status": "FAIL", "detail": msg})
    elif not id_perm and (not id_until_dt or id_until_dt < cutoff_dt):
        msg = f"身份证有效期至 {person.get('id_valid_until') or '未知'}，不满足基准日口径（要求有效至 {cutoff_dt.isoformat()}）"
        hard_errors.append(msg)
        checks.append({"dimension": "人员身份", "status": "FAIL", "detail": msg})
    else:
        exp_txt = "长期有效" if id_perm else f"有效至 {person.get('id_valid_until')}"
        checks.append({"dimension": "人员身份", "status": "PASS", "detail": f"姓名一致（{person.get('name')}），身份证校验通过（{exp_txt}）"})

    # --- 2. 学历与专业 ---
    edus = person.get("educations", [])
    need_edu_doc = "DIPLOMA" in required_docs or "EDUCATION" in required_docs
    need_degree = bool(role and role.get("require_degree")) or "DEGREE" in required_docs
    if need_edu_doc and not edus and not (att_types & {"DIPLOMA", "CHSI"}):
        missing_docs.append("毕业证或学信网学历证明")
        checks.append({"dimension": "学历与专业", "status": "MISSING", "detail": "未收录毕业证/学信网证明"})
    elif edus or role:
        top_edu = edus[0] if edus else {}
        p_level = top_edu.get("edu_level") or person.get("highest_education") or ""
        req_level = (role.get("min_education") if role else "") or ""
        req_ft = bool(role.get("require_full_time")) if role else False
        try:
            allowed_majors = (
                role.get("allowed_majors")
                if role and "allowed_majors" in role
                else json.loads(role.get("allowed_majors_json") or "[]")
            ) if role else []
        except Exception:
            allowed_majors = []

        if req_level and req_level != "不限" and EDU_LEVEL_RANK.get(p_level, 0) < EDU_LEVEL_RANK.get(req_level, 0):
            msg = f"学历层次（{p_level or '无'}）低于岗位要求的“{req_level}”"
            hard_errors.append(msg)
            checks.append({"dimension": "学历与专业", "status": "FAIL", "detail": msg})
        elif req_ft and not top_edu.get("is_full_time", True):
            msg = "项目要求全日制学历，当前学历识别为非全日制"
            hard_errors.append(msg)
            checks.append({"dimension": "学历与专业", "status": "FAIL", "detail": msg})
        elif need_degree and not (top_edu.get("degree_name") or "DEGREE" in att_types):
            missing_docs.append("学位证书")
            checks.append({"dimension": "学历与专业", "status": "MISSING", "detail": "项目要求提供学位证，当前未收录"})
        else:
            maj_ok, maj_msg = is_major_matched(top_edu.get("major_raw", ""), allowed_majors, major_dict)
            if not maj_ok:
                hard_errors.append(maj_msg)
                checks.append({"dimension": "学历与专业", "status": "FAIL", "detail": maj_msg})
            else:
                ft_tag = "全日制" if top_edu.get("is_full_time", True) else "非全日制"
                checks.append(
                    {
                        "dimension": "学历与专业",
                        "status": "PASS",
                        "detail": f"{p_level or '已核'}（{ft_tag}）· {top_edu.get('major_raw') or '专业不限'} · {maj_msg}",
                    }
                )
    else:
        checks.append({"dimension": "学历与专业", "status": "SKIP", "detail": "本次模板未要求学历证明"})

    # --- 3. 工作年限（毕业至今总年限） ---
    grad_date_str = person.get("earliest_grad_date") or (edus[0].get("grad_date", "") if edus else "")
    total_years = calc_years_until(grad_date_str, benchmark_str) if grad_date_str else 0.0
    req_years = float(role.get("min_work_years") or 0.0) if role else 0.0
    if req_years > 0:
        if not grad_date_str:
            msg = f"缺少毕业日期，无法核算是否满足 {req_years} 年毕业总年限要求"
            hard_errors.append(msg)
            checks.append({"dimension": "工作年限", "status": "FAIL", "detail": msg})
        elif total_years < req_years:
            msg = f"毕业至今总年限 {total_years:.1f} 年（{grad_date_str} 至 {benchmark_str}），不足岗位要求的 {req_years} 年"
            hard_errors.append(msg)
            checks.append({"dimension": "工作年限", "status": "FAIL", "detail": msg})
        else:
            checks.append({"dimension": "工作年限", "status": "PASS", "detail": f"毕业至今 {total_years:.1f} 年（要求 ≥ {req_years} 年）"})
    else:
        y_txt = f"毕业至今 {total_years:.1f} 年" if grad_date_str else "本次不限年限"
        checks.append({"dimension": "工作年限", "status": "PASS", "detail": y_txt})

    # --- 4. 劳动合同（按模板/项目要求按需触发） ---
    need_contract = "CONTRACT" in required_docs
    contracts = [c for c in person.get("contracts", []) if c.get("is_current", True)]
    req_region_id = project.get("required_region_id")
    req_entity = (project.get("required_entity_name") or "").strip()

    if req_region_id and person.get("region_id") and int(person["region_id"]) != int(req_region_id):
        msg = f"人员所属地区/分公司与项目指定属地不一致"
        hard_errors.append(msg)

    if need_contract:
        if not contracts and "CONTRACT" not in att_types:
            missing_docs.append("劳动合同")
            checks.append({"dimension": "劳动合同", "status": "MISSING", "detail": "本次模板要求附劳动合同，当前档案未收录"})
        else:
            cur_c = contracts[0] if contracts else {}
            c_open = bool(cur_c.get("is_open_ended"))
            c_end_dt = parse_iso_date(cur_c.get("end_date", ""))
            emp = (cur_c.get("employer_name") or "").strip()
            expected_ent = req_entity or (person.get("region_entity_name") or "").strip()

            if expected_ent and emp and expected_ent not in emp and emp not in expected_ent:
                msg = f"合同签约主体“{emp}”与要求主体“{expected_ent}”不一致"
                hard_errors.append(msg)
                checks.append({"dimension": "劳动合同", "status": "FAIL", "detail": msg})
            elif not c_open and (not c_end_dt or c_end_dt < cutoff_dt):
                msg = f"劳动合同到期日 {cur_c.get('end_date') or '未知'} 早于有效期口径（{cutoff_dt.isoformat()}）"
                hard_errors.append(msg)
                checks.append({"dimension": "劳动合同", "status": "FAIL", "detail": msg})
            elif not cur_c.get("seal_human_confirmed") and float(cur_c.get("seal_detect_score", 0)) < 0.55:
                warnings.append("劳动合同红章置信度偏低，请在分屏界面人工核对并勾选确认签章")
                checks.append({"dimension": "劳动合同", "status": "WARN", "detail": "待人工勾选确认合同签字盖章"})
            else:
                term_txt = "无固定期限" if c_open else f"有效至 {cur_c.get('end_date')}"
                checks.append({"dimension": "劳动合同", "status": "PASS", "detail": f"{emp or '主体已核'} · {term_txt} · 抽页 {cur_c.get('extract_pages', [1,3,9])}"})
    else:
        checks.append({"dimension": "劳动合同", "status": "SKIP", "detail": "本次模板未要求附劳动合同（免核）"})

    # --- 5. 社保证明（不入主库，仅在导出阶段关联） ---
    if "SOCIAL_SECURITY" in required_docs:
        checks.append({"dimension": "社保证明", "status": "DEFERRED", "detail": "不存主库；锁定人员后拖入最新多人社保文件夹自动红框提取"})
    else:
        checks.append({"dimension": "社保证明", "status": "SKIP", "detail": "本次模板未要求附社保证明"})

    # --- 6. 职称与资格证书 ---
    try:
        req_certs = (
            role.get("required_certs")
            if role and "required_certs" in role
            else json.loads(role.get("required_certs_json") or "[]")
        ) if role else []
    except Exception:
        req_certs = []
    min_c_years = float(role.get("min_cert_years") or 0.0) if role else 0.0

    if req_certs:
        c_ok, c_msg, _ = is_cert_matched(
            person.get("certificates", []),
            req_certs,
            equiv_dict,
            cutoff_dt,
            benchmark_str,
            min_cert_years=min_c_years,
        )
        if not c_ok:
            if not person.get("certificates") and "CERT" in required_docs:
                missing_docs.append(f"证书（{', '.join(req_certs)}）")
                checks.append({"dimension": "职称与资格证", "status": "MISSING", "detail": c_msg})
            else:
                hard_errors.append(c_msg)
                checks.append({"dimension": "职称与资格证", "status": "FAIL", "detail": c_msg})
        else:
            checks.append({"dimension": "职称与资格证", "status": "PASS", "detail": c_msg})
    elif "CERT" in required_docs:
        if not person.get("certificates"):
            missing_docs.append("职称或资格证书")
            checks.append({"dimension": "职称与资格证", "status": "MISSING", "detail": "模板要求附证书，当前未收录"})
        else:
            cnames = "、".join(c.get("cert_name", "") for c in person["certificates"])
            checks.append({"dimension": "职称与资格证", "status": "PASS", "detail": f"已持：{cnames}"})
    else:
        checks.append({"dimension": "职称与资格证", "status": "SKIP", "detail": "本次岗位无特定证书要求"})

    # Overall classification
    if hard_errors:
        overall = "DISQUALIFIED"
    elif missing_docs:
        overall = "MISSING_DOCS"
    elif warnings:
        overall = "NEEDS_CONFIRM"
    else:
        overall = "QUALIFIED"

    return {
        "overall_status": overall,
        "total_work_years": total_years,
        "effective_cutoff_date": cutoff_dt.isoformat(),
        "checks": checks,
        "hard_errors": hard_errors,
        "missing_docs": missing_docs,
        "warnings": warnings,
    }


def parse_tender_requirements_text(raw_text: str) -> Dict[str, Any]:
    """
    Offline rule-based parser for pasted tender '人员要求' snippet.
    Extracts benchmark date hint, validity buffer, and structured position requirements.
    """
    dicts = load_dictionaries()
    major_cats = list(dicts.get("major_categories", {}).keys())
    equiv_keys = list(dicts.get("equiv_certs", {}).keys())

    benchmark_date = date.today().isoformat()
    m_date = re.search(
        r"(?:基准日|截止日|开标日|投标截止时间)[)）为至：:\s]*(\d{4})\s*[年.\-/]\s*(\d{1,2})\s*[月.\-/]\s*(\d{1,2})",
        raw_text,
    )
    if m_date:
        benchmark_date = f"{int(m_date.group(1)):04d}-{int(m_date.group(2)):02d}-{int(m_date.group(3)):02d}"

    validity_mode = "BENCHMARK_DAY"
    buffer_months = 0
    m_buf = re.search(r"有效期[\u4e00-\u9fa5]{0,8}至少(?:剩余|还有|不少于)?\s*(\d+)\s*个月", raw_text)
    if m_buf:
        validity_mode = "BUFFER_MONTHS"
        buffer_months = int(m_buf.group(1))

    # Split lines / clauses into roles
    lines = [ln.strip() for ln in re.split(r"[\r\n]+", raw_text) if ln.strip()]
    roles: List[Dict[str, Any]] = []

    role_keywords = [
        "项目经理",
        "项目负责人",
        "技术负责人",
        "技术总监",
        "系统架构师",
        "软件工程师",
        "开发工程师",
        "网络工程师",
        "安全工程师",
        "实施工程师",
        "运维工程师",
        "测试工程师",
        "驻场工程师",
        "造价工程师",
        "施工员",
        "安全员",
    ]

    for ln in lines:
        matched_rname = None
        for rk in role_keywords:
            if rk in ln:
                matched_rname = rk
                break
        if not matched_rname:
            m_prefix = re.match(r"^(?:\d+[、.．]|\(\d+\)|[一二三四五六七八九十]+[、.．])\s*([\u4e00-\u9fa5]{2,10}?(?:经理|负责人|总监|工程师|专员|架构师|顾问))", ln)
            if m_prefix:
                matched_rname = m_prefix.group(1)
        if not matched_rname:
            continue

        # Headcount
        headcount = 1
        m_hc = re.search(r"(\d+)\s*[人名]", ln)
        if m_hc:
            headcount = max(1, int(m_hc.group(1)))

        # Education
        min_edu = "不限"
        for edu_k in ["博士", "硕士", "研究生", "本科", "大专", "专科"]:
            if edu_k in ln:
                min_edu = "硕士" if edu_k == "研究生" else ("专科" if edu_k == "大专" else edu_k)
                break

        req_ft = "全日制" in ln
        req_deg = "学位" in ln

        # Majors
        majors: List[str] = []
        for mc in major_cats:
            core = mc.replace("类", "")
            if core in ln or any(part in ln for part in core.split("与") if len(part) >= 2):
                majors.append(mc)
        if not majors:
            m_mj = re.search(r"([\u4e00-\u9fa5]{2,10})(?:相关)?专业", ln)
            if m_mj and m_mj.group(1) not in {"以上", "所学", "本科学历", "全日制"}:
                majors.append(m_mj.group(1))

        # Work years
        min_years = 0.0
        m_yr = re.search(r"(\d+)\s*年(?:及)?以上[\u4e00-\u9fa5]{0,8}(?:工作|从业|开发|管理|相关|经验|年限)", ln)
        if not m_yr:
            m_yr = re.search(r"(?:工作|从业|经验|年限)[\u4e00-\u9fa5]{0,6}?(\d+)\s*年", ln)
        if m_yr:
            min_years = float(m_yr.group(1))

        # Certificates
        certs: List[str] = []
        if "高级工程师" in ln and ("软考" in ln or "信息系统项目管理师" in ln or "等效" in ln):
            certs.append("高级工程师（信息/IT等效）")
        elif "中级" in ln and ("软考" in ln or "工程师" in ln) and "等效" in ln:
            certs.append("中级工程师及以上（信息/IT等效）")
        else:
            cert_tokens = [
                "正高级工程师",
                "高级工程师",
                "信息系统项目管理师",
                "系统分析师",
                "系统架构设计师",
                "系统集成项目管理工程师",
                "一级建造师",
                "二级建造师",
                "注册安全工程师",
                "PMP",
                "中级工程师",
            ]
            found_c = [ct for ct in cert_tokens if ct in ln]
            if len(found_c) > 1 and ("或" in ln or "/" in ln):
                certs.append("或".join(found_c))
            else:
                certs.extend(found_c)
            for ek in equiv_keys:
                if ek in ln and ek not in certs:
                    certs.append(ek)

        # Required docs inferred from text
        req_docs = ["ID_CARD"]
        if min_edu != "不限" or "毕业证" in raw_text or "学历" in raw_text:
            req_docs.append("DIPLOMA")
        if req_deg:
            req_docs.append("DEGREE")
        if "劳动合同" in raw_text or "合同" in ln:
            req_docs.append("CONTRACT")
        if "社保" in raw_text or "社会保险" in raw_text:
            req_docs.append("SOCIAL_SECURITY")
        if certs or "职称" in ln or "证书" in ln:
            req_docs.append("CERT")

        roles.append(
            {
                "role_name": matched_rname,
                "headcount": headcount,
                "min_education": min_edu,
                "require_full_time": req_ft,
                "require_degree": req_deg,
                "allowed_majors": majors,
                "min_work_years": min_years,
                "min_cert_years": 0.0,
                "required_certs": certs,
                "required_docs": sorted(set(req_docs)),
            }
        )

    if not roles:
        roles.append(
            {
                "role_name": "项目成员",
                "headcount": 2,
                "min_education": "本科",
                "require_full_time": False,
                "require_degree": False,
                "allowed_majors": ["计算机类"],
                "min_work_years": 3.0,
                "min_cert_years": 0.0,
                "required_certs": [],
                "required_docs": ["ID_CARD", "DIPLOMA"],
            }
        )

    return {
        "benchmark_date": benchmark_date,
        "validity_mode": validity_mode,
        "validity_buffer_months": buffer_months,
        "roles": roles,
    }


def scan_expiry_warnings(persons: List[Dict[str, Any]], days_horizon: int = 90) -> List[Dict[str, Any]]:
    """Scans Master Library for IDs, Contracts, and Certificates expiring within days_horizon."""
    today = date.today()
    limit_dt = today + timedelta(days=days_horizon)
    alerts: List[Dict[str, Any]] = []

    for p in persons:
        if not p.get("id_is_permanent"):
            id_dt = parse_iso_date(p.get("id_valid_until", ""))
            if id_dt and id_dt <= limit_dt:
                days_left = (id_dt - today).days
                alerts.append(
                    {
                        "person_id": p["id"],
                        "name": p["name"],
                        "region_name": p.get("region_name", ""),
                        "item_type": "身份证",
                        "item_name": "居民身份证",
                        "valid_until": p.get("id_valid_until"),
                        "days_left": days_left,
                        "severity": "EXPIRED" if days_left < 0 else ("URGENT" if days_left <= 30 else "SOON"),
                    }
                )

        for c in p.get("contracts", []):
            if c.get("is_current") and not c.get("is_open_ended"):
                c_dt = parse_iso_date(c.get("end_date", ""))
                if c_dt and c_dt <= limit_dt:
                    days_left = (c_dt - today).days
                    alerts.append(
                        {
                            "person_id": p["id"],
                            "name": p["name"],
                            "region_name": p.get("region_name", ""),
                            "item_type": "劳动合同",
                            "item_name": c.get("employer_name") or "劳动合同",
                            "valid_until": c.get("end_date"),
                            "days_left": days_left,
                            "severity": "EXPIRED" if days_left < 0 else ("URGENT" if days_left <= 30 else "SOON"),
                        }
                    )

        for cert in p.get("certificates", []):
            if cert.get("is_current") and not cert.get("is_permanent"):
                cert_dt = parse_iso_date(cert.get("valid_until", ""))
                if cert_dt and cert_dt <= limit_dt:
                    days_left = (cert_dt - today).days
                    alerts.append(
                        {
                            "person_id": p["id"],
                            "name": p["name"],
                            "region_name": p.get("region_name", ""),
                            "item_type": "资格证书",
                            "item_name": cert.get("cert_name", ""),
                            "valid_until": cert.get("valid_until"),
                            "days_left": days_left,
                            "severity": "EXPIRED" if days_left < 0 else ("URGENT" if days_left <= 30 else "SOON"),
                        }
                    )

    alerts.sort(key=lambda a: a["days_left"])
    return alerts


def export_issues_excel(items: List[Dict[str, Any]], output_path: Path) -> Path:
    """Exports disqualified / missing-doc items & HR errors to a clean feedback Excel sheet."""
    wb = Workbook()
    ws = wb.active
    ws.title = "核验问题与补件反馈清单"

    headers = ["序号", "姓名", "所属地区", "拟报岗位", "核验结论", "硬性不达标原因", "需补交材料", "原始花名册错误纠正记录"]
    ws.append(headers)

    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    status_map = {
        "QUALIFIED": "合格（已可入库）",
        "NEEDS_CONFIRM": "待确认签章",
        "MISSING_DOCS": "条件符合·缺必交件",
        "DISQUALIFIED": "硬性不达标（拦截）",
    }

    row_no = 1
    for item in items:
        ver = item.get("verification", {})
        st = ver.get("overall_status", "")
        diffs = item.get("hr_discrepancies", [])
        if st == "QUALIFIED" and not diffs:
            continue
        diff_txt = "；".join(
            f"{d['field']}：原填“{d['hr_value']}”→原件实为“{d['original_doc_value']}”"
            for d in diffs
        )
        ws.append(
            [
                row_no,
                item.get("name", ""),
                item.get("region_name", ""),
                item.get("role_name", "未指定"),
                status_map.get(st, st),
                "；".join(ver.get("hard_errors", [])) or "无",
                "、".join(ver.get("missing_docs", [])) or "无",
                diff_txt or "无",
            ]
        )
        row_no += 1

    col_widths = [8, 14, 16, 16, 20, 44, 28, 42]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = w

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path

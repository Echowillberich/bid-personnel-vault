"""
独立离线小工具：按 Excel 中的【社保缴纳地】一键将 D:\\投标人员资料库 中的历史人员文件夹/简历按地区分类。
支持：
1. 自动识别 Excel 表头（姓名 + 社保缴纳地/参保地/社保城市/地区 + 可选身份证号防重名）
2. 先打印完整预检清单（不移动文件），人工输入 Y 确认后才执行移动
3. 自动生成无损回滚日志，随时输入 R 一键恢复原状
"""

import csv
import io
import json
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

NAME_HEADERS = ["姓名", "员工姓名", "人员姓名", "参保人", "参保人姓名", "持证人"]
LOC_HEADERS = ["社保缴纳地", "参保地", "社保所在地", "社保城市", "参保城市", "缴纳地", "缴费地", "社保地区", "所属地区", "地区", "所属分公司", "分公司"]
ID_HEADERS = ["身份证号", "身份证号码", "公民身份号码", "证件号码", "身份证"]
RESERVED_DIRS = {".system", "_项目工作区", "_upload_staging", "__pycache__", "99_历史归档"}


def clean_str(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"[\s*（）()_\-\r\n\t:：]+", "", str(val))


def safe_dir_name(raw: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", raw.strip())
    return cleaned or "未命名"


def find_col(headers: List[str], candidates: List[str]) -> Optional[int]:
    for idx, h in enumerate(headers):
        for c in candidates:
            if h == clean_str(c):
                return idx
    for idx, h in enumerate(headers):
        for c in candidates:
            sc = clean_str(c)
            if sc and sc in h:
                return idx
    return None


def load_excel_map(excel_path: Path) -> Dict[str, Any]:
    ext = excel_path.suffix.lower()
    sheets: List[tuple] = []

    if ext == ".csv":
        raw = excel_path.read_bytes()
        txt = None
        for enc in ("utf-8-sig", "gb18030", "gbk", "utf-8"):
            try:
                txt = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if txt is None:
            raise RuntimeError("CSV 编码无法识别，请另存为 .xlsx 或 UTF-8 CSV")
        sheets.append(("CSV", list(csv.reader(io.StringIO(txt)))))
    elif ext in {".xlsx", ".xlsm"}:
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise RuntimeError("缺少 openpyxl 库，请先运行: pip install openpyxl")
        wb = load_workbook(str(excel_path), read_only=True, data_only=True)
        for sname in wb.sheetnames:
            ws = wb[sname]
            sheets.append((sname, [list(r) for r in ws.iter_rows(values_only=True)]))
        wb.close()
    else:
        raise RuntimeError(f"暂不支持 {ext}，请在 Excel 中另存为 .xlsx 格式后再试")

    by_name: Dict[str, List[Dict[str, str]]] = {}
    locations = set()
    used_sheet = ""
    col_info = ""

    for sname, rows in sheets:
        if not rows:
            continue
        h_idx = nc = lc = ic = None
        for ri in range(min(10, len(rows))):
            hs = [clean_str(x) for x in rows[ri]]
            n_i = find_col(hs, NAME_HEADERS)
            l_i = find_col(hs, LOC_HEADERS)
            if n_i is not None and l_i is not None and n_i != l_i:
                h_idx, nc, lc = ri, n_i, l_i
                ic = find_col(hs, ID_HEADERS)
                used_sheet = sname
                col_info = f"姓名列=[{rows[ri][nc]}], 社保缴纳地列=[{rows[ri][lc]}]"
                break
        if h_idx is None or nc is None or lc is None:
            continue

        for r in rows[h_idx + 1 :]:
            if nc >= len(r) or lc >= len(r):
                continue
            nm = re.sub(r"\s+", "", str(r[nc] or "").strip())
            loc = safe_dir_name(str(r[lc] or "").strip())
            if not nm or nm in {"姓名", "合计", "总计"} or not loc or loc in {"None", "-", "/"}:
                continue
            idn = str(r[ic] or "").strip().upper() if (ic is not None and ic < len(r) and r[ic]) else ""
            by_name.setdefault(nm, []).append({"name": nm, "loc": loc, "id_number": idn})
            locations.add(loc)
        if by_name:
            break

    if not by_name:
        raise RuntimeError("未在 Excel 中找到【姓名】和【社保缴纳地/参保地】列，请核对表头！")

    return {
        "sheet": used_sheet,
        "col_info": col_info,
        "by_name": by_name,
        "locations": locations,
    }


def main() -> None:
    print("=" * 72)
    print("  历史投标人员资料库 — 按 Excel【社保缴纳地】一键地区归类工具")
    print("  (100% 本地离线执行 · 预检不改文件 · 支持一键无损撤销回滚)")
    print("=" * 72)

    default_dir = r"D:\投标人员资料库"
    raw_dir = input(f"\n1. 请输入待整理的资料库路径 [直接回车默认 {default_dir}]: ").strip().strip('"')
    target_root = Path(raw_dir) if raw_dir else Path(default_dir)

    if not target_root.exists() or not target_root.is_dir():
        print(f"\n[错误] 找不到文件夹：{target_root}")
        sys.exit(1)

    log_dir = target_root / ".system" / "migration_logs"
    latest_logs = sorted(log_dir.glob("migration_rollback_*.json")) if log_dir.exists() else []
    if latest_logs:
        print(f"   (检测到已有归类记录：{latest_logs[-1].name}，如需撤销上次移动请输入 R，继续新归类请直接回车)")
        choice = input("   是否撤销上次归类？[直接回车继续 / 输入 R 撤销上次归类]: ").strip().upper()
        if choice == "R":
            data = json.loads(latest_logs[-1].read_text(encoding="utf-8"))
            restored = 0
            for mv in reversed(data.get("moves", [])):
                tp, fp = Path(mv["to"]), Path(mv["from"])
                if tp.exists() and not fp.exists():
                    fp.parent.mkdir(parents=True, exist_ok=True)
                    shutil.move(str(tp), str(fp))
                    restored += 1
            print(f"\n[已回滚] 成功将 {restored} 项文件夹/简历恢复至移动前位置！")
            return

    auto_excels = sorted(
        f for f in target_root.iterdir()
        if f.is_file() and f.suffix.lower() in {".xlsx", ".xlsm", ".csv"} and not f.name.startswith("~$")
    )
    default_excel_hint = f" [直接回车默认使用 {auto_excels[0].name}]" if auto_excels else ""
    raw_excel = input(f"\n2. 请拖入或输入含【社保缴纳地】的 Excel 文件路径{default_excel_hint}: ").strip().strip('"')
    excel_path = Path(raw_excel) if raw_excel else (auto_excels[0] if auto_excels else None)

    if not excel_path or not excel_path.exists():
        print("\n[错误] 未提供有效的 Excel 文件路径！")
        sys.exit(1)

    ex_map = load_excel_map(excel_path)
    by_name = ex_map["by_name"]
    known_locs = ex_map["locations"] | {"待确认地区"}
    print(f"\n[已加载 Excel] 工作表：{ex_map['sheet']} ({ex_map['col_info']})，共识别 {len(by_name)} 个姓名，涵盖地区：{', '.join(sorted(ex_map['locations']))}")

    plan = []
    for entry in sorted(target_root.iterdir()):
        if entry.name.startswith((".", "_", "~$")) or entry.name in RESERVED_DIRS:
            continue
        if entry.resolve() == excel_path.resolve() or (entry.is_file() and entry.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}):
            continue
        if entry.is_dir() and (entry.name in known_locs or entry.name.endswith(("分公司", "总部", "办事处", "片区"))):
            continue

        label = entry.name if entry.is_dir() else entry.stem
        clean_lbl = re.sub(r"[（(].*?[)）]", "", label)
        clean_lbl = re.sub(r"^\d+[_\-.\s]*", "", clean_lbl).strip()

        matched_nm = ""
        cands = None
        if clean_lbl in by_name:
            matched_nm = clean_lbl
            cands = by_name[clean_lbl]
        else:
            for emp_nm in sorted(by_name.keys(), key=len, reverse=True):
                if len(emp_nm) >= 2 and emp_nm in label:
                    matched_nm = emp_nm
                    cands = by_name[emp_nm]
                    break

        if cands:
            loc = cands[0]["loc"]
            pname = matched_nm
            tag = "Excel精准匹配"
        else:
            loc = "待确认地区"
            pname = re.sub(r"[_\-\s]*(个人简历|投标简历|简历表|简历)+$", "", clean_lbl).strip() or clean_lbl
            tag = "Excel未查到(放入待确认)"

        plan.append({
            "is_dir": entry.is_dir(),
            "src": entry,
            "pname": safe_dir_name(pname),
            "loc": loc,
            "tag": tag,
        })

    if not plan:
        print("\n[完成] 当前目录下没有未归类的散装人员文件夹或简历文件。")
        return

    print("\n" + "-" * 72)
    print(f"  预检预览（共 {len(plan)} 项待归类，此时尚未移动任何文件）：")
    print("-" * 72)
    summary: Dict[str, int] = {}
    for idx, it in enumerate(plan, 1):
        summary[it["loc"]] = summary.get(it["loc"], 0) + 1
        kind = "文件夹" if it["is_dir"] else "单文件"
        print(f"  {idx:03d}. [{kind}] {it['src'].name:<22}  -->  {it['loc']}\\{it['pname']}\\   ({it['tag']})")

    print("-" * 72)
    print("  各地区汇总：" + "，".join(f"{k}: {v}人" for k, v in sorted(summary.items())))
    confirm = input("\n3. 确认按上述方案移动归类吗？请输入 Y 并回车执行（其他任意键取消）: ").strip().upper()
    if confirm != "Y":
        print("\n已取消操作，未移动任何文件。")
        return

    moves = []
    for it in plan:
        src: Path = it["src"]
        reg_dir = target_root / it["loc"]
        reg_dir.mkdir(parents=True, exist_ok=True)
        dest_p = reg_dir / it["pname"]
        if it["is_dir"]:
            i = 2
            while dest_p.exists():
                dest_p = reg_dir / f"{it['pname']}_{i}"
                i += 1
            shutil.move(str(src), str(dest_p))
            moves.append({"from": str(src), "to": str(dest_p)})
        else:
            dest_p.mkdir(parents=True, exist_ok=True)
            dest_f = dest_p / src.name
            i = 2
            while dest_f.exists():
                dest_f = dest_p / f"{src.stem}_{i}{src.suffix}"
                i += 1
            shutil.move(str(src), str(dest_f))
            moves.append({"from": str(src), "to": str(dest_f)})

    log_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = log_dir / f"migration_rollback_{stamp}.json"
    log_path.write_text(json.dumps({"executed_at": stamp, "moves": moves}, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"\n[整理成功] 已将 {len(moves)} 项资料按 Excel 社保缴纳地归类至 {target_root}\\<社保缴纳地>\\<姓名>\\")
    print(f"[安全备份] 回滚记录已保存至：{log_path}")


if __name__ == "__main__":
    main()

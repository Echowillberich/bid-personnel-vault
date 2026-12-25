import json
import math
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from PIL import Image, ImageDraw, ImageFont

from .config import BASE_DIR
from .database import get_conn
from .storage_manager import upsert_verified_person


def make_valid_id18(prefix17: str) -> str:
    assert len(prefix17) == 17 and prefix17.isdigit()
    weights = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
    check_map = "10X98765432"
    s = sum(int(prefix17[i]) * weights[i] for i in range(17))
    return prefix17 + check_map[s % 11]


def _find_cjk_font_path() -> Optional[str]:
    candidates = [
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simsun.ttc",
        "C:/Windows/Fonts/simhei.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
    ]
    for p in candidates:
        if Path(p).exists():
            return p
    return None


def _get_pil_font(size: int) -> ImageFont.FreeTypeFont:
    fp = _find_cjk_font_path()
    if fp:
        try:
            return ImageFont.truetype(fp, size=size)
        except Exception:
            pass
    return ImageFont.load_default()  # type: ignore


def _draw_red_official_stamp(draw: ImageDraw.ImageDraw, cx: int, cy: int, radius: int, unit_text: str, sub_text: str = "合同专用章") -> None:
    color = (212, 35, 35)
    draw.ellipse((cx - radius, cy - radius, cx + radius, cy + radius), outline=color, width=4)
    draw.ellipse((cx - radius + 7, cy - radius + 7, cx + radius - 7, cy + radius - 7), outline=color, width=1)
    # Center five-pointed star polygon
    star_pts = []
    for i in range(10):
        angle = -math.pi / 2 + i * math.pi / 5
        r = 18 if i % 2 == 0 else 7
        star_pts.append((cx + r * math.cos(angle), cy - 6 + r * math.sin(angle)))
    draw.polygon(star_pts, fill=color)

    f_small = _get_pil_font(15)
    f_tiny = _get_pil_font(13)
    short_u = unit_text[:12]
    draw.text((cx - len(short_u) * 7, cy - radius + 20), short_u, fill=color, font=f_small)
    if len(unit_text) > 12:
        rest = unit_text[12:]
        draw.text((cx - len(rest) * 6, cy - radius + 40), rest, fill=color, font=f_tiny)
    draw.text((cx - len(sub_text) * 7, cy + 24), sub_text, fill=color, font=f_small)


def _create_id_card_images(out_dir: Path, name: str, gender: str, birth: str, id_num: str, valid_from: str, valid_to: str) -> Tuple[Path, Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    f_title = _get_pil_font(26)
    f_body = _get_pil_font(22)
    f_num = _get_pil_font(26)

    # Front image
    front = Image.new("RGB", (760, 480), (247, 250, 253))
    d1 = ImageDraw.Draw(front)
    d1.rounded_rectangle((12, 12, 748, 468), radius=22, outline=(180, 196, 215), width=3, fill=(244, 248, 252))
    y_str, m_str, d_str = birth.split("-")
    d1.text((55, 58), f"姓名  {name}", fill=(25, 32, 42), font=f_title)
    d1.text((55, 120), f"性别  {gender}        民族  汉", fill=(35, 45, 58), font=f_body)
    d1.text((55, 180), f"出生  {y_str} 年 {int(m_str)} 月 {int(d_str)} 日", fill=(35, 45, 58), font=f_body)
    d1.text((55, 240), "住址  广东省深圳市南山区粤海街道科技南十二路", fill=(35, 45, 58), font=f_body)
    d1.text((55, 380), f"公民身份号码  {id_num}", fill=(18, 25, 38), font=f_num)
    # Portrait placeholder frame
    d1.rounded_rectangle((535, 65, 700, 285), radius=10, outline=(195, 206, 220), width=2, fill=(230, 237, 246))
    d1.text((582, 162), "证件照片", fill=(115, 130, 150), font=_get_pil_font(18))
    front_p = out_dir / "身份证正面.jpg"
    front.save(front_p, quality=92)

    # Back image
    back = Image.new("RGB", (760, 480), (247, 250, 253))
    d2 = ImageDraw.Draw(back)
    d2.rounded_rectangle((12, 12, 748, 468), radius=22, outline=(180, 196, 215), width=3, fill=(244, 248, 252))
    d2.text((220, 88), "中华人民共和国", fill=(25, 32, 42), font=_get_pil_font(32))
    d2.text((205, 145), "居 民 身 份 证", fill=(25, 32, 42), font=_get_pil_font(36))
    d2.text((130, 315), "签发机关  深圳市公安局南山分局", fill=(35, 45, 58), font=f_body)
    vf = valid_from.replace("-", ".")
    vt = valid_to if "长期" in valid_to else valid_to.replace("-", ".")
    d2.text((130, 375), f"有效期限  {vf}-{vt}", fill=(35, 45, 58), font=f_body)
    back_p = out_dir / "身份证反面.jpg"
    back.save(back_p, quality=92)
    return front_p, back_p


def _create_diploma_image(out_dir: Path, name: str, gender: str, birth: str, school: str, major: str, edu_level: str, grad_date: str, cert_no: str, full_time: bool = True) -> Path:
    img = Image.new("RGB", (1100, 760), (253, 251, 244))
    draw = ImageDraw.Draw(img)
    draw.rectangle((24, 24, 1076, 736), outline=(156, 124, 72), width=5)
    draw.rectangle((36, 36, 1064, 724), outline=(196, 168, 118), width=2)

    draw.text((340, 85), "普通高等学校毕业证书" if full_time else "成人高等教育毕业证书", fill=(168, 36, 36), font=_get_pil_font(38))
    gy, gm, gd = grad_date.split("-")
    start_y = int(gy) - 4 if edu_level == "本科" else int(gy) - 3
    mode_txt = "四年制本科（全日制）" if (full_time and edu_level == "本科") else f"非全日制{edu_level}"
    draw.text((105, 210), f"姓名：{name}    性别：{gender}    出生日期：{birth}", fill=(30, 30, 30), font=_get_pil_font(24))
    draw.text((105, 275), f"于 {start_y}年09月 至 {gy}年{gm}月 在本校 {major} 专业", fill=(30, 30, 30), font=_get_pil_font(24))
    draw.text((105, 335), f"{mode_txt}学习，修完教学计划规定的全部课程，成绩合格，准予毕业。", fill=(30, 30, 30), font=_get_pil_font(24))
    draw.text((105, 435), f"院校名称：{school}", fill=(30, 30, 30), font=_get_pil_font(24))
    draw.text((105, 495), f"学历层次：{edu_level}        学习形式：{'普通全日制' if full_time else '函授非全日制'}", fill=(30, 30, 30), font=_get_pil_font(24))
    draw.text((105, 585), f"证书编号：{cert_no}", fill=(45, 45, 45), font=_get_pil_font(22))
    draw.text((680, 585), f"毕业日期：{gy}年{gm}月{gd}日", fill=(45, 45, 45), font=_get_pil_font(22))
    _draw_red_official_stamp(draw, 835, 485, 76, school, "学校印章")

    p = out_dir / f"毕业证书_{major}.jpg"
    img.save(p, quality=92)
    return p


def _create_certificate_image(out_dir: Path, name: str, cert_name: str, level: str, major: str, cert_no: str, issue_date: str, valid_until: str = "长期有效") -> Path:
    img = Image.new("RGB", (1040, 720), (249, 252, 249))
    draw = ImageDraw.Draw(img)
    draw.rectangle((24, 24, 1016, 696), outline=(44, 98, 76), width=4)
    draw.text((310, 82), "专业技术资格与执业证书", fill=(28, 76, 58), font=_get_pil_font(36))
    draw.text((120, 200), f"持证人：{name}", fill=(25, 30, 35), font=_get_pil_font(25))
    draw.text((120, 262), f"证书名称：{cert_name}", fill=(25, 30, 35), font=_get_pil_font(25))
    draw.text((120, 324), f"资格等级：{level}        专业方向：{major}", fill=(25, 30, 35), font=_get_pil_font(25))
    draw.text((120, 386), f"证书编号：{cert_no}", fill=(25, 30, 35), font=_get_pil_font(25))
    draw.text((120, 448), f"批准日期：{issue_date}", fill=(25, 30, 35), font=_get_pil_font(25))
    draw.text((120, 510), f"有效期至：{valid_until}", fill=(25, 30, 35), font=_get_pil_font(25))
    _draw_red_official_stamp(draw, 800, 480, 78, "人力资源和社会保障厅", "职称证书专用章")

    p = out_dir / f"资格证书_{cert_name}.jpg"
    img.save(p, quality=92)
    return p


def _create_9page_contract_pdf(out_dir: Path, employer: str, worker_name: str, id_num: str, start_date: str, end_date: str, with_red_seal: bool = True) -> Path:
    """Generates a realistic 9-page Labor Contract PDF where pages 1, 3, and 9 are Cover, Term, and Signature/Red-Seal."""
    pdf_path = out_dir / "劳动合同_9页完整版.pdf"
    font_file = _find_cjk_font_path()
    doc = fitz.open()

    page_contents = {
        1: [
            ("劳 动 合 同 书", 24, 190, 110),
            ("（第一页：合同首页及签约主体信息）", 12, 185, 150),
            (f"甲方（用人单位）：{employer}", 14, 75, 240),
            ("法定代表人/负责人：李建华", 13, 75, 285),
            (f"乙方（劳动者）：{worker_name}", 14, 75, 355),
            (f"公民身份号码：{id_num}", 13, 75, 400),
            ("根据《中华人民共和国劳动合同法》及相关法规，甲乙双方自愿订立本合同。", 12, 75, 480),
        ],
        2: [
            ("第一条  工作内容和工作地点", 15, 75, 100),
            ("乙方同意根据甲方工作需要，担任技术研发与项目交付岗位工作。", 12, 75, 150),
            ("第二条  工作时间和休息休假", 15, 75, 240),
            ("甲方实行标准工时工作制，保障乙方依法享有法定节假日及带薪年休假。", 12, 75, 290),
        ],
        3: [
            ("第三条  劳动合同期限（第三页：关键期限页）", 15, 75, 100),
            ("甲、乙双方约定按下列固定期限方式确定劳动合同期限：", 13, 75, 155),
            (f"合同期限：自 {start_date} 起 至 {end_date} 止。", 14, 75, 210),
            ("第四条  劳动报酬与社会保险", 15, 75, 300),
            ("甲方按月足额发放工资，并依法为乙方缴纳各项社会保险费用。", 12, 75, 350),
        ],
        9: [
            ("第十五条  双方签署与盖章页（第九页：签字盖章页）", 15, 75, 100),
            ("本合同一式两份，甲乙双方各执一份，自双方签字盖章之日起生效。", 12, 75, 155),
            (f"甲方（盖章）：{employer}", 13, 75, 280),
            (f"签署日期：{start_date}", 12, 75, 330),
            (f"乙方（签字）：{worker_name}", 13, 75, 440),
            (f"签署日期：{start_date}", 12, 75, 490),
        ],
    }

    for pno in range(1, 10):
        page = doc.new_page(width=595, height=842)
        lines = page_contents.get(
            pno,
            [
                (f"第 {pno} 页  劳动保护、保密纪律与通用条款", 15, 75, 100),
                ("双方严格遵守安全生产规章制度、商业秘密保护条款及职业道德规范。", 12, 75, 160),
            ],
        )
        for txt, fsize, x, y in lines:
            if font_file:
                page.insert_text((x, y), txt, fontsize=fsize, fontfile=font_file, fontname="cjk")
            else:
                page.insert_text((x, y), txt, fontsize=fsize)
        if font_file:
            page.insert_text((260, 800), f"第 {pno} 页 / 共 9 页", fontsize=10, fontfile=font_file, fontname="cjk")

        if pno == 9 and with_red_seal:
            # Draw crisp red official stamp image onto page 9
            stamp_img = Image.new("RGB", (180, 180), (255, 255, 255))
            sd = ImageDraw.Draw(stamp_img)
            _draw_red_official_stamp(sd, 90, 90, 78, employer, "劳动合同专用章")
            import io

            buf = io.BytesIO()
            stamp_img.save(buf, format="PNG")
            page.insert_image(fitz.Rect(210, 215, 355, 360), stream=buf.getvalue())

    doc.save(str(pdf_path))
    doc.close()
    return pdf_path


def _create_sample_word_template(out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tr = title_p.add_run("附件四：拟投入本项目团队人员汇总及简历表")
    tr.bold = True
    tr.font.size = Pt(15)

    p_sum = doc.add_paragraph()
    p_sum.add_run("一、拟投入本项目人员汇总表").bold = True

    sum_headers = ["序号", "拟任职务", "姓名", "性别", "年龄", "最高学历", "所学专业", "职称", "证书编号", "工作年限"]
    stbl = doc.add_table(rows=2, cols=len(sum_headers))
    stbl.style = "Table Grid"
    stbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for ci, htxt in enumerate(sum_headers):
        stbl.rows[0].cells[ci].text = htxt

    doc.add_paragraph()
    ph = doc.add_paragraph()
    ph.add_run("1.1 拟派人员简历及证明材料").bold = True

    # Single-person Resume Grid Table (6 rows, 4 cols)
    rtbl = doc.add_table(rows=7, cols=4)
    rtbl.style = "Table Grid"
    grid_rows = [
        ("姓名", "", "性别", ""),
        ("年龄", "", "拟任职务", ""),
        ("最高学历", "", "所学专业", ""),
        ("毕业院校", "", "毕业时间", ""),
        ("技术职称", "", "证书编号", ""),
        ("参加工作年限", "", "工作单位", ""),
    ]
    for ri, (k1, v1, k2, v2) in enumerate(grid_rows):
        rtbl.rows[ri].cells[0].text = k1
        rtbl.rows[ri].cells[1].text = v1
        rtbl.rows[ri].cells[2].text = k2
        rtbl.rows[ri].cells[3].text = v2

    # Row 6: Experience area (merged value area left blank for user authoring!)
    rtbl.rows[6].cells[0].text = "主要工作经历及近年类似项目业绩"
    merged_exp = rtbl.rows[6].cells[1].merge(rtbl.rows[6].cells[3])
    merged_exp.text = ""

    # Numbered attachment subheadings driving required_docs!
    for sub_h in [
        "1.1.1 身份证",
        "1.1.2 毕业证",
        "1.1.3 职称及资格证书",
        "1.1.4 劳动合同",
        "1.1.5 社保证明",
    ]:
        sp = doc.add_paragraph()
        sp.add_run(sub_h).bold = True

    doc.save(str(out_path))
    return out_path


def _create_cross_page_social_security_pdf(out_path: Path, roster_people: List[Tuple[str, str, str]]) -> Path:
    """
    Creates a realistic 3-page Multi-Person Social Security Roster PDF:
    - Page 1: Official Employer Header (参保单位：深圳市华智数字技术有限公司) + non-target employees (NO seal)
    - Page 2: Target candidates rows (NO unit header, NO seal -> tests cross-page bundling!)
    - Page 3: Tail employees + Official Red Social Security Bureau Seal!
    """
    out_path.parent.mkdir(parents=True, exist_ok=True)
    font_file = _find_cjk_font_path()
    doc = fitz.open()

    def write_txt(pg: Any, x: float, y: float, txt: str, sz: float = 11) -> None:
        if font_file:
            pg.insert_text((x, y), txt, fontsize=sz, fontfile=font_file, fontname="cjk")
        else:
            pg.insert_text((x, y), txt, fontsize=sz)

    # Page 1: Unit Header + 5 background staff
    p1 = doc.new_page(width=595, height=842)
    write_txt(p1, 155, 70, "深圳市社会保险参保人员缴费花名册（第1页/共3页）", 15)
    write_txt(p1, 55, 112, "参保单位名称：深圳市华智数字技术有限公司          单位社保编号：440305889120", 11)
    write_txt(p1, 55, 134, "参保缴费期间：2026年07月 至 2026年12月（连续正常参保缴费）", 11)
    p1.draw_line((50, 152), (545, 152))
    write_txt(p1, 58, 174, "序号      姓名        证件号码                养老/医疗/工伤/失业      参保状态", 11)
    p1.draw_line((50, 184), (545, 184))
    bg_p1 = [
        ("01", "刘建辉", "440301198704123015"),
        ("02", "黄敏仪", "440106199209184426"),
        ("03", "郭子豪", "440304199402112912"),
        ("04", "邓雅琴", "44030519911105622X"),
        ("05", "曾伟杰", "440306198807231531"),
    ]
    for idx, (sno, nm, idn) in enumerate(bg_p1):
        y = 215 + idx * 44
        write_txt(p1, 58, y, f"{sno}        {nm}      {idn}      正常参保(2026.07-2026.12)      已实缴", 11)
        p1.draw_line((50, y + 12), (545, y + 12), color=(0.82, 0.85, 0.88))

    # Page 2: Target candidates (no unit header, no red seal!)
    p2 = doc.new_page(width=595, height=842)
    write_txt(p2, 225, 65, "参保人员明细续表（第2页/共3页）", 13)
    p2.draw_line((50, 88), (545, 88))
    write_txt(p2, 58, 110, "序号      姓名        证件号码                养老/医疗/工伤/失业      参保状态", 11)
    p2.draw_line((50, 120), (545, 120))

    p2_rows = [
        ("06", "何俊凯", "440301199305142119"),
        *[(f"{7 + i:02d}", nm, idn) for i, (nm, idn, _) in enumerate(roster_people)],
        ("12", "彭丽华", "440305199608294128"),
    ]
    for idx, (sno, nm, idn) in enumerate(p2_rows):
        y = 158 + idx * 48
        write_txt(p2, 58, y, f"{sno}        {nm}      {idn}      正常参保(2026.07-2026.12)      已实缴", 11)
        p2.draw_line((50, y + 14), (545, y + 14), color=(0.82, 0.85, 0.88))

    # Page 3: Footer + Official Red Seal
    p3 = doc.new_page(width=595, height=842)
    write_txt(p3, 225, 65, "参保人员明细续表（第3页/共3页）", 13)
    p3.draw_line((50, 88), (545, 88))
    write_txt(p3, 58, 122, "13        谢志强      440301199003191815      正常参保(2026.07-2026.12)      已实缴", 11)
    p3.draw_line((50, 136), (545, 136), color=(0.82, 0.85, 0.88))
    write_txt(p3, 58, 220, "说明：本证明自打印之日起30日内有效，跨页须连同首页单位信息及本页业务专用章一并使用。", 10.5)
    write_txt(p3, 330, 340, "经办机构（盖章）：深圳市社会保险基金管理局", 12)
    write_txt(p3, 330, 370, "打印日期：2026年12月22日", 11)

    stamp_img = Image.new("RGB", (180, 180), (255, 255, 255))
    sd = ImageDraw.Draw(stamp_img)
    _draw_red_official_stamp(sd, 90, 90, 78, "深圳市社会保险基金管理局", "社保业务专用章")
    import io

    buf = io.BytesIO()
    stamp_img.save(buf, format="PNG")
    p3.insert_image(fitz.Rect(375, 270, 520, 415), stream=buf.getvalue())

    doc.save(str(out_path))
    doc.close()
    return out_path


def ensure_demo_environment() -> Dict[str, Any]:
    """
    Creates realistic offline test materials under 示例测试数据/ and seeds 2 initial Master Library
    employees if the database is currently empty.
    """
    demo_root = BASE_DIR / "示例测试数据"
    staging_src = demo_root / "_seed_sources"
    incoming_root = demo_root / "待核验新资料批次"
    template_dir = demo_root / "招标文件模板"
    social_dir = demo_root / "最新多人社保文件夹_不入库"

    id_chen = make_valid_id18("44030519890516241")
    id_lin = make_valid_id18("44010619950823312")
    id_zhou = make_valid_id18("44030419960312181")
    id_zhao = make_valid_id18("44030619981009261")
    id_wu = make_valid_id18("44010420010415121")

    with get_conn() as conn:
        regions = {r["region_name"]: r["id"] for r in conn.execute("SELECT * FROM regions").fetchall()}
        existing_cnt = conn.execute("SELECT COUNT(*) FROM persons").fetchone()[0]

    sz_id = regions.get("深圳总部", 1)
    gz_id = regions.get("广州分公司", 2)

    # 1. Seed 2 existing Master Library profiles if library is empty
    if existing_cnt == 0:
        # Person 1: 陈志远 (深圳总部, Senior Project Manager, complete docs including 9-page contract)
        c1_dir = staging_src / "陈志远"
        f1, b1 = _create_id_card_images(c1_dir, "陈志远", "男", "1989-05-16", id_chen, "2019-06-01", "长期")
        dip1 = _create_diploma_image(c1_dir, "陈志远", "男", "1989-05-16", "华南理工大学", "计算机科学与技术", "本科", "2012-06-28", "105611201205003812")
        cert1 = _create_certificate_image(c1_dir, "陈志远", "信息系统项目管理师", "高级", "信息系统项目管理", "2018201144030198", "2018-11-25", "长期有效")
        con1 = _create_9page_contract_pdf(c1_dir, "深圳市华智数字技术有限公司", "陈志远", id_chen, "2022-07-01", "2028-06-30")

        upsert_verified_person(
            {
                "id_number": id_chen,
                "name": "陈志远",
                "gender": "男",
                "birth_date": "1989-05-16",
                "id_valid_from": "2019-06-01",
                "id_valid_until": "9999-12-31",
                "id_is_permanent": True,
                "region_id": sz_id,
                "educations": [
                    {
                        "edu_level": "本科",
                        "degree_name": "工学学士学位",
                        "major_raw": "计算机科学与技术",
                        "is_full_time": True,
                        "school_name": "华南理工大学",
                        "grad_date": "2012-06-28",
                        "cert_no": "105611201205003812",
                        "has_chsi_proof": False,
                    }
                ],
                "contracts": [
                    {
                        "employer_name": "深圳市华智数字技术有限公司",
                        "start_date": "2022-07-01",
                        "end_date": "2028-06-30",
                        "is_open_ended": False,
                        "seal_detect_score": 0.91,
                        "seal_human_confirmed": True,
                        "extract_pages": [1, 3, 9],
                    }
                ],
                "certificates": [
                    {
                        "cert_category": "职称/资格证",
                        "cert_name": "信息系统项目管理师",
                        "cert_level": "高级",
                        "cert_major": "信息系统项目管理",
                        "cert_no": "2018201144030198",
                        "issue_date": "2018-11-25",
                        "valid_until": "9999-12-31",
                        "is_permanent": True,
                    }
                ],
                "attachments": [
                    {"doc_type": "ID_FRONT", "source_path": str(f1), "page_count": 1},
                    {"doc_type": "ID_BACK", "source_path": str(b1), "page_count": 1},
                    {"doc_type": "DIPLOMA", "source_path": str(dip1), "page_count": 1},
                    {"doc_type": "CERT", "label": "信息系统项目管理师", "source_path": str(cert1), "page_count": 1},
                    {"doc_type": "CONTRACT", "source_path": str(con1), "page_count": 9},
                ],
            }
        )

        # Person 2: 林晓雯 (广州分公司, qualified software engineer, admitted previously WITHOUT Labor Contract -> tests "资格达标·缺合同待补"!)
        c2_dir = staging_src / "林晓雯"
        f2, b2 = _create_id_card_images(c2_dir, "林晓雯", "女", "1995-08-23", id_lin, "2017-03-12", "2027-02-05")
        dip2 = _create_diploma_image(c2_dir, "林晓雯", "女", "1995-08-23", "广东工业大学", "软件工程", "本科", "2017-06-25", "118451201705006219")
        cert2 = _create_certificate_image(c2_dir, "林晓雯", "软件设计师", "中级", "软件设计", "2020105544010882", "2020-11-18", "长期有效")

        upsert_verified_person(
            {
                "id_number": id_lin,
                "name": "林晓雯",
                "gender": "女",
                "birth_date": "1995-08-23",
                "id_valid_from": "2017-03-12",
                "id_valid_until": "2027-02-05",
                "id_is_permanent": False,
                "region_id": gz_id,
                "notes": "上次简易项目入库（未收录劳动合同），且身份证近90天内即将到期预警",
                "educations": [
                    {
                        "edu_level": "本科",
                        "degree_name": "工学学士学位",
                        "major_raw": "软件工程",
                        "is_full_time": True,
                        "school_name": "广东工业大学",
                        "grad_date": "2017-06-25",
                        "cert_no": "118451201705006219",
                        "has_chsi_proof": False,
                    }
                ],
                "contracts": [],
                "certificates": [
                    {
                        "cert_category": "职称/资格证",
                        "cert_name": "软件设计师",
                        "cert_level": "中级",
                        "cert_major": "软件设计",
                        "cert_no": "2020105544010882",
                        "issue_date": "2020-11-18",
                        "valid_until": "9999-12-31",
                        "is_permanent": True,
                    }
                ],
                "attachments": [
                    {"doc_type": "ID_FRONT", "source_path": str(f2), "page_count": 1},
                    {"doc_type": "ID_BACK", "source_path": str(b2), "page_count": 1},
                    {"doc_type": "DIPLOMA", "source_path": str(dip2), "page_count": 1},
                    {"doc_type": "CERT", "label": "软件设计师", "source_path": str(cert2), "page_count": 1},
                ],
            }
        )

    # 2. Generate 3 incoming raw candidate folders for live OCR & verification demo
    if not (incoming_root / "深圳总部" / "周明轩").exists():
        # Candidate A: 周明轩 (HR roster claims wrong major "电子商务" & wrong grad year "2022-07-01", actual scans prove "网络工程" & "2018-06-26"!)
        z_dir = incoming_root / "深圳总部" / "周明轩"
        _create_id_card_images(z_dir, "周明轩", "男", "1996-03-12", id_zhou, "2020-05-10", "2030-05-10")
        _create_diploma_image(z_dir, "周明轩", "男", "1996-03-12", "深圳大学", "网络工程", "本科", "2018-06-26", "105901201805001924")
        _create_certificate_image(z_dir, "周明轩", "系统架构设计师", "高级", "系统架构设计", "2022201944030771", "2022-11-20", "长期有效")
        _create_9page_contract_pdf(z_dir, "深圳市华智数字技术有限公司", "周明轩", id_zhou, "2023-03-01", "2029-02-28")

        # Candidate B: 赵宇航 (Clean qualified R&D Engineer)
        zy_dir = incoming_root / "深圳总部" / "赵宇航"
        _create_id_card_images(zy_dir, "赵宇航", "男", "1998-10-09", id_zhao, "2021-10-15", "2031-10-15")
        _create_diploma_image(zy_dir, "赵宇航", "男", "1998-10-09", "暨南大学", "信息安全", "本科", "2020-06-28", "105591202005004410")
        _create_certificate_image(zy_dir, "赵宇航", "网络工程师", "中级", "计算机网络", "2022103344030519", "2022-05-28", "长期有效")
        _create_9page_contract_pdf(zy_dir, "深圳市华智数字技术有限公司", "赵宇航", id_zhao, "2024-01-01", "2027-12-31")

        # Candidate C: 吴建国 (Disqualified! ID card expired on 2025-08-10 + non-full-time + insufficient years)
        w_dir = incoming_root / "广州分公司" / "吴建国"
        _create_id_card_images(w_dir, "吴建国", "男", "2001-04-15", id_wu, "2020-08-10", "2025-08-10")
        _create_diploma_image(w_dir, "吴建国", "男", "2001-04-15", "广州某继续教育学院", "工商管理", "专科", "2024-06-30", "139121202406008112", full_time=False)

        # Save HR's error-prone claims file
        hr_claims = {
            "周明轩": {
                "name": "周明轩",
                "edu_level": "本科",
                "major_raw": "电子商务",
                "grad_date": "2022-07-01",
                "cert_name": "中级工程师",
            },
            "赵宇航": {
                "name": "赵宇航",
                "edu_level": "本科",
                "major_raw": "信息安全",
                "grad_date": "2020-06-28",
                "cert_name": "网络工程师",
            },
        }
        (incoming_root / "HR原始花名册_含错误示范.json").write_text(
            json.dumps(hr_claims, ensure_ascii=False, indent=2), encoding="utf-8"
        )

    # 3. Generate sample tender Word template
    tpl_path = template_dir / "某智慧政务平台投标人员简历模板.docx"
    if not tpl_path.exists():
        _create_sample_word_template(tpl_path)

    # 4. Generate 3-page cross-page Multi-Person Social Security PDF
    ss_pdf = social_dir / "2026年12月参保人员花名册_跨页公章版.pdf"
    if not ss_pdf.exists():
        _create_cross_page_social_security_pdf(
            ss_pdf,
            [
                ("陈志远", id_chen, "深圳总部"),
                ("周明轩", id_zhou, "深圳总部"),
                ("赵宇航", id_zhao, "深圳总部"),
                ("林晓雯", id_lin, "广州分公司"),
            ],
        )

    # Clean temporary seed staging folder
    if staging_src.exists():
        import shutil

        shutil.rmtree(staging_src, ignore_errors=True)

    return {
        "demo_root": str(demo_root),
        "incoming_batch_dir": str(incoming_root),
        "sample_template_path": str(tpl_path),
        "sample_social_security_dir": str(social_dir),
        "sample_requirements_text": (
            "投标截止日（核验基准日）：2026年12月25日。各类证照及劳动合同有效期在基准日须合法有效。\n"
            "1、项目经理 1人：具有全日制本科及以上学历，计算机类相关专业，8年以上工作经验，持有高级工程师或软考信息系统项目管理师（等效高级）资格证书，提供身份证、毕业证、职称/资格证、劳动合同及社保证明。\n"
            "2、技术负责人 1人：具有全日制本科及以上学历，计算机类相关专业，6年以上工作经验，持有高级工程师或系统架构设计师（等效）证书，提供身份证、毕业证、资格证、劳动合同及社保证明。\n"
            "3、软件工程师 1人：本科及以上学历，计算机类或电子信息类专业，4年以上工作经验，持有中级工程师及以上（信息/IT等效）证书，提供身份证、毕业证、资格证、劳动合同及社保证明。"
        ),
    }

#!/usr/bin/env python3
"""Deterministically generate the bundled runnable example under examples/lab_report/.

Uses fictional university/student identifiers (zero personal data) while reproducing
authentic real-world .docx template hazards: fragmented cover runs, multi-slot cover
lines, missing hard page break before the main table, outer-thick/inner-thin borders,
red instructional prompt hints, and an hRule='exact' row height trap.
"""

from __future__ import annotations

import json
from pathlib import Path

import pymupdf
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

EXAMPLE_DIR = Path(__file__).resolve().parent
SHOTS_DIR = EXAMPLE_DIR / "screenshots"


def _set_font(
    run,
    east_asia: str = "宋体",
    ascii_font: str = "Times New Roman",
    size_pt: float = 10.5,
    bold: bool = False,
    color: RGBColor | None = None,
    underline: bool = False,
) -> None:
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    if underline:
        run.underline = True
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), ascii_font)
    r_fonts.set(qn("w:hAnsi"), ascii_font)
    r_fonts.set(qn("w:eastAsia"), east_asia)


def _set_table_borders(table, outer_sz: str = "12", inner_sz: str = "4") -> None:
    tbl_pr = table._tbl.tblPr
    tbl_pr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="{outer_sz}" w:space="0" w:color="000000"/>'
            f'  <w:left w:val="single" w:sz="{outer_sz}" w:space="0" w:color="000000"/>'
            f'  <w:bottom w:val="single" w:sz="{outer_sz}" w:space="0" w:color="000000"/>'
            f'  <w:right w:val="single" w:sz="{outer_sz}" w:space="0" w:color="000000"/>'
            f'  <w:insideH w:val="single" w:sz="{inner_sz}" w:space="0" w:color="000000"/>'
            f'  <w:insideV w:val="single" w:sz="{inner_sz}" w:space="0" w:color="000000"/>'
            f"</w:tblBorders>"
        )
    )


def _set_cell_margins(table, top: int = 110, bottom: int = 110, left: int = 160, right: int = 160) -> None:
    table._tbl.tblPr.append(
        parse_xml(
            f'<w:tblCellMar {nsdecls("w")}>'
            f'  <w:top w:w="{top}" w:type="dxa"/>'
            f'  <w:left w:w="{left}" w:type="dxa"/>'
            f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
            f'  <w:right w:w="{right}" w:type="dxa"/>'
            f"</w:tblCellMar>"
        )
    )


def build_example_template(path: Path) -> None:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.18)
    sec.right_margin = Cm(3.18)
    sec.different_first_page_header_footer = True

    hdr_p = sec.header.paragraphs[0]
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _set_font(hdr_p.add_run("计算机与软件学院 · 课程实验报告"), "宋体", "Times New Roman", 9, color=RGBColor(0x66, 0x66, 0x66))

    ftr_p = sec.footer.paragraphs[0]
    ftr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(ftr_p.add_run("第 "), "宋体", "Times New Roman", 9)
    ftr_p._p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>'))
    _set_font(ftr_p.add_run(" 页"), "宋体", "Times New Roman", 9)

    for _ in range(2):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(6)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(12)
    title_p.paragraph_format.space_after = Pt(36)
    _set_font(title_p.add_run("高校课程实验报告"), "黑体", "SimHei", 24, bold=True)

    def add_cover_line(parts: list[tuple[str, bool]], left_indent_cm: float = 0.5, space_after: float = 18) -> None:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(left_indent_cm)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.5
        for txt, ul in parts:
            _set_font(p.add_run(txt), "黑体", "SimHei", 14, bold=True, underline=ul)

    add_cover_line([("课程", False), ("名称：", False), ("  ", False), ("      计算机安全导论        ", True)])
    add_cover_line([("实验项目名称：", False), ("  ", False), ("     Linux 防火墙实验        ", True)])
    add_cover_line([("学院：", False), ("  ", False), ("        计算机与软件学院      ", True)], left_indent_cm=1.5)
    add_cover_line([("专", False), ("业：", False), ("                       ", True)])
    add_cover_line([("指导教师：", False), ("  ", False), ("      王明教授       ", True)])
    add_cover_line([
        ("报告人：", False), ("      ", True),
        (" 学号：", False), ("          ", True),
        (" 班级：", False), ("        ", True),
    ])
    add_cover_line([("实验时间：", False), ("                    ", True)])
    add_cover_line([("实验报告提交时间：", False), ("                ", True)], space_after=36)

    # Deliberately omit hard page break before table to mirror common institutional template layouts
    org_p = doc.add_paragraph()
    org_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    org_p.paragraph_format.space_before = Pt(24)
    org_p.paragraph_format.space_after = Pt(6)
    _set_font(org_p.add_run("教务部制"), "宋体", "SimSun", 10.5)

    table = doc.add_table(rows=8, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(table, outer_sz="12", inner_sz="4")
    _set_cell_margins(table, top=110, bottom=110, left=160, right=160)
    for row in table.rows:
        row.cells[0].width = Cm(14.64)

    def fill_cell(
        row_idx: int,
        heading: str,
        lines: list[str],
        color: RGBColor | None = None,
        min_cm: float | None = None,
        exact: bool = False,
    ) -> None:
        cell = table.rows[row_idx].cells[0]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        p0 = cell.paragraphs[0]
        p0.paragraph_format.space_before = Pt(2)
        p0.paragraph_format.space_after = Pt(6)
        p0.paragraph_format.line_spacing = 1.35
        _set_font(p0.add_run(heading), "宋体", "Times New Roman", 10.5)

        for ln in lines:
            p = cell.add_paragraph()
            p.paragraph_format.first_line_indent = Cm(0.74)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.35
            _set_font(p.add_run(ln), "宋体", "Times New Roman", 10.5, color=color)

        if min_cm is not None:
            table.rows[row_idx].height = Cm(min_cm)
            table.rows[row_idx].height_rule = (
                WD_ROW_HEIGHT_RULE.EXACTLY if exact else WD_ROW_HEIGHT_RULE.AT_LEAST
            )

    fill_cell(
        0,
        "实验目的与要求：",
        [
            "通过配置 iptables 防火墙按协议与端口过滤内外网访问流量（如 FTP、ICMP Ping 测试等），掌握 netfilter/iptables 规则链的添加、查看与验证方法，并理解状态检测与默认策略在边界安全中的作用。"
        ],
    )
    fill_cell(1, "实验环境：", ["Ubuntu 22.04 LTS / Linux netfilter-iptables 实验容器环境"], min_cm=2.0)
    fill_cell(
        2,
        "实验原理：",
        [
            "iptables 是与 Linux 内核 netfilter 框架集成的 IP 包过滤系统，通过表（filter、nat、mangle）与内置链（INPUT、OUTPUT、FORWARD）组织匹配规则。",
            "数据包进入网络协议栈后按规则顺序自上而下匹配，命中后执行 ACCEPT、DROP、REJECT 或 LOG 等目标动作，从而实现精细化网络访问控制。",
        ],
    )
    fill_cell(
        3,
        "实验内容：",
        ["1. 配置 iptables 规则禁止外部访问 FTP 服务（TCP 21 端口）", "2. 配置 iptables 规则禁止外部 ICMP Ping 探测"],
        min_cm=2.2,
    )
    fill_cell(
        4,
        "实验步骤与结果：",
        ["（依照实验内容，逐条撰写操作命令、结果分析并附关键实验截图）"],
        color=RGBColor(0xFF, 0x00, 0x00),
        min_cm=4.2,
        exact=True,
    )
    fill_cell(
        5,
        "实验结论：",
        ["（撰写实验收获、问题排查记录与安全思考）"],
        color=RGBColor(0xFF, 0x00, 0x00),
        min_cm=3.8,
    )

    c6 = table.rows[6].cells[0]
    table.rows[6].height = Cm(8.2)
    table.rows[6].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    p6_0 = c6.paragraphs[0]
    p6_0.paragraph_format.space_after = Pt(64)
    _set_font(p6_0.add_run("指导教师批阅意见："), "宋体", "Times New Roman", 10.5)
    p6_1 = c6.add_paragraph()
    p6_1.paragraph_format.space_after = Pt(56)
    _set_font(p6_1.add_run("成绩评定："), "宋体", "Times New Roman", 10.5)
    p6_2 = c6.add_paragraph()
    p6_2.paragraph_format.left_indent = Cm(5.5)
    p6_2.paragraph_format.space_after = Pt(6)
    _set_font(p6_2.add_run("指导教师签字："), "宋体", "Times New Roman", 10.5)
    p6_3 = c6.add_paragraph()
    p6_3.paragraph_format.left_indent = Cm(6.0)
    _set_font(p6_3.add_run("年   月   日"), "宋体", "Times New Roman", 10.5)

    fill_cell(7, "备注：", [], min_cm=2.5)

    n1 = doc.add_paragraph()
    n1.paragraph_format.space_before = Pt(6)
    n1.paragraph_format.space_after = Pt(2)
    _set_font(n1.add_run("注：1、报告内的项目或内容设置，可根据实际课程要求加以调整和补充。"), "宋体", "Times New Roman", 10.5)
    n2 = doc.add_paragraph()
    n2.paragraph_format.left_indent = Cm(0.74)
    _set_font(n2.add_run("2、教师批改学生实验报告时间应在提交后 10 日内完成。"), "宋体", "Times New Roman", 10.5)

    doc.save(str(path))


def _render_terminal_png(path: Path, title: str, lines: list[tuple[str, str]], width: int = 1440, height: int = 740) -> None:
    doc = pymupdf.open()
    page = doc.new_page(width=width, height=height)
    page.draw_rect(pymupdf.Rect(0, 0, width, height), color=(0.12, 0.14, 0.18), fill=(0.11, 0.13, 0.17))
    page.draw_rect(pymupdf.Rect(0, 0, width, 54), color=(0.18, 0.20, 0.25), fill=(0.17, 0.19, 0.24))
    for idx, col in enumerate([(0.95, 0.36, 0.34), (0.98, 0.74, 0.22), (0.24, 0.80, 0.38)]):
        page.draw_circle(pymupdf.Point(28 + idx * 28, 27), 9, color=col, fill=col)
    page.insert_text(pymupdf.Point(120, 34), title, fontsize=20, fontname="helv", color=(0.82, 0.86, 0.92))
    page.draw_rect(pymupdf.Rect(1, 1, width - 1, height - 1), color=(0.28, 0.32, 0.40), width=2)

    palette = {
        "cmd": (0.45, 0.92, 0.56),
        "err": (0.98, 0.46, 0.44),
        "hi": (0.46, 0.78, 0.99),
        "out": (0.88, 0.90, 0.93),
    }
    y = 98
    for text, kind in lines:
        page.insert_text(pymupdf.Point(28, y), text, fontsize=19, fontname="cour", color=palette.get(kind, palette["out"]))
        y += 30

    pix = page.get_pixmap(dpi=120)
    path.parent.mkdir(parents=True, exist_ok=True)
    pix.save(str(path))
    doc.close()


def main() -> None:
    SHOTS_DIR.mkdir(parents=True, exist_ok=True)
    build_example_template(EXAMPLE_DIR / "template.docx")

    _render_terminal_png(
        SHOTS_DIR / "shot_1_ftp_block.png",
        "root@lab-fw:~  [Task 1: iptables Block FTP (TCP/21)]",
        [
            ("root@lab-fw:~# iptables -F && iptables -X", "cmd"),
            ("root@lab-fw:~# iptables -A INPUT -p tcp --dport 21 -j DROP", "cmd"),
            ("root@lab-fw:~# iptables -A OUTPUT -p tcp --sport 21 -j DROP", "cmd"),
            ("root@lab-fw:~# iptables -L -n --line-numbers", "cmd"),
            ("Chain INPUT (policy ACCEPT)", "hi"),
            ("num  target     prot opt source               destination", "out"),
            ("1    DROP       tcp  --  0.0.0.0/0            0.0.0.0/0            tcp dpt:21", "out"),
            ("", "out"),
            ("Chain OUTPUT (policy ACCEPT)", "hi"),
            ("1    DROP       tcp  --  0.0.0.0/0            0.0.0.0/0            tcp spt:21", "out"),
            ("", "out"),
            ("student@client:~$ ftp 192.168.10.10", "cmd"),
            ("ftp: connect to address 192.168.10.10: Connection timed out", "err"),
            ("[Verified: TCP/21 FTP traffic dropped by INPUT rule #1]", "hi"),
        ],
    )

    _render_terminal_png(
        SHOTS_DIR / "shot_2_ping_block.png",
        "root@lab-fw:~  [Task 2: iptables Block ICMP Ping]",
        [
            ("root@lab-fw:~# iptables -A INPUT -p icmp --icmp-type echo-request -j DROP", "cmd"),
            ("root@lab-fw:~# iptables -L INPUT -n -v --line-numbers", "cmd"),
            ("Chain INPUT (policy ACCEPT 42 packets, 3184 bytes)", "hi"),
            ("num   pkts bytes target  prot opt in  out  source     destination", "out"),
            ("1        4   240 DROP    tcp  --  *   *    0.0.0.0/0  0.0.0.0/0  tcp dpt:21", "out"),
            ("2        4   336 DROP    icmp --  *   *    0.0.0.0/0  0.0.0.0/0  icmptype 8", "out"),
            ("", "out"),
            ("student@client:~$ ping -c 4 192.168.10.10", "cmd"),
            ("PING 192.168.10.10 (192.168.10.10) 56(84) bytes of data.", "out"),
            ("--- 192.168.10.10 ping statistics ---", "out"),
            ("4 packets transmitted, 0 received, 100% packet loss, time 3062ms", "err"),
            ("[Verified: 4 ICMP echo-request packets matched & dropped (336 bytes)]", "hi"),
        ],
    )

    payload = {
        "cover_fields": {
            "专业": "网络空间安全",
            "报告人": "张明远",
            "学号": "2026150042",
            "班级": "网安2班",
            "实验时间": "2026年5月10日",
            "实验报告提交时间": "2026年5月12日",
        },
        "sections": {
            "实验步骤与结果": [
                {"type": "subheading", "text": "1. 配置 iptables 禁止访问 FTP 服务（TCP 21 端口）"},
                {
                    "type": "paragraph",
                    "text": "登录实验防火墙节点（192.168.10.10），先清空现有过滤规则链，再在 INPUT 与 OUTPUT 链中分别添加丢弃 TCP 21 端口控制连接的 DROP 规则，随后从客户端节点发起 FTP 连接验证拦截效果。",
                },
                {
                    "type": "code",
                    "text": (
                        "iptables -F && iptables -X\n"
                        "iptables -A INPUT -p tcp --dport 21 -j DROP\n"
                        "iptables -A OUTPUT -p tcp --sport 21 -j DROP\n"
                        "iptables -L -n --line-numbers"
                    ),
                },
                {
                    "type": "paragraph",
                    "text": "验证结果：规则生效后，客户端执行 ftp 192.168.10.10 返回 Connection timed out，说明防火墙已成功拦截外部 FTP 访问请求，如图 1 所示。",
                },
                {
                    "type": "image",
                    "path": "screenshots/shot_1_ftp_block.png",
                    "caption": "图 1  配置 iptables 禁止访问 FTP 服务及客户端连接超时验证",
                    "max_width_ratio": 0.92,
                },
                {"type": "subheading", "text": "2. 配置 iptables 禁止访问 ICMP Ping 探测"},
                {
                    "type": "paragraph",
                    "text": "在 INPUT 链追加针对 ICMP Echo Request（类型 8）报文的 DROP 规则，屏蔽外部主机的 ping 存活探测，并通过 iptables -L INPUT -n -v 核对命中数据包与字节计数。",
                },
                {
                    "type": "code",
                    "text": (
                        "iptables -A INPUT -p icmp --icmp-type echo-request -j DROP\n"
                        "iptables -L INPUT -n -v --line-numbers"
                    ),
                },
                {
                    "type": "paragraph",
                    "text": "验证结果：客户端执行 ping -c 4 192.168.10.10 后 4 个探测包全部丢失（100% packet loss），防火墙规则 #2 计数器准确增长至 4 pkts / 336 bytes，如图 2 所示。",
                },
                {
                    "type": "image",
                    "path": "screenshots/shot_2_ping_block.png",
                    "caption": "图 2  配置 iptables 禁止 ICMP Ping 探测及规则命中统计截图",
                    "max_width_ratio": 0.92,
                },
            ],
            "实验结论": [
                {
                    "type": "paragraph",
                    "text": "本次实验完成了 Linux netfilter/iptables 包过滤防火墙核心规则的配置与验证。通过在 INPUT/OUTPUT 链精确匹配传输层端口（TCP 21）与网络层 ICMP 报文类型（echo-request），成功阻断了非授权的 FTP 连接与 Ping 主机探测。",
                },
                {
                    "type": "paragraph",
                    "text": "收获与思考：第一，iptables 规则按自上而下顺序匹配，生产环境应遵循“默认拒绝、按需放行”的最小权限原则；第二，DROP 静默丢包有助于减少边界暴露，而 REJECT 能更快反馈拒绝原因，需按安全域合理选择；第三，结合 -v 计数器与 -j LOG 可高效完成异常流量审计与规则排错。",
                },
            ],
        },
        "keep_together_headings": ["指导教师批阅意见", "备注"],
    }
    (EXAMPLE_DIR / "payload.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    print(f"Generated runnable example under: {EXAMPLE_DIR}")


if __name__ == "__main__":
    main()

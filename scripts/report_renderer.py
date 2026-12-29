# -*- coding: utf-8 -*-
"""
课程目标达成度报告 Word (.docx) 与 计算表格 Excel (.xlsx) 渲染引擎 (report_renderer.py)
特性：
1. 直接基于学院官方模板 9.1（矩阵内课程）或 9.2（矩阵外课程）克隆封面、双面打印分节符与页眉页脚；
2. 动态适配任意数量的课程目标（2个、3个、4个…）及任意平时考核组合；
3. 自动清除模板残留黄色高亮、占位符，嵌入 300-DPI 柱状图与个体达成度点状图；
4. 同步产出带完整动态公式（AVERAGE/SUM/ROUND/MIN）的 Excel 达成度计算表格；
5. 内置生成后全文一致性自检（校验零模板残留、零高亮、达成度数值完全同步）。
"""
import copy
import os
import re
from typing import Dict, List, Optional

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
import openpyxl
from openpyxl.chart import BarChart, Reference, ScatterChart, Series
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

CN_NUMS = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九", "十"]


def cn_num(n: int) -> str:
    return CN_NUMS[n] if 0 <= n < len(CN_NUMS) else str(n)


def fmt_pct(w: float) -> str:
    val = round(w * 100.0, 2)
    if abs(val - round(val)) < 1e-4:
        return f"{int(round(val))}%"
    return f"{val:g}%"


def _set_run_font(run, font_cn: str = "仿宋", font_en: str = "Times New Roman", size_pt: float = 12.0, bold: bool = False):
    run.bold = bold
    run.font.size = Pt(size_pt)
    run.font.name = font_en
    run.font.color.rgb = RGBColor(0, 0, 0)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_cn)
    rFonts.set(qn('w:ascii'), font_en if font_cn != "黑体" else "黑体")
    rFonts.set(qn('w:hAnsi'), font_en if font_cn != "黑体" else "黑体")


def _insert_p_before(ref, text: str = "", font_cn: str = "仿宋", size_pt: float = 12.0,
                     bold: bool = False, align: str = "both", first_line_pt: float = 24.0,
                     space_before_pt: float = 0.0, space_after_pt: float = 0.0, line_multiple: float = 1.5,
                     keep_with_next: bool = False):
    """在 ref=(doc, sect_el) 之前插入格式规范的段落"""
    doc, ref_el = ref
    p = doc.add_paragraph()
    ref_el.addprevious(p._p)

    pf = p.paragraph_format
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    if first_line_pt > 0:
        pf.first_line_indent = Pt(first_line_pt)
    if space_before_pt > 0:
        pf.space_before = Pt(space_before_pt)
    if space_after_pt > 0:
        pf.space_after = Pt(space_after_pt)
    pf.line_spacing = line_multiple
    pf.keep_with_next = keep_with_next

    if text:
        run = p.add_run(text)
        _set_run_font(run, font_cn=font_cn, size_pt=size_pt, bold=bold)
    return p


def _insert_table_before(doc, ref, rows: int, cols: int, col_widths_cm: List[float]):
    """创建带标准黑色细边框、居中对齐的表格并移动到 ref_el 之前"""
    ref_el = ref[1] if isinstance(ref, tuple) else ref
    tbl = doc.add_table(rows=rows, cols=cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    ref_el.addprevious(tbl._tbl)

    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '</w:tblBorders>'
    )
    old_b = tblPr.find(qn('w:tblBorders'))
    if old_b is not None:
        tblPr.remove(old_b)
    tblPr.append(borders)

    cell_mar = parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        '<w:top w:w="75" w:type="dxa"/>'
        '<w:left w:w="85" w:type="dxa"/>'
        '<w:bottom w:w="75" w:type="dxa"/>'
        '<w:right w:w="85" w:type="dxa"/>'
        '</w:tblCellMar>'
    )
    old_m = tblPr.find(qn('w:tblCellMar'))
    if old_m is not None:
        tblPr.remove(old_m)
    tblPr.append(cell_mar)

    tbl_layout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
    old_l = tblPr.find(qn('w:tblLayout'))
    if old_l is not None:
        tblPr.remove(old_l)
    tblPr.append(tbl_layout)

    # 同步设置 tblGrid 的 gridCol 宽度
    tblGrid = tbl._tbl.tblGrid
    if tblGrid is not None:
        for gc in list(tblGrid):
            tblGrid.remove(gc)
        for w_cm in col_widths_cm:
            gc = OxmlElement('w:gridCol')
            gc.set(qn('w:w'), str(int(round(w_cm * 567))))
            tblGrid.append(gc)

    for r in tbl.rows:
        for c_i, w_cm in enumerate(col_widths_cm):
            r.cells[c_i].width = Cm(w_cm)
    return tbl


def _set_cell(cell, text: str, bold: bool = False, align: str = "center",
              font_cn: str = "宋体", size_pt: float = 10.5):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.text = ""
    for extra_p in cell.paragraphs[1:]:
        p_el = extra_p._element
        p_el.getparent().remove(p_el)

    if align == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif align == "both":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    pf = p.paragraph_format
    pf.space_before = Pt(1.5)
    pf.space_after = Pt(1.5)
    pf.line_spacing = 1.2

    lines = str(text).split("\n")
    for idx, line in enumerate(lines):
        if idx > 0:
            p.add_run().add_break()
        run = p.add_run(line)
        _set_run_font(run, font_cn=font_cn, size_pt=size_pt, bold=bold)


def _set_repeat_table_header(row):
    """按用户排版规范：跨页表格不再重复添加表头；仅给首表头段落加 keep_with_next 防止表头单独孤立在页底"""
    for tc in row.cells:
        for p in tc.paragraphs:
            p.paragraph_format.keep_with_next = True


def _update_cover_paragraph(p, label: str, value: str):
    """保持模板封面原有字体字号与缩进，仅替换冒号后的内容"""
    # 清除多余 run，保留首个带样式的 run
    full_text = f"{label}{value}"
    if p.runs:
        first_run = p.runs[0]
        # 尝试继承原缩进前缀空格
        orig = "".join(r.text for r in p.runs)
        m_lead = re.match(r'^(\s*)', orig)
        lead = m_lead.group(1) if m_lead else ""
        first_run.text = f"{lead}{full_text}"
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        run = p.add_run(full_text)
        _set_run_font(run, font_cn="仿宋", size_pt=16.0, bold=False)


def render_word_report(template_dir: str, config: Dict, merged_data: Dict,
                       att_result: Dict, chart_paths: Dict, out_docx: str):
    """基于学院模板 9.1 / 9.2 渲染完整的 Word 报告（优先读取内置脱敏模板，兼容原中文文件名模板）"""
    in_matrix = bool(config.get("in_matrix", True))
    candidates = (
        [
            "template_9_1_in_matrix.docx",
            "信息工程学院模板文件9.1+课程目标达成情况分析及持续改进报告-适用于本科矩阵中的课程20260717.docx",
        ]
        if in_matrix else
        [
            "template_9_2_out_matrix.docx",
            "信息工程学院模板文件9.2+课程目标达成情况分析及持续改进报告-适用于本科矩阵中没有的课程20260717.docx",
        ]
    )
    tpl_path = None
    for cand in candidates:
        p = os.path.join(template_dir, cand)
        if os.path.exists(p):
            tpl_path = p
            break
    if not tpl_path:
        raise FileNotFoundError(f"未在模板目录 {template_dir} 中找到 9.1/9.2 模板文件: {candidates}")
    doc = docx.Document(tpl_path)
    body = doc._body._body

    cinfo = config["course_info"]
    cname = cinfo["course_name"]
    cname_book = f"《{cname}》" if not cname.startswith("《") else cname

    # 1. 更新封面四项信息（位于前两个分节符之前）
    for p in doc.paragraphs[:16]:
        t = p.text.strip()
        if t.startswith("课程名称"):
            _update_cover_paragraph(p, "课程名称： ", cname)
        elif t.startswith("课程负责人"):
            _update_cover_paragraph(p, "课程负责人：", cinfo["course_leader"])
        elif t.startswith("任课教师"):
            _update_cover_paragraph(p, "任课教师：  ", cinfo["instructors"])
        elif t.startswith("开课学期"):
            _update_cover_paragraph(p, "开课学期：  ", cinfo["semester"])

    # 2. 找到封面后的第二个 sectPr 段落，移除其后到末尾 sectPr 之间的所有旧正文元素
    sect_indices = []
    children = list(body)
    for idx, el in enumerate(children):
        if el.tag.endswith('}p') and el.find('.//' + qn('w:sectPr')) is not None:
            sect_indices.append(idx)

    start_clear_idx = sect_indices[-1] + 1 if sect_indices else 17
    final_sect_el = body.find(qn('w:sectPr'))

    for el in children[start_clear_idx:]:
        if el is final_sect_el:
            continue
        body.remove(el)

    ref = (doc, final_sect_el)
    sec_no = 1

    # ==================== 一、课程信息 ====================
    _insert_p_before(
        ref, f"{cn_num(sec_no)}、课程信息", font_cn="黑体", size_pt=15.0, bold=True,
        align="left", first_line_pt=15.0, space_before_pt=7.8, space_after_pt=7.8, keep_with_next=True
    )
    sec_no += 1

    t_info = _insert_table_before(doc, ref, 8, 6, [2.4, 2.6, 2.2, 2.6, 2.2, 3.0])
    # R0: 课程名称 | [1..5]
    t_info.cell(0, 1).merge(t_info.cell(0, 5))
    _set_cell(t_info.cell(0, 0), "课程名称", bold=True)
    _set_cell(t_info.cell(0, 1), cname)
    # R1: 课程代码 | val | 课程类别 | val | 修课要求 | val
    _set_cell(t_info.cell(1, 0), "课程代码", bold=True)
    _set_cell(t_info.cell(1, 1), cinfo["course_code"])
    _set_cell(t_info.cell(1, 2), "课程类别", bold=True)
    _set_cell(t_info.cell(1, 3), cinfo["course_category"])
    _set_cell(t_info.cell(1, 4), "修课要求", bold=True)
    _set_cell(t_info.cell(1, 5), cinfo["requirement"])
    # R2: 课程总学分 | [1..2] | 总学时 | [4..5]
    t_info.cell(2, 1).merge(t_info.cell(2, 2))
    t_info.cell(2, 4).merge(t_info.cell(2, 5))
    _set_cell(t_info.cell(2, 0), "课程总学分", bold=True)
    _set_cell(t_info.cell(2, 1), str(cinfo["credits"]))
    _set_cell(t_info.cell(2, 3), "总学时", bold=True)
    _set_cell(t_info.cell(2, 4), str(cinfo["total_hours"]))
    # R3: 理论学时 | [1..2] | 实践学时 | [4..5]
    t_info.cell(3, 1).merge(t_info.cell(3, 2))
    t_info.cell(3, 4).merge(t_info.cell(3, 5))
    _set_cell(t_info.cell(3, 0), "理论学时", bold=True)
    _set_cell(t_info.cell(3, 1), str(cinfo["theory_hours"]))
    _set_cell(t_info.cell(3, 3), "实践学时", bold=True)
    _set_cell(t_info.cell(3, 4), str(cinfo["practice_hours"]))
    # R4: 适用专业 | [1..5]
    t_info.cell(4, 1).merge(t_info.cell(4, 5))
    _set_cell(t_info.cell(4, 0), "适用专业", bold=True)
    _set_cell(t_info.cell(4, 1), cinfo["applicable_major"])
    # R5: 开课单位 | [1..2] | 开课学期 | [4..5]
    t_info.cell(5, 1).merge(t_info.cell(5, 2))
    t_info.cell(5, 4).merge(t_info.cell(5, 5))
    _set_cell(t_info.cell(5, 0), "开课单位", bold=True)
    _set_cell(t_info.cell(5, 1), cinfo.get("department", "信息工程学院"))
    _set_cell(t_info.cell(5, 3), "开课学期", bold=True)
    _set_cell(t_info.cell(5, 4), cinfo["semester"])
    # R6: 先修课程 | [1..5]
    t_info.cell(6, 1).merge(t_info.cell(6, 5))
    _set_cell(t_info.cell(6, 0), "先修课程", bold=True)
    _set_cell(t_info.cell(6, 1), cinfo.get("prerequisites") or "无")
    # R7: 后续课程 | [1..5]
    t_info.cell(7, 1).merge(t_info.cell(7, 5))
    _set_cell(t_info.cell(7, 0), "后续课程", bold=True)
    _set_cell(t_info.cell(7, 1), cinfo.get("subsequent_courses") or "无")

    # ==================== 二、课程目标 ====================
    _insert_p_before(
        ref, f"{cn_num(sec_no)}、课程目标", font_cn="黑体", size_pt=15.0, bold=True,
        align="left", first_line_pt=15.0, space_before_pt=7.8, space_after_pt=7.8, keep_with_next=True
    )
    sec_no += 1

    objs = att_result["objectives"]
    for o in objs:
        _insert_p_before(ref, f"课程目标{o['id']}：{o['text']}", font_cn="仿宋", size_pt=12.0)

    # ==================== 三、课程目标对毕业要求指标点的对应关系（仅9.1） ====================
    if in_matrix:
        _insert_p_before(
            ref, f"{cn_num(sec_no)}、课程目标对毕业要求指标点的对应关系", font_cn="黑体", size_pt=15.0, bold=True,
            align="left", first_line_pt=15.0, space_before_pt=7.8, space_after_pt=7.8, keep_with_next=True
        )
        sec_no += 1

        grad_rows = []
        for cfg_obj in config["objectives"]:
            oid = cfg_obj["id"]
            mappings = cfg_obj.get("graduation_mappings", [])
            for m in mappings:
                grad_rows.append((f"课程目标{oid}", m["req_text"], m["ind_text"], m.get("strength", "M")))

        t_grad = _insert_table_before(doc, ref, 1 + len(grad_rows), 4, [2.1, 5.7, 5.7, 1.5])
        _set_repeat_table_header(t_grad.rows[0])
        for ci, h in enumerate(["课程目标", "毕业要求", "毕业要求指标点", "支撑\n强度"]):
            _set_cell(t_grad.cell(0, ci), h, bold=True)

        r_ptr = 1
        for cfg_obj in config["objectives"]:
            mappings = cfg_obj.get("graduation_mappings", [])
            if not mappings:
                continue
            start_r = r_ptr
            for m in mappings:
                _set_cell(t_grad.cell(r_ptr, 0), f"课程目标{cfg_obj['id']}")
                _set_cell(t_grad.cell(r_ptr, 1), m["req_text"], align="both", size_pt=10.0)
                _set_cell(t_grad.cell(r_ptr, 2), m["ind_text"], align="both", size_pt=10.0)
                _set_cell(t_grad.cell(r_ptr, 3), m.get("strength", "M"))
                r_ptr += 1
            if r_ptr - 1 > start_r:
                t_grad.cell(start_r, 0).merge(t_grad.cell(r_ptr - 1, 0))
                _set_cell(t_grad.cell(start_r, 0), f"课程目标{cfg_obj['id']}")

    # ==================== 四（或三）、课程考核 ====================
    _insert_p_before(
        ref, f"{cn_num(sec_no)}、课程考核", font_cn="黑体", size_pt=15.0, bold=True,
        align="left", first_line_pt=15.0, space_before_pt=7.8, space_after_pt=7.8, keep_with_next=True
    )
    sec_no += 1

    # 1.考核内容
    _insert_p_before(
        ref, "1.考核内容", font_cn="仿宋", size_pt=14.0, bold=True,
        align="left", first_line_pt=24.0, space_before_pt=4.0, space_after_pt=4.0, keep_with_next=True
    )

    proc_comps = merged_data["process_components"]
    n_proc = len(proc_comps)
    proc_sum_w = sum(c["weight"] for c in proc_comps)
    final_w = merged_data["final_weight"]

    # 列：课程考核 | 平时1..n | 小计 | 期末考核比例 | 总计
    n_t3_cols = 1 + n_proc + 3
    rem_w = 15.0 - 2.6 - 1.4 - 1.8 - 1.4
    each_proc_w = round(rem_w / max(1, n_proc), 2)
    t3_widths = [2.6] + [each_proc_w] * n_proc + [1.4, 1.8, 1.4]
    t3 = _insert_table_before(doc, ref, 4, n_t3_cols, t3_widths)

    t3.cell(0, 0).merge(t3.cell(2, 0))
    _set_cell(t3.cell(0, 0), "课程考核", bold=True)
    t3.cell(0, 1).merge(t3.cell(0, n_t3_cols - 1))
    _set_cell(t3.cell(0, 1), "考核依据及成绩比例", bold=True)

    t3.cell(1, 1).merge(t3.cell(1, 1 + n_proc))
    _set_cell(t3.cell(1, 1), f"平时考核成绩({fmt_pct(proc_sum_w)})", bold=True)

    t3.cell(1, 1 + n_proc + 1).merge(t3.cell(2, 1 + n_proc + 1))
    _set_cell(t3.cell(1, 1 + n_proc + 1), "期末考核\n比例", bold=True)
    t3.cell(1, 1 + n_proc + 2).merge(t3.cell(2, 1 + n_proc + 2))
    _set_cell(t3.cell(1, 1 + n_proc + 2), "总计", bold=True)

    _set_cell(t3.cell(3, 0), "总评成绩构\n成比例", bold=True)
    for ci, pc in enumerate(proc_comps):
        _set_cell(t3.cell(2, 1 + ci), pc["name"], bold=True)
        _set_cell(t3.cell(3, 1 + ci), fmt_pct(pc["weight"]))
    _set_cell(t3.cell(2, 1 + n_proc), "小计", bold=True)
    _set_cell(t3.cell(3, 1 + n_proc), fmt_pct(proc_sum_w))
    _set_cell(t3.cell(3, 1 + n_proc + 1), fmt_pct(final_w))
    _set_cell(t3.cell(3, 1 + n_proc + 2), "100%")

    # 2.课程分目标评价权重
    _insert_p_before(
        ref, "2.课程分目标评价权重", font_cn="仿宋", size_pt=14.0, bold=True,
        align="left", first_line_pt=24.0, space_before_pt=6.0, space_after_pt=4.0, keep_with_next=True
    )

    all_comps = [c["name"] for c in proc_comps] + ["期末考核"]
    n_comp = len(all_comps)
    if in_matrix:
        n_t4_cols = 2 + n_comp + 1
        comp_w = round((15.0 - 2.35 - 2.05 - 1.6) / n_comp, 2)
        t4_widths = [2.35, 2.05] + [comp_w] * n_comp + [1.6]
    else:
        n_t4_cols = 1 + n_comp + 1
        comp_w = round((15.0 - 2.4 - 1.8) / n_comp, 2)
        t4_widths = [2.4] + [comp_w] * n_comp + [1.8]

    t4 = _insert_table_before(doc, ref, 2 + len(objs) + 1, n_t4_cols, t4_widths)
    _set_repeat_table_header(t4.rows[0])
    _set_repeat_table_header(t4.rows[1])

    c_offset = 2 if in_matrix else 1
    t4.cell(0, 0).merge(t4.cell(1, 0))
    _set_cell(t4.cell(0, 0), "课程目标", bold=True)
    if in_matrix:
        t4.cell(0, 1).merge(t4.cell(1, 1))
        _set_cell(t4.cell(0, 1), "支撑毕业\n要求", bold=True)

    t4.cell(0, c_offset).merge(t4.cell(0, c_offset + n_comp - 1))
    _set_cell(t4.cell(0, c_offset), "考核与评价方式及成绩比例", bold=True)
    t4.cell(0, n_t4_cols - 1).merge(t4.cell(1, n_t4_cols - 1))
    _set_cell(t4.cell(0, n_t4_cols - 1), "成绩\n比例", bold=True)

    for ci, cname_col in enumerate(all_comps):
        disp = "期末\n考试" if cname_col == "期末考核" else cname_col
        _set_cell(t4.cell(1, c_offset + ci), disp, bold=True)

    for oi, o in enumerate(objs):
        r_idx = 2 + oi
        _set_cell(t4.cell(r_idx, 0), o["name"])
        if in_matrix:
            _set_cell(t4.cell(r_idx, 1), "、".join(o["indicators"]), bold=True)
        for ci, comp_item in enumerate(o["components"]):
            w_val = comp_item["weight"]
            _set_cell(t4.cell(r_idx, c_offset + ci), fmt_pct(w_val) if w_val > 0 else "-")
        _set_cell(t4.cell(r_idx, n_t4_cols - 1), fmt_pct(o["total_weight"]))

    last_r = 2 + len(objs)
    if in_matrix:
        t4.cell(last_r, 0).merge(t4.cell(last_r, 1))
    _set_cell(t4.cell(last_r, 0), "课程总成绩占比", bold=True)
    for ci, pc in enumerate(proc_comps):
        _set_cell(t4.cell(last_r, c_offset + ci), fmt_pct(pc["weight"]), bold=True)
    _set_cell(t4.cell(last_r, c_offset + len(proc_comps)), fmt_pct(final_w), bold=True)
    _set_cell(t4.cell(last_r, n_t4_cols - 1), "100%", bold=True)

    # 3.课程分目标评价标准
    _insert_p_before(
        ref, "3.课程分目标评价标准", font_cn="仿宋", size_pt=14.0, bold=True,
        align="left", first_line_pt=24.0, space_before_pt=6.0, space_after_pt=4.0, keep_with_next=True
    )

    rubrics = config.get("rubrics", {})
    grades_hdr = [("优秀", "90-100"), ("良好", "80-89"), ("中等", "70-79"), ("及格", "60-69"), ("不及格", "0-59")]

    for comp_idx, cname_col in enumerate(all_comps):
        title_col = "期末考试评价标准" if cname_col == "期末考核" else f"{cname_col}评价标准"
        comp_rubric = rubrics.get(cname_col, {})
        # 仅对在该考核环节权重 > 0 的课程目标渲染评价标准行（与学院模板9.1/9.2严格一致）
        active_objs_for_rubric = [
            o for o in objs
            if any(c["component"] == cname_col and c["weight"] > 0 for c in o["components"])
        ]
        if not active_objs_for_rubric:
            active_objs_for_rubric = objs

        trub = _insert_table_before(doc, ref, 3 + len(active_objs_for_rubric), 6, [1.8, 2.64, 2.64, 2.64, 2.64, 2.64])
        _set_repeat_table_header(trub.rows[0])
        _set_repeat_table_header(trub.rows[1])
        _set_repeat_table_header(trub.rows[2])

        trub.cell(0, 0).merge(trub.cell(2, 0))
        _set_cell(trub.cell(0, 0), "课程目标", bold=True)
        trub.cell(0, 1).merge(trub.cell(0, 5))
        _set_cell(trub.cell(0, 1), title_col, bold=True)

        for gi, (g_label, g_range) in enumerate(grades_hdr):
            _set_cell(trub.cell(1, 1 + gi), g_label, bold=True)
            _set_cell(trub.cell(2, 1 + gi), g_range, bold=True)

        for oi, o in enumerate(active_objs_for_rubric):
            r_i = 3 + oi
            _set_cell(trub.cell(r_i, 0), o["name"])
            levels_list = comp_rubric.get(str(o["id"]), ["", "", "", "", ""])
            for gi in range(5):
                txt_lv = levels_list[gi] if gi < len(levels_list) else ""
                _set_cell(trub.cell(r_i, 1 + gi), txt_lv, size_pt=9.5)

        if comp_idx < len(all_comps) - 1:
            _insert_p_before(ref, "", size_pt=6.0, line_multiple=1.0)

    # 4.期末考核成绩评定标准
    _insert_p_before(
        ref, "4.期末考核成绩评定标准", font_cn="仿宋", size_pt=14.0, bold=True,
        align="left", first_line_pt=24.0, space_before_pt=6.0, space_after_pt=4.0, keep_with_next=True
    )
    exam_mode_text = config.get(
        "final_exam_standard_text",
        "该课程采用实践考核进行期末考核：期末考核成绩评定标准见期末实践考核评分标准（或期末试卷参考答案及评分标准）。"
    )
    _insert_p_before(ref, exam_mode_text, font_cn="仿宋", size_pt=12.0)

    # ==================== 五（或四）、课程目标达成度计算 ====================
    _insert_p_before(
        ref, f"{cn_num(sec_no)}、课程目标达成度计算", font_cn="黑体", size_pt=15.0, bold=True,
        align="left", first_line_pt=15.0, space_before_pt=7.8, space_after_pt=7.8, keep_with_next=True
    )
    sec_no += 1

    # （一）课程目标达成度直接评价
    _insert_p_before(
        ref, "（一）课程目标达成度直接评价", font_cn="仿宋", size_pt=14.0, bold=True,
        align="left", first_line_pt=24.0, space_before_pt=4.0, space_after_pt=4.0, keep_with_next=True
    )

    k_objs = len(objs)
    method_counts = {}
    for o in objs:
        cnt = sum(1 for c in o["components"] if c["weight"] > 0)
        method_counts.setdefault(cnt, []).append(o["name"])
    if len(method_counts) == 1:
        only_cnt = list(method_counts.keys())[0]
        obj_names_join = "、".join(o["name"] for o in objs)
        direct_intro = (
            f"本课程有{k_objs}个课程目标，{obj_names_join}均采用了{only_cnt}种方式考核，"
            f"每种考核方式的总分和实际得分以及{k_objs}个课程目标达成度计算如下表所示："
        )
    else:
        parts_desc = [f"{'和'.join(names)}采用了{cnt}种方式考核" for cnt, names in method_counts.items()]
        direct_intro = (
            f"本课程有{k_objs}个课程目标，{'，'.join(parts_desc)}，"
            f"每种考核方式的总分和实际得分以及{k_objs}个课程目标达成度计算如下表所示："
        )
    _insert_p_before(ref, direct_intro, font_cn="仿宋", size_pt=12.0, space_after_pt=4.0)

    # 构建直接评价表（仅展示该目标实际参与考核、即权重 > 0 的环节行，与上方“采用了X种方式考核”及学院模板严格对应）
    obj_active_comps = [[c for c in o["components"] if c["weight"] > 0] for o in objs]
    total_direct_rows = 1 + sum(len(ac) for ac in obj_active_comps)
    if in_matrix:
        td = _insert_table_before(doc, ref, total_direct_rows, 6, [2.0, 2.2, 2.3, 2.8, 2.7, 3.0])
        hdrs_d = ["毕业要\n求指标\n点", "课程目标", "考核环节", "课程目标考\n核环节权重\n(%)", "实际平\n均得分\n（百分\n制）", "课程目标考核\n评价达成度"]
    else:
        td = _insert_table_before(doc, ref, total_direct_rows, 5, [2.5, 2.5, 3.2, 3.2, 3.6])
        hdrs_d = ["课程目标", "考核环节", "课程目标考\n核环节权重\n(%)", "实际平\n均得分\n（百分\n制）", "课程目标考核\n评价达成度"]

    _set_repeat_table_header(td.rows[0])
    for ci, h in enumerate(hdrs_d):
        _set_cell(td.cell(0, ci), h, bold=True)

    d_off = 1 if in_matrix else 0
    curr_r = 1
    for oi, o in enumerate(objs):
        active_c_list = obj_active_comps[oi]
        r_start = curr_r
        r_end = r_start + len(active_c_list) - 1
        for ci, c_item in enumerate(active_c_list):
            rr = r_start + ci
            if in_matrix:
                _set_cell(td.cell(rr, 0), "、\n".join(o["indicators"]))
            _set_cell(td.cell(rr, d_off + 0), f"{o['name']}\n({o['strength']})" if in_matrix else o['name'])
            _set_cell(td.cell(rr, d_off + 1), c_item["component"])
            _set_cell(td.cell(rr, d_off + 2), fmt_pct(c_item["weight"]))
            _set_cell(td.cell(rr, d_off + 3), f"{c_item['mean_score_display']:.2f}")
            _set_cell(td.cell(rr, d_off + 4), f"P{o['id']}={o['direct_attainment']:.3f}")

        if r_end > r_start:
            if in_matrix:
                td.cell(r_start, 0).merge(td.cell(r_end, 0))
                _set_cell(td.cell(r_start, 0), "、".join(o["indicators"]))
            td.cell(r_start, d_off + 0).merge(td.cell(r_end, d_off + 0))
            _set_cell(td.cell(r_start, d_off + 0), f"{o['name']}\n({o['strength']})" if in_matrix else o['name'])
            td.cell(r_start, d_off + 4).merge(td.cell(r_end, d_off + 4))
            _set_cell(td.cell(r_start, d_off + 4), f"P{o['id']}={o['direct_attainment']:.3f}")
        curr_r = r_end + 1

    # 图1
    p_fig1 = _insert_p_before(ref, "", align="center", first_line_pt=0.0, space_before_pt=8.0, space_after_pt=2.0, line_multiple=1.1, keep_with_next=True)
    p_fig1.add_run().add_picture(chart_paths["fig1_direct"], width=Cm(11.6))
    _insert_p_before(
        ref, f"图1  {cname_book}课程目标考核评价达成情况", font_cn="仿宋", size_pt=12.0, bold=True,
        align="center", first_line_pt=0.0, space_before_pt=2.0, space_after_pt=8.0
    )

    # （二）课程目标达成度间接评价（学生自评）
    _insert_p_before(
        ref, "（二）课程目标达成度间接评价（学生自评）", font_cn="仿宋", size_pt=14.0, bold=True,
        align="left", first_line_pt=24.0, space_before_pt=6.0, space_after_pt=4.0, keep_with_next=True
    )
    smeta = att_result["survey_meta"]
    _insert_p_before(
        ref,
        f"针对每项课程目标，采用问卷调查法，发放{smeta['issued']}份问卷，回收{smeta['returned']}份，"
        f"有效问卷{smeta['valid']}份，调查统计各项课程目标的达成情况，结果如下：",
        font_cn="仿宋", size_pt=12.0, space_after_pt=4.0
    )

    sv_opts = [("完全达成", "1"), ("大部分达成", "0.8"), ("基本达成", "0.6"), ("小部分达成", "0.4"), ("完全未达成", "0.2")]
    n_sv_rows = 2 + k_objs * 5
    if in_matrix:
        tsv = _insert_table_before(doc, ref, n_sv_rows, 6, [1.8, 2.1, 2.4, 1.8, 1.8, 5.1])
        hdrs_sv = ["毕业要\n求指标\n点", "课程目标", "问卷选项", "选项分值", "选项人\n数", "课程目标学生自评达成度"]
    else:
        tsv = _insert_table_before(doc, ref, n_sv_rows, 5, [2.3, 2.6, 2.0, 2.0, 6.1])
        hdrs_sv = ["课程目标", "问卷选项", "选项分值", "选项人\n数", "课程目标学生自评达成度"]

    _set_repeat_table_header(tsv.rows[0])
    _set_repeat_table_header(tsv.rows[1])
    tsv.cell(0, 0).merge(tsv.cell(0, len(hdrs_sv) - 1))
    _set_cell(tsv.cell(0, 0), "课程目标学生自评达成情况", bold=True)
    for ci, h in enumerate(hdrs_sv):
        _set_cell(tsv.cell(1, ci), h, bold=True)

    for oi, o in enumerate(objs):
        r_start = 2 + oi * 5
        r_end = r_start + 4
        for ki, (opt_label, opt_val) in enumerate(sv_opts):
            rr = r_start + ki
            if in_matrix:
                _set_cell(tsv.cell(rr, 0), "、".join(o["indicators"]))
            _set_cell(tsv.cell(rr, d_off + 0), o["name"])
            _set_cell(tsv.cell(rr, d_off + 1), opt_label)
            _set_cell(tsv.cell(rr, d_off + 2), opt_val)
            _set_cell(tsv.cell(rr, d_off + 3), str(o["survey_counts"][ki]))

        if in_matrix:
            tsv.cell(r_start, 0).merge(tsv.cell(r_end, 0))
            _set_cell(tsv.cell(r_start, 0), "、".join(o["indicators"]))
        tsv.cell(r_start, d_off + 0).merge(tsv.cell(r_end, d_off + 0))
        _set_cell(tsv.cell(r_start, d_off + 0), o["name"])
        tsv.cell(r_start, d_off + 4).merge(tsv.cell(r_end, d_off + 4))
        _set_cell(
            tsv.cell(r_start, d_off + 4),
            f"P{o['id']}={o['survey_attainment']:.3f}\n达成度=∑（选项分值*选项人数）/∑选项人数",
            bold=False
        )

    # 图2
    p_fig2 = _insert_p_before(ref, "", align="center", first_line_pt=0.0, space_before_pt=8.0, space_after_pt=2.0, line_multiple=1.1, keep_with_next=True)
    p_fig2.add_run().add_picture(chart_paths["fig2_survey"], width=Cm(11.6))
    _insert_p_before(
        ref, f"图2  {cname_book}课程目标学生自评达成情况", font_cn="仿宋", size_pt=12.0, bold=True,
        align="center", first_line_pt=0.0, space_before_pt=2.0, space_after_pt=8.0
    )

    # （三）课程目标达成度综合评价法
    _insert_p_before(
        ref, "（三）课程目标达成度综合评价法", font_cn="仿宋", size_pt=14.0, bold=True,
        align="left", first_line_pt=24.0, space_before_pt=6.0, space_after_pt=4.0, keep_with_next=True
    )

    n_cp_rows = 2 + k_objs * 2 + 1
    if in_matrix:
        tcp = _insert_table_before(doc, ref, n_cp_rows, 7, [1.8, 2.0, 2.2, 2.2, 1.4, 2.9, 2.5])
        hdrs_cp = ["毕业要\n求指标\n点", "课程目标", "评价项目", "课程目\n标达成\n度", "权重", "课程目标\n综合评价达成\n度", "达成结果\n（达成/未达\n成）"]
    else:
        tcp = _insert_table_before(doc, ref, n_cp_rows, 6, [2.3, 2.5, 2.4, 1.6, 3.4, 2.8])
        hdrs_cp = ["课程目标", "评价项目", "课程目\n标达成\n度", "权重", "课程目标\n综合评价达成\n度", "达成结果\n（达成/未达\n成）"]

    _set_repeat_table_header(tcp.rows[0])
    _set_repeat_table_header(tcp.rows[1])
    tcp.cell(0, 0).merge(tcp.cell(0, len(hdrs_cp) - 1))
    _set_cell(tcp.cell(0, 0), "课程目标总体达成情况", bold=True)
    for ci, h in enumerate(hdrs_cp):
        _set_cell(tcp.cell(1, ci), h, bold=True)

    for oi, o in enumerate(objs):
        r0 = 2 + oi * 2
        r1 = r0 + 1
        _set_cell(tcp.cell(r0, d_off + 1), "课程考核")
        _set_cell(tcp.cell(r0, d_off + 2), f"{o['direct_attainment']:.3f}")
        _set_cell(tcp.cell(r0, d_off + 3), f"{att_result['direct_weight']:g}")
        _set_cell(tcp.cell(r1, d_off + 1), "学生自评")
        _set_cell(tcp.cell(r1, d_off + 2), f"{o['survey_attainment']:.3f}")
        _set_cell(tcp.cell(r1, d_off + 3), f"{att_result['survey_weight']:g}")

        if in_matrix:
            tcp.cell(r0, 0).merge(tcp.cell(r1, 0))
            _set_cell(tcp.cell(r0, 0), "、".join(o["indicators"]))
        tcp.cell(r0, d_off + 0).merge(tcp.cell(r1, d_off + 0))
        _set_cell(tcp.cell(r0, d_off + 0), o["name"])
        tcp.cell(r0, d_off + 4).merge(tcp.cell(r1, d_off + 4))
        _set_cell(tcp.cell(r0, d_off + 4), f"{o['comprehensive_attainment']:.3f}")
        tcp.cell(r0, d_off + 5).merge(tcp.cell(r1, d_off + 5))
        _set_cell(tcp.cell(r0, d_off + 5), o["achieved_text"])

    tot_r = n_cp_rows - 1
    split_col = 3 if in_matrix else 2
    tcp.cell(tot_r, 0).merge(tcp.cell(tot_r, split_col - 1))
    _set_cell(tcp.cell(tot_r, 0), "课程总目标达成度\n（取各课程分目标的最低值）", bold=True)
    tcp.cell(tot_r, split_col).merge(tcp.cell(tot_r, len(hdrs_cp) - 1))
    _set_cell(tcp.cell(tot_r, split_col), f"{att_result['overall_attainment']:.3f}", bold=True)

    # 图3
    p_fig3 = _insert_p_before(ref, "", align="center", first_line_pt=0.0, space_before_pt=8.0, space_after_pt=2.0, line_multiple=1.1, keep_with_next=True)
    p_fig3.add_run().add_picture(chart_paths["fig3_comprehensive"], width=Cm(11.6))
    _insert_p_before(
        ref, f"图3  {cname_book}课程目标综合评价达成情况", font_cn="仿宋", size_pt=12.0, bold=True,
        align="center", first_line_pt=0.0, space_before_pt=2.0, space_after_pt=8.0
    )

    # 学生个体达成评价 + 图4
    _insert_p_before(
        ref, "学生个体达成评价", font_cn="仿宋", size_pt=14.0, bold=True,
        align="center", first_line_pt=0.0, space_before_pt=6.0, space_after_pt=4.0, keep_with_next=True
    )
    for sp_idx, sp in enumerate(chart_paths["fig4_scatters"]):
        is_last = (sp_idx == len(chart_paths["fig4_scatters"]) - 1)
        p_sc = _insert_p_before(
            ref, "", align="center", first_line_pt=0.0, space_before_pt=4.0, space_after_pt=2.0,
            line_multiple=1.1, keep_with_next=is_last
        )
        p_sc.add_run().add_picture(sp, width=Cm(11.5))

    _insert_p_before(
        ref, f"图4  {cname_book}课程目标个体达成度点状图", font_cn="仿宋", size_pt=12.0, bold=True,
        align="center", first_line_pt=0.0, space_before_pt=2.0, space_after_pt=8.0
    )

    # ==================== 六（或五）、课程目标达成情况分析 ====================
    _insert_p_before(
        ref, f"{cn_num(sec_no)}、课程目标达成情况分析", font_cn="黑体", size_pt=15.0, bold=True,
        align="left", first_line_pt=15.0, space_before_pt=7.8, space_after_pt=7.8, keep_with_next=True
    )
    sec_no += 1

    _insert_p_before(
        ref,
        f"本课程根据课程考核与学生自评两方面数据，对课程目标达成情况进行全面分析。"
        f"本课程目标达成度规定期望值（阈值）为{att_result['threshold']:g}，课程目标达成情况分析如下：",
        font_cn="仿宋", size_pt=12.0
    )

    narrative = config.get("narrative", {})
    obj_analyses = narrative.get("objective_analyses", {})
    for o in objs:
        oid_str = str(o["id"])
        cmp_word = "高于规定期望值" if o["comprehensive_attainment"] >= att_result["threshold"] else "低于规定期望值"
        custom_txt = obj_analyses.get(oid_str, "")
        # 确保分析文本中引用的达成度数值与实际计算完全一致
        prefix = f"{o['name']}：该课程目标综合评价达成度为{o['comprehensive_attainment']:.3f}，{cmp_word}。"
        if custom_txt:
            # 去除用户文本中可能重复的前缀
            cleaned = re.sub(r'^课程目标\d+[：:]\s*该课程目标综合评价达成度为[0-9.]+[，,][^。]+。', '', custom_txt).strip()
            full_p = prefix + cleaned
        else:
            full_p = prefix + f"说明该课程目标对应的核心知识点与工程实践能力培养总体达成预期目标。"
        _insert_p_before(ref, full_p, font_cn="仿宋", size_pt=12.0)

    summary_line = narrative.get("analysis_summary") or (
        f"综上，本课程{cn_num(k_objs) if k_objs != 2 else '两'}个课程目标均已达成，教学整体效果符合预期，学生综合能力得到有效提升。"
        if att_result["all_achieved"] else
        f"综上，本课程部分课程目标尚未达到期望阈值，需在下一轮教学中针对薄弱环节重点改进。"
    )
    _insert_p_before(ref, summary_line, font_cn="仿宋", size_pt=12.0)

    # ==================== 七（或六）、持续改进 ====================
    _insert_p_before(
        ref, f"{cn_num(sec_no)}、持续改进", font_cn="黑体", size_pt=15.0, bold=True,
        align="left", first_line_pt=15.0, space_before_pt=7.8, space_after_pt=7.8, keep_with_next=True
    )

    ci_sections = [
        ("1.上一轮教学中存在问题改进情况", narrative.get("prev_improvement", "")),
        ("2.本轮执行中存在问题", narrative.get("current_problems", "")),
        ("3.下轮教学改进措施", narrative.get("next_measures", "")),
    ]
    for sub_h, sub_body in ci_sections:
        _insert_p_before(
            ref, sub_h, font_cn="仿宋", size_pt=14.0, bold=True,
            align="left", first_line_pt=24.0, space_before_pt=6.0, space_after_pt=4.0, keep_with_next=True
        )
        for para_line in str(sub_body).strip().split("\n"):
            if para_line.strip():
                _insert_p_before(ref, para_line.strip(), font_cn="仿宋", size_pt=12.0)

    # ==================== 签字栏与打印附注 ====================
    _insert_p_before(ref, "", size_pt=10.5, line_multiple=1.2)
    _insert_p_before(
        ref, "任课教师（签名）：                        ",
        font_cn="仿宋", size_pt=10.5, align="right", first_line_pt=0.0, space_before_pt=6.0, space_after_pt=6.0
    )
    _insert_p_before(
        ref, "同意提交课程达成情况结果！",
        font_cn="仿宋", size_pt=10.5, align="left", first_line_pt=21.0, space_before_pt=6.0, space_after_pt=6.0
    )
    _insert_p_before(
        ref, "专业负责人签字：             教研室主任签字：            学院领导签字(章）：",
        font_cn="仿宋", size_pt=10.5, align="left", first_line_pt=21.0, space_before_pt=6.0, space_after_pt=6.0
    )
    _insert_p_before(
        ref, "年   月   日                       ",
        font_cn="仿宋", size_pt=10.5, align="right", first_line_pt=0.0, space_before_pt=8.0, space_after_pt=8.0
    )
    _insert_p_before(
        ref, "注：本报告双面打印，一式两份，学院存档一份，试卷装订一份。",
        font_cn="仿宋", size_pt=10.5, align="left", first_line_pt=21.0, line_multiple=1.15
    )

    # 修复官方模板页脚写死“共 11 页 / 共 10 页”的问题，统一替换为标准动态域 PAGE / SECTIONPAGES
    _fix_dynamic_page_footers(doc)

    os.makedirs(os.path.dirname(os.path.abspath(out_docx)), exist_ok=True)
    doc.save(out_docx)


def _fix_dynamic_page_footers(doc):
    """将正文节页脚替换为居中的动态‘第 PAGE 页 共 SECTIONPAGES 页’，并开启打开自动更新域"""
    # 开启 settings.xml 自动更新域
    settings_el = doc.settings.element
    if settings_el.find(qn('w:updateFields')) is None:
        uf = OxmlElement('w:updateFields')
        uf.set(qn('w:val'), 'true')
        settings_el.append(uf)

    if len(doc.sections) < 3:
        return
    body_sec = doc.sections[-1]
    for ftr in (body_sec.footer, body_sec.even_page_footer):
        if ftr is None or ftr.is_linked_to_previous:
            continue
        ftr_el = ftr._element
        for ch in list(ftr_el):
            ftr_el.remove(ch)
        rpr_str = '<w:rPr><w:rFonts w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
        p_xml = parse_xml(
            f'<w:p {nsdecls("w")}>'
            '<w:pPr><w:jc w:val="center"/></w:pPr>'
            f'<w:r>{rpr_str}<w:t xml:space="preserve">第 </w:t></w:r>'
            f'<w:r>{rpr_str}<w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r>{rpr_str}<w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText></w:r>'
            f'<w:r>{rpr_str}<w:fldChar w:fldCharType="separate"/></w:r>'
            f'<w:r>{rpr_str}<w:t>1</w:t></w:r>'
            f'<w:r>{rpr_str}<w:fldChar w:fldCharType="end"/></w:r>'
            f'<w:r>{rpr_str}<w:t xml:space="preserve"> 页 共 </w:t></w:r>'
            f'<w:r>{rpr_str}<w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r>{rpr_str}<w:instrText xml:space="preserve"> SECTIONPAGES \\* MERGEFORMAT </w:instrText></w:r>'
            f'<w:r>{rpr_str}<w:fldChar w:fldCharType="separate"/></w:r>'
            f'<w:r>{rpr_str}<w:t>1</w:t></w:r>'
            f'<w:r>{rpr_str}<w:fldChar w:fldCharType="end"/></w:r>'
            f'<w:r>{rpr_str}<w:t xml:space="preserve"> 页</w:t></w:r>'
            '</w:p>'
        )
        ftr_el.append(p_xml)


def render_excel_workbook(config: Dict, merged_data: Dict, att_result: Dict, out_xlsx: str):
    """生成带完整动态公式的《课程目标达成度计算表格.xlsx》"""
    wb = openpyxl.Workbook()
    ws_data = wb.active
    ws_data.title = "data"

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    font_hdr = Font(name="宋体", size=10, bold=True)
    font_cell = Font(name="宋体", size=10, bold=False)
    fill_hdr = PatternFill("solid", fgColor="DBEEF4")
    fill_sub = PatternFill("solid", fgColor="E6E0EC")
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)

    proc_comps = merged_data["process_components"]
    prac_items = merged_data["practice_items"]
    students = merged_data["students"]
    n_st = len(students)

    # ---------- Sheet 1: data ----------
    # 列结构: A序号 | B学号 | C姓名 | 平时1..m | 期末总分 | 实践分项1..p | 实践核对总分
    col_ptr = 1
    base_headers = ["序号", "学号", "姓名"]
    for h in base_headers:
        ws_data.cell(2, col_ptr, h)
        col_ptr += 1

    proc_col_map = {}
    for pc in proc_comps:
        ws_data.cell(2, col_ptr, f"{pc['name']}({fmt_pct(pc['weight'])})")
        proc_col_map[pc["name"]] = col_ptr
        col_ptr += 1

    final_col_data = col_ptr
    ws_data.cell(2, final_col_data, f"期末({fmt_pct(merged_data['final_weight'])})")
    col_ptr += 1

    prac_col_map = {}
    for pi in prac_items:
        ws_data.cell(1, col_ptr, pi["name"])
        ws_data.cell(2, col_ptr, pi["max_score"])
        prac_col_map[pi["name"]] = col_ptr
        col_ptr += 1

    check_sum_col = None
    if prac_items:
        check_sum_col = col_ptr
        ws_data.cell(2, check_sum_col, "实践总分")
        col_ptr += 1

    tot_data_cols = col_ptr - 1
    for c in range(1, tot_data_cols + 1):
        for r in (1, 2):
            cell = ws_data.cell(r, c)
            cell.font = font_hdr
            cell.alignment = align_c
            cell.fill = fill_hdr
            cell.border = border_all

    for idx, st in enumerate(students):
        r = 3 + idx
        ws_data.cell(r, 1, idx + 1)
        ws_data.cell(r, 2, st["student_id"])
        ws_data.cell(r, 3, st["name"])
        for pc in proc_comps:
            ws_data.cell(r, proc_col_map[pc["name"]], st["process_scores"][pc["name"]])
        if prac_items:
            first_p_let = get_column_letter(prac_col_map[prac_items[0]["name"]])
            last_p_let = get_column_letter(prac_col_map[prac_items[-1]["name"]])
            for pi in prac_items:
                ws_data.cell(r, prac_col_map[pi["name"]], st["practice_sub_scores"].get(pi["name"], 0))
            ws_data.cell(r, check_sum_col, f"=SUM({first_p_let}{r}:{last_p_let}{r})")
            ws_data.cell(r, final_col_data, f"={get_column_letter(check_sum_col)}{r}")
        else:
            ws_data.cell(r, final_col_data, st["final_score"])

        for c in range(1, tot_data_cols + 1):
            cell = ws_data.cell(r, c)
            cell.font = font_cell
            cell.alignment = align_c
            cell.border = border_all

    # ---------- Sheet 2: 课程目标达成度计算 ----------
    ws_calc = wb.create_sheet(title="课程目标达成度计算")
    objs = att_result["objectives"]
    k_objs = len(objs)
    n_proc = len(proc_comps)

    # 左上表: A序号 | B学号 | C姓名 | 平时1..n_proc | 期末成绩 | 目标1期末得分..目标k期末得分
    ws_calc.cell(1, 1, "序号")
    ws_calc.cell(1, 2, "学号")
    ws_calc.cell(1, 3, "姓名")
    ws_calc.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
    ws_calc.merge_cells(start_row=1, start_column=2, end_row=2, end_column=2)
    ws_calc.merge_cells(start_row=1, start_column=3, end_row=2, end_column=3)

    if n_proc > 0:
        ws_calc.cell(1, 4, "过程性考核成绩")
        if n_proc > 1:
            ws_calc.merge_cells(start_row=1, start_column=4, end_row=1, end_column=3 + n_proc)
        for ci, pc in enumerate(proc_comps):
            ws_calc.cell(2, 4 + ci, f"{pc['name']}占{fmt_pct(pc['weight'])}")

    fin_c = 4 + n_proc
    ws_calc.cell(1, fin_c, f"期末考核成绩占{fmt_pct(merged_data['final_weight'])}")
    ws_calc.merge_cells(start_row=1, start_column=fin_c, end_row=2, end_column=fin_c)

    obj_sub_cols = {}
    for oi, o in enumerate(objs):
        oc = fin_c + 1 + oi
        obj_sub_cols[o["id"]] = oc
        ws_calc.cell(1, oc, f"{o['name']}期末得分（{o['practice_max']:g}）")
        ws_calc.merge_cells(start_row=1, start_column=oc, end_row=2, end_column=oc)

    # 右上个体达成度表起始列
    indiv_start_c = fin_c + 1 + k_objs + 2
    ws_calc.cell(2, indiv_start_c, "学号")
    for oi, o in enumerate(objs):
        ws_calc.cell(2, indiv_start_c + 1 + oi, o["name"])

    for c in range(1, fin_c + 1 + k_objs):
        for r in (1, 2):
            ws_calc.cell(r, c).font = font_hdr
            ws_calc.cell(r, c).alignment = align_c
            ws_calc.cell(r, c).fill = fill_sub if r == 2 and 4 <= c < fin_c else fill_hdr
            ws_calc.cell(r, c).border = border_all

    for c in range(indiv_start_c, indiv_start_c + 1 + k_objs):
        ws_calc.cell(2, c).font = font_hdr
        ws_calc.cell(2, c).alignment = align_c
        ws_calc.cell(2, c).fill = fill_hdr
        ws_calc.cell(2, c).border = border_all

    # 权重矩阵表起始行
    avg_row = 3 + n_st + 2
    wt_hdr_row = avg_row + 3
    # 权重矩阵行: wt_hdr_row+1 为各列名, wt_hdr_row+2 .. wt_hdr_row+1+k_objs 为各目标权重, wt_tot_row 为总占比
    wt_start_r = wt_hdr_row + 2
    wt_tot_r = wt_start_r + k_objs

    # 填充学生数据与公式
    for idx in range(n_st):
        r_calc = 3 + idx
        r_data = 3 + idx
        ws_calc.cell(r_calc, 1, idx + 1)
        ws_calc.cell(r_calc, 2, f"=data!B{r_data}")
        ws_calc.cell(r_calc, 3, f"=data!C{r_data}")
        for ci, pc in enumerate(proc_comps):
            d_let = get_column_letter(proc_col_map[pc["name"]])
            ws_calc.cell(r_calc, 4 + ci, f"=data!{d_let}{r_data}")
        f_let = get_column_letter(final_col_data)
        ws_calc.cell(r_calc, fin_c, f"=data!{f_let}{r_data}")

        for oi, o in enumerate(objs):
            oc = obj_sub_cols[o["id"]]
            if o["practice_assign"] and prac_items:
                terms = []
                for iname, ratio in o["practice_assign"].items():
                    plet = get_column_letter(prac_col_map[iname])
                    terms.append(f"data!{plet}{r_data}" if abs(ratio - 1.0) < 1e-6 else f"data!{plet}{r_data}*{ratio:g}")
                ws_calc.cell(r_calc, oc, "=" + "+".join(terms))
            else:
                ws_calc.cell(r_calc, oc, f"={get_column_letter(fin_c)}{r_calc}*{o['practice_max']/100.0:g}")

        # 个体达成度公式
        ws_calc.cell(r_calc, indiv_start_c, f"=B{r_calc}")
        ws_calc.cell(r_calc, indiv_start_c).font = font_cell
        ws_calc.cell(r_calc, indiv_start_c).alignment = align_c
        ws_calc.cell(r_calc, indiv_start_c).border = border_all

        for oi, o in enumerate(objs):
            w_row = wt_start_r + oi
            # 权重表列: C(3)=平时1 ... 3+n_proc-1=平时m, 3+n_proc=期末权重, 3+n_proc+1=合计权重
            sum_terms = []
            for ci in range(n_proc):
                s_let = get_column_letter(4 + ci)
                w_let = get_column_letter(3 + ci)
                sum_terms.append(f"{s_let}{r_calc}*${w_let}${w_row}")
            oc_let = get_column_letter(obj_sub_cols[o["id"]])
            fw_let = get_column_letter(3 + n_proc)
            totw_let = get_column_letter(3 + n_proc + 1)
            # 折算百分制: (目标期末得分 / 满分 * 100) * 期末权重
            p_max_val = o["practice_max"] if o["practice_max"] > 0 else 100.0
            sum_terms.append(f"({oc_let}{r_calc}/{p_max_val:g}*100)*${fw_let}${w_row}")
            formula_indiv = f"=({'+'.join(sum_terms)})/(${totw_let}${w_row}*100)"
            icell = ws_calc.cell(r_calc, indiv_start_c + 1 + oi, formula_indiv)
            icell.number_format = "0.000"
            icell.font = font_cell
            icell.alignment = align_c
            icell.border = border_all

        for c in range(1, fin_c + 1 + k_objs):
            ws_calc.cell(r_calc, c).font = font_cell
            ws_calc.cell(r_calc, c).alignment = align_c
            ws_calc.cell(r_calc, c).border = border_all

    # 平均成绩行
    ws_calc.cell(avg_row - 1, 4, "平均成绩（公式计算）")
    ws_calc.cell(avg_row, 1, "平均成绩")
    ws_calc.merge_cells(start_row=avg_row, start_column=1, end_row=avg_row, end_column=3)
    for c in [1, 2, 3]:
        ws_calc.cell(avg_row, c).font = font_hdr
        ws_calc.cell(avg_row, c).fill = fill_hdr
        ws_calc.cell(avg_row, c).alignment = align_c
        ws_calc.cell(avg_row, c).border = border_all

    for c in range(4, fin_c + 1 + k_objs):
        c_let = get_column_letter(c)
        ws_calc.cell(avg_row - 1, c, ws_calc.cell(2, c).value or ws_calc.cell(1, c).value)
        ws_calc.cell(avg_row - 1, c).font = font_hdr
        ws_calc.cell(avg_row - 1, c).alignment = align_c
        acell = ws_calc.cell(avg_row, c, f"=AVERAGE({c_let}3:{c_let}{2 + n_st})")
        acell.number_format = "0.000"
        acell.font = font_hdr
        acell.fill = fill_hdr
        acell.alignment = align_c
        acell.border = border_all

    # 权重矩阵表
    ws_calc.cell(wt_hdr_row, 1, "课程目标")
    ws_calc.cell(wt_hdr_row, 2, "支撑毕业要求")
    for ci, pc in enumerate(proc_comps):
        ws_calc.cell(wt_hdr_row, 3 + ci, pc["name"])
    ws_calc.cell(wt_hdr_row, 3 + n_proc, "期末考核")
    ws_calc.cell(wt_hdr_row, 3 + n_proc + 1, "成绩比例")
    for c in range(1, 3 + n_proc + 2):
        ws_calc.cell(wt_hdr_row, c).font = font_hdr
        ws_calc.cell(wt_hdr_row, c).fill = fill_hdr
        ws_calc.cell(wt_hdr_row, c).alignment = align_c
        ws_calc.cell(wt_hdr_row, c).border = border_all
    ws_calc.row_dimensions[wt_hdr_row + 1].height = 4

    for oi, o in enumerate(objs):
        rr = wt_start_r + oi
        ws_calc.cell(rr, 1, o["name"])
        ws_calc.cell(rr, 2, "、".join(o["indicators"]) if o["indicators"] else "-")
        for ci, comp_item in enumerate(o["components"]):
            wcell = ws_calc.cell(rr, 3 + ci, comp_item["weight"])
            wcell.number_format = "0%"
        c_first = get_column_letter(3)
        c_last = get_column_letter(3 + n_proc)
        scell = ws_calc.cell(rr, 3 + n_proc + 1, f"=SUM({c_first}{rr}:{c_last}{rr})")
        scell.number_format = "0%"
        for c in range(1, 3 + n_proc + 2):
            ws_calc.cell(rr, c).font = font_cell
            ws_calc.cell(rr, c).alignment = align_c
            ws_calc.cell(rr, c).border = border_all

    ws_calc.cell(wt_tot_r, 1, "课程总成绩占比")
    ws_calc.merge_cells(start_row=wt_tot_r, start_column=1, end_row=wt_tot_r, end_column=2)
    for c in range(3, 3 + n_proc + 2):
        c_let = get_column_letter(c)
        tcell = ws_calc.cell(wt_tot_r, c, f"=SUM({c_let}{wt_start_r}:{c_let}{wt_tot_r - 1})")
        tcell.number_format = "0%"
    for c in range(1, 3 + n_proc + 2):
        ws_calc.cell(wt_tot_r, c).font = font_hdr
        ws_calc.cell(wt_tot_r, c).fill = fill_hdr
        ws_calc.cell(wt_tot_r, c).alignment = align_c
        ws_calc.cell(wt_tot_r, c).border = border_all

    # 汇总表：直接评价、自评、综合评价（带Excel公式）
    sum_r = wt_tot_r + 3
    ws_calc.cell(sum_r, 1, "课程目标")
    ws_calc.cell(sum_r, 2, "直接评价达成度(0.8)")
    ws_calc.cell(sum_r, 3, "学生自评达成度(0.2)")
    ws_calc.cell(sum_r, 4, "综合评价达成度")
    ws_calc.cell(sum_r, 5, "达成结果")
    for c in range(1, 6):
        ws_calc.cell(sum_r, c).font = font_hdr
        ws_calc.cell(sum_r, c).fill = fill_hdr
        ws_calc.cell(sum_r, c).alignment = align_c
        ws_calc.cell(sum_r, c).border = border_all

    # 自评问卷明细表放在右侧列 7..13
    ws_calc.cell(sum_r, 7, "课程目标")
    for ki, lbl in enumerate(["完全达成(1)", "大部分(0.8)", "基本(0.6)", "小部分(0.4)", "未达成(0.2)"]):
        ws_calc.cell(sum_r, 8 + ki, lbl)
    ws_calc.cell(sum_r, 13, "自评达成度")
    for c in range(7, 14):
        ws_calc.cell(sum_r, c).font = font_hdr
        ws_calc.cell(sum_r, c).fill = fill_sub
        ws_calc.cell(sum_r, c).alignment = align_c
        ws_calc.cell(sum_r, c).border = border_all

    for oi, o in enumerate(objs):
        rr = sum_r + 1 + oi
        w_row = wt_start_r + oi
        # 自评人数与公式
        ws_calc.cell(rr, 7, o["name"])
        for ki, cnt in enumerate(o["survey_counts"]):
            ws_calc.cell(rr, 8 + ki, cnt)
        ws_calc.cell(
            rr, 13,
            f"=ROUND((1*H{rr}+0.8*I{rr}+0.6*J{rr}+0.4*K{rr}+0.2*L{rr})/SUM(H{rr}:L{rr}),3)"
        )
        ws_calc.cell(rr, 13).number_format = "0.000"
        for c in range(7, 14):
            ws_calc.cell(rr, c).font = font_cell
            ws_calc.cell(rr, c).alignment = align_c
            ws_calc.cell(rr, c).border = border_all

        # 直接评价公式（引用平均成绩行与权重行）
        d_terms = []
        for ci in range(n_proc):
            s_let = get_column_letter(4 + ci)
            w_let = get_column_letter(3 + ci)
            d_terms.append(f"{s_let}{avg_row}*{w_let}{w_row}")
        oc_let = get_column_letter(obj_sub_cols[o["id"]])
        fw_let = get_column_letter(3 + n_proc)
        totw_let = get_column_letter(3 + n_proc + 1)
        p_max_val = o["practice_max"] if o["practice_max"] > 0 else 100.0
        d_terms.append(f"({oc_let}{avg_row}/{p_max_val:g}*100)*{fw_let}{w_row}")

        ws_calc.cell(rr, 1, o["name"])
        c_dir = ws_calc.cell(rr, 2, f"=ROUND(({'+'.join(d_terms)})/({totw_let}{w_row}*100),3)")
        c_dir.number_format = "0.000"
        c_sv = ws_calc.cell(rr, 3, f"=M{rr}")
        c_sv.number_format = "0.000"
        c_cp = ws_calc.cell(
            rr, 4,
            f"=ROUND(B{rr}*{att_result['direct_weight']:g}+C{rr}*{att_result['survey_weight']:g},3)"
        )
        c_cp.number_format = "0.000"
        ws_calc.cell(rr, 5, f'=IF(D{rr}>={att_result["threshold"]:g},"达成","未达成")')
        for c in range(1, 6):
            ws_calc.cell(rr, c).font = font_cell
            ws_calc.cell(rr, c).alignment = align_c
            ws_calc.cell(rr, c).border = border_all

    tot_att_r = sum_r + 1 + k_objs
    ws_calc.cell(tot_att_r, 1, "课程总目标达成度(最低值)")
    ws_calc.merge_cells(start_row=tot_att_r, start_column=1, end_row=tot_att_r, end_column=3)
    c_min = ws_calc.cell(tot_att_r, 4, f"=MIN(D{sum_r + 1}:D{tot_att_r - 1})")
    c_min.number_format = "0.000"
    ws_calc.cell(tot_att_r, 5, f'=IF(D{tot_att_r}>={att_result["threshold"]:g},"达成","未达成")')
    for c in range(1, 6):
        ws_calc.cell(tot_att_r, c).font = font_hdr
        ws_calc.cell(tot_att_r, c).fill = fill_hdr
        ws_calc.cell(tot_att_r, c).alignment = align_c
        ws_calc.cell(tot_att_r, c).border = border_all

    # 调整列宽
    for ws in (ws_data, ws_calc):
        for col in ws.columns:
            c_let = get_column_letter(col[0].column)
            ws.column_dimensions[c_let].width = 14

    os.makedirs(os.path.dirname(os.path.abspath(out_xlsx)), exist_ok=True)
    wb.save(out_xlsx)


def verify_generated_docx(docx_path: str, config: Dict, att_result: Dict) -> List[str]:
    """对生成的 Word 报告进行全文一致性与零残留自检"""
    d = docx.Document(docx_path)
    all_text = []
    for p in d.paragraphs:
        if p.text.strip():
            all_text.append(p.text.strip())
    for tbl in d.tables:
        for r in tbl.rows:
            for c in r.cells:
                if c.text.strip():
                    all_text.append(c.text.strip())
    joined = "\n".join(all_text)

    issues = []
    # 1. 检查模板占位符残留
    forbidden = ["郭蕾蕾", "陈欣", "得分1", "得分2", "****", "c1", "c2", "0742*0.8"]
    allowed_meta_text = " ".join(str(v) for v in config.get("course_info", {}).values())
    if "人工智能专业认知教育" not in allowed_meta_text:
        forbidden.append("人工智能专业认知教育")
    for token in forbidden:
        if token in joined:
            issues.append(f"发现模板占位符残留: {token}")

    # 2. 检查黄色高亮残留
    xml_str = d._body._body.xml
    if 'w:highlight w:val="yellow"' in xml_str:
        issues.append("发现黄色高亮(w:highlight)残留")

    # 3. 检查关键达成度数值是否均已写入文档
    for o in att_result["objectives"]:
        for key, label in [
            (f"{o['direct_attainment']:.3f}", f"{o['name']}直接评价达成度"),
            (f"{o['survey_attainment']:.3f}", f"{o['name']}学生自评达成度"),
            (f"{o['comprehensive_attainment']:.3f}", f"{o['name']}综合评价达成度"),
        ]:
            if key not in joined:
                issues.append(f"文档缺少 {label}={key}")

    ov_str = f"{att_result['overall_attainment']:.3f}"
    if ov_str not in joined:
        issues.append(f"文档缺少课程总目标达成度={ov_str}")

    # 4. 检查图片嵌入数量（3张柱状图 + K张个体散点图）
    expected_imgs = 3 + len(att_result["objectives"])
    actual_imgs = xml_str.count("<w:drawing>")
    if actual_imgs != expected_imgs:
        issues.append(f"嵌入图表数量不符: 期望 {expected_imgs} 张，实际 {actual_imgs} 张")

    return issues

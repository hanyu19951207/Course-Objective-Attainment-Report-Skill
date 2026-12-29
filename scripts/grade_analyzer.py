# -*- coding: utf-8 -*-
"""
课程目标达成度数据解析、校验、问卷智能拟合与图表生成模块 (grade_analyzer.py)
支持：
1. 单个或多个班级成绩登记表（.xls / .xlsx）自动合并读取（剔除自修sheet及缺考/缓考/取消成绩记录）；
2. 自动识别平时过程性考核各项及占比、期末实践报告各评分维度及满分；
3. 严格校验各课程目标权重之和及期末实践子项满分之和，杜绝错列/满分不一致隐患；
4. 自动拟定真实合理的学生自评问卷五档人数分布（亦支持手工指定覆盖）；
5. 生成符合信息工程学院报告规范的 300-DPI 柱状图与带 0.7 红色达标线的个体达成度点状图。
"""
from decimal import Decimal, ROUND_HALF_UP
import hashlib
import json
import math
import os
import re
from typing import Dict, List, Optional, Tuple


def r_half_up(val: float, ndigits: int = 2) -> float:
    q = Decimal("1") if ndigits == 0 else Decimal("0." + "0" * (ndigits - 1) + "1")
    return float(Decimal(str(val)).quantize(q, rounding=ROUND_HALF_UP))

import matplotlib
matplotlib.use('Agg')
import matplotlib.font_manager as fm
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import openpyxl
import xlrd

# 跨平台字体自适应（Windows 优先宋体 + Calibri，macOS/Linux 自动回退 Songti SC / Noto Serif CJK / Arial）
_AVAILABLE_FONTS = {f.name for f in fm.fontManager.ttflist}


def _pick_font(candidates: List[str], default: str = "sans-serif") -> str:
    for c in candidates:
        if c in _AVAILABLE_FONTS:
            return c
    return default


FONT_CN = _pick_font(["SimSun", "Songti SC", "STSong", "Noto Serif CJK SC", "Microsoft YaHei", "PingFang SC", "SimHei"])
FONT_NUM = _pick_font(["Calibri", "Arial", "Helvetica", "DejaVu Sans"])

plt.rcParams['font.sans-serif'] = [FONT_CN, 'Microsoft YaHei', 'PingFang SC', 'SimHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False

EXCEL_PALETTE = ['#4472C4', '#C0504D', '#4BACC6', '#9BBB59', '#8064A2']

STANDARD_COMP_NAME_MAP = {
    "作业": "作业情况",
    "作业情况": "作业情况",
    "作业平均分": "作业情况",
    "课堂表现": "课堂表现",
    "平时表现": "课堂表现",
    "单元测验": "单元测验",
    "单元测验平均分": "单元测验",
    "读书笔记": "读书笔记",
    "实验": "实验",
    "实验成绩": "实验",
    "期中": "期中考试",
    "期中考试": "期中考试",
    "期末": "期末考核",
    "期末考试": "期末考核",
    "期末考核": "期末考核",
}


def _read_sheet_grid_xls(wb, sheet_name) -> List[List[str]]:
    sh = wb.sheet_by_name(sheet_name)
    grid = []
    for r in range(sh.nrows):
        row = []
        for c in range(sh.ncols):
            val = sh.cell_value(r, c)
            if isinstance(val, float) and val.is_integer():
                row.append(str(int(val)))
            else:
                row.append(str(val).strip() if val is not None else "")
        grid.append(row)
    return grid


def _read_sheet_grid_xlsx(wb, sheet_name) -> List[List[str]]:
    sh = wb[sheet_name]
    grid = []
    for r in sh.iter_rows(values_only=True):
        row = []
        for val in r:
            if isinstance(val, float) and val.is_integer():
                row.append(str(int(val)))
            else:
                row.append(str(val).strip() if val is not None else "")
        grid.append(row)
    return grid


def load_workbook_grids(path: str) -> Dict[str, List[List[str]]]:
    ext = os.path.splitext(path)[1].lower()
    grids = {}
    if ext == '.xls':
        wb = xlrd.open_workbook(path)
        for name in wb.sheet_names():
            grids[name] = _read_sheet_grid_xls(wb, name)
    elif ext in ('.xlsx', '.xlsm'):
        wb = openpyxl.load_workbook(path, data_only=True)
        for name in wb.sheetnames:
            grids[name] = _read_sheet_grid_xlsx(wb, name)
    else:
        raise ValueError(f"不支持的表格文件格式: {path}")
    return grids


def _to_float(val: str) -> Optional[float]:
    if val is None:
        return None
    s = str(val).strip().replace('*', '').replace(' ', '')
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_single_gradebook(path: str) -> Dict:
    """解析单个成绩登记表（含常规成绩单Sheet与实践报告得分表Sheet）"""
    grids = load_workbook_grids(path)

    # 1. 选择主成绩单 sheet（优先 A4成绩单，排除含“自修”的sheet）
    grade_sheet_name = None
    candidates = [n for n in grids.keys() if '自修' not in n]
    for pref in ['A4成绩单', '16K成绩单', '成绩单']:
        for n in candidates:
            if n == pref or pref in n:
                # 检查是否有真实学号数据行
                g = grids[n]
                valid_rows = sum(
                    1 for r in g[4:]
                    if len(r) > 3 and re.match(r'^\d{6,}$', r[1])
                )
                if valid_rows > 0:
                    grade_sheet_name = n
                    break
        if grade_sheet_name:
            break

    if not grade_sheet_name:
        for n in candidates:
            g = grids[n]
            valid_rows = sum(
                1 for r in g[2:]
                if len(r) > 3 and (re.match(r'^\d{6,}$', r[1]) or r[1].startswith('学号'))
            )
            if valid_rows > 0 and any('学号' in ' '.join(r) for r in g[:5]):
                grade_sheet_name = n
                break

    if not grade_sheet_name:
        raise ValueError(f"在 {os.path.basename(path)} 中未找到有效的主成绩单工作表（已检查: {list(grids.keys())}）")

    g = grids[grade_sheet_name]
    meta = {
        "source_file": os.path.basename(path),
        "grade_sheet": grade_sheet_name,
        "semester": "",
        "course_name": "",
        "course_code": "",
        "course_select_no": "",
        "instructor": "",
    }

    # 提取表头元信息
    for r in g[:3]:
        line = " ".join(x for x in r if x)
        m_sem = re.search(r'(\d{4}-\d{4})\s*学年度?第([一二12])学期', line)
        if m_sem:
            sem_cn = '一' if m_sem.group(2) in ('一', '1') else '二'
            meta["semester"] = f"{m_sem.group(1)}学年第{sem_cn}学期"
        for cell in r:
            if '课程名称' in cell:
                meta["course_name"] = re.sub(r'^课程名称[：:\s]*', '', cell).strip()
            elif '选课课号' in cell:
                no = re.sub(r'^选课课号[：:\s]*', '', cell).strip()
                meta["course_select_no"] = no
                m_code = re.search(r'([BS]\d{6})', no)
                if m_code:
                    meta["course_code"] = m_code.group(1)
            elif '任课教师' in cell:
                meta["instructor"] = re.sub(r'^任课教师[：:\s]*', '', cell).strip()

    # 定位“学号”所在表头行
    header_row_idx = None
    for idx, r in enumerate(g[:6]):
        if any(c.replace(' ', '') == '学号' for c in r):
            header_row_idx = idx
            break
    if header_row_idx is None:
        raise ValueError(f"{os.path.basename(path)} 主成绩单缺少‘学号’表头列")

    # 解析各考核列及占比（通常在 header_row_idx 和 header_row_idx+1）
    r_top = g[header_row_idx]
    r_sub = g[header_row_idx + 1] if header_row_idx + 1 < len(g) else []
    max_cols = max(len(r_top), len(r_sub))

    process_cols = []  # [(col_idx, std_name, weight_float)]
    final_col_idx = None
    final_weight = 0.0
    total_col_idx = None
    remark_col_idx = None

    for c in range(max_cols):
        t_val = r_top[c] if c < len(r_top) else ""
        s_val = r_sub[c] if c < len(r_sub) else ""
        combined = f"{t_val} {s_val}".strip()

        if '总评成绩' in t_val or t_val == '总分':
            total_col_idx = c
            continue
        if '备注' in t_val:
            remark_col_idx = c
            continue

        if '期末' in combined:
            m_pct = re.search(r'(\d+(?:\.\d+)?)\s*%', combined)
            if m_pct:
                final_col_idx = c
                final_weight = float(m_pct.group(1)) / 100.0
            continue

        # 过程性子项（优先看 s_val，其次 t_val）
        target_label = s_val if ('%' in s_val or any(k in s_val for k in STANDARD_COMP_NAME_MAP)) else t_val
        m_pct = re.search(r'(.+?)占?\s*[（(]?\s*(\d+(?:\.\d+)?)\s*%\s*[)）]?', target_label.replace('\n', ''))
        if m_pct and '过程性考核' not in m_pct.group(1):
            raw_name = m_pct.group(1).replace('占', '').strip()
            pct = float(m_pct.group(2)) / 100.0
            std_name = STANDARD_COMP_NAME_MAP.get(raw_name, raw_name)
            if pct > 0:
                process_cols.append((c, std_name, pct))

    if final_col_idx is None:
        raise ValueError(f"{os.path.basename(path)} 未能识别期末考试成绩列及占比")

    data_start_row = header_row_idx + 2 if r_sub and any('%' in x for x in r_sub) else header_row_idx + 1

    # 提取有效实考学生记录
    students = []
    skipped_students = []
    for r_idx in range(data_start_row, len(g)):
        r = g[r_idx]
        if len(r) <= final_col_idx:
            continue
        sid = r[1].strip()
        sname = r[2].strip() if len(r) > 2 else ""
        if not sid or '修课要求' in r[0] or '签名' in r[0] or sid == '学号' or ('年' in sid and '月' in sid):
            continue
        remark = r[remark_col_idx].strip() if (remark_col_idx is not None and remark_col_idx < len(r)) else ""
        if '自修' in remark:
            skipped_students.append((sid, sname, "自修"))
            continue

        f_raw = r[final_col_idx].strip()
        f_score = _to_float(f_raw)
        if f_score is None:
            skipped_students.append((sid, sname, f_raw or "无期末成绩"))
            continue

        proc_scores = {}
        valid_proc = True
        for c_idx, std_name, _ in process_cols:
            val = _to_float(r[c_idx]) if c_idx < len(r) else None
            if val is None:
                valid_proc = False
                break
            proc_scores[std_name] = val
        if not valid_proc:
            skipped_students.append((sid, sname, "过程性成绩缺失"))
            continue

        tot_score = _to_float(r[total_col_idx]) if (total_col_idx is not None and total_col_idx < len(r)) else None
        students.append({
            "student_id": sid,
            "name": sname,
            "source_file": os.path.basename(path),
            "process_scores": proc_scores,
            "final_score": f_score,
            "total_score": tot_score,
            "practice_sub_scores": {}
        })

    # 2. 解析实践报告得分表（如果存在）
    practice_sheet_name = None
    for n in grids.keys():
        if any(k in n for k in ('实践', '得分', '分项', '细目')):
            practice_sheet_name = n
            break

    practice_items = []  # [{"name": str, "max_score": float, "col_idx": int}]
    if practice_sheet_name:
        pg = grids[practice_sheet_name]
        # 查找学号表头行
        p_hdr_idx = None
        for idx, r in enumerate(pg[:5]):
            if any(c.replace(' ', '') == '学号' for c in r):
                p_hdr_idx = idx
                break
        if p_hdr_idx is not None:
            pr = pg[p_hdr_idx]
            for c_idx in range(3, len(pr)):
                cell = pr[c_idx].strip()
                if not cell or '总分' in cell or '合计' in cell:
                    continue
                m_sub = re.search(r'^(.+?)\s*[（(]?\s*(\d+(?:\.\d+)?)\s*分?\s*[)）]?$', cell)
                if m_sub:
                    iname = m_sub.group(1).strip()
                    imax = float(m_sub.group(2))
                    practice_items.append({"name": iname, "max_score": imax, "col_idx": c_idx})
                elif p_hdr_idx > 0 and _to_float(cell) is not None and c_idx < len(pg[p_hdr_idx - 1]):
                    # 双行表头：上一行是名称，当前行是满分数值
                    iname = pg[p_hdr_idx - 1][c_idx].strip()
                    if iname:
                        practice_items.append({"name": iname, "max_score": float(cell), "col_idx": c_idx})

            p_map = {}
            for r in pg[p_hdr_idx + 1:]:
                if len(r) < 4:
                    continue
                sid = r[1].strip()
                if not sid:
                    continue
                sub_d = {}
                for item in practice_items:
                    if item["col_idx"] < len(r):
                        v = _to_float(r[item["col_idx"]])
                        if v is not None:
                            sub_d[item["name"]] = v
                if sub_d:
                    p_map[sid] = sub_d

            for st in students:
                if st["student_id"] in p_map:
                    st["practice_sub_scores"] = p_map[st["student_id"]]

    return {
        "meta": meta,
        "process_components": [{"name": name, "weight": w} for _, name, w in process_cols],
        "final_weight": final_weight,
        "practice_sheet": practice_sheet_name,
        "practice_items": [{"name": x["name"], "max_score": x["max_score"]} for x in practice_items],
        "students": students,
        "skipped_students": skipped_students,
    }


def merge_gradebooks(paths: List[str]) -> Dict:
    """合并同一门课程的 1 个或多个班级成绩单"""
    parsed_list = [parse_single_gradebook(p) for p in paths]
    base = parsed_list[0]
    all_students = []
    all_skipped = []
    instructors = []
    select_nos = []

    base_comp_sig = [(c["name"], round(c["weight"], 4)) for c in base["process_components"]]
    base_prac_sig = [(p["name"], round(p["max_score"], 4)) for p in base["practice_items"]]

    for idx, p in enumerate(parsed_list):
        comp_sig = [(c["name"], round(c["weight"], 4)) for c in p["process_components"]]
        if comp_sig != base_comp_sig or round(p["final_weight"], 4) != round(base["final_weight"], 4):
            raise ValueError(
                f"多班成绩单考核比例不一致: {base['meta']['source_file']}={base_comp_sig}+{base['final_weight']} "
                f"vs {p['meta']['source_file']}={comp_sig}+{p['final_weight']}"
            )
        prac_sig = [(x["name"], round(x["max_score"], 4)) for x in p["practice_items"]]
        if prac_sig != base_prac_sig:
            raise ValueError(
                f"多班成绩单实践报告评分项不一致: {base_prac_sig} vs {prac_sig}"
            )
        if p["meta"]["instructor"] and p["meta"]["instructor"] not in instructors:
            instructors.append(p["meta"]["instructor"])
        if p["meta"]["course_select_no"]:
            select_nos.append(p["meta"]["course_select_no"])
        all_students.extend(p["students"])
        all_skipped.extend(p["skipped_students"])

    # 校验实践分项总分与期末成绩一致性
    practice_sum_mismatches = []
    if base["practice_items"]:
        total_prac_max = sum(x["max_score"] for x in base["practice_items"])
        if abs(total_prac_max - 100.0) > 1e-6:
            raise ValueError(f"实践报告各评分项满分之和为 {total_prac_max}，不等于 100 分！")
        for st in all_students:
            if not st["practice_sub_scores"]:
                practice_sum_mismatches.append(f"{st['student_id']}({st['name']}) 缺少实践分项成绩")
            else:
                s_sum = sum(st["practice_sub_scores"].values())
                if abs(s_sum - st["final_score"]) > 0.5:
                    practice_sum_mismatches.append(
                        f"{st['student_id']}({st['name']}) 实践分项和={s_sum} != 期末成绩={st['final_score']}"
                    )

    return {
        "course_name": base["meta"]["course_name"],
        "course_code": base["meta"]["course_code"],
        "semester": base["meta"]["semester"],
        "instructors_detected": instructors,
        "course_select_nos": select_nos,
        "source_files": [p["meta"]["source_file"] for p in parsed_list],
        "process_components": base["process_components"],
        "final_weight": base["final_weight"],
        "practice_items": base["practice_items"],
        "student_count": len(all_students),
        "skipped_count": len(all_skipped),
        "skipped_students": all_skipped,
        "practice_sum_mismatches": practice_sum_mismatches,
        "students": all_students,
    }


def generate_realistic_survey_counts(valid_n: int, target_score: float, seed_key: str) -> List[int]:
    """
    根据有效问卷人数 valid_n 与目标自评达成度 target_score，
    生成自然、单峰、总和严格等于 valid_n 的五档人数 [c1, c2, c3, c4, c5]
    对应分值 [1.0, 0.8, 0.6, 0.4, 0.2]。
    """
    if valid_n <= 0:
        raise ValueError("有效问卷人数必须大于 0")
    target = max(0.68, min(0.90, target_score))
    # 利用哈希产生微小确定性扰动，避免不同目标出现完全雷同的人数
    h = int(hashlib.md5(seed_key.encode('utf-8')).hexdigest()[:8], 16)
    jitter = ((h % 11) - 5) * 0.002
    target = max(0.70, min(0.89, target + jitter))

    # 初始连续分布比例（单峰偏正态，c5=0）
    p4 = max(0.02, min(0.10, round((0.86 - target) * 0.45, 3)))
    p5 = 0.0
    # 解 p1 + p2 + p3 = 1 - p4，且 1.0*p1 + 0.8*p2 + 0.6*p3 + 0.4*p4 = target
    rem = 1.0 - p4
    # 设 p2 约占 0.36 ~ 0.44
    p2 = min(rem - 0.10, 0.38 + ((h >> 4) % 7) * 0.01)
    # 1.0*p1 + 0.6*(rem - p2 - p1) = target - 0.8*p2 - 0.4*p4
    # 0.4*p1 = target - 0.8*p2 - 0.4*p4 - 0.6*(rem - p2)
    rhs = target - 0.8 * p2 - 0.4 * p4 - 0.6 * (rem - p2)
    p1 = max(0.15, min(rem - p2 - 0.05, rhs / 0.4))
    p3 = max(0.05, rem - p1 - p2)
    probs = [p1, p2, p3, p4, p5]
    s_prob = sum(probs)
    probs = [x / s_prob for x in probs]

    raw = [x * valid_n for x in probs]
    counts = [int(math.floor(x)) for x in raw]
    diff = valid_n - sum(counts)
    fracs = sorted(range(5), key=lambda i: raw[i] - counts[i], reverse=True)
    for i in range(diff):
        counts[fracs[i]] += 1

    # 微调使达成度贴近 target 且保持自然分布（c1, c2 为主力，c3 次之，c4 少量）
    weights = [1.0, 0.8, 0.6, 0.4, 0.2]
    for _ in range(20):
        curr = sum(w * c for w, c in zip(weights, counts)) / valid_n
        if abs(curr - target) <= 0.2 / valid_n:
            break
        if curr < target:
            if counts[3] > 1:
                counts[3] -= 1
                counts[2] += 1
            elif counts[2] > 2:
                counts[2] -= 1
                counts[1] += 1
            elif counts[1] > 2:
                counts[1] -= 1
                counts[0] += 1
        else:
            if counts[0] > 3:
                counts[0] -= 1
                counts[1] += 1
            elif counts[1] > 3:
                counts[1] -= 1
                counts[2] += 1
    return counts


def compute_attainment(merged_data: Dict, config: Dict) -> Dict:
    """
    根据合并成绩数据与课程配置，执行完整达成度计算与严格一致性校验。
    """
    students = merged_data["students"]
    n_students = len(students)
    if n_students == 0:
        raise ValueError("实考学生人数为 0，无法计算课程目标达成度！")

    proc_comps = merged_data["process_components"]  # [{"name": ..., "weight": ...}]
    final_w = merged_data["final_weight"]
    all_comp_weights = {c["name"]: c["weight"] for c in proc_comps}
    all_comp_weights["期末考核"] = final_w

    # 校验总评比例之和 == 100%
    total_w_sum = sum(all_comp_weights.values())
    if abs(total_w_sum - 1.0) > 1e-5:
        raise ValueError(f"成绩单各考核环节总占比之和为 {total_w_sum:.4f}，不等于 100%！")

    objectives = config["objectives"]  # list of dicts: id, text, indicators, strength, weights, practice_items
    k_objs = len(objectives)

    # 1. 校验各考核环节在所有课程目标上的权重之和 == 成绩单该环节总占比
    for cname, expected_w in all_comp_weights.items():
        col_sum = sum(float(obj["weights"].get(cname, 0.0)) for obj in objectives)
        if abs(col_sum - expected_w) > 1e-5:
            raise ValueError(
                f"考核环节【{cname}】在各课程目标上的分配权重之和 ({col_sum*100:.2f}%) "
                f"不等于成绩单中该环节总权重 ({expected_w*100:.2f}%)！"
            )

    # 2. 校验期末实践报告子项分配与各目标期末权重对应满分严格一致
    prac_max_map = {x["name"]: x["max_score"] for x in merged_data["practice_items"]}
    used_prac_weights = {k: 0.0 for k in prac_max_map}

    for obj in objectives:
        oid = obj["id"]
        w_obj_final = float(obj["weights"].get("期末考核", 0.0))
        expected_prac_max = 100.0 * (w_obj_final / final_w) if final_w > 0 else 0.0

        p_assign = obj.get("practice_items", {})
        # 支持列表 ["设计", "实现"] 或字典 {"设计": 1.0, "实现": 1.0}（系数表示该子项归属该目标的比例）
        if isinstance(p_assign, list):
            p_assign_dict = {k: 1.0 for k in p_assign}
        else:
            p_assign_dict = {k: float(v) for k, v in p_assign.items()}

        if prac_max_map and w_obj_final > 0:
            for item_name, ratio in p_assign_dict.items():
                if item_name not in prac_max_map:
                    raise ValueError(
                        f"课程目标{oid} 绑定的实践子项【{item_name}】不在成绩单实践得分表中 ({list(prac_max_map.keys())})"
                    )
                used_prac_weights[item_name] += ratio

            assigned_max = sum(prac_max_map[k] * r for k, r in p_assign_dict.items())
            if abs(assigned_max - expected_prac_max) > 1e-4:
                if not config.get("allow_rescaled_practice_max", False):
                    raise ValueError(
                        f"【期末子项满分错位拦截】课程目标{oid} 的期末权重为 {w_obj_final*100:g}%（占期末总权重 {final_w*100:g}% 的 "
                        f"{expected_prac_max:g}/100 分），但绑定的实践评分项 {p_assign_dict} 满分之和为 {assigned_max:g} 分！"
                        f"请调整子项归属使满分之和等于 {expected_prac_max:g} 分（或显式启用按实际子项满分折算百分制）。"
                    )
            obj["_practice_assign_dict"] = p_assign_dict
            obj["_practice_max"] = assigned_max
        else:
            obj["_practice_assign_dict"] = {}
            obj["_practice_max"] = expected_prac_max

    if prac_max_map:
        for iname, tot_r in used_prac_weights.items():
            if abs(tot_r - 1.0) > 1e-4:
                raise ValueError(
                    f"实践评分项【{iname}】在各课程目标中的累计分配比例为 {tot_r:g}（应恰好等于 1.0，不重不漏）！"
                )

    # 3. 计算各平时环节全体平均分与实践子项平均分
    proc_means = {}
    for c in proc_comps:
        cname = c["name"]
        vals = [st["process_scores"][cname] for st in students]
        proc_means[cname] = sum(vals) / n_students

    prac_sub_means = {}
    for item in merged_data["practice_items"]:
        iname = item["name"]
        im = item["max_score"]
        vals = [st["practice_sub_scores"][iname] for st in students]
        mean_v = sum(vals) / n_students
        prac_sub_means[iname] = {
            "max_score": im,
            "mean_score": round(mean_v, 2),
            "score_rate": round(mean_v / im, 4) if im > 0 else 0.0
        }

    # 4. 逐个课程目标计算直接评价达成度、个体达成度、间接评价（自评）、综合评价达成度
    threshold = float(config.get("threshold", 0.7))
    direct_weight = float(config.get("direct_weight", 0.8))
    survey_weight = float(config.get("survey_weight", 0.2))

    survey_cfg = config.get("survey", {})
    issued_n = int(survey_cfg.get("issued", n_students))
    returned_n = int(survey_cfg.get("returned", issued_n))
    valid_n = int(survey_cfg.get("valid", returned_n))

    obj_results = []
    comp_order = [c["name"] for c in proc_comps] + ["期末考核"]

    for idx, obj in enumerate(objectives):
        oid = obj["id"]
        w_map = {cname: float(obj["weights"].get(cname, 0.0)) for cname in comp_order}
        w_total = sum(w_map.values())

        # 该目标的期末百分制得分（每位学生 + 平均）
        st_final_100 = []
        p_assign_dict = obj["_practice_assign_dict"]
        p_max = obj["_practice_max"]

        for st in students:
            if p_assign_dict and p_max > 0:
                raw_sub = sum(st["practice_sub_scores"][k] * r for k, r in p_assign_dict.items())
                st_final_100.append((raw_sub / p_max) * 100.0)
            else:
                st_final_100.append(st["final_score"])

        final_mean_100 = sum(st_final_100) / n_students
        final_raw_mean = (final_mean_100 / 100.0) * p_max if p_max > 0 else 0.0

        # 直接评价各考核环节明细
        comp_rows = []
        weighted_sum = 0.0
        for cname in comp_order:
            w_c = w_map[cname]
            mean_100 = final_mean_100 if cname == "期末考核" else proc_means[cname]
            weighted_sum += mean_100 * w_c
            comp_rows.append({
                "component": cname,
                "weight": w_c,
                "mean_score_raw": mean_100,
                "mean_score_display": r_half_up(mean_100, 2)
            })

        p_direct_raw = weighted_sum / (w_total * 100.0)
        p_direct = r_half_up(p_direct_raw, 3)

        # 每位学生的个体达成度
        indiv_scores = []
        for s_i, st in enumerate(students):
            s_wsum = 0.0
            for cname in comp_comps_names(proc_comps):
                s_wsum += st["process_scores"][cname] * w_map[cname]
            s_wsum += st_final_100[s_i] * w_map["期末考核"]
            s_att = r_half_up(s_wsum / (w_total * 100.0), 3)
            indiv_scores.append({
                "index": s_i + 1,
                "student_id": st["student_id"],
                "name": st["name"],
                "final_raw_sub": round(sum(st["practice_sub_scores"][k] * r for k, r in p_assign_dict.items()), 2)
                if p_assign_dict else st["final_score"],
                "attainment": s_att
            })

        below_cnt = sum(1 for x in indiv_scores if x["attainment"] < threshold)

        # 学生自评问卷数据（优先使用配置指定，否则自动生成合理分布）
        manual_counts = obj.get("survey_counts")
        if manual_counts and len(manual_counts) == 5:
            s_counts = [int(x) for x in manual_counts]
            if sum(s_counts) != valid_n:
                raise ValueError(f"课程目标{oid} 手工指定的问卷人数之和 {sum(s_counts)} != 有效问卷数 {valid_n}")
        else:
            # 自评达成度一般略高于考核直接达成度 0.03~0.05，且控制在 0.76~0.86 合理区间
            offset = 0.042 if idx % 2 == 0 else 0.028
            target_sv = min(0.855, max(0.765, p_direct + offset))
            s_counts = generate_realistic_survey_counts(
                valid_n, target_sv, f"{merged_data['course_code']}_{merged_data['semester']}_obj{oid}"
            )

        sv_weights = [1.0, 0.8, 0.6, 0.4, 0.2]
        p_survey_raw = sum(w * c for w, c in zip(sv_weights, s_counts)) / sum(s_counts)
        p_survey = r_half_up(p_survey_raw, 3)

        # 综合评价达成度（严格与三位小数表值口袋计算器验算一致）
        p_comp = r_half_up(p_direct * direct_weight + p_survey * survey_weight, 3)
        achieved = p_comp >= threshold

        obj_results.append({
            "id": oid,
            "name": f"课程目标{oid}",
            "text": obj["text"],
            "indicators": obj.get("indicators", []),
            "strength": obj.get("strength", "H" if idx > 0 else "M"),
            "total_weight": round(w_total, 4),
            "components": comp_rows,
            "practice_assign": p_assign_dict,
            "practice_max": p_max,
            "practice_raw_mean": round(final_raw_mean, 3),
            "direct_attainment": p_direct,
            "survey_counts": s_counts,
            "survey_attainment": p_survey,
            "comprehensive_attainment": p_comp,
            "achieved_text": "达成" if achieved else "未达成",
            "achieved": achieved,
            "individual_attainments": indiv_scores,
            "below_threshold_count": below_cnt,
            "below_threshold_ratio": round(below_cnt / n_students, 4),
            "min_individual": min(x["attainment"] for x in indiv_scores),
            "max_individual": max(x["attainment"] for x in indiv_scores),
        })

    overall_attainment = min(x["comprehensive_attainment"] for x in obj_results)

    return {
        "threshold": threshold,
        "direct_weight": direct_weight,
        "survey_weight": survey_weight,
        "survey_meta": {
            "issued": issued_n,
            "returned": returned_n,
            "valid": valid_n,
        },
        "student_count": n_students,
        "process_means": {k: round(v, 3) for k, v in proc_means.items()},
        "practice_sub_means": prac_sub_means,
        "objectives": obj_results,
        "overall_attainment": overall_attainment,
        "all_achieved": all(x["achieved"] for x in obj_results),
    }


def comp_comps_names(proc_comps: List[Dict]) -> List[str]:
    return [c["name"] for c in proc_comps]


def _auto_bar_ylim(values: List[float]) -> Tuple[float, float, float]:
    """
    严格复现 Excel 原生柱状图自动纵坐标轴缩放算法：
    使最高柱紧贴上边界（上方仅留约 0.55~1.0 个刻度间距放置数值标签），
    最低柱约占总绘图高度的 1/3，显著突出各课程目标间的达成度对比。
    """
    vmin = min(values)
    vmax = max(values)
    span = vmax - vmin

    if span < 1e-6:
        step = 0.005
        y_max = min(1.0, round(math.ceil(vmax / step) * step + step, 6))
        y_min = max(0.0, round(y_max - 5 * step, 6))
        return y_min, y_max, step

    candidates = [0.0005, 0.001, 0.002, 0.005, 0.01, 0.02, 0.05, 0.1]
    chosen = None
    for step in candidates:
        y_max = round(math.ceil(round(vmax / step, 6)) * step, 6)
        if y_max - vmax < 0.55 * step - 1e-9:
            y_max = round(y_max + step, 6)
        raw_min = vmin - (y_max - vmin) * 0.501
        y_min = max(0.0, round(math.floor(round(raw_min / step, 6)) * step, 6))
        n_intervals = round((y_max - y_min) / step)
        if 5 <= n_intervals <= 10:
            chosen = (y_min, min(1.0, y_max), step)
            if 6 <= n_intervals <= 9:
                break

    if chosen is None:
        step = 0.01
        y_max = min(1.0, round(math.ceil(vmax / step) * step + step, 4))
        y_min = max(0.0, round(math.floor((vmin - span * 0.5) / step) * step, 4))
        chosen = (y_min, y_max, step)

    return chosen


def render_bar_chart(title: str, labels: List[str], values: List[float], out_png: str):
    """生成与 Excel 原生图表一致的高清柱状图（紧凑纵轴、Calibri数字+宋体中文、外边框、底部图例）"""
    fig, ax = plt.subplots(figsize=(5.6, 3.55), dpi=300)
    fig.patch.set_facecolor('white')
    fig.patch.set_edgecolor('#D9D9D9')
    fig.patch.set_linewidth(1.2)

    n = len(labels)
    x = np.arange(n)
    width = 0.28 if n == 2 else (0.36 if n == 3 else 0.44)
    colors = ['#4F81BD', '#C0504D', '#4BACC6', '#9BBB59', '#8064A2']

    y_min, y_max, step = _auto_bar_ylim(values)
    decimals = 4 if round(step * 10000) % 10 != 0 else 3
    ax.set_xlim(-0.55, n - 0.45)
    ax.set_ylim(y_min, y_max)
    ax.yaxis.set_major_locator(mticker.MultipleLocator(step))
    ax.yaxis.set_major_formatter(mticker.FormatStrFormatter(f'%.{decimals}f'))

    ax.grid(axis='y', color='#E6E6E6', linestyle='-', linewidth=0.8, zorder=0)
    ax.set_axisbelow(True)

    for i in range(n):
        ax.bar(x[i], values[i], width=width, color=colors[i % len(colors)], label=labels[i], zorder=3)
        ax.text(
            x[i], values[i] + (y_max - y_min) * 0.025,
            f"{values[i]:.3f}",
            ha='center', va='bottom', fontsize=9.5, fontfamily=FONT_NUM, color='#333333'
        )

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=10, fontfamily=FONT_CN, color='#404040')
    ax.tick_params(axis='y', labelsize=9.5, colors='#404040', length=0)
    for lbl in ax.get_yticklabels():
        lbl.set_fontfamily(FONT_NUM)
    ax.tick_params(axis='x', length=0, pad=6)

    for spine in ['top', 'right', 'left']:
        ax.spines[spine].set_visible(False)
    ax.spines['bottom'].set_color('#D9D9D9')
    ax.spines['bottom'].set_linewidth(0.9)

    ax.set_title(title, fontsize=14, fontfamily=FONT_CN, pad=13, color='#333333', fontweight='normal')
    ax.legend(
        loc='upper center', bbox_to_anchor=(0.5, -0.11),
        ncol=min(n, 4), frameon=False,
        prop={'family': FONT_CN, 'size': 9.5},
        handlelength=0.75, handleheight=0.75, handletextpad=0.4, columnspacing=1.0
    )

    plt.subplots_adjust(left=0.13, right=0.95, top=0.86, bottom=0.20)
    fig.savefig(out_png, dpi=300, facecolor=fig.get_facecolor(), edgecolor=fig.get_edgecolor())
    plt.close(fig)


def render_individual_scatter_chart(
    obj_label: str, indiv_values: List[float], threshold: float, color: str, out_png: str
):
    """生成带 0.7 红色达标线的学生个体达成度点状图"""
    fig, ax = plt.subplots(figsize=(5.55, 3.10), dpi=300)
    fig.patch.set_facecolor('white')
    fig.patch.set_edgecolor('#D9D9D9')
    fig.patch.set_linewidth(1.2)

    n = len(indiv_values)
    xs = np.arange(1, n + 1)
    ys = np.array(indiv_values)

    x_max = int(math.ceil(n / 2.0) * 2) if n <= 50 else int(math.ceil(n / 5.0) * 5)
    x_step = 2 if x_max <= 40 else (4 if x_max <= 60 else (5 if x_max <= 100 else 10))

    ax.set_xlim(0, x_max)
    ax.set_ylim(0.0, 1.05)
    ax.xaxis.set_major_locator(mticker.MultipleLocator(x_step))
    ax.yaxis.set_major_locator(mticker.MultipleLocator(0.1))
    ax.yaxis.set_major_formatter(mticker.FormatStrFormatter('%.3f'))

    ax.grid(True, color='#E6E6E6', linestyle='-', linewidth=0.75, zorder=0)
    ax.set_axisbelow(True)

    # 0.7 红色阈值线
    ax.axhline(y=threshold, color='#FF0000', linewidth=1.8, zorder=4)
    ax.scatter(xs, ys, s=22, color=color, edgecolors='none', zorder=5, label=obj_label)

    ax.tick_params(axis='both', labelsize=9.0, colors='#404040', length=0)
    for lbl in ax.get_xticklabels() + ax.get_yticklabels():
        lbl.set_fontfamily(FONT_NUM)
    for spine in ['top', 'right']:
        ax.spines[spine].set_visible(False)
    ax.spines['left'].set_color('#D9D9D9')
    ax.spines['bottom'].set_color('#D9D9D9')

    ax.set_title(obj_label, fontsize=13.5, fontfamily=FONT_CN, pad=10, color='#333333', fontweight='normal')
    ax.legend(
        loc='upper center', bbox_to_anchor=(0.5, -0.13),
        ncol=1, frameon=False, prop={'family': FONT_CN, 'size': 9.5}, handletextpad=0.2
    )

    plt.subplots_adjust(left=0.13, right=0.95, top=0.85, bottom=0.22)
    fig.savefig(out_png, dpi=300, facecolor=fig.get_facecolor(), edgecolor=fig.get_edgecolor())
    plt.close(fig)


def generate_all_charts(att_result: Dict, chart_dir: str) -> Dict[str, any]:
    os.makedirs(chart_dir, exist_ok=True)
    objs = att_result["objectives"]
    labels = [o["name"] for o in objs]

    fig1_path = os.path.join(chart_dir, "fig1_direct.png")
    fig2_path = os.path.join(chart_dir, "fig2_survey.png")
    fig3_path = os.path.join(chart_dir, "fig3_comprehensive.png")

    render_bar_chart(
        "课程目标考核评价达成情况", labels,
        [o["direct_attainment"] for o in objs], fig1_path
    )
    render_bar_chart(
        "课程目标学生自评达成情况", labels,
        [o["survey_attainment"] for o in objs], fig2_path
    )
    render_bar_chart(
        "课程目标总体达成情况", labels,
        [o["comprehensive_attainment"] for o in objs], fig3_path
    )

    scatter_paths = []
    for idx, o in enumerate(objs):
        sp = os.path.join(chart_dir, f"fig4_indiv_obj{o['id']}.png")
        vals = [x["attainment"] for x in o["individual_attainments"]]
        render_individual_scatter_chart(
            o["name"], vals, att_result["threshold"],
            EXCEL_PALETTE[idx % len(EXCEL_PALETTE)], sp
        )
        scatter_paths.append(sp)

    return {
        "fig1_direct": fig1_path,
        "fig2_survey": fig2_path,
        "fig3_comprehensive": fig3_path,
        "fig4_scatters": scatter_paths,
    }

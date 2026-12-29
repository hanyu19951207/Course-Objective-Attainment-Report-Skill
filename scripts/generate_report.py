# -*- coding: utf-8 -*-
"""
课程目标达成度持续改进报告自动化工作流 CLI 入口 (generate_report.py)

子命令：
1. lookup  : 在培养方案与课程标准知识库中检索课程信息、课程目标与毕业要求指标点矩阵映射
2. inspect : 解析 1 份或多份班级成绩单 (.xls/.xlsx)，输出实考人数、平时各环节均分及实践报告各维度得分率
3. analyze : 结合草拟的 course_config.json 预计算并严格校验各级达成度数据（供撰写针对性分析与持续改进反思）
4. render  : 一键生成 Word 达成度持续改进报告 (.docx) + Excel 达成度计算表格 (.xlsx) + 全文零残留自检
"""
import argparse
import json
import os
import re
import sys
import tempfile

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(SCRIPT_DIR)
DEFAULT_DB_PATH = os.path.join(SKILL_DIR, "resources", "curriculum_db.json")
DEFAULT_TEMPLATE_DIR = os.path.join(SKILL_DIR, "resources", "templates")

sys.path.insert(0, SCRIPT_DIR)


def cmd_lookup(args):
    with open(args.db, "r", encoding="utf-8") as f:
        db = json.load(f)

    q = args.query.strip().lower()
    matches = []
    for group_name, clist in db["courses"].items():
        for c in clist:
            if q in c["course_name"].lower() or q == c["course_code"].lower():
                matches.append((group_name, c))

    # 同时用查询词与已匹配课程的课程名来查找毕业要求矩阵（支持用课程代码反查矩阵）
    search_names = {q, q.replace("*", "")}
    for _, c in matches:
        cn = c["course_name"].lower()
        search_names.add(cn)
        search_names.add(cn.replace("*", ""))

    matrix_hits = {}
    for m_name, m_dict in db["course_matrices"].items():
        for k_course, inds in m_dict.items():
            kl = k_course.lower()
            kln = kl.replace("*", "")
            if any(sn and (sn == kln or sn == kl or (len(sn) >= 2 and (sn in kln or kln in sn))) for sn in search_names):
                matrix_hits[m_name] = {"course_key": k_course, "indicators": inds}

    # 展开指标点全文
    expanded_indicators = {}
    for m_name, hit in matrix_hits.items():
        major_key = "人工智能" if "人工智能" in m_name else "数据科学与大数据技术"
        g_reqs = db["graduation_requirements"].get(major_key, {})
        ind_details = []
        for ind_id, weight in hit["indicators"].items():
            req_id = ind_id.split(".")[0]
            req_obj = g_reqs.get(req_id, {})
            ind_details.append({
                "indicator_id": ind_id,
                "matrix_weight": weight,
                "suggested_strength": "H" if weight >= 0.3 else ("M" if weight >= 0.2 else "L"),
                "req_text": req_obj.get("title", ""),
                "ind_text": req_obj.get("indicators", {}).get(ind_id, "")
            })
        expanded_indicators[m_name] = ind_details

    out = {
        "query": args.query,
        "matched_courses": [{"source": g, **c} for g, c in matches],
        "matrix_mappings": expanded_indicators,
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))


def cmd_inspect(args):
    import grade_analyzer as ga
    merged = ga.merge_gradebooks(args.gradebooks)
    n = merged["student_count"]
    proc_summary = {}
    for pc in merged["process_components"]:
        cname = pc["name"]
        vals = [st["process_scores"][cname] for st in merged["students"]]
        proc_summary[cname] = {
            "weight": pc["weight"],
            "mean": round(sum(vals) / n, 2) if n else 0,
            "min": min(vals) if n else 0,
            "max": max(vals) if n else 0,
            "below_60": sum(1 for v in vals if v < 60)
        }

    prac_summary = []
    for pi in merged["practice_items"]:
        iname = pi["name"]
        imax = pi["max_score"]
        vals = [st["practice_sub_scores"][iname] for st in merged["students"] if iname in st["practice_sub_scores"]]
        mean_v = sum(vals) / len(vals) if vals else 0
        prac_summary.append({
            "name": iname,
            "max_score": imax,
            "mean": round(mean_v, 2),
            "score_rate_100": round((mean_v / imax) * 100, 2) if imax > 0 else 0
        })

    final_vals = [st["final_score"] for st in merged["students"]]
    report = {
        "course_name_in_sheet": merged["course_name"],
        "course_code_in_sheet": merged["course_code"],
        "semester_in_sheet": merged["semester"],
        "instructors_detected": merged["instructors_detected"],
        "course_select_nos": merged["course_select_nos"],
        "source_files": merged["source_files"],
        "valid_student_count": n,
        "skipped_student_count": merged["skipped_count"],
        "skipped_students": merged["skipped_students"],
        "process_summary": proc_summary,
        "final_exam": {
            "weight": merged["final_weight"],
            "mean": round(sum(final_vals) / n, 2) if n else 0,
            "min": min(final_vals) if n else 0,
            "max": max(final_vals) if n else 0,
            "below_60": sum(1 for v in final_vals if v < 60)
        },
        "practice_items_summary": prac_summary,
        "practice_sum_mismatches": merged["practice_sum_mismatches"]
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))


def cmd_analyze(args):
    import grade_analyzer as ga
    merged = ga.merge_gradebooks(args.gradebooks)
    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    att = ga.compute_attainment(merged, cfg)

    # 输出精简摘要供撰写反思使用
    compact = copy_without_full_individuals(att)
    text = json.dumps(compact, ensure_ascii=False, indent=2)
    print(text)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump(att, f, ensure_ascii=False, indent=2)


def copy_without_full_individuals(att):
    out = dict(att)
    objs_slim = []
    for o in att["objectives"]:
        o_copy = dict(o)
        # 仅展示低于阈值的个体列表，避免刷屏
        below_list = [x for x in o["individual_attainments"] if x["attainment"] < att["threshold"]]
        o_copy["below_threshold_students"] = below_list
        del o_copy["individual_attainments"]
        objs_slim.append(o_copy)
    out["objectives"] = objs_slim
    return out


def _safe_save_path(target_path: str) -> str:
    """若目标文件正在被 Word/Excel 打开占用，自动回退保存为 _更新版 文件名，避免 PermissionError 崩溃"""
    if not os.path.exists(target_path):
        return target_path
    try:
        with open(target_path, "ab"):
            pass
        return target_path
    except PermissionError:
        base, ext = os.path.splitext(target_path)
        for idx in range(1, 20):
            suffix = "_更新版" if idx == 1 else f"_更新版{idx}"
            cand = f"{base}{suffix}{ext}"
            if not os.path.exists(cand):
                return cand
            try:
                with open(cand, "ab"):
                    pass
                return cand
            except PermissionError:
                continue
        return f"{base}_new{ext}"


def cmd_render(args):
    import grade_analyzer as ga
    import report_renderer as rr
    merged = ga.merge_gradebooks(args.gradebooks)
    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    att = ga.compute_attainment(merged, cfg)

    outdir = os.path.abspath(args.outdir)
    os.makedirs(outdir, exist_ok=True)

    raw_cname = cfg["course_info"]["course_name"].replace("*", "").strip()
    prefix = args.prefix or f"《{raw_cname}》"
    out_docx = _safe_save_path(os.path.join(outdir, f"{prefix}课程目标达成情况分析及持续改进报告.docx"))
    out_xlsx = _safe_save_path(os.path.join(outdir, f"{prefix}课程目标达成度计算表格.xlsx"))

    with tempfile.TemporaryDirectory() as tmp_chart_dir:
        chart_dir = args.chart_dir or tmp_chart_dir
        charts = ga.generate_all_charts(att, chart_dir)
        rr.render_excel_workbook(cfg, merged, att, out_xlsx)
        rr.render_word_report(args.template_dir, cfg, merged, att, charts, out_docx)

    issues = rr.verify_generated_docx(out_docx, cfg, att)
    result = {
        "status": "SUCCESS" if not issues else "WARNING",
        "word_report": out_docx,
        "excel_workbook": out_xlsx,
        "student_count": att["student_count"],
        "overall_attainment": att["overall_attainment"],
        "objectives_summary": [
            {
                "name": o["name"],
                "direct": o["direct_attainment"],
                "survey": o["survey_attainment"],
                "comprehensive": o["comprehensive_attainment"],
                "achieved": o["achieved_text"],
                "below_0.7_students": o["below_threshold_count"]
            }
            for o in att["objectives"]
        ],
        "self_check_issues": issues
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if issues:
        sys.exit(2)


def main():
    parser = argparse.ArgumentParser(description="课程目标达成度持续改进报告自动化生成工具")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_lu = sub.add_parser("lookup", help="检索培养方案与课程标准知识库")
    p_lu.add_argument("--query", required=True, help="课程名称关键字或课程代码")
    p_lu.add_argument("--db", default=DEFAULT_DB_PATH)
    p_lu.set_defaults(func=cmd_lookup)

    p_in = sub.add_parser("inspect", help="解析并诊断一份或多份成绩单")
    p_in.add_argument("--gradebooks", nargs="+", required=True, help="成绩登记表路径 (.xls/.xlsx)")
    p_in.set_defaults(func=cmd_inspect)

    p_an = sub.add_parser("analyze", help="校验配置并预计算各级达成度指标")
    p_an.add_argument("--gradebooks", nargs="+", required=True)
    p_an.add_argument("--config", required=True, help="课程报告配置 JSON")
    p_an.add_argument("--out", default="", help="可选：保存完整计算结果 JSON")
    p_an.set_defaults(func=cmd_analyze)

    p_rn = sub.add_parser("render", help="一键渲染 Word 报告与 Excel 计算表")
    p_rn.add_argument("--gradebooks", nargs="+", required=True)
    p_rn.add_argument("--config", required=True)
    p_rn.add_argument("--outdir", required=True)
    p_rn.add_argument("--prefix", default="", help="输出文件名前缀，如 《Python程序设计》")
    p_rn.add_argument("--chart-dir", default="", help="可选：保留生成的 PNG 图表目录")
    p_rn.add_argument("--template-dir", default=DEFAULT_TEMPLATE_DIR)
    p_rn.set_defaults(func=cmd_render)

    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()

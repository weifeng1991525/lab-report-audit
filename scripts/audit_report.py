#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_report.py — 实验报告审核技能：生成 Excel 问题台账 + Markdown 摘要

输入：
- findings.json：audit_crosscheck.py 输出的候选问题列表（agent 可在此基础上增删/改等级）
- 可选：task_name（用于输出文件名）、strictness（严格/标准）、report_meta（报告概况）

输出（保存到 /mnt/results/）：
- audit_findings_<task_name>.xlsx：问题台账
- audit_summary_<task_name>.md：审核摘要

台账列：编号 | 严重等级 | 审核维度 | 文件位置 | 问题描述 | 证据依据 | 修改建议 | 状态 | 审核员备注
"""
import argparse
import json
import os
import sys
from datetime import datetime


# 严重等级排序
SEVERITY_ORDER = {"严重": 0, "中等": 1, "轻微": 2, "提示": 3}
# 状态默认值
DEFAULT_STATUS = "待整改"


def build_findings_rows(findings: list, agent_notes: dict = None) -> list:
    """将候选问题转为台账行，按严重等级排序"""
    agent_notes = agent_notes or {}
    rows = []
    for i, f in enumerate(findings, 1):
        sev = f.get("severity_hint", "中等")
        rows.append({
            "编号": i,
            "严重等级": sev,
            "审核维度": f.get("dimension", ""),
            "文件位置": f.get("location", ""),
            "问题描述": f.get("issue", ""),
            "证据依据": f.get("evidence", ""),
            "修改建议": f.get("suggestion", ""),
            "状态": DEFAULT_STATUS,
            "审核员备注": agent_notes.get(i, ""),
        })
    # 排序：严重等级 + 维度 + 编号
    rows.sort(key=lambda r: (SEVERITY_ORDER.get(r["严重等级"], 9), r["审核维度"], r["编号"]))
    # 重新编号
    for i, r in enumerate(rows, 1):
        r["编号"] = i
    return rows


def write_excel(rows: list, out_path: str):
    """写 Excel 台账"""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = openpyxl.Workbook()
    sh = wb.active
    sh.title = "审核问题台账"

    headers = ["编号", "严重等级", "审核维度", "文件位置", "问题描述",
               "证据依据", "修改建议", "状态", "审核员备注"]
    sh.append(headers)

    # 表头样式
    header_fill = PatternFill("solid", fgColor="D4A04A")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    thin = Side(style="thin", color="D5CFC5")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, len(headers) + 1):
        cell = sh.cell(1, c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    # 严重等级颜色
    sev_fill = {
        "严重": PatternFill("solid", fgColor="F4CCCC"),
        "中等": PatternFill("solid", fgColor="FFF2CC"),
        "轻微": PatternFill("solid", fgColor="D9EAD3"),
        "提示": PatternFill("solid", fgColor="D0E0E3"),
    }
    body_font = Font(name="Arial", size=10)
    for r in rows:
        sh.append([r[h] for h in headers])
        ri = sh.max_row
        for c in range(1, len(headers) + 1):
            cell = sh.cell(ri, c)
            cell.font = body_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
        # 严重等级着色
        sev = r["严重等级"]
        if sev in sev_fill:
            sh.cell(ri, 2).fill = sev_fill[sev]

    # 列宽
    widths = {"A": 6, "B": 10, "C": 22, "D": 40, "E": 50, "F": 50, "G": 40, "H": 10, "I": 20}
    for col, w in widths.items():
        sh.column_dimensions[col].width = w
    sh.row_dimensions[1].height = 28
    # 冻结首行
    sh.freeze_panes = "A2"

    # 添加统计 sheet
    stat_sh = wb.create_sheet("问题统计")
    stat = {}
    for r in rows:
        stat.setdefault(r["严重等级"], 0)
        stat[r["严重等级"]] += 1
    stat_sh.append(["严重等级", "数量"])
    for sev in ["严重", "中等", "轻微", "提示"]:
        if sev in stat:
            stat_sh.append([sev, stat[sev]])
    stat_sh.append(["合计", len(rows)])
    for c in range(1, 3):
        stat_sh.cell(1, c).fill = header_fill
        stat_sh.cell(1, c).font = header_font
    stat_sh.column_dimensions["A"].width = 12
    stat_sh.column_dimensions["B"].width = 10

    # 按维度统计
    dim_sh = wb.create_sheet("维度分布")
    dim_stat = {}
    for r in rows:
        dim_stat.setdefault(r["审核维度"], {"严重": 0, "中等": 0, "轻微": 0, "提示": 0})
        dim_stat[r["审核维度"]][r["严重等级"]] = dim_stat[r["审核维度"]].get(r["严重等级"], 0) + 1
    dim_sh.append(["审核维度", "严重", "中等", "轻微", "提示", "小计"])
    for dim in sorted(dim_stat.keys()):
        s = dim_stat[dim]
        total = sum(s.values())
        dim_sh.append([dim, s.get("严重", 0), s.get("中等", 0), s.get("轻微", 0), s.get("提示", 0), total])
    for c in range(1, 7):
        dim_sh.cell(1, c).fill = header_fill
        dim_sh.cell(1, c).font = header_font
    dim_sh.column_dimensions["A"].width = 28
    for col in "BCDEF":
        dim_sh.column_dimensions[col].width = 8

    # 直接写入目标路径（避免跨盘移动问题）
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    return out_path


def write_markdown_summary(rows: list, out_path: str, task_name: str,
                           strictness: str, report_meta: dict = None):
    """写 Markdown 审核摘要"""
    report_meta = report_meta or {}
    stat = {}
    for r in rows:
        stat.setdefault(r["严重等级"], 0)
        stat[r["严重等级"]] += 1
    dim_stat = {}
    for r in rows:
        dim_stat.setdefault(r["审核维度"], 0)
        dim_stat[r["审核维度"]] += 1

    lines = []
    lines.append(f"# 实验报告审核摘要：{task_name}\n")
    lines.append(f"**审核日期**：{datetime.now().strftime('%Y-%m-%d')}  ")
    lines.append(f"**审核严格度**：{strictness}  ")
    lines.append(f"**报告来源**：{report_meta.get('source', '用户上传')}  ")
    lines.append(f"**报告概况**：{report_meta.get('overview', '—')}\n")

    lines.append("## 一、问题统计\n")
    lines.append("| 严重等级 | 数量 |")
    lines.append("|----------|------|")
    for sev in ["严重", "中等", "轻微", "提示"]:
        if sev in stat:
            lines.append(f"| {sev} | {stat[sev]} |")
    lines.append(f"| **合计** | **{len(rows)}** |\n")

    lines.append("## 二、审核维度覆盖\n")
    lines.append("| 审核维度 | 问题数 |")
    lines.append("|----------|--------|")
    for dim in sorted(dim_stat.keys()):
        lines.append(f"| {dim} | {dim_stat[dim]} |")
    lines.append("")

    lines.append("## 三、严重问题清单（需优先整改）\n")
    severe = [r for r in rows if r["严重等级"] == "严重"]
    if severe:
        for r in severe:
            lines.append(f"### [{r['编号']}] {r['审核维度']} — {r['问题描述']}\n")
            lines.append(f"- **位置**：{r['文件位置']}")
            lines.append(f"- **依据**：{r['证据依据']}")
            lines.append(f"- **建议**：{r['修改建议']}\n")
    else:
        lines.append("无严重问题。\n")

    lines.append("## 四、中等问题清单\n")
    medium = [r for r in rows if r["严重等级"] == "中等"]
    if medium:
        for r in medium:
            lines.append(f"- **[{r['编号']}] {r['审核维度']}**：{r['问题描述']}（位置：{r['文件位置']}；建议：{r['修改建议']}）")
    else:
        lines.append("无中等问题。\n")

    lines.append("\n## 五、轻微问题清单\n")
    minor = [r for r in rows if r["严重等级"] == "轻微"]
    if minor:
        for r in minor:
            lines.append(f"- **[{r['编号']}] {r['审核维度']}**：{r['问题描述']}（位置：{r['文件位置']}）")
    else:
        lines.append("无轻微问题。\n")

    lines.append("\n## 六、总体判断\n")
    if severe:
        lines.append(f"报告存在 {len(severe)} 处严重问题，影响结论可信度，**需优先整改后再用于存档或发表**。")
    else:
        lines.append("报告未发现影响结论的严重问题。")
    if medium:
        lines.append(f"另有 {len(medium)} 处中等问题影响严谨性，建议补充完善。")
    if minor:
        lines.append(f"另有 {len(minor)} 处轻微笔误/格式问题，建议统一修正。")
    lines.append("\n---")
    lines.append("\n*本摘要由 lab-report-audit 技能自动生成；agent 已在候选问题基础上做语义判断与分级。*")

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return out_path


def main():
    ap = argparse.ArgumentParser(description="实验报告审核：生成 Excel 台账 + Markdown 摘要")
    ap.add_argument("findings_json", help="候选问题 JSON 路径")
    ap.add_argument("--task-name", default="实验报告", help="任务名（用于输出文件名）")
    ap.add_argument("--strictness", default="严格", choices=["严格", "标准"], help="审核严格度")
    ap.add_argument("--outdir", default="/mnt/results", help="输出目录")
    ap.add_argument("--meta-json", default=None, help="报告概况 JSON 路径")
    args = ap.parse_args()

    with open(args.findings_json, "r", encoding="utf-8") as f:
        findings = json.load(f)

    report_meta = {}
    if args.meta_json and os.path.exists(args.meta_json):
        with open(args.meta_json, "r", encoding="utf-8") as f:
            report_meta = json.load(f)

    rows = build_findings_rows(findings)
    xlsx_path = os.path.join(args.outdir, f"audit_findings_{args.task_name}.xlsx")
    md_path = os.path.join(args.outdir, f"audit_summary_{args.task_name}.md")

    write_excel(rows, xlsx_path)
    write_markdown_summary(rows, md_path, args.task_name, args.strictness, report_meta)

    print(f"共 {len(rows)} 条问题")
    print(f"Excel 台账：{xlsx_path}")
    print(f"Markdown 摘要：{md_path}")
    return rows


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""preflight_p_label_scan.py — P 标签裁定预检 + 同源核查（lab-report-audit v11.19）

用法:
    python preflight_p_label_scan.py <报告根目录(Output)>

三段扫描:
  [1] 原始层全量覆盖预检：列出没有 "Raw values" 标准原始层的 xlsx 及其原始数据类 sheet
      （灰度值/标准化、克隆计数、流式汇总、TEM、CCK8、液质联用、生存/协变量 …）——
      这些指标的 P 标签无法走标准仲裁路径，须人工补裁（从该层个体值算 Welch）。
  [2] P 标签位点核查：每个「关键组间差异」sheet 的 P值列标签合法性
      （{ns, P<0.05/0.01/0.001/0.0001, -}）、Prism 标注列合法性、
      非参考组行 P值 == '-' 的参考组劫持源检测。
  [3] 列错位残留检测（openpyxl 1-based 事故防护）：Mean±SD 列若含 P 标签串
      （^P<0.x$ / ^ns$）= 在位写入整列左移一列的残留，必须恢复原表后重写。

退出码: 0 = 无 [2][3] 异常（[1] 清单仅提示）；1 = 存在 [2] 或 [3] 异常。
"""
import argparse
import os
import re
import sys

import openpyxl

RAWISH_KW = ("灰度值", "标准化", "克隆", "流式", "TEM", "CCK8", "CCK-8", "检测结果",
             "液质", "生存", "协变量", "阳性面积", "峰面积", "汇总", "表达", "Ct值")
LEGAL_P = {"ns", "P<0.05", "P<0.01", "P<0.001", "P<0.0001", "-", ""}
LEGAL_ANN = {"ns", "*", "**", "***", "****", "-", ""}
PLIKE = re.compile(r"^P<0\.\d+$|^ns$")


def find_col(hdr, kws, excl=()):
    for j, h in enumerate(hdr):
        hs = str(h or "")
        if any(k in hs for k in kws) and not any(x in hs for x in excl):
            return j
    return None


def scan_p_labels(fp, rel, sheets, issues):
    wb = openpyxl.load_workbook(fp, read_only=True, data_only=True)
    for s in sheets:
        if "关键" not in s or "差异" not in s:
            continue
        rows = list(wb[s].iter_rows(values_only=True))
        hdr_i = next((i for i, r in enumerate(rows[:8]) if r and str(r[0] or "").startswith("分组")), None)
        if hdr_i is None:
            continue
        hdr = [str(c or "") for c in rows[hdr_i]]
        pcol = find_col(hdr, ("P值",))
        mcol = find_col(hdr, ("均值", "Mean"))
        acol = find_col(hdr, ("Prism", "标注"), excl=("P值",))
        dcol = find_col(hdr, ("方向", "Direction"))
        if pcol is None:
            issues.append((rel, s, "无 P值 列（表头异常）"))
            continue
        for r in rows[hdr_i + 1:]:
            g = str(r[0] or "").strip() if r else ""
            if not g or g.startswith("注"):
                break
            is_ref = dcol is not None and str(r[dcol] or "").strip().lower() == "reference"
            pval = str(r[pcol] or "").strip() if pcol < len(r) else ""
            pval_ns = pval.replace(" ", "")
            if pval_ns not in LEGAL_P:
                issues.append((rel, s, f"组 {g}: P值列非法标签 {pval!r}（合法: {sorted(LEGAL_P - {'', '-'}) + ['-']}）"))
            if pval_ns == "-" and not is_ref:
                issues.append((rel, s, f"组 {g}: 非参考组 P值='-'（参考组检测劫持源，参考组判定只认 方向=reference 行）"))
            if mcol is not None and mcol < len(r):
                mv = str(r[mcol] or "").strip()
                if PLIKE.match(mv):
                    issues.append((rel, s, f"组 {g}: Mean±SD 列含 P 标签串 {mv!r}（0/1-based 列错位残留，需从快照恢复）"))
            if acol is not None and acol < len(r):
                av = str(r[acol] or "").strip().replace(" ", "")
                if av not in LEGAL_ANN:
                    issues.append((rel, s, f"组 {g}: Prism 标注列非法 {av!r}"))
    wb.close()


def main():
    ap = argparse.ArgumentParser(description="P 标签裁定预检 + 同源核查（v11.19）")
    ap.add_argument("root", help="报告根目录（Output）")
    args = ap.parse_args()

    xlsx_files = []
    for dp, dn, fn in os.walk(args.root):
        for f in fn:
            if f.lower().endswith(".xlsx") and not f.startswith("~$") and "audit_findings" not in f.lower():
                xlsx_files.append(os.path.join(dp, f))

    rawish, p_issues = [], []
    for fp in sorted(xlsx_files):
        rel = os.path.relpath(fp, args.root)
        try:
            wb = openpyxl.load_workbook(fp, read_only=True, data_only=True)
        except Exception as e:
            p_issues.append((rel, "??", f"无法解析: {e}"))
            continue
        sheets = wb.sheetnames
        has_raw = any("Raw" in s and "values" in s for s in sheets)
        if not has_raw:
            rawish_sheets = [s for s in sheets if any(k in s for k in RAWISH_KW)]
            if rawish_sheets:
                rawish.append((rel, rawish_sheets))
        scan_p_labels(fp, rel, sheets, p_issues)
        wb.close()

    print("=== [1] 原始层全量覆盖预检（非标准 Raw values 层，需人工补裁的指标）===")
    if rawish:
        for rel, ss in rawish:
            print(f"  {rel}\n      原始层: {ss}")
    else:
        print("  （无）")

    print("=== [2][3] P 标签位点核查 + 列错位残留 ===")
    if p_issues:
        for rel, sheet, msg in p_issues:
            print(f"  [异常] {rel} · {sheet}: {msg}")
    else:
        print("  0 异常")

    print("=" * 60)
    print(f"rawish 文件数: {len(rawish)}；P 标签异常数: {len(p_issues)}")
    print("RESULT: " + ("PASS" if not p_issues else "NEEDS-ATTENTION"))
    sys.exit(0 if not p_issues else 1)


if __name__ == "__main__":
    main()

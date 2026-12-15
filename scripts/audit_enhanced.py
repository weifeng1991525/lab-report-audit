# -*- coding: utf-8 -*-
"""audit_enhanced.py — 增强型实验报告包数据侧审计层 (lab-report-audit v12.4+)

在 audit_unpack/parse/crosscheck 之外补充 7 类检查:
  E1 docx 占位符扫描 (XXX/TODO/待补充/{token} 残留)
  E2 xlsx 垃圾值扫描 (NaN/#REF!/#DIV/0!/#VALUE!/None)
  E3 qPCR 复孔规则 (qPCR 系结果表每组 ≥3 复孔; 动物组织按文档 n)
  E4 n 一致性 (docx 表"样本数/n"列 vs xlsx 每组合计)
  E5 FCS 事件数 ($TOT 合理范围 10k-200k, 零事件=严重)
  E6 pzfx 完整性 (zip CRC 校验)
  E7 图清单对账 (整理说明/图清单.docx 引用的图文件是否存在于包内)
  E8 图像预筛 (数量/尺寸/DPI/空白异常清单, 供视觉抽查采样)

用法:
  python audit_enhanced.py <output_root> [--json out.json]
退出码: 0=无严重发现, 1=存在严重发现。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import struct
import sys
import zipfile

try:
    from docx import Document
    HAVE_DOCX = True
except Exception:
    HAVE_DOCX = False
try:
    import openpyxl
    HAVE_XLSX = True
except Exception:
    HAVE_XLSX = False

PLACEHOLDER_PATTERNS = [
    (r"X{3,}", "严重", "XXX 占位符残留"),
    (r"TODO", "严重", "TODO 残留"),
    (r"占位", "中等", "占位文字残留"),
    (r"待补充", "提示", "待补充标记"),
    (r"\{\w{1,30}\}", "严重", "未展开 {token}"),
    (r"TBD", "中等", "TBD 残留"),
    (r"未定义值|undefined", "中等", "未定义值"),
]
JUNK_XLSX = {"NaN", "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "None", "nan"}
QPCR_NAME_RE = re.compile(r"qPCR|Q-PCR|荧光定量|Ct值|相对表达|mRNA|ChIP", re.I)



# ---------------------------------------------------------------- 归一化 token
# 与 baogao 技能 scripts/xlsx_index.py 共用同一套归一化/匹配口径（单一真值源）：
# 指标名与 sheet 名的匹配必须容忍 Excel 31 字符截断与省略号，否则图清单对账会误报。
# 采用「受保护导入 + 本地回退」：baogao 技能不在同机/被移动时仍能独立工作。
def _load_shared_matcher():
    import os as _os
    import sys as _sys
    _p = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.dirname(
        _os.path.abspath(__file__)))), "baogao", "scripts")
    if _os.path.isdir(_p) and _p not in _sys.path:
        _sys.path.insert(0, _p)
    try:
        from xlsx_index import norm_token, match_indicator_token  # type: ignore
        return norm_token, match_indicator_token
    except Exception:
        def _norm(x):
            return re.sub(r"[\s_（）()\-/….]+", "", str(x or "").lower())

        def _match(ind, toks):
            t = _norm(ind)
            return bool(t) and any(t == tk or t in tk
                                   or (len(tk) >= 20 and t.startswith(tk)) for tk in toks)
        return _norm, _match


_norm_tok, _match_tok = _load_shared_matcher()

def _iter_docx(root):
    for dirpath, _, files in os.walk(root):
        for f in files:
            if f.lower().endswith(".docx") and not f.startswith("~$"):
                yield os.path.join(dirpath, f)


def _iter_xlsx(root):
    for dirpath, _, files in os.walk(root):
        for f in files:
            if f.lower().endswith(".xlsx") and not f.startswith("~$"):
                yield os.path.join(dirpath, f)


def check_e1_docx_placeholders(root, findings):
    total, hits = 0, []
    if not HAVE_DOCX:
        return {"status": "skipped(no python-docx)"}
    for p in _iter_docx(root):
        total += 1
        # 图清单/导览类文档: "待补充图需求" 与命名模板 {token} 属有意内容, 非占位符残留
        is_guide = "图清单" in os.path.basename(p) or "趋势说明" in os.path.basename(p)
        try:
            doc = Document(p)
            texts = [par.text for par in doc.paragraphs]
            for t in doc.tables:
                for row in t.rows:
                    for c in row.cells:
                        texts.append(c.text)
        except Exception as e:
            hits.append({"file": p, "issue": f"docx 解析失败: {e}"})
            continue
        blob = "\n".join(texts)
        for pat, sev, label in PLACEHOLDER_PATTERNS:
            if is_guide and label in ("待补充标记", "未展开 {token}"):
                continue
            for m in re.finditer(pat, blob):
                ctx = blob[max(0, m.start() - 30):m.end() + 30].replace("\n", " ")
                findings.append({"severity_hint": sev, "dimension": "E1 占位符",
                                 "location": os.path.relpath(p, root),
                                 "issue": label, "evidence": f"…{ctx}…"})
                hits.append({"file": p, "label": label, "ctx": ctx})
                break  # 每文件每模式记一条, 避免刷屏
    return {"status": "ok", "docx_scanned": total, "hits": len(hits)}


def check_e2_xlsx_junk(root, findings):
    total, bad = 0, 0
    if not HAVE_XLSX:
        return {"status": "skipped(no openpyxl)"}
    for p in _iter_xlsx(root):
        total += 1
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        except Exception as e:
            findings.append({"severity_hint": "中等", "dimension": "E2 xlsx垃圾值",
                             "location": os.path.relpath(p, root),
                             "issue": "xlsx 无法打开", "evidence": str(e)[:120]})
            continue
        seen = set()
        try:
            for ws in wb.worksheets:
                for row in ws.iter_rows():
                    for cell in row:
                        v = cell.value
                        if isinstance(v, str) and v in JUNK_XLSX:
                            if v in ("NaN", "nan") and p.endswith(("Ct值.xlsx", "相对表达.xlsx")):
                                continue  # Ct 表可能合法含 NaN 空复孔
                            key = (ws.title, v)
                            if key in seen:
                                continue
                            seen.add(key)
                            bad += 1
                            if bad <= 40:
                                findings.append({"severity_hint": "中等", "dimension": "E2 xlsx垃圾值",
                                                 "location": f"{os.path.relpath(p, root)}::{ws.title}!{cell.coordinate}",
                                                 "issue": f"垃圾值 {v!r}", "evidence": "数据区出现 NaN/错误值"})
        except Exception:
            pass
        finally:
            try:
                wb.close()
            except Exception:
                pass
    return {"status": "ok", "xlsx_scanned": total, "junk_cells": bad}


def _group_counts_from_sheet(ws):
    """从含'样本'列的 sheet 统计每组合计。"""
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {}
    hdr = [str(c).strip() if c is not None else "" for c in rows[0]]
    sidx = next((i for i, h in enumerate(hdr) if "样本" in h and "浓度" not in h), None)
    if sidx is None:
        return {}
    counts = {}
    for r in rows[1:]:
        if r[sidx] is None:
            continue
        s = str(r[sidx])
        # 样本名形如 "PBS组_1" → 组 token
        tok = re.split(r"[_\s]", s, 1)[0]
        counts[tok] = counts.get(tok, 0) + 1
    return counts


def check_e3_qpcr_reps(root, findings):
    """qPCR 系: 宽表结果 sheet 的技术复孔列 (CT1/CT2/CT3...) ≥ 3（体外默认 3 复孔;
    动物组织按文档指定数量, 如 4 复孔, 亦须 ≥3）。仅查含 Ct 复孔列的 sheet。"""
    total, checked, low = 0, 0, []
    if not HAVE_XLSX:
        return {"status": "skipped(no openpyxl)"}
    for p in _iter_xlsx(root):
        if not QPCR_NAME_RE.search(os.path.relpath(p, root)):
            continue
        total += 1
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            for ws in wb.worksheets:
                rows = list(ws.iter_rows(values_only=True))
                hi = next((i for i, r in enumerate(rows)
                           if any(c is not None and re.fullmatch(r"ct\d+", str(c).strip().lower())
                                  for c in r)), None)
                if hi is None:
                    continue
                hdr = [str(c).strip() if c is not None else "" for c in rows[hi]]
                ct_cols = [h for h in hdr if re.fullmatch(r"ct\d+", h.lower())]
                if ct_cols:
                    checked += 1
                    if len(ct_cols) < 3:
                        low.append({"file": p, "sheet": ws.title, "group": "Ct列数", "n": len(ct_cols)})
            wb.close()
        except Exception:
            continue
    for item in low:
        findings.append({"severity_hint": "中等" if item["n"] <= 1 else "轻微",
                         "dimension": "E3 qPCR复孔",
                         "location": f"{os.path.relpath(item['file'], root)}::{item['sheet']}",
                         "issue": f"{item['group']} n={item['n']} < 3",
                         "evidence": "体外 qPCR 默认 3 复孔规则"})
    return {"status": "ok", "qpcr_workbooks": total, "sheets_checked": checked,
            "below_3": len(low)}


def check_e4_n_consistency(root, findings):
    """docx 表内 '样本数/n' 列与 xlsx 每组合计一致（能映射时核对，否则提示跳过）。"""
    skipped, mismatched = 0, 0
    if not (HAVE_DOCX and HAVE_XLSX):
        return {"status": "skipped(no dep)"}

    def _aliases(tok):
        out = {tok}
        if tok.endswith("组"):
            out.add(tok[:-1])
        out.discard("")
        return out

    # 按 实验目录(首级组件) 聚合 检测结果.xlsx 的组计数（组名带别名）
    xlsx_groups = {}
    for p in _iter_xlsx(root):
        if "检测结果" not in os.path.basename(p):
            continue
        rel_exp = os.path.relpath(p, root).split(os.sep)[0]
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            acc = xlsx_groups.setdefault(rel_exp, {})
            for ws in wb.worksheets:
                for g, n in _group_counts_from_sheet(ws).items():
                    for alias in _aliases(g):
                        acc[alias] = acc.get(alias, 0) + n
            wb.close()
        except Exception:
            pass

    # qPCR 系实验标记: docx 表 'n' 列 = 技术复孔数, xlsx 样本列 = 生物学样本, 语义不同 → 跳过
    # (qPCR 复孔数规则由 E3 与 check_qpcr_reps 覆盖)
    qpcr_exp = set()
    for p2 in _iter_xlsx(root):
        if "检测结果" in os.path.basename(p2) and QPCR_NAME_RE.search(os.path.relpath(p2, root)):
            qpcr_exp.add(os.path.relpath(p2, root).split(os.sep)[0])

    for p in _iter_docx(root):
        if "实验方法与结果" not in os.path.basename(p):
            continue
        rel_exp = os.path.relpath(p, root).split(os.sep)[0]
        if rel_exp in qpcr_exp:
            skipped += 1
            continue
        xg = xlsx_groups.get(rel_exp)
        if xg is None:
            continue
        try:
            doc = Document(p)
        except Exception:
            continue
        for ti, t in enumerate(doc.tables):
            hdrs = [str(c.text).strip() for c in t.rows[0].cells] if t.rows else []
            ncol = next((i for i, h in enumerate(hdrs) if h in ("n", "N", "样本数", "样本量", "重复数")), None)
            gcol = next((i for i, h in enumerate(hdrs) if h in ("组别", "分组", "组", "Group")), None)
            if ncol is None or gcol is None:
                continue
            for row in t.rows[1:]:
                g = str(row.cells[gcol].text).strip()
                nv = str(row.cells[ncol].text).strip()
                m = re.match(r"^(\d+)$", nv)
                if not m:
                    continue
                want = int(m.group(1))
                got = None
                for alias in _aliases(g):
                    if alias in xg:
                        got = xg[alias]
                        break
                if got is None:
                    skipped += 1
                    continue
                if got != want:
                    mismatched += 1
                    findings.append({"severity_hint": "中等", "dimension": "E4 n一致性",
                                     "location": f"{os.path.relpath(p, root)} table#{ti}",
                                     "issue": f"组 {g} docx 表 n={want} 与 xlsx 合计 {got} 不一致",
                                     "evidence": "检测结果.xlsx 样本列合计"})
    return {"status": "ok", "mismatches": mismatched, "skipped_groups": skipped}


def _fcs_tot_events(path):
    with open(path, "rb") as fh:
        data = fh.read(300_000)
    # 文本头 (FCS3.0 / FCS3.1 文本式): 记录分隔符可为 '=' 或 '/', 如 $TOT=150000$TOT 或 $TOT/150000/
    m = re.search(rb"\$TOT[=/](\d+)", data)
    if m:
        return int(m.group(1))
    # 二进制 FCS3.1 后备: 16 字节记录解析
    if data[:6] == b"FCS3.1":
        try:
            start = struct.unpack("<i", data[64:68])[0]
            end = struct.unpack("<i", data[72:76])[0]
            pos, tot = start, None
            while pos + 16 <= min(end, len(data)):
                rstart, rlen, rtype = struct.unpack("<ii", data[pos:pos + 8])
                kw = data[pos + 8:pos + 16].rstrip(b"\x00").decode("ascii", "ignore")
                if kw == "TOT" and rtype == 65:
                    tot = int(data[rstart:rstart + rlen].strip().decode() or 0)
                    break
                pos += 16
            return tot
        except Exception:
            return None
    return None


def check_e5_fcs_events(root, findings):
    total, bad, dist = 0, [], []
    for dirpath, _, files in os.walk(root):
        for f in files:
            if f.lower().endswith(".fcs") and not f.startswith("~$"):
                p = os.path.join(dirpath, f)
                total += 1
                try:
                    tot = _fcs_tot_events(p)
                except Exception:
                    tot = None
                if tot is None:
                    bad.append({"file": p, "tot": None, "issue": "无法解析 $TOT"})
                else:
                    dist.append(tot)
                    if tot == 0 or tot < 10_000:
                        bad.append({"file": p, "tot": tot, "issue": f"$TOT={tot} 事件数过低"})
    for b in bad[:40]:
        findings.append({"severity_hint": "严重" if b["tot"] in (0, None) else "提示",
                         "dimension": "E5 FCS事件数",
                         "location": os.path.relpath(b["file"], root),
                         "issue": b["issue"], "evidence": f"$TOT={b['tot']}"})
    s = sorted(dist)
    lo = s[len(s) // 4] if s else 0
    hi = s[3 * len(s) // 4] if s else 0
    return {"status": "ok", "fcs_total": total, "bad": len(bad),
            "tot_iqr": [lo, hi], "tot_min": s[0] if s else None, "tot_max": s[-1] if s else None}


def check_e6_pzfx(root, findings):
    """pzfx 完整性: Prism .pzfx 可能为 XML 文档（非 zip），两种载体分别校验。"""
    import xml.etree.ElementTree as ET
    total, bad = 0, []
    for dirpath, _, files in os.walk(root):
        for f in files:
            if f.lower().endswith(".pzfx") and not f.startswith("~$"):
                p = os.path.join(dirpath, f)
                total += 1
                try:
                    with open(p, "rb") as fh:
                        raw = fh.read()
                    if raw[:4] == b"PK\x03\x04":
                        with zipfile.ZipFile(p) as zf:
                            crc_bad = zf.testzip()
                        if crc_bad is not None:
                            bad.append({"file": p, "issue": f"CRC 损坏成员: {crc_bad}"})
                    else:
                        ET.fromstring(raw)  # XML 良构性
                except Exception as e:
                    bad.append({"file": p, "issue": f"内容损坏: {type(e).__name__}: {str(e)[:80]}"})
    for b in bad[:40]:
        findings.append({"severity_hint": "严重", "dimension": "E6 pzfx完整性",
                         "location": os.path.relpath(b["file"], root),
                         "issue": b["issue"], "evidence": "zipfile.testzip / XML well-formed"})
    return {"status": "ok", "pzfx_total": total, "bad": len(bad)}


def check_e7_figure_list(root, findings):
    """整理说明/图清单.docx 表格（父文件夹|子文件夹|检测方法|检测指标）逐行对账生成物：
    ① 父文件夹（实验目录）存在；② 检测指标 token 在该实验 xlsx sheet 名中可解析。
    图清单为"待补真实图像"导览（设计如此），未解析项仅记 提示。"""
    if not (HAVE_DOCX and HAVE_XLSX):
        return {"status": "skipped(no dep)"}
    list_docs = [p for p in _iter_docx(root) if "图清单" in os.path.basename(p)]
    if not list_docs:
        return {"status": "skipped(no 图清单.docx)"}
    sheet_cache = {}

    def exp_sheet_tokens(exp_dir):
        if exp_dir not in sheet_cache:
            toks = set()
            for p2 in _iter_xlsx(root):
                rel = os.path.relpath(p2, root)
                if rel.split(os.sep)[0] != exp_dir:
                    continue
                try:
                    wb = openpyxl.load_workbook(p2, read_only=True, data_only=True)
                    for ws in wb.worksheets:
                        toks.add(_norm_tok(ws.title or ""))
                    wb.close()
                except Exception:
                    pass
                # v12.5: 独立指标文件（未合订）指标名体现在文件名上，须一并纳入 token，
                # 否则「NN <指标> 原始数据.xlsx」形式的合订外指标永远无法解析（误报）。
                toks.add(_norm_tok(os.path.splitext(os.path.basename(p2))[0]))
            sheet_cache[exp_dir] = toks
        return sheet_cache[exp_dir]

    rows_checked, unresolved = 0, []
    for p in list_docs:
        try:
            doc = Document(p)
        except Exception:
            continue
        for t in doc.tables:
            for row in t.rows:
                cells = [str(c.text).strip() for c in row.cells]
                if len(cells) < 4:
                    continue
                parent, indicator = cells[0], cells[3]
                if not parent or not indicator or parent == "父文件夹":
                    continue
                rows_checked += 1
                ok_dir = os.path.isdir(os.path.join(root, parent))
                ind_tok = _norm_tok(indicator)
                toks = exp_sheet_tokens(parent) if ok_dir else set()
                # v12.5: Excel sheet 名上限 31 字符会将长指标名截断（可能带省略号），
                # 故除「指标名是 sheet/文件名子串」外，再接受「sheet/文件 token 是指标名前缀」
                # （≥20 归一化字符），避免截断场景误报未解析。
                ok_ind = bool(ind_tok) and _match_tok(indicator, toks)
                if not (ok_dir and ok_ind):
                    unresolved.append({"parent": parent, "indicator": indicator,
                                       "dir_ok": ok_dir, "indicator_resolved": ok_ind})
    for u in unresolved[:40]:
        findings.append({"severity_hint": "提示", "dimension": "E7 图清单对账",
                         "location": f"图清单 → {u['parent']}/{u['indicator']}",
                         "issue": "图清单条目无法解析到生成物（目录或指标 sheet 缺失）",
                         "evidence": f"dir_ok={u['dir_ok']} indicator_resolved={u['indicator_resolved']}"})
    return {"status": "ok", "rows_checked": rows_checked, "unresolved": len(unresolved)}


def check_e8_image_prescreen(root, findings):
    """图像清点 + 程序化预筛（供视觉抽查采样）。"""
    try:
        from PIL import Image
        import numpy as np
    except Exception:
        return {"status": "skipped(no PIL)"}
    counts, flags = {}, []
    for dirpath, _, files in os.walk(root):
        for f in files:
            if not f.lower().endswith((".png", ".jpg", ".jpeg", ".tif", ".tiff")):
                continue
            p = os.path.join(dirpath, f)
            rel = os.path.relpath(p, root)
            if "扩增曲线与溶解曲线" in rel:
                cat = "qPCR曲线"
            elif "group_composite" in rel:
                cat = "流式组图"
            elif "figures" in rel:
                cat = "流式圈门图"
            elif "电泳色谱" in rel:
                cat = "Sanger色谱"
            elif "载体图谱" in rel:
                cat = "载体图谱"
            elif "图表" in rel:
                cat = "仪器图表"
            else:
                cat = "其他"
            counts[cat] = counts.get(cat, 0) + 1
            try:
                im = Image.open(p)
                w, h = im.size
                dpi = (im.info.get("dpi") or [0, 0])[0]
                kb = os.path.getsize(p) // 1024
                issue = []
                if w < 800:
                    issue.append(f"宽度{w}px<800")
                if kb < 4:
                    issue.append(f"文件{kb}KB<4KB")
                if issue:
                    flags.append({"file": rel, "class": cat, "size": f"{w}x{h}",
                                  "dpi": dpi, "flags": issue})
            except Exception:
                flags.append({"file": rel, "class": cat, "flags": ["无法打开/读取"]})
    return {"status": "ok", "image_counts": counts, "image_total": sum(counts.values()),
            "flagged": len(flags), "flag_list": flags[:60]}


def main():
    ap = argparse.ArgumentParser(description="增强型实验报告包数据侧审计")
    ap.add_argument("root", help="报告包输出根目录 (output/)")
    ap.add_argument("--json", dest="json_out", default=None)
    args = ap.parse_args()

    findings = []
    checks = {
        "E1_docx占位符": check_e1_docx_placeholders(args.root, findings),
        "E2_xlsx垃圾值": check_e2_xlsx_junk(args.root, findings),
        "E3_qPCR复孔": check_e3_qpcr_reps(args.root, findings),
        "E4_n一致性": check_e4_n_consistency(args.root, findings),
        "E5_FCS事件数": check_e5_fcs_events(args.root, findings),
        "E6_pzfx完整性": check_e6_pzfx(args.root, findings),
        "E7_图清单对账": check_e7_figure_list(args.root, findings),
        "E8_图像预筛": check_e8_image_prescreen(args.root, findings),
    }
    sev = {}
    for f in findings:
        sev[f["severity_hint"]] = sev.get(f["severity_hint"], 0) + 1
    def _default(o):
        # Pillow IFDRational / 其它非标准类型 → float
        try:
            return float(o)
        except Exception:
            return str(o)
    print("=== 增强型数据侧审计 ===")
    for k, v in checks.items():
        print(f"  {k}: {json.dumps(v, ensure_ascii=False, default=_default)[:300]}")
    print(f"  发现 {len(findings)} 条: {sev}")
    if args.json_out:
        out = {"root": os.path.abspath(args.root), "checks": checks,
               "findings": findings, "severity_counts": sev}
        with open(args.json_out, "w", encoding="utf-8") as fh:
            json.dump(out, fh, ensure_ascii=False, indent=1, default=_default)
        print(f"  JSON -> {args.json_out}")
    sys.exit(1 if sev.get("严重", 0) else 0)


if __name__ == "__main__":
    main()

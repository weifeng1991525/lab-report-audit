#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_crosscheck.py — 实验报告审核技能：交叉核对引擎

功能：在 audit_parse.py 输出的结构化 JSON 上执行可自动化的核对，产出"候选问题"列表，
供 agent 进一步语义判断与分级。

自动核对项：
1. 命名一致性：跨文件提取基因/蛋白/分组名，比对不一致
2. 数据-文字矛盾：报告结论性关键词（"未检测到""显著增加""无表达"）与对应 Excel 数值方向核对
3. 衍生指标计算复核：
   - WB 灰度比值（目的/内参）、均值、SD、倍数变化
   - qPCR ΔCT/ΔΔCT/RQ（2^-ΔΔCT）复核
   - 多聚体 P/M = Σ(多聚体组分)/Σ(单体组分) 复核
4. 汇总块标注与数值匹配：检查表头标注（如"多比单"）与所列数值是否匹配
5. 重复数识别：从 Excel 行结构识别技术重复/生物学重复数
6. 统计学缺项：报告出现"显著"但无 p 值/检验方法关键词
7. 单位可疑：正文出现 mL/g 等大单位用于微量场景（如裂解液 400mL）
8. 术语可疑：正文/表格出现常见错误术语（单倍体/多倍体、Maker、cooktail）
9. 文件命名可疑：错别字文件名、~$ 临时文件、版本号混乱
10. 方法模板污染（v11.9）：WB灰度归一化语句出现在非WB族文档；实验条件术语
    （OGD/R、MCAO等）出现在未定义对应分组的文档中（上下文感知，先收集全包分组名再判断）
11. 生存分析统计方法（v11.9）：生存数据用ANOVA描述且无Log-rank → 中等；KM曲线无Log-rank → 轻微
12. 标准曲线R²合理性（v11.9）：R²>0.9999 过度理想化（轻微）；R²<0.95 拟合不足（中等）
13. 合并xlsx完整性（v11.15）：综合原始数据.xlsx 仪器层 sheet 存在性（WB 灰度值/标准化、ChIP Ct值含GAPDH/IgG对照列、Co-IP 条带灰度）+ 主报告结果表 P 标签与 xlsx 统计块 P 值同源校验（数据-文字矛盾）；v11.18：同源匹配改归一化前缀（_tok_match，去尾括号从句，替代 _atok8 相等，处理 31 字符截断与括号变体）；omnibus ANOVA P 与成对 P 标签的显著档位互比废除（误报源），仅保留 成对显著×omnibus-ns→严重 与 全组ns×omnibus显著→中等
14. qRT-PCR 复孔数（v11.16）：qPCR 系（mRNA/相对表达/Ct/qPCR/%Input/ChIP）结果表 n 列与
    合并矩阵复孔行数应 ≥3（默认每组 3 复孔）；<3 且文档无临床/动物样本标记 → 轻微/中等
15. mzML 结构（v11.17）：legacy 1.x（run/scanList/chromatogramList）不被新版 pwiz 系软件打开 → 中等；
    3.x 文件复核 spectrumList count 与 indexList/indexListOffset 偏移指向
16. 结果生物学逻辑合理性（v12.5，维度 P）：P1 内参行 ΔΔCT 自校准 ≈0（>0.5 → 中等候选）；
    P2 相对表达表 OE/KD/对照组同存时方向一致性（双侧反向 → 严重候选；单侧 → 中等候选；
    对照基线偏离 1 跳过）；P3 归一化/标准化 sheet 数值 >50% 越界 [0.1,10] → 中等候选。
    全部为候选发现，agent 按 references/biological_plausibility_checklist.md §〇 三原则复核定级

用法：
    python audit_crosscheck.py <parse.json> [--json <输出json路径>]

输出：候选问题列表，每条含 dimension/severity_hint/location/issue/evidence/suggestion
agent 据此做最终分级与解读。
"""
import argparse
import json
import os
import re
import statistics
import sys
from typing import Any


# ---------- 工具函数 ----------

def _basename(p: str) -> str:
    return os.path.basename(p)


def _relpath(p: str, root: str) -> str:
    try:
        return os.path.relpath(p, root)
    except Exception:
        return p


def _to_float(v: Any):
    if v is None or v == "":
        return None
    try:
        return float(v)
    except Exception:
        return None


# ---------- 1. 命名一致性 ----------

# 常见基因/蛋白名模式（大写字母+数字，长度>=3）
GENE_PATTERN = re.compile(r"\b([A-Z][A-Z0-9]{1,9}(?:[A-Z0-9-]*[A-Z0-9])?)\b")
# 分组名模式（v11.10R1：OE/KD/KO/sh/si 组合标签必须带显式分隔符，避免把 KDE/shRNA/shR 等
# 技术缩写/方法词误识别为分组；NC/Control/Mock/Vector 等完整标签允许独立出现）
GROUP_PATTERN = re.compile(r"\b(?:NC|Control|Mock|Vector|OE|KD|KO|sh|si)\b|\b(?:OE|KD|KO|sh|si)[-_][A-Za-z0-9]+\b")

# 已知易混淆基因对（用于提示，不自动判定）
CONFUSABLE_GENES = {
    "RBM8A", "RBM38", "RBM8", "RBM39", "RBM14",
    "HIF1A", "HDAC9", "HIF1", "HDAC1",
}


def extract_names_from_text(text: str) -> dict:
    """从文本提取基因名与分组名"""
    genes = set()
    groups = set()
    if not text:
        return {"genes": genes, "groups": groups}
    for m in GENE_PATTERN.finditer(text):
        g = m.group(1)
        if len(g) >= 3:
            genes.add(g)
    for m in GROUP_PATTERN.finditer(text):
        groups.add(m.group(0).replace("_", "-"))
    return {"genes": genes, "groups": groups}


def check_naming_consistency(parse_data: dict) -> list:
    """跨文件命名一致性核对"""
    findings = []
    root = parse_data["root"]
    # 收集每个 docx 的基因/分组名
    per_file = {}
    for d in parse_data["docx"]:
        text = " ".join(p["text"] for p in d["paragraphs"])
        for tb in d["tables"]:
            for row in tb["data"]:
                text += " " + " ".join(row)
        names = extract_names_from_text(text)
        per_file[_relpath(d["file"], root)] = names
    # 收集 Excel sheet 名与文件名中的基因/分组
    for s in parse_data["spreadsheets"]:
        text = " ".join(sh["name"] for sh in s["sheets"])
        text += " " + _basename(s["file"])
        names = extract_names_from_text(text)
        per_file[_relpath(s["file"], root)] = names
    # 收集图像文件名中的基因/分组
    for im in parse_data["images"]:
        text = _basename(im["file"])
        names = extract_names_from_text(text)
        per_file[_relpath(im["file"], root)] = names

    # 汇总所有出现的基因/分组
    all_genes = set()
    all_groups = set()
    for n in per_file.values():
        all_genes |= n["genes"]
        all_groups |= n["groups"]

    # 检测易混淆基因对同时出现
    confusable_pairs = [("RBM8A", "RBM38"), ("RBM8", "RBM38"), ("HIF1A", "HDAC9")]
    for a, b in confusable_pairs:
        if a in all_genes and b in all_genes:
            # 找出各自出现在哪些文件
            a_files = [f for f, n in per_file.items() if a in n["genes"]]
            b_files = [f for f, n in per_file.items() if b in n["genes"]]
            findings.append({
                "dimension": "A_命名一致性",
                "severity_hint": "严重",
                "location": f"{a} 见于 {a_files[:3]}; {b} 见于 {b_files[:3]}",
                "issue": f"同时出现易混淆基因名 {a} 与 {b}，疑似模板复用未更新",
                "evidence": f"全报告基因集合：{sorted(all_genes)}",
                "suggestion": f"核实目标基因究竟是 {a} 还是 {b}，统一全文/图表/文件名",
            })

    # 分组名不一致（如 OE-RBM8A vs OE-RBM38）
    group_root = {}
    for g in all_groups:
        # 完整标签（NC/Control/Mock/Vector 等）或 带显式分隔符的组合标签（OE-GeneA 等）
        m = re.fullmatch(r"(NC|OE|KD|KO|sh|si|Control|Mock|Vector)", g, re.I)
        m2 = re.fullmatch(r"(OE|KD|KO|sh|si)[-_](.+)", g, re.I)
        if m:
            tag = m.group(1).upper()
            group_root.setdefault(tag, set()).add("")
        elif m2:
            tag = m2.group(1).upper()
            target = m2.group(2)
            group_root.setdefault(tag, set()).add(target)
    # v11.15: 药理学干预/拯救设计 — 分组面板含药物/拯救 token（Fer-1/RSL3/Z-VAD/rescue 等）时，
    # "KO-*" 后接不同后缀（药名/拯救构建体）属预期设计，不适用"同标签不同靶基因"判定；
    # 无药理学语境的包保持原判定（如 OE-RBM8A vs OE-RBM38 类模板复用错误仍可捕获）
    # 语境判定扫描文件原文（比分组名提取可靠：分组提取器通常不产出完整药名分组）
    _pharma_tokens = ("fer-1", "ferrostatin", "rsl3", "z-vad", "vad-fmk", "3-aa", "dapt",
                      "sulfasalazine", "ns398", "bp-2", "ro-31", "wortmannin", "ly294002",
                      "rescue", "vehicle", "sham")
    _pharma_ctx = False
    for d in parse_data["docx"]:
        _t = " ".join(p.get("text") or "" for p in d["paragraphs"]).lower()
        for tb in d["tables"]:
            for row in tb["data"]:
                _t += " " + " ".join(str(c) for c in row if c is not None)
        if any(tok in _t for tok in _pharma_tokens):
            _pharma_ctx = True
            break
    for tag, targets in group_root.items():
        # 过滤空 target（NC/Control 无 target）；v11.15: 纯数字 target（KO-1/KO-2 样本复孔编号）
        # 不是靶基因，同样排除
        real = {t for t in targets if t and not t.strip().isdigit()}
        if len(real) > 1 and not _pharma_ctx:
            findings.append({
                "dimension": "A_命名一致性",
                "severity_hint": "严重",
                "location": f"分组 {tag}-*",
                "issue": f"同一分组标签 {tag} 对应不同靶基因：{sorted(real)}",
                "evidence": f"全部分组名：{sorted(all_groups)}",
                "suggestion": "统一过表达/敲低靶基因命名",
            })

    return findings


# ---------- 2. 数据-文字矛盾 ----------

NEGATIVE_KEYWORDS = ["未检测到", "无表达", "未检出", "检测不到", "no expression", "not detected", "undetected"]
POSITIVE_KEYWORDS = ["显著增加", "显著升高", "显著上调", "显著降低", "显著下调", "显著减少",
                     "significantly increased", "significantly decreased"]

# 交付清单/文件索引类 xlsx 不是检测原始数据：其「大小/SHA-256」列常含 >1000 的数值，
# 若参与「报告称未检出 vs 数据有信号」比对会产生固定假阳性（交付包根目录必中）。
# 按文件名关键词排除。
NON_DATA_XLSX_PATTERNS = ['交付文件清单', '文件清单', '清单', '文件索引', '目录索引',
                          'manifest', 'filelist', 'file_list', 'index', 'inventory',
                          'SHA', 'sha256', 'checksum']


def _is_non_data_xlsx(path: str) -> bool:
    """判断该 xlsx 是否为交付清单/索引类（非检测原始数据）。"""
    name = os.path.basename(path)
    low = name.lower()
    for pat in NON_DATA_XLSX_PATTERNS:
        if pat in name or pat.lower() in low:
            return True
    return False


def check_text_data_contradiction(parse_data: dict) -> list:
    """报告文字与数据方向矛盾核对（启发式）"""
    findings = []
    root = parse_data["root"]
    for d in parse_data["docx"]:
        rel = _relpath(d["file"], root)
        full_text = " ".join(p["text"] for p in d["paragraphs"])
        # 找"未检测到"类陈述
        for kw in NEGATIVE_KEYWORDS:
            if kw in full_text:
                # 检查同目录或相关 Excel 是否有非零信号
                # 启发式：找同目录下的 xlsx，检查数值列是否有显著非零值
                d_dir = os.path.dirname(d["file"])
                has_signal = False
                signal_file = None
                for s in parse_data["spreadsheets"]:
                    if _is_non_data_xlsx(s["file"]):
                        continue
                    if os.path.dirname(s["file"]) == d_dir or d_dir.startswith(os.path.dirname(s["file"])):
                        for sh in s["sheets"]:
                            for row in sh["data"][1:]:  # 跳过表头
                                for v in row:
                                    fv = _to_float(v)
                                    if fv is not None and fv > 1000:  # 显著信号阈值
                                        has_signal = True
                                        signal_file = _relpath(s["file"], root)
                                        break
                                if has_signal:
                                    break
                            if has_signal:
                                break
                    if has_signal:
                        break
                if has_signal:
                    # v12.6: 区分「全称否定」与「泳道/样本局部否定」。
                    # 报告常写「泳道 3–5 未检出条带」而同一 Excel 的泳道 1–2 有 >1000 的
                    # 信号——这属正常结果，不是文字与数据矛盾。仅当否定陈述附近没有
                    # 泳道/样本/行号等限定语时，才按严重提示。
                    scope_kw = ["泳道", "lane", "lane ", "对应", "该组", "组样本",
                                "样本内", "仅", "其中", "NTC", "gDNA", "空白"]
                    scoped = False
                    for para in d["paragraphs"]:
                        ptxt = para.get("text") or ""
                        if kw in ptxt and any(sk in ptxt for sk in scope_kw):
                            scoped = True
                            break
                    findings.append({
                        "dimension": "B_报告文字与原始数据相符性",
                        "severity_hint": "轻微" if scoped else "严重",
                        "location": f"{rel} 含'{kw}'；数据文件 {signal_file} 有显著信号",
                        "issue": (f"报告称'{kw}'，同文件存在非零信号；"
                                  + ("该陈述带泳道/样本限定语，属局部否定，"
                                     "须人工确认否定范围与信号所在行/组是否一致"
                                     if scoped else
                                     "且未见限定语，疑似文字与数据矛盾")),
                        "evidence": (f"关键词'{kw}'出现于报告正文；数据文件 {signal_file} "
                                     f"存在 >1000 的数值；"
                                     + ("否定陈述旁检出范围限定语" if scoped
                                        else "否定陈述旁未见范围限定语")),
                        "suggestion": ("逐行核对否定陈述所指泳道/样本，确认与信号行不冲突"
                                       if scoped else
                                       "核实报告文字是否套用其他项目模板，据实重写结论"),
                    })
                    break  # 每个文件只报一次
    return findings


# ---------- 3. 衍生指标计算复核 ----------

def check_wb_ratio(parse_data: dict) -> list:
    """WB 灰度比值复核：检查 数据分析 xlsx 中 目的/内参 比值、均值、SD 是否与原始数据一致"""
    findings = []
    root = parse_data["root"]
    for s in parse_data["spreadsheets"]:
        if s["type"] != "xlsx":
            continue
        rel = _relpath(s["file"], root)
        # 启发式：数据分析文件通常有多个 sheet，每个 sheet 有 灰度值 + 内参列 + 比值列
        is_analysis = "数据分析" in _basename(s["file"]) or "分析" in _basename(s["file"])
        if not is_analysis:
            continue
        for sh in s["sheets"]:
            data = sh["data"]
            if len(data) < 3 or sh["max_col"] < 5:
                continue
            # v11.15: 仅 WB 灰度类 sheet 参与 目的/内参 比值复核（表头含 灰度/内参/target/reference/内参基因名）。
            # 原 ci==4 位置回退会把 Cox/HR 表、逐患者数值表等误判为 WB 灰度（P值/CI列被当"比值"复核 → 7/7 假阳性）；
            # 位置回退仅在确认为 WB 灰度类 sheet 时保留。
            header = data[0]
            header_texts = [str(h) if h else "" for h in header]
            joined_h = " ".join(header_texts).lower()
            is_wb_sheet = any(k in joined_h for k in ("灰度", "内参", "target", "reference", "gapdh", "gpdh", "actin"))
            has_ratio_kw = ("比值" in joined_h) or ("ratio" in joined_h)
            if not (is_wb_sheet or has_ratio_kw):
                continue
            # 找比值列（表头显式含 比值/ratio；WB 灰度类 sheet 保留第5列位置回退）
            ratio_col = None
            for ci, h in enumerate(header):
                hs = str(h) if h else ""
                if ("比值" in hs) or ("ratio" in hs.lower()) or (ci == 4 and is_wb_sheet):
                    ratio_col = ci
                    break
            if ratio_col is None:
                continue
            # 复核前几行比值 = 目的灰度/内参灰度
            mismatches = 0
            checked = 0
            for row in data[1:8]:
                if len(row) <= max(2, ratio_col):
                    continue
                target = _to_float(row[2]) if len(row) > 2 else None  # 灰度值常在第3列
                ref = _to_float(row[3]) if len(row) > 3 else None     # 内参常在第4列
                ratio = _to_float(row[ratio_col])
                if target and ref and ratio:
                    expected = target / ref
                    if abs(expected - ratio) / max(ratio, 1e-9) > 0.05:
                        mismatches += 1
                    checked += 1
            if checked > 0 and mismatches / checked > 0.5:
                findings.append({
                    "dimension": "G_数据计算与标注",
                    "severity_hint": "中等",
                    "location": f"{rel} Sheet '{sh['name']}'",
                    "issue": f"比值列与 目的/内参 复核不一致比例 {mismatches}/{checked}",
                    "evidence": f"Sheet '{sh['name']}' 比值列 {ratio_col+1}",
                    "suggestion": "核实比值计算公式与列对应关系",
                })
    return findings


def check_qPCR_ddct(parse_data: dict) -> list:
    """qPCR ΔΔCT/RQ 复核：RQ = 2^-ΔΔCT"""
    findings = []
    root = parse_data["root"]
    for s in parse_data["spreadsheets"]:
        if s["type"] != "xlsx":
            continue
        rel = _relpath(s["file"], root)
        for sh in s["sheets"]:
            data = sh["data"]
            if len(data) < 5 or sh["max_col"] < 9:
                continue
            header = data[0]
            # 识别列：CTmean, ΔCT, ΔΔCT, RQ
            # 注意：Δ(U+0394) 大写 Delta，δ(U+03B4) 小写 delta；统一转 NFKC 兼容分解后小写比较
            # 用精确匹配避免子串误匹配（δct 会匹配 δδct）
            ctmean_col = dct_col = ddct_col = rq_col = None
            import unicodedata
            for ci, h in enumerate(header):
                if h is None:
                    continue
                hs = unicodedata.normalize("NFKC", str(h)).lower().strip()
                # CTmean：精确或含 ctmean
                if hs == "ctmean" or "ctmean" in hs or "ct mean" in hs:
                    ctmean_col = ci
                # ΔCT：精确匹配 δct（排除 δδct）
                elif hs == "δct" or hs == "dct" or hs == "δ ct":
                    dct_col = ci
                # ΔΔCT：精确匹配 δδct
                elif hs == "δδct" or hs == "ddct" or hs == "δ δct":
                    ddct_col = ci
                # RQ：含 rq
                elif "rq" in hs:
                    rq_col = ci
            if None in (ctmean_col, dct_col, ddct_col, rq_col):
                # 列识别失败，仍检查多比单标注
                findings.extend(_check_pm_labeling(s, sh, data, rel))
                continue
            mismatches = 0
            checked = 0
            for row in data[1:]:
                if not row or not row[0]:
                    continue
                ctmean = _to_float(row[ctmean_col])
                dct = _to_float(row[dct_col])
                ddct = _to_float(row[ddct_col])
                rq = _to_float(row[rq_col])
                if None in (ddct, rq):
                    continue
                expected_rq = 2 ** (-ddct)
                if abs(expected_rq - rq) / max(rq, 1e-9) > 0.05:
                    mismatches += 1
                checked += 1
            if checked > 0 and mismatches / checked > 0.3:
                findings.append({
                    "dimension": "G_数据计算与标注",
                    "severity_hint": "严重",
                    "location": f"{rel} Sheet '{sh['name']}'",
                    "issue": f"RQ 与 2^-ΔΔCT 复核不一致比例 {mismatches}/{checked}",
                    "evidence": f"列：ΔΔCT={ddct_col+1}, RQ={rq_col+1}",
                    "suggestion": "核实 RQ 计算公式与校准样本选择",
                })
            elif checked > 0:
                # RQ 计算正确，进一步检查 P/M 汇总块标注
                findings.extend(_check_pm_labeling(s, sh, data, rel))
            else:
                # 无可复核行，仍检查标注
                findings.extend(_check_pm_labeling(s, sh, data, rel))
    return findings


def _check_pm_labeling(s, sh, data, rel) -> list:
    """检查多聚体 P/M 汇总块标注"""
    findings = []
    # 启发式：表头或附近单元格含"多比单""P/M""多/单"但所列数值是各组分 RQ 而非比值
    text_all = " ".join(str(c) for row in data for c in row if c)
    if "多比单" in text_all or "多/单" in text_all or "P/M" in text_all:
        # 检查是否有"单聚体""多聚体"分组标注
        has_fraction_label = "单聚体" in text_all or "多聚体" in text_all or "单体" in text_all
        if has_fraction_label:
            findings.append({
                "dimension": "G_数据计算与标注",
                "severity_hint": "严重",
                "location": f"{rel} Sheet '{sh['name']}' 汇总块",
                "issue": "汇总块标注'多比单/多/单'，但同时含各组分标注，所列数值疑为各组分 RQ 而非 P/M 比值",
                "evidence": "汇总块同时出现'多比单'与'1-7单聚体/8-14多聚体'类标注",
                "suggestion": "核实汇总块数值含义：若为各组分 RQ 应改标'各组分 RQ'；另补真实 P/M = Σ(多聚体 RQ)/Σ(单体 RQ)",
            })
    return findings


def check_polysome_pm(parse_data: dict) -> list:
    """260nm 多聚体 P/M 复核"""
    findings = []
    root = parse_data["root"]
    for s in parse_data["spreadsheets"]:
        if s["type"] != "xls":
            continue
        rel = _relpath(s["file"], root)
        for sh in s["sheets"]:
            data = sh["data"]
            if len(data) < 4:
                continue
            text_all = " ".join(str(c) for row in data for c in row if c)
            if "单倍体" in text_all or "多倍体" in text_all:
                findings.append({
                    "dimension": "C_专业术语正确性",
                    "severity_hint": "中等",
                    "location": f"{rel} Sheet '{sh['name']}'",
                    "issue": "使用'单倍体/多倍体'（遗传学染色体倍性术语），应为'单体/多聚体'（核糖体术语）",
                    "evidence": "单元格含'单倍体部分''多倍体部分'",
                    "suggestion": "改为'单体部分（monosome）''多聚体部分（polysome）'",
                })
            # 复核 多/单 = 多聚体面积/单体面积
            # 260nm 吸光度表中，"单倍体部分/多倍体部分"行后紧跟 3 个重复数值（面积），
            # 而组分编号行（1.0,2.0,...）是梯度组分编号，不是面积。需按行结构定位。
            mono_vals = []
            poly_vals = []
            pm_vals = []
            for ri, row in enumerate(data):
                cells = [str(c) if c is not None else "" for c in row]
                rowtext = " ".join(cells)
                # 仅在标注行（含"单倍体部分/单体部分"等）提取其后同一行的数值列
                # 这些标注行通常在第2-4行，数值在右侧列（第10-16列附近）
                if ("单倍体部分" in rowtext or "单体部分" in rowtext) and "组分" not in rowtext:
                    # 取该行右侧数值（跳过前几个标签列）
                    for c in cells:
                        fv = _to_float(c)
                        if fv is not None and 0.5 < fv < 10:  # 面积值范围合理
                            mono_vals.append(fv)
                if ("多倍体部分" in rowtext or "多聚体部分" in rowtext) and "组分" not in rowtext:
                    for c in cells:
                        fv = _to_float(c)
                        if fv is not None and 0.5 < fv < 10:
                            poly_vals.append(fv)
                if ("多/单" in rowtext or "多比单" in rowtext) and "组分" not in rowtext:
                    for c in cells:
                        fv = _to_float(c)
                        if fv is not None and 0.01 < fv < 10:
                            pm_vals.append(fv)
            if mono_vals and poly_vals and len(mono_vals) == len(poly_vals):
                expected_pm = [p / m for p, m in zip(poly_vals, mono_vals)]
                if pm_vals and len(pm_vals) == len(expected_pm):
                    mismatches = sum(1 for e, a in zip(expected_pm, pm_vals)
                                     if abs(e - a) / max(a, 1e-9) > 0.05)
                    if mismatches > 0:
                        findings.append({
                            "dimension": "G_数据计算与标注",
                            "severity_hint": "中等",
                            "location": f"{rel} Sheet '{sh['name']}'",
                            "issue": f"多/单比值与 多聚体/单体 面积复核不一致 {mismatches}/{len(pm_vals)}",
                            "evidence": f"单体={mono_vals}, 多聚体={poly_vals}, 报告多/单={pm_vals}",
                            "suggestion": "核实多/单比值计算",
                        })
    return findings


# ---------- 4. 统计学缺项 ----------

STAT_KEYWORDS = ["p<", "p <", "p=", "p =", "t检验", "t-test", "ANOVA", "方差分析",
                 "显著性", "p<0.05", "p<0.01", "p-value", "p value", "Mann-Whitney",
                 "Wilcoxon", "Tukey", "Bonferroni", "FDR", "BH", "Holm"]


def check_statistics(parse_data: dict) -> list:
    """检查报告是否用'显著'但无统计学检验"""
    findings = []
    root = parse_data["root"]
    for d in parse_data["docx"]:
        rel = _relpath(d["file"], root)
        # v11.15: 整理说明文件夹属内部组织文档，不要求统计检验支撑
        if "整理说明" in rel:
            continue
        paras = [p.get("text") or "" for p in d["paragraphs"]]
        full_text = " ".join(paras)
        for tb in d["tables"]:
            for row in tb["data"]:
                full_text += " " + " ".join(str(c) for c in row if c is not None)
        # v11.15: "趋势（设计预期）"行的"显著"描述设计意图而非统计断言 → 从显著性检查中剔除
        check_text = " ".join(t for t in paras if "设计预期" not in t)
        for tb in d["tables"]:
            for row in tb["data"]:
                check_text += " " + " ".join(str(c) for c in row if c is not None)
        # v11.10R2：匹配前做空白归一化+小写，规避 P< vs p<、t 检验 vs t检验 等大小写/空格漏报
        norm_text = re.sub(r"\s+", "", check_text.lower())
        has_significant = any(kw in norm_text for kw in ["显著增加", "显著升高", "显著上调",
                                                          "显著降低", "显著下调", "显著减少",
                                                          "显著差异", "significantly"])
        has_stat = any(re.sub(r"\s+", "", kw).lower() in norm_text for kw in STAT_KEYWORDS)
        if has_significant and not has_stat:
            findings.append({
                "dimension": "E_统计学规范",
                "severity_hint": "中等",
                "location": rel,
                "issue": "报告使用'显著'类表述，但未给出统计学检验方法与 p 值",
                "evidence": "正文含'显著增加/显著升高'等，但无 p</t检验/ANOVA 等关键词",
                "suggestion": "补充统计学检验方法、p 值与误差棒说明；n=3 时谨慎使用'显著'",
            })
    return findings


# ---------- 5. 单位可疑 ----------

def check_units(parse_data: dict) -> list:
    """单位可疑核对（如裂解液 400mL）"""
    findings = []
    root = parse_data["root"]
    suspicious_patterns = [
        (re.compile(r"(\d+)\s*m[lL]\s*(?:的\s*)?裂解液"), "μL",
         "细胞样品裂解液体积常为 μL 级，mL 级体积异常"),
        (re.compile(r"(\d+)\s*m[lL]\s*(?:的\s*)?(?:PBS|缓冲液|培养基)"), None,
         "核实体积单位 mL 是否应为 μL（视实验规模）"),
    ]
    for d in parse_data["docx"]:
        rel = _relpath(d["file"], root)
        for p in d["paragraphs"]:
            for pat, expected, msg in suspicious_patterns:
                m = pat.search(p["text"])
                if m:
                    findings.append({
                        "dimension": "L_单位与浓度换算",
                        "severity_hint": "中等",
                        "location": f"{rel} 段落{p['index']}",
                        "issue": f"体积单位可疑：'{m.group(0)}'",
                        "evidence": msg,
                        "suggestion": f"核实单位，细胞级裂解液常为 {expected}" if expected else msg,
                    })
    return findings


# ---------- 6. 术语可疑 ----------

TERM_ERRORS = [
    ("Maker", "Marker", "电泳/转膜 Marker 拼写错误"),
    ("cooktail", "cocktail", "蛋白酶抑制剂 cocktail 拼写错误"),
    ("单倍体", "单体（monosome）", "核糖体术语误用遗传学术语"),
    ("多倍体", "多聚体（polysome）", "核糖体术语误用遗传学术语"),
]


def check_terminology(parse_data: dict) -> list:
    """术语错误核对"""
    findings = []
    root = parse_data["root"]
    for d in parse_data["docx"]:
        rel = _relpath(d["file"], root)
        full_text = " ".join(p["text"] for p in d["paragraphs"])
        for tb in d["tables"]:
            for row in tb["data"]:
                full_text += " " + " ".join(row)
        for wrong, right, msg in TERM_ERRORS:
            if wrong in full_text:
                findings.append({
                    "dimension": "C_专业术语正确性",
                    "severity_hint": "轻微",
                    "location": rel,
                    "issue": f"术语错误：'{wrong}'",
                    "evidence": msg,
                    "suggestion": f"改为 '{right}'",
                })
    for s in parse_data["spreadsheets"]:
        rel = _relpath(s["file"], root)
        for sh in s["sheets"]:
            text = " ".join(str(c) for row in sh["data"] for c in row if c is not None)
            for wrong, right, msg in TERM_ERRORS:
                if wrong in text:
                    findings.append({
                        "dimension": "C_专业术语正确性",
                        "severity_hint": "轻微",
                        "location": f"{rel} Sheet '{sh['name']}'",
                        "issue": f"术语错误：'{wrong}'",
                        "evidence": msg,
                        "suggestion": f"改为 '{right}'",
                    })
    return findings


# ---------- 7. 文件命名可疑 ----------

def check_filenames(parse_data: dict) -> list:
    """文件命名可疑核对"""
    findings = []
    root = parse_data["root"]
    # 错别字文件名（如 原始数据33xlsx.xlsx）
    for s in parse_data["spreadsheets"]:
        bn = _basename(s["file"])
        if re.search(r"\d+xlsx\.xlsx$", bn) or re.search(r"\d+xls\.xls$", bn):
            findings.append({
                "dimension": "N_文件命名与版本",
                "severity_hint": "轻微",
                "location": _relpath(s["file"], root),
                "issue": f"文件名含重复扩展名片段：'{bn}'",
                "evidence": "疑为重命名时残留旧扩展名",
                "suggestion": "规范命名，如 '原始数据3.xlsx'",
            })
    # 图像文件名与报告标注的基因名不一致（启发式：同目录图像文件名集合 vs 报告抗体表）
    # 此处仅做提示，具体由 agent 判断
    return findings


# ---------- 8. 方法模板污染（v11.9 新增） ----------

# WB 族方法关键词（灰度比值归一化语句只允许出现在这些方法的文档中）
WB_FAMILY_METHOD_KEYWORDS = (
    "western", "wb", "蛋白印迹", "co-ip", "coip", "免疫共沉淀", "免疫沉淀",
    "chx", "cetsa", "泛素", "ha-ub", "haub", "灰度",
)
GRAY_SCALE_SENTENCE = "蛋白表达量以目标蛋白/内参蛋白灰度比值表示"
# 常见实验条件/模型术语：若出现在未定义对应分组的报告中，疑为模板预设残留
CONDITION_TERMS = [
    "OGD/R", "OGDR", "氧糖剥夺", "MCAO", "脑缺血", "CLP", "盲肠结扎", "脓毒症",
    "LPS", "STZ", "糖尿病", "CCl4", "四氯化碳", "BDL", "胆管结扎",
]


def _collect_package_group_names(parse_data: dict) -> set:
    """从 00 实验对象与处理方法说明 / 趋势说明 的'分组'小节收集全包分组名集合。

    分组行形如 'OGD/R：氧糖剥夺复灌组（...）'，取全角冒号前的 token 作为分组名。
    """
    names = set()
    for d in parse_data["docx"]:
        bn = _basename(d["file"])
        if ("实验对象与处理方法说明" in bn) or ("趋势说明" in bn):
            for p in d["paragraphs"]:
                t = (p.get("text") or "").strip()
                m = re.match(r"^([A-Za-z0-9+\-/\u4e00-\u9fff ]{1,40})：", t)
                if m:
                    names.add(m.group(1).strip())
    return names


def _collect_package_condition_terms(parse_data: dict) -> set:
    """v11.17: 收集本包研究设计文档中出现的 CONDITION_TERMS，用于抑制模板污染假阳性。

    这些术语属于本研究自身的模型/手术/刺激定义（如 CLP 盲肠结扎 / LPS / 脓毒症），
    在本包任何文档中复现均为研究内一致内容，不构成模板污染。

    v12.6 修正：判定范围不限于『00 实验对象与处理方法说明 / 趋势说明』——
    交付包若按洁净化要求剔除了这类模板文档（它们常含与报告矛盾的试剂仪器），
    则术语的权威定义位置是总报告与各检测件报告本身。故改为：凡文档中同时出现
    术语与分组/模型定义标记（分组/模型/造模/干预），即认定为包内已定义。
    """
    terms = set()
    DEF_MARKERS = ("分组", "模型", "造模", "干预")
    for d in parse_data["docx"]:
        bn = _basename(d["file"])
        is_design_doc = (("实验对象与处理方法说明" in bn) or ("趋势说明" in bn)
                         or bn.startswith("00") or ("检测报告" in bn))
        if not is_design_doc:
            continue
        text = " ".join((p.get("text") or "") for p in d["paragraphs"])
        for tb in d["tables"]:
            for row in tb["data"]:
                text += " " + " ".join(str(c) for c in row if c is not None)
        if not any(mk in text for mk in DEF_MARKERS):
            continue
        for t in CONDITION_TERMS:
            if t in text:
                terms.add(t)
    return terms


def check_method_template_pollution(parse_data: dict) -> list:
    """检测方法文档中的模板污染：

    1) WB灰度归一化语句出现在非WB族检测的方法文档中（方法描述与检测类型不符）；
    2) 实验条件/模型术语（OGD/R、MCAO等）出现在未定义对应分组的文档中——
       若该术语已在本包分组定义（00说明/趋势说明）中出现，则视为与实验一致，不报。
    """
    findings = []
    root = parse_data["root"]
    package_groups = _collect_package_group_names(parse_data)
    pkg_condition_terms = _collect_package_condition_terms(parse_data)  # v11.17
    for d in parse_data["docx"]:
        rel = _relpath(d["file"], root)
        folder = os.path.basename(os.path.dirname(d["file"])) or ""
        folder_l = folder.lower()
        full_text = " ".join((p.get("text") or "") for p in d["paragraphs"])
        for tb in d["tables"]:
            for row in tb["data"]:
                full_text += " " + " ".join(str(c) for c in row if c is not None)
        text_l = full_text.lower()

        # 1) 灰度归一化语句只应出现在WB族文档
        if GRAY_SCALE_SENTENCE in full_text:
            text_wo = full_text.replace(GRAY_SCALE_SENTENCE, "").lower()
            is_wb_family = (
                any(k in folder_l for k in WB_FAMILY_METHOD_KEYWORDS)
                or any(k in text_wo for k in WB_FAMILY_METHOD_KEYWORDS)
            )
            if not is_wb_family:
                findings.append({
                    "dimension": "C_专业术语正确性",
                    "severity_hint": "中等",
                    "location": rel,
                    "issue": "非蛋白印迹类检测的方法文档出现WB灰度归一化语句（模板污染）",
                    "evidence": f"文档含'{GRAY_SCALE_SENTENCE}'，但文件夹/正文均无WB族方法关键词",
                    "suggestion": "删除该句或替换为本检测对应的定量说明（如计数/荧光比值/浓度）",
                })

        # 2) 实验条件术语上下文核查
        for term in CONDITION_TERMS:
            if term not in full_text:
                continue
            if term in folder or term in package_groups:
                continue  # 术语与本实验分组一致，属正常内容
            if any(term in g for g in package_groups):
                continue  # 分组名包含该术语（如 'OGD/R-1h'）
            if term in pkg_condition_terms:
                # v11.17: 术语已在本包研究设计文档（00说明/趋势说明）中定义，
                # 属本研究自身模型/手术/刺激术语，不构成模板污染
                continue
            if full_text.count(term) >= 2:
                findings.append({
                    "dimension": "C_专业术语正确性",
                    "severity_hint": "轻微",
                    "location": rel,
                    "issue": f"方法文档含未在本研究分组中定义的实验条件术语'{term}'，疑为模板预设残留",
                    "evidence": f"'{term}'出现{full_text.count(term)}次，且未见于本包任何分组定义",
                    "suggestion": "删除与本实验无关的条件描述，或补充该分组的定义说明",
                })
    return findings


# ---------- 9. 生存分析统计方法（v11.9 新增） ----------

def check_survival_stats(parse_data: dict) -> list:
    """生存分析报告统计方法核查：

    - 生存数据使用ANOVA/Mean±SD描述且无Log-rank → 中等（方法不适用）；
    - 有Kaplan-Meier曲线但无Log-rank检验 → 轻微。
    """
    findings = []
    root = parse_data["root"]
    for d in parse_data["docx"]:
        rel = _relpath(d["file"], root)
        folder = os.path.basename(os.path.dirname(d["file"])) or ""
        full_text = " ".join((p.get("text") or "") for p in d["paragraphs"])
        for tb in d["tables"]:
            for row in tb["data"]:
                full_text += " " + " ".join(str(c) for c in row if c is not None)
        text_l = full_text.lower()
        is_survival = (
            ("生存" in folder)
            or ("生存率" in full_text)
            or ("生存曲线" in full_text)
            or ("kaplan" in text_l)
        )
        if not is_survival:
            continue
        # 列表类文件（图清单/文件清单等）不承担统计方法说明职责，跳过
        if any(k in _basename(d["file"]) for k in ("图清单", "清单", "列表")):
            continue
        has_km = "kaplan-meier" in text_l or "kaplan meier" in text_l or "km曲线" in text_l
        has_logrank = "log-rank" in text_l or "logrank" in text_l or "mantel-cox" in text_l
        # v11.15: 仅当"方差分析"与"生存"同句共现（ANOVA 被用于生存数据本身）才判定方法错配；
        # 文档中的 ANOVA 若针对其他终点（IHC 阳性面积、条带灰度等）则不构成生存方法学问题，
        # Log-rank 检验可位于 KM 检测自己的独立报告中，不要求本文件级共现
        has_anova_survival = False
        if "anova" in text_l or "方差分析" in full_text:
            for _sent in re.split(r"[。；\n]", full_text):
                if (("方差分析" in _sent or "anova" in _sent.lower()) and "生存" in _sent):
                    has_anova_survival = True
                    break
        if has_anova_survival and not has_logrank:
            findings.append({
                "dimension": "E_统计学规范",
                "severity_hint": "中等",
                "location": rel,
                "issue": "生存数据出现ANOVA/方差分析描述且无Log-rank检验，统计方法与数据类型不匹配",
                "evidence": "文档含生存分析内容与ANOVA关键词，但无Log-rank/Mantel-Cox",
                "suggestion": "生存分析应采用Kaplan-Meier曲线 + Log-rank（Mantel-Cox）检验",
            })
        elif has_km and not has_logrank:
            findings.append({
                "dimension": "E_统计学规范",
                "severity_hint": "轻微",
                "location": rel,
                "issue": "报告Kaplan-Meier生存曲线但未说明Log-rank检验",
                "evidence": "含KM曲线描述，无Log-rank关键词",
                "suggestion": "补充Log-rank（Mantel-Cox）检验及P值",
            })
    return findings


# ---------- 10. 标准曲线R²合理性（v11.9 新增） ----------

def check_standard_curve_r2(parse_data: dict) -> list:
    """标准曲线 R² 合理性核查：>0.9999 过度理想化（轻微）；<0.95 拟合不足（中等）。"""
    findings = []
    root = parse_data["root"]

    def _judge(val, loc):
        if val > 0.9999:
            findings.append({
                "dimension": "G_数据计算与标注",
                "severity_hint": "轻微",
                "location": loc,
                "issue": f"标准曲线R²={val:.6f}过度理想化（>0.9999），缺乏合理噪声",
                "evidence": f"R²值 {val}",
                "suggestion": "实测标准曲线R²通常在0.98-0.999之间；核实是否未经实验噪声校正",
            })
        elif val < 0.95:
            findings.append({
                "dimension": "G_数据计算与标注",
                "severity_hint": "中等",
                "location": loc,
                "issue": f"标准曲线R²={val:.4f}偏低（<0.95），拟合度不足",
                "evidence": f"R²值 {val}",
                "suggestion": "检查标准曲线拟合（推荐4PL/加权1/x²线性）或剔除异常点后重新拟合",
            })

    def _is_r2_label(cs: str) -> bool:
        """v11.9.1: 仅识别真正的R²标签；排除样本ID中的'-R2'重复编号（如 Control-T0h-R2）。"""
        if ("R²" in cs) or ("R^2" in cs) or ("决定系数" in cs) or ("R2值" in cs):
            return True
        return cs.strip().lower().rstrip("*：: ") in ("r2", "r²", "r^2")

    for s in parse_data["spreadsheets"]:
        rel = _relpath(s["file"], root)
        for sh in s["sheets"]:
            for ri, row in enumerate(sh["data"]):
                for ci, c in enumerate(row):
                    cs = str(c).strip() if c is not None else ""
                    if not cs or not _is_r2_label(cs):
                        continue
                    val = None
                    if "=" in cs or "＝" in cs:
                        try:
                            val = float(re.split(r"[=＝]", cs, 1)[1].strip().rstrip("%"))
                        except Exception:
                            val = None
                    if val is None:
                        for nc in row[ci + 1: ci + 3]:
                            fv = _to_float(nc)
                            if fv is not None and 0.0 <= fv <= 1.0001:
                                val = fv
                                break
                    if val is not None:
                        _judge(val, f"{rel} Sheet '{sh['name']}' 第{ri + 1}行")
    for d in parse_data["docx"]:
        rel = _relpath(d["file"], root)
        full_text = " ".join((p.get("text") or "") for p in d["paragraphs"])
        for m in re.finditer(r"R²\s*[=＝]\s*([0-9]+\.?[0-9]*)", full_text):
            try:
                _judge(float(m.group(1)), rel)
            except Exception:
                pass
    return findings


# ---------- 流式细胞术专项（v11.13 W12，见 references/flow_cytometry_expert_checklist.md） ----------

# 荧光素/通道标记关键字（用于判定"多色 panel"）
_FLUOR_TOKENS = (
    "fitc", "pe-cy7", "pecy7", "pe/cy7", "percp-cy5.5", "percp", "apc-h7", "bv421",
    "bv510", "bv605", "bv650", "bv711", "bv786", "bb515", "pacific blue", "pacific orange",
    "apc", "alexa fluor 488", "alexa fluor 647", "af488", "af647", "ecd", "pc5.5",
    "7-aad", "annexin v", "pi ", "propidium", "fitc-annexin", "dii", "live/dead",
    "fixable violet", "fixable dead", "cd3-", "cd4-", "cd8-", "cd19-", "cd45-", "cd56-",
    "pe/texas red", "pe ",
)
_FLOW_REPORT_HINTS = ("圈门", "fcs3.1", "gating", "singlet", "% of root", "占根事件",
                      "流式细胞术报告", "fmo", "wsp")


def _is_flow_report(full_text: str, rel: str) -> bool:
    """判定某 docx 是否为流式分析报告（主报告）。"""
    low = full_text.lower()
    file_looks = "流式" in rel or "flow" in rel.lower()
    if "圈门" in full_text or "singlet" in low or "% of root" in low or "占根事件" in full_text:
        return True
    return file_looks and ("fcs" in low or "流式" in full_text)


def _is_flow_main_report(full_text: str, rel: str, basename: str) -> bool:
    """是否为流式主分析报告（含 2.2 群体占比/图说明 的成品报告）。

    00 对象说明 / 实验方法 / 实验方法与结果 等配套文档不在此列——对它们的
    文本检查（补偿/FMO/分母说明/幽灵图注）会造成误报（试剂表列荧光素≠缺补偿
    说明；方法文档无 2.2 章节≠分母缺失）。
    """
    if not _is_flow_report(full_text, rel):
        return False
    if "报告" not in basename:
        return False
    if "流式细胞术报告" in basename or "流式" in basename or "flow" in basename.lower():
        return True
    # 报告名不含"流式"但内容为圈门分析 → 仍视为流式主报告
    return "圈门" in full_text and ("2.1" in full_text or "2.2" in full_text)


def _count_fluor_hints(full_text: str) -> int:
    low = re.sub(r"\s+", " ", full_text.lower())
    n = 0
    for tok in _FLUOR_TOKENS:
        if tok in low:
            n += 1
    return n


def check_flow_cytometry(parse_data: dict) -> list:
    """流式细胞术专项自动核对（低误报子集）。

    完整判定规则见 references/flow_cytometry_expert_checklist.md（8 项专项核查由
    agent 结合 CSV/SVG/WSP/FCS 执行）；此处仅做 docx/xlsx 文本层面可安全自动化、
    不易误报的项目：
    1. 流式主报告 2.2 群体占比缺分母说明（应为占根事件百分比 % of root）
    2. 多色 panel（≥2 荧光素）主报告缺 补偿/FMO 交代
    3. 流式主报告"三、图说明"出现 图5/图6 编号图注但全包无对应图型文件
       （云雨图/3D surface 等 —— 常见幽灵图注）
    4. 整理说明/趋势说明.docx 出现幅度句（+xx%）但全文无"设计预期"标注
       （设计规划值若未标注会与实测混读）
    """
    findings = []
    root = parse_data["root"]
    docx_list = parse_data.get("docx", [])
    others = parse_data.get("others", [])
    images = parse_data.get("images", [])

    # 收集全包"图型文件"证据名（含 3D/surface/云雨/山脊 字样的文件名）
    all_fig_names = []
    for grp in (others, images):
        for it in grp:
            bn = _basename(it.get("file", "")).lower()
            if bn.endswith((".svg", ".png", ".pdf", ".emf")):
                all_fig_names.append(bn)
    has_3d_fig = any(("3d" in n or "3d_contour" in n or "surface" in n or "立体" in n) for n in all_fig_names)
    has_rain_fig = any("云雨" in n or "raincloud" in n for n in all_fig_names)
    # v11.20: 幽灵图注自动 diff——追加 等高线/散点 两类图型识别（此前仅查 云雨/3D 两类）
    has_contour_fig = any(("等高线" in n or "contour" in n) for n in all_fig_names)
    has_scatter_fig = any(("散点" in n or "scatter" in n) for n in all_fig_names)

    flow_reports = []
    for d in docx_list:
        rel = _relpath(d["file"], root)
        full_text = " ".join((p.get("text") or "") for p in d["paragraphs"])
        if _is_flow_main_report(full_text, rel, _basename(d["file"])):
            flow_reports.append((d, rel, full_text))
    if not flow_reports:
        # 无流式主报告：若全包确有流式文件（FCS/WSP/圈门CSV）却无报告 → 提示
        has_flow_files = any(
            _basename(it.get("file", "")).lower().endswith((".fcs", ".wsp"))
            or "圈门" in _basename(it.get("file", ""))
            for it in parse_data.get("others", []))
        if has_flow_files:
            findings.append({
                "dimension": "J_原始数据溯源性(流式报告缺失)",
                "severity_hint": "提示",
                "location": root,
                "issue": "检测到流式原始文件（.fcs/.wsp/圈门CSV）但未识别到流式主分析报告",
                "evidence": "others 列表含 .fcs/.wsp 文件；docx 均非流式主报告",
                "suggestion": "确认报告命名（应含'报告'且为流式分析成品文档）后再审",
            })
        return findings

    for d, rel, full_text in flow_reports:
        # 1) 2.2 分母说明
        if "2.2" in full_text and ("群体占比" in full_text or "占根" in full_text or "% of root" in full_text.lower()):
            if "占根事件百分比" not in full_text and "% of root" not in full_text.lower():
                findings.append({
                    "dimension": "G_数据计算与标注(流式分母)",
                    "severity_hint": "中等",
                    "location": rel,
                    "issue": "流式报告 2.2 群体占比未说明分母口径（占根事件百分比 % of root）",
                    "evidence": "正文列出群体百分比但无'占根事件百分比/% of root'字样；"
                                "顺序圈门/四象限图内标注为占父群体%，口径不同须注明",
                    "suggestion": "在 2.2 开头注明'以下群体百分比均为占根事件百分比（% of root）'；"
                                  "图内 % of parent 另作说明。详见 flow_cytometry_expert_checklist.md §〇.2",
                })
        # 2) 多色补偿/FMO
        if _count_fluor_hints(full_text) >= 2:
            low = full_text.lower()
            if "fmo" not in low and "补偿" not in full_text and "单染" not in full_text:
                findings.append({
                    "dimension": "M_试剂/方法信息(流式补偿)",
                    "severity_hint": "中等",
                    "location": rel,
                    "issue": "多色流式 panel 报告未交代荧光补偿与 FMO 对照",
                    "evidence": f"正文含 ≥2 个荧光素/通道标记（检出 {_count_fluor_hints(full_text)} 处），"
                                "但无'补偿/FMO/单染管'字样",
                    "suggestion": "补充'单染管单荧光素补偿 + FMO（荧光减一）对照'方法说明；"
                                  "若 FCS 为补偿后数据应注明（无 $SPILL 属正常）",
                })
        # 3) 幽灵图注：三、图说明出现编号图注但全包无对应图型文件
        if "三、图说明" in full_text or "图说明" in full_text:
            if not has_rain_fig and re.search(r"图5\s*分组比较云雨图|图5[^\n]{0,30}云雨图", full_text):
                findings.append({
                    "dimension": "K_图表-正文一致性(流式幽灵图注)",
                    "severity_hint": "中等",
                    "location": rel,
                    "issue": "报告图注引用'图5 云雨图'，但交付包无任何云雨图文件（幽灵图注）",
                    "evidence": "图5 图注存在；全包无 *云雨图*/raincloud 图件",
                    "suggestion": "删除不存在图件的图注，或补齐图件；图注须与实际交付图件一一对应",
                })
            if not has_3d_fig and re.search(r"图6[^\n]{0,40}3D|图6[^\n]{0,40}立体密度", full_text):
                findings.append({
                    "dimension": "K_图表-正文一致性(流式幽灵图注)",
                    "severity_hint": "中等",
                    "location": rel,
                    "issue": "报告图注引用'图6 3D 立体密度曲面'，但交付包无任何 3D 图件（幽灵图注）",
                    "evidence": "图6 图注存在；全包无 3D/surface 图件（多数 panel 的 modes 不生成 3D）",
                    "suggestion": "3D 图注仅在确实生成时输出；无图即删该图注",
                })
            # v11.20: 等高线/散点 幽灵图注——图说明提及 等高线/散点 组图但全包无对应图件
            if not has_contour_fig and re.search(r"等高线图|分组.{0,10}等高线", full_text):
                findings.append({
                    "dimension": "K_图表-正文一致性(流式幽灵图注)",
                    "severity_hint": "中等",
                    "location": rel,
                    "issue": "报告图说明提及'等高线'组图，但交付包无 等高线/contour 图件（幽灵图注）",
                    "evidence": "图说明含'等高线'字样；全包无 *等高线*/*contour* 图件（panel modes 不含 contour）",
                    "suggestion": "等高线图注仅在确实生成时输出；无图即删该图注，或将 contour 模式加入 panel modes 后重生成",
                })
            if not has_scatter_fig and re.search(r"散点组图|分组.{0,10}散点", full_text):
                findings.append({
                    "dimension": "K_图表-正文一致性(流式幽灵图注)",
                    "severity_hint": "中等",
                    "location": rel,
                    "issue": "报告图说明提及'散点'组图，但交付包无 散点/scatter 图件（幽灵图注）",
                    "evidence": "图说明含'散点'字样；全包无 *散点*/*scatter* 图件（panel modes 不含 scatter）",
                    "suggestion": "散点组图注仅在确实生成时输出；无图即删该图注，或将 scatter 模式加入 panel modes 后重生成",
                })

    # 4) 趋势说明设计预期标注
    for d in docx_list:
        rel = _relpath(d["file"], root)
        if "趋势说明" not in rel:
            continue
        full_text = " ".join((p.get("text") or "") for p in d["paragraphs"])
        has_magnitude = bool(re.search(r"[（(][+-]\d+(\.\d+)?%[）)]|幅度\s*[+-]?\d+(\.\d+)?%", full_text))
        if has_magnitude and "设计预期" not in full_text and "预期" not in full_text:
            findings.append({
                "dimension": "O_结论过度推断(设计vs实测混读)",
                "severity_hint": "中等",
                "location": rel,
                "issue": "趋势说明含幅度句（如 +400%）但未标注'设计预期'属性，易与实测幅度（如 +88%）混读",
                "evidence": "检出幅度句；全文无'设计预期/预期'字样",
                "suggestion": "趋势说明为设计阶段规划文档：顶部声明内部参考性质，"
                              "每处幅度行内标注'（设计预期）'；实测值以各实验报告为准",
            })
    return findings


# ---------- 13. 合并 xlsx 完整性（v11.15：仪器层存在性 + P 标签同源校验） ----------

_XL_TOK_RE = re.compile(r"[\s/\\\-_:：()（）%]")


def _atok8(s: str) -> str:
    """归一化 token：去空白/特殊字符、小写、取前 8 字符（仪器层 sheet 与 P 块匹配用）"""
    return _XL_TOK_RE.sub("", str(s)).lower()[:8]


_TAIL_PAREN_RE = re.compile(r"[（(][^()（）]*[)）]\s*$")


def _strip_tail_parens(s: str) -> str:
    """去尾部括号从句（可嵌套/多重，如 '（回补实验组）(相对值 (对照=1))' → 迭代去净）"""
    s = str(s or "")
    while True:
        s2 = _TAIL_PAREN_RE.sub("", s)
        if s2 == s:
            return s2
        s = s2


def _tok_pref(s) -> str:
    """v11.18: 归一化前缀 token = 去尾部括号从句 → 去空白/特殊字符 → 小写。
    不用 [:8] 截断——截断会把不同指标（如 MDA/GSH/铁含量 同为 'mda检测' 窗口）或
    不同括号变体（'（回补实验组）' vs '（表型实验组）'）误判为不同 token。"""
    return _XL_TOK_RE.sub("", _strip_tail_parens(s)).lower()


def _tok_match(a, b) -> bool:
    """v11.18: 归一化前缀匹配（替代 _atok8 相等比较）：
    较短一方归一化后须 ≥4 个归一化字符（CJK 感知，避免 'MDA' 类短名失效），且为较长一方的前缀。
    处理 sheet 名 31 字符截断（'…'）、尾部括号从句、统计块标签与报告表标题的长度差异。"""
    na, nb = _tok_pref(a), _tok_pref(b)
    if not na or not nb:
        return False
    short, long = (na, nb) if len(na) <= len(nb) else (nb, na)
    return len(short) >= 4 and long.startswith(short)


def _p_tier_label(p: float) -> str:
    """P 值 → 报告标签档（与 jiashuo 引擎 _pair_label 同口径）"""
    if p >= 0.05:
        return "ns"
    if p < 0.0001:
        return "P<0.0001"
    if p < 0.001:
        return "P<0.001"
    if p < 0.01:
        return "P<0.01"
    return "P<0.05"


def _p_rank(label: str) -> int:
    return {"P<0.05": 1, "P<0.01": 2, "P<0.001": 3, "P<0.0001": 4}.get(label.replace(" ", ""), 0)


def check_merged_xlsx_integrity(parse_data: dict) -> list:
    """v11.15: 综合原始数据.xlsx (a) 仪器层 sheet 存在性；(b) 主报告结果表 P 标签与 xlsx 统计块 P 值同源。"""
    findings = []
    root = parse_data.get("root", "")
    sheets_all = parse_data.get("spreadsheets", [])
    docs_all = parse_data.get("docx", [])

    # ---------- (a) 仪器层 sheet 存在性 ----------
    for ss in sheets_all:
        fname = _basename(ss.get("file", ""))
        if "综合原始数据" not in fname:
            continue
        fbase = fname.lower()
        if "western" in fbase:
            canon = "wb"
        elif "chip" in fbase:
            canon = "chip"
        elif "co-ip" in fbase or "co_ip" in fbase:
            canon = "coip"
        else:
            canon = "other"  # qPCR 等：原始 Ct 在 per-assay 桥接文件（.eds/结果xlsx），合并簿不设仪器层要求
        sheets = ss.get("sheets", [])
        for sh in sheets:
            d = sh.get("data") or []
            row2 = d[1] if len(d) > 1 else []
            first_cell = str(row2[0]).strip() if row2 else ""
            has_fp = any("F / P" in str(c) for row in d[:15] for c in row if c is not None)
            if not (first_cell == "样本编号" or has_fp):
                continue  # 非矩阵 sheet（目录/灰度层/Ct层本身）
            tok = _atok8(sh.get("name", ""))
            if len(tok) < 4:
                continue
            same_tok = [s2 for s2 in sheets if s2 is not sh and _atok8(s2.get("name", "")) == tok]
            if canon == "wb":
                have_gray = any("灰度值" in s2.get("name", "") for s2 in same_tok)
                have_std = any("标准化" in s2.get("name", "") for s2 in same_tok)
                if not have_gray or not have_std:
                    findings.append({
                        "dimension": "原始数据可溯源性",
                        "severity_hint": "中等",
                        "location": _relpath(ss.get("file", ""), root),
                        "issue": f"合并 xlsx（Western blot）'{sh.get('name','')}' 指标缺仪器层 sheet（灰度值/标准化），WB 统计值无法复推到仪器层",
                        "evidence": f"矩阵 sheet 前缀 token={tok}；灰度值存在={have_gray}，标准化存在={have_std}",
                        "suggestion": "在综合工作簿中按指标补'灰度值 / 标准化' sheet（ImageJ 灰度 + 目标/内参归一）",
                    })
            elif canon == "chip":
                ct_sheets = [s2 for s2 in same_tok if "Ct值" in s2.get("name", "")]
                if not ct_sheets:
                    findings.append({
                        "dimension": "原始数据可溯源性",
                        "severity_hint": "中等",
                        "location": _relpath(ss.get("file", ""), root),
                        "issue": f"合并 xlsx（ChIP-qPCR）'{sh.get('name','')}' 指标缺'Ct值' sheet，%Input 值无法复核 Ct 反推",
                        "evidence": f"矩阵 sheet 前缀 token={tok}；无同前缀 Ct值 sheet",
                        "suggestion": "按指标补'Ct值' sheet（目标/Input Ct + GAPDH 阳性对照 + IgG 阴性对照列）",
                    })
                else:
                    txt = " ".join(str(c) for row in ct_sheets[0].get("data", [])[:40]
                                   for c in row if c is not None)
                    if "GAPDH" not in txt or "IgG" not in txt:
                        findings.append({
                            "dimension": "质控信息完整",
                            "severity_hint": "中等",
                            "location": _relpath(ss.get("file", ""), root),
                            "issue": f"合并 xlsx（ChIP-qPCR）'{ct_sheets[0].get('name','')}' 缺 GAPDH 阳性 / IgG 阴性对照列",
                            "evidence": "Ct值 sheet 前 40 行未见 'GAPDH' 或 'IgG' 标记",
                            "suggestion": "补 GAPDH（4.5–15%Input 区间）与 IgG（0.02–0.5%Input 区间）对照列并注明 QC 参考区间",
                        })
            elif canon == "coip":
                have_raw = any(("灰度" in s2.get("name", "")) or ("标准化" in s2.get("name", ""))
                               for s2 in same_tok)
                if not have_raw:
                    findings.append({
                        "dimension": "原始数据可溯源性",
                        "severity_hint": "中等",
                        "location": _relpath(ss.get("file", ""), root),
                        "issue": f"合并 xlsx（Co-IP）'{sh.get('name','')}' 指标缺条带灰度仪器层（Input / IP bait / IP-prey / IgG）",
                        "evidence": f"矩阵 sheet 前缀 token={tok}；无同前缀灰度/标准化 sheet",
                        "suggestion": "按指标补'Co-IP灰度值' sheet（每样本泳道灰度），使相对共沉淀=(IP-prey−IgG)/Input 可复推",
                    })
    # ---------- (b) P 标签同源校验（双 P 源：关键组间差异配对 P 优先，ANOVA P 兜底） ----------
    for doc in docs_all:
        if doc.get("errors"):
            continue
        dpath = doc.get("file", "")
        doc_dir = os.path.dirname(dpath)
        result_tables = []
        for tb in doc.get("tables", []):
            rows = tb.get("data") or []
            if not rows:
                continue
            hdr = [str(c).strip() for c in rows[0]]
            if len(hdr) >= 4 and "分组" in hdr[0] and any("显著性" in h for h in hdr):
                result_tables.append((hdr, rows))
        if not result_tables:
            continue
        cands = [ss for ss in sheets_all if os.path.dirname(ss.get("file", "")) == doc_dir]
        for hdr, rows in result_tables:
            title = hdr[2] if len(hdr) > 2 else ""
            tname = re.sub(r"[（(].*?[)）]$", "", str(title or "")).strip()
            tok = _atok8(tname)
            if len(tok) < 4:
                continue
            sigcol = next((ci for ci, h in enumerate(hdr) if "显著性" in h), len(hdr) - 1)
            group_order = []
            row_labels = {}
            for r in rows[1:]:
                g = str(r[0]).strip() if r else ""
                if not g:
                    continue
                group_order.append(g)
                row_labels[g] = str(r[sigcol]).strip().replace(" ", "") if len(r) > sigcol else ""
            # ① 配对 P 标签源：'关键组间差异' sheet（同 xlsx 统计块标签 token 须与报告表标题匹配）
            pair_labels, p_src = None, ""
            for ss in cands:
                fname_ss = _basename(ss.get("file", ""))
                stats_label = None
                for sh in ss.get("sheets", []):
                    sname = str(sh.get("name", ""))
                    if "统计" in sname and "分析" in sname:
                        d = sh.get("data") or []
                        for row in d[:25]:
                            c0 = str(row[0] or "").strip()
                            if c0 and not c0.startswith(("分组", "  ↳", "注")) and "±" not in c0 and "统计分析" not in c0:
                                stats_label = c0
                                break
                        break
                # v11.18: 统计块标签 vs 报告表标题 → 归一化前缀匹配（替代 _atok8 相等）
                if stats_label is None or not _tok_match(stats_label, tname):
                    continue
                for sh in ss.get("sheets", []):
                    sname = str(sh.get("name", ""))
                    if "关键" not in sname or "差异" not in sname:
                        continue
                    d = sh.get("data") or []
                    hdr_row, pcol = None, None
                    for ri, row in enumerate(d[:8]):
                        c0 = str(row[0] or "").strip()
                        if c0.startswith("分组"):
                            hdr_row = ri
                            pcol = next((ci for ci, c in enumerate(row) if "P值" in str(c or "")), None)
                            break
                    if hdr_row is None or pcol is None:
                        continue
                    sheet_groups, sheet_labels = [], {}
                    for row in d[hdr_row + 1:]:
                        g = str(row[0] or "").strip()
                        if not g or g.startswith("注"):
                            break
                        sheet_groups.append(g)
                        sheet_labels[g] = str(row[pcol]).strip().replace(" ", "") if pcol < len(row) else ""
                    if sheet_groups and set(sheet_groups) == set(group_order):
                        pair_labels = sheet_labels
                        p_src = f"{fname_ss}·{sname}·关键组间差异"
                        break
                if pair_labels:
                    break
            # ② ANOVA P 源：合并矩阵 'F / P' 行 / '统计分析' 统计块
            p_val, anova_src = None, ""
            if pair_labels is None:
                for ss in cands:
                    if p_val is not None:
                        break
                    fname_ss = _basename(ss.get("file", ""))
                    for sh in ss.get("sheets", []):
                        d = sh.get("data") or []
                        if not d:
                            continue
                        if _tok_match(str(sh.get("name", "")), tname):
                            for row in d[:25]:
                                c0 = str(row[0] or "").strip()
                                if "F / P" in c0 and len(row) > 2:
                                    p_val = _to_float(row[2])
                                    anova_src = f"{fname_ss}·{sh.get('name','')}·'F / P'行"
                                    break
                                if c0 == "分组 Group":
                                    pcol = next((ci for ci, c in enumerate(row) if "P值" in str(c or "")), None)
                                    if pcol is None:
                                        break
                                    for row2 in d[:25]:
                                        c2 = str(row2[0] or "").strip()
                                        if c2 and not c2.startswith(("分组", "  ↳", "注")) and _tok_match(c2, tname):
                                            p_val = _to_float(row2[pcol] if pcol < len(row2) else None)
                                            anova_src = f"{fname_ss}·{sh.get('name','')}·统计块"
                                            break
                                    break
                            if p_val is not None:
                                break
                        elif "统计" in str(sh.get("name", "")) and "分析" in str(sh.get("name", "")):
                            for row in d[:25]:
                                if str(row[0] or "").strip() == "分组 Group":
                                    pcol = next((ci for ci, c in enumerate(row) if "P值" in str(c or "")), None)
                                    if pcol is None:
                                        break
                                    for row2 in d[:25]:
                                        c2 = str(row2[0] or "").strip()
                                        if c2 and not c2.startswith(("分组", "  ↳", "注")) and _tok_match(c2, tname):
                                            p_val = _to_float(row2[pcol] if pcol < len(row2) else None)
                                            anova_src = f"{fname_ss}·{sh.get('name','')}·统计块"
                                            break
                                    break
                            if p_val is not None:
                                break
            # ---- 比对 ----
            if pair_labels is not None:
                for g in group_order:
                    L = row_labels.get(g, "")
                    if L in ("", "—", "-", "参考", "ref"):
                        continue
                    E = pair_labels.get(g, "")
                    if E in ("", "-", "ref"):
                        continue
                    if L == E:
                        continue
                    if E.startswith("P<") and L == "ns":
                        sev, kw = "中等", "低报"
                    elif E == "ns" and L.startswith("P<"):
                        sev, kw = "严重", "高报（数据-文字矛盾，疑似跨指标 P 标签污染）"
                    else:
                        sev, kw = ("中等", "高档标注") if _p_rank(L) > _p_rank(E) else ("轻微", "档位偏差")
                    findings.append({
                        "dimension": "数据-文字一致性",
                        "severity_hint": sev,
                        "location": _relpath(dpath, root),
                        "issue": f"'{tname}' {g} 组 P 标签：xlsx {p_src} 为 '{E}'，报告为 '{L}'（{kw}）",
                        "evidence": f"P值来源 {p_src}；报告组列标注 {L}",
                        "suggestion": "报告 P 标签与 xlsx 关键组间差异 配对 P 标签对齐",
                    })
            elif p_val is not None:
                # v11.18: 全组 ANOVA（omnibus）P 与 组-参考 成对 P 是不同统计量。
                # 原逻辑把成对标签与 omnibus 档位互比（'高档标注/档位偏差' 中/轻微），
                # 成对 P<0.01 而 omnibus P<0.0001 等正常差异会误报 → 显著档位比较全部废除。
                # 仅保留两种真矛盾判定：
                #  (i)  omnibus P≥0.05（全组应 ns）但某组成对标签标 P<… → 严重（数据-文字矛盾）
                #  (ii) omnibus P<0.05 且全部组（成对）标签均为 ns → 中等（成对侧整体低报）
                expected = _p_tier_label(p_val)
                nonref = [(g, row_labels.get(g, "")) for g in group_order
                          if row_labels.get(g, "") not in ("", "—", "-", "参考", "ref")]
                if expected != "ns" and nonref and all(L == "ns" for _, L in nonref):
                    findings.append({
                        "dimension": "数据-文字一致性",
                        "severity_hint": "中等",
                        "location": _relpath(dpath, root),
                        "issue": f"'{tname}' 组表：xlsx 统计块 ANOVA P={p_val:g}（<0.05，omnibus 显著），但报告全部组均标 'ns'（成对侧整体低报）",
                        "evidence": f"P值来源 {anova_src}；非参考组标签全为 ns",
                        "suggestion": "核查成对 P 标签是否漏报（omnibus 显著但各 组-参考 成对比较均未达显著时，至少应有一组成对显著或改述结论）",
                    })
                for g, L in nonref:
                    if L == "ns":
                        continue
                    if expected == "ns":
                        findings.append({
                            "dimension": "数据-文字一致性",
                            "severity_hint": "严重",
                            "location": _relpath(dpath, root),
                            "issue": f"'{tname}' 组表：xlsx 统计块 ANOVA P={p_val:g}（≥0.05，全组应 ns），{g} 组报告标 '{L}'——数据-文字矛盾（疑似效应量回退虚报或跨指标 P 标签污染）",
                            "evidence": f"P值来源 {anova_src}；报告组列标注 {L}",
                            "suggestion": "主报告 P 标签必须取自该指标自身统计块；核查效应量回退（diff_pct 启发式）是否覆盖了 ANOVA 准则",
                        })
    return findings


# ---------- 14. qRT-PCR 复孔数默认（v11.16：每组默认 3 复孔；临床/动物样本可额外指定数量） ----------

_CLIN_ANIMAL_CN = ("临床", "患者", "动物", "小鼠", "大鼠", "猴", "斑马鱼", "血清", "全血")


def _has_clin_animal(text: str) -> bool:
    t = str(text or "").lower()
    if any(k in t for k in _CLIN_ANIMAL_CN):
        return True
    return re.search(r"\bmice?\b|\brats?\b|\brabbits?\b|\bclinical\b|\bpatient", t) is not None


def check_qpcr_replicate_count(parse_data: dict) -> list:
    """v11.16: qRT-PCR/ChIP-qPCR 复孔数检查。

    qPCR 系结果表（标题含 mRNA/相对表达/Ct/qPCR/荧光定量/%Input/ChIP）的 n 列，
    以及 qPCR 系合并 xlsx 矩阵 sheet 的复孔行数，应 ≥3（默认每组 3 复孔）；
    <3 且同文件夹文档无临床/动物样本标记 → 轻微（n=2）/中等（n≤1）。
    """
    findings = []
    root = parse_data.get("root", "")
    _qpn = ("mRNA", "qRT-PCR", "qPCR", "ChIP", "Ct值")
    _qpt = ("mRNA", "相对表达", "Ct", "qPCR", "荧光定量", "%Input", "ChIP")
    doc_text_by_dir = {}
    for doc in parse_data.get("docx", []):
        if doc.get("errors"):
            continue
        d = os.path.dirname(doc.get("file", ""))
        full = " ".join(p.get("text", "") for p in doc.get("paragraphs", []))
        full += " " + " ".join(" ".join(str(c) for c in row)
                               for tb in doc.get("tables", []) for row in (tb.get("data") or []))
        doc_text_by_dir.setdefault(d, []).append(full)

    def _dir_clin(d):
        return any(_has_clin_animal(t) for t in doc_text_by_dir.get(d, []))

    # (a) docx 结果表 n 列
    for doc in parse_data.get("docx", []):
        if doc.get("errors"):
            continue
        d = os.path.dirname(doc.get("file", ""))
        for tb in doc.get("tables", []):
            rows = tb.get("data") or []
            if len(rows) < 2:
                continue
            hdr = [str(c).strip() for c in rows[0]]
            if len(hdr) < 3 or "分组" not in hdr[0]:
                continue
            title = hdr[2] if len(hdr) > 2 else ""
            if not any(k in title for k in _qpt):
                continue
            ncol = next((ci for ci, h in enumerate(hdr) if h in ("n", "N", "n值", "复孔数")), None)
            if ncol is None:
                continue
            ns = set()
            for row in rows[1:]:
                if len(row) > ncol:
                    v = _to_float(row[ncol])
                    if v is not None:
                        ns.add(int(v))
            if not ns:
                continue
            if min(ns) < 3 and not _dir_clin(d):
                sev = "中等" if min(ns) <= 1 else "轻微"
                findings.append({
                    "dimension": "样本量与重复数",
                    "severity_hint": sev,
                    "location": _relpath(doc.get("file", ""), root),
                    "issue": f"qRT-PCR '{title}' 组复孔数 n={sorted(ns)} 低于默认每组 3 复孔"
                             f"（临床/动物样本检测可额外指定数量；当前文档未见临床/动物样本标记）",
                    "evidence": f"结果表 n 列取值 {sorted(ns)}",
                    "suggestion": "改为每组 3 个生物学重复；或如为临床/动物样本，在方法部分注明样本类型与复孔数",
                })
    # (b) qPCR 系合并 xlsx 矩阵 sheet 复孔行数
    for ss in parse_data.get("spreadsheets", []):
        fname = _basename(ss.get("file", ""))
        if not any(k in fname for k in _qpn):
            continue
        d = os.path.dirname(ss.get("file", ""))
        for sh in ss.get("sheets", []):
            data = sh.get("data") or []
            row2 = data[1] if len(data) > 1 else []
            if not row2 or str(row2[0]).strip() != "样本编号":
                continue
            reps = 0
            for row in data[2:]:
                if row and str(row[0]).strip():
                    reps += 1
                else:
                    break
            if reps and reps < 3 and not _dir_clin(d):
                sev = "中等" if reps <= 1 else "轻微"
                findings.append({
                    "dimension": "样本量与重复数",
                    "severity_hint": sev,
                    "location": _relpath(ss.get("file", ""), root),
                    "issue": f"qRT-PCR 系合并 xlsx '{fname}' 矩阵 sheet '{sh.get('name','')}' 每组仅 {reps} 复孔（默认 3 复孔）",
                    "evidence": f"样本编号行数 = {reps}",
                    "suggestion": "补足每组 3 个生物学重复；或如为临床/动物样本，注明样本类型与复孔数",
                })
                break
    return findings


# ---------- 15. mzML 结构（v11.17；v14.4 起 1.1.0 合规视为通过） ----------

def check_mzml_structure(parse_data: dict) -> list:
    """15. mzML 结构。

    v14.4（2026-11-08）口径修正：baogao 默认输出回退到严格 mzML 1.1.0 合规
    （<mzML> 根 + 根 cvList + run 包装 + scanList/chromatogramList），这是
    SeeMS / pwiz CLI / Skyline / XCMS 的目标格式。审核层不再把
    run/scanList/chromatogramList 判为"legacy 不可读"，改为：
    - 1.1.0 合规结构 → 仅复核 spectrumList count 一致性（错位 → 中等）；
    - 3.x 结构（indexedmzML / indexList）→ 复核 indexList 偏移指向（错位 → 中等）；
    - 同时出现 1.1.0 与 3.x 特征，或结构无法判定 → 中等。
    """
    findings = []
    root_dir = parse_data["root"]
    import xml.etree.ElementTree as ET

    def _loc(tag):
        return str(tag).split("}")[-1]

    for it in parse_data.get("others", []):
        fn = it.get("file", "")
        if not fn.lower().endswith(".mzml"):
            continue
        rel = _relpath(fn, root_dir)
        try:
            raw = open(fn, "rb").read()
            txt = raw.decode("utf-8", "ignore")
        except Exception as e:
            findings.append({
                "dimension": "I_原始数据可解析性(mzML)",
                "severity_hint": "中等",
                "location": rel,
                "issue": f"mzML 文件不可读：{e}",
                "evidence": "读取异常",
                "suggestion": "确认文件完整未被截断",
            })
            continue
        try:
            dom = ET.fromstring(txt)
        except Exception as e:
            findings.append({
                "dimension": "I_原始数据可解析性(mzML)",
                "severity_hint": "中等",
                "location": rel,
                "issue": f"mzML XML 不可解析：{type(e).__name__}",
                "evidence": str(e)[:120],
                "suggestion": "用 XML 解析器复验文件完整性",
            })
            continue

        is_110 = ("<mzML" in txt) and (
            ("<scanList" in txt) or ("<chromatogramList" in txt) or ("<run " in txt))
        is_3x = ("<indexedmzML" in txt) or ("<indexList" in txt)

        if is_110 and not is_3x:
            # v14.4：1.1.0 合规文件（SeeMS/pwiz 目标格式），复核 count 一致性
            sls = [e for e in dom.iter() if _loc(e.tag) == "spectrumList"]
            if sls:
                n_spec = len([e for e in sls[0] if _loc(e.tag) == "spectrum"])
                if sls[0].get("count") != str(n_spec):
                    findings.append({
                        "dimension": "I_原始数据可解析性(mzML结构)",
                        "severity_hint": "中等",
                        "location": rel,
                        "issue": f"mzML 1.1.0 spectrumList count={sls[0].get('count')} 与实际谱数 {n_spec} 不符",
                        "evidence": "spectrumList 属性与子元素数比对",
                        "suggestion": "修正 count 或补齐谱图",
                    })
            continue

        if is_3x:
            # 3.x 结构（显式请求场景）：复核 spectrumList count 与 indexList 偏移
            sls = [e for e in dom.iter() if _loc(e.tag) == "spectrumList"]
            if sls:
                n_spec = len([e for e in sls[0] if _loc(e.tag) == "spectrum"])
                if sls[0].get("count") != str(n_spec):
                    findings.append({
                        "dimension": "I_原始数据可解析性(mzML结构)",
                        "severity_hint": "中等",
                        "location": rel,
                        "issue": f"mzML spectrumList count={sls[0].get('count')} 与实际谱数 {n_spec} 不符",
                        "evidence": "spectrumList 属性与子元素数比对",
                        "suggestion": "修正 count 或补齐谱图",
                    })
            iio = [e for e in dom.iter() if _loc(e.tag) == "indexListOffset"]
            if iio and iio[0].text:
                try:
                    p = int(iio[0].text)
                    if raw[p:p + 10] != b"<indexList":
                        findings.append({
                            "dimension": "I_原始数据可解析性(mzML结构)",
                            "severity_hint": "中等",
                            "location": rel,
                            "issue": "mzML indexListOffset 未指向 <indexList 元素",
                            "evidence": f"offset={p} 处字节={raw[p:p+10]!r}",
                            "suggestion": "重建 indexList 偏移（mzml3x.write_mzml110 默认路径不再写扩展块；显式 3.x 场景重建）",
                        })
                except ValueError:
                    pass
            for ix in [e for e in dom.iter() if _loc(e.tag) == "index" and e.get("name") == "spectrum"]:
                for off in ix:
                    ref = off.get("idRef", "")
                    if off.text is None or not ref:
                        continue
                    try:
                        p = int(off.text)
                    except ValueError:
                        continue
                    esc = ref.replace("&", "&amp;").replace(">", "&gt;").replace('"', "&quot;")
                    tag = b'<spectrum id="' + esc.encode()
                    if raw[p:p + len(tag)] != tag:
                        findings.append({
                            "dimension": "I_原始数据可解析性(mzML结构)",
                            "severity_hint": "中等",
                            "location": rel,
                            "issue": f"mzML indexList 偏移错位：idRef={ref!r} @ {p} 未指向对应 <spectrum>",
                            "evidence": f"raw[{p}:{p+len(tag)}] != {tag[:40]!r}",
                            "suggestion": "重建 indexList（序列化后按字节定位各谱）",
                        })
                        break
    return findings


# ---------- P. 结果生物学逻辑合理性（启发式候选） ----------

# 常见内参基因（用于 P1 识别内参行；仅取高辨识度 token，避免与靶基因撞名误报）
_REF_GENE_TOKENS = (
    "gapdh", "actb", "actin", "β-actin", "beta-actin", "18s", "28s",
    "ubc", "hprt", "tbp", "rpl13a", "eef1a", "ef1a", "gusb", "nppb", "b2m",
)


def _norm_token(s) -> str:
    """NFKC + 小写归一化（与 check_qPCR_ddct 的列头识别口径一致）"""
    import unicodedata
    return unicodedata.normalize("NFKC", str(s)).lower().strip()


def _is_ref_gene(label) -> bool:
    t = _norm_token(label)
    return any(tok in t for tok in _REF_GENE_TOKENS)


def _classify_group(label) -> str:
    """分组语义分类：'oe'（过表达系）/'kd'（敲低/沉默/抑制系）/'ctrl'（对照系）/''。
    取标签去尾部编号后的核心 token 匹配，中文组名走关键词。"""
    s = _norm_token(label)
    if not s:
        return ""
    core = re.sub(r"[\-\s_]*\d+(st|nd|rd|th)?$", "", s).rstrip("组")
    if core in ("oe", "overexp", "overexpress", "overexpression", "gain") or "过表达" in s or "过表" in s:
        return "oe"
    if core in ("kd", "knockdown", "knock-down", "silence", "silenced", "silent",
                "si", "shrna", "shrn", "inh", "inhibit") or "敲低" in s or "沉默" in s or "抑制" in s:
        return "kd"
    if core in ("nc", "ctrl", "control", "ctl", "normal", "vehicle", "untreated", "blank") \
            or "对照" in s or "空白" in s:
        return "ctrl"
    return ""


def check_andi_cdf_compliance(parse_data: dict) -> list:
    """16. ANDI/AIA .CDF 规范符合性（v11.22）。

    背景：仅"scipy 能打开 netCDF"不等于通用 CDF 读取器能读。参考读取器
    （chromConverter / OpenChrom / pwiz 系）见到 `ordinate_values` 即判定为色谱
    数据，随后按 `actual_delay_time` + `actual_sampling_interval`（或
    `actual_run_time_length`）重建保留时间轴；取不到即读取失败（如
    `[ReaderFail] don't know how to read ...CDF`）。

    判据：
      · 缺 ordinate_values → 严重（非 ANDI 色谱文件）
      · 缺 actual_delay_time，或 actual_sampling_interval 与 actual_run_time_length
        均缺 → 严重（读取器无法重建保留时间轴）
      · 缺全局属性 retention_unit → 严重（读取器按默认单位折算，易致 60 倍量纲错误）
      · 同时含 mass_values 与 ordinate_values → 中等（易被误判为质谱数据）
      · 缺 dataset_completeness / experiment_date_time_stamp → 轻微
    """
    findings = []
    root_dir = parse_data["root"]
    try:
        from scipy.io import netcdf_file
    except Exception:
        return findings

    for it in parse_data.get("others", []):
        fn = it.get("file", "")
        if not fn.lower().endswith(".cdf"):
            continue
        rel = _relpath(fn, root_dir)
        try:
            nc = netcdf_file(fn, "r", mmap=False)
        except Exception as e:
            findings.append({
                "dimension": "I_原始数据可解析性(CDF)",
                "severity_hint": "严重",
                "location": rel,
                "issue": f".CDF 无法作为 netCDF 打开：{type(e).__name__}",
                "evidence": str(e)[:120],
                "suggestion": "确认文件为完整 netCDF（魔数 CDF\\x01/\\x02）且未被截断",
            })
            continue
        try:
            gattrs = set(nc._attributes.keys())
            gvars = set(nc.variables.keys())
        finally:
            nc.close()

        if "ordinate_values" not in gvars:
            findings.append({
                "dimension": "I_原始数据可解析性(CDF)",
                "severity_hint": "严重",
                "location": rel,
                "issue": ".CDF 缺 ANDI/AIA 色谱核心变量 ordinate_values，通用 CDF 读取器无法识别为色谱数据",
                "evidence": f"现有变量：{sorted(gvars)}",
                "suggestion": "按 ANDI/AIA（ASTM E1947）色谱变体重写：写入 ordinate_values 信号数组",
            })
            continue

        missing_axis = []
        if "actual_delay_time" not in gvars:
            missing_axis.append("actual_delay_time")
        if not any(v in gvars for v in ("actual_sampling_interval",
                                        "actual_run_time_length")):
            missing_axis.append("actual_sampling_interval 或 actual_run_time_length")
        if missing_axis:
            findings.append({
                "dimension": "I_原始数据可解析性(CDF)",
                "severity_hint": "严重",
                "location": rel,
                "issue": f".CDF 缺保留时间轴重建所需变量：{missing_axis}；"
                         f"通用读取器在识别到 ordinate_values 后会直接读取失败"
                         f"（如 [ReaderFail] don't know how to read ...CDF）",
                "evidence": f"现有变量：{sorted(gvars)}",
                "suggestion": "补 actual_delay_time 与 actual_sampling_interval（秒）；"
                              "变量名不可用 actual_interval 代替（非规范名）",
            })

        if "retention_unit" not in gattrs:
            findings.append({
                "dimension": "I_原始数据可解析性(CDF)",
                "severity_hint": "严重",
                "location": rel,
                "issue": ".CDF 缺全局属性 retention_unit；读取器按缺省单位折算保留时间，"
                         "数值为秒而按分钟采用时会产生 60 倍量纲错误（且不报错）",
                "evidence": f"现有全局属性：{sorted(gattrs)}",
                "suggestion": "声明 retention_unit（与本文件数值单位一致，如 'Seconds'）",
            })

        if "mass_values" in gvars:
            findings.append({
                "dimension": "I_原始数据可解析性(CDF)",
                "severity_hint": "中等",
                "location": rel,
                "issue": ".CDF 同时含 mass_values 与 ordinate_values；mass_values 语义为质荷比（MS 专用），"
                         "色谱文件写入该变量易被误判为质谱数据",
                "evidence": f"变量：{sorted(gvars)}",
                "suggestion": "色谱文件不写 mass_values；保留时间用 scan_acquisition_time 承载",
            })

        miss_meta = [a for a in ("dataset_completeness", "experiment_date_time_stamp")
                     if a not in gattrs]
        if miss_meta:
            findings.append({
                "dimension": "I_原始数据可解析性(CDF元数据)",
                "severity_hint": "轻微",
                "location": rel,
                "issue": f".CDF 缺 ANDI/AIA 建议全局属性：{miss_meta}",
                "evidence": f"现有全局属性：{sorted(gattrs)}",
                "suggestion": "补齐标准必需元数据（dataset_completeness='C1'、"
                              "experiment_date_time_stamp=YYYYMMDDHHMMSS 等）",
            })
    return findings


def check_biological_plausibility(parse_data: dict) -> list:
    """P. 结果生物学逻辑合理性启发式（全部为候选发现，agent 须按
    references/biological_plausibility_checklist.md §〇 三原则复核定级后才入台账）。

    P1: qPCR 系表内参行 ΔΔCT 应 ≈0（ΔΔCt 法自校准），|ΔΔCT|>0.5 → 中等候选
    P2: 相对表达（RQ）表同时含 OE/KD/对照 组时：
        双侧反向（OE 组均值 <0.8 且 KD 组均值 >1.2）→ 严重候选（疑似分组标签互换/数据串列）
        单侧反向 → 中等候选；对照均值偏离 1（<0.5 或 >2.5）时基线假设不成立，跳过
    P3: sheet 名含「归一化/标准化」的 WB 定量值 >50% 落在 [0.1, 10] 之外 → 中等候选
    """
    findings = []
    root = parse_data["root"]
    for s in parse_data["spreadsheets"]:
        if s["type"] != "xlsx":
            continue
        rel = _relpath(s["file"], root)
        for sh in s["sheets"]:
            data = sh["data"]
            if len(data) < 4:
                continue
            header = data[0]
            hnorm = [_norm_token(h) for h in header]
            rows = data[1:]
            shname = str(sh["name"] or "")

            # ---- P3 WB 归一化/标准化值范围 ----
            if "归一化" in shname or "标准化" in shname:
                vals = []
                for row in rows:
                    for c in row:
                        fv = _to_float(c)
                        if fv is not None:
                            vals.append(fv)
                if len(vals) >= 8:
                    bad = [v for v in vals if v < 0.1 or v > 10.0]
                    if len(bad) / len(vals) > 0.5:
                        findings.append({
                            "dimension": "P_结果生物学逻辑合理性",
                            "severity_hint": "中等",
                            "location": f"{rel} Sheet '{shname}'",
                            "issue": f"候选发现（生物学逻辑启发式 P3）：归一化值越界 [0.1,10] 比例 {len(bad)}/{len(vals)}（>50%），示例 {bad[0]:.4g}",
                            "evidence": f"Sheet '{shname}' 数值示例 {vals[:3]}",
                            "suggestion": "疑蛋白上样量或内参表达存疑，建议复核上样/曝光/内参选择；agent 按 biological_plausibility_checklist.md §〇 复核后入台账",
                        })

            # ---- 列识别：RQ / ΔΔCT（口径同 check_qPCR_ddct） ----
            rq_col = ddct_col = None
            for ci, h in enumerate(hnorm):
                if not h:
                    continue
                if "rq" in h:
                    rq_col = ci
                if h in ("δδct", "ddct", "δ δct"):
                    ddct_col = ci

            # ---- P1 内参行 ΔΔCT 自校准 ----
            if ddct_col is not None:
                ref_bad = []
                for row in rows:
                    label = str(row[0]) if row and row[0] else ""
                    if not label or _to_float(label) is not None:
                        continue
                    if _is_ref_gene(label):
                        dd = _to_float(row[ddct_col]) if len(row) > ddct_col else None
                        if dd is not None and abs(dd) > 0.5:
                            ref_bad.append((label.strip(), dd))
                if ref_bad:
                    findings.append({
                        "dimension": "P_结果生物学逻辑合理性",
                        "severity_hint": "中等",
                        "location": f"{rel} Sheet '{shname}'",
                        "issue": f"候选发现（生物学逻辑启发式 P1）：内参基因行 ΔΔCT 偏离 0（{ref_bad[0][0]} ΔΔCT={ref_bad[0][1]:.2f}，共 {len(ref_bad)} 行 >0.5）",
                        "evidence": "ΔΔCt 法下内参自校准应 ≈0，偏差提示内参选择/稳定性或计算逻辑问题",
                        "suggestion": "验证内参基因稳定性（geNorm）或更换内参，并复核 ΔΔCT 校准方法；agent 复核后入台账",
                    })

            # ---- P2 OE/KD 方向一致性 ----
            if rq_col is not None:
                groups = {"oe": [], "kd": [], "ctrl": []}
                for row in rows:
                    label = ""
                    for ci in range(min(3, len(row))):
                        c = row[ci]
                        if c is not None and _to_float(c) is None and str(c).strip():
                            label = str(c).strip()
                            break
                    if not label:
                        continue
                    g = _classify_group(label)
                    if not g:
                        continue
                    rq = _to_float(row[rq_col]) if len(row) > rq_col else None
                    if rq is None or rq <= 0:
                        continue
                    groups[g].append((label, rq))
                if len(groups["oe"]) >= 2 and len(groups["kd"]) >= 2 and groups["ctrl"]:
                    oe_mean = sum(v for _, v in groups["oe"]) / len(groups["oe"])
                    kd_mean = sum(v for _, v in groups["kd"]) / len(groups["kd"])
                    ctrl_mean = sum(v for _, v in groups["ctrl"]) / len(groups["ctrl"])
                    if not (0.5 <= ctrl_mean <= 2.5):
                        continue  # 对照基线偏离 1，方向基准不成立，跳过（避免误报）
                    oe_inv = oe_mean < 0.8
                    kd_inv = kd_mean > 1.2
                    if oe_inv and kd_inv:
                        sev, desc = "严重", "OE 组与 KD 组同时反向（疑似分组标签互换/数据串列）"
                    elif oe_inv or kd_inv:
                        sev, desc = "中等", "OE/KD 组之一方向反向"
                    else:
                        sev, desc = None, None
                    if sev:
                        findings.append({
                            "dimension": "P_结果生物学逻辑合理性",
                            "severity_hint": sev,
                            "location": f"{rel} Sheet '{shname}'",
                            "issue": f"候选发现（生物学逻辑启发式 P2）：{desc}——OE 组 RQ 均值 {oe_mean:.2f}（期望 ≥1）、KD 组 RQ 均值 {kd_mean:.2f}（期望 <1）、对照均值 {ctrl_mean:.2f}",
                            "evidence": f"OE 行 {groups['oe'][:2]}；KD 行 {groups['kd'][:2]}",
                            "suggestion": "确认系真实科学发现（假说被推翻）还是分组标签互换/数据串列；agent 按 biological_plausibility_checklist.md §〇 复核后入台账",
                        })
    return findings


# ---------- 主入口 ----------

def run_all_checks(parse_data: dict) -> list:
    """运行所有自动核对，返回候选问题列表"""
    findings = []
    checks = [
        check_naming_consistency,
        check_text_data_contradiction,
        check_wb_ratio,
        check_qPCR_ddct,
        check_polysome_pm,
        check_statistics,
        check_units,
        check_terminology,
        check_filenames,
        check_method_template_pollution,
        check_survival_stats,
        check_standard_curve_r2,
        check_merged_xlsx_integrity,
        check_qpcr_replicate_count,
        check_flow_cytometry,
        check_mzml_structure,
        check_andi_cdf_compliance,
        check_biological_plausibility,
    ]
    for chk in checks:
        try:
            findings.extend(chk(parse_data))
        except Exception as e:
            findings.append({
                "dimension": "脚本错误",
                "severity_hint": "轻微",
                "location": chk.__name__,
                "issue": f"核对函数异常：{type(e).__name__}: {e}",
                "evidence": "",
                "suggestion": "检查脚本与数据格式",
            })
    # 去重（同 dimension+location+issue）
    seen = set()
    unique = []
    for f in findings:
        key = (f["dimension"], f["location"], f["issue"])
        if key not in seen:
            seen.add(key)
            unique.append(f)
    return unique


def main():
    ap = argparse.ArgumentParser(description="实验报告审核：交叉核对引擎")
    ap.add_argument("parse_json", help="audit_parse.py 输出的 JSON 路径")
    ap.add_argument("--json", default=None, help="候选问题 JSON 输出路径")
    args = ap.parse_args()

    with open(args.parse_json, "r", encoding="utf-8") as f:
        parse_data = json.load(f)

    findings = run_all_checks(parse_data)
    print(f"共发现 {len(findings)} 条候选问题")
    print("=" * 70)
    for i, f in enumerate(findings, 1):
        print(f"\n[{i}] {f['dimension']} ({f['severity_hint']})")
        print(f"    位置: {f['location']}")
        print(f"    问题: {f['issue']}")
        print(f"    依据: {f['evidence'][:120]}")
        print(f"    建议: {f['suggestion']}")

    if args.json:
        os.makedirs(os.path.dirname(args.json), exist_ok=True)
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(findings, f, ensure_ascii=False, indent=2)
        print(f"\n候选问题 JSON 已保存：{args.json}")
    return findings


if __name__ == "__main__":
    main()

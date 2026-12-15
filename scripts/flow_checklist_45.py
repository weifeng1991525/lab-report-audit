# -*- coding: utf-8 -*-
"""流式专家清单 Step 4.5 综合核查（可复用版，v11.16）。

用法:
    python flow_checklist_45.py <Output根目录> [关键词过滤] [--total N]

- 自动发现根目录下含 圈门结果汇总.csv + fcs/ + 圈门结果.wsp 的"流式分析" folder（可用关键词过滤）。
- FCS 解析按 FCS3.1 文本段（$TOT/$PAR/$DATE/$BTIM/$ETIM，无 $ENDANALYSIS 假设）。
- .wsp / .pzfx 先嗅探容器格式（PK=zip / <?xml=XML / 其他），再解析。
- pzfx 数值对账：凋亡 panel 存逐样本总凋亡（早+晚，4 位小数），与 CSV 逐样本和 ±0.01 匹配；
  分型/摄取型 panel（CSV 无 early/late_apoptotic）自动跳过（ref=SKIPPED，非缺陷）。
- 检查项：CSV 分母口径 / 圈门链单调 / 四象限守恒(仅凋亡 panel) / xlsx 含 CSV 数值 / FCS $TOT+数据段+时间戳 /
  WSP DataSet uri 指向真实 FCS / WSP staging 残留 / WSP uri 归一化(生成机路径残留) / pzfx=CSV / SVG 轴标+UTF-8 /
  跨实验 FCS MD5 全异 / 首事件值互异。
- v11.16 变更：
  * --total N：根事件数可配置（默认 150000 铁律；混合批次包用 0 关闭 $TOT 固定值断言，只查数据段尺寸）。
  * 四象限守恒仅在 CSV 含 early/late_apoptotic 时执行（分型/摄取 panel 无凋亡象限，跳过不误报）。
  * pzfx 对账无凋亡键时标 SKIPPED（PASS），不再一律 FAIL(NEITHER)。
  * WSP uri 解码后与交付目录 fcs/ 文件名做归一化比对：uri 全部缺失且解码前缀为生成机/暂存路径
    （workspace/、_staging、akk_output、绝对 E:/ 与包内相对路径不符等）→ 记 J_溯源 FAIL（staging 残留）。
输出 PASS/FAIL 汇总；全部通过 exit 0。
"""
import argparse
import csv, glob, hashlib, os, re, struct, sys
import openpyxl
from urllib.parse import unquote

DEFAULT_EXPECTED_TOT = 150000  # 铁律：根事件分母（默认）


def sniff_container(path):
    """容器格式嗅探：'zip' | 'xml' | 'other'（前 4 字节 + 文本头）。"""
    head = open(path, "rb").read(64)
    if head[:4] == b"PK\x03\x04":
        return "zip"
    if head.lstrip()[:5] == b"<?xml" or b"<GraphPadPrismFile" in head or b"<Workspace" in head:
        return "xml"
    return "other"


def fcs_meta(path):
    """FCS3.1: 64B头+256B主头+64B布局+文本数据段($TOT/$PAR/$DATE...)+二进制数据(float32)。
    返回 (tot, n_par, size_ok, bin_off, has_datetime)；bin_off 为二进制数据段起点（=len-TOT×PAR×4）。"""
    b = open(path, "rb").read()
    seg = b[384:2048].decode("latin1", "ignore")
    m_tot = re.search(r"\$TOT/(\d+)", seg)
    m_par = re.search(r"\$PAR/(\d+)", seg)
    tot = int(m_tot.group(1)) if m_tot else None
    par = int(m_par.group(1)) if m_par else None
    has_dt = all(k in seg for k in ("$DATE", "$BTIM", "$ETIM"))
    if tot is None or par is None:
        return tot, par, False, None, has_dt
    data_len = tot * par * 4
    bin_off = len(b) - data_len
    size_ok = data_len > 0 and 0 <= bin_off <= len(b)
    return tot, par, size_ok, bin_off, has_dt


def decode_wsp_uri(u):
    """'file:/E:/...' 或 'file:///E:/...' → 本地路径（URL 百分号解码）。
    无 file: 前缀的 uri（相对/裸路径，如 workspace/...）按原样解码返回。"""
    if u.startswith("file:"):
        local = unquote(u[len("file:"):])
        return local.lstrip("/").replace("/", os.sep)
    return unquote(u).replace("/", os.sep)


# v11.16: 生成机/暂存路径前缀（uri 归一化检查——这些前缀出现在交付 WSP 中即 staging 残留）
_STAGING_URI_PREFIXES = (
    "workspace/", "Workspace/", "workspace\\", "Workspace\\",
    "_flow_staging", "_staging", "akk_output", "/tmp/", "tmp/",
)


def wsp_uri_anomaly(uri, fcs_basenames):
    """v11.16: WSP DataSet uri 归一化检查。
    返回 (问题描述, 级别) 或 (None, None)：
    - uri 路径前缀命中 staging 模式（workspace/、akk_output、_flow_staging 等）→ 一律 severe
      （生成机路径残留，即使 basename 与交付 fcs/ 同名——staging 前缀本身即溯源断裂证据）
    - 仅 basename 不在交付 fcs/ 目录（前缀正常）→ mild（可解析性存疑）
    说明：basename 匹配不再作为 early-return 豁免——staging 前缀命中即 severe。"""
    local = decode_wsp_uri(uri)
    bn = os.path.basename(local)
    joined = local.replace(os.sep, "/")
    for p in _STAGING_URI_PREFIXES:
        rp = p.rstrip("/")
        if joined.startswith(rp) or ("/" + rp) in joined:
            return (f"uri 指向生成机/暂存路径（basename {bn}"
                    f"{'，与交付 fcs/ 同名' if bn in fcs_basenames else '，不在交付 fcs/'}"
                    f"，前缀命中 staging 模式）"), "severe"
    if bn not in fcs_basenames:
        return f"uri basename {bn} 不在交付 fcs/ 目录", "mild"
    return None, None


results = []


def rec(item, ok, detail=""):
    results.append((item, ok, detail))
    print(f"  [{'PASS' if ok else 'FAIL'}] {item}" + (f" | {detail}" if detail else ""))


def check_assay(tag, base, expected_tot=DEFAULT_EXPECTED_TOT):
    print(f"\n== {tag}: {os.path.basename(base)} ==")
    # --- CSV：分母口径 / 单调链 / 四象限守恒（仅凋亡 panel）---
    csv_rows = list(csv.DictReader(open(os.path.join(base, "圈门结果汇总.csv"), encoding="utf-8-sig")))
    root_counts, pops = {}, {}
    for r in csv_rows:
        key = (r["组别"], r["重复号"])
        root_counts.setdefault(key, {})[r["群体"]] = int(r["事件数"])
        pops.setdefault(key, {})[r["群体"]] = float(r["占根事件百分比"])
    # v11.16: 分母口径——expected_tot=0 时按 CSV intact 行反推根事件（混合批次包），否则固定断言
    tot_for_check = expected_tot
    if expected_tot == 0:
        intact = [v.get("intact") for v in root_counts.values() if v.get("intact")]
        tot_for_check = max(intact) if intact else 0
        if tot_for_check:
            print(f"  [info] 未指定根事件数，按 CSV intact 反推根事件={tot_for_check}")
    ok_root, bad_root = True, []
    for k, pv in root_counts.items():
        for pop, n in pv.items():
            if tot_for_check and abs(n / tot_for_check * 100 - pops[k][pop]) > 0.05:
                ok_root, bad_root = False, (k, pop, n, round(pops[k][pop], 3))
    rec(f"{tag} CSV 占根% 分母={tot_for_check}(根事件)", ok_root, str(bad_root[:2])[:80])
    mono_ok = True
    for k, v in root_counts.items():
        chain = [v.get("intact", 0), v.get("singlet", 0)] + [
            v.get(p, 0) for p in ("viable", "early_apoptotic", "late_apoptotic", "necrotic") if p in v]
        for a, b2 in zip(chain, chain[1:]):
            if b2 > a:
                mono_ok = False
    rec(f"{tag} 圈门链单调递减", mono_ok)
    # v11.16: 四象限守恒仅对含凋亡象限键的 panel 执行（分型/摄取 panel 无 early/late_apoptotic）
    has_apopt = any("early_apoptotic" in v for v in root_counts.values())
    if has_apopt:
        quad_ok, quad_bad = True, []
        for k, v in root_counts.items():
            s = v.get("singlet")
            tot = sum(v.get(p, 0) for p in ("viable", "early_apoptotic", "late_apoptotic", "necrotic"))
            if s and abs(tot - s) / s > 0.005:
                quad_ok, quad_bad = False, (k, tot, s)
        rec(f"{tag} 四象限守恒(±0.5%)", quad_ok, str(quad_bad)[:80])
    else:
        print(f"  [skip] {tag} 四象限守恒 | 非凋亡 panel（CSV 无 early/late_apoptotic），跳过")

    # --- xlsx 含 CSV 数值（抽查）---
    xw = openpyxl.load_workbook(os.path.join(base, "流式细胞术数据.xlsx"), data_only=True)
    sample_keys = list(root_counts.items())[:3]
    found = 0
    for sn in xw.sheetnames:
        ws = xw[sn]
        vals = {int(c) for row in ws.iter_rows(values_only=True) for c in row if isinstance(c, (int, float))}
        for (g, rep), pops_ in sample_keys:
            for p, n in pops_.items():
                if n in vals:
                    found += 1
        if found >= 2:
            break
    rec(f"{tag} xlsx 含 CSV 数值(抽查)", found >= 2, f"sheet={xw.sheetnames}")

    # --- FCS（FCS3.1 文本段）---
    fcs_list = sorted(glob.glob(os.path.join(base, "fcs", "*.fcs")))
    ok_tot, detail, all_dt = True, [], True
    fcs_md5s, first_evts = [], []
    for f in fcs_list:
        tot, n_par, size_ok, bin_off, has_dt = fcs_meta(f)
        fcs_md5s.append(hashlib.md5(open(f, "rb").read()).hexdigest())
        if (expected_tot and tot != expected_tot) or not size_ok:
            ok_tot = False
            detail.append(f"{os.path.basename(f)}:tot={tot},size_ok={size_ok}")
        all_dt = all_dt and has_dt
        if size_ok and bin_off is not None:
            b = open(f, "rb").read()
            first_evts.append(round(struct.unpack(">f", b[bin_off:bin_off + 4])[0], 6))
    tot_label = expected_tot if expected_tot else "any"
    rec(f"{tag} FCS $TOT={tot_label} 且数据段=TOT×PAR×4", ok_tot and len(fcs_list) > 0,
        f"n_fcs={len(fcs_list)} " + ";".join(detail)[:100])
    rec(f"{tag} FCS $DATE/$BTIM/$ETIM 存在", all_dt)

    # --- WSP（容器嗅探：XML FlowJo 工作区，DataSet uri → 真实 FCS）---
    wsp = os.path.join(base, "圈门结果.wsp")
    fcs_basenames = {os.path.basename(f) for f in fcs_list}
    if os.path.exists(wsp):
        fmt = sniff_container(wsp)
        if fmt == "xml":
            ws = open(wsp, "rb").read().decode("utf-8", "replace")
            uris = re.findall(r'DataSet\s+uri="([^"]+)"', ws)
            ok_uri, bad_uri = True, []
            for u in uris:
                if not os.path.exists(decode_wsp_uri(u)):
                    ok_uri, bad_uri = False, (u[:70],)
            rec(f"{tag} WSP(XML) DataSet uri 指向真实 FCS", ok_uri and len(uris) > 0,
                f"n_uri={len(uris)} missing={bad_uri[:2]}")
            # v11.16: uri 归一化检查——basename 与交付 fcs/ 对照 + staging 前缀识别
            staging_hits, mild_hits = [], []
            for u in uris:
                msg, lvl = wsp_uri_anomaly(u, fcs_basenames)
                if msg:
                    (staging_hits if lvl == "severe" else mild_hits).append(msg[:80])
            rec(f"{tag} WSP uri 已归一化（无生成机/staging 路径残留）",
                not staging_hits and not mild_hits,
                ("staging:" + ";".join(staging_hits[:2]) if staging_hits
                 else ("basename缺失:" + ";".join(mild_hits[:2]) if mild_hits else "")))
            rec(f"{tag} WSP 无 staging 路径残留", "_flow_staging" not in ws)
        else:
            # zip 容器（旧版 FlowJo 打包格式）：解包核对内部 fcs 映射
            import zipfile
            zf = zipfile.ZipFile(wsp)
            fcs_refs = [n for n in zf.namelist() if n.lower().endswith(".fcs")]
            ok = fcs_refs and any(os.path.exists(os.path.join(base, "fcs", os.path.basename(r))) for r in fcs_refs)
            rec(f"{tag} WSP(zip) 内 fcs 映射", ok, f"fcs_refs={len(fcs_refs)}")
            rec(f"{tag} WSP 无 staging 路径残留", not any("_flow_staging" in n for n in zf.namelist()))
    else:
        rec(f"{tag} WSP 存在", False)

    # --- pzfx（容器嗅探：XML GraphPadPrismFile；凋亡 panel 存逐样本总凋亡，与 CSV 逐样本和 ±0.01）---
    pzf = os.path.join(base, "流式Prism数据.pzfx")
    if os.path.exists(pzf):
        s = open(pzf, "rb").read().decode("utf-8", "ignore")
        pz_nums = [float(x) for x in re.findall(r"<Number>([\d.+-]+)</Number>", s)]
        if not pz_nums:
            pz_nums = [float(x) for x in re.findall(r">\s*(\d+\.\d+)\s*<", s)]
        # v11.16: 分型/摄取 panel（无 early/late_apoptotic）无凋亡基准 → 跳过（PASS），不再一律 FAIL(NEITHER)
        has_apopt_pz = any("early_apoptotic" in pops[k] for k in root_counts)
        if has_apopt_pz:
            tot_el, tot_eln = [], []
            for k in root_counts:
                pcts = pops[k]
                if "early_apoptotic" in pcts and "late_apoptotic" in pcts:
                    tot_el.append(pcts["early_apoptotic"] + pcts["late_apoptotic"])
                    tot_eln.append(tot_el[-1] + pcts.get("necrotic", 0.0))
            ref = tot_el if all(any(abs(x - y) <= 0.01 for y in tot_el) for x in pz_nums) else \
                  (tot_eln if all(any(abs(x - y) <= 0.01 for y in tot_eln) for x in pz_nums) else [])
            ok_pz = len(pz_nums) > 0 and len(ref) == len(pz_nums) and all(
                any(abs(x - y) <= 0.01 for y in ref) for x in pz_nums)
            rec(f"{tag} pzfx(XML) 数值=CSV 逐样本总凋亡(±0.01)", ok_pz,
                f"n_pz={len(pz_nums)} ref={'e+l' if ref is tot_el else ('e+l+n' if ref is tot_eln else 'NEITHER')}")
        else:
            rec(f"{tag} pzfx(XML) 存在且可读（非凋亡 panel，跳过数值对账）", len(pz_nums) > 0,
                f"n_pz={len(pz_nums)} ref=SKIPPED(无 early/late_apoptotic 基准)")

    # --- SVG 轴标 + UTF-8 ---
    svgs = glob.glob(os.path.join(base, "figures", "*.svg"))
    svg_ok = len(svgs) > 0
    for sv in svgs[:2]:
        t = open(sv, encoding="utf-8", errors="replace").read()
        if "FSC" not in t:
            svg_ok = False
        if "\ufffd" in t:
            svg_ok = False
    rec(f"{tag} SVG 轴标+UTF8", svg_ok, f"n_svg={len(svgs)}")
    return fcs_md5s, first_evts


def main():
    ap = argparse.ArgumentParser(description="流式专家清单 Step 4.5 综合核查")
    ap.add_argument("root", help="Output 根目录")
    ap.add_argument("kw", nargs="?", default="", help="关键词过滤（可选）")
    ap.add_argument("--total", type=int, default=DEFAULT_EXPECTED_TOT,
                    help=f"根事件数（默认 {DEFAULT_EXPECTED_TOT}；设 0 关闭 $TOT 固定值断言，"
                         "改按 CSV intact 行反推根事件，适用于混合批次包）")
    args = ap.parse_args()
    root = os.path.abspath(args.root)
    kw = args.kw
    found = []
    for d in sorted(glob.glob(os.path.join(root, "**", "*流式分析"), recursive=True)):
        if not (os.path.exists(os.path.join(d, "圈门结果汇总.csv"))
                and os.path.exists(os.path.join(d, "fcs"))
                and os.path.exists(os.path.join(d, "圈门结果.wsp"))):
            continue
        rel = os.path.relpath(d, root)
        if kw and kw not in rel:
            continue
        found.append(rel)
    if not found:
        print("未发现流式分析 folder（圈门结果汇总.csv + fcs/ + 圈门结果.wsp）")
        sys.exit(2)

    all_md5, all_first = [], []
    for rel in found:
        base = os.path.join(root, rel)
        tag = rel.split(os.sep)[0][:4].lstrip("0") or rel.split(os.sep)[0]
        md5s, firsts = check_assay(f"exp{tag}", base, expected_tot=args.total)
        all_md5 += md5s
        all_first += firsts

    rec("跨实验 FCS MD5 全异", len(set(all_md5)) == len(all_md5), f"n={len(all_md5)} uniq={len(set(all_md5))}")
    rec("FCS 首事件值互异(抽样)", len(set(all_first)) >= 4, f"uniq_first={len(set(all_first))}")

    fails = [r for r in results if not r[1]]
    print(f"\n===== 汇总: {len(results) - len(fails)}/{len(results)} PASS =====")
    for it, ok, d in fails:
        print("  FAIL:", it, "|", d[:100])
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()

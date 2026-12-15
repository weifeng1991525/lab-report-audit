#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_unpack.py — 实验报告审核技能：解压与编码处理

功能：
1. 解压 .zip（处理中文文件名 GBK/UTF-8 自动解码）
2. 输出目录树
3. 识别噪声文件（~$ 临时文件、Thumbs.db、.DS_Store）
4. 输出结构化 JSON 供后续解析

用法：
    python audit_unpack.py <压缩包或目录> [--outdir <解压目标目录>] [--json <输出json路径>]

依赖：仅标准库 zipfile/os/shutil/json/argparse
"""
import argparse
import json
import os
import shutil
import sys
import zipfile
from pathlib import Path


NOISE_FILES = {"thumbs.db", ".ds_store", "desktop.ini"}
NOISE_PREFIXES = ("~$",)


def decode_zip_name(raw: str) -> str:
    """zip 默认把非 ASCII 文件名存为 cp437；原始多为 GBK，回退 UTF-8。"""
    try:
        return raw.encode("cp437").decode("gbk")
    except Exception:
        try:
            return raw.encode("cp437").decode("utf-8")
        except Exception:
            return raw


def is_noise(name: str) -> bool:
    base = os.path.basename(name)
    low = base.lower()
    if low in NOISE_FILES:
        return True
    if any(base.startswith(p) for p in NOISE_PREFIXES):
        return True
    return False


def extract_zip(src: str, dst: str) -> list:
    """解压 zip，返回 [(相对路径, 是否噪声, 是否目录), ...]"""
    if os.path.exists(dst):
        shutil.rmtree(dst)
    os.makedirs(dst, exist_ok=True)
    entries = []
    with zipfile.ZipFile(src) as z:
        for info in z.infolist():
            name = decode_zip_name(info.filename).replace("\\", "/")
            target = os.path.join(dst, name)
            noise = is_noise(name)
            if name.endswith("/"):
                os.makedirs(target, exist_ok=True)
                entries.append({"path": name, "is_dir": True, "is_noise": noise})
                continue
            os.makedirs(os.path.dirname(target), exist_ok=True)
            with z.open(info) as fsrc, open(target, "wb") as fdst:
                shutil.copyfileobj(fsrc, fdst)
            entries.append({"path": name, "is_dir": False, "is_noise": noise,
                            "size": os.path.getsize(target)})
    return entries


def walk_dir(root: str) -> list:
    """遍历已解压目录，返回条目列表"""
    entries = []
    for dirpath, dirnames, filenames in os.walk(root):
        for d in dirnames:
            rel = os.path.relpath(os.path.join(dirpath, d), root).replace("\\", "/") + "/"
            entries.append({"path": rel, "is_dir": True, "is_noise": is_noise(d)})
        for f in filenames:
            rel = os.path.relpath(os.path.join(dirpath, f), root).replace("\\", "/")
            entries.append({"path": rel, "is_dir": False, "is_noise": is_noise(f),
                            "size": os.path.getsize(os.path.join(dirpath, f))})
    entries.sort(key=lambda x: x["path"])
    return entries


def print_tree(entries: list, max_lines: int = 200):
    """打印目录树（前 max_lines 行）"""
    print("=" * 70)
    print("目录结构（共 %d 条目）" % len(entries))
    print("=" * 70)
    shown = 0
    for e in entries:
        if shown >= max_lines:
            print("...（剩余 %d 条目省略）" % (len(entries) - shown))
            break
        prefix = "[DIR] " if e["is_dir"] else "      "
        noise = "  (噪声)" if e.get("is_noise") else ""
        size = ("  %d B" % e["size"]) if "size" in e else ""
        print(f"{prefix}{e['path']}{noise}{size}")
        shown += 1


def summarize(entries: list) -> dict:
    """汇总统计"""
    files = [e for e in entries if not e["is_dir"]]
    by_ext = {}
    for e in files:
        ext = os.path.splitext(e["path"])[1].lower()
        by_ext[ext] = by_ext.get(ext, 0) + 1
    noise = [e for e in entries if e.get("is_noise")]
    return {
        "total_entries": len(entries),
        "total_files": len(files),
        "noise_files": len(noise),
        "by_extension": by_ext,
        "noise_list": [e["path"] for e in noise],
    }


def main():
    ap = argparse.ArgumentParser(description="实验报告审核：解压与编码处理")
    ap.add_argument("src", help="压缩包路径或已解压目录")
    ap.add_argument("--outdir", default="/workspace/report_extract",
                    help="解压目标目录（默认 /workspace/report_extract）")
    ap.add_argument("--json", default=None, help="结构化 JSON 输出路径")
    args = ap.parse_args()

    src = args.src
    if os.path.isdir(src):
        print(f"输入为已解压目录：{src}")
        entries = walk_dir(src)
        root = src
    elif src.lower().endswith(".zip"):
        print(f"解压 zip：{src} -> {args.outdir}")
        entries = extract_zip(src, args.outdir)
        root = args.outdir
    else:
        print(f"错误：不支持的输入 {src}（仅支持 .zip 或目录）", file=sys.stderr)
        sys.exit(1)

    print_tree(entries)
    summary = summarize(entries)
    print()
    print("=" * 70)
    print("汇总")
    print("=" * 70)
    print(f"总条目：{summary['total_entries']}  文件：{summary['total_files']}  噪声文件：{summary['noise_files']}")
    print("按扩展名：", ", ".join(f"{k or '(无)'}={v}" for k, v in sorted(summary["by_extension"].items())))
    if summary["noise_list"]:
        print("噪声文件：")
        for p in summary["noise_list"]:
            print(f"  - {p}")

    result = {"root": root, "entries": entries, "summary": summary}
    if args.json:
        os.makedirs(os.path.dirname(args.json), exist_ok=True)
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
        print(f"\n结构化 JSON 已保存：{args.json}")
    return result


if __name__ == "__main__":
    main()

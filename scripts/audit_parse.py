#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_parse.py — 实验报告审核技能：解析 docx/xlsx/xls/图像元数据/旧 .doc

功能：
1. 解析所有 .docx：段落文本、表格（含合并单元格）、图片引用
2. 解析所有 .xlsx/.xls：Sheet 名、数值、公式值（data_only）、合并单元格、空行结构
3. 提取图像元数据：文件名、分辨率、文件大小、格式
4. 解析旧 .doc（OLE 格式）：用 olefile 提取 WordDocument 流文本（可能不完整）
5. 输出结构化 JSON 供交叉核对

用法：
    python audit_parse.py <根目录> [--json <输出json路径>] [--max-rows <每sheet最大行数>]

依赖：python-docx、openpyxl、xlrd、olefile、Pillow
安装：uv pip install python-docx openpyxl xlrd olefile Pillow
"""
import argparse
import json
import os
import re
import sys
import traceback
from pathlib import Path


def parse_docx(path: str) -> dict:
    """解析 .docx，返回段落、表格、图片引用"""
    import docx
    out = {"file": path, "type": "docx", "paragraphs": [], "tables": [], "errors": []}
    try:
        d = docx.Document(path)
        for i, p in enumerate(d.paragraphs):
            t = p.text.strip()
            if t:
                out["paragraphs"].append({"index": i, "text": t})
        for ti, tb in enumerate(d.tables):
            rows = []
            for r in tb.rows:
                rows.append([c.text.strip() for c in r.cells])
            out["tables"].append({"index": ti, "rows": len(rows),
                                  "cols": len(rows[0]) if rows else 0, "data": rows})
        # inline shapes / images
        try:
            out["image_count"] = len(d.inline_shapes)
        except Exception:
            out["image_count"] = None
    except Exception as e:
        out["errors"].append(f"{type(e).__name__}: {e}")
    return out


def parse_xlsx(path: str, max_rows: int = 100) -> dict:
    """解析 .xlsx，返回所有 sheet 的数值与公式值"""
    import openpyxl
    out = {"file": path, "type": "xlsx", "sheets": [], "errors": []}
    try:
        # data_only=True 取公式计算结果
        wb = openpyxl.load_workbook(path, data_only=True)
        for sn in wb.sheetnames:
            sh = wb[sn]
            cells = []
            for r in range(1, min(sh.max_row + 1, max_rows + 1)):
                row = []
                for c in range(1, sh.max_column + 1):
                    v = sh.cell(r, c).value
                    row.append(v)
                cells.append(row)
            # 合并单元格
            merged = [str(m) for m in sh.merged_cells.ranges] if hasattr(sh, "merged_cells") else []
            out["sheets"].append({
                "name": sn, "max_row": sh.max_row, "max_col": sh.max_column,
                "rows_read": len(cells), "data": cells, "merged": merged,
            })
    except Exception as e:
        out["errors"].append(f"{type(e).__name__}: {e}")
    return out


def parse_xls(path: str, max_rows: int = 100) -> dict:
    """解析 .xls（旧格式），用 xlrd"""
    import xlrd
    out = {"file": path, "type": "xls", "sheets": [], "errors": []}
    try:
        wb = xlrd.open_workbook(path)
        for sn in wb.sheet_names():
            sh = wb.sheet_by_name(sn)
            cells = []
            for r in range(min(sh.nrows, max_rows)):
                row = [sh.cell_value(r, c) for c in range(sh.ncols)]
                cells.append(row)
            out["sheets"].append({
                "name": sn, "nrows": sh.nrows, "ncols": sh.ncols,
                "rows_read": len(cells), "data": cells,
            })
    except Exception as e:
        out["errors"].append(f"{type(e).__name__}: {e}")
    return out


def parse_image_meta(path: str) -> dict:
    """提取图像元数据：格式、分辨率、文件大小"""
    out = {"file": path, "type": "image", "format": None,
           "size_bytes": os.path.getsize(path), "width": None, "height": None, "errors": []}
    try:
        from PIL import Image
        with Image.open(path) as im:
            out["format"] = im.format
            out["width"], out["height"] = im.size
            out["mode"] = im.mode
    except Exception as e:
        out["errors"].append(f"{type(e).__name__}: {e}")
    return out


def parse_doc_ole(path: str) -> dict:
    """解析旧 .doc（OLE 格式），提取 WordDocument 流文本（可能不完整）"""
    out = {"file": path, "type": "doc_ole", "text": "", "errors": [], "partial": True}
    try:
        import olefile
        ole = olefile.OleFileIO(path)
        if ole.exists("WordDocument"):
            data = ole.openstream("WordDocument").read()
            # 简易提取：尝试 GBK 解码可打印片段
            buf = bytearray()
            parts = []
            i = 0
            while i < len(data):
                b = data[i]
                if 0x20 <= b < 0x7f or b in (0x0d, 0x0a, 0x09):
                    buf.append(b); i += 1
                elif 0x80 <= b <= 0xfe and i + 1 < len(data):
                    buf.append(b); buf.append(data[i + 1]); i += 2
                else:
                    if len(buf) > 3:
                        try:
                            s = bytes(buf).decode("gbk", errors="ignore")
                            if s.strip():
                                parts.append(s)
                        except Exception:
                            pass
                    buf = bytearray()
                    i += 1
            if buf:
                try:
                    s = bytes(buf).decode("gbk", errors="ignore")
                    if s.strip():
                        parts.append(s)
                except Exception:
                    pass
            text = "".join(parts)
            text = re.sub(r"[^\u4e00-\u9fff\u0020-\u007e\n\r\t]", " ", text)
            text = re.sub(r" {3,}", "  ", text)
            text = re.sub(r"\n{3,}", "\n\n", text)
            out["text"] = text
        ole.close()
    except Exception as e:
        out["errors"].append(f"{type(e).__name__}: {e}")
    return out


def parse_all(root: str, max_rows: int = 100) -> dict:
    """遍历目录，按文件类型解析"""
    docs = []
    sheets = []
    images = []
    others = []
    for dirpath, dirnames, filenames in os.walk(root):
        # 跳过噪声
        dirnames[:] = [d for d in dirnames if not d.startswith("~$")]
        for f in filenames:
            if f.startswith("~$") or f.lower() in {"thumbs.db", ".ds_store", "desktop.ini"}:
                continue
            p = os.path.join(dirpath, f)
            ext = f.lower().rsplit(".", 1)[-1] if "." in f else ""
            try:
                if ext == "docx":
                    docs.append(parse_docx(p))
                elif ext == "xlsx":
                    sheets.append(parse_xlsx(p, max_rows))
                elif ext == "xls":
                    sheets.append(parse_xls(p, max_rows))
                elif ext in {"tif", "tiff", "png", "jpg", "jpeg", "webp", "gif", "bmp"}:
                    images.append(parse_image_meta(p))
                elif ext == "doc":
                    others.append(parse_doc_ole(p))
                else:
                    others.append({"file": p, "type": ext or "unknown", "size_bytes": os.path.getsize(p)})
            except Exception as e:
                others.append({"file": p, "type": ext, "error": f"{type(e).__name__}: {e}"})
    return {"root": root, "docx": docs, "spreadsheets": sheets,
            "images": images, "others": others}


def main():
    ap = argparse.ArgumentParser(description="实验报告审核：解析 docx/xlsx/图像/旧 doc")
    ap.add_argument("root", help="已解压报告根目录")
    ap.add_argument("--json", default=None, help="结构化 JSON 输出路径")
    ap.add_argument("--max-rows", type=int, default=100, help="每 sheet 最大读取行数")
    args = ap.parse_args()

    print(f"解析目录：{args.root}")
    result = parse_all(args.root, args.max_rows)
    print(f"docx: {len(result['docx'])}  sheets: {len(result['spreadsheets'])}  "
          f"images: {len(result['images'])}  others: {len(result['others'])}")

    # 简要预览
    for d in result["docx"]:
        print(f"\n[DOCX] {d['file']}")
        print(f"  段落 {len(d['paragraphs'])}  表格 {len(d['tables'])}  图片 {d.get('image_count')}")
        if d["errors"]:
            print(f"  错误: {d['errors']}")
    for s in result["spreadsheets"]:
        print(f"\n[SHEET] {s['file']} ({s['type']})")
        for sh in s["sheets"]:
            print(f"  Sheet: {sh['name']}  行 {sh.get('max_row', sh.get('nrows'))}  列 {sh.get('max_col', sh.get('ncols'))}")
        if s["errors"]:
            print(f"  错误: {s['errors']}")

    if args.json:
        os.makedirs(os.path.dirname(args.json), exist_ok=True)
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2, default=str)
        print(f"\n结构化 JSON 已保存：{args.json}")
    return result


if __name__ == "__main__":
    main()

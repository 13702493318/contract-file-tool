# -*- coding: utf-8 -*-
"""把多份 PDF 按给定顺序合并成一份，并按内容自动命名.

用法:
  python merge.py -o 输出目录 a.pdf b.pdf c.pdf    # 按参数顺序合并
  python merge.py -o 输出目录 某个文件夹            # 文件夹内按文件名排序
  python merge.py -o 输出目录 某个.zip              # zip 内按文件名排序

说明:
  · 顺序就是参数顺序 —— 界面上按文件列表从上到下合并;
  · 合并后按内容命名: 认出「采购合同 / 发票 / 送货单 / 入库单」就用它当文件名,
    混装多类就叫「采购合同+发票+送货单.pdf」, 一类都认不出就叫「未命名.pdf」;
    -n 指定名字则用指定的, --no-auto-name 关掉识别(退回「合并结果.pdf」);
  · 有打开密码的先试空密码, 打不开的跳过并在日志里点名, 不会让整批失败;
  · 重名自动加 _(2).
"""
import argparse
import os
import re
import sys
import tempfile
import zipfile

import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUT = os.path.join(HERE, "整理输出")


def log(msg):
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        enc = getattr(sys.stdout, "encoding", None) or "gbk"
        try:
            print(msg.encode(enc, errors="replace").decode(enc, errors="replace"),
                  flush=True)
        except Exception:
            pass


def expand(paths):
    """把参数里的 文件/文件夹/zip 展开成有序的 PDF 列表."""
    out = []
    for p in paths:
        if os.path.isdir(p):
            got = []
            for root, _dirs, files in os.walk(p):
                for f in files:
                    if f.lower().endswith(".pdf"):
                        got.append(os.path.join(root, f))
            out.extend(sorted(got))
        elif p.lower().endswith(".zip"):
            tmp = tempfile.mkdtemp(prefix="mergezip_")
            got = []
            with zipfile.ZipFile(p) as z:
                for i in z.infolist():
                    nm = i.filename
                    if not (i.flag_bits & 0x800):
                        try:
                            nm = nm.encode("cp437").decode("gbk")
                        except Exception:
                            pass
                    if nm.lower().endswith(".pdf"):
                        dst = os.path.join(tmp, os.path.basename(nm))
                        with z.open(i) as f, open(dst, "wb") as o:
                            o.write(f.read())
                        got.append(dst)
            out.extend(sorted(got))
        elif p.lower().endswith(".pdf"):
            out.append(p)
    return out


def merge_one(pdf_list, out_root, name="合并结果"):
    out_root = out_root or DEFAULT_OUT
    os.makedirs(out_root, exist_ok=True)
    out_path = os.path.join(out_root, name + ".pdf")
    n = 2
    while os.path.exists(out_path):
        out_path = os.path.join(out_root, "%s_(%d).pdf" % (name, n))
        n += 1

    new = pymupdf.open()
    used, skipped = [], []
    try:
        for p in pdf_list:
            try:
                d = pymupdf.open(p)
                try:
                    if d.needs_pass and not d.authenticate(""):
                        skipped.append((p, "需要打开密码"))
                        continue
                    if d.page_count == 0:
                        skipped.append((p, "没有页面"))
                        continue
                    new.insert_pdf(d)
                    used.append((p, d.page_count))
                finally:
                    d.close()
            except Exception as e:
                skipped.append((p, str(e)))
        if not used:
            raise RuntimeError("没有可合并的 PDF（全部打不开）")
        new.save(out_path, garbage=3, deflate=True)
    finally:
        new.close()
    return out_path, used, skipped


def auto_name(pdf_list, tmpdir):
    """按内容给合并结果取名. 返回 (文件名, [(原文件名, 类别)]) .

    识别的是「每一份待合并的 PDF」而不是合并后的大文件: 只看每份前 2 页，
    既快又能保证顺序与合并顺序一致。
    同名多份只留一份(采购合同+采购合同 → 采购合同)，认不出的归到「未识别」。
    """
    try:
        from rename import identify
    except Exception as e:
        log("  ⚠ 识别模块不可用（%s），退回默认文件名" % e)
        return None, []

    rows, order = [], []
    for i, p in enumerate(pdf_list, 1):
        try:
            cat, why = identify(p, tmpdir, tag="m%d" % i)
        except Exception as e:
            cat, why = None, "识别出错(%s)" % e
        rows.append((p, cat, why))
        key = cat or "未识别"
        if key not in order:
            order.append(key)
        log("  %d. %-34s → %s%s"
            % (i, os.path.basename(p)[:34], cat or "未识别",
               "" if cat else "（%s）" % why))

    if not order:
        return "未命名", rows

    # 全都认不出 → 未命名；认出部分 → 用认出的几类拼名字
    known = [k for k in order if k != "未识别"]
    if not known:
        return "未命名", rows
    parts = list(known)
    if "未识别" in order:
        parts.append("未识别")
    return "+".join(parts), rows


def main():
    ap = argparse.ArgumentParser(description="按顺序合并多份 PDF")
    ap.add_argument("inputs", nargs="+", help="PDF 文件 / 文件夹 / zip（按顺序）")
    ap.add_argument("-o", "--out", default=DEFAULT_OUT, help="输出目录")
    ap.add_argument("-n", "--name", default=None,
                    help="输出文件名（不含 .pdf）；不指定则按内容自动命名")
    ap.add_argument("--no-auto-name", action="store_true",
                    help="不识别内容，直接叫「合并结果.pdf」")
    a = ap.parse_args()

    pdfs = expand(a.inputs)
    if not pdfs:
        log("没找到 PDF")
        return 1

    log("共 %d 个 PDF，按顺序合并：" % len(pdfs))
    for i, p in enumerate(pdfs, 1):
        log("  %d. %s" % (i, os.path.basename(p)))
    log("")

    # 先定名字(要看清每份是什么)，再合并
    name = a.name
    if name:
        log("文件名按指定: %s.pdf" % name)
        log("")
    elif a.no_auto_name:
        name = "合并结果"
    else:
        log("识别内容，给合并结果取名…")
        tmpdir = tempfile.mkdtemp(prefix="mergename_")
        name, _rows = auto_name(pdfs, tmpdir)
        if not name:
            name = "合并结果"
        log("")

    try:
        out_path, used, skipped = merge_one(pdfs, a.out, name)
    except Exception as e:
        log("✗ 失败: %s" % e)
        return 1

    for p, why in skipped:
        log("  ⚠ 跳过 %s（%s）" % (os.path.basename(p), why))

    total = sum(n for _p, n in used)
    log("  ✓ %s（合并 %d 份，共 %d 页）"
        % (os.path.basename(out_path), len(used), total))
    log("")
    log("完成，输出在: %s" % a.out)
    if skipped:
        log("注意：有 %d 份被跳过，见上面的 ⚠" % len(skipped))
    return 0


if __name__ == "__main__":
    sys.exit(main())

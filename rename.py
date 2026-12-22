# -*- coding: utf-8 -*-
"""按内容识别单据类型，把 PDF 命名成「采购合同 / 发票 / 送货单 / 入库单」，识别不出就叫「未命名」.

用法:
  python rename.py -o 输出目录 a.pdf b.pdf c.pdf     # 按参数顺序处理
  python rename.py -o 输出目录 某个文件夹            # 文件夹内按文件名排序
  python rename.py -o 输出目录 某个.zip              # zip 内按文件名排序

说明:
  · 只看前 2 页（可用 --pages 调整）：逐页 OCR，哪页先判出类型就用哪页
    （多页混装时以首页主单据为准）；逐页都判不出时，再把前几页文字合起来判一次;
  · 每页先按原方向识别一次，只有识别结果质量差（页面横放/倒置）才做四方向重扫，
    避免每页都跑 4 次 OCR;
  · 判类规则直接复用 organize.py 的 classify()，与「开始整理」完全一致，不另维护一套;
  · 出图分辨率按页面尺寸自适应（长边约 2600 像素）。固定 200dpi 遇到页面尺寸被放大的
    扫描件会算出上万像素，Windows OCR 直接报 dimensions too large 而罢工;
  · 输出是「原样复制」，不重排页面、不压缩图片，内容一个字都不动;
    原文件若带加密，顺手去掉加密再存（空密码能解开才做，需要打开密码的原样复制并提示）;
  · 重名自动加 _2 / _3，绝不覆盖已有文件。
"""
import argparse
import os
import shutil
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

# 强制 stdout/stderr 用 UTF-8，避免 pythonw 下 GBK 编码不了 →/⚠ 而崩
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

DEFAULT_OUT = os.path.join(HERE, "整理输出", "命名")
CATS = ("采购合同", "发票", "送货单", "入库单")
UNNAMED = "未命名"
MAX_PAGES = 2  # 只看前两页就够判断单据类型, 不必整份扫
MIN_QUALITY = 200  # 低于此分视为乱码(页面横放/倒置), 才值得做四方向重扫
# Windows OCR 对超大图直接报「Image dimensions are too large」而罢工,
# 所以按「长边目标像素」反算 DPI, 页面尺寸多离谱都能出图.
OCR_LONG_SIDE = 2600
OCR_MAX_SIDE = 9000

import pymupdf  # noqa: E402

try:
    from organize import classify, ocr_image, _ps_ocr, _ocr_quality
    _IMPORT_ERR = None
except Exception as _e:  # 缺 pymupdf/pillow/cv2 时报清楚，而不是抛一堆栈
    classify = ocr_image = _ps_ocr = _ocr_quality = None
    _IMPORT_ERR = str(_e)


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
            tmp = tempfile.mkdtemp(prefix="renamezip_")
            got = []
            with zipfile.ZipFile(p) as z:
                for i in z.infolist():
                    nm = i.filename
                    if not (i.flag_bits & 0x800):  # 老 zip 用 GBK 存中文名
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


def render_page(doc, idx, png_path):
    """把页面渲染成 PNG, 按「长边约 2600 像素」反算 DPI.

    不能像整理那样固定 DPI=200: 有的扫描件页面尺寸被放大了几十倍,
    200dpi 一算就是上万像素, Windows OCR 会直接报 dimensions too large 而识别不了.
    """
    page = doc[idx]
    r = page.rect
    long_pt = max(r.width, r.height) or 1.0
    dpi = int(round(OCR_LONG_SIDE * 72.0 / long_pt))
    dpi = max(72, min(400, dpi))
    pix = page.get_pixmap(dpi=dpi)
    if max(pix.width, pix.height) > OCR_MAX_SIDE:  # 保险: 再大就等比缩
        k = OCR_MAX_SIDE / float(max(pix.width, pix.height))
        pix = page.get_pixmap(matrix=pymupdf.Matrix(k, k))
    pix.save(png_path)
    return png_path


def identify(path, tmpdir, tag, max_pages=MAX_PAGES):
    """判断一份 PDF 属于哪类单据. 返回 (类别 或 None, 依据说明)."""
    fname = os.path.basename(path)
    doc = pymupdf.open(path)
    try:
        if doc.needs_pass and not doc.authenticate(""):
            return None, "需要打开密码，正文读不到"
        if doc.page_count == 0:
            return None, "文件里没有页面"
        texts = []
        for i in range(min(doc.page_count, max_pages)):
            png = os.path.join(tmpdir, "%s_p%d.png" % (tag, i))
            try:
                render_page(doc, i, png)
                # 先按原方向识别一次 —— 绝大多数扫描件是正的, 一次就够
                t, _angle = _ps_ocr(png)
                t = (t or "").strip()
                if t:
                    cat = classify(t, fname)
                    if cat:
                        return cat, "第%d页" % (i + 1)
                    texts.append(t)
                # 原方向读出来是乱码(页面横放/倒置)才做四方向重扫
                if not t or _ocr_quality(t) < MIN_QUALITY:
                    t2, _a2 = ocr_image(png)
                    t2 = (t2 or "").strip()
                    if t2 and t2 != t:
                        cat = classify(t2, fname)
                        if cat:
                            return cat, "第%d页(转正后)" % (i + 1)
                        if t2 not in texts:
                            texts.append(t2)
            finally:
                try:
                    os.remove(png)
                except OSError:
                    pass
        if not texts:
            return None, "读不出文字（纯图/太糊）"
        # 逐页都没判出：把前几页拼起来按正文特征再判一次
        cat = classify("\n".join(texts), fname)
        if cat:
            return cat, "前%d页正文特征" % len(texts)
        return None, "文字里没有单据特征"
    finally:
        doc.close()


def write_out(src, dst):
    """原样复制；原文件带加密时顺手去掉加密. 返回提示短语."""
    try:
        d = pymupdf.open(src)
    except Exception:
        d = None
    try:
        if d is not None and (d.is_encrypted or d.needs_pass):
            if d.needs_pass and not d.authenticate(""):
                shutil.copy2(src, dst)  # 打不开就原样复制，至少文件不丢
                return "（原有打开密码，原样复制）"
            d.save(dst, encryption=pymupdf.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
            return "（已去加密）"
        shutil.copy2(src, dst)
        return ""
    finally:
        if d is not None:
            d.close()


def unique_path(out_dir, stem):
    """发票.pdf → 发票_2.pdf → 发票_3.pdf，绝不覆盖已有文件."""
    p = os.path.join(out_dir, stem + ".pdf")
    n = 2
    while os.path.exists(p):
        p = os.path.join(out_dir, "%s_%d.pdf" % (stem, n))
        n += 1
    return p


def main():
    ap = argparse.ArgumentParser(description="按内容识别单据类型并命名 PDF")
    ap.add_argument("inputs", nargs="+", help="PDF 文件 / 文件夹 / zip（按顺序）")
    ap.add_argument("-o", "--out", default=DEFAULT_OUT, help="输出目录")
    ap.add_argument("-p", "--pages", type=int, default=MAX_PAGES,
                    help="只看前几页判断类型（默认 2）")
    a = ap.parse_args()

    if _IMPORT_ERR:
        log("✗ 依赖不完整，无法识别: %s" % _IMPORT_ERR)
        log("  请在工具目录执行: pip install pymupdf pillow opencv-python")
        return 1

    pdfs = expand(a.inputs)
    if not pdfs:
        log("没找到 PDF")
        return 1

    out = a.out or DEFAULT_OUT
    os.makedirs(out, exist_ok=True)
    tmpdir = tempfile.mkdtemp(prefix="rename_")

    log("共 %d 个 PDF，逐个识别类型并命名：" % len(pdfs))
    log("")

    counts = {}
    rows = []      # (原名, 新名, 类别, 依据)
    failed = 0
    pages = max(1, min(10, a.pages or MAX_PAGES))
    for i, p in enumerate(pdfs, 1):
        base = os.path.basename(p)
        log("[%d/%d] ▶ %s" % (i, len(pdfs), base))
        try:
            cat, why = identify(p, tmpdir, tag="r%d" % i, max_pages=pages)
        except Exception as e:
            cat, why = None, "识别出错(%s)" % e
        stem = cat or UNNAMED
        try:
            dst = unique_path(out, stem)
            extra = write_out(p, dst)
        except Exception as e:
            failed += 1
            log("    ✗ 写出失败: %s" % e)
            continue
        newname = os.path.basename(dst)
        counts[stem] = counts.get(stem, 0) + 1
        rows.append((base, newname, cat, why))
        if cat:
            log("    → %s   [%s]%s" % (newname, why, extra))
        else:
            log("    → %s   [%s]" % (newname, why))

    log("")
    log("===== 结果 =====")
    for base, newname, cat, why in rows:
        log("  %-40s → %s" % (base[:40], newname))

    log("")
    parts = ["%s %d 份" % (c, counts[c]) for c in CATS if c in counts]
    if UNNAMED in counts:
        parts.append("未命名 %d 份" % counts[UNNAMED])
    log("  ✓ " + "、".join(parts) if parts else "  （无输出）")
    if failed:
        log("  ⚠ 有 %d 份写出失败，见上面的 ✗" % failed)
    log("")
    log("完成，输出在: %s" % out)
    return 0


if __name__ == "__main__":
    sys.exit(main())

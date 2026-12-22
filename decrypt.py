# -*- coding: utf-8 -*-
"""多格式转存：进来什么格式，出去还是什么格式（PDF / Excel / Word / PPT）。

原则: 「原样输出一份」—— 不转换、不重排、不压缩、不改内容，只是换个位置再存一份.
  · PDF —— 空密码能打开就顺手去掉加密，打不开就原样复制;
  · Excel / Word / PPT（.xlsx .xls .docx .doc .pptx .ppt 等）—— 未加密的原样复制;
    空密码能解开的顺手解掉; 需要真密码的**不报错**，也原样复制（打开时自己输密码）;
  · 其他类型（图片、txt…）—— 原样复制，保证「进来的都有一份出去的」。

用法:
  python decrypt.py 输入文件 [-o 输出目录]
  python decrypt.py 目录或zip
"""
import argparse
import os
import re
import shutil
import sys
import tempfile
import zipfile

import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUT = os.path.join(HERE, "整理输出")

# 扩展名 → 类型中文名（也用来决定输出文件名保持原扩展名）
KINDS = {
    ".pdf": "PDF",
    ".xlsx": "Excel", ".xlsm": "Excel", ".xlsb": "Excel", ".xls": "Excel",
    ".docx": "Word", ".docm": "Word", ".doc": "Word",
    ".pptx": "PPT", ".pptm": "PPT", ".ppt": "PPT", ".pps": "PPT", ".ppsx": "PPT",
}
OFFICE_EXT = {e for e in KINDS if e != ".pdf"}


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


def _safe_stem(src):
    base = os.path.splitext(os.path.basename(src))[0]
    return re.sub(r"[\\/:*?\"<>|]", "_", base).strip() or "未命名"


def _unique(out_root, stem, ext):
    """同目录重名就加 _(2)，绝不覆盖已有文件."""
    out = os.path.join(out_root, stem + ext)
    n = 2
    while os.path.exists(out):
        out = os.path.join(out_root, "%s_(%d)%s" % (stem, n, ext))
        n += 1
    return out


def decrypt_pdf(src, dst):
    """PDF: 原样输出一份. 空密码能打开就顺手去掉加密，打不开就原样复制."""
    doc = pymupdf.open(src)
    try:
        note = ""
        if doc.needs_pass:
            if not doc.authenticate(""):
                # 要真密码 —— 不折腾，原样复制，用户自己用阅读器输密码
                doc.close()
                shutil.copy2(src, dst)
                return 0, "带打开密码，已原样复制"
            note = "带打开密码，已用空密码通过"
        doc.save(dst, encryption=pymupdf.PDF_ENCRYPT_NONE,
                 garbage=3, deflate=True)
        return doc.page_count, note
    finally:
        try:
            doc.close()
        except Exception:
            pass


def decrypt_office(src, dst):
    """Excel / Word / PPT: 原样输出一份.

    顺手能做就去掉「空密码」加密；需要真密码的**不报错**，直接原样复制，
    保证「进来什么格式，出去还是什么格式，内容一个字不改」。
    """
    try:
        import msoffcrypto
    except ImportError:
        shutil.copy2(src, dst)
        return "原样复制"

    with open(src, "rb") as f:
        try:
            of = msoffcrypto.OfficeFile(f)
            encrypted = of.is_encrypted()
        except Exception:
            # 不是 Office 容器（或已损坏）→ 原样复制，不猜
            shutil.copy2(src, dst)
            return "原样复制"

        if not encrypted:
            shutil.copy2(src, dst)
            return "原样复制（本来就没加密）"

        try:
            of.load_key(password="")
        except Exception:
            shutil.copy2(src, dst)
            return "带打开密码，已原样复制（打开时输密码即可）"

        try:
            with open(dst, "wb") as o:
                of.decrypt(o)
        except Exception:
            try:
                os.remove(dst)
            except OSError:
                pass
            shutil.copy2(src, dst)
            return "带打开密码，已原样复制（打开时输密码即可）"
    return "已顺手去掉空密码加密"


def decrypt_one(src, out_root):
    """转存单个文件：保持原格式、原文件名. 返回 (输出路径, 说明)."""
    ext = os.path.splitext(src)[1].lower()
    os.makedirs(out_root, exist_ok=True)
    dst = _unique(out_root, _safe_stem(src), ext or ".pdf")

    if ext == ".pdf":
        pages, note = decrypt_pdf(src, dst)
        extra = ("%d 页" % pages) if pages else ""
        if note:
            extra = (extra + "，" + note) if extra else note
        return dst, extra
    if ext in OFFICE_EXT:
        return dst, decrypt_office(src, dst)
    # 其他类型：原样复制，不转换
    shutil.copy2(src, dst)
    return dst, "原样复制"


def collect_inputs(paths):
    """展开成文件列表: 文件 / 目录 / zip（zip 里的音频视频也会原样复制，不处理）."""
    out = []
    for path in paths:
        if os.path.isdir(path):
            got = []
            for root, _dirs, files in os.walk(path):
                for f in files:
                    if not f.startswith("."):
                        got.append(os.path.join(root, f))
            out.extend(sorted(got))
        elif path.lower().endswith(".zip") and os.path.isfile(path):
            tmp = tempfile.mkdtemp(prefix="decryptzip_")
            got = []
            with zipfile.ZipFile(path) as z:
                for i in z.infolist():
                    if i.is_dir():
                        continue
                    nm = i.filename
                    if not (i.flag_bits & 0x800):
                        try:
                            nm = nm.encode("cp437").decode("gbk")
                        except Exception:
                            pass
                    base = os.path.basename(nm)
                    if not base or base.startswith(".") or "__MACOSX" in nm:
                        continue
                    dst = os.path.join(tmp, base)
                    # 同名解压覆盖会让内容串号，加个序号
                    k = 2
                    while os.path.exists(dst):
                        stem, ext = os.path.splitext(base)
                        dst = os.path.join(tmp, "%s_%d%s" % (stem, k, ext))
                        k += 1
                    with z.open(i) as f, open(dst, "wb") as o:
                        shutil.copyfileobj(f, o)
                    got.append(dst)
            out.extend(sorted(got))
        elif os.path.isfile(path):
            out.append(path)
    return out


def main():
    ap = argparse.ArgumentParser(description="多格式转存（PDF / Excel / Word / PPT，保持原格式原内容）")
    ap.add_argument("inputs", nargs="+", help="文件 / 文件夹 / zip")
    ap.add_argument("-o", "--out", default=DEFAULT_OUT, help="输出目录")
    a = ap.parse_args()

    os.makedirs(a.out, exist_ok=True)
    files = collect_inputs(a.inputs)
    if not files:
        log("没找到可处理的文件")
        return 1

    log("共 %d 个文件待处理" % len(files))
    ok = fail = 0
    for p in files:
        name = os.path.basename(p)
        ext = os.path.splitext(name)[1].lower()
        kind = KINDS.get(ext, "其他")
        log("")
        log("文件: %s（%s）" % (name, kind))
        try:
            src_kb = os.path.getsize(p) / 1024
            out, extra = decrypt_one(p, a.out)
            out_kb = os.path.getsize(out) / 1024
            log("  ✓ %s（%.1f KB → %.1f KB，%s）"
                % (os.path.basename(out), src_kb, out_kb, extra))
            ok += 1
        except Exception as e:
            log("  ✗ 失败: %s" % e)
            fail += 1

    log("")
    if fail:
        log("完成: 成功 %d 个，失败 %d 个，输出在: %s" % (ok, fail, a.out))
        return 1
    log("完成: %d 个文件全部转存，输出在: %s" % (ok, a.out))
    return 0


if __name__ == "__main__":
    sys.exit(main())

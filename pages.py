# -*- coding: utf-8 -*-
"""
页面预处理: 空白页检测 + 方向纠正.

做法沿用原「合同文件整理工具」里验证过的那套:
  空白页 —— 灰度标准差极小, 或非白像素占比极低;
  方向   —— 低分辨率渲染后按 0/90/180/270 各 OCR 一次, 用
            「业务关键词命中 + 文本质量分」挑最优方向, 命中够好就提前收工.

为什么不用 OCR 返回的 TextAngle 直接判断: Windows OCR 对整页横放的图
经常直接返回空文本, TextAngle 恒为 0, 靠不住.
"""
import os
import re
import subprocess
import tempfile

import pymupdf
from PIL import Image, ImageStat

HERE = os.path.dirname(os.path.abspath(__file__))
OCR_PS1 = os.path.join(HERE, "win_ocr.ps1")

LOW_DPI = 110           # 判方向用的低分辨率, 越小越快
BLANK_DPI = 72          # 判空白用的分辨率, 够用就行
BLANK_STD = 6.0         # 灰度标准差低于此值 → 空白
BLANK_INK = 0.003       # 非(近)白像素占比低于此值 → 空白
GOOD_SCORE = 300        # 得分够了就不再试别的方向

FOOT_RATIO = 0.90       # 页脚条带: 页面下 10%
FOOT_DPI = 300          # 页脚字号小, 300 实测最稳(400 反而把「第」认成别的字)

KEYWORDS = ("采购合同", "合同", "协议", "甲方", "乙方", "供方", "需方", "金额",
            "合计", "日期", "数量", "单价", "税率", "签", "盖章", "公司",
            "订单", "发票", "单价")


# ---------------- OCR ----------------

def ps_ocr(img_path, timeout=120):
    """调 Windows 自带 OCR, 返回 (文本, 倾角).

    CREATE_NO_WINDOW: 每次 OCR 都会起一个 powershell, 不给这个标志就会
    每识别一次闪一个黑框; 一个 40 页的文件能闪上百次窗口.
    (不能用 STARTF_USESHOWWINDOW/SW_HIDE —— 那个会连 GUI 窗口一起藏掉,
     之前的目录选择框就是这么被藏没的.)
    """
    try:
        r = subprocess.run(
            ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
             "-File", OCR_PS1, img_path],
            capture_output=True, timeout=timeout,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception:
        return "", 0.0

    out = None
    for enc in ("gbk", "utf-8"):
        try:
            out = r.stdout.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if out is None:
        out = r.stdout.decode("gbk", errors="ignore")

    angle = 0.0
    lines = []
    for ln in out.splitlines():
        ln = ln.strip()
        if ln.startswith("ANGLE="):
            try:
                angle = float(ln[6:] or 0)
            except ValueError:
                angle = 0.0
        elif ln:
            lines.append(ln)
    return "\n".join(lines), angle


def _has_kw(text):
    t = re.sub(r"\s+", "", text)
    return any(k in t for k in KEYWORDS)


def has_keywords(text):
    """对外暴露: 这段 OCR 文本里有没有业务关键词(可用来判断方向是否已经读得通)."""
    return _has_kw(text)


def _score(text):
    """文本质量分: 关键词命中 +100, 每个关键词 +3, 再加字母数字个数.
    乱码页(如「皿閬闐」)不含业务词, 分数很低, 从而会继续试别的方向."""
    t = re.sub(r"\s+", "", text)
    kw = sum(3 for k in KEYWORDS if k in t)
    return (100 if kw else 0) + kw + len(re.findall(r"[0-9A-Za-z]", text))


# ---------------- 图像工具 ----------------

def _pil(page, dpi, gray=True):
    cs = pymupdf.csGRAY if gray else pymupdf.csRGB
    pix = page.get_pixmap(dpi=dpi, colorspace=cs)
    mode = "L" if gray else "RGB"
    return Image.frombytes(mode, (pix.width, pix.height), pix.samples)


def _rot(img, k):
    """顺时针旋转 90*k 度. (PIL 的 ROTATE_90 是逆时针, 所以顺时针 90 用 ROTATE_270)"""
    k %= 4
    if k == 0:
        return img
    if k == 1:
        return img.transpose(Image.ROTATE_270)
    if k == 2:
        return img.transpose(Image.ROTATE_180)
    return img.transpose(Image.ROTATE_90)


def _tmp_save(img):
    fd, p = tempfile.mkstemp(suffix=".png")
    os.close(fd)
    img.save(p)
    return p


# ---------------- 页脚 ----------------

def ocr_page_foot(page, ratio=FOOT_RATIO, dpi=FOOT_DPI):
    """OCR 页面底部条带, 返回文本.

    用途: 手写合同号的扫描件读不出编号, 但页脚「第 1 页 共 8 页」是印刷体,
    页码回到 1 就说明这是新一份合同的开头 —— 比标题页规则可靠得多
    (标题长短不一, 「平台自媒体业务合作框架合同」这类长标题容易漏).
    """
    r = page.rect
    clip = pymupdf.Rect(r.x0, r.y0 + r.height * ratio, r.x1, r.y1)
    z = dpi / 72.0
    pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), clip=clip)
    p = _tmp_save(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
    try:
        text, _angle = ps_ocr(p)
    finally:
        try:
            os.remove(p)
        except OSError:
            pass
    return text


# ---------------- 空白页 ----------------

def is_blank(page):
    """是不是空白页(白纸/只有扫描噪点)."""
    img = _pil(page, BLANK_DPI)
    st = ImageStat.Stat(img)
    if st.stddev[0] < BLANK_STD:
        return True
    hist = img.histogram()
    total = sum(hist) or 1
    nonwhite = sum(hist[:240])          # 非(近)白像素
    return nonwhite / total < BLANK_INK


# ---------------- 方向纠正 ----------------

def detect_rotation(page, dpi=LOW_DPI):
    """返回 (顺时针 90 度步数 k, 该方向下的 OCR 文本). k=0 表示不用转.

    判定规则里「命中业务关键词」是硬门槛:
    倒置/横放的页面 OCR 出来往往是一堆乱码数字, 字母数字个数很多,
    单看文本长度或数字个数会把 180° 判成最优(实测把正着的合同页转成了倒的).
    所以只有命中关键词的方向才有资格当选; 且要明显优于 0° 才采纳.
    """
    base = _pil(page, dpi)
    base_text, base_score, base_kw = "", -1, False
    best_text, best_k, best_score, best_kw = "", 0, -1, False

    for k in (0, 1, 2, 3):
        img = _rot(base, k)
        p = _tmp_save(img)
        try:
            text, _angle = ps_ocr(p)
        finally:
            try:
                os.remove(p)
            except OSError:
                pass
        has_kw = _has_kw(text)
        s = _score(text)
        if k == 0:
            base_text, base_score, base_kw = text, s, has_kw
        if (has_kw, s) > (best_kw, best_score):
            best_text, best_k, best_score, best_kw = text, k, s, has_kw
        if has_kw and s >= GOOD_SCORE:
            break

    if best_k == 0 or not best_kw:
        # 没找到更好的方向, 或者候选方向连关键词都没有 → 保持原样
        return 0, base_text or best_text
    # 只有明显更好(避免把本来就正的页转歪)才采纳
    if best_score >= base_score * 1.15 + 30 or not base_kw:
        return best_k, best_text
    return 0, base_text


def apply_rotation(page, k):
    """把纠正方向写回页面(/Rotate). 后续渲染、导出都会按这个方向.
    pymupdf 的 set_rotation 是顺时针角度."""
    if k % 4:
        page.set_rotation((page.rotation + 90 * (k % 4)) % 360)
    return page

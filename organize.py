# -*- coding: utf-8 -*-
"""
合同文件整理工具（轻量版 · 纯本地 · Windows OCR）
================================================
用法:
    python organize.py <输入路径> [-o 输出目录]
输入可以是一个 zip 压缩包，或一个包含 PDF 的文件夹。
输出: <输出目录>/<供应商短名>/采购合同.pdf | 发票.pdf | 送货单.pdf | 入库单.pdf
规则:
    - 对账单页并入采购合同
    - 送货单(发货单/出库单)单独一份
    - 入库单一律保留(不判断金额), 并提取「入库单号/采购订单号」交给界面展示
    - 自动删除空白页、纠正页面方向
依赖: pip install pymupdf pillow  (OCR 使用 Windows 系统自带能力，无需安装)
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from collections import defaultdict

# 强制 stdout/stderr 用 UTF-8, 避免 Windows GBK 控制台下 ▶/💀 等符号导致 UnicodeEncodeError
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

import pymupdf
from PIL import Image, ImageStat

try:
    import cv2
except ImportError:
    cv2 = None

HERE = os.path.dirname(os.path.abspath(__file__))
OCR_PS1 = os.path.join(HERE, "win_ocr.ps1")
DEFAULT_OUT = os.path.join(HERE, "整理输出")
DPI = 200
JPEG_QUALITY = 82  # 插入PDF的图片用JPEG压缩(扫描件体积大幅下降)
MAX_FILE_MB = 50   # 单个输出PDF上限, 超过则按页拆分
TMP_ROOT = os.path.join(HERE, "_tmp")  # 临时文件放工具目录下, 便于集中清理

# ---------------- OCR ----------------

_OCR_PS1 = os.path.join(HERE, "win_ocr.ps1")

DOC_KEYWORDS = ("送货", "发货", "出货", "出库", "入库", "发票", "对账", "合同", "公司",
                "订单", "数量", "金额", "日期", "单位", "品名", "客户", "合计", "地址",
                "电话", "签收", "货款", "税率", "编号")


def _ocr_quality(text):
    """OCR 文本质量: 业务关键词命中数 * 3 + 字母数字个数.
    乱码(如 皿閬闐)不含业务词, 得分低, 从而触发旋转重试.
    关键词匹配前先去掉空白(OCR 中文字符间常带空格)."""
    t = re.sub(r"\s+", "", text)
    kw = sum(3 for k in DOC_KEYWORDS if k in t)
    return kw + len(re.findall(r"[0-9A-Za-z]", text))


def _ps_ocr(png_path):
    """启动一次性 PowerShell 进程 OCR 一张图, 返回 (文本, angle).
    Windows OCR 引擎会间歇性故障(持续一段时间后自愈), 因此带多次退避重试."""
    delays = (0, 1, 2, 4, 8, 15)
    last_err = None
    for wait in delays:
        if wait:
            import time
            time.sleep(wait)
        try:
            # CREATE_NO_WINDOW: 隐藏 PowerShell 控制台窗口, 避免每页 OCR 闪一次黑框
            si = None
            if os.name == "nt":
                si = subprocess.STARTUPINFO()
                si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                si.wShowWindow = 0  # SW_HIDE
            r = subprocess.run(
                ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
                 "-File", _OCR_PS1, "-ImagePath", png_path],
                capture_output=True, timeout=120, startupinfo=si)
            angle = 0
            lines = []
            try:
                out = r.stdout.decode("utf-8")
                if "\ufffd" in out:
                    raise UnicodeDecodeError("utf-8", b"", 0, 1, "replacement")
            except (UnicodeDecodeError, UnicodeError):
                out = r.stdout.decode("gbk", errors="ignore")
            for ln in out.splitlines():
                ln = ln.strip()
                if ln.startswith("ANGLE="):
                    try:
                        angle = int(float(ln[6:])) % 360
                    except ValueError:
                        pass
                elif ln:
                    lines.append(ln)
            text = "\n".join(lines)
            err = r.stderr.decode("gbk", errors="ignore")
            if text or "异常" not in err:
                return text, angle  # 成功(或确实无文字)
            last_err = "引擎异常"
        except Exception as e:
            last_err = str(e)
    print(f"    [OCR多次重试失败] {last_err}")
    return "", 0


def _has_keyword(text):
    """是否命中至少一个业务关键词. 纯数字/乱码(如表格页横放识别成乱码)不算可信.
    注意: Windows OCR 输出的中文字符间常带空格(如'采 购 合 同'),
    因此先去掉所有空白再匹配, 否则'合同'永远匹配不上."""
    t = re.sub(r"\s+", "", text)
    return any(k in t for k in DOC_KEYWORDS)


GOOD_QUALITY = 200  # 乱码页约 60-80 分(数字噪音), 正常页通常 >400


def _detect_vertical(gray):
    """图像投影法判断文字是横排还是竖排(页面横放).
    横排页: 水平投影的文字行数(hruns) > 垂直投影的列数(vruns).
    先用形态学开运算剔除表格横线/竖线, 否则表格页竖线多会被误判成竖排.
    返回 True 表示文字竖排(页面横放, 需旋转90/270)."""
    import numpy as _np
    bw = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    # 剔除表格线: 横线(长横向核开运算) + 竖线(长纵向核开运算)
    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(30, bw.shape[1] // 30), 1))
    vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(30, bw.shape[0] // 30)))
    lines = cv2.morphologyEx(bw, cv2.MORPH_OPEN, hk) | cv2.morphologyEx(bw, cv2.MORPH_OPEN, vk)
    text_only = cv2.subtract(bw, lines)

    def count_runs(proj):
        runs = 0
        inrun = False
        for v in proj:
            if v > 0 and not inrun:
                runs += 1
                inrun = True
            elif v == 0:
                inrun = False
        return runs

    hruns = count_runs(text_only.sum(axis=1))
    vruns = count_runs(text_only.sum(axis=0))
    return vruns > hruns


def _rotate_gray(gray, k):
    """顺时针旋转 90*k 度 (k=0,1,2,3)."""
    if k % 4 == 0:
        return gray
    m = {1: cv2.ROTATE_90_CLOCKWISE,
         2: cv2.ROTATE_180,
         3: cv2.ROTATE_90_COUNTERCLOCKWISE}[k % 4]
    return cv2.rotate(gray, m)


def _ps_ocr_gray(gray, tmp_path):
    """把灰度图写入临时文件后 OCR, 返回 (文本, angle)."""
    cv2.imencode(".png", gray)[1].tofile(tmp_path)
    return _ps_ocr(tmp_path)


def ocr_image(png_path):
    """OCR 一张图并判断转正方向.
    4 个方向各 OCR, 评分选最优: 关键词命中(+100, 去空格匹配) + 质量分.
    得分 >= 300(关键词命中且质量高)即提前结束, 多数页 1-2 次OCR 完成.
    返回 (文本, 转正所需角度) —— 角度为 PIL rotate 的逆时针语义."""
    png_path = os.path.abspath(png_path).replace("/", "\\")
    if cv2 is None:
        # 无 cv2 时退回原图 OCR(不做方向检测)
        return _ps_ocr(png_path)
    import numpy as _np
    gray = cv2.imdecode(_np.fromfile(png_path, dtype=_np.uint8), cv2.IMREAD_GRAYSCALE)
    if gray is None:
        return "", 0
    tmp = png_path + ".rot.png"
    try:
        best = (None, 0, -1)  # (text, 顺时针k, score)
        for k in (0, 1, 2, 3):  # 顺时针 0/90/180/270
            t, _ = _ps_ocr_gray(_rotate_gray(gray, k), tmp)
            s = (100 if _has_keyword(t) else 0) + _ocr_quality(t)
            if s > best[2]:
                best = (t, k, s)
            # 提前退出必须关键词命中: 倒置表格页OCR也能识别出大量数字, 质量分虚高
            if best[2] >= 300 and _has_keyword(best[0]):
                break
        # 内部k为顺时针90度步数 → 输出环节 PIL rotate(逆时针)度数: 逆 = 360 - 顺
        return best[0], (360 - best[1] * 90) % 360
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass

# ---------------- 页面工具 ----------------

def is_blank_page(pix):
    """空白页检测: 灰度标准差极小 或 非白像素极少."""
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples).convert("L")
    stat = ImageStat.Stat(img)
    if stat.stddev[0] < 6:
        return True
    hist = img.histogram()
    total = sum(hist)
    nonwhite = sum(hist[:240])  # 非(近)白像素
    return nonwhite / total < 0.003

def page_image(doc, idx, tmpdir, tag="a", rotate=0):
    pix = doc[idx].get_pixmap(dpi=DPI)
    p = os.path.join(tmpdir, f"{tag}_pg{idx}.png")
    pix.save(p)
    if rotate % 360 != 0:
        img = Image.open(p)
        img = img.rotate(rotate, expand=True)  # 顺时针旋转 rotate 度
        img.save(p)
        img.close()
    return p

# ---------------- 分类 ----------------

CATS = ("采购合同", "发票", "送货单", "入库单")

def classify(text, filename=""):
    """返回类别名; 无法判断返回 None.

    核心矛盾: 送货单/对账单/合同/发票的正文会互相提及对方关键词
    (合同条款写'发票/税率', 送货单写'合同号/对账', 对账单明细写'送货'...),
    所以不能靠正文关键词的先后顺序硬判。

    策略: 先看「单据标题」—— 即独立成行的抬头词, 这是最可靠信号;
    没有标题时, 再用正文特征打分兜底。
    """
    fn = re.sub(r"[\s]", "", filename)
    # 去空白后的全文(用于正文特征) + 逐行(用于标题检测)
    t = re.sub(r"[\s,，。:：()（）]", "", text)
    lines = [re.sub(r"[\s,，。:：()（）]", "", ln) for ln in text.splitlines()]

    def has_title(*words, allow_long_prefix=False):
        """标题词是否独立成行. 只认「整行==词」或「词在行尾」,
        避免把「送货单号」「送货单位」这类字段名误当成标题.
        allow_long_prefix=True 时放宽行尾匹配的长度限制,
        用于对账单这类标题常带年月前缀(如「2026年10月份对账单」)的单据."""
        max_prefix = 30 if allow_long_prefix else 3
        for ln in lines:
            if not ln:
                continue
            for w in words:
                if ln == w:
                    return True
                # 词在行尾: 如「采购入库单」以「入库单」结尾; 但「送货单号」的
                # 「送货单」在行首而非行尾, 不会命中(行尾是「号」)
                if ln.endswith(w) and len(ln) - len(w) <= max_prefix:
                    return True
        return False

    # ---- 1) 标题优先 ----
    # 入库单标题
    if has_title("入库单", "入仓单", "采购入库单"):
        return "入库单"
    # 发票标题: 独立成行的「电子发票/增值税专用发票/增值税普通发票/发票」等抬头
    #   (注意: 合同付款条款里也会写'增值税专用发票', 但那是正文不是抬头,
    #    所以这里必须用 has_title 而非全文匹配)
    if has_title("电子发票", "增值税专用发票", "增值税普通发票",
                 "机动车销售统一发票", "发票"):
        return "发票"
    # 对账单标题 → 并入采购合同. 对账单抬头常带年月前缀(如「2026年10月份对账单」),
    #   故单独放宽「对账单」的匹配, 允许更长前缀; 且「对账」二字几乎只出现在对账单里,
    #   是最独特的信号, 必须优先于「送货单」(送货单正文里也常出现'送货日期/送货单号'字段)
    if has_title("对账单", "对帐单", "对账明细", "应收对账单", "应付对账单", allow_long_prefix=True):
        return "采购合同"
    # 送货单标题
    if has_title("送货单", "发货单", "出货单", "出库单", "送货清单", "发货清单"):
        return "送货单"
    # 合同标题
    if has_title("采购合同", "买卖合同", "购销合同", "加工合同", "供货合同", "销售合同"):
        return "采购合同"

    # ---- 2) 正文特征兜底(按独特性从强到弱) ----
    # 发票: 价税合计/发票号码/开票日期 是发票独有的, 合同里几乎不会整段出现
    if "价税合计" in t or "开票日期" in t:
        return "发票"
    if "发票" in fn:
        return "发票"
    # 对账独有特征: 「对账」二字(对账截止/对账单/对账周期)是对账单专属,
    #   送货单正文基本不会出现, 故优先于「送货」判断
    if "对账" in t or "对帐" in t:
        return "采购合同"
    # 送货单「编号」独有特征: 送货编号/发货编号/出货编号 是单据编号字段,
    #   合同正文不会出现, 且送货单正文常印「应付金额/应收金额」,
    #   故须优先于「应付/应收→采购合同」判断, 否则带金额字段的送货单会被误划到采购合同
    if "送货编号" in t or "发货编号" in t or "出货编号" in t:
        return "送货单"
    # 应付/应收 → 采购合同(对账单特征). 注意: 放在「编号」之后、「入库/合同」之前,
    #   但绝不能放在「送货/发货/出货」这类宽泛词之前(那是弱特征, 会误伤合同交付条款)
    if ("应付" in t or "应收" in t
            or ("上期" in t and "本期" in t) or ("期初" in t and "期末" in t)):
        return "采购合同"
    # 入库
    if "入库" in t or "入仓" in t:
        return "入库单"
    # 合同: 需有甲乙方/条款/盖章等强特征, 不能仅凭'合同'二字.
    #   合同正文常提「发货/送货/交付」, 所以合同判断必须排在「送货/发货/出货」弱特征之前
    if "采购合同" in t or "买卖合同" in t or "购销合同" in t or "加工合同" in t:
        return "采购合同"
    if "合同" in t and ("甲方" in t or "乙方" in t or "需方" in t or "供方" in t
                        or "本合同" in t or "合同号" in t or "条款" in t):
        return "采购合同"
    # 合同签字盖章页: 通常只有「甲方…盖章 / 乙方…盖章」, 无「合同」二字, 也归入采购合同
    if ("甲方" in t or "乙方" in t) and "盖章" in t:
        return "采购合同"
    # 送货单(弱): 正文含送货/发货/出货/收货等配送动作, 放在最后,
    #   避免误伤合同里「发货清单/交付/收货」等条款表述
    if "送货" in t or "发货" in t or "出货" in t or "送" in fn:
        return "送货单"
    # 兜底: 单据特征
    if any(k in t for k in ("出库", "收货人", "验收", "品名", "客户", "供应商", "签收")):
        return "送货单"
    return None

# ---------------- 供应商名 ----------------

LEGAL_TAILS = re.compile(r"(股份有限|有限责任)?公司$")
REGION_PREFIX = re.compile(
    r"^(中国|广东省?|广西壮族自治区?|湖南省?|湖北省?|江苏省?|浙江省?|山东省?|福建省?|四川省?|河南省?|河北省?|"
    r"安徽省?|辽宁省?|吉林省?|黑龙江省?|江西省?|贵州省?|云南省?|陕西省?|甘肃省?|青海省?|海南省?|山西省?|"
    r"深圳市?|广州市?|东莞市?|佛山市?|珠海市?|中山市?|惠州市?|苏州市?|昆山市?|宁波市?|杭州市?|无锡市?|上海市?|北京市?|天津市?|重庆市?)")
# 尾部行业词, 从后往前逐个剥离
INDUSTRY_TAILS = ("制品", "包装", "科技", "实业", "贸易", "电缆", "电线", "橡胶", "硅胶",
                  "五金", "医疗", "电子", "精密", "材料", "集团", "纸品", "特种", "美容",
                  "供应链", "生物", "电器", "有限", "智能", "光学", "光电", "仪器", "设备")

def shorten_company(name):
    """'深圳市某某纸品包装有限公司' -> '某某纸品' 风格的短名."""
    n = REGION_PREFIX.sub("", name)
    n = LEGAL_TAILS.sub("", n)
    changed = True
    while changed and len(n) > 2:
        changed = False
        for w in INDUSTRY_TAILS:
            if n.endswith(w) and len(n) - len(w) >= 2:
                n = n[:-len(w)]
                changed = True
                break
    if len(n) > 4:
        n = n[:2]  # OCR 乱码导致剥不干净时, 按惯例取前两字
    return n

BUYER_CTX = ("需方", "甲方", "购方", "买方", "客户", "收货单位", "收货人", "购买方")
SELLER_CTX = ("供方", "乙方", "销方", "供应商", "卖方", "发货单位", "销售方", "销", "售")

def extract_supplier(text, fallback, buyer_names=None, header_bonus=True):
    """从 OCR 文本提取供应商(卖方)短名. buyer_names: 已知买方名集合, 予以排除."""
    buyer_names = buyer_names or set()
    cands = []  # (score, full_name)
    for ln_i, raw in enumerate(text.splitlines()):
        t = re.sub(r"[()（）\[\]【】\s]", "", raw)  # 去掉括号和空格, 避免打断公司名
        for m in re.finditer(r"([\u4e00-\u9fff]{4,25}?)(?:股份有限|有限责任|有限)?公司", t):
            name = m.group(1)
            ctx = t[max(0, m.start() - 8): m.start()] + t[m.end(): m.end() + 4]
            score = 0
            if any(k in ctx for k in SELLER_CTX):
                score += 3
            if any(k in ctx for k in BUYER_CTX) or re.search(r"购(方|名称|货)", ctx):
                score -= 3
            if header_bonus and ln_i < 2 and score >= 0:
                score += 2  # 单据抬头的公司名通常是开单方(供应商)
            cands.append((score, name))
    for score, name in sorted(cands, key=lambda x: -x[0]):
        short = shorten_company(name)
        if not (2 <= len(short) <= 12):
            continue
        if any(b in name or name in b for b in buyer_names):
            continue
        if score > -3:
            return short
    return fallback

def doc_supplier_name(texts, fallback):
    """汇总一份 PDF 所有页的 OCR 文本判断供应商.
    先收集买方名, 再从其余候选中选供方."""
    buyer = set()
    for text in texts:
        for raw in text.splitlines():
            t = re.sub(r"[()（）\[\]【】\s]", "", raw)
            for m in re.finditer(r"([\u4e00-\u9fff]{4,25}?)(?:股份有限|有限责任|有限)?公司", t):
                ctx = t[max(0, m.start() - 8): m.start()]
                # 买方特征: 含买方关键词, 或"购"紧邻名称/方(发票"购名称")
                if any(k in ctx for k in BUYER_CTX) or re.search(r"购(方|名称|货)", ctx):
                    buyer.add(m.group(1))
    for text in texts:
        s = extract_supplier(text, "", buyer)
        if s:
            return s
    return fallback

def shorten(full_name, mapping):
    """应用用户自定义映射表 (mapping.json: {"全名或关键词": "短名"})."""
    for k, v in mapping.items():
        if k in full_name or full_name in k:
            return v
    return full_name

# ---------------- 入库单编号 / 采购订单号 ----------------

# 编号前缀特征: 实际单据的编号以固定字母开头, 这是最可靠的识别信号
# (靠「NO:/订单号:」标签不可靠——OCR 常把标签和值拆成两行、且夹大量空格)
# 真实编号结构(按单据实际; 各账套的段长不一样, 不能写死总长):
#   入库单号   CGRK + 13~14 位数字
#              例 CGRK1002612017219(17位) / CGRK20012611002382(18位)
#   采购订单号 CGDD + 3~4 位数字 + 2 位类别字母(WL/RD) + 9 位数字
#              例 CGDD100WL261103873(18位) / CGDD2001WL261100832(19位)
_RUKU_DIG_MIN, _RUKU_DIG_MAX = 12, 15   # CGRK 后面数字位数的合理区间
_PO_DIG_MIN, _PO_DIG_MAX = 2, 5         # CGDD 后、字母段前的数字位数区间
_PO_TAIL = 9                            # 字母段之后的数字位数(WL 之后固定 9 位)

# OCR 把数字读成形近字母是常态(1→I/l, 0→O/D, 11→H ...), 这里按「数字位」逐位还原.
# 只收形近程度高、不会误伤真实字母的映射; H 会展开成两位 11, 单独处理.
_CODE_DIGIT_FIX = {
    "I": "1", "l": "1", "L": "1", "i": "1", "|": "1", "!": "1", "J": "1", "j": "1",
    "C": "0",
    "O": "0", "o": "0", "Q": "0", "D": "0", "U": "0", "u": "0",
    "Z": "2", "z": "2", "S": "5", "s": "5", "B": "8",
    "G": "6", "b": "6", "T": "7", "A": "4", "P": "9", "q": "9", "g": "9",
}


def _digit_run(body, start=0):
    """从 body[start] 起取连续的「数字段」, OCR 形近字母按表还原.
    返回 (数字串, 停下的位置). 碰到真字母(如 WL)或其它不认识的字就停."""
    out = []
    i = start
    n = len(body)
    while i < n:
        ch = body[i]
        if ch.isdigit():
            out.append(ch)
        elif ch == "H":                 # 「11」被读成一个 H
            out.extend("11")
        elif ch in _CODE_DIGIT_FIX and _CODE_DIGIT_FIX[ch].isdigit():
            out.append(_CODE_DIGIT_FIX[ch])
        else:
            break
        i += 1
    return "".join(out), i


def _normalize_code(raw, kind):
    """按编号结构把 OCR 结果修正成规范编号, 返回 (编号, 是否可信).

    结构按段识别(不看总长, 各家账套的数字段不一样长). 可信 = 结构完全对得上;
    对不上时也返回尽量修过的串, 供上层在没有更好候选时兜底."""
    if not raw:
        return None, False
    s = re.sub(r"[^0-9A-Za-z]", "", str(raw)).upper()
    prefix = "CGRK" if kind == "ruku" else "CGDD"
    pos = s.find(prefix)
    if pos < 0:
        return None, False
    body = s[pos + len(prefix):]

    if kind == "ruku":
        digs, _ = _digit_run(body)
        if not digs:
            return None, False
        code = prefix + digs
        return code, _RUKU_DIG_MIN <= len(digs) <= _RUKU_DIG_MAX

    # 采购订单号: 数字段 + 2 位字母 + 9 位数字
    digs, i = _digit_run(body)
    if len(digs) > _PO_DIG_MAX:          # 没有字母段, 说明不是完整订单号
        return prefix + digs[:14], False
    if i + 2 > len(body):
        return (prefix + digs) if digs else (None, False)
    letters = body[i:i + 2]
    tail, _ = _digit_run(body, i + 2)
    code = prefix + digs + letters + tail
    ok = (letters.isalpha() and _PO_DIG_MIN <= len(digs) <= _PO_DIG_MAX
          and len(tail) == _PO_TAIL)
    return code, ok


def _pick_code(texts, kind):
    """在多个文本来源(整页 / 条带)里挑最可信的编号.

    优先取结构完全对得上的; 都不完全对时取最长的那个(比整页短一截的强)."""
    prefix = "CGRK" if kind == "ruku" else "CGDD"
    rx = re.compile(prefix + r"[0-9A-Za-z]{10,26}")
    best = None
    for text in texts:
        if not text:
            continue
        for line in str(text).splitlines():
            t = re.sub(r"\s+", "", line)
            for m in rx.finditer(t):
                code, ok = _normalize_code(m.group(0), kind)
                if not code:
                    continue
                if ok:
                    return code
                if best is None or len(code) > len(best):
                    best = code
    return best


def _ocr_code_band(doc, idx, tmpdir, ratio=0.38, long_side=3000):
    """把页面上方(编号所在区域)单独裁出来放大再 OCR 一遍.

    编号字很小, 整页缩到 OCR 上限后经常糊掉: 实测会把「100」读成「I00」、
    把「11」读成一个 H、甚至直接漏掉一位. 裁出顶部条带放大到 3000px 宽后,
    每个字符的像素数翻倍, 这些错误基本消失. 失败返回 None, 不影响主流程."""
    try:
        page = doc[idx]
        r = page.rect
        clip = pymupdf.Rect(r.x0, r.y0, r.x1, r.y0 + r.height * ratio)
        zoom = max(1.0, long_side / (clip.width or 1.0))
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip)
        p = os.path.join(tmpdir, "band_pg%d.png" % idx)
        pix.save(p)
        t, _ = _ps_ocr(p)
        return t
    except Exception:
        return None


_OCR_WORDS_PS1 = os.path.join(HERE, "ocr_words.ps1")


def _ps_ocr_words(png_path, timeout=180):
    """调 ocr_words.ps1 拿「带坐标的行」, 返回 [{t,x,y,w,h}, ...]. 失败返回 []."""
    try:
        si = None
        if os.name == "nt":
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            si.wShowWindow = 0
        r = subprocess.run(
            ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
             "-File", _OCR_WORDS_PS1, "-ImagePath", png_path],
            capture_output=True, timeout=timeout, startupinfo=si)
        out = r.stdout.decode("utf-8", errors="replace")
        if "\ufffd" in out:
            out = r.stdout.decode("gbk", errors="ignore")
        d = json.loads(out)
        lines = d.get("lines") or []
        return lines if isinstance(lines, list) else [lines]
    except Exception:
        return []


def _reocr_line_code(doc, idx, line, tmpdir, tag, kind, unit=None):
    """单行放大重认: 整页 OCR 把这一行读坏了(如字母段 RD 被漏掉)时,
    单独把这一小段渲染成大图再认. OCR 对裁剪留白很敏感, 试几组(留白, 宽度),
    认出「结构合法」的编号才返回; 都不合法返回 None. 只用于未旋转页."""
    try:
        page = doc[idx]
        r = page.rect
        scale = float(unit) if unit else (r.width or 1.0) / 3000.0   # 图坐标 -> 页面坐标(点)
        x = line.get("x", 0); y = line.get("y", 0)
        w = line.get("w", 0); h = line.get("h", 0)
        for ti, (px, py, tw) in enumerate(((20, 16, 2400), (12, 10, 2400), (32, 24, 2600))):
            try:
                clip = pymupdf.Rect(max(0.0, (x - px) * scale), max(0.0, (y - py) * scale),
                                    min(r.width, (x + w + px) * scale),
                                    min(r.height, (y + h + py) * scale))
                if clip.is_empty:
                    continue
                zoom = max(1.0, float(tw) / (clip.width or 1.0))
                pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip)
                p = os.path.join(tmpdir, os.path.splitext(tag)[0] + "_%d.png" % ti)
                pix.save(p)
                t, _ = _ps_ocr(p)
                c = _pick_code([t, str(line.get("t", ""))], kind)
                if c and _normalize_code(c, kind)[1]:
                    return c
            except Exception:
                continue
    except Exception:
        pass
    return None


def _loose_ruku(text):
    """CGRK 的 RK 被 OCR 吃掉时(整行只剩 CG+数字, 如 "CG 1002611015432"),
    从文本里把入库单号找回来; 找不回或结构不对返回 None."""
    t = re.sub(r"\s+", "", text or "").upper()
    for rx in (r"CGRK(\d{13,14})", r"(?<![0-9A-Z])CG(\d{13,14})", r"GRK(\d{13,14})"):
        m = re.search(rx, t)
        if m:
            code = "CGRK" + m.group(1)
            if _normalize_code(code, "ruku")[1]:
                return code
    return None

def _reocr_anchor_img(img_path, line, tmpdir, tag, kind):
    """从已转正的整页图里裁出单个编号行放大重认(旋转页也适用).
    返回结构合法的编号, 失败返回 None."""
    im = None
    try:
        from PIL import Image as _IMG
        im = _IMG.open(img_path)
        W, H = im.size
        x = float(line.get("x", 0)); y = float(line.get("y", 0))
        w = float(line.get("w", 0)); h = float(line.get("h", 0))
        if w <= 0 or h <= 0:
            return None
        k = W / 3000.0
        # 和旧单行重认一样的(留白, 目标宽度)组合: 留白/宽度会影响 OCR 切分,
        # 实测 20/16/2400 能把被读成 "CGDDIOO" 的 RD 正确恢复
        for ti, (px, py, tw) in enumerate(((20, 16, 2400), (12, 10, 2400),
                                           (32, 24, 2600), (20, 16, 2200))):
            try:
                padx = max(4.0, px * k)
                pady = max(2.0, py * k)
                x0 = max(0, int(x - padx)); x1 = min(W, int(x + w + padx))
                y0 = max(0, int(y - pady)); y1 = min(H, int(y + h + pady))
                if x1 - x0 < 8 or y1 - y0 < 8:
                    continue
                crop = im.crop((x0, y0, x1, y1))
                zoom = max(1.0, float(tw) / float(crop.width))
                if zoom > 1.01:
                    crop = crop.resize((max(1, int(crop.width * zoom)),
                                        max(1, int(crop.height * zoom))), _IMG.LANCZOS)
                p = os.path.join(tmpdir, "%s_%d.png" % (tag, ti))
                crop.save(p); crop.close()
                t, _ = _ps_ocr(p)
                c = _pick_code([t, str(line.get("t", ""))], kind)
                if c and _normalize_code(c, kind)[1]:
                    return c
            except Exception:
                continue
        return None
    except Exception:
        return None
    finally:
        if im is not None:
            try:
                im.close()
            except Exception:
                pass


def _reocr_band_code(img_path, cy, half, anchor_x, tmpdir, tag, kind):
    """整页行级 OCR 漏认了某一行的一个编号时, 从转正后的整页图里裁出
    该行所在的窄横带放大重认; 有多个同前缀候选时取离 anchor_x 最近的那个."""
    im = None
    try:
        from PIL import Image as _IMG
        im = _IMG.open(img_path)
        W, H = im.size
        y0 = max(0, int(cy - half)); y1 = min(H, int(cy + half))
        if y1 - y0 < 8:
            return None
        prefix = "CGRK" if kind == "ruku" else "CGDD"
        for si, sc in enumerate((1.6, 1.0, 2.2)):
            try:
                band = im.crop((0, y0, W, y1))
                if sc != 1.0:
                    band = band.resize((max(1, int(band.width * sc)),
                                        max(1, int(band.height * sc))), _IMG.LANCZOS)
                p = os.path.join(tmpdir, "%s_s%d.png" % (tag, si))
                band.save(p); band.close()
                lines = _ps_ocr_words(p)
                cands = []
                for ln in lines:
                    t = str(ln.get("t", ""))
                    c = None
                    if kind == "ruku" and "CG" in re.sub(r"\s+", "", t).upper():
                        c = _loose_ruku(t)
                    if not c:
                        c = _pick_code([t], kind)
                    if c and _normalize_code(c, kind)[1]:
                        cx = (ln.get("x", 0) + ln.get("w", 0) / 2.0) / sc
                        # 离预测列太远的候选是隔壁那一套/邻栏, 宁可不要也不能串号
                        if abs(cx - anchor_x) <= 0.25 * W:
                            cands.append((abs(cx - anchor_x), c))
                if cands:
                    cands.sort()
                    return cands[0][1]
                # 带里只有一整句/行被并在一起时, 再按全文兜底
                whole = " ".join(str(ln.get("t", "")) for ln in lines)
                c = _pick_code([whole], kind)
                if c and _normalize_code(c, kind)[1]:
                    return c
            except Exception:
                continue
        return None
    except Exception:
        return None
    finally:
        if im is not None:
            try:
                im.close()
            except Exception:
                pass


def _ocr_ruku_blocks(doc, idx, angle, tmpdir):
    """一页多套入库单(2x2 表单、竖排、旋转页, 以及密排多行列表)按套提取编号.

    页面先按 3000px 宽渲染 → 有旋转就转正 → 带坐标 OCR:
      1) 找出含 CGRK / CGDD 的行, 按 y 聚成「行」——容差按字号(0.75*h),
         不能用大容差, 否则密排表格相邻几行会被并成一行;
      2) 行内把 CGRK 与 CGDD 按最近距离配对(不限左右: 采购单号可能在左也可能在右);
      3) 每行编号若页级 OCR 结构不合法, 直接从转正后的整页图裁该行放大重认
         (旋转页也能重认, 不依赖 PDF 坐标映射);
      4) 不再整条带拼图重 OCR, 避免密排表格裁带罩进邻行串号, 也更快.
    返回 [{ruku_no, po_no}, ...], 按页面从上到下、从左到右; 找不到编号行时返回 []."""
    im = None
    try:
        page = doc[idx]
        r = page.rect
        zoom = 3000.0 / (r.width or 1.0)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
        p = os.path.join(tmpdir, "lines_pg%d.png" % idx)
        pix.save(p)
        from PIL import Image as _IMG
        im = _IMG.open(p)
        im.load()
        if angle % 360:
            im2 = im.rotate(angle, expand=True)
            im.close()
            im = im2
            im.save(p)
        W, H = im.size
        k = W / 3000.0
        lines = _ps_ocr_words(p)
        if not lines:
            return []

        def _flat(s):
            return re.sub(r"\s+", "", str(s or "")).upper()

        def _cy(ln):
            return ln.get("y", 0) + ln.get("h", 0) / 2.0

        def _cx(ln):
            return ln.get("x", 0) + ln.get("w", 0) / 2.0

        anchors = []
        for ln in lines:
            t = _flat(ln.get("t"))
            if "CGRK" in t:
                anchors.append({"kind": "ruku", "ln": ln})
            if "CGDD" in t:
                anchors.append({"kind": "po", "ln": ln})
        if not anchors:
            return []

        anchors.sort(key=lambda a: _cy(a["ln"]))
        hs = sorted(float(a["ln"].get("h", 0) or 0) for a in anchors)
        mh = hs[len(hs) // 2] or 30.0
        pos = [a for a in anchors if a["kind"] == "po"]
        rus = [a for a in anchors if a["kind"] == "ruku"]

        # 全局配对: 表单类(2x2)里 CGDD 和 CGRK 常是上下两行、左右错开,
        # 密排列表里则是同一行的左右两列. 用 |dx|+|dy| 取最近的一对,
        # 两种版式都能正确配上, 不需要先按行聚类(行容差顾此失彼).
        pairs = []
        for i, a in enumerate(pos):
            for j, b in enumerate(rus):
                dx = abs(_cx(a["ln"]) - _cx(b["ln"]))
                dy = abs(_cy(a["ln"]) - _cy(b["ln"]))
                pairs.append((dx + dy, i, j))
        pairs.sort()
        used_p, used_r = set(), set()
        blocks = []
        for _c, i, j in pairs:
            if i in used_p or j in used_r:
                continue
            blocks.append({"po": pos[i]["ln"], "ru": rus[j]["ln"]})
            used_p.add(i); used_r.add(j)
        for i, a in enumerate(pos):
            if i not in used_p:
                blocks.append({"po": a["ln"], "ru": None})
        for j, b in enumerate(rus):
            if j not in used_r:
                blocks.append({"po": None, "ru": b["ln"]})
        blocks.sort(key=lambda b: (min(x.get("y", 0) for x in (b["po"], b["ru"]) if x),
                                   min(x.get("x", 0) for x in (b["po"], b["ru"]) if x)))

        # 本页「入库单号相对采购订单号」的常规偏移(表单: 上/下一行; 列表: 同行左右列),
        # 用来预测某侧整行漏认时编号大概在哪; 窄带高度只盖一行字, 不罩到邻行.
        offs = [(_cx(b["ru"]) - _cx(b["po"]), _cy(b["ru"]) - _cy(b["po"]))
                for b in blocks if b.get("po") and b.get("ru")]
        if offs:
            mdx = sorted(o[0] for o in offs)[len(offs) // 2]
            mdy = sorted(o[1] for o in offs)[len(offs) // 2]
        else:
            mdx = mdy = 0.0
        half = max(0.75 * mh, 8.0 * k)

        def _anchor_code(a, tag):
            kind = a["kind"]
            ln = a["ln"]
            t = str(ln.get("t", ""))
            c = None
            if kind == "ruku":
                c = _loose_ruku(t)
            if not c:
                c = _pick_code([t], kind)
            if c and _normalize_code(c, kind)[1]:
                return c
            if angle % 360 == 0:
                # 未旋转页沿用原来的 PDF 裁片重认: 直接按页面坐标高倍渲染, 比
                # 从 3000px 整页图二次放大更清晰(实验里能恢复被读坏的 RD)
                c2 = _reocr_line_code(doc, idx, ln, tmpdir, tag, kind,
                                      unit=(r.width or 1.0) / 3000.0)
                if c2:
                    return c2
            c2 = _reocr_anchor_img(p, ln, tmpdir, tag, kind)
            if c2:
                return c2
            return c or ""

        items = []
        for bi, b in enumerate(blocks):
            ruku = _anchor_code({"kind": "ruku", "ln": b["ru"]}, "hi_r_%d_%d" % (idx, bi)) if b.get("ru") else ""
            po = _anchor_code({"kind": "po", "ln": b["po"]}, "hi_p_%d_%d" % (idx, bi)) if b.get("po") else ""
            # 一侧编号整行都没被 OCR 检出 → 按本页偏移预测位置, 裁窄横带单独放大补认
            if not ruku and b.get("po"):
                ruku = _reocr_band_code(p, _cy(b["po"]) + mdy, half, _cx(b["po"]) + mdx,
                                        tmpdir, "bd_r_%d_%d" % (idx, bi), "ruku") or ""
            if not po and b.get("ru"):
                po = _reocr_band_code(p, _cy(b["ru"]) - mdy, half, _cx(b["ru"]) - mdx,
                                      tmpdir, "bd_p_%d_%d" % (idx, bi), "po") or ""
            if ruku or po:
                items.append({"ruku_no": ruku or "", "po_no": po or ""})
        return items
    except Exception:
        return []
    finally:
        if im is not None:
            try:
                im.close()
            except Exception:
                pass


def extract_ruku_no(text, band_text=None):
    """从入库单 OCR 文本里提取「入库单号」(单据自身编号).

    真实单据的入库单号以 CGRK 开头(采购入库拼音缩写). 先看顶部条带的高分辨率
    OCR, 再看整页文本; 两路都做结构修正, 取最可信的那个. 完全没有 CGRK 时
    才退回「NO:/单号:」标签匹配. 返回字符串或 None."""
    code = _pick_code([band_text, text], "ruku")
    if code:
        return code
    t = re.sub(r"\s+", "", text or "")
    m = re.search(r"(?:NO|No|no|№)\.?[:：]?([0-9A-Za-z][0-9A-Za-z\-/]{4,40})", t)
    if m:
        return m.group(1)
    m = re.search(r"(?:入库单号|入库单编号|单号|单据编号|编号)[:：]?([0-9A-Za-z][0-9A-Za-z\-/]{4,40})", t)
    if m:
        return m.group(1)
    return None


def extract_po_no(text, band_text=None):
    """从入库单 OCR 文本里提取「采购订单号」(对应的采购订单编号).

    真实单据的采购订单号以 CGDD 开头(采购订单拼音缩写), 通常在文档顶部.
    同样先用条带高分辨率 OCR, 再退回整页; 完全没有 CGDD 时才用标签兜底."""
    code = _pick_code([band_text, text], "po")
    if code:
        return code
    t = re.sub(r"\s+", "", text or "")
    m = re.search(r"(?:采购订单号|采购订单编号|采购单号|订单编号|订单号)[:：]?([0-9A-Za-z][0-9A-Za-z\-/]{4,40})", t)
    if m:
        return m.group(1)
    return None


def _export_ruku_xlsx(items, sdir):
    """把一批入库单编号写成 入库单编号.xlsx, 直接放进该文件自己的输出文件夹.

    和分类好的 PDF 待在同一个文件夹, 打开文件夹就能看到编号, 不用再回根目录找.
    items 为空时不生成文件."""
    if not items:
        return
    try:
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "入库单编号"
        ws.append(["供应商", "入库单号", "采购订单号"])
        for it in items:
            ws.append([
                it.get("supplier", ""),
                it.get("ruku_no", ""),
                it.get("po_no", ""),
            ])
        # 列宽自适应(粗略按内容长度)
        for col, width in zip("ABC", (24, 22, 22)):
            ws.column_dimensions[col].width = width
        path = os.path.join(sdir, "入库单编号.xlsx")
        wb.save(path)
        print(f"    📄 编号已导出 → {path}", flush=True)
    except Exception as e:
        print(f"    [提示] 编号导出失败: {e}", flush=True)


def _merge_ruku_items(raw_items):
    """去重: 相同入库单号只留第一行, 缺的采购订单号从后面的行合并进来."""
    items = []
    seen_ruku = {}
    for it in raw_items:
        ruku_no = (it.get("ruku_no") or "").strip()
        po_no = (it.get("po_no") or "").strip()
        if not ruku_no and not po_no:
            continue
        if ruku_no and ruku_no in seen_ruku:
            # 同一入库单号跨页(或重复扫描): 只合并缺失的采购订单号
            if po_no and not seen_ruku[ruku_no].get("po_no"):
                seen_ruku[ruku_no]["po_no"] = po_no
            continue
        it2 = {"ruku_no": ruku_no, "po_no": po_no}
        if ruku_no:
            seen_ruku[ruku_no] = it2
        items.append(it2)
    return items


def extract_ruku_items(ruku_texts):
    """从多个入库单页的 OCR 文本里, 逐页提取「入库单号+采购订单号」, 每张入库单一行.

    参数既可以是纯文本, 也可以是 (整页文本, 顶部条带文本) 二元组——后者识别更准.
    去重靠「入库单号」, 相同入库单号只保留第一行, 采购订单号优先取非空值合并。

    注意: 这个函数按「每页最多一套」提取, 只适合一页一张入库单的旧情形;
    一页多套的走 extract_ruku_items_page(按套裁带 OCR)。"""
    raw = []
    for entry in ruku_texts:
        if isinstance(entry, (tuple, list)):
            text = entry[0] if entry else ""
            band = entry[1] if len(entry) > 1 else None
        else:
            text, band = entry, None
        raw.append({"ruku_no": extract_ruku_no(text, band) or "",
                    "po_no": extract_po_no(text, band) or ""})
    return _merge_ruku_items(raw)


def extract_ruku_items_page(doc, idx, text, angle, tmpdir):
    """单页的入库单编号清单.
    整页文本里能认出「≥2 个 CGRK」→ 说明这一页印了多套, 走按套裁带 OCR
    (一页 2~3 套也能全取到); 只有 1 个(绝大多数单套页) → 保持旧路: 整页文本 +
    顶部条带放大, 不额外花 OCR 时间."""
    flat = re.sub(r"\s+", "", text or "").upper()
    # 每套入库单必有 1 个 CGRK + 1 个 CGDD, 所以「CGRK+CGDD 合计 >= 3」就说明不止一套;
    # 只有 1 套(=2)的常规页仍走旧路(只多一次顶部条带 OCR), 不增加耗时.
    if len(re.findall(r"CGRK|CGDD", flat)) >= 3:
        items = _ocr_ruku_blocks(doc, idx, angle, tmpdir)
        if items:
            return items
    band = _ocr_code_band(doc, idx, tmpdir)
    return extract_ruku_items([(text, band)])


# ---------------- 发票价税合计 ----------------

def extract_invoice_total(text):
    """从发票 OCR 文本提取价税合计(总金额).
    发票'价税合计(大写) ... (小写)¥19860.00' → 取小写金额.
    兜底: 取文中最后一个 ¥ 金额."""
    t = re.sub(r"\s+", "", text).replace(",", "").replace("，", "")
    # 1) (小写)¥xxx —— 价税合计行的小写金额, 该标记最稳定
    m = re.search(r"小写[¥￥]?([0-9]+(?:\.[0-9]{1,2})?)", t)
    if m:
        return float(m.group(1))
    # 2) 价税合计后带 ¥
    m = re.search(r"价税合计.{0,30}?[¥￥]([0-9]+(?:\.[0-9]{1,2})?)", t)
    if m:
        return float(m.group(1))
    # 3) 价税合计后紧跟数字(无¥)
    m = re.search(r"价税合计[^0-9]{0,10}([0-9]+(?:\.[0-9]{1,2})?)", t)
    if m:
        return float(m.group(1))
    # 兜底: 文本里所有 ¥ 金额, 取最大(价税合计恒大于不含税金额和税额)
    amounts = [float(x) for x in re.findall(r"[¥￥]([0-9]+(?:\.[0-9]{1,2})?)", t)]
    return max(amounts) if amounts else None

def _page_sig(doc, idx):
    """页面图像签名: 16x16 灰度小图. 同一张发票重复扫描差异 <1, 不同发票 >5."""
    from PIL import Image as _PILImage
    pix = doc[idx].get_pixmap(dpi=50)
    img = _PILImage.frombytes("RGB", (pix.width, pix.height), pix.samples).convert("L").resize((16, 16))
    return list(img.getdata())

def _sig_diff(a, b):
    return sum(abs(x - y) for x, y in zip(a, b)) / len(a)

SIG_DUP_THRESHOLD = 3.0  # 平均灰度差异低于此值视为同一张发票的重复页

# ---------------- 主流程 ----------------

def collect_pdfs(input_path, tmpdir):
    """解压/遍历, 返回 [(pdf路径, 来源提示名)]."""
    out = []
    if os.path.isfile(input_path) and input_path.lower().endswith(".zip"):
        base = os.path.splitext(os.path.basename(input_path))[0]
        with zipfile.ZipFile(input_path) as z:
            z.extractall(tmpdir)
        root = os.path.join(tmpdir, base) if os.path.isdir(os.path.join(tmpdir, base)) else tmpdir
        for dirpath, _, files in os.walk(root):
            for f in files:
                if f.lower().endswith(".pdf"):
                    out.append((os.path.join(dirpath, f), base))
    elif os.path.isdir(input_path):
        name = os.path.basename(os.path.normpath(input_path))
        if name.startswith("_"):
            name = "未知供应商"  # 内部暂存目录名不作为供应商名
        for dirpath, _, files in os.walk(input_path):
            for f in files:
                if f.lower().endswith(".pdf"):
                    out.append((os.path.join(dirpath, f), name))
    elif os.path.isfile(input_path) and input_path.lower().endswith(".pdf"):
        out.append((input_path, os.path.splitext(os.path.basename(input_path))[0]))
    else:
        sys.exit("输入必须是 zip / 文件夹 / pdf")
    return out

def load_labels(input_path):
    """加载 AI 标注文件 labels.json (与输入文件/目录同目录).
    格式: {
      "pages": {"页码": {"cat":"发票|采购合同|送货单|入库单|空白", "supplier":"短名", "angle":90}},
      "category_supplier": {"发票":"微笑", ...}   # 按类别指定供应商
    }"""
    p_abs = os.path.abspath(input_path)
    d = p_abs if os.path.isdir(p_abs) else os.path.dirname(p_abs)
    p = os.path.join(d, "labels.json")
    if not os.path.isfile(p):
        return {}, None
    try:
        with open(p, encoding="utf-8") as fh:
            data = json.load(fh)
        return data.get("pages", {}), data.get("category_supplier", {})
    except Exception as e:
        print(f"[提示] labels.json 读取失败: {e}")
        return {}, None


def main():
    ap = argparse.ArgumentParser(description="合同文件整理工具")
    ap.add_argument("input", help="输入 zip / 文件夹 / pdf 路径")
    ap.add_argument("-o", "--output", default=DEFAULT_OUT, help="输出目录")
    ap.add_argument("-m", "--mapping", default=os.path.join(HERE, "mapping.json"),
                    help="供应商名映射表 json (可选)")
    ap.add_argument("--date-folder", action="store_true",
                    help="在输出目录下按当天日期(YYYY-MM-DD)建子文件夹")
    args = ap.parse_args()

    out_root = args.output
    if args.date_folder:
        from datetime import date
        out_root = os.path.join(args.output, date.today().strftime("%Y-%m-%d"))

    mapping = {}
    if os.path.isfile(args.mapping):
        try:
            with open(args.mapping, encoding="utf-8") as fh:
                mapping = json.load(fh)
        except Exception as e:
            print(f"[提示] mapping.json 读取失败: {e}")

    # 内部暂存目录名兜底在 collect_pdfs 里处理(以_开头的目录名→"未知供应商")

    # grouped[cat][supplier][doc_key] = [(doc, page_idx, angle)]
    grouped = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))
    doc_names = {}  # doc_key -> 原始文件名(去扩展名), 用于输出命名
    doc_supplier = {}  # id(doc) -> 供应商短名
    doc_amount = {}  # doc_key -> 发票价税合计金额(用于文件夹命名)
    supplier_amount = {}  # 供应商短名 -> 发票金额(累计)
    docs = []
    ruku_list = []  # 收集入库单编号信息, 最后 __RUKU__ 交给界面渲染成可复制的清单
    page_labels, category_supplier = load_labels(args.input)

    try:
        tmpdir = tempfile.mkdtemp(prefix="org_")  # 放系统 Temp, 不主动删除(由系统清理)
        pdf_list = collect_pdfs(args.input, tmpdir)
        print(f"共 {len(pdf_list)} 个 PDF 待处理\n", flush=True)
        for di, (path, fallback_name) in enumerate(pdf_list, 1):
            fname = os.path.basename(path)
            try:
                doc = pymupdf.open(path)
            except Exception as e:
                # 文件损坏/不是有效 PDF → 跳过, 不中断整个流程
                print(f"[{di}/{len(pdf_list)}] ⚠ 跳过 {fname}: 文件无法打开({e})", flush=True)
                continue
            docs.append(doc)
            docno = len(docs)  # 用于临时文件名唯一化
            doc_key = f"d{docno}"  # 每个上传文件一个独立 key, 用于避免跨文件合并
            doc_names[doc_key] = os.path.splitext(fname)[0]  # 去扩展名, 供命名
            print(f"[{di}/{len(pdf_list)}] ▶ {fname} (共{len(doc)}页)", flush=True)
            doc_pages = []  # (cat, page_idx, angle)
            page_texts = []
            cat_texts = []  # (cat, text) 供发票金额提取
            text_by_page = {}  # page_idx -> ocr text
            for i in range(len(doc)):
                lab = page_labels.get(str(i + 1))
                if lab and str(lab.get("cat", "")).strip() in ("空白", "blank", "透印", "删除"):
                    print(f"    p{i+1}: AI标注空白 → 删除", flush=True)
                    continue
                # AI 已标注类别的页信任 AI, 不做空白检测(避免误删)
                if not lab and is_blank_page(doc[i].get_pixmap(dpi=60)):
                    print(f"    p{i+1}: 空白页 → 删除", flush=True)
                    continue
                cat = lab.get("cat") or None if lab else None
                has_angle = lab and lab.get("angle") is not None
                if has_angle:
                    # AI 已标角度: 跳过 OCR 转正, 直接用标注角度, 大幅提速
                    angle = int(lab["angle"]) % 360
                    text = ""
                    print(f"    p{i+1}: {cat or '未分类'} (AI标注, 角度{angle})", flush=True)
                else:
                    png = page_image(doc, i, tmpdir, tag=f"d{docno}")
                    text, angle = ocr_image(png)
                    page_texts.append(text)
                    if lab:
                        cat = lab.get("cat") or None
                        print(f"    p{i+1}: {cat or '未分类'} (AI标注, 角度{angle})", flush=True)
                    else:
                        cat = classify(text, fname)
                        print(f"    p{i+1}: {cat or '未分类'} (转正角度{angle})", flush=True)
                doc_pages.append([cat, i, angle, lab])  # 未分类也保留, 不丢弃
                if text:
                    text_by_page[i] = text
                    cat_texts.append((cat, i, text))
            if not doc_pages:
                print("    ⚠ 整份无有效页", flush=True)
                continue
            sup = shorten(doc_supplier_name(page_texts, fallback_name), mapping)
            doc_supplier[id(doc)] = sup
            # 金额只看发票页; 双保险去重: ①发票号码相同 ②页面图像相似(重复扫描) → 同一张发票
            # 同一张发票多页金额不一致时说明有 OCR 误读, 取组内最小值(误读多为丢小数点虚高)
            inv_pages = [(i, t) for c, i, t in cat_texts if c == "发票"]
            if inv_pages:
                groups = []  # 每张发票一组: [号码, 签名, [金额,...]]
                for i, t in inv_pages:
                    a = extract_invoice_total(t)
                    if a is None or a <= 0:
                        continue
                    num_m = re.search(r"发票号码[:：.]?([0-9A-Za-z\-]{10,})", re.sub(r"\s+", "", t))
                    num = num_m.group(1).upper() if num_m else None
                    sig = _page_sig(doc, i)
                    placed = False
                    for g in groups:
                        same_num = (num and g[0] and num == g[0])
                        same_img = _sig_diff(sig, g[1]) < SIG_DUP_THRESHOLD
                        if same_num or same_img:
                            if a not in g[2]:
                                g[2].append(a)
                            if num and not g[0]:
                                g[0] = num
                            print(f"    [去重] p{i+1} 与已计发票重复({a:.2f}), 组内金额={g[2]}", flush=True)
                            placed = True
                            break
                    if not placed:
                        groups.append([num, sig, [a]])
                        print(f"    [发票] p{i+1}: {a:.2f}", flush=True)
                inv_amt = 0.0
                for num, sig, amts in groups:
                    if len(amts) > 1:
                        chosen = min(amts)
                        print(f"    [金额分歧] 同一发票读出多个金额{amts} → 取 {chosen:.2f}", flush=True)
                    else:
                        chosen = amts[0]
                    inv_amt += chosen
                doc_amount[doc_key] = inv_amt if groups else None
                if groups:
                    supplier_amount[sup] = supplier_amount.get(sup, 0.0) + inv_amt
                    print(f"    💰 发票金额(去重后{len(groups)}张): {inv_amt:.2f}", flush=True)
                else:
                    print(f"    [提示] 未识别出发票金额", flush=True)
            else:
                doc_amount[doc_key] = None
                print(f"    [提示] 未识别出发票页", flush=True)
            # 入库单：不判断金额、不删除，一律保留；提取「入库单号(NO)」和「采购订单号」。
            # 关键：只要文件里「有入库单页」就提取，且逐页提取(每张入库单一行)，不再只取第一个。
            cats_in_doc = [c for c, _, _, _ in doc_pages]
            if "入库单" in cats_in_doc:
                # 入库单页逐页提取编号。一页可能上下印了好几套入库单(一页 2~3 张),
                # 所以 extract_ruku_items_page 会先定位每套的「CGRK...」锚点,
                # 再按套裁带单独 OCR —— 每套各得一个入库单号 + 采购订单号。
                ruku_raw = []
                for cat, i, angle, _lab in doc_pages:
                    if cat != "入库单":
                        continue
                    items = extract_ruku_items_page(
                        doc, i, text_by_page.get(i, ""), angle, tmpdir)
                    if len(items) > 1:
                        print(f"    p{i+1}: 一页识别到 {len(items)} 套入库单", flush=True)
                    ruku_raw.extend(items)
                for it in _merge_ruku_items(ruku_raw):
                    ruku_list.append({
                        "supplier": sup,
                        "src": fname,
                        "ruku_no": it.get("ruku_no", ""),
                        "po_no": it.get("po_no", ""),
                    })
                    print(f"    📋 入库单号={it.get('ruku_no') or '(未识别)'}  采购订单号={it.get('po_no') or '(未识别)'}", flush=True)
            for cat, i, angle, lab in doc_pages:
                # 供应商优先级: 页级标注 > 类别级标注 > 整份识别
                s = None
                if lab:
                    s = lab.get("supplier") or (category_supplier.get(cat) if cat else None)
                # grouped[cat][supplier][doc_key] 记录每页归属的原始文档, 避免跨文件合并
                grouped[cat or "未分类"][shorten(s, mapping) if s else sup][doc_key].append((doc, i, angle))
        # 输出: 以「上传文件」为单位建文件夹(每个文件独立, 不合并), 命名「供应商名_原文件名」
        os.makedirs(out_root, exist_ok=True)
        print("\n===== 输出 =====")
        # 重组: doc_key -> cat -> [(doc,page,angle)]  (同时算主供应商)
        doc_buckets = defaultdict(lambda: defaultdict(list))
        doc_main_sup = {}
        for cat in CATS + ("未分类",):
            for sup, by_doc in grouped[cat].items():
                for doc_key, plist in by_doc.items():
                    valid = [(d, i, a) for d, i, a in plist]
                    if not valid:
                        continue
                    doc_buckets[doc_key][cat].extend(valid)
                    doc_main_sup[doc_key] = doc_main_sup.get(doc_key, {})
                    doc_main_sup[doc_key][sup] = doc_main_sup[doc_key].get(sup, 0) + len(valid)

        from PIL import Image as _IMG
        import io as _io
        _IMG.MAX_IMAGE_PIXELS = None  # 本机扫描件, 放宽超大图限制

        for doc_key, by_cat in doc_buckets.items():
            src_name = doc_names.get(doc_key, doc_key)  # 原始上传文件名(去扩展名)
            # 主供应商: 取页数最多的供应商
            sup_counts = doc_main_sup.get(doc_key, {})
            main_sup = max(sup_counts, key=sup_counts.get) if sup_counts else "未知供应商"

            # 文件夹名: 「供应商名_原文件名」; 若原文件名已含供应商则只保留原文件名
            if main_sup in src_name or not src_name:
                folder = src_name
            else:
                folder = f"{main_sup}_{src_name}"
            sdir = os.path.join(out_root, folder)
            os.makedirs(sdir, exist_ok=True)
            # 这个文件的入库单编号单独导一份, 和它的分类 PDF 放同一个文件夹
            _export_ruku_xlsx(
                [it for it in ruku_list
                 if os.path.splitext(it.get("src", ""))[0] == src_name],
                sdir)

            for cat, plist in by_cat.items():
                if not plist:
                    continue
                # 先渲染每页为 JPEG(大幅压缩扫描件), 再按 50MB 上限分卷输出
                rendered = []  # (img_bytes, w, h)
                for d, i, a in plist:
                    pix = d[i].get_pixmap(dpi=DPI)
                    if a % 360:
                        im = _IMG.open(_io.BytesIO(pix.tobytes("png")))
                        im = im.rotate(a % 360, expand=True)
                        buf = _io.BytesIO()
                        im.save(buf, "JPEG", quality=JPEG_QUALITY)
                        img_bytes = buf.getvalue()
                        im.close()
                        if a % 180 == 90:
                            rendered.append((img_bytes, pix.height, pix.width))
                        else:
                            rendered.append((img_bytes, pix.width, pix.height))
                    else:
                        img_bytes = pix.tobytes("jpg", jpg_quality=JPEG_QUALITY)
                        rendered.append((img_bytes, pix.width, pix.height))

                # 按 50MB 分卷
                max_bytes = MAX_FILE_MB * 1024 * 1024
                parts = []
                cur = pymupdf.open()
                cur_size = 0
                for img_bytes, w, h in rendered:
                    if cur.page_count and cur_size + len(img_bytes) > max_bytes:
                        parts.append(cur)
                        cur = pymupdf.open()
                        cur_size = 0
                    new_page = cur.new_page(width=w, height=h)
                    new_page.insert_image(new_page.rect, stream=img_bytes)
                    cur_size += len(img_bytes)
                if cur.page_count:
                    parts.append(cur)

                # 命名: 类别.pdf; 分卷加 _1/_2
                stem = cat
                for idx, part in enumerate(parts, 1):
                    if len(parts) == 1:
                        out_path = os.path.join(sdir, f"{stem}.pdf")
                    else:
                        out_path = os.path.join(sdir, f"{stem}_{idx}.pdf")
                    page_n = part.page_count
                    # 若目标文件正被占用(如用户开着旧的同名 PDF 查看),
                    # 直接覆盖会抛 PermissionError; 这里自动改用带时间戳的新文件名,
                    # 避免整个任务因单个文件占用而崩溃.
                    try:
                        part.save(out_path)
                    except (PermissionError, OSError) as e:
                        ts = time.strftime("%H%M%S")
                        alt = os.path.join(sdir, f"{stem}_{ts}.pdf")
                        part.save(alt)
                        out_path = alt
                        print(f"    [提示] {os.path.basename(sdir)}/{os.path.basename(out_path)} 原文件被占用, 已改存为 {os.path.basename(alt)}")
                    part.close()
                    size_mb = os.path.getsize(out_path) / 1024 / 1024
                    print(f"  {folder}/{os.path.basename(out_path)}  ({page_n}页, {size_mb:.1f}MB)")
        # 把识别到的入库单号/采购订单号汇成一行 JSON 交给界面(__RUKU__ 前缀会被 app.py 抽走,
        # 不混进滚动日志), 界面上渲染成可复制的清单.
        # Excel 表格不在这里写了, 已按「每个文件一份」写进各自的输出文件夹(见 _export_ruku_xlsx).
        if ruku_list:
            print("__RUKU__" + json.dumps({"items": ruku_list}, ensure_ascii=False))
        print(f"\n完成 → {out_root}")
    finally:
        for d in docs:
            d.close()
        # 临时目录放系统 Temp, 不主动删除(避免触发批量删除拦截; 由 Windows 定期清理)

if __name__ == "__main__":
    main()

#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""格式填写: 从上传的资料里抠出「付款单」要填的七栏.

资料通常是这几类混在一起:
    需求申请单(OA 打印页, 多为扫描件)  → 申请单号 / 申请人 / 申请部门 / 申请事由
    发票(电子发票, 有文字层)            → 销售方全称 / 税额分类(照相器材) / 价税合计
    京东付款单 / 合同                    → 合同编号兜底

约定:
    主题      = {销售方全称}*{发票分类}
    付款事由  = 主题 + 4 空格 + {发票价税合计}元
    付款类型(预付/报销/挂账/付) 不写, 由使用者自己补

取数不靠上下文猜, 而是按「标签在左、值在右」的表格坐标配对; 没有文字层的
扫描页交给 Windows 自带 OCR(ocr_words.ps1, 带坐标) 处理。
"""
import os
import re
import sys
import json
import glob
import shutil
import tempfile
import subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
OCR_WORDS_PS1 = os.path.join(HERE, "ocr_words.ps1")
DPI = 200
EXTS = (".pdf", ".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff")

def _load_our_side():
    """我方主体关键词(可空): 发票上有购方/销方两个公司名, 靠这个把自己排掉.
    来源(都可选, 合并去重): 环境变量 CT_OUR_SIDE / 工具目录 我方简称.txt
    (每行一个或逗号分隔, # 开头为注释). 留空时只按「购方在左、销方在右」的版式判断."""
    vals = []
    env = os.environ.get("CT_OUR_SIDE", "")
    if env.strip():
        vals.extend(x.strip() for x in env.replace("，", ",").split(",") if x.strip())
    p = os.path.join(HERE, "我方简称.txt")
    try:
        if os.path.exists(p):
            with open(p, encoding="utf-8") as fh:
                for ln in fh:
                    ln = ln.split("#", 1)[0].strip()
                    if ln:
                        vals.extend(x.strip() for x in ln.replace("，", ",").split(",") if x.strip())
    except Exception:
        pass
    out = []
    for v in vals:
        if v and v not in out:
            out.append(v)
    return tuple(out)


# 我方主体: 发票上有购方/销方两个公司名, 靠这个把自己排掉（未配置时为空, 走版式位置判断）
OUR_SIDE = _load_our_side()

COMPANY_RE = re.compile(r"[\u4e00-\u9fa5（）()]{2,30}?(?:股份有限公司|有限责任公司|有限公司|集团|公司)")
AMOUNT_NUM_RE = re.compile(r"\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d+(?:\.\d{1,2})?")
# 合同编号: BDHT-20261123968 / CGDD100ZC260900296(CGDD 后面夹着 WL/RD/ZC 字母)
CONTRACT_NO_RE = re.compile(r"BDHT[-－]?\d{6,}|CGDD[0-9A-Z]{10,}")
# WPSQ 申请单号: 分隔符常被 OCR 认成 · 一 ． ％ £ 之类, 一律当噪声跳过.
# 末段 3 位也常丢前导 0(063 → 63)或被认成别的符号, 所以允许 2~3 位, 不足补 0.
REQ_NO_RE = re.compile(r"WPSQ[^0-9]{0,8}(\d{8})[^0-9]{0,8}(\d{2,3})")
# 研发采购申请单的单据编号: SZBD-RD260909-2043
REQ_NO_RD = re.compile(r"SZBD[-\u2010-\u2015]?([A-Z]{2}\d{5,7})[-\u2010-\u2015]?(\d{2,4})")
# 取值时的「这其实是隔壁标签」判据, 防止申请人取到「申请单编号」
LABEL_TAIL_RE = re.compile(r"(编号|名称|日期|时间|部门|单号|主题|事由|金额|数量|单位|人|号)$")
# OA 打印页底部的流程表里常有「申请人验收 | 同意」这种行. 标签匹配会命中
# 「申请人」, 右边取到的是「同意」——拿这个当人名就闹笑话了.
JUNK_VALUE = {"同意", "不同意", "通过", "驳回", "拒绝", "已阅", "跳过", "待审批",
              "审批中", "作废", "撤销", "暂存", "已提交", "提交", "发起", "结束"}
# 「申请人验收」「部门审批」这类是流程节点名, 不是字段标签
LABEL_NOISE = re.compile(r"(验收|审批|审核|确认|抄送|节点)")

# OA 打印页那种细字, Windows OCR 常把这几个字认混(申→丰/甲、请→清/适)。
# 只用于「标签比对」, 不碰取到的值本身。
_CONFUSE = str.maketrans("清适情青丰甲由电補", "请请请请申申申申补")


def log(msg=""):
    print(msg, flush=True)


# ---------------------------------------------------------------- 基础工具

def _norm(s):
    """去掉空白和冒号, 只用于标签比对"""
    return re.sub(r"[\s:：]+", "", s or "")


def _clean(s):
    return re.sub(r"[ \t\u3000]+", " ", (s or "")).strip()


def _clean_cn(s):
    """去掉中文之间的空格(OCR 逐字识别会插空格), 保留英文词之间的空格."""
    s = _clean(s)
    cn = r"\u4e00-\u9fa5，。、；：（）【】《》「」！？—·"
    s = re.sub(r"(?<=[%s])\s+(?=[%s])" % (cn, cn), "", s)
    return s.strip()


def _lbl_norm(s):
    return re.sub(r"\s+", "", s or "").translate(_CONFUSE)


def _flex(lb):
    """把标签变成「字之间允许任意空白」的正则, 对付 OCR 插空格"""
    return r"\s*".join(re.escape(c) for c in lb)


def group_rows(lines):
    """把文字行按纵坐标聚成「表格行」, 行内按横坐标排序.

    OCR 出来的行顺序不一定可靠, 但坐标是可靠的. 同一行的文字纵坐标差通常
    不超过半个字高, 据此聚行.
    """
    rows = []
    for ln in sorted(lines, key=lambda l: (l["y"], l["x"])):
        cy = ln["y"] + ln["h"] / 2.0
        for r in rows:
            tol = max(6.0, 0.55 * max(ln["h"], r["h"]))
            if abs(r["cy"] - cy) <= tol:
                r["items"].append(ln)
                r["cy"] = (r["cy"] * r["n"] + cy) / (r["n"] + 1)
                r["n"] += 1
                r["h"] = max(r["h"], ln["h"])
                break
        else:
            rows.append({"cy": cy, "n": 1, "h": ln["h"], "items": [ln]})
    for r in rows:
        r["items"].sort(key=lambda l: l["x"])
    rows.sort(key=lambda r: r["cy"])
    return rows


def find_value(rows, labels, max_dist=None, min_sim=0.75):
    """按标签取值: 标签那格右边最近的格子就是值.

    labels 按长度倒序匹配(避免「申请人」吃掉「申请单编号」); 标签比对前先把
    OCR 常见认混的字归一(申/丰/甲, 请/清/适), 再允许一点编辑距离.
    Windows OCR 给中文会在字之间插空格, 所以比对一律去空白.
    """
    labels = sorted(labels, key=len, reverse=True)
    pairs = [(lb, _lbl_norm(lb)) for lb in labels]

    def _out(v):
        # 值前面偶尔粘着 OCR 分出来的冒号(如 "：深圳xx公司"), 填表时去掉
        return _clean_cn(v).lstrip(":： ").strip()

    for r in rows:
        items = r["items"]
        for i, it in enumerate(items):
            t = it["t"]
            t_ns = _lbl_norm(t)
            if not t_ns:
                continue
            for lb, nlb in pairs:
                hit = nlb in t_ns
                if hit and LABEL_NOISE.search(t_ns.replace(nlb, "", 1)):
                    # 「申请人验收」是流程节点名, 后面跟的是审批结果, 不是字段值
                    hit = False
                if not hit and len(t_ns) >= 2 and len(t_ns) == len(nlb):
                    # 只允许「等长」的模糊命中(申清人/申情人 → 申请人).
                    # 一旦允许差一个字, 表头里折行的「申请」和「申请人」相似度就有 0.8,
                    # 会把「申请数量」这列的值当成申请人了.
                    from difflib import SequenceMatcher
                    hit = SequenceMatcher(None, t_ns, nlb).ratio() >= min_sim
                if not hit:
                    continue
                # 1) 标签和值挤在同一格:「申请人：张三」
                if len(t_ns) > len(nlb) + 1:
                    for sep in ("：", ":"):
                        if sep in t:
                            v = _out(t.split(sep, 1)[1])
                            if v and re.sub(r"\s", "", v) not in JUNK_VALUE:
                                return v
                    # OCR 把标签和值并成一格且没有冒号: 「单据编号 ZCCGSQ...」
                    # 只认标签在格首的情况, 防止短标签(部门/户名)误吃别的字段
                    tf = re.sub(r"\s+", "", t)
                    if tf.startswith(lb) and len(tf) > len(lb):
                        v = _out(tf[len(lb):])
                        if v and re.sub(r"\s", "", v) not in JUNK_VALUE:
                            return v
                # 2) 标签是独立一格, 值在它右边
                for nxt in items[i + 1:]:
                    gap = nxt["x"] - (it["x"] + it["w"])
                    if gap <= -it["w"] * 0.3:
                        continue
                    if max_dist is not None and gap > max_dist:
                        break
                    v = _out(nxt["t"])
                    nv = _lbl_norm(v)
                    if not v or nv == nlb:
                        continue
                    # 「同意/通过/驳回」这类审批结果不能当字段值
                    if re.sub(r"\s", "", v) in JUNK_VALUE:
                        continue
                    # 右边这格还是标签(表格里标签挨着标签) → 说明这一行这个标签
                    # 后面没有值, 换下一行找, 不能越过标签去拿更右边的格子
                    if len(nv) <= 8 and LABEL_TAIL_RE.search(nv):
                        break
                    return v
    return ""


# ---------------------------------------------------------------- 读取页面

def _ps_ocr_lines(png_path):
    """调 Windows OCR 拿带坐标的文字行. 引擎会间歇性抽风, 带退避重试."""
    delays = (0, 1, 2, 4, 8, 15)
    last = []
    for wait in delays:
        if wait:
            import time
            time.sleep(wait)
        si = None
        if os.name == "nt":
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            si.wShowWindow = 0
        try:
            r = subprocess.run(
                ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
                 "-File", OCR_WORDS_PS1, "-ImagePath", png_path],
                capture_output=True, timeout=180, startupinfo=si)
        except Exception as e:
            last = []
            continue
        out = r.stdout.decode("utf-8", errors="replace")
        i = out.find("{")
        if i < 0:
            continue
        try:
            obj = json.loads(out[i:])
        except Exception:
            continue
        lines = obj.get("lines") or []
        if isinstance(lines, dict):
            lines = [lines]
        lines = [l for l in lines if _clean(l.get("t"))]
        if lines:
            return lines
        # 一张图认不出字也可能是真空白页, 但只要 stderr 有异常就再试
        if "异常" not in r.stderr.decode("gbk", errors="ignore"):
            return lines
        last = lines
    return last


def _pdf_lines(page):
    """PDF 文字层按段落行取, 带 bbox; 扫描页返回空."""
    lines = []
    try:
        d = page.get_text("dict")
    except Exception:
        return lines
    for blk in d.get("blocks", []):
        if blk.get("type") != 0:
            continue
        for ln in blk.get("lines", []):
            txt = _clean("".join(s.get("text", "") for s in ln.get("spans", [])))
            if not txt:
                continue
            x0, y0, x1, y1 = ln["bbox"]
            lines.append({"t": txt, "x": x0, "y": y0,
                          "w": max(1.0, x1 - x0), "h": max(1.0, y1 - y0)})
    return lines


def _enhance(img):
    """扫描页先灰度、放大 2 倍、锐化再送 OCR.

    实测同一张 OA 打印页: 直接 OCR 只认对 2 个字段名, 处理后能认对 5 个,
    人名/编号这类小节也能认准。返回 (增强图, 放大倍数)。
    """
    import cv2
    g = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    up = cv2.resize(g, None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)
    bl = cv2.GaussianBlur(up, (0, 0), 3)
    sh = cv2.addWeighted(up, 1.6, bl, -0.6, 0)
    return sh, 2.0


def _imread(path):
    """OpenCV 的 imread 不认中文路径, 走 numpy 解码."""
    import cv2
    import numpy as np
    try:
        return cv2.imdecode(np.fromfile(path, dtype=np.uint8), cv2.IMREAD_COLOR)
    except Exception:
        return None


def _imwrite(path, img):
    import cv2
    import numpy as np
    ext = os.path.splitext(path)[1] or ".png"
    ok, buf = cv2.imencode(ext, img)
    if ok:
        buf.tofile(path)
    return ok


def _ocr_enhanced(png_path, tmpdir):
    """对图片做增强后 OCR, 并把坐标换算回原尺寸."""
    img = _imread(png_path)
    if img is None:
        return _ps_ocr_lines(png_path)
    h, w = img.shape[:2]
    if max(w, h) > 4000:  # 本来就够大, 再放大没必要
        return _ps_ocr_lines(png_path)
    enh, s = _enhance(img)
    p2 = os.path.join(tmpdir, os.path.splitext(os.path.basename(png_path))[0] + "_enh.png")
    _imwrite(p2, enh)
    lines = _ps_ocr_lines(p2)
    if not lines:
        lines = _ps_ocr_lines(png_path)
    return [{"t": l["t"], "x": l["x"] / s, "y": l["y"] / s,
             "w": l["w"] / s, "h": l["h"] / s} for l in lines]


def read_document(path, tmpdir):
    """返回 [{'lines': [...], 'text': '...'}, ...] 一个元素一页."""
    ext = os.path.splitext(path)[1].lower()
    pages = []
    if ext == ".pdf":
        import pymupdf
        doc = pymupdf.open(path)
        for i, pg in enumerate(doc):
            lines = _pdf_lines(pg)
            text = "\n".join(l["t"] for l in lines)
            if len(re.sub(r"\s", "", text)) < 30:
                png = os.path.join(tmpdir, "p%03d.png" % (i + 1))
                try:
                    pg.get_pixmap(dpi=DPI).save(png)
                    lines = _ocr_enhanced(png, tmpdir)
                except Exception:
                    lines = []
                text = "\n".join(l["t"] for l in lines)
            pages.append({"lines": lines, "text": text})
        doc.close()
    elif ext in (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"):
        lines = _ocr_enhanced(path, tmpdir)
        pages.append({"lines": lines, "text": "\n".join(l["t"] for l in lines)})
    else:
        return []
    return pages


# ---------------------------------------------------------------- 判断单据类型

def classify(pages):
    """按特征打分定类型.

    不能靠「有没有某个词」一刀切: 采购合同里也会写「增值税」「发票」, 发票里
    也会出现「订单号」. 所以各类各给几组特征打分, 取最高的那类.
    """
    t = re.sub(r"\s", "", "\n".join(p["text"] for p in pages))
    sc = {"invoice": 0, "contract": 0, "req": 0, "jd": 0}

    if "发票号码" in t:
        sc["invoice"] += 5
    if "价税合计" in t:
        sc["invoice"] += 3
    if "购买方" in t:
        sc["invoice"] += 2
    if "销售方" in t:
        sc["invoice"] += 2
    if "税率" in t or "征收率" in t:
        sc["invoice"] += 1
    if "电子发票" in t:
        sc["invoice"] += 3

    if "甲方" in t:
        sc["contract"] += 2
    if "乙方" in t:
        sc["contract"] += 2
    if "合同编号" in t:
        sc["contract"] += 2
    if "采购合同" in t:
        sc["contract"] += 3
    if "签订" in t or "合同金额" in t:
        sc["contract"] += 1
    if re.search(r"BDHT\d|CGDD\d", t):
        sc["contract"] += 1

    if "资产验收入库单" in t:
        sc["req"] += 6
    if "采购申请单" in t or "研发采购申请单" in t:
        sc["req"] += 5
    if re.search(r"ZCRK|ZCCG", t):
        sc["req"] += 3
    if "需求申请" in t:
        sc["req"] += 4
    if re.search(r"WPSQ", t):
        sc["req"] += 4
    # 研发采购申请单的编号形如 SZBD-RD260909-2043
    if re.search(r"SZBD[-\u2010-\u2015]?[A-Z]{2}\d{5,7}", t):
        sc["req"] += 4
    if "申请单编号" in t or "单据编号" in t:
        sc["req"] += 2
    if "入库单" in t:
        sc["req"] += 2
    if "审批流程" in t and "申请人" in t:
        sc["req"] += 2

    if "订单编号" in t or "订单支付金额" in t:
        sc["jd"] += 3
    if "京东" in t:
        sc["jd"] += 2
    # 订单截图没有「京东」字样, 但有订单号 + 十几位数字
    if "订单号" in t and re.search(r"(?<!\d)\d{13,}(?!\d)", t):
        sc["jd"] += 4

    best, score = "other", 0
    for k, v in sc.items():
        if v > score:
            best, score = k, v
    # 分数太低就说明不是这几类单据(比如随手拍的照片)
    if score < 3:
        return "other"
    return best


KIND_LABEL = {
    "invoice": "发票",
    "req": "需求申请单",
    "jd": "京东付款单",
    "contract": "合同",
    "other": "其他",
}


# ---------------------------------------------------------------- 各类单据取数

def _all_rows(pages):
    rows = []
    for p in pages:
        rows.extend(group_rows(p["lines"]))
    return rows


def _money(s):
    try:
        return float(s.replace(",", ""))
    except Exception:
        return None


def _invoice_parties(rows):
    """发票上「名称：」出现两次(购方在左、销方在右), 按横坐标分左右.

    不能靠「公司名里有没有某几个字」来判断我方 —— 集团里换个主体就废了.
    """
    marks = []
    for r in rows:
        items = r["items"]
        for i, it in enumerate(items):
            if "名称" not in re.sub(r"\s", "", it["t"]):
                continue
            for nxt in items[i + 1:]:
                if nxt["x"] <= it["x"] + it["w"] * 0.5:
                    continue
                v = _clean_cn(nxt["t"])
                if COMPANY_RE.search(v):
                    marks.append((it["x"], v))
                break
    marks.sort()
    buyer = marks[0][1] if marks else ""
    seller = marks[-1][1] if len(marks) > 1 else ""
    if not seller and len(marks) == 1:
        seller = marks[0][1]
        buyer = ""
    return buyer, seller


def _spec_value(rows):
    """发票的「规格型号」列(O / Osmo Pocket 4P 这种).

    按**左边界**对齐取, 不能用格子中心——发票上「项目名称」那一格特别宽,
    用中心点判会把它也圈进来.
    """
    for ri, r in enumerate(rows):
        for it in r["items"]:
            if "规格型号" not in re.sub(r"\s", "", it["t"]):
                continue
            x0 = it["x"]
            for r2 in rows[ri + 1: ri + 4]:
                for c in r2["items"]:
                    v = _clean_cn(c["t"])
                    if v and abs(c["x"] - x0) <= 20 and re.search(r"[A-Za-z0-9]", v):
                        return v
            return ""
    return ""


def parse_invoice(pages):
    """发票: 销售方全称 / 分类(照相器材) / 价税合计."""
    rows = _all_rows(pages)
    text = "\n".join(p["text"] for p in pages)
    flat = re.sub(r"[ \t\u3000]+", " ", text)

    out = {"seller": "", "category": "", "item_name": "", "spec": "", "amount": None,
           "buyer": "", "inv_no": ""}

    # 1) 物料: 发票明细第一列的形态是「*分类*商品名称」.
    #    商品名常折行——既可能在**同一行**里被切段(京东那张就是「…口袋电」+「影机 OP灵眸…」),
    #    也可能掉到下面几行(「恒温」/「恒湿箱」), 两种都要接回来.
    for ri, r in enumerate(rows):
        for it in r["items"]:
            m = re.match(r"\*([^*\s]{2,12})\*\s*(.*)$", it["t"].strip())
            if not m:
                continue
            out["category"] = _clean(m.group(1))
            segs = [_clean_cn(m.group(2))]
            x0, cy0 = it["x"], r["cy"]
            # 同一行里紧跟着、同一列的格(列太窄, 一行内就折成两段)
            for c in r["items"][r["items"].index(it) + 1:]:
                t2 = c["t"].strip()
                if abs(c["x"] - x0) > 24:
                    continue
                if re.match(r"^[\d.,¥￥%]+$", t2):
                    continue
                segs.append(_clean_cn(t2))
            # 下面几行同一列的格
            for r2 in rows[ri + 1: ri + 4]:
                if r2["cy"] - cy0 > it["h"] * 3:
                    break
                for c in r2["items"]:
                    t2 = c["t"].strip()
                    if abs(c["x"] - x0) <= 24 and not re.match(r"^[\d.,¥￥%]+$", t2):
                        segs.append(_clean_cn(t2))
                        break
            out["item_name"] = _clean("".join(segs))
            break
        if out["category"]:
            break
    if not out["category"]:
        m = re.search(r"\*([^*\n]{2,12})\*", flat)
        if m:
            out["category"] = _clean(m.group(1))

    # 1b) 规格型号: 商品名是整条电商标题时, 靠它收敛成「品牌 + 型号」
    out["spec"] = _spec_value(rows)

    # 2) 买卖双方: 按「名称：」标签的左右位置分(购方在左、销方在右)
    buyer, seller = _invoice_parties(rows)
    if not seller:
        # 退路: 把所有公司名捞出来, 排掉我方主体
        names = []
        for n in COMPANY_RE.findall(flat):
            n = _clean(n)
            if n and n not in names:
                names.append(n)
        mine = [n for n in names if any(k in n for k in OUR_SIDE)]
        others = [n for n in names if n not in mine]
        buyer = buyer or (mine[0] if mine else (names[0] if len(names) >= 2 else ""))
        seller = others[0] if others else (names[1] if len(names) >= 2 else "")
    out["buyer"], out["seller"] = buyer, seller

    # 3) 发票号码: 20 位数字
    m = re.search(r"(?<!\d)(\d{20})(?!\d)", flat)
    if m:
        out["inv_no"] = m.group(1)

    # 4) 价税合计: 优先「价税合计」那几行, 其次「大写 + ¥」那一行, 最后取最大金额
    cand = []
    for r in rows:
        line = " ".join(i["t"] for i in r["items"])
        numbers = [_money(x) for x in AMOUNT_NUM_RE.findall(line)]
        numbers = [x for x in numbers if x and x >= 0.01]
        if not numbers:
            continue
        if "价税合计" in line or "小写" in line:
            cand.append(("pz", max(numbers)))
        elif ("圆" in line or "元整" in line) and ("¥" in line or "￥" in line):
            cand.append(("dx", max(numbers)))
    if cand:
        out["amount"] = cand[0][1]
    else:
        allm = [_money(x) for x in AMOUNT_NUM_RE.findall(flat)]
        allm = [x for x in allm if x and 0.01 <= x <= 100000000]
        if allm:
            out["amount"] = max(allm)
    return out


def _fix_dept_sep(v):
    """部门多值时原文是逗号, OCR 常把逗号认成「一」(国际营销中心一综合服务部).
    只在后半段看起来确实是部门名时才改回来, 免得把「第一事业部」改坏."""
    if not v or "一" not in v:
        return v
    head, _, tail = v.partition("一")
    if not head or not tail:
        return v
    known = ("综合", "销售", "采购", "财务", "人力", "行政", "研发", "生产", "品质",
             "供应链", "市场", "品牌", "客服", "信息", "物流", "法务", "审计",
             "工程", "设备", "自动化", "国际", "运营", "设计", "技术", "质控")
    return (head + "," + tail) if tail.startswith(known) else v


def _fix_text(v):
    """申请表里几个固定的 OCR 认混字, 以及句尾标点被认成 · 的情况."""
    if not v:
        return v
    for a, b in (("拍得", "拍摄"), ("拍提", "拍摄"), ("申 请", "申请")):
        v = v.replace(a, b)
    v = v.strip()
    tail_fixed = False
    while v and v[-1] in "·．. ":
        v = v[:-1].rstrip()
        tail_fixed = True
    if tail_fixed and v and not v.endswith(("。", "！", "？", "，", "、", "）", ")")):
        v += "。"
    return v


def _column_value(rows, header, max_skip=8):
    """按表头的位置取下面数据行同一列的值(表格类单据专用).

    「项目代码」这种在明细表里, 标签和值不在同一行, 只能靠列位置对齐.
    """
    for ri, r in enumerate(rows):
        for it in r["items"]:
            h = re.sub(r"\s", "", it["t"])
            if header not in h or len(h) > len(header) + 4:
                continue
            x0 = it["x"] - 14
            x1 = it["x"] + it["w"] + 45
            for r2 in rows[ri + 1: ri + 1 + max_skip]:
                for c in r2["items"]:
                    cx = c["x"] + c["w"] / 2.0
                    if x0 <= cx <= x1:
                        v = _clean_cn(c["t"])
                        if v and not LABEL_TAIL_RE.search(re.sub(r"\s", "", v)):
                            return v
    return ""


def _real_value(v):
    """把「其他 / 无 / - 」这类占位值当成空.

    资产采购单里「用途」这一栏经常只勾个「其他」, 那不是真的用途, 填进付款单
    等于没填, 反而误导。这类一律视为没取到。
    """
    if not v:
        return ""
    t = re.sub(r"[\s。.,，、]+", "", v)
    if t in ("其他", "其它", "无", "暂无", "空", "待定", "未定", "不适用", "略",
             "-", "--", "/", "N/A", "NA", "0"):
        return ""
    return v


def _cell_extend(rows, ri, it, max_down=3, x_tol=14):
    """把窄表格里折行的单元格接回来.

    明细表列宽只够放四五个字, 「4001BA」会被拆成数据行的「4001」和紧贴着的
    下一行「BA」. 只在同一列、紧邻的下一行、内容还像代码(纯字母数字)时才接;
    一旦下一行最左边冒出新的序号, 说明已经是下一条明细了, 立刻停手.
    """
    txt = re.sub(r"\s", "", it["t"])
    x0, cy0 = it["x"], rows[ri]["cy"]
    for r2 in rows[ri + 1: ri + 1 + max_down]:
        if r2["cy"] - cy0 > max(30.0, it["h"] * 3):
            break
        if any(re.fullmatch(r"\d{1,3}", re.sub(r"\s", "", c["t"]))
               and c["x"] < x0 - 18 for c in r2["items"]):
            break
        for c in r2["items"]:
            v2 = re.sub(r"\s", "", c["t"])
            if abs(c["x"] - x0) <= x_tol and re.fullmatch(r"[0-9A-Za-z]{1,8}", v2):
                if len(txt) + len(v2) <= 12:
                    txt += v2
                break
    return txt


def _purchase_item(rows):
    """取资产采购单的「采购事项」——一段自由文本, 常写成 1、用途…2、交货方式…

    这一栏没有固定的列位, 值就是标签右边那一串, 而且经常跨好几行(下一行
    只剩一个格子). 所以从标签往右收完, 再往下收, 直到左边又冒出「备注/
    附件/合计」这种新标签为止.
    """
    for ri, r in enumerate(rows):
        items = r["items"]
        for i, it in enumerate(items):
            if "采购事项" not in re.sub(r"\s", "", it["t"]):
                continue
            x_lab = it["x"]
            buf = []
            for c in items[i + 1:]:
                v = _clean_cn(c["t"])
                if v:
                    buf.append(v)
            for r2 in rows[ri + 1: ri + 8]:
                stop = False
                for c in r2["items"]:
                    if c["x"] > x_lab + 24:
                        continue
                    if re.sub(r"\s", "", c["t"]) in ("备注", "附件", "合计",
                                                     "审批记录", "采购事项"):
                        stop = True
                        break
                if stop:
                    break
                for c in r2["items"]:
                    v = _clean_cn(c["t"])
                    if v:
                        buf.append(v)
            return _clean(" ".join(buf)) if buf else ""
    return ""


def _proj_col_x(rows):
    """找「项目代码」这一列的横坐标.

    资产采购单的表头是**两行**写的: 上行「序号|项目|项目|子项…」,
    下行「|代码|经理|目…」. 所以认的是「代码」那一格所在的列, 而不是「项目」.
    """
    for r in rows:
        for it in r["items"]:
            t = re.sub(r"\s", "", it["t"])
            if t in ("代码", "项目代码", "项目编码"):
                return it["x"]
    return None


def _proj_code_in_table(rows, cx):
    """按「项目代码」列的横坐标, 在明细表第一个数据行那一带取值.

    难点有两层:
      1. 列太窄, 「9006P」被拆成上下两截(9006 / P);
      2. OCR 会把同一个数据行的上下半拆成两个 row(cy 差 10 上下), group_rows
         的容差合并不了.
    所以以「序号」那一行为中心, 上下各放宽 20px, 把这一带的格子按 cy 顺序拼起来.
    """
    for ri, r in enumerate(rows):
        items = r["items"]
        if not items:
            continue
        # 数据行: 最左边是 1~3 位的序号, 且在项目代码列左边
        if not re.fullmatch(r"\d{1,3}", re.sub(r"\s", "", items[0]["t"])):
            continue
        if items[0]["x"] > cx:
            continue
        cy0 = r["cy"]
        segs = []
        for r2 in rows:
            if abs(r2["cy"] - cy0) > 20:
                continue
            for c in r2["items"]:
                v = re.sub(r"\s", "", c["t"])
                if abs(c["x"] - cx) <= 20 and re.fullmatch(r"[0-9A-Za-z]{1,8}", v):
                    segs.append((r2["cy"], v))
        segs.sort()
        code = "".join(v for _, v in segs)
        if re.fullmatch(r"[0-9A-Za-z]{3,12}", code):
            return code
    return ""


def _proj_code(rows, flat):
    """项目代码有几种形态:
        2102C1  —— 4 位数字 + 字母 + 数字(恒温箱那套, 形态唯一, 最好认)
        4001BA  —— 4 位数字 + 字母(叉车那套, 且被窄列拆成两行)
        4050U   —— 4 位数字 + 单个字母(研发项目, 采购申请单里的「研发项目」列)
        4001    —— 光 4 位数字

    后几种没有形态特征, 全靠表格位置: 先看「项目代码」这个标签右边那格;
    标签在表头时看下面几行同一横坐标的格; 都失手就按「首列序号、次列代码」
    的固定结构取. 取到的格子还要往下接折行. 实在找不到才返回空.
    """
    # 1) 形态明确: 2102C1 / 4001BA / 4050U
    for r in rows:
        for c in r["items"]:
            v = re.sub(r"\s", "", c["t"])
            if re.fullmatch(r"\d{4}[A-Za-z]\d{0,3}", v):
                return v

    # 2) 「项目代码」标签右边那格(表单式布局)
    v = find_value(rows, ["项目代码", "项目编码"])
    v = re.sub(r"\s", "", v or "")
    if re.fullmatch(r"[0-9A-Za-z]{3,12}", v):
        return v

    # 3) 「项目代码」是表头, 取下面几行同一横坐标的格(明细表布局)
    hi, hdr = -1, None
    for ri, r in enumerate(rows):
        for it in r["items"]:
            if "项目代码" in re.sub(r"\s", "", it["t"]):
                hi, hdr = ri, it
                break
        if hdr:
            break
    if hdr:
        cx = hdr["x"] + hdr["w"] / 2.0
        for ri in range(hi + 1, min(hi + 12, len(rows))):
            best, bd, bi = "", 1e9, -1
            for ci, c in enumerate(rows[ri]["items"]):
                d = abs(c["x"] + c["w"] / 2.0 - cx)
                if d < bd:
                    best, bd, bi = re.sub(r"\s", "", c["t"]), d, ci
            if bd > 60 or bi < 0 or not re.fullmatch(r"[0-9A-Za-z]{2,12}", best):
                continue
            return _cell_extend(rows, ri, rows[ri]["items"][bi])

    # 3b) 表头写成「项目」/「代码」两行时(列太窄), 认「代码」那一列的横坐标,
    #     再以序号行为中心上下取一拼 —— 折行拆得再碎也能还原
    cx = _proj_col_x(rows)
    if cx is not None:
        v = _proj_code_in_table(rows, cx)
        if v:
            return v

    # 4) 退路: 明细表首列是序号, 第二列就是项目代码
    if "项目代码" in flat or "资产采购单" in flat:
        for ri, r in enumerate(rows):
            items = r["items"]
            if len(items) < 3:
                continue
            if not re.fullmatch(r"\d{1,3}", re.sub(r"\s", "", items[0]["t"])):
                continue
            cand = re.sub(r"\s", "", items[1]["t"])
            if re.fullmatch(r"[0-9A-Za-z]{3,12}", cand):
                return _cell_extend(rows, ri, items[1])
    return ""


def parse_req(pages):
    """需求申请单: 申请单号 / 申请人 / 申请部门 / 申请事由 / 金额."""
    rows = _all_rows(pages)
    text = "\n".join(p["text"] for p in pages)
    flat = re.sub(r"\s", "", text)

    out = {"req_no": "", "applicant": "", "dept": "", "reason": "", "subject": "",
           "amount": None}

    # 申请单号: OA 需求申请是 WPSQ-, 研发采购申请是 SZBD-RD…, 入库单是 ZCRK-
    # 单号在**带换行的原文**里找, 不能用去空白的 flat —— 格与格拼接后
    # 「…£ 63」会和下一格的「2…」粘成 632
    m = REQ_NO_RE.search(text)
    if m:
        out["req_no"] = "WPSQ-%s-%s" % (m.group(1), m.group(2).zfill(3))
    else:
        m = REQ_NO_RD.search(text)
        if m:
            out["req_no"] = "SZBD-%s-%s" % (m.group(1), m.group(2).zfill(4))
        else:
            m = re.search(r"(ZCRK|CGRK)[-—－．.]?(\d{9,12})(?!\d)", flat)
            if m:
                out["req_no"] = "%s-%s" % (m.group(1), m.group(2))
            else:
                out["req_no"] = find_value(rows, ["申请单编号", "申请单号", "需求单", "单据编号"])

    out["applicant"] = find_value(rows, ["申请人", "实际申请人", "经办人"])
    out["dept"] = _fix_dept_sep(find_value(rows, ["申请部门", "费用承担部门", "部门"]))
    # 申请事由: 研发采购申请单没有这一栏, 它的「备注」写的就是申请理由
    out["reason"] = _fix_text(find_value(rows, ["申请事由", "事由", "备注"]))
    out["subject"] = find_value(rows, ["主题"])
    out["usage"] = _real_value(find_value(rows, ["用途"]))
    out["cost_dept"] = find_value(rows, ["费用承担部门"])
    # 项目代码: 资产类的「用途」栏常是占位值(其他), 真正的项目在项目代码里
    out["proj_code"] = _proj_code(rows, flat)
    # 采购事项: 没有项目代码时, 申请事由就靠这段说明
    out["purchase_item"] = _purchase_item(rows)

    m = re.search(r"合计[^\d]{0,6}([\d,]+\.\d{2})", flat)
    if m:
        out["amount"] = _money(m.group(1))

    # 同一批里可能既有「资产采购单」又有「资产验收入库单」, 采购单信息最全,
    # 部门/申请人/用途/项目代码都从它取. 打个分让上层挑最全的那份.
    # 研发采购申请单也归这一档(它有申请人/用途/研发项目), 入库单信息最少放最低.
    score = 0
    if "资产采购单" in flat or "采购申请单" in flat:
        score += 5
    if "项目代码" in flat or "研发项目" in flat:
        score += 3
    if re.search(r"WPSQ", flat) or re.search(r"SZBD", flat):
        score += 2
    if "资产验收入库单" in flat or "采购入库单" in flat:
        score += 1
    for k in ("applicant", "dept"):
        if out[k]:
            score += 1
    if out["proj_code"]:
        score += 2
    out["score"] = score
    return out


def parse_jd(pages):
    rows = _all_rows(pages)
    text = "\n".join(p["text"] for p in pages)
    flat = re.sub(r"\s", "", text)
    out = {"order_no": "", "payer": "", "payee": "", "goods": "", "amount": None}

    m = re.search(r"订单编号[:：]?(\d{12,24})", flat)
    if m:
        out["order_no"] = m.group(1)
    out["payer"] = find_value(rows, ["客户名称", "购买方", "客户"])
    # 不能把裸「户名」放进标签表: 「客户名称」里也含「户名」, 会先把买方/客户当成收款人
    out["payee"] = find_value(rows, ["收款人户名", "收款人", "收款户名"])
    out["goods"] = find_value(rows, ["商品名称"])

    m = re.search(r"订单支付金额[:：]?[¥￥]?\s*([\d,]+\.\d{2})", flat)
    if m:
        out["amount"] = _money(m.group(1))
    return out


def parse_contract(pages):
    text = "\n".join(p["text"] for p in pages)
    flat = re.sub(r"\s", "", text)
    out = {"no": "", "party_b": ""}
    m = CONTRACT_NO_RE.search(flat)
    if m:
        out["no"] = m.group(0)
    rows = _all_rows(pages)
    out["party_b"] = find_value(rows, ["乙方"])
    return out


# ---------------------------------------------------------------- 组装

def fmt_amount(v):
    if v is None:
        return ""
    if abs(v - round(v)) < 0.005:
        return "%d元" % round(v)
    s = ("%.2f" % v).rstrip("0").rstrip(".")
    return s + "元"


def collect(paths, tmpdir):
    """把所有资料读进来, 按类型抽取, 汇总成一份字段表."""
    docs = []
    got = {"invoice": [], "req": [], "jd": [], "contract": [], "contract_no": ""}
    for p in paths:
        pages = read_document(p, tmpdir)
        if not pages:
            docs.append({"file": os.path.basename(p), "kind": "other",
                         "label": "读不出来", "pages": 0})
            continue
        kind = classify(pages)
        docs.append({"file": os.path.basename(p), "kind": kind,
                     "label": KIND_LABEL[kind], "pages": len(pages)})
        if not got["contract_no"]:
            flat = re.sub(r"\s", "", "\n".join(pg["text"] for pg in pages))
            m = CONTRACT_NO_RE.search(flat)
            # 很多合同正文里只写「合同编号：____」, 真正的编号在文件名上
            if not m:
                m = CONTRACT_NO_RE.search(os.path.basename(p))
            if m:
                got["contract_no"] = m.group(0)
        if kind in got:
            if kind == "invoice":
                got[kind].append(parse_invoice(pages))
            elif kind == "req":
                it = parse_req(pages)
                it["_file"] = os.path.basename(p)
                got[kind].append(it)
            elif kind == "jd":
                got[kind].append(parse_jd(pages))
            else:
                got[kind].append(parse_contract(pages))
    return docs, got


def _short_material(name, spec):
    """把发票上那一整条电商标题收敛成「品牌 + 型号」。

    京东那张的项目名称是
        「大疆 DJI Osmo Pocket 4P 双主摄口袋电影机 OP灵眸手持数码云台相机便携美颜摄像标准套装」
    46 个字, 塞进费控主题不像话. 收敛办法: 第一个词当品牌(大疆), 发票上单独的
    「规格型号」列当型号(Osmo Pocket 4P), 拼成 `大疆 Osmo Pocket 4P`.
    没有规格型号列就只留第一个词; 太短的(≤12 字)本来就是物品名, 原样返回。
    """
    name = (name or "").strip()
    if not name:
        return ""
    if len(name) <= 12:
        return name
    head = re.split(r"\s+", name)[0]
    spec = _clean_cn(spec or "")
    if spec and head and spec not in head:
        out = "%s %s" % (head, spec)
    else:
        out = head
    return out[:20]


def compose(docs, got):
    notes = []

    inv = got["invoice"][0] if got["invoice"] else {}
    if len(got["invoice"]) > 1:
        notes.append("识别到 %d 张发票，先按第一张填" % len(got["invoice"]))
    # 多份申请类单据时挑信息最全的(资产采购单 > 需求申请 > 入库验收单)
    if got["req"]:
        req = max(got["req"], key=lambda x: x.get("score", 0))
        if len(got["req"]) > 1:
            notes.append("有 %d 份申请类单据，用的是「%s」（信息最全的那份）"
                         % (len(got["req"]), req.get("_file", "")))
    else:
        req = {}
    jd = got["jd"][0] if got["jd"] else {}
    ct = got["contract"][0] if got["contract"] else {}

    # 公司: 只认发票销售方, 没有就退到合同乙方, 再退到京东单收款方
    company = inv.get("seller") or ct.get("party_b") or jd.get("payee") or ""
    if not company and not inv:
        notes.append("没找到发票，公司全称和金额都填不出来")
    # 物料名称一律用发票明细里的「小类」——即 `*分类*` 后面那个具体商品名
    # (零件柜 / 手搬车 / 恒温恒湿箱 / 大疆 Osmo Pocket 4P).
    # `*xxx*` 里的分类是报税用的行业大类(家具/工业车辆/照相器材), 不填.
    # 商品名是一整条电商标题时先收敛成「品牌 + 型号」, 见 _short_material.
    # 只有发票上根本没写商品名时, 才退回去用分类, 免得主题里缺东西.
    cat = inv.get("category") or ""
    material = _short_material(inv.get("item_name"), inv.get("spec")) or cat
    if inv and not material:
        notes.append("发票上没读到项目名称，物料名称留空")

    amount = inv.get("amount")
    if amount is None and jd.get("amount") is not None:
        amount = jd.get("amount")
        notes.append("发票上没读到价税合计，暂用京东单金额")

    theme = ""
    if company and material:
        theme = "%s*%s" % (company, material)
    elif company or material:
        theme = company or material

    # 合同编号: 合同正文里读到的优先, 没有再拿全篇扫到的
    contract_no = ct.get("no") or got.get("contract_no") or ""

    # 付款事由是一个大框: 第一行「主题 + 金额」, 下面跟使用部门/使用人/使用项目,
    # 最后带上合同编号和申请单号. 空的那行不出现.
    head = theme
    if theme and amount is not None:
        head = "%s    %s" % (theme, fmt_amount(amount))
    parts = [
        {"k": "主题 + 金额", "prefix": "", "v": head},
        {"k": "需求使用部门", "prefix": "需求使用部门:", "v": req.get("dept", "")},
        {"k": "使用人", "prefix": "使用人:", "v": req.get("applicant", "")},
        # 这一栏是「项目/用途」, 依次往下找: 项目代码 → 资产采购单的「采购事项」
        # (那段 1、用途… 就是这笔钱花在哪) → 采购单的「用途」栏 → 需求申请单的
        # 「申请事由」。全都没有才不出现这一行。「用途」栏常只写个「其他」占位,
        # 已经在 _real_value 里被过滤成空了。
        {"k": "使用项目/用途", "prefix": "使用项目/用途:",
         "v": (req.get("proj_code") or req.get("purchase_item")
               or req.get("usage") or req.get("reason") or "")},
        {"k": "合同编号", "prefix": "合同编号:", "v": contract_no},
        {"k": "申请单号", "prefix": "申请单号:", "v": req.get("req_no", "")},
    ]
    brief = "\n".join(p["prefix"] + p["v"] for p in parts if p["v"])

    # 费控只填两个框: 主题 + 付款事由(多行). 其余信息在日志里留着核对
    rows = [
        ("主题", theme),
        ("付款事由", brief),
    ]
    # 申请事由/项目: 有项目代码就写项目代码; 没有项目代码的, 用资产采购单里的
    # 「采购事项」顶上(那段 1、用途…2、交货方式…本来就是在说为什么要买);
    # 两样都没有才退回申请单自带的「申请事由」
    reason = req.get("proj_code") or req.get("purchase_item") or req.get("reason") or ""
    extra = [
        ("申请事由/项目", reason),
        ("采购事项", req.get("purchase_item", "")),
        ("购买方", inv.get("buyer", "")),
        ("发票号码", inv.get("inv_no", "")),
    ]

    # 申请单金额和发票不一致时提示一下(金额以发票为准)
    ra = req.get("amount")
    if ra is not None and amount is not None and abs(ra - amount) > 0.01:
        notes.append("需求申请单金额 %s 与发票 %s 不一致，已按发票填"
                     % (fmt_amount(ra), fmt_amount(amount)))

    missing = []
    if not theme:
        missing.append("主题")
    if not brief:
        missing.append("付款事由")
    if missing:
        notes.append("这几栏资料里没有，需要手填：" + "、".join(missing))

    return rows, notes, extra, parts


def expand_inputs(paths, tmpdir):
    """文件夹 / zip 摊平成文件列表"""
    out = []
    for p in paths:
        if os.path.isdir(p):
            for f in sorted(os.listdir(p)):
                if f.lower().endswith(EXTS):
                    out.append(os.path.join(p, f))
        elif p.lower().endswith(".zip"):
            import zipfile
            d = os.path.join(tmpdir, "unz_%d" % len(out))
            os.makedirs(d, exist_ok=True)
            try:
                with zipfile.ZipFile(p) as z:
                    for n in z.namelist():
                        if n.endswith("/") or not n.lower().endswith(EXTS):
                            continue
                        z.extract(n, d)
                        out.append(os.path.join(d, n))
            except Exception as e:
                log("⚠ 解压失败 %s: %s" % (os.path.basename(p), e))
        elif os.path.isfile(p):
            out.append(p)
    return out


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    debug = "--debug" in sys.argv
    if not args:
        log("用法: python formfill.py <PDF/图片/文件夹/zip> [--debug]")
        return 2

    tmpdir = tempfile.mkdtemp(prefix="formfill_")
    try:
        inputs = expand_inputs(args, tmpdir)
        if not inputs:
            log("⚠ 没有可处理的文件（支持 PDF / 图片 / zip / 文件夹）")
            return 1

        docs, got = collect(inputs, tmpdir)
        rows, notes, extra, parts = compose(docs, got)

        log("读取 %d 份资料：" % len(docs))
        for d in docs:
            log("  · %-34s → %s" % (d["file"][:34], d["label"]))
        log("")

        if debug:
            for p, doc in zip(inputs, docs):
                log("---- %s ----" % doc["file"])
                for pg in read_document(p, tmpdir):
                    for r in group_rows(pg["lines"])[:40]:
                        log("  %5.0f | %s" % (r["cy"], " | ".join(i["t"] for i in r["items"])))
            log("")

        for k, v in rows:
            first = str(v).split("\n") if v else []
            if len(first) > 1:
                log("  %s：" % k)
                for x in first:
                    log("     " + x)
            else:
                log("  %-12s %s" % (k + "：", v if v else "（空）"))
        log("")
        for k, v in extra:
            log("  · %s：%s" % (k, v if v else "（空）"))
        for n in notes:
            log("  · " + n)

        payload = {
            "rows": [{"k": k, "v": v} for k, v in rows],
            "parts": parts,
            "extra": [{"k": k, "v": v} for k, v in extra],
            "docs": docs,
            "notes": notes,
        }
        print("__FORM__" + json.dumps(payload, ensure_ascii=False), flush=True)
        return 0
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())

# -*- coding: utf-8 -*-
"""
采购合同扫描件 → 按合同号拆分

思路:
  1. 只 OCR 每页顶部一带(默认上 28%), 不整页识别, 快且不受正文干扰;
  2. 抓「合同号/合同编号/编号」后面的编号, 用**后六位数字**当身份指纹;
  3. 有编号的页 → 开新的一"份"; 没编号的页 → 归到上一份(续页);
  4. 按「份」重新拼 PDF, 文件名 = 第NN份_完整合同号.pdf(完整号读不干净时退回后六位).

为什么分份只看后六位, 命名却用完整号:
  编号前半段各份都一样(如 CGDD200RD26), 真正区分的是尾部六位, 所以**分份**用后六位最稳,
  OCR 偶尔把前面的字母读错也不影响分份。
  但文件名要给人看、要能凭它去系统里查单据, 所以**命名**优先用完整编号;
  只有完整号里混进了 OCR 噪声(认成汉字/长度不够)时, 才退回后六位.
  注意: 相邻合同号往往只差最后一位(…0074 / …0075), 所以跨份**不做**模糊合并,
  只在"这一页还有采购合同标题"之外的重复编号页才并回上一份。

用法:
  python split_contract.py 输入.pdf              # 拆到 输出/输入文件名/
  python split_contract.py 输入.pdf -o 指定目录
  python split_contract.py 目录或zip             # 批量
"""
import argparse
import json
import os
import re
import subprocess
import sys
import tempfile
import zipfile

import pymupdf

import pages

HERE = os.path.dirname(os.path.abspath(__file__))
OCR_PS1 = os.path.join(HERE, "win_ocr.ps1")
DEFAULT_OUT = os.path.join(HERE, "拆分输出")

BAND_RATIO = 0.28      # 顶部识别区域高度占比
BAND_DPI = 300
TITLE_HINTS = ("采购合同", "采购订单", "合同书", "协议书")
DROP_BLANK = True      # 默认丢弃空白页
FIX_ROTATION = True    # 默认纠正方向

# 标题页判定: 顶部前几行里有独立成行的「XX合同 / XX协议 / XX订单」.
# 用于「合同号是手写体、OCR 读不出来」的扫描件——这种只能靠标题页找分界.
TITLE_LINE_RE = re.compile(r"^[\u4e00-\u9fff]{0,6}(?:合同书|合同|协议书|协议|订单)$")


def is_title_page(text, max_lines=4):
    """看顶部 OCR 文本的前几行, 是不是一份合同的标题行."""
    n = 0
    for raw in text.splitlines():
        s = re.sub(r"[\s\u3000]+", "", raw).strip("：:（）()【】[]·-—_")
        if not s:
            continue
        n += 1
        if TITLE_LINE_RE.match(s):
            return True
        if n >= max_lines:
            break
    return False


def log(msg):
    """打印日志. 输出流编码可能不支持 ⚠ ✓ 这类符号(如被 GBK 控制台接管),
    那种情况下不能让一行日志把整个任务搞崩, 降级成替代字符继续走."""
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        enc = getattr(sys.stdout, "encoding", None) or "gbk"
        try:
            print(msg.encode(enc, errors="replace").decode(enc, errors="replace"),
                  flush=True)
        except Exception:
            pass


# ---------------- OCR ----------------

# OCR 调用、空白页检测、方向纠正都放在 pages.py 里
_ps_ocr = pages.ps_ocr


def render_band(page, ratio=BAND_RATIO, dpi=BAND_DPI, x0=0.0, x1=1.0):
    r = page.rect
    clip = pymupdf.Rect(r.x0 + r.width * x0, r.y0,
                        r.x0 + r.width * x1, r.y0 + r.height * ratio)
    z = dpi / 72.0
    pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), clip=clip)
    fd, p = tempfile.mkstemp(suffix=".png")
    os.close(fd)
    pix.save(p)
    return p


def ocr_page_head(page):
    """OCR 页面顶部. 先整条顶带, 抓不到再试右上角放大."""
    img = render_band(page)
    text, angle = _ps_ocr(img)
    os.remove(img)
    if angle and abs(angle) > 3:
        return text, angle, ""
    if _find_no(text)[0]:
        return text, angle, ""
    # 兜底: 只认右半边, 放大到 420dpi
    img2 = render_band(page, ratio=0.36, dpi=420, x0=0.35, x1=1.0)
    text2, angle2 = _ps_ocr(img2)
    os.remove(img2)
    if _find_no(text2)[0]:
        return text + "\n" + text2, angle2 or angle, "右上角"
    return text, angle, ""


# ---------------- 合同号解析 ----------------

def _norm(s):
    """归一化: 去空白、转大写、常见误读替换."""
    s = re.sub(r"[\s\u3000]+", "", s).upper()
    s = s.replace("O", "0").replace("I", "1").replace("|", "1")
    return s


# 只认「合同/协议」类标签, 避免把统一社会信用代码、电话、税号当成合同号.
# 「合」写成可选 —— 实测有页 OCR 把「合同号」的「合」整个丢了, 只剩「同号」.
# 「编」也兼容繁体「編」, 「号」兼容「號/码」.
LABEL_RE = re.compile(
    r"(?:合\s*同|协\s*议|订\s*单|采\s*购\s*单|同)\s*"
    r"(?:[编編]\s*)?[号號码]\s*[:：]?")

# 无标签时的兜底: 整行就是一个字母开头的长编号
BARE_RE = re.compile(r"^([A-Z]{2,10}[0-9][A-Z0-9\-]{5,30})$")

NO_JUNK_LIMIT = 3      # 编号里最多容忍几个被误认成汉字的字母


def _is_uscc(s):
    """统一社会信用代码: 18 位, 常以 91/92 开头."""
    return len(s) == 18 and s[:2] in ("91", "92", "93") and s.isalnum()


def _scan_no(s, start):
    """从 s[start] 起扫一段合同号, 返回 (编号, 末尾残留汉字数).

    末尾残留数 > 0 表示编号最后几位被认成了汉字(如「…260401084」读成
    「…040108 缕」), 后六位会整体左移一位, 需要人工核对.

    OCR 把编号里的字母认成汉字是常事, 实测两例:
      合同号：CGDD6 佣 肚 260600236     ← 00RD 被认成「佣肚」
      同号：CGDDIOO 肚 260400943        ← 100 被认成 IOO, RD 被认成「肚」
    所以扫的时候允许跳过少量汉字噪声, 但只在「还没攒够 6 位数字」时容忍;
    数字够了再遇汉字就收手, 否则会把后面的「电话 135…」一起吞进编号.
    """
    out, digits, junk = [], 0, 0
    pending_junk = 0          # 跳过汉字之后还没补进新字符的数量
    i, n = start, len(s)
    while i < n:
        ch = s[i]
        if ch in " \u3000\t":
            i += 1
            continue
        if ch.isascii() and ch.isalnum():
            out.append(ch)
            pending_junk = 0
            if ch.isdigit():
                digits += 1
        elif ch in "-/":
            out.append(ch)
        elif "\u4e00" <= ch <= "\u9fff" and digits < 6 and junk < NO_JUNK_LIMIT:
            junk += 1                      # 汉字当噪声跳过, 继续往后读
            pending_junk += 1
        else:
            # 数字已够, 却紧跟着一个孤立汉字到行尾 —— 那个字多半是被认错的末位
            # (实测「…260401084」读成「…040108 缕」). 但「电话/甲方」这类
            # 两字以上的词是正常内容, 不算.
            if "\u4e00" <= ch <= "\u9fff":
                cjk = 0
                for c2 in s[i:]:
                    if "\u4e00" <= c2 <= "\u9fff":
                        cjk += 1
                    elif c2 not in " \u3000\t":
                        break
                pending_junk = 1 if cjk == 1 else 0
            break
        i += 1
    return "".join(out).strip("-/"), pending_junk


def _find_no(text):
    """从 OCR 文本里找合同号, 返回 (编号, 后六位, 末位是否可疑).
    逐行处理, 避免跨行粘连把别的内容拼进编号."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    # 1) 有「合同号/合同编号…」标签的, 最可靠
    for s in lines:
        u = s.upper()
        for m in LABEL_RE.finditer(u):
            cand, pending = _scan_no(u, m.end())
            if len(cand) < 6 or _is_uscc(cand):
                continue
            digits = re.sub(r"\D", "", cand)
            if len(digits) >= 6:
                return cand, digits[-6:], pending > 0

    # 2) 兜底: 整行就是一个形如 CGDD200RD260700074 的编号
    for raw in lines:
        s = re.sub(r"[\s\u3000]+", "", raw).upper()
        m = BARE_RE.match(s)
        if m:
            cand = m.group(1).strip("-/")
            if _is_uscc(cand):
                continue
            digits = re.sub(r"\D", "", cand)
            if len(digits) >= 6:
                return cand, digits[-6:], False

    return None, None, False


# 文件名里能安全出现的编号字符: 字母/数字/常见分隔符
CLEAN_NO_RE = re.compile(r"^[0-9A-Za-z][0-9A-Za-z\-/_]*$")


def _name_no(g):
    """文件名里该用哪个编号: 优先完整合同号, 读得不干净才退回后六位.

    返回 (编号, 是否用上了完整号).
    """
    full = (g.get("hint") or "").strip()
    key = (g.get("key") or "").strip()
    if len(full) >= 6 and CLEAN_NO_RE.match(full):
        return full, True
    return key, False


def _write_no_xlsx(out_dir, rows):
    """把这份 PDF 拆出来的合同号写成 合同号清单.xlsx, 和拆分出来的 PDF 放在同一个文件夹.

    列: 序号 / 合同号 / 文件名 / 页数 / 页码范围 / 备注
    备注会写清「只有后六位」「没读到合同号」这种需要人看一眼的情况."""
    if not rows:
        return None
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment

        wb = Workbook()
        ws = wb.active
        ws.title = "合同号清单"
        ws.append(["序号", "合同号", "文件名", "页数", "页码范围", "备注"])
        for r in rows:
            ws.append(r)
        # 表头加粗 + 淡底色, 方便一眼看出结构
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="E8EEF7")
            c.alignment = Alignment(horizontal="center")
        for col, width in zip("ABCDEF", (6, 26, 44, 8, 12, 34)):
            ws.column_dimensions[col].width = width
        # 冻结表头, 编号多的时候往下翻还能看到列名
        ws.freeze_panes = "A2"

        path = os.path.join(out_dir, "合同号清单.xlsx")
        wb.save(path)
        log("  📄 合同号清单 → %s" % path)
        return path
    except Exception as e:
        log("  [提示] 合同号清单导出失败: %s" % e)
        return None


# ---------------- 页脚页码 ----------------

# 「第 N 页 共 M 页」. OCR 常把「第」认成「笫/弟/苇」、把「页」认成「頁/贝」,
# 数字偶尔认成 O/l/I/|, 所以都放宽.
PAGE_NO_RE = re.compile(r"(?:第|笫|弟|苇)\s*([0-9OoIl|]{1,3})\s*[页頁贝]")
PAGE_TOT_RE = re.compile(r"共\s*([0-9OoIl|]{1,3})\s*[页頁贝]")


def _foot_int(s):
    s = (s.upper().replace("O", "0").replace("I", "1")
         .replace("L", "1").replace("|", "1"))
    return int(s) if s.isdigit() else None


def page_no_from_foot(text):
    """从页脚文本取「第 N 页」里的 N; 取不到返回 None.

    必须同时命中「共 M 页」才算数: 正文里引用「第 3 页」的地方不少, 但
    「共 M 页」几乎只出现在页脚, 拿它做交叉验证能压掉绝大部分误判.
    """
    flat = re.sub(r"[\s\u3000]+", "", text)
    m = PAGE_NO_RE.search(flat)
    if not m:
        return None
    t = PAGE_TOT_RE.search(flat, m.end() - 1) or PAGE_TOT_RE.search(flat)
    if not t:
        return None
    n, tot = _foot_int(m.group(1)), _foot_int(t.group(1))
    if n is None or tot is None:
        return None
    if not (1 <= n <= tot <= 500):
        return None
    return n


CONFUSE = [set("0ODQ"), set("1IL"), set("5S"), set("8B"), set("2Z"), set("6G"), set("9G")]

def _confusable(a, b):
    """两个后六位是否只是「同一个字符被 OCR 认成易混字」.
    只有这种情况才认为读错、并回上一份.
    相邻合同号常常只差一位(…0074 / …0075), 那种差异**不算**易混, 必须分成两份."""
    if a == b or len(a) != len(b):
        return False
    diffs = [(x, y) for x, y in zip(a, b) if x != y]
    if len(diffs) != 1:
        return False
    x, y = diffs[0]
    return any(x in s and y in s for s in CONFUSE)


# ---------------- 拆分 ----------------

def split_pdf(pdf_path, out_root, ratio=BAND_RATIO, dpi=BAND_DPI):
    name = os.path.splitext(os.path.basename(pdf_path))[0]
    out_dir = os.path.join(out_root, name)
    os.makedirs(out_dir, exist_ok=True)

    doc = pymupdf.open(pdf_path)
    total = doc.page_count
    log("文件: %s（%d 页）" % (os.path.basename(pdf_path), total))

    groups = []          # [{"key":后六位, "hint":完整编号(仅日志参考), "pages":[...]}]
    cur = None
    n_blank = 0
    n_rotated = 0
    # 识别不到位的地方集中记下来, 最后以 __ISSUES__ 一行交给界面,
    # 让用户在看板上直接看到「哪些要人工核对」, 不用去翻滚动日志
    issues = []

    def add_issue(level, page, text):
        issues.append({"level": level, "page": page, "text": text})

    # 已经提示过「这份没有合同号」的份号, 免得同一件事重复说两遍
    noted_nonum = set()
    for i in range(total):
        page = doc[i]

        # 1) 空白页: 直接丢掉, 不参与分组
        if DROP_BLANK and pages.is_blank(page):
            n_blank += 1
            log("  第%d页  空白页，已剔除" % (i + 1))
            continue

        # 2) 先按当前方向读编号. 读到了就不折腾方向 —— 能读到编号说明这页是正的,
        #    硬做四方向比对反而容易把正的页判歪(倒置页的乱码数字会抬高分).
        text, angle, how = ocr_page_head(page)
        no, key, suspect = _find_no(text)

        # 3) 读不到编号, 才判定并纠正方向, 纠正后重读一次
        #    但先看顶带 OCR 有没有读出中文: 读得通说明这页本来就是正的,
        #    省掉 4 个方向的比对(续页占多数, 光这一条就快一倍多)
        if FIX_ROTATION and not no and not (
                pages.has_keywords(text) or any(h in _norm(text) for h in TITLE_HINTS)):
            k, _probe = pages.detect_rotation(page)
            if k:
                pages.apply_rotation(page, k)
                n_rotated += 1
                log("  第%d页  方向纠正 %d°，重新识别" % (i + 1, 90 * k))
                text, angle, how = ocr_page_head(page)
                no, key, suspect = _find_no(text)

        flat = _norm(text)                                   # 去空格再比, OCR 常把标题拆成「采 购 合 同」
        has_title = any(h in flat for h in TITLE_HINTS)

        if no:
            if cur and key == cur["key"]:
                # 同一份里重复出现页眉编号 → 续页
                cur["pages"].append(i)
                log("  第%d页  编号重复（%s），归入第%d份" % (i + 1, key, len(groups)))
                continue
            if cur and not has_title and _confusable(key, cur["key"]):
                # 后六位只是易混字符之差、且这页不是合同首页 → 认为同一份的误读
                cur["pages"].append(i)
                log("  第%d页  后六位 %s ≈ %s（易混字，按误读并入第%d份 ⚠）"
                    % (i + 1, key, cur["key"], len(groups)))
                add_issue("warn", i + 1,
                          "第%d页读到 %s，和第%d份的 %s 只差一个易混字，已当作读错并入。"
                          "若这其实是另一份合同，这里就少拆了一份。"
                          % (i + 1, key, len(groups), cur["key"]))
                continue
            cur = {"key": key, "hint": no, "pages": [i]}
            groups.append(cur)
            note = "  [右上角]" if how else ""
            if suspect:
                note += "  ⚠编号末位被遮挡，后六位已左移，请核对"
                add_issue("warn", i + 1,
                          "第%d份的合同号末位被遮挡，读到的是 %s（末位少一位），"
                          "文件名会带着这个缺一位的号，请对原件核对。" % (len(groups), no))
            log("  第%d页  → 第%d份（后六位 %s，原样 %s）%s"
                % (i + 1, len(groups), key, no, note))
        else:
            # 没读到编号(手写编号的扫描件全是这样). 两条分界线索:
            #   a) 顶部是「XX合同/协议」标题行 —— 不额外花 OCR, 但长标题会漏
            #      (「平台自媒体业务合作框架合同」12 个字, 就超出了标题正则的长度);
            #   b) 页脚「第 1 页 共 N 页」 —— 多花一次底部 OCR(约 0.5 秒/页),
            #      印刷体, 几乎不会错, 是手写编号场景最可靠的信号.
            foot_no = None
            new_doc, why = False, ""
            if is_title_page(text):
                new_doc, why = True, "标题页"
            elif cur is not None:
                foot_no = page_no_from_foot(pages.ocr_page_foot(page))
                prev = cur.get("foot") or 0
                # prev==0 说明这份还没读到过页码, 此时出现的「第 1 页」是封面
                # 之后的正文首页, 属于同一份, 不能切; 只有这份已经滚过页码、
                # 又冒出一个「第 1 页」, 才是新一份.
                restarted = (foot_no == 1 and prev >= 1
                             and not (prev == 1 and len(cur["pages"]) == 1))
                if restarted:
                    new_doc, why = True, "页脚回到第1页"

            cover_then_title = (cur is not None and len(cur["pages"]) == 1
                                and cur.get("titled"))
            if cur and new_doc and not cover_then_title:
                cur = {"key": "", "hint": "", "pages": [i], "titled": True}
                if foot_no:
                    cur["foot"] = foot_no
                groups.append(cur)
                log("  第%d页  → 第%d份（%s分界，编号读不出）"
                    % (i + 1, len(groups), why))
                add_issue("info", i + 1,
                          "第%d份没读到合同号，是靠「%s」分的界，文件名只有序号。" % (len(groups), why))
                noted_nonum.add(len(groups))
            elif cur:
                cur["pages"].append(i)
                if foot_no:
                    cur["foot"] = foot_no
                log("  第%d页  无编号行，归入第%d份" % (i + 1, len(groups)))
            else:
                cur = {"key": "", "hint": "", "pages": [i], "titled": is_title_page(text)}
                groups.append(cur)
                log("  第%d页  无编号行，暂列第1份 ⚠" % (i + 1))
                add_issue("warn", i + 1,
                          "第1页就没读到合同号，先归为第1份（后面靠「标题页 / 页脚页码」分界）。")
                noted_nonum.add(len(groups))

    # 写出: 文件名 = 第NN份_完整合同号.pdf（完整号读不干净时退回后六位）
    total_groups = len(groups)
    made = []
    rows = []          # 合同号清单的行, 最后写成 xlsx 放进同一个文件夹
    for idx, g in enumerate(groups, 1):
        note = ""
        no_show = ""
        if total_groups == 1 and not g["key"]:
            # 整份没有编号(电子签署件常见) → 沿用原文件名
            base = name
            note = "整份没读到合同号，沿用原文件名"
        elif g["key"]:
            nid, full_used = _name_no(g)
            base = "第%02d份_%s" % (idx, nid)
            no_show = nid
            if not full_used:
                log("    第%d份 完整合同号没读干净，文件名改用后六位 %s ⚠"
                    % (idx, g["key"]))
                add_issue("warn", None,
                          "第%d份的完整合同号没读干净，文件名只用了后六位 %s。" % (idx, g["key"]))
                note = "完整合同号没读干净，表里只有后六位"
        else:
            base = "第%02d份" % idx
            if idx not in noted_nonum:
                add_issue("info", None, "第%d份没有合同号，文件名只有序号。" % idx)
            note = "没读到合同号，只能靠分界判断"
        safe = re.sub(r'[\\/:*?"<>|]', "_", base)
        out_path = os.path.join(out_dir, safe + ".pdf")
        n = 2
        while os.path.exists(out_path):
            out_path = os.path.join(out_dir, "%s_(%d).pdf" % (safe, n))
            n += 1
        new = pymupdf.open()
        for p in g["pages"]:
            new.insert_pdf(doc, from_page=p, to_page=p)
        new.save(out_path, garbage=4, deflate=True)
        new.close()
        made.append((out_path, g["pages"]))
        rows.append([
            idx,
            no_show,
            os.path.basename(out_path),
            len(g["pages"]),
            "%d-%d" % (g["pages"][0] + 1, g["pages"][-1] + 1),
            note,
        ])
        log("  ✓ %s ← 第 %s 页" % (os.path.basename(out_path),
                                   "、".join(str(p + 1) for p in g["pages"])))

    doc.close()

    # 合同号单独导一张表, 和拆出来的 PDF 同一个文件夹, 方便直接对照/交付
    xlsx_path = _write_no_xlsx(out_dir, rows) if made else None

    # 把「要人工核对的地方」汇成一行 JSON 交给界面（__ISSUES__ 前缀会被 app.py 抽走，
    # 不混进滚动日志），界面上直接渲染成看板里的小清单。
    uniq, seen_txt = [], set()
    for it in issues:
        if it["text"] in seen_txt:
            continue
        seen_txt.add(it["text"])
        uniq.append(it)
    log("__ISSUES__" + json.dumps(
        {"file": os.path.basename(pdf_path), "items": uniq}, ensure_ascii=False))

    extra = []
    if n_blank:
        extra.append("剔除空白页 %d" % n_blank)
    if n_rotated:
        extra.append("纠正方向 %d 页" % n_rotated)
    tail = ("，" + "，".join(extra)) if extra else ""
    if not made:
        log("完成: %d 页全部是空白页，没有可输出的内容 ⚠" % total)
        return out_dir, made
    log("完成: %d 页 → %d 份%s，输出目录 %s" % (total, len(made), tail, out_dir))
    return out_dir, made


def collect_inputs(path):
    """把参数展开成 PDF 列表: 支持单个文件 / 文件夹 / zip."""
    if os.path.isdir(path):
        out = []
        for root, _dirs, files in os.walk(path):
            for f in files:
                if f.lower().endswith(".pdf"):
                    out.append(os.path.join(root, f))
        return sorted(out)
    if path.lower().endswith(".zip"):
        tmp = tempfile.mkdtemp(prefix="splitzip_")
        with zipfile.ZipFile(path) as z:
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
        return [os.path.join(tmp, f) for f in sorted(os.listdir(tmp))]
    return [path]


def main():
    global BAND_RATIO, BAND_DPI, DROP_BLANK, FIX_ROTATION
    ap = argparse.ArgumentParser(description="采购合同扫描件按合同号拆分")
    ap.add_argument("input", help="PDF / 文件夹 / zip")
    ap.add_argument("-o", "--out", default=DEFAULT_OUT, help="输出目录")
    ap.add_argument("--ratio", type=float, default=BAND_RATIO, help="顶部识别区高度占比")
    ap.add_argument("--dpi", type=int, default=BAND_DPI, help="渲染 DPI")
    ap.add_argument("--keep-blank", action="store_true", help="保留空白页(默认剔除)")
    ap.add_argument("--no-rotate", action="store_true", help="不做方向纠正")
    a = ap.parse_args()

    BAND_RATIO, BAND_DPI = a.ratio, a.dpi
    DROP_BLANK = not a.keep_blank
    FIX_ROTATION = not a.no_rotate

    os.makedirs(a.out, exist_ok=True)
    pdfs = collect_inputs(a.input)
    if not pdfs:
        log("没找到 PDF")
        return 1
    log("共 %d 个 PDF 待处理" % len(pdfs))
    for p in pdfs:
        log("")
        split_pdf(p, a.out)
    log("")
    log("全部完成，输出在: %s" % a.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())

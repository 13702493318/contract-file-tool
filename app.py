# -*- coding: utf-8 -*-
"""
合同文件整理工具 - 本地 Web 界面
用法: python app.py  (然后浏览器自动打开 http://127.0.0.1:8765)
零第三方依赖, 仅用标准库 + pymupdf + pillow(OCR 用 Windows 自带能力)
"""
import base64
import json
import os
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

# 隐藏子进程控制台窗口(Windows), 避免 PowerShell 调用时闪黑框
def _no_window_startupinfo():
    if os.name == "nt":
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 0  # SW_HIDE
        return si
    return None

PORT = int(os.environ.get("CONTRACT_TOOL_PORT") or 8765)  # 环境变量可改端口, 便于同机跑两份不打架
OUTPUT_DIR = os.path.join(HERE, "整理输出")
UPLOAD_DIR = os.path.join(HERE, "_上传暂存")
CUR_BATCH = {}  # 每种模式的会话上传子目录, 键为 "dir_<mode>", 四个功能并发上传互不干扰


def browse_folder_native():
    """弹 Windows「选择文件夹」对话框, 返回所选路径(未选返回空串).

    用 ctypes 调 shell32.SHBrowseForFolderW(Win32 原生 API), 不依赖 PowerShell、
    不依赖子进程、不依赖 tkinter。SHBrowseForFolderW 会自己创建顶级模态窗口,
    在 pythonw 后台进程里也能正常显示(这是它相对 FolderBrowserDialog 的优势,
    FolderBrowserDialog 需要前台消息循环, 后台进程里会静默失败)。

    失败返回空串, 前端退化为「手动输入路径」的兜底。"""
    if os.name != "nt":
        return ""
    import ctypes
    from ctypes import wintypes

    ole32 = None
    try:
        shell32 = ctypes.windll.shell32
        ole32 = ctypes.windll.ole32
        # SHBrowseForFolder 需要 COM 初始化(请求线程里用 CoInitialize)
        ole32.CoInitialize(None)

        class BROWSEINFO(ctypes.Structure):
            _fields_ = [
                ("hwndOwner", wintypes.HWND),
                ("pidlRoot", ctypes.c_void_p),
                ("pszDisplayName", ctypes.c_char_p),
                ("lpszTitle", ctypes.c_char_p),
                ("ulFlags", wintypes.UINT),
                ("lpfn", ctypes.c_void_p),
                ("lParam", ctypes.c_void_p),
                ("iImage", ctypes.c_int),
            ]

        shell32.SHBrowseForFolderW.restype = ctypes.c_void_p
        shell32.SHBrowseForFolderW.argtypes = [ctypes.POINTER(BROWSEINFO)]
        # 关键：CoTaskMemFree 的参数必须是 64 位指针(c_void_p), 否则 64 位系统上
        # 释放 PIDL 会 OverflowError, 导致路径已拿到却整个函数报错返回空串.
        ole32.CoTaskMemFree.restype = None
        ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]

        buf = ctypes.create_string_buffer(260)
        title = "选择输出文件夹".encode("gbk", errors="ignore")
        bi = BROWSEINFO()
        bi.hwndOwner = None
        bi.pidlRoot = None
        bi.pszDisplayName = ctypes.cast(buf, ctypes.c_char_p)
        bi.lpszTitle = title
        bi.ulFlags = 0x0001 | 0x0040  # BIF_RETURNONLYFSDIRS | BIF_NEWDIALOGSTYLE
        bi.lpfn = None
        bi.lParam = None
        bi.iImage = 0

        pidl = shell32.SHBrowseForFolderW(ctypes.byref(bi))
        ole32.CoUninitialize()
        ole32 = None
        if not pidl:
            return ""
        shell32.SHGetPathFromIDListW.restype = wintypes.BOOL
        shell32.SHGetPathFromIDListW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p]
        path_buf = ctypes.create_unicode_buffer(260)
        ok = shell32.SHGetPathFromIDListW(pidl, path_buf)
        # 先取路径值, 再释放 PIDL(释放失败也不影响已拿到的路径)
        result = path_buf.value if ok else ""
        try:
            ole32.CoTaskMemFree(pidl)
        except Exception:
            pass
        return result
    except Exception:
        if ole32 is not None:
            try:
                ole32.CoUninitialize()
            except Exception:
                pass
        return ""


def today_folder():
    from datetime import date
    return date.today().strftime("%Y-%m-%d")


def current_output_dir(mode="organize"):
    """返回指定模式的结果所在目录(自定义输出且不加日期时返回目录本身, 否则返回日期子文件夹)."""
    task = TASKS.get(mode) or {}
    root = task.get("output_dir") or OUTPUT_DIR
    if task.get("add_date"):
        d = os.path.join(root, today_folder())
        return d if os.path.isdir(d) else root
    return root

# 四种模式各自独立的任务状态, 支持多个功能同时并行跑
MODES = ("organize", "merge", "split", "form")
TASKS = {m: {"running": False, "log": [], "result": None, "error": None,
             "output_dir": OUTPUT_DIR, "issues": [], "ruku_list": [], "form": None}
         for m in MODES}
TASK = TASKS["organize"]  # 兼容旧引用


def run_task(input_path, output_root=None, add_date=False, mode="organize",
             drop_blank=True, fix_rotate=True):
    task = TASKS[mode]
    task["running"] = True
    task["log"] = []
    task["result"] = None
    task["error"] = None
    task["issues"] = []
    task["ruku_list"] = []
    task["form"] = None
    out_root = output_root or OUTPUT_DIR
    task["output_dir"] = out_root
    task["add_date"] = add_date
    # 安全原则: 绝不删除输出目录里的任何已有文件, 只做追加写入.
    # (不再清空任何目录, 避免误删用户文件)
    try:
        import subprocess
        # 子进程一律用 python.exe + CREATE_NO_WINDOW 隐藏窗口.
        # 不用 pythonw.exe: 它在「由另一个无控制台的 pythonw 进程再拉起」时,
        # 在部分机器/安全软件环境下会直接以退出码 5(拒绝访问)秒退, 且一行输出都没有,
        # 排查起来极其费劲. python.exe + CREATE_NO_WINDOW 一样不弹窗, 但可靠得多.
        py = sys.executable
        if py.lower().endswith("pythonw.exe"):
            _py = py[:-len("pythonw.exe")] + "python.exe"
            if os.path.exists(_py):
                py = _py
        # -u 关闭缓冲, 让子脚本的 print 实时输出(否则日志会攒一大块才显示)
        # -X utf8 + PYTHONIOENCODING: 避免日志里的 ⚠ ✓ 这类符号在 GBK 下直接崩.
        env = dict(os.environ)
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"
        # 清掉外面注入的 Python 环境变量: 如果启动本服务的人(或宿主程序)设过
        # PYTHONPATH / PYTHONHOME, 子进程会去加载别处的模块甚至别的解释器,
        # 表现为「退出码 5 / 一行日志都没有」。子进程必须只用自己那套运行时.
        for _k in ("PYTHONPATH", "PYTHONHOME", "PYTHONSTARTUP", "PYTHONEXECUTABLE"):
            env.pop(_k, None)
        if mode == "merge":
            # 合并要按界面上的顺序来, 所以 input_path 是一个有序列表
            script = os.path.join(HERE, "merge.py")
            paths = input_path if isinstance(input_path, list) else [input_path]
            cmd = [py, "-X", "utf8", "-u", script, "-o", out_root] + paths
        elif mode == "form":
            # 格式填写: 读资料 → 抠字段 → 七栏填好(不产出文件, 结果走 __FORM__ 回传)
            script = os.path.join(HERE, "formfill.py")
            paths = input_path if isinstance(input_path, list) else [input_path]
            cmd = [py, "-X", "utf8", "-u", script] + paths
        elif mode == "split":
            # 按合同号拆分（原 8766 拆分工具的核心脚本，已并入本工具）
            script = os.path.join(HERE, "split_contract.py")
            cmd = [py, "-X", "utf8", "-u", script, input_path, "-o", out_root]
            if not drop_blank:
                cmd.append("--keep-blank")
            if not fix_rotate:
                cmd.append("--no-rotate")
        else:
            script = os.path.join(HERE, "organize.py")
            cmd = [py, "-u", script, input_path, "-o", out_root]
            if add_date:
                cmd.append("--date-folder")
        # 子进程偶尔会在「解释器自己都还没起来」的阶段就崩掉:
        #   Fatal Python error: Failed to import encodings module
        #   SyntaxError: source code string cannot contain null bytes
        # 这是杀毒软件 / 桌面同步盘在 Python 启动那一瞬间扫它自己的 Lib 目录造成的,
        # 跟业务代码无关, 同一条命令马上重跑就能过. 特征是一行有效日志都没有、只有
        # 这段 Fatal Python error, 所以识别到就自动重试, 别让用户看到这种东西.
        attempt = 0
        while True:
            attempt += 1
            proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                    text=True, encoding="utf-8", errors="ignore",
                                    env=env, cwd=HERE,
                                    creationflags=(subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0))
            for line in proc.stdout:
                line = line.rstrip("\n")
                # 拆分脚本用 __ISSUES__ 单独送出「需要人工核对」的清单，抽走不进日志，
                # 由界面渲染到结果面板上
                if line.startswith("__ISSUES__"):
                    try:
                        task["issues"].append(json.loads(line[len("__ISSUES__"):]))
                    except Exception:
                        pass
                    continue
                # 整理脚本用 __RUKU__ 单独送出「入库单号/采购订单号」清单，抽走不进日志，
                # 由界面渲染成可复制的编号看板
                if line.startswith("__RUKU__"):
                    try:
                        data = json.loads(line[len("__RUKU__"):])
                        task["ruku_list"].extend(data.get("items", []))
                    except Exception:
                        pass
                    continue
                if line.startswith("__FORM__"):
                    try:
                        task["form"] = json.loads(line[len("__FORM__"):])
                    except Exception:
                        pass
                    continue
                if line.strip():
                    task["log"].append(line)
            proc.wait()
            boot_crash = (proc.returncode != 0
                          and len(task["log"]) <= 12
                          and any("Fatal Python error" in x for x in task["log"]))
            if boot_crash and attempt < 4:
                task["log"].clear()
                task["issues"].clear()
                task["ruku_list"].clear()
                task["form"] = None
                import time as _time
                _time.sleep(1.5 * attempt)
                continue
            break
        if proc.returncode != 0:
            task["error"] = f"处理失败(退出码 {proc.returncode})"
        else:
            task["result"] = "完成"
    except Exception as e:
        task["error"] = str(e)
        import traceback
        task["log"].append(traceback.format_exc())
    finally:
        task["running"] = False


class Handler(BaseHTTPRequestHandler):
    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        # 不加这个浏览器会缓存 index.html, 改了界面刷新还是老的
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
        self.send_header("Pragma", "no-cache")
        self.send_header("Expires", "0")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        path = urlparse(self.path).path
        qs = parse_qs(urlparse(self.path).query)
        if path in ("/", "/index.html"):
            with open(os.path.join(HERE, "index.html"), "rb") as f:
                self._send(200, f.read(), "text/html; charset=utf-8")
        elif path == "/status":
            # ?mode=organize 返回单一模式状态; 不带参数返回全部四种
            mode = (qs.get("mode") or [""])[0].strip()
            if mode in MODES:
                self._send(200, json.dumps(TASKS[mode], ensure_ascii=False).encode("utf-8"))
            else:
                self._send(200, json.dumps(TASKS, ensure_ascii=False).encode("utf-8"))
        elif path == "/open_output":
            # ?mode=xxx 打开对应模式的输出目录
            mode = (qs.get("mode") or ["organize"])[0].strip()
            if mode not in MODES:
                mode = "organize"
            target = current_output_dir(mode)
            os.makedirs(target, exist_ok=True)
            os.startfile(target)
            self._send(200, b'{"ok":true}')
        elif path == "/choose_folder":
            # 弹 Windows 系统目录选择框, 返回所选路径.
            chosen = browse_folder_native()
            self._send(200, json.dumps({"path": chosen}, ensure_ascii=False).encode("utf-8"))
        elif path.startswith("/preview"):
            # 返回结果文件列表. ?mode=xxx 指定看哪个模式的产物.
            mode = (qs.get("mode") or ["organize"])[0].strip()
            if mode not in MODES:
                mode = "organize"
            files = []
            base = current_output_dir(mode)
            if os.path.isdir(base):
                for root, _dirs, fs in os.walk(base):
                    for f in fs:
                        if f.startswith(".") or f.startswith("~$"):
                            continue  # 隐藏文件 / Office 临时锁文件
                        if f.lower().endswith((".tmp", ".log")):
                            continue
                        rel = os.path.relpath(os.path.join(root, f), base)
                        files.append(rel.replace(os.sep, "/"))
            self._send(200, json.dumps({"files": sorted(files)}, ensure_ascii=False).encode("utf-8"))
        else:
            self._send(404, b"not found")

    def do_POST(self):
        path = urlparse(self.path).path
        if path == "/run":
            # JSON {input:路径, mode:模式}
            length = int(self.headers.get("Content-Length", 0))
            data = json.loads(self.rfile.read(length).decode("utf-8"))
            input_path = data.get("input", "")
            mode = data.get("mode", "organize")
            if mode not in MODES:
                mode = "organize"
            if not input_path or not os.path.exists(input_path):
                self._send(400, json.dumps({"error": "路径不存在"}, ensure_ascii=False).encode("utf-8"))
                return
            if TASKS[mode]["running"]:
                self._send(409, json.dumps({"error": "该功能任务进行中"}, ensure_ascii=False).encode("utf-8"))
                return
            threading.Thread(target=run_task, args=(input_path,), kwargs={"mode": mode}, daemon=True).start()
            self._send(200, b'{"ok":true}')
        elif path == "/upload_bin":
            # 二进制流上传(大文件专用, 不走 base64, 体积不膨胀, 前端直接传 file 对象).
            # URL: /upload_bin?name=文件名&first=1&mode=organize   body = 原始字节
            qs = parse_qs(urlparse(self.path).query)
            name = (qs.get("name") or [""])[0]
            mode = (qs.get("mode") or ["organize"])[0].strip()
            first = (qs.get("first") or ["0"])[0] == "1"
            if mode not in MODES:
                mode = "organize"
            name = os.path.basename(name or "")
            if not name:
                self._send(400, b'{"error":"missing name"}')
                return
            key = "dir_" + mode
            if first or CUR_BATCH.get(key) is None:
                import time
                CUR_BATCH[key] = os.path.join(
                    UPLOAD_DIR, mode, time.strftime("batch_%Y%m%d_%H%M%S"))
            batch_dir = CUR_BATCH[key]
            os.makedirs(batch_dir, exist_ok=True)
            dst = os.path.join(batch_dir, name)
            length = int(self.headers.get("Content-Length", 0))
            # 分块读二进制, 边读边写, 不把整个文件一次性读进内存
            with open(dst, "wb") as f:
                remaining = length
                while remaining > 0:
                    chunk = self.rfile.read(min(1024 * 1024, remaining))
                    if not chunk:
                        break
                    f.write(chunk)
                    remaining -= len(chunk)
            self._send(200, b'{"ok":true}')
        elif path == "/upload":
            # JSON {name:文件名, data:base64内容, first:是否新一批, mode:模式}
            length = int(self.headers.get("Content-Length", 0))
            data = json.loads(self.rfile.read(length).decode("utf-8"))
            name = data.get("name", "")
            b64 = data.get("data", "")
            mode = data.get("mode", "organize")
            if mode not in MODES:
                mode = "organize"
            if not name or not b64:
                self._send(400, json.dumps({"error": "缺少文件数据"}, ensure_ascii=False).encode("utf-8"))
                return
            # 每个模式用独立的暂存子目录, 四种功能并发上传互不覆盖
            key = "dir_" + mode
            if data.get("first") or CUR_BATCH.get(key) is None:
                import time
                CUR_BATCH[key] = os.path.join(
                    UPLOAD_DIR, mode, time.strftime("batch_%Y%m%d_%H%M%S"))
            batch_dir = CUR_BATCH[key]
            os.makedirs(batch_dir, exist_ok=True)
            dst = os.path.join(batch_dir, os.path.basename(name))
            with open(dst, "wb") as f:
                f.write(base64.b64decode(b64))
            self._send(200, b'{"ok":true}')
        elif path == "/start":
            # 用本次会话上传的文件启动任务, 可选 {output:自定义输出目录, mode:模式}
            length = int(self.headers.get("Content-Length", 0))
            req = {}
            if length:
                try:
                    req = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
                except Exception:
                    req = {}
            mode = (req.get("mode") or "organize").strip()
            if mode not in MODES:
                mode = "organize"
            # 只挡「同一种模式」的重复提交, 不同模式可以同时并行跑
            if TASKS[mode]["running"]:
                self._send(409, json.dumps({"error": "该功能任务进行中"}, ensure_ascii=False).encode("utf-8"))
                return
            key = "dir_" + mode
            batch_dir = CUR_BATCH.get(key)
            if not batch_dir or not os.path.isdir(batch_dir) or not os.listdir(batch_dir):
                self._send(400, json.dumps({"error": "暂存目录为空, 请先上传文件"}, ensure_ascii=False).encode("utf-8"))
                return
            out_root = (req.get("output") or "").strip() or OUTPUT_DIR
            # 自定义了输出目录 → 直接输出到该目录(不加日期); 未自定义 → 默认加日期
            add_date = not out_root or os.path.abspath(out_root) == os.path.abspath(OUTPUT_DIR)
            custom_out = bool((req.get("output") or "").strip())
            # 每种模式默认落到各自的子目录, 免得不同结果混在一起
            subdir = {"merge": "合并", "split": "拆分", "form": "格式填写"}.get(mode)
            if subdir and not custom_out:
                out_root = os.path.join(OUTPUT_DIR, subdir)
            if mode != "organize":
                add_date = False

            items = [os.path.join(batch_dir, f) for f in os.listdir(batch_dir)]
            if mode == "merge":
                # 按界面上文件列表的顺序处理; 没传 order 就按文件名排序
                order = req.get("order") or []
                names = [f for f in os.listdir(batch_dir)
                         if os.path.isfile(os.path.join(batch_dir, f))]
                if order:
                    pos = {n: i for i, n in enumerate(order)}
                    names.sort(key=lambda n: (pos.get(n, 10 ** 6), n))
                else:
                    names.sort()
                target = [os.path.join(batch_dir, n) for n in names]
            else:
                target = items[0] if len(items) == 1 else batch_dir
            threading.Thread(target=run_task,
                             args=(target, out_root, add_date, mode,
                                   bool(req.get("dropBlank", True)),
                                   bool(req.get("fixRotate", True))),
                             daemon=True).start()
            self._send(200, b'{"ok":true}')
        else:
            self._send(404, b"not found")

    def log_message(self, *a):
        pass


def already_running(port=PORT):
    """探测本机上是否已有本工具的服务端在跑.
    Windows 下 HTTPServer 默认 SO_REUSEADDR, 多个实例能同时绑定同一端口,
    请求会被随机分给其中一个, 导致界面状态和任务对不上, 所以启动前先探测.

    注意: 只靠 connect 成功不可靠——端口上残留的 TIME_WAIT 连接也能 connect 上,
    会误判「已有服务」导致新实例直接退出、结果谁都起不来. 所以必须真正收到
    200 响应才算数."""
    import socket
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    s.settimeout(1.5)
    try:
        s.connect(("127.0.0.1", port))
        s.sendall(b"GET /status HTTP/1.0\r\nHost: 127.0.0.1\r\nConnection: close\r\n\r\n")
        # 读完整响应, 只有收到 200 才算真服务; TIME_WAIT 残留会连接后立刻关闭,
        # recv 得到空串或超时, 走 except 分支返回 False.
        buf = b""
        while True:
            try:
                chunk = s.recv(4096)
            except socket.timeout:
                break
            if not chunk:
                break
            buf += chunk
        return b"200" in buf.split(b"\r\n", 1)[0]
    except Exception:
        return False
    finally:
        try:
            s.close()
        except Exception:
            pass


def _boot_log(msg):
    """把启动/崩溃情况追加到「服务日志.txt」.

    pythonw 没有控制台, 开机自启失败时什么都看不到(任务计划里只留一个退出码 1),
    所以这里自己落一份账, 出问题直接看这个文件."""
    try:
        p = os.path.join(HERE, "服务日志.txt")
        if os.path.exists(p) and os.path.getsize(p) > 200 * 1024:
            os.replace(p, p + ".old")
        with open(p, "a", encoding="utf-8") as f:
            f.write("[%s] %s\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), msg))
    except Exception:
        pass


def main():
    _boot_log("启动 python=%s cwd=%s" % (sys.executable, os.getcwd()))
    try:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        if already_running():
            _boot_log("已有实例在跑，本实例退出（%d）" % PORT)
            print(f"工具已在运行，直接访问 http://127.0.0.1:{PORT}（无需重复启动）")
            webbrowser.open(f"http://127.0.0.1:{PORT}")
            return
        # 只监听本机回环 127.0.0.1: 局域网里别人打不开这个地址.
        # (以前是 0.0.0.0, 同网段的人也能访问, 点操作还会弹在这台电脑上)
        server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
        _boot_log("监听成功 127.0.0.1:%d (仅本机)" % PORT)
        print(f"工具已启动，仅本机可访问 http://127.0.0.1:{PORT}")
        webbrowser.open(f"http://127.0.0.1:{PORT}")
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
        _boot_log("正常退出（Ctrl+C）")
    except SystemExit:
        raise
    except BaseException as e:
        _boot_log("启动失败: %r" % (e,))
        import traceback
        _boot_log(traceback.format_exc())
        raise


if __name__ == "__main__":
    # 支持 --no-browser: 开机自启等场景不自动弹浏览器
    if "--no-browser" in sys.argv:
        webbrowser.open = lambda *a, **k: None
    main()

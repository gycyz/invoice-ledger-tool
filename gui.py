# -*- coding: utf-8 -*-
"""进项发票台账工具 · 窗口版

双击打开 → 选放导出表的文件夹 → 点「开始生成」→ 产物落在「产物\\当天日期\\」。
命令行版仍然可用（`脚本\\invoice_ledger.py`），两者跑的是同一套代码。

设计说明：
- 核心逻辑全部复用 invoice_ledger，本文件只做「选文件 + 显示进度 + 报错说人话」。
- 加载 pandas 要 10 秒左右，所以窗口先出来、核心模块在后台线程里导入，
  状态栏显示「正在加载组件…」，避免甲方以为卡死。
"""
from __future__ import annotations

import contextlib
import io
import os
import queue
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

try:  # 拖入支持：装了 tkinterdnd2 就启用，没装就退回"浏览"按钮
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _DND = True
except Exception:  # noqa: BLE001
    DND_FILES = None
    TkinterDnD = None
    _DND = False

FONT = "Microsoft YaHei UI"
MONO = "Consolas"

# exe 运行时以 exe 所在目录为根（发布包结构），源码运行时以本文件所在目录为根
APP_BASE = (Path(sys.executable).resolve().parent
            if getattr(sys, "frozen", False)
            else Path(__file__).resolve().parent)


def core_dir() -> Path:
    """核心脚本所在目录：源码态在 脚本\\，打包后与本文件同级（已被打进 exe）。"""
    d = APP_BASE / "脚本"
    return d if d.is_dir() else APP_BASE


def friendly_error(exc: BaseException) -> str:
    """异常翻译成甲方能看懂的话。"""
    name, msg = type(exc).__name__, str(exc).strip()
    low = msg.lower()
    tail = f"（原始信息：{name}: {msg}）"

    if isinstance(exc, PermissionError) or "permission" in low:
        return ("结果文件写不进去：可能正被 Excel 打开。\n"
                "先把打开着的台账 xlsx 关掉，再点一次「开始生成」。\n" + tail)
    if isinstance(exc, FileNotFoundError):
        return ("找不到导出的表：路径变了，或者文件被移走了。\n"
                "重新选一次文件夹再试。\n" + tail)
    if isinstance(exc, (KeyError, ValueError)) or "not a valid" in low:
        return ("这张表读不了，常见三种原因：\n"
                "① 不是税局「全量发票查询」导出的 xlsx（自己整理的台账跑不了）\n"
                "② 文件是 .xls 老格式或已损坏\n"
                "③ 表头被删改过\n" + tail)
    if isinstance(exc, ImportError) or "no module" in low:
        return ("缺少运行组件，程序不完整。\n"
                "请把整个文件夹一起解压，不要只把 exe 拎出来。\n" + tail)
    return ("程序碰到了没预料到的问题，不是你操作错了。\n"
            "把下面这段整段截图发给我就能定位：\n" + tail)


_BaseTk = TkinterDnD.Tk if _DND else tk.Tk


class App(_BaseTk):
    def __init__(self):
        super().__init__()
        self.title("进项发票台账工具")
        self.minsize(760, 620)
        self._q: queue.Queue = queue.Queue()
        self._busy = False
        self._core = None
        self._out_dir: Path | None = None

        self._setup_style()
        self._center(900, 700)
        self._build_ui()

        self.status = tk.StringVar(value="正在加载组件（首次约 10 秒）…")
        ttk.Label(self, textvariable=self.status, anchor="w",
                  padding=(14, 4)).pack(fill="x", side="bottom")

        self._install_dnd()
        self._poll_id = self.after(120, self._poll)
        # 核心模块在后台导入，窗口先出现，加载期间不假装「就绪」
        threading.Thread(target=self._load_core, daemon=True).start()

    # ---------- 外观 ----------

    def _setup_style(self):
        style = ttk.Style(self)
        for theme in ("vista", "winnative", "clam"):
            try:
                style.theme_use(theme)
                break
            except tk.TclError:
                continue
        style.configure(".", font=(FONT, 10))
        style.configure("Go.TButton", font=(FONT, 10, "bold"))
        style.configure("TLabelframe.Label", font=(FONT, 10, "bold"))

    def _center(self, w: int, h: int):
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = max(720, min(w, sw - 60))
        h = max(560, min(h, sh - 120))
        self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 3)}")

    # ---------- 界面 ----------

    def _build_ui(self):
        pad = {"padx": 12, "pady": 6}

        src_frame = ttk.LabelFrame(self, text="1. 导出表放在哪", padding=8)
        src_frame.pack(fill="x", **pad)

        self.src_var = tk.StringVar(value=str(APP_BASE / "原始数据"))
        ttk.Entry(src_frame, textvariable=self.src_var).pack(
            side="left", fill="x", expand=True, padx=(0, 6))
        self.btn_folder = ttk.Button(src_frame, text="选文件夹",
                                     command=self._pick_folder, width=11)
        self.btn_folder.pack(side="left", padx=3)
        self.btn_file = ttk.Button(src_frame, text="选单个文件",
                                   command=self._pick_file, width=12)
        self.btn_file.pack(side="left")
        ttk.Label(self, anchor="w", foreground="#666666",
                  text="把电子税务局「全量发票查询」导出的 xlsx 放进文件或文件夹；"
                       "文件夹里有多个时，自动取最新修改的那个。"
                  ).pack(fill="x", padx=22)

        date_frame = ttk.LabelFrame(self, text="2. 统计区间（可留空，留空按数据实际范围）",
                                    padding=8)
        date_frame.pack(fill="x", **pad)
        ttk.Label(date_frame, text="起始").pack(side="left")
        self.start_var = tk.StringVar()
        ttk.Entry(date_frame, textvariable=self.start_var, width=14).pack(
            side="left", padx=(6, 16))
        ttk.Label(date_frame, text="截止").pack(side="left")
        self.end_var = tk.StringVar()
        ttk.Entry(date_frame, textvariable=self.end_var, width=14).pack(
            side="left", padx=(6, 16))
        ttk.Label(date_frame, text="格式 2026-09-01", foreground="#666666").pack(side="left")

        out_frame = ttk.LabelFrame(self, text="3. 结果放到哪", padding=8)
        out_frame.pack(fill="x", **pad)
        self.out_var = tk.StringVar(
            value=str(APP_BASE / "产物" / datetime.now().strftime("%Y-%m-%d")))
        ttk.Entry(out_frame, textvariable=self.out_var).pack(
            side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(out_frame, text="选目录", command=self._pick_outdir,
                   width=11).pack(side="left")

        act = ttk.Frame(self)
        act.pack(fill="x", **pad)
        self.btn_go = ttk.Button(act, text="开始生成", style="Go.TButton",
                                 command=self._start, width=16)
        self.btn_go.pack(side="left")
        self.btn_open = ttk.Button(act, text="打开结果文件夹", command=self._open_out,
                                   state="disabled", width=16)
        self.btn_open.pack(side="left", padx=8)

        log_frame = ttk.LabelFrame(self, text="运行情况", padding=6)
        log_frame.pack(fill="both", expand=True, **pad)
        self.log_text = ScrolledText(log_frame, height=14, wrap="word",
                                     font=(MONO, 9), state="disabled")
        self.log_text.pack(fill="both", expand=True)
        self.log_text.tag_config("ok", foreground="#1a7f37")
        self.log_text.tag_config("err", foreground="#c62828")
        self.log_text.tag_config("info", foreground="#555555")

    # ---------- 选路径 ----------

    def _pick_folder(self):
        d = filedialog.askdirectory(title="选放导出表的文件夹",
                                    initialdir=self.src_var.get() or str(APP_BASE))
        if d:
            self.src_var.set(d)

    def _pick_file(self):
        f = filedialog.askopenfilename(
            title="选导出的 xlsx", filetypes=[("Excel 文件", "*.xlsx"), ("全部文件", "*.*")])
        if f:
            self.src_var.set(f)

    def _pick_outdir(self):
        d = filedialog.askdirectory(title="选结果目录",
                                    initialdir=self.out_var.get() or str(APP_BASE))
        if d:
            self.out_var.set(d)

    def _open_out(self):
        if self._out_dir and self._out_dir.exists():
            os.startfile(str(self._out_dir))  # noqa: S606  Windows 专用

    # ---------- 日志与任务 ----------

    def log(self, text: str, tag: str = "info"):
        self._q.put(("log", text, tag))

    def _load_core(self):
        try:
            d = core_dir()
            if str(d) not in sys.path:
                sys.path.insert(0, str(d))
            import importlib
            mod = importlib.import_module("invoice_ledger")
            self._core = mod
            self._q.put(("ready", getattr(mod, "APP_VERSION", ""), ""))
        except Exception as e:  # noqa: BLE001
            self._q.put(("fatal", f"{type(e).__name__}: {e}", ""))

    def destroy(self):
        """关窗口时先取消轮询定时器，否则 Tcl 会报 invalid command name。"""
        try:
            if getattr(self, "_poll_id", None):
                self.after_cancel(self._poll_id)
                self._poll_id = None
        except Exception:  # noqa: BLE001
            pass
        super().destroy()

    def report_callback_exception(self, exc, val, tb):
        """Tk 回调里的异常别只写 stderr（窗口版看不见），直接进日志窗。"""
        self._append(f"[界面异常] {exc.__name__}: {val}", "err")

    def _install_dnd(self):
        if not _DND:
            return
        try:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)
            self._append("提示：导出的 xlsx 或整个文件夹可以直接拖进这个窗口。", "info")
        except Exception as e:  # noqa: BLE001
            self._append(f"拖入功能未启用（{type(e).__name__}），用「选文件夹」一样可以。", "info")

    def _on_drop(self, event):
        try:
            paths = [p for p in (s.strip() for s in self.tk.splitlist(event.data)) if p]
        except Exception:  # noqa: BLE001
            paths = [str(event.data).strip()]
        if not paths:
            return "break"
        p = Path(paths[0])
        if len(paths) > 1:
            self._append(f"拖进来 {len(paths)} 个，只用第一个：{p.name}", "info")
        if p.is_dir():
            self.src_var.set(str(p))
            self._append(f"已接收文件夹：{p}", "ok")
        elif p.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
            self.src_var.set(str(p))
            self._append(f"已接收文件：{p.name}", "ok")
        else:
            self._append(f"这个文件类型不支持：{p.suffix or '无后缀'}（要税局导出的 .xlsx）", "err")
        return "break"

    def _start(self):
        if self._busy:
            messagebox.showinfo("请稍候", "上一次还在处理中")
            return
        if self._core is None:
            messagebox.showinfo("请稍候", "组件还在加载，等状态栏显示「就绪」再点")
            return

        src = self.src_var.get().strip()
        if not src:
            messagebox.showwarning("缺少输入", "请先选放导出表的文件夹或文件")
            return
        if not Path(src).exists():
            messagebox.showwarning("路径不存在", f"找不到：\n{src}")
            return

        argv = [src, "--out", self.out_var.get().strip() or
                str(APP_BASE / "产物" / datetime.now().strftime("%Y-%m-%d"))]
        for flag, var in (("--start", self.start_var), ("--end", self.end_var)):
            v = var.get().strip()
            if not v:
                continue
            try:
                datetime.strptime(v, "%Y-%m-%d")
            except ValueError:
                messagebox.showwarning("日期格式不对",
                                       f"{flag} 要写成年-月-日，例如 2026-09-01，现在是：{v}")
                return
            argv += [flag, v]

        self._busy = True
        self.btn_go.configure(state="disabled")
        self.btn_open.configure(state="disabled")
        self.status.set("正在处理…（几百张发票通常 10–30 秒）")

        def worker():
            buf = io.StringIO()
            try:
                with contextlib.redirect_stdout(buf):
                    code = self._core.main(argv)
                self._q.put(("done", buf.getvalue(), code))
            except SystemExit as e:
                msg = buf.getvalue() + "\n" + (str(e.code) if e.code not in (0, None) else "")
                self._q.put(("fail", msg.strip(), 1))
            except Exception as e:  # noqa: BLE001
                self._q.put(("fail", friendly_error(e), 1))

        threading.Thread(target=worker, daemon=True).start()

    def _poll(self):
        try:
            while True:
                try:
                    kind, payload, extra = self._q.get_nowait()
                except queue.Empty:
                    break
                try:
                    self._handle(kind, payload, extra)
                except Exception as e:  # noqa: BLE001
                    # 单条消息处理出错不能把整个轮询打死，否则按钮永远恢复不了
                    self._append(f"[内部错误] {type(e).__name__}: {e}", "err")
                    self._finish(True)
        finally:
            self._poll_id = self.after(120, self._poll)

    def _handle(self, kind: str, payload: str, extra):
        if kind == "log":
            self._append(payload, extra or "info")
        elif kind == "ready":
            self.status.set(f"就绪（版本 {payload}）")
            self._append("组件加载完成，可以点了。", "ok")
        elif kind == "fatal":
            self.status.set("组件加载失败")
            self._append("加载失败：" + payload, "err")
            messagebox.showerror("启动失败",
                                 "核心组件没加载起来，请把这段发给开发者：\n" + payload)
        elif kind == "done":
            for line in payload.splitlines():
                if line.strip():
                    self._append(line, "info")
            actual = None
            for line in payload.splitlines():
                if "输出目录" in line:
                    actual = Path(line.split("输出目录", 1)[1].lstrip("：: ").strip())
            self._out_dir = actual or Path(self.out_var.get().strip())
            try:
                self.out_var.set(str(self._out_dir))
            except Exception:  # noqa: BLE001
                pass
            self._append("完成，结果在：" + str(self._out_dir), "ok")
            self._finish(False)
        elif kind == "fail":
            for line in payload.splitlines():
                if line.strip():
                    self._append(line, "err")
            self._finish(True)

    def _append(self, text: str, tag: str = "info"):
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{stamp}] {text}\n", tag)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _finish(self, error: bool):
        self._busy = False
        self.btn_go.configure(state="normal")
        if error:
            self.status.set("出错了，看下面红字")
        else:
            self.status.set("完成")
            self.btn_open.configure(state="normal")


def main() -> int:
    try:
        app = App()
    except Exception as e:  # noqa: BLE001  窗口都没起来时至少留个痕
        try:
            (APP_BASE / "启动失败.log").write_text(
                f"{datetime.now():%Y-%m-%d %H:%M:%S} {type(e).__name__}: {e}\n",
                encoding="utf-8")
        finally:
            raise
    app.mainloop()
    return 0


def cli_mode(argv: list[str]) -> int:
    """--auto：不开窗口，直接按参数跑一遍（自测/批处理用）。"""
    d = core_dir()
    if str(d) not in sys.path:
        sys.path.insert(0, str(d))
    import importlib

    mod = importlib.import_module("invoice_ledger")
    return mod.main([a for a in argv if a != "--auto"])


if __name__ == "__main__":
    if "--auto" in sys.argv:
        sys.exit(cli_mode(sys.argv[1:]))
    sys.exit(main())

"""从系统浏览器接收金山文档导出；登录和网页导出由用户完成。"""
from __future__ import annotations

from pathlib import Path
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import webbrowser

from kdocs_import import (
    DEFAULT_KDOCS_URL, DownloadMonitor, WorkbookInfo, default_download_dir,
    import_workbook, validate_kdocs_url, validate_workbook,
)


def _watch_downloads(directory: Path, events: queue.Queue, stop: threading.Event,
                     watch_stop: threading.Event, watch_id: int, url: str) -> None:
    """后台只持有普通数据，不持有 Tk 窗口或变量。"""
    try:
        monitor = DownloadMonitor(directory)
        if stop.is_set() or watch_stop.is_set():
            return
        events.put(("ready", watch_id, url))
        while not stop.is_set() and not watch_stop.wait(1.0):
            found = monitor.poll()
            if found:
                events.put(("files", watch_id, found))
    except Exception as exc:
        events.put(("watch_error", watch_id, str(exc)))


def _validate_download(path: Path, events: queue.Queue) -> None:
    try:
        events.put(("validated", validate_workbook(path)))
    except Exception as exc:
        events.put(("error", str(exc)))


def _copy_download(info: WorkbookInfo, import_dir: Path, events: queue.Queue) -> None:
    try:
        events.put(("imported", import_workbook(info, import_dir), info))
    except Exception as exc:
        events.put(("error", str(exc)))


class KdocsImportDialog(tk.Toplevel):
    def __init__(self, parent: tk.Misc, import_dir: Path):
        super().__init__(parent)
        self.title("从金山文档导入党员信息")
        self.geometry("820x590")
        self.minsize(720, 530)
        self.transient(parent)
        self.result: Path | None = None
        self.workbook_info: WorkbookInfo | None = None
        self.import_dir = import_dir
        self.url = tk.StringVar(value=DEFAULT_KDOCS_URL)
        self.directory = tk.StringVar(value=str(default_download_dir()))
        self.status = tk.StringVar(value="粘贴链接后点击“打开网页并监测”，或直接选择已下载的 Excel。")
        self._events: queue.Queue = queue.Queue()
        self._stop = threading.Event()
        self._watch_stop = threading.Event()
        self._watch_id = 0
        self._busy = False
        self._preparing = False
        self._importing = False
        self._paths: list[Path] = []
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.bind("<Escape>", lambda _event: self.close())
        self.grab_set()
        self._after_id = self.after(150, self._drain_events)

    def _build_ui(self) -> None:
        body = ttk.Frame(self, padding=16)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="1. 打开网页，在浏览器中登录并导出完整 Excel（.xlsx）。\n"
                             "2. 回到这里，选择检测到的文件，校验后确认导入。",
                  justify="left").pack(anchor="w")
        ttk.Label(body, text="程序不会读取或保存你的账号、密码、Cookie，也不会上传党员信息。",
                  foreground="#555555").pack(anchor="w", pady=(6, 12))
        fields = ttk.Frame(body)
        fields.pack(fill="x")
        ttk.Label(fields, text="金山文档链接：").grid(row=0, column=0, sticky="w", pady=4)
        self.url_entry = ttk.Entry(fields, textvariable=self.url)
        self.url_entry.grid(row=0, column=1, columnspan=2, sticky="ew", pady=4)
        ttk.Label(fields, text="浏览器下载目录：").grid(row=1, column=0, sticky="w", pady=4)
        self.dir_entry = ttk.Entry(fields, textvariable=self.directory)
        self.dir_entry.grid(row=1, column=1, sticky="ew", pady=4)
        self.dir_button = ttk.Button(fields, text="更换…", command=self.choose_directory)
        self.dir_button.grid(row=1, column=2, padx=(8, 0))
        fields.columnconfigure(1, weight=1)
        actions = ttk.Frame(body)
        actions.pack(fill="x", pady=10)
        self.open_button = ttk.Button(actions, text="打开网页并监测", command=self.open_webpage)
        self.open_button.pack(side="left")
        self.manual_button = ttk.Button(actions, text="选择已下载的 Excel…", command=self.choose_file)
        self.manual_button.pack(side="left", padx=8)
        ttk.Label(body, text="本次监测到的新下载（旧文件不会自动选入；可用上方按钮手动选择）：").pack(anchor="w")
        file_frame = ttk.Frame(body)
        file_frame.pack(fill="both", expand=True, pady=(5, 8))
        self.files = tk.Listbox(file_frame, height=7, exportselection=False, activestyle="dotbox")
        scrollbar = ttk.Scrollbar(file_frame, orient="vertical", command=self.files.yview)
        self.files.configure(yscrollcommand=scrollbar.set)
        self.files.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.files.bind("<Double-1>", lambda _event: self.check_selected())
        ttk.Label(body, textvariable=self.status, wraplength=740, justify="left").pack(anchor="w", pady=6)
        ttk.Label(body, text="请勿导出 CSV 或只导出当前视图；要保留人员主表、个人补充表和批次流程表。\n"
                             "若网页没有导出权限，请联系文档管理员；仅有分享链接不能绕过登录或权限。",
                  foreground="#555555", justify="left", wraplength=740).pack(anchor="w", pady=6)
        bottom = ttk.Frame(body)
        bottom.pack(fill="x", pady=(8, 0))
        self.cancel_button = ttk.Button(bottom, text="取消", command=self.close)
        self.cancel_button.pack(side="right")
        self.import_button = ttk.Button(bottom, text="校验并导入所选 Excel", command=self.check_selected)
        self.import_button.pack(side="right", padx=8)

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        state = "disabled" if busy else "normal"
        for widget in (self.open_button, self.manual_button, self.dir_button,
                       self.dir_entry, self.url_entry, self.import_button, self.files):
            widget.configure(state=state)
        self.cancel_button.configure(state="disabled" if self._importing else "normal")

    def choose_directory(self) -> None:
        if self._busy:
            return
        selected = filedialog.askdirectory(parent=self, title="选择浏览器实际保存下载文件的目录")
        if selected:
            self._watch_stop.set()
            self._watch_id += 1
            self.directory.set(selected)
            self._paths.clear()
            self.files.delete(0, tk.END)
            self.status.set("下载目录已更换，请重新点击“打开网页并监测”。已有文件可手动选择。")

    def open_webpage(self) -> None:
        if self._busy:
            return
        try:
            url = validate_kdocs_url(self.url.get())
            directory = Path(self.directory.get().strip()).expanduser()
            if not directory.is_dir():
                raise ValueError("下载目录不存在，请更换为浏览器实际使用的下载目录。")
        except ValueError as exc:
            messagebox.showerror("无法打开", str(exc), parent=self)
            return
        self._watch_stop.set()
        self._watch_stop = threading.Event()
        self._watch_id += 1
        watch_id = self._watch_id
        self._paths.clear()
        self.files.delete(0, tk.END)
        self._preparing = True
        self._set_busy(True)
        self.status.set("正在记录下载目录基线…")
        # 先记录基线，再通过 ready 事件打开浏览器，避免漏掉很快完成的下载。
        threading.Thread(target=_watch_downloads,
                         args=(directory, self._events, self._stop, self._watch_stop, watch_id, url),
                         daemon=True).start()

    def _add_paths(self, paths: list[Path]) -> None:
        if self._busy:
            return
        for path in paths:
            if path not in self._paths:
                self._paths.append(path)
                self.files.insert(tk.END, str(path))
        if self._paths and not self.files.curselection():
            self.files.selection_set(0)
        self.status.set(f"已找到 {len(self._paths)} 个候选文件。请选择本次导出的党员信息表，点击“校验并导入”。")

    def choose_file(self) -> None:
        if self._busy:
            return
        selected = filedialog.askopenfilename(
            parent=self, title="选择从金山文档导出的完整党员信息工作簿",
            initialdir=self.directory.get(), filetypes=[("Excel 工作簿", "*.xlsx")],
        )
        if selected:
            path = Path(selected)
            self._add_paths([path])
            self.files.selection_clear(0, tk.END)
            self.files.selection_set(self._paths.index(path))
            self.check_selected()

    def check_selected(self) -> None:
        if self._busy:
            return
        selection = self.files.curselection()
        if not selection:
            messagebox.showinfo("请选择文件", "请先导出 Excel，或点击“选择已下载的 Excel…”。", parent=self)
            return
        path = self._paths[selection[0]]
        self._set_busy(True)
        self.status.set("正在只读检查 Excel 的人员、批次和工作表，请稍候…")

        threading.Thread(target=_validate_download, args=(path, self._events), daemon=True).start()

    def _confirm_import(self, info: WorkbookInfo) -> None:
        if not messagebox.askyesno(
            "确认导入党员信息", info.summary() + "\n\n是否将完整文件复制到“_数据导入”，并用于本次生成？\n不会覆盖任何历史文件。",
            parent=self,
        ):
            self._set_busy(False)
            self.status.set("已取消本次导入，原数据文件未改变。可重新选择文件。")
            return
        self._importing = True
        self._set_busy(True)
        self.status.set("正在完整复制并校验文件，不会覆盖旧数据…")

        threading.Thread(target=_copy_download,
                         args=(info, self.import_dir, self._events), daemon=True).start()

    def _drain_events(self) -> None:
        if self._stop.is_set():
            return
        try:
            while True:
                event = self._events.get_nowait()
                kind = event[0]
                if kind in {"ready", "files", "watch_error"} and event[1] != self._watch_id:
                    continue
                if kind == "ready":
                    self._preparing = False
                    self._set_busy(False)
                    try:
                        if not webbrowser.open(event[2], new=2):
                            raise OSError("系统未能打开默认浏览器。")
                        self.status.set("正在监测下载。请在网页中登录，导出完整 Excel，然后回到此窗口。")
                    except Exception as exc:
                        self.status.set("监测已开始；可手动将上方链接复制到浏览器打开。")
                        messagebox.showwarning("请手动打开网页", str(exc), parent=self)
                elif kind == "files":
                    # 忙于校验时不更改当前选择；保留事件，稍后显示。
                    if self._busy:
                        self._events.put(event)
                        break
                    self._add_paths(event[2])
                elif kind == "watch_error":
                    if self._preparing:
                        self._preparing = False
                        self._set_busy(False)
                    if not self._busy:
                        self.status.set("下载目录监测失败，可更换目录或手动选择已下载的 Excel。")
                elif kind == "validated":
                    self._confirm_import(event[1])
                elif kind == "imported":
                    self.result, self.workbook_info = event[1:]
                    self._importing = False
                    self.close()
                    return
                elif kind == "error":
                    self._importing = False
                    self._set_busy(False)
                    self.status.set("导入未完成，原数据文件未改变。请检查后重试。")
                    messagebox.showerror("导入失败", event[1], parent=self)
        except queue.Empty:
            pass
        if not self._stop.is_set():
            self._after_id = self.after(150, self._drain_events)

    def close(self) -> None:
        if self._importing:
            return
        self._stop.set()
        self._watch_stop.set()
        self.after_cancel(self._after_id)
        self.grab_release()
        self.destroy()

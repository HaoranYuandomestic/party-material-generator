#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""党员发展材料生成器图形界面。

该文件可直接用 Python 运行，也可由 PyInstaller 打包为 Windows EXE 或 macOS App。
核心材料规则仍由“党员发展材料生成.py”提供。
"""

from __future__ import annotations

import builtins
import io
import json
import os
import shutil
import subprocess
import sys
import traceback
from contextlib import redirect_stderr, redirect_stdout
from datetime import date, datetime, timedelta
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import 党员发展材料生成 as generator
from college_catalog_ui import CollegeBranchCatalogDialog
from personal_pdf_ui import PersonalPdfDialog
from kdocs_import_ui import KdocsImportDialog


APP_TITLE = "党员发展材料生成器（多学院版）"
SUPPORTED_SUFFIXES = {".xlsx", ".xls", ".csv"}


def check_docx_resources() -> dict[str, object]:
    """实际创建并往返保存页眉、页脚，检查冻结应用中的 Word 内置资源。"""
    import docx
    from docx.parts import hdrftr

    # 不 resolve() 或归一化：POSIX 必须真正经过 parts 目录，和库内的路径一致。
    templates = Path(hdrftr.__file__).parent / ".." / "templates"
    required = (
        "default.docx", "default-header.xml", "default-footer.xml",
        "default-comments.xml", "default-settings.xml", "default-styles.xml",
    )
    try:
        for filename in required:
            if not (templates / filename).read_bytes():
                raise ValueError(f"Word 内置资源为空：{filename}")
        document = docx.Document()
        section = document.sections[0]
        section.different_first_page_header_footer = True
        document.settings.odd_and_even_pages_header_footer = True
        for story in (
            section.header, section.footer,
            section.first_page_header, section.first_page_footer,
            section.even_page_header, section.even_page_footer,
        ):
            story.paragraphs[0].text = "Word 资源自检"
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)
        restored = docx.Document(buffer).sections[0]
        for story in (
            restored.header, restored.footer,
            restored.first_page_header, restored.first_page_footer,
            restored.even_page_header, restored.even_page_footer,
        ):
            if story.paragraphs[0].text != "Word 资源自检":
                raise ValueError("Word 页眉、页脚保存后校验失败。")
    except Exception as exc:
        raise RuntimeError(
            "程序内部的 Word 资源不完整，已停止生成，避免只留下部分材料。\n"
            "这不是 Excel 数据或材料模板的问题。Mac 用户请运行随附的"
            "“修复Mac应用.command”，或使用新版打包配置重新构建。\n"
            f"原始错误：{exc}"
        ) from exc
    return {"ok": True, "template_files": list(required), "header_footer_roundtrip": True}


def open_in_file_manager(path: Path) -> None:
    """用当前系统的文件管理器打开目录。"""
    path.mkdir(parents=True, exist_ok=True)
    if sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    elif os.name == "nt":
        os.startfile(path)
    else:
        subprocess.Popen(["xdg-open", str(path)])


class UserCancelled(Exception):
    """用户取消当前生成向导。"""


class ChoiceDialog(simpledialog.Dialog):
    def __init__(self, parent: tk.Misc, prompt: str, options: list[str]):
        self.prompt = prompt.strip().rstrip("：:")
        self.options = options
        self.result: str | None = None
        super().__init__(parent, title="请选择")

    def body(self, master: tk.Misc):
        ttk.Label(master, text=self.prompt, wraplength=600, justify="left").pack(
            anchor="w", padx=8, pady=(8, 10)
        )
        height = min(max(len(self.options), 3), 12)
        self.listbox = tk.Listbox(
            master,
            height=height,
            width=78,
            activestyle="dotbox",
            exportselection=False,
            font=("Microsoft YaHei UI", 10),
        )
        for option in self.options:
            self.listbox.insert(tk.END, option)
        self.listbox.selection_set(0)
        self.listbox.activate(0)
        self.listbox.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.listbox.bind("<Double-Button-1>", lambda _event: self.ok())
        return self.listbox

    def validate(self) -> bool:
        if not self.listbox.curselection():
            messagebox.showwarning("请选择", "请先选中一项。", parent=self)
            return False
        return True

    def apply(self) -> None:
        self.result = self.options[self.listbox.curselection()[0]]


class BranchDialog(simpledialog.Dialog):
    """录入或修改党支部，并在返回前确认党支部和支委会名称。"""

    def __init__(self, parent: tk.Misc, initial_name: str = "", title: str = "新增党支部"):
        self.branch_text = tk.StringVar(value=initial_name)
        self.committee_text = tk.StringVar(value="请先输入党支部名称")
        self.result: tuple[str, str] | None = None
        super().__init__(parent, title=title)

    def body(self, master: tk.Misc):
        master.columnconfigure(1, weight=1)
        ttk.Label(master, text="党支部名称：").grid(row=0, column=0, sticky="e", padx=(14, 8), pady=(14, 8))
        entry = ttk.Entry(master, textvariable=self.branch_text, width=46, font=("Microsoft YaHei UI", 10))
        entry.grid(row=0, column=1, sticky="ew", padx=(0, 14), pady=(14, 8))
        ttk.Label(master, text="支委会名称：").grid(row=1, column=0, sticky="ne", padx=(14, 8), pady=8)
        ttk.Label(
            master, textvariable=self.committee_text, wraplength=520, justify="left",
            foreground="#1f5f3f", font=("Microsoft YaHei UI", 10, "bold"),
        ).grid(row=1, column=1, sticky="w", padx=(0, 14), pady=8)
        ttk.Label(
            master,
            text="只需输入党支部名称。未写“党支部”时程序会自动补齐，并按规则生成支委会名称。",
            style="Sub.TLabel", wraplength=560, justify="left",
        ).grid(row=2, column=0, columnspan=2, sticky="w", padx=14, pady=(8, 4))
        self.branch_text.trace_add("write", self._refresh_committee_name)
        return entry

    def _refresh_committee_name(self, *_args) -> None:
        branch = generator.normalize_branch_name(self.branch_text.get())
        self.committee_text.set(generator.full_committee_name(branch) if branch else "请先输入党支部名称")

    def validate(self) -> bool:
        branch = generator.normalize_branch_name(self.branch_text.get())
        if not branch:
            messagebox.showwarning("名称不能为空", "请输入党支部名称。", parent=self)
            return False
        committee = generator.full_committee_name(branch)
        return messagebox.askyesno(
            "请确认名称",
            f"党支部：\n{branch}\n\n支部委员会：\n{committee}\n\n以上名称是否正确？",
            parent=self,
        )

    def apply(self) -> None:
        branch = generator.normalize_branch_name(self.branch_text.get())
        self.result = branch, generator.full_committee_name(branch)


class BranchCatalogDialog(simpledialog.Dialog):
    """管理研究生及其他党支部目录，支持检索、增删改和排序。"""

    def __init__(self, parent: tk.Misc):
        self.items = generator.load_other_branch_catalog()
        self.visible_indices: list[int] = []
        self.search_text = tk.StringVar()
        self.count_text = tk.StringVar()
        self.committee_text = tk.StringVar(value="选中支部后显示对应支部委员会名称")
        self.result: list[str] | None = None
        super().__init__(parent, title="支部检索目录")

    def body(self, master: tk.Misc):
        master.columnconfigure(0, weight=1)
        master.rowconfigure(2, weight=1)
        ttk.Label(
            master,
            text="本科生固定使用数一、数二、数试三个支部，不在此目录中编辑。这里管理研究生及其他支部。",
            wraplength=680,
            justify="left",
            style="Sub.TLabel",
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=14, pady=(14, 8))

        search_frame = ttk.Frame(master)
        search_frame.grid(row=1, column=0, columnspan=2, sticky="ew", padx=14, pady=(0, 8))
        search_frame.columnconfigure(1, weight=1)
        ttk.Label(search_frame, text="检索：").grid(row=0, column=0, sticky="w")
        search_entry = ttk.Entry(search_frame, textvariable=self.search_text, font=("Microsoft YaHei UI", 10))
        search_entry.grid(row=0, column=1, sticky="ew", padx=(6, 10))
        ttk.Label(search_frame, textvariable=self.count_text, style="Sub.TLabel").grid(row=0, column=2, sticky="e")

        list_frame = ttk.Frame(master)
        list_frame.grid(row=2, column=0, sticky="nsew", padx=(14, 6))
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)
        self.listbox = tk.Listbox(
            list_frame,
            width=68,
            height=16,
            activestyle="dotbox",
            exportselection=False,
            font=("Microsoft YaHei UI", 10),
        )
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=scrollbar.set)
        self.listbox.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        buttons = ttk.Frame(master)
        buttons.grid(row=2, column=1, sticky="n", padx=(6, 14))
        for text, command in (
            ("新增", self.add_item),
            ("修改名称", self.edit_item),
            ("删除", self.delete_item),
            ("上移", lambda: self.move_item(-1)),
            ("下移", lambda: self.move_item(1)),
        ):
            ttk.Button(buttons, text=text, command=command, width=12).pack(fill="x", pady=(0, 7))

        ttk.Label(
            master,
            textvariable=self.committee_text,
            wraplength=680,
            justify="left",
            foreground="#1f5f3f",
        ).grid(row=3, column=0, columnspan=2, sticky="w", padx=14, pady=(10, 2))
        ttk.Label(
            master,
            text="目录顺序就是研究生生成材料时的支部选择顺序。删除支委信息表中的支部后，该支部不会自动重新出现。",
            wraplength=680,
            justify="left",
            style="Sub.TLabel",
        ).grid(row=4, column=0, columnspan=2, sticky="w", padx=14, pady=(2, 6))

        self.search_text.trace_add("write", lambda *_args: self.refresh_list())
        self.listbox.bind("<<ListboxSelect>>", lambda _event: self.refresh_committee())
        self.listbox.bind("<Double-Button-1>", lambda _event: self.edit_item())
        self.refresh_list()
        self.geometry("760x520")
        return search_entry

    def buttonbox(self) -> None:
        box = ttk.Frame(self)
        ttk.Button(box, text="保存目录", command=self.ok).pack(side="left", padx=6)
        ttk.Button(box, text="取消", command=self.cancel).pack(side="left", padx=6)
        box.pack(pady=(8, 14))
        self.bind("<Escape>", self.cancel)

    def refresh_list(self, select_item_index: int | None = None) -> None:
        query = self.search_text.get().strip().lower()
        self.visible_indices = [
            index for index, name in enumerate(self.items)
            if not query or query in name.lower() or query in generator.full_committee_name(name).lower()
        ]
        self.listbox.delete(0, tk.END)
        for item_index in self.visible_indices:
            self.listbox.insert(tk.END, self.items[item_index])
        self.count_text.set(f"共 {len(self.items)} 个支部；当前显示 {len(self.visible_indices)} 个")
        if select_item_index is not None and select_item_index in self.visible_indices:
            visible_index = self.visible_indices.index(select_item_index)
            self.listbox.selection_set(visible_index)
            self.listbox.activate(visible_index)
            self.listbox.see(visible_index)
        self.refresh_committee()

    def selected_item_index(self, warn: bool = True) -> int | None:
        selection = self.listbox.curselection()
        if not selection:
            if warn:
                messagebox.showwarning("请先选择", "请先在目录中选中一个党支部。", parent=self)
            return None
        return self.visible_indices[selection[0]]

    def refresh_committee(self) -> None:
        index = self.selected_item_index(warn=False)
        if index is None:
            self.committee_text.set("选中支部后显示对应支部委员会名称")
        else:
            self.committee_text.set("支部委员会：" + generator.full_committee_name(self.items[index]))

    def add_item(self) -> None:
        dialog = BranchDialog(self, title="新增党支部")
        if dialog.result is None:
            return
        branch, _committee = dialog.result
        if generator.is_undergraduate_branch(branch):
            messagebox.showwarning("本科固定支部", "数一、数二、数试为本科固定支部，无需加入此目录。", parent=self)
            return
        if branch in self.items:
            index = self.items.index(branch)
            self.search_text.set("")
            self.refresh_list(index)
            messagebox.showinfo("支部已存在", "该党支部已经在目录中。", parent=self)
            return
        self.items.append(branch)
        self.search_text.set("")
        self.refresh_list(len(self.items) - 1)

    def edit_item(self) -> None:
        index = self.selected_item_index()
        if index is None:
            return
        old_name = self.items[index]
        dialog = BranchDialog(self, initial_name=old_name, title="修改党支部名称")
        if dialog.result is None:
            return
        new_name, _committee = dialog.result
        if generator.is_undergraduate_branch(new_name):
            messagebox.showwarning("本科固定支部", "数一、数二、数试为本科固定支部，不能加入其他支部目录。", parent=self)
            return
        if new_name != old_name and new_name in self.items:
            messagebox.showwarning("名称重复", "修改后的党支部已经在目录中。", parent=self)
            return
        self.items[index] = new_name
        self.search_text.set("")
        self.refresh_list(index)

    def delete_item(self) -> None:
        index = self.selected_item_index()
        if index is None:
            return
        name = self.items[index]
        if not messagebox.askyesno(
            "确认删除",
            f"确定从支部检索目录中删除“{name}”吗？\n\n这不会删除支委信息 Excel 中的历史记录。",
            parent=self,
        ):
            return
        del self.items[index]
        self.search_text.set("")
        self.refresh_list(min(index, len(self.items) - 1) if self.items else None)

    def move_item(self, direction: int) -> None:
        index = self.selected_item_index()
        if index is None:
            return
        target = index + direction
        if target < 0 or target >= len(self.items):
            return
        self.items[index], self.items[target] = self.items[target], self.items[index]
        self.search_text.set("")
        self.refresh_list(target)

    def apply(self) -> None:
        self.result = generator.save_other_branch_catalog(self.items)


class CommitteeTermDialog(simpledialog.Dialog):
    """在一个表单中一次录入一届支委的全部信息。"""

    def __init__(self, parent: tk.Misc, start_date: date):
        self.start_date = start_date
        self.result: dict[str, object] | None = None
        self._parsed_end: date | None = None
        super().__init__(parent, title="支委任期信息")

    def body(self, master: tk.Misc):
        master.columnconfigure(1, weight=1)
        header = ttk.Frame(master, padding=(12, 10))
        header.grid(row=0, column=0, columnspan=2, sticky="ew")
        ttk.Label(header, text="本届任期起始日期", style="Sub.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text=generator.date_cn(self.start_date),
            font=("Microsoft YaHei UI", 16, "bold"),
            foreground="#1f5f3f",
        ).pack(anchor="w", pady=(2, 0))

        ttk.Separator(master).grid(row=1, column=0, columnspan=2, sticky="ew", padx=12, pady=(0, 10))

        self.secretary = tk.StringVar()
        self.organization = tk.StringVar()
        self.publicity = tk.StringVar()
        self.other = tk.StringVar()
        self.end_text = tk.StringVar(value="至今")
        fields = (
            ("支部书记：", self.secretary),
            ("组织委员：", self.organization),
            ("宣传委员：", self.publicity),
            ("其他委员：", self.other),
            ("任期截止：", self.end_text),
        )
        self.entries: list[ttk.Entry] = []
        for row, (label, variable) in enumerate(fields, start=2):
            ttk.Label(master, text=label).grid(row=row, column=0, sticky="e", padx=(14, 8), pady=6)
            entry = ttk.Entry(master, textvariable=variable, width=42, font=("Microsoft YaHei UI", 10))
            entry.grid(row=row, column=1, sticky="ew", padx=(0, 14), pady=6)
            self.entries.append(entry)

        ttk.Label(
            master,
            text="其他委员可留空；多人用顿号或逗号分隔。截止日期填 YYYY-MM-DD，仍在任则填“至今”。",
            style="Sub.TLabel",
            wraplength=560,
            justify="left",
        ).grid(row=7, column=0, columnspan=2, sticky="w", padx=14, pady=(8, 4))
        return self.entries[0]

    def buttonbox(self) -> None:
        box = ttk.Frame(self)
        ttk.Button(box, text="确认本届信息", command=self.ok).pack(side="left", padx=6)
        ttk.Button(box, text="取消", command=self.cancel).pack(side="left", padx=6)
        box.pack(pady=(8, 14))
        self.bind("<Return>", self.ok)
        self.bind("<Escape>", self.cancel)

    def validate(self) -> bool:
        required = (
            ("支部书记", self.secretary.get().strip()),
            ("组织委员", self.organization.get().strip()),
            ("宣传委员", self.publicity.get().strip()),
        )
        missing = [label for label, value in required if not value]
        if missing:
            messagebox.showwarning("信息未完整", "请填写：" + "、".join(missing), parent=self)
            return False

        end_text = self.end_text.get().strip()
        if end_text == "至今":
            self._parsed_end = None
            return True
        parsed = generator.parse_date(end_text)
        if parsed is None:
            messagebox.showwarning("日期格式不正确", "任期截止请填 YYYY-MM-DD，或填“至今”。", parent=self)
            return False
        if parsed < self.start_date:
            messagebox.showwarning(
                "日期范围不正确",
                f"任期截止日期不能早于{generator.date_cn(self.start_date)}。",
                parent=self,
            )
            return False
        self._parsed_end = parsed
        return True

    def apply(self) -> None:
        self.result = {
            "开始": self.start_date,
            "截止": self._parsed_end,
            "书记": self.secretary.get().strip(),
            "组织委员": self.organization.get().strip(),
            "宣传委员": self.publicity.get().strip(),
            "其他委员": self.other.get().strip(),
        }


class TextLogWriter:
    def __init__(self, app: "PartyMaterialApp"):
        self.app = app

    def write(self, value: str) -> int:
        if value:
            self.app.append_log(value)
        return len(value)

    def flush(self) -> None:
        self.app.root.update_idletasks()


class PartyMaterialApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("900x700")
        self.root.minsize(760, 590)
        self.selected_import: Path | None = None
        self.material_type = tk.StringVar(value="积极分子材料")
        self.file_text = tk.StringVar(value="尚未选择数据文件")
        self.status_text = tk.StringVar(value="就绪")
        self._configure_style()
        self._build_ui()
        self._refresh_existing_files()

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        style.configure("TLabel", font=("Microsoft YaHei UI", 10))
        style.configure("TButton", font=("Microsoft YaHei UI", 10), padding=(12, 7))
        style.configure("TRadiobutton", font=("Microsoft YaHei UI", 10))
        style.configure("Header.TLabel", font=("Microsoft YaHei UI", 20, "bold"))
        style.configure("Sub.TLabel", font=("Microsoft YaHei UI", 10), foreground="#505050")
        style.configure("Status.TLabel", font=("Microsoft YaHei UI", 9), foreground="#1f5f3f")

    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, padding=20)
        outer.pack(fill="both", expand=True)

        ttk.Label(outer, text=APP_TITLE, style="Header.TLabel").pack(anchor="w")
        ttk.Label(
            outer,
            text="选择数据表，再按向导完成学院、支部、批次和支委信息，程序会自动生成并归档。",
            style="Sub.TLabel",
        ).pack(anchor="w", pady=(2, 16))

        settings = ttk.LabelFrame(outer, text=" 1. 生成设置 ", padding=14)
        settings.pack(fill="x")
        ttk.Label(settings, text="生成阶段：").grid(row=0, column=0, sticky="nw", pady=4)
        stage_options = (
            ("积极分子材料（2—6）", "积极分子材料"),
            ("发展对象与预审材料（10—16）", "发展对象与预审材料"),
            ("预备党员材料（18—19）", "预备党员材料"),
            ("转正材料（24—27）", "转正材料"),
        )
        for index, (label, value) in enumerate(stage_options):
            ttk.Radiobutton(
                settings, text=label, value=value, variable=self.material_type
            ).grid(
                row=index // 2,
                column=1 + index % 2,
                sticky="w",
                padx=(6, 18),
                pady=4,
            )

        ttk.Label(settings, text="数据文件：").grid(row=2, column=0, sticky="nw", pady=(10, 4))
        ttk.Label(settings, textvariable=self.file_text, wraplength=580, justify="left").grid(
            row=2, column=1, columnspan=2, sticky="w", padx=(6, 8), pady=(10, 4)
        )
        ttk.Button(settings, text="选择 Excel / CSV…", command=self.select_import_file).grid(
            row=2, column=3, sticky="e", pady=(8, 4)
        )
        self.web_import_button = ttk.Button(settings, text="从金山文档导入…", command=self.import_from_kdocs)
        self.web_import_button.grid(row=3, column=1, sticky="w", padx=(6, 8), pady=(6, 2))
        ttk.Label(settings, text="打开网页导出完整 Excel，校验后自动选作本次数据。", style="Sub.TLabel").grid(
            row=3, column=2, columnspan=2, sticky="w", pady=(6, 2)
        )
        settings.columnconfigure(2, weight=1)

        actions = ttk.Frame(outer)
        actions.pack(fill="x", pady=14)
        self.run_button = ttk.Button(actions, text="开始生成材料", command=self.run_generation)
        self.run_button.pack(side="left")
        ttk.Button(actions, text="打开生成结果", command=self.open_output).pack(side="left", padx=8)
        ttk.Button(actions, text="打开模板目录", command=self.open_template_dir).pack(side="left")
        ttk.Button(actions, text="学院与支部目录", command=self.open_branch_catalog).pack(side="left", padx=8)
        ttk.Label(actions, textvariable=self.status_text, style="Status.TLabel").pack(side="right")

        pdf_actions = ttk.Frame(outer)
        pdf_actions.pack(fill="x", pady=(0, 12))
        self.pdf_button = ttk.Button(pdf_actions, text="合并个人材料 PDF…", command=self.merge_person_pdf)
        self.pdf_button.pack(side="left")
        ttk.Label(pdf_actions, text="选择某批次下的个人文件夹，按材料编号合并。", style="Sub.TLabel").pack(side="left", padx=10)

        log_frame = ttk.LabelFrame(outer, text=" 2. 运行记录与提醒 ", padding=8)
        log_frame.pack(fill="both", expand=True)
        self.log = tk.Text(
            log_frame,
            wrap="word",
            font=("Microsoft YaHei UI", 10),
            background="#fbfbfb",
            relief="flat",
            padx=10,
            pady=10,
            state="disabled",
        )
        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=scrollbar.set)
        self.log.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        ttk.Label(
            outer,
            text=f"模板目录：{generator.TEMPLATE_DIR}",
            style="Sub.TLabel",
        ).pack(anchor="w", pady=(10, 0))
        self.append_log(
            "使用方法：\n"
            "1. 点击“从金山文档导入”打开网页并接收导出的完整 Excel；也可直接选择本地 Excel/CSV。\n"
            "2. 在窗口中先选“积极分子、发展对象与预审、预备党员、转正”四个阶段之一。\n"
            "3. 点击“学院与支部目录”可增加学院，并在学院下维护本科/研究生支部及Excel简称。\n"
            "4. 点击“开始生成材料”后选择“本科生”或“研究生”，随后选择学院和党支部。\n"
            "5. 从“党支部成员信息收集表”读取批次，兼容带支部简称的旧表名。积极分子阶段用“积极分子批次”，后三阶段用“发展对象批次”。\n"
            "6. 批次时间从“积极分子时间流程梳理”和“党员发展时间流程梳理/整理”工作表读取。\n"
            "7. 人员表和支委表中的支部可以写正式全称或目录中登记的简称；生成材料只写正式全称。\n\n"
        )

    def append_log(self, value: str) -> None:
        self.log.configure(state="normal")
        self.log.insert(tk.END, value)
        self.log.see(tk.END)
        self.log.configure(state="disabled")
        self.root.update_idletasks()

    def _refresh_existing_files(self) -> None:
        generator.IMPORT_DIR.mkdir(exist_ok=True)
        files = sorted(
            path for path in generator.IMPORT_DIR.iterdir()
            if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES
            and generator.is_member_data_file(path)
        )
        if len(files) == 1:
            self.selected_import = files[0]
            self.file_text.set(str(files[0]))
        elif files:
            self.file_text.set(f"数据导入目录中已有 {len(files)} 个文件，运行时可再选择。")

    def select_import_file(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="选择党员信息表",
            filetypes=[("Excel / CSV", "*.xlsx *.xls *.csv"), ("Excel", "*.xlsx *.xls"), ("CSV", "*.csv")],
        )
        if not selected:
            return
        source = Path(selected)
        generator.IMPORT_DIR.mkdir(exist_ok=True)
        destination = generator.IMPORT_DIR / source.name
        try:
            if source.resolve() != destination.resolve():
                shutil.copy2(source, destination)
        except OSError as exc:
            messagebox.showerror("导入失败", f"无法复制数据文件：\n{exc}", parent=self.root)
            return
        self.selected_import = destination
        self.file_text.set(str(destination))
        self.append_log(f"已选择数据文件：{destination}\n")

    def choose(self, options: list[str], title: str) -> str:
        if options == generator.MATERIAL_STAGES:
            result = self.material_type.get()
        elif self.selected_import and "导出文件" in title:
            matching = [option for option in options if Path(option).name == self.selected_import.name]
            result = matching[0] if matching else None
            if result is None:
                dialog = ChoiceDialog(self.root, title, options)
                result = dialog.result
        else:
            dialog = ChoiceDialog(self.root, title, options)
            result = dialog.result
        if result is None:
            raise UserCancelled
        self.append_log(f"{title.strip()} {result}\n")
        return result

    def import_from_kdocs(self) -> None:
        dialog = KdocsImportDialog(self.root, generator.IMPORT_DIR)
        self.root.wait_window(dialog)
        if dialog.result is None:
            return
        self.selected_import = dialog.result
        self.file_text.set(str(dialog.result))
        self.status_text.set("网页数据已导入")
        self.append_log(f"已从金山文档导入完整工作簿并选作本次数据：{dialog.result}\n")
        if dialog.workbook_info:
            self.append_log(dialog.workbook_info.summary() + "\n")

    def ask_text(self, prompt: str = "") -> str:
        value = simpledialog.askstring(
            "请填写",
            prompt.strip() or "请输入：",
            parent=self.root,
        )
        if value is None:
            raise UserCancelled
        self.append_log(f"{prompt.strip()} {value or '（空）'}\n")
        return value

    def ask_committee_roster(self, first_material_date: date) -> list[dict[str, object]]:
        """通过独立表单窗口录入每届支委，不再逐项弹出输入框。"""
        roster: list[dict[str, object]] = []
        start = first_material_date
        while True:
            dialog = CommitteeTermDialog(self.root, start)
            committee = dialog.result
            if committee is None:
                raise UserCancelled
            roster.append(committee)
            end = committee["截止"]
            end_display = generator.date_cn(end) if isinstance(end, date) else "至今"
            self.append_log(
                "支委任期："
                f"{generator.date_cn(start)}至{end_display}；"
                f"书记 {committee['书记']}；"
                f"组织委员 {committee['组织委员']}；"
                f"宣传委员 {committee['宣传委员']}；"
                f"其他委员 {committee['其他委员'] or '无'}\n"
            )
            if not isinstance(end, date):
                return roster
            start = end + timedelta(days=1)

    def open_branch_catalog(self) -> None:
        dialog = CollegeBranchCatalogDialog(self.root, generator)
        if dialog.result is None:
            return
        branch_count = sum(len(college.get("支部", [])) for college in dialog.result)
        self.append_log(f"已保存学院与支部目录，共 {len(dialog.result)} 个学院、{branch_count} 个支部。\n")
        messagebox.showinfo(
            "保存成功",
            f"学院与支部目录已保存。\n\n学院：{len(dialog.result)} 个\n党支部：{branch_count} 个",
            parent=self.root,
        )

    def run_generation(self) -> None:
        existing = [
            path for path in generator.IMPORT_DIR.glob("*")
            if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES
            and generator.is_member_data_file(path)
        ]
        if not existing:
            messagebox.showinfo("请选择数据文件", "请先选择 Excel 或 CSV 数据文件。", parent=self.root)
            self.select_import_file()
            existing = [
                path for path in generator.IMPORT_DIR.glob("*")
                if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES
                and generator.is_member_data_file(path)
            ]
            if not existing:
                return

        self.run_button.configure(state="disabled")
        self.pdf_button.configure(state="disabled")
        self.web_import_button.configure(state="disabled")
        self.status_text.set("正在生成…")
        self.append_log("\n" + "=" * 58 + "\n开始新的生成任务\n")
        original_choose = generator.choose
        original_ask_committee_roster = generator.ask_committee_roster
        original_input = builtins.input
        writer = TextLogWriter(self)
        try:
            generator.choose = self.choose
            generator.ask_committee_roster = self.ask_committee_roster
            builtins.input = self.ask_text
            with redirect_stdout(writer), redirect_stderr(writer):
                check_docx_resources()
                generator.main()
            self.status_text.set("生成完成")
            messagebox.showinfo(
                "生成完成",
                "材料生成流程已结束。\n\n请查看“运行记录与提醒”以及“_生成结果”文件夹。",
                parent=self.root,
            )
        except (UserCancelled, KeyboardInterrupt):
            self.status_text.set("已取消")
            self.append_log("\n用户已取消本次生成。\n")
        except Exception as exc:
            self.status_text.set("生成失败")
            self.append_log("\n生成失败：\n" + traceback.format_exc() + "\n")
            messagebox.showerror("生成失败", f"程序运行时出错：\n{exc}\n\n详细信息已写入运行记录。", parent=self.root)
        finally:
            generator.choose = original_choose
            generator.ask_committee_roster = original_ask_committee_roster
            builtins.input = original_input
            self.run_button.configure(state="normal")
            self.pdf_button.configure(state="normal")
            self.web_import_button.configure(state="normal")

    def merge_person_pdf(self) -> None:
        selected = filedialog.askdirectory(parent=self.root, title="选择某批次下的个人文件夹（如：薛博飞）",
                                           initialdir=str(generator.OUTPUT_DIR))
        if not selected:
            return
        dialog = PersonalPdfDialog(self.root, Path(selected))
        self.root.wait_window(dialog)
        if dialog.result:
            self.append_log(f"\nPDF 合并完成：{dialog.result.file_count}份材料，{dialog.result.page_count}页。\n{dialog.result.output}\n")

    def open_output(self) -> None:
        open_in_file_manager(generator.OUTPUT_DIR)

    def open_template_dir(self) -> None:
        open_in_file_manager(generator.TEMPLATE_DIR)


def check_class_history() -> dict[str, object]:
    """冻结应用也实际验证重复表头配对、截止日和无历史数据兼容性。"""
    headers = generator.normalize_history_headers(
        ['班级', '原班级1', '截止时间', '原班级2', '截止时间'])
    row = dict(zip(headers, ['现班', '原一班', '2024-02', '原二班', '2025-06-30']))
    cases = [
        (date(2024, 2, 28), '原一班'),
        (date(2024, 2, 29), '原一班'),
        (date(2024, 3, 1), '原二班'),
        (date(2025, 6, 30), '原二班'),
        (date(2025, 7, 1), '现班'),
    ]
    for when, expected in cases:
        actual, issues = generator.resolve_class(row, when, row['班级'], generator.parse_date)
        if actual != expected or issues:
            raise RuntimeError(f'历史班级边界自检未通过：{when}')
    actual, issues = generator.resolve_class({'班级': '现班'}, None, '现班', generator.parse_date)
    if actual != '现班' or issues:
        raise RuntimeError('无历史班级数据兼容性自检未通过。')
    invalid = dict(row, 原班级2截止时间='2023-01-01')
    actual, issues = generator.resolve_class(invalid, date(2025, 7, 1), '现班', generator.parse_date)
    if actual or not issues:
        raise RuntimeError('历史班级异常数据提示自检未通过。')
    return {'ok': True, 'cases': len(cases) + 2, 'cutoff_inclusive': True}


def check_contact_history() -> dict[str, object]:
    row = {'培养联系人1-1': '前任甲', '培养联系人1-2': '前任乙', '培养联系人1毕业时间': '2024-10',
           '培养联系人2-1': '接任甲', '培养联系人2-2': '接任乙'}
    for when, expected in ((date(2024, 10, 31), ('前任甲', '前任乙')),
                           (date(2024, 11, 1), ('接任甲', '接任乙'))):
        actual, issues = generator.resolve_contacts(row, when, generator.parse_date)
        if actual != expected or issues:
            raise RuntimeError('培养联系人更换边界自检未通过。')
    invalid = dict(row, 培养联系人1毕业时间='')
    actual, issues = generator.resolve_contacts(invalid, date(2024, 11, 1), generator.parse_date)
    if any(actual) or not issues:
        raise RuntimeError('培养联系人缺失毕业时间提示自检未通过。')
    shown, issues = generator.profile_contacts(row)
    if shown != [(1, '前任甲（2024）', '前任乙（2024）'), (2, '接任甲', '接任乙')] or issues:
        raise RuntimeError('培养联系人汇总显示自检未通过。')
    transitions, issues = generator.contact_transitions(row)
    if len(transitions) != 1 or transitions[0]['signature'] != date(2024, 11, 5) or issues:
        raise RuntimeError('培养联系人变更说明落款自检未通过。')
    # Excel 日期型毕业时间与旧补充表姓名同时存在时，按材料日期取新届次。
    regression = dict(row, 培养联系人1毕业时间=datetime(2026, 6, 30),
                      培养联系人1='前任甲', 培养联系人2='前任乙')
    actual, issues = generator.resolve_contacts(regression, date(2026, 10, 30), generator.parse_date)
    if actual != ('接任甲', '接任乙') or issues:
        raise RuntimeError('Excel日期型联系人毕业时间自检未通过。')
    return {'ok': True, 'cases': 6, 'cutoff_inclusive': True, 'change_explanations': True}


def check_profile_identity() -> dict[str, object]:
    for status in ('积极分子', '发展对象', '预备党员', '正式党员', ''):
        values, active, _issues = generator.profile_details({
            '发展阶段': status, '入党申请时间': '2024-09',
            '转预备会议时间': '2025-10-07', '转正时间': '',
            '转正公示时间': '2026-10-01', '转正请示时间': None,
        })
        if active != (status == '积极分子'):
            raise RuntimeError('流程表实际身份判断自检未通过。')
        if (values['入党申请时间'] != '2024.09' or values['转正时间']
                or values['转正请示时间'] or values['入党介绍人1']):
            raise RuntimeError('流程表原表空缺留白自检未通过。')
    return {'ok': True, 'cases': 5, 'uses_person_identity': True, 'missing_values_blank': True}


def check_formal_batch() -> dict[str, object]:
    """使用虚构模板验证冻结应用中超过旧人数上限的转正材料。"""
    import tempfile
    from docx import Document

    original_meeting = generator.FORMAL_MEETING_TEMPLATE
    original_notice = generator.FORMAL_NOTICE_TEMPLATE
    with tempfile.TemporaryDirectory(prefix='formal_batch_self_test_') as temporary:
        folder = Path(temporary)
        try:
            meeting = Document()
            for _ in range(39):
                meeting.add_paragraph('')
            for index in range(1, 7):
                meeting.paragraphs[9 + index].text = f'xxx{index}（xxx班）：个人汇报。'
                meeting.paragraphs[16 + index].text = f'xxx{index}的入党介绍人xxx：介绍情况。'
            meeting.add_table(rows=8, cols=4)
            meeting.add_table(rows=2, cols=5)
            generator.FORMAL_MEETING_TEMPLATE = folder / 'meeting-template.docx'
            meeting.save(generator.FORMAL_MEETING_TEMPLATE)
            notice = Document()
            for _ in range(18):
                notice.add_paragraph('')
            notice.paragraphs[11].text = '电 话：模板电话'
            notice.paragraphs[12].text = '邮 箱：模板邮箱'
            generator.FORMAL_NOTICE_TEMPLATE = folder / 'notice-template.docx'
            notice.save(generator.FORMAL_NOTICE_TEMPLATE)
            rows = [{'姓名': f'测试成员{index:02}', '班级': '测试2401',
                     '入党介绍人1': '测试介绍人', '转正会议时间': '2026-12-01',
                     '群众意见表时间': '2026-11-20', '转正时间': '2026-11-30',
                     '转正公示时间': '2026-12-02'} for index in range(1, 12)]
            generator.build_formal_meeting(rows, {'书记': '测试书记', '组织委员': '测试委员'},
                                           '测试支部委员会', folder / 'meeting.docx')
            generator.build_formal_notice(rows, '测试支部委员会', folder / 'notice.docx')
            result_meeting = Document(folder / 'meeting.docx')
            result_notice = Document(folder / 'notice.docx')
            reports = [p.text for p in result_meeting.paragraphs if '个人汇报。' in p.text]
            introductions = [p.text for p in result_meeting.paragraphs if '介绍情况。' in p.text]
            summaries = [p.text for p in result_notice.paragraphs if '出生，' in p.text]
            expected = [row['姓名'] for row in rows]
            votes = [r.cells[0].text for r in result_meeting.tables[0].rows[2:]]
            annex = [c.text for r in result_meeting.tables[1].rows for c in r.cells if c.text]
            meeting_text = '\n'.join(p.text for p in result_meeting.paragraphs)
            if (len(reports) != 11 or len(introductions) != 11 or len(summaries) != 11
                    or votes != expected or len(annex) != 11
                    or any(name not in report or name not in intro or name not in summary
                           for name, report, intro, summary in zip(expected, reports, introductions, summaries))
                    or '模板电话' not in '\n'.join(p.text for p in result_notice.paragraphs)
                    or '模板邮箱' not in '\n'.join(p.text for p in result_notice.paragraphs)
                    or '支委会于2026年11月20日召开党内外群众意见座谈会' not in meeting_text
                    or '支委会于2026年11月30日' in meeting_text):
                raise RuntimeError('转正会议记录/公示按实际人数扩展自检未通过。')
        finally:
            generator.FORMAL_MEETING_TEMPLATE = original_meeting
            generator.FORMAL_NOTICE_TEMPLATE = original_notice
    return {'ok': True, 'people': 11, 'dynamic_meeting_and_notice': True,
            'uses_opinion_date_for_consultation': True}


def check_formal_opinion_date() -> dict[str, object]:
    """以虚构材料验证群众意见日期及跨任期支委选择，不读取真实人员信息。"""
    import tempfile
    from datetime import date
    from docx import Document

    original = generator.FORMAL_OPINION_TEMPLATE
    with tempfile.TemporaryDirectory(prefix='formal_opinion_date_self_test_') as temporary:
        folder = Path(temporary)
        try:
            template = Document()
            template.add_paragraph('群众意见表')
            template.add_table(rows=6, cols=5)
            generator.FORMAL_OPINION_TEMPLATE = folder / 'opinion-template.docx'
            template.save(generator.FORMAL_OPINION_TEMPLATE)
            roster = [
                {'开始': date(2026, 1, 1), '截止': date(2026, 11, 25),
                 '书记': '前任书记', '组织委员': '前任组织', '宣传委员': '前任宣传', '其他委员': ''},
                {'开始': date(2026, 11, 26), '截止': None,
                 '书记': '现任书记', '组织委员': '现任组织', '宣传委员': '现任宣传', '其他委员': ''},
            ]
            row = {'姓名': '测试成员', '群众意见表时间': '2026-11-20', '转正时间': '2026-12-01'}
            committee = generator.committee_at(roster, generator.parse_date(
                generator.column_value(row, '群众意见表时间')))
            output = folder / 'opinion.docx'
            issues = generator.build_formal_opinion(row, committee, output)
            table = Document(output).tables[0]
            if (issues or table.rows[0].cells[1].text != '2026年11月20日'
                    or table.rows[1].cells[4].text != '前任组织'
                    or table.rows[2].cells[2].text != '前任书记、前任组织'):
                raise RuntimeError('群众意见日期或当届支委自检未通过。')
            row['群众意见表时间'] = ''
            missing = generator.build_formal_opinion(row, roster[0], output)
            if (Document(output).tables[0].rows[0].cells[1].text != generator.MISSING
                    or not any('群众意见表时间' in item for item in missing)):
                raise RuntimeError('群众意见日期缺失时不得回退为转正时间。')
        finally:
            generator.FORMAL_OPINION_TEMPLATE = original
    return {'ok': True, 'uses_opinion_date': True, 'committee_at_opinion_date': True,
            'no_formal_date_fallback': True}


def check_formal_request_list() -> dict[str, object]:
    """验证新增的 27-2 名单，冻结程序也不依赖真实党员数据。"""
    import tempfile
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment

    original = generator.FORMAL_REQUEST_LIST_TEMPLATE
    with tempfile.TemporaryDirectory(prefix='formal_request_list_self_test_') as temporary:
        folder = Path(temporary)
        try:
            template = Workbook()
            sheet = template.active
            sheet.merge_cells('A1:M1')
            sheet['A1'] = '拟转正党员名单'
            sheet.append(['序号', '姓名', '性别', '出生日期', '班级', '民族', '籍贯',
                          '确定为积极分子时间', '入党时间', '转正时间', '所在支部',
                          '是否按期转正', '书院审查意见'])
            sheet.row_dimensions[3].height = 49.9
            for cell in sheet[3]:
                cell.font = Font(name='仿宋', size=12)
                cell.alignment = Alignment(wrap_text=True)
            generator.FORMAL_REQUEST_LIST_TEMPLATE = folder / 'request-template.xlsx'
            template.save(generator.FORMAL_REQUEST_LIST_TEMPLATE)
            template.close()
            rows = [{'姓名': f'测试成员{index:02}', '班级': '测试2401', '性别': '男',
                     '出生日期': '2004-01-02', '民族': '汉族', '籍贯': '陕西西安',
                     '积极分子会议时间': '2024-10-01', '转预备会议时间': '2025-12-01',
                     '转正时间': '2026-12-01', '转正请示时间': '2026-12-02'}
                    for index in range(1, 12)]
            output = folder / 'request.xlsx'
            issues = generator.fill_formal_request_list(rows, '测试学院测试党支部', output)
            result = load_workbook(output)
            try:
                actual = result.worksheets[0]
                if (actual.max_row != 13
                        or [actual.cell(index + 3, 2).value for index in range(11)]
                        != [row['姓名'] for row in rows]
                        or any(actual.cell(index, 11).value != '测试学院测试党支部'
                               for index in range(3, 14))
                        or any(actual.cell(index, col).value is not None
                               for index in range(3, 14) for col in (12, 13))
                        or actual['B13'].font.name != '仿宋'
                        or actual.row_dimensions[13].height != 49.9
                        or not any('是否按期转正' in issue for issue in issues)):
                    raise RuntimeError('新增转正请示名单内容、留白或扩展样式自检未通过。')
            finally:
                result.close()
        finally:
            generator.FORMAL_REQUEST_LIST_TEMPLATE = original
    if generator.FORMAL_REQUEST_LIST_TEMPLATE == generator.FORMAL_TABLE_TEMPLATE:
        raise RuntimeError('两张 27-2 表模板路径不能相同。')
    return {'ok': True, 'people': 11, 'missing_values_blank': True,
            'separate_from_information_table': True}


def write_self_test_report(destination: Path) -> bool:
    import docx
    import openpyxl
    import pypdf
    if sys.platform == "win32":
        import pythoncom
        import win32com.client

    try:
        word_resources = check_docx_resources()
    except Exception as exc:
        word_resources = {"ok": False, "error": str(exc)}

    try:
        class_history = check_class_history()
    except Exception as exc:
        class_history = {"ok": False, "error": str(exc)}

    try:
        contact_history = check_contact_history()
    except Exception as exc:
        contact_history = {"ok": False, "error": str(exc)}

    try:
        profile_identity = check_profile_identity()
    except Exception as exc:
        profile_identity = {"ok": False, "error": str(exc)}

    try:
        from datetime import date
        from working_days import notice_end
        from development_notice import precise_date
        notice_ok = (notice_end(date(2026, 11, 20)) == date(2026, 11, 26)
                     and notice_end(date(2026, 9, 30)) == date(2026, 10, 12)
                     and precise_date("2026年11月") is None)
        development_notice = {"ok": notice_ok, "working_days": 5, "inclusive_start": True}
    except Exception as exc:
        development_notice = {"ok": False, "error": str(exc)}

    try:
        from docx import Document
        from development_notice import shared_text
        document = Document()
        document.add_paragraph("数学学院励志书院xxx支部：")
        branch = "数学学院励志书院师生联合第二党支部"
        generator.set_branch_addressee(document, branch)
        warnings = []
        aliases = ("公示联系电话", "支部书记联系电话")
        missing = shared_text([{"联系电话": "个人电话"}], aliases, "公示联系电话", warnings)
        conflicting = shared_text([{"公示联系电话": "甲"}, {"公示联系电话": "乙"}], aliases, "公示联系电话", warnings)
        explicit = shared_text([{"支部书记联系电话": "公示电话"}], aliases, "公示联系电话", warnings)
        text_fixes = {
            "ok": (document.paragraphs[0].text == branch + "："
                   and missing == "" and conflicting == "" and explicit == "公示电话"
                   and len(warnings) == 2 and all("保留模板联系方式" in item for item in warnings)),
            "full_branch_addressee": True,
            "preserves_template_contacts": True,
        }
    except Exception as exc:
        text_fixes = {"ok": False, "error": str(exc)}

    try:
        from kdocs_import import validate_kdocs_url, find_main_sheet
        sample_url = "https://www.kdocs.cn/"
        kdocs_import = {
            "ok": validate_kdocs_url(sample_url) == sample_url,
            "main_sheet_name": (
                find_main_sheet(("其他工作表", "党支部成员信息收集表"))
                == "党支部成员信息收集表"
                and find_main_sheet(("其他工作表", "数二党支部成员信息收集表"))
                == "数二党支部成员信息收集表"
                and find_main_sheet(("数二党支部成员信息收集表", "党支部成员信息收集表"))
                == "党支部成员信息收集表"
                and find_main_sheet(("人员主表", "其他工作表")) == "人员主表"
            ),
            "mode": "browser_assisted_export", "preserves_all_sheets": True,
            "stores_browser_credentials": False,
        }
        kdocs_import["ok"] = kdocs_import["ok"] and kdocs_import["main_sheet_name"]
    except Exception as exc:
        kdocs_import = {"ok": False, "error": str(exc)}

    try:
        from docx import Document
        reference_doc = Document()
        reference_p = reference_doc.add_paragraph()
        reference_p.add_run("《将xxx同志进行入党")
        reference_p.add_run("积极分子备案的报告》已收悉。")
        generator.set_active_reply_report_reference(reference_p, {"姓名": "测试成员"})
        expected_title = generator.active_filing_report_title({"姓名": "测试成员"})
        active_reply_title = {"ok": reference_p.text == f"《{expected_title}》已收悉。",
                              "matches_filing_report": True}
    except Exception as exc:
        active_reply_title = {"ok": False, "error": str(exc)}

    try:
        formal_batch = check_formal_batch()
    except Exception as exc:
        formal_batch = {"ok": False, "error": str(exc)}

    try:
        formal_request_list = check_formal_request_list()
    except Exception as exc:
        formal_request_list = {"ok": False, "error": str(exc)}

    try:
        formal_opinion_date = check_formal_opinion_date()
    except Exception as exc:
        formal_opinion_date = {"ok": False, "error": str(exc)}

    report = {
        "ok": bool(word_resources["ok"] and class_history["ok"] and contact_history["ok"] and profile_identity["ok"] and development_notice["ok"] and kdocs_import["ok"] and text_fixes["ok"] and active_reply_title["ok"] and formal_batch["ok"] and formal_request_list["ok"] and formal_opinion_date["ok"]),
        "gui_version": 27,
        "formal_opinion_date": formal_opinion_date,
        "formal_request_list": formal_request_list,
        "formal_batch": formal_batch,
        "active_reply_title": active_reply_title,
        "text_fixes": text_fixes,
        "kdocs_import": kdocs_import,
        "development_notice": development_notice,
        "word_resources": word_resources,
        "class_history": class_history,
        "contact_history": contact_history,
        "profile_identity": profile_identity,
        "personal_profile_form": True,
        "personal_pdf_merge": True,
        "frozen": bool(getattr(sys, "frozen", False)),
        "application_root": str(generator.ROOT),
        "core_module": str(Path(generator.__file__).resolve()),
        "import_dir": str(generator.IMPORT_DIR),
        "output_dir": str(generator.OUTPUT_DIR),
        "template_dir": str(generator.TEMPLATE_DIR),
        "config_dir": str(generator.CONFIG_DIR),
        "college_settings": str(generator.COLLEGE_SETTINGS_FILE),
        "college_count": len(generator.load_college_catalog()),
        "runtime": {
            "python": sys.version.split()[0],
            "python_docx": docx.__version__,
            "openpyxl": openpyxl.__version__,
            "pypdf": pypdf.__version__,
        },
        "templates": {
            "talk": generator.TALK_TEMPLATE.exists(),
            "development_meeting": generator.DEV_MEETING_TEMPLATE.exists(),
            "development_notice": generator.DEV_NOTICE_TEMPLATE.exists(),
            "formal_opinion": generator.FORMAL_OPINION_TEMPLATE.exists(),
            "formal_meeting": generator.FORMAL_MEETING_TEMPLATE.exists(),
            "formal_notice": generator.FORMAL_NOTICE_TEMPLATE.exists(),
            "formal_table": generator.FORMAL_TABLE_TEMPLATE.exists(),
            "formal_request_list": generator.FORMAL_REQUEST_LIST_TEMPLATE.exists(),
            "personal_profile": generator.find_template_by_name('数学学院党员个人信息与党员发展流程表.docx') is not None,
        },
    }
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return bool(report["ok"])


def main() -> None:
    if "--merge-person-pdf" in sys.argv:
        # Maintenance/automation entry; the normal user uses the GUI button.
        from personal_pdf import list_materials, merge_materials, default_output_path
        index = sys.argv.index("--merge-person-pdf")
        folder = Path(sys.argv[index + 1])
        output = Path(sys.argv[index + 2]) if len(sys.argv) > index + 2 else default_output_path(folder)
        report = output.with_suffix(".合并记录.json")
        try:
            result = merge_materials(list_materials(folder), output)
            data = {"ok": True, "file_count": result.file_count, "page_count": result.page_count,
                    "entries": result.entries, "output": str(result.output)}
        except Exception as exc:
            data = {"ok": False, "error": str(exc)}
        report.parent.mkdir(parents=True, exist_ok=True)
        report.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        return
    if "--self-test" in sys.argv:
        index = sys.argv.index("--self-test")
        destination = Path(sys.argv[index + 1]) if index + 1 < len(sys.argv) else generator.ROOT / "EXE自检.json"
        raise SystemExit(0 if write_self_test_report(destination) else 1)
    root = tk.Tk()
    PartyMaterialApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

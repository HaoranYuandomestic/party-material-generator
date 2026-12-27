from __future__ import annotations

from copy import deepcopy
import tkinter as tk
from tkinter import messagebox, simpledialog, ttk
from typing import Any


class CollegeDialog(simpledialog.Dialog):
    def __init__(self, parent: tk.Misc, generator, initial: dict[str, Any] | None = None,
                 title: str = "新增学院"):
        self.generator = generator
        self.initial = deepcopy(initial or {})
        self.college_name = tk.StringVar(value=self.initial.get("学院名称", ""))
        self.material_name = tk.StringVar(value=self.initial.get("材料学院名称", ""))
        self.academy_name = tk.StringVar(value=self.initial.get("默认书院", ""))
        self.result: dict[str, Any] | None = None
        super().__init__(parent, title=title)

    def body(self, master: tk.Misc):
        master.columnconfigure(1, weight=1)
        fields = (
            ("学院名称：", self.college_name, "用于支部正式名称，例如“物理学院”"),
            ("材料学院全称：", self.material_name, "用于党委落款和研究生培养单位；通常与学院名称相同"),
            ("默认本科书院：", self.academy_name, "例如“励志书院”；各本科支部还可以单独调整"),
        )
        first = None
        for row, (label, variable, note) in enumerate(fields):
            ttk.Label(master, text=label).grid(row=row * 2, column=0, sticky="e", padx=(14, 8), pady=(14 if row == 0 else 8, 4))
            entry = ttk.Entry(master, textvariable=variable, width=48, font=("Microsoft YaHei UI", 10))
            entry.grid(row=row * 2, column=1, sticky="ew", padx=(0, 14), pady=(14 if row == 0 else 8, 4))
            ttk.Label(master, text=note, foreground="#606060", wraplength=520).grid(
                row=row * 2 + 1, column=1, sticky="w", padx=(0, 14), pady=(0, 4)
            )
            first = first or entry
        return first

    def validate(self) -> bool:
        college = self.generator.normalize_college_name(self.college_name.get())
        material = self.generator.normalize_college_name(self.material_name.get() or college)
        if not college:
            messagebox.showwarning("名称不能为空", "请输入学院名称。", parent=self)
            return False
        return messagebox.askyesno(
            "请确认学院名称",
            f"学院名称：{college}\n材料学院全称：{material}\n默认本科书院：{self.academy_name.get().strip() or '未设置'}\n\n以上信息是否正确？",
            parent=self,
        )

    def apply(self) -> None:
        college = self.generator.normalize_college_name(self.college_name.get())
        self.result = {
            "学院名称": college,
            "材料学院名称": self.generator.normalize_college_name(self.material_name.get() or college),
            "默认书院": self.academy_name.get().strip(),
            "支部": deepcopy(self.initial.get("支部", [])),
        }


class CollegeBranchDialog(simpledialog.Dialog):
    def __init__(self, parent: tk.Misc, generator, college: dict[str, Any],
                 initial: dict[str, Any] | None = None, title: str = "新增党支部"):
        self.generator = generator
        self.college = college
        self.initial = deepcopy(initial or {})
        self.branch_name = tk.StringVar(value=self.initial.get("支部名称", ""))
        self.category = tk.StringVar(value=self.initial.get("人员类型", "本科"))
        self.academy = tk.StringVar(value=self.initial.get("书院", college.get("默认书院", "")))
        self.aliases = tk.StringVar(value="、".join(self.initial.get("别名", [])))
        self.preview = tk.StringVar(value="")
        self.result: dict[str, Any] | None = None
        super().__init__(parent, title=title)

    def body(self, master: tk.Misc):
        master.columnconfigure(1, weight=1)
        ttk.Label(master, text="所属学院：").grid(row=0, column=0, sticky="e", padx=(14, 8), pady=(14, 8))
        ttk.Label(master, text=self.college["学院名称"], font=("Microsoft YaHei UI", 10, "bold")).grid(
            row=0, column=1, sticky="w", padx=(0, 14), pady=(14, 8)
        )
        ttk.Label(master, text="支部名称：").grid(row=1, column=0, sticky="e", padx=(14, 8), pady=8)
        name_entry = ttk.Entry(master, textvariable=self.branch_name, width=52, font=("Microsoft YaHei UI", 10))
        name_entry.grid(row=1, column=1, sticky="ew", padx=(0, 14), pady=8)
        ttk.Label(master, text="人员类型：").grid(row=2, column=0, sticky="e", padx=(14, 8), pady=8)
        ttk.Combobox(master, textvariable=self.category, values=("本科", "研究生"), state="readonly", width=14).grid(
            row=2, column=1, sticky="w", padx=(0, 14), pady=8
        )
        ttk.Label(master, text="本科所属书院：").grid(row=3, column=0, sticky="e", padx=(14, 8), pady=8)
        self.academy_entry = ttk.Entry(master, textvariable=self.academy, width=32, font=("Microsoft YaHei UI", 10))
        self.academy_entry.grid(row=3, column=1, sticky="w", padx=(0, 14), pady=8)
        ttk.Label(master, text="Excel支部简称：").grid(row=4, column=0, sticky="e", padx=(14, 8), pady=8)
        ttk.Entry(master, textvariable=self.aliases, width=52, font=("Microsoft YaHei UI", 10)).grid(
            row=4, column=1, sticky="ew", padx=(0, 14), pady=8
        )
        ttk.Label(master, text="多个简称用逗号分隔；用于兼容党员信息表和支委信息表中的旧名称。", foreground="#606060").grid(
            row=5, column=1, sticky="w", padx=(0, 14), pady=(0, 8)
        )
        ttk.Separator(master).grid(row=6, column=0, columnspan=2, sticky="ew", padx=14, pady=8)
        ttk.Label(master, textvariable=self.preview, wraplength=600, justify="left", foreground="#1f5f3f",
                  font=("Microsoft YaHei UI", 10, "bold")).grid(
            row=7, column=0, columnspan=2, sticky="w", padx=14, pady=(4, 12)
        )
        self.branch_name.trace_add("write", self._refresh)
        self.category.trace_add("write", self._refresh)
        self._refresh()
        return name_entry

    def _refresh(self, *_args) -> None:
        branch = self.generator.qualify_branch_name(self.college["学院名称"], self.branch_name.get())
        if branch:
            self.preview.set(f"正式党支部：{branch}\n支部委员会：{self.generator.full_committee_name(branch)}")
        else:
            self.preview.set("输入名称后显示正式党支部和支委会名称")
        self.academy_entry.configure(state="normal" if self.category.get() == "本科" else "disabled")

    def validate(self) -> bool:
        branch = self.generator.qualify_branch_name(self.college["学院名称"], self.branch_name.get())
        if not branch:
            messagebox.showwarning("名称不能为空", "请输入党支部名称。", parent=self)
            return False
        if self.category.get() == "本科" and not (self.academy.get().strip() or self.college.get("默认书院")):
            messagebox.showwarning("书院不能为空", "本科支部需要填写所属书院。", parent=self)
            return False
        return messagebox.askyesno(
            "请确认支部名称",
            f"党支部：\n{branch}\n\n支部委员会：\n{self.generator.full_committee_name(branch)}\n\n以上名称是否正确？",
            parent=self,
        )

    def apply(self) -> None:
        category = self.category.get()
        self.result = {
            "支部名称": self.generator.qualify_branch_name(self.college["学院名称"], self.branch_name.get()),
            "人员类型": category,
            "书院": (self.academy.get().strip() or self.college.get("默认书院", "")) if category == "本科" else "",
            "别名": self.generator.normalize_alias_values(self.aliases.get()),
        }


class CollegeBranchCatalogDialog(simpledialog.Dialog):
    """维护学院及其本科、研究生党支部。"""

    def __init__(self, parent: tk.Misc, generator):
        self.generator = generator
        self.colleges = deepcopy(generator.load_college_catalog())
        self.branch_search = tk.StringVar()
        self.branch_visible_indices: list[int] = []
        self.detail_text = tk.StringVar(value="请选择学院和党支部。")
        self.result: list[dict[str, Any]] | None = None
        super().__init__(parent, title="学院与支部目录")

    def body(self, master: tk.Misc):
        master.columnconfigure(0, weight=2)
        master.columnconfigure(1, weight=3)
        master.rowconfigure(1, weight=1)
        ttk.Label(
            master,
            text="先维护学院，再在学院下维护本科和研究生支部。本科支部需要书院信息；研究生材料使用学院全称。",
            wraplength=900, justify="left", foreground="#505050",
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=14, pady=(14, 10))

        college_frame = ttk.LabelFrame(master, text=" 学院 ", padding=8)
        college_frame.grid(row=1, column=0, sticky="nsew", padx=(14, 7), pady=4)
        college_frame.rowconfigure(0, weight=1)
        college_frame.columnconfigure(0, weight=1)
        self.college_list = tk.Listbox(college_frame, height=18, exportselection=False, font=("Microsoft YaHei UI", 10))
        self.college_list.grid(row=0, column=0, sticky="nsew")
        college_scroll = ttk.Scrollbar(college_frame, orient="vertical", command=self.college_list.yview)
        college_scroll.grid(row=0, column=1, sticky="ns")
        self.college_list.configure(yscrollcommand=college_scroll.set)
        college_buttons = ttk.Frame(college_frame)
        college_buttons.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        for text, command in (
            ("新增", self.add_college), ("修改", self.edit_college), ("删除", self.delete_college),
            ("上移", lambda: self.move_college(-1)), ("下移", lambda: self.move_college(1)),
        ):
            ttk.Button(college_buttons, text=text, command=command).pack(side="left", padx=(0, 5))

        branch_frame = ttk.LabelFrame(master, text=" 当前学院的党支部 ", padding=8)
        branch_frame.grid(row=1, column=1, sticky="nsew", padx=(7, 14), pady=4)
        branch_frame.rowconfigure(1, weight=1)
        branch_frame.columnconfigure(0, weight=1)
        search_frame = ttk.Frame(branch_frame)
        search_frame.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        search_frame.columnconfigure(1, weight=1)
        ttk.Label(search_frame, text="检索：").grid(row=0, column=0)
        ttk.Entry(search_frame, textvariable=self.branch_search).grid(row=0, column=1, sticky="ew", padx=(6, 0))
        self.branch_list = tk.Listbox(branch_frame, height=18, exportselection=False, font=("Microsoft YaHei UI", 10))
        self.branch_list.grid(row=1, column=0, sticky="nsew")
        branch_scroll = ttk.Scrollbar(branch_frame, orient="vertical", command=self.branch_list.yview)
        branch_scroll.grid(row=1, column=1, sticky="ns")
        self.branch_list.configure(yscrollcommand=branch_scroll.set)
        branch_buttons = ttk.Frame(branch_frame)
        branch_buttons.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        for text, command in (
            ("新增支部", self.add_branch), ("修改支部", self.edit_branch), ("删除支部", self.delete_branch),
            ("上移", lambda: self.move_branch(-1)), ("下移", lambda: self.move_branch(1)),
        ):
            ttk.Button(branch_buttons, text=text, command=command).pack(side="left", padx=(0, 5))

        ttk.Label(master, textvariable=self.detail_text, wraplength=900, justify="left", foreground="#1f5f3f").grid(
            row=2, column=0, columnspan=2, sticky="w", padx=14, pady=(10, 4)
        )
        self.college_list.bind("<<ListboxSelect>>", lambda _event: self.refresh_branches())
        self.branch_list.bind("<<ListboxSelect>>", lambda _event: self.refresh_detail())
        self.branch_list.bind("<Double-Button-1>", lambda _event: self.edit_branch())
        self.branch_search.trace_add("write", lambda *_args: self.refresh_branches())
        self.refresh_colleges(select_index=0)
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        window_width = min(1100, max(900, screen_width - 80))
        window_height = min(760, max(660, screen_height - 100))
        window_x = max(0, (screen_width - window_width) // 2)
        window_y = max(0, (screen_height - window_height) // 2)
        self.geometry(f"{window_width}x{window_height}+{window_x}+{window_y}")
        return self.college_list

    def buttonbox(self) -> None:
        box = ttk.Frame(self)
        ttk.Button(box, text="保存目录", command=self.ok).pack(side="left", padx=6)
        ttk.Button(box, text="取消", command=self.cancel).pack(side="left", padx=6)
        box.pack(pady=(8, 14))
        self.bind("<Escape>", self.cancel)

    def selected_college_index(self, warn: bool = True) -> int | None:
        selection = self.college_list.curselection()
        if not selection:
            if warn:
                messagebox.showwarning("请先选择", "请先选择一个学院。", parent=self)
            return None
        return selection[0]

    def current_college(self) -> dict[str, Any] | None:
        index = self.selected_college_index(warn=False)
        return self.colleges[index] if index is not None and index < len(self.colleges) else None

    def selected_branch_index(self, warn: bool = True) -> int | None:
        selection = self.branch_list.curselection()
        if not selection:
            if warn:
                messagebox.showwarning("请先选择", "请先选择一个党支部。", parent=self)
            return None
        return self.branch_visible_indices[selection[0]]

    def refresh_colleges(self, select_index: int | None = None) -> None:
        self.college_list.delete(0, tk.END)
        for college in self.colleges:
            count = len(college.get("支部", []))
            self.college_list.insert(tk.END, f"{college['学院名称']}（{count}个支部）")
        if self.colleges:
            index = min(select_index if select_index is not None else 0, len(self.colleges) - 1)
            self.college_list.selection_set(index)
            self.college_list.activate(index)
        self.refresh_branches()

    def refresh_branches(self, select_index: int | None = None) -> None:
        college = self.current_college()
        self.branch_list.delete(0, tk.END)
        self.branch_visible_indices = []
        if college is None:
            self.detail_text.set("请先新增或选择学院。")
            return
        query = self.branch_search.get().strip().lower()
        branches = college.get("支部", [])
        for index, branch in enumerate(branches):
            haystack = " ".join([
                branch.get("支部名称", ""), branch.get("人员类型", ""), branch.get("书院", ""),
                " ".join(branch.get("别名", [])),
            ]).lower()
            if query and query not in haystack:
                continue
            self.branch_visible_indices.append(index)
            academy = f"｜{branch.get('书院')}" if branch.get("人员类型") == "本科" and branch.get("书院") else ""
            self.branch_list.insert(tk.END, f"{branch.get('人员类型')}｜{branch.get('支部名称')}{academy}")
        if select_index is not None and select_index in self.branch_visible_indices:
            visible = self.branch_visible_indices.index(select_index)
            self.branch_list.selection_set(visible)
            self.branch_list.activate(visible)
        self.refresh_detail()

    def refresh_detail(self) -> None:
        college = self.current_college()
        branch_index = self.selected_branch_index(warn=False)
        if college is None:
            self.detail_text.set("请先新增或选择学院。")
            return
        if branch_index is None:
            self.detail_text.set(
                f"材料学院全称：{college.get('材料学院名称')}；默认本科书院：{college.get('默认书院') or '未设置'}"
            )
            return
        branch = college["支部"][branch_index]
        aliases = "、".join(branch.get("别名", [])) or "无"
        self.detail_text.set(
            f"支部委员会：{self.generator.full_committee_name(branch['支部名称'])}\nExcel可用简称：{aliases}"
        )

    def add_college(self) -> None:
        dialog = CollegeDialog(self, self.generator)
        if dialog.result is None:
            return
        if any(item["学院名称"] == dialog.result["学院名称"] for item in self.colleges):
            messagebox.showwarning("学院已存在", "该学院已经在目录中。", parent=self)
            return
        self.colleges.append(dialog.result)
        self.refresh_colleges(len(self.colleges) - 1)

    def edit_college(self) -> None:
        index = self.selected_college_index()
        if index is None:
            return
        old = self.colleges[index]
        dialog = CollegeDialog(self, self.generator, old, "修改学院")
        if dialog.result is None:
            return
        new = dialog.result
        if any(i != index and item["学院名称"] == new["学院名称"] for i, item in enumerate(self.colleges)):
            messagebox.showwarning("名称重复", "修改后的学院名称已经存在。", parent=self)
            return
        old_name = old["学院名称"]
        old_academy = old.get("默认书院", "")
        for branch in new.get("支部", []):
            branch_name = branch.get("支部名称", "")
            if old_name != new["学院名称"] and branch_name.startswith(old_name):
                branch.setdefault("别名", []).append(branch_name)
                branch["支部名称"] = new["学院名称"] + branch_name[len(old_name):]
            if branch.get("人员类型") == "本科" and branch.get("书院") == old_academy:
                branch["书院"] = new.get("默认书院", "")
        self.colleges[index] = new
        self.refresh_colleges(index)

    def delete_college(self) -> None:
        index = self.selected_college_index()
        if index is None:
            return
        college = self.colleges[index]
        if not messagebox.askyesno(
            "确认删除学院",
            f"确定删除“{college['学院名称']}”及其目录中的 {len(college.get('支部', []))} 个支部吗？\n\n不会删除已生成材料和Excel历史数据。",
            parent=self,
        ):
            return
        del self.colleges[index]
        self.refresh_colleges(min(index, len(self.colleges) - 1) if self.colleges else None)

    def move_college(self, direction: int) -> None:
        index = self.selected_college_index()
        if index is None:
            return
        target = index + direction
        if 0 <= target < len(self.colleges):
            self.colleges[index], self.colleges[target] = self.colleges[target], self.colleges[index]
            self.refresh_colleges(target)

    def add_branch(self) -> None:
        college = self.current_college()
        if college is None:
            messagebox.showwarning("请先新增学院", "请先新增或选择学院。", parent=self)
            return
        dialog = CollegeBranchDialog(self, self.generator, college)
        if dialog.result is None:
            return
        branches = college.setdefault("支部", [])
        if any(branch["支部名称"] == dialog.result["支部名称"] for branch in branches):
            messagebox.showwarning("支部已存在", "该党支部已经在当前学院中。", parent=self)
            return
        branches.append(dialog.result)
        self.branch_search.set("")
        self.refresh_colleges(self.selected_college_index(warn=False))
        self.refresh_branches(len(branches) - 1)

    def edit_branch(self) -> None:
        college = self.current_college()
        index = self.selected_branch_index()
        if college is None or index is None:
            return
        branches = college["支部"]
        dialog = CollegeBranchDialog(self, self.generator, college, branches[index], "修改党支部")
        if dialog.result is None:
            return
        if any(i != index and branch["支部名称"] == dialog.result["支部名称"] for i, branch in enumerate(branches)):
            messagebox.showwarning("名称重复", "修改后的党支部已经存在。", parent=self)
            return
        branches[index] = dialog.result
        self.branch_search.set("")
        self.refresh_branches(index)

    def delete_branch(self) -> None:
        college = self.current_college()
        index = self.selected_branch_index()
        if college is None or index is None:
            return
        branch = college["支部"][index]
        if not messagebox.askyesno(
            "确认删除党支部",
            f"确定从“{college['学院名称']}”中删除“{branch['支部名称']}”吗？\n\n不会删除Excel中的历史记录。",
            parent=self,
        ):
            return
        del college["支部"][index]
        self.refresh_branches(min(index, len(college["支部"]) - 1) if college["支部"] else None)
        self.refresh_colleges(self.selected_college_index(warn=False))

    def move_branch(self, direction: int) -> None:
        college = self.current_college()
        index = self.selected_branch_index()
        if college is None or index is None:
            return
        branches = college["支部"]
        target = index + direction
        if 0 <= target < len(branches):
            branches[index], branches[target] = branches[target], branches[index]
            self.branch_search.set("")
            self.refresh_branches(target)

    def validate(self) -> bool:
        if not self.colleges:
            messagebox.showwarning("至少保留一个学院", "学院目录不能为空。", parent=self)
            return False
        return True

    def apply(self) -> None:
        self.result = self.generator.save_college_catalog(self.colleges)

"""Small Tk dialog for selecting and combining one person's batch materials."""
from pathlib import Path
from queue import Empty, Queue
from threading import Event, Thread
import os
import subprocess
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from personal_pdf import MergeCancelled, default_output_path, list_materials, merge_materials


class PersonalPdfDialog(tk.Toplevel):
    def __init__(self, parent, folder: Path):
        super().__init__(parent)
        self.title('合并个人材料为 PDF')
        self.geometry('790x600')
        self.minsize(650, 480)
        self.transient(parent)
        self.folder = folder
        self.files = list_materials(folder)
        self.messages = Queue()
        self.cancel_event = Event()
        self.running = False
        self.result = None
        self.status = tk.StringVar(value=f'发现 {len(self.files)} 份材料，已按编号排序。')
        self.destination = tk.StringVar(value=str(default_output_path(folder)))
        self._build()
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.grab_set()

    def _build(self):
        box = ttk.Frame(self, padding=16)
        box.pack(fill='both', expand=True)
        ttk.Label(box, text=f'个人文件夹：{self.folder}', wraplength=730).pack(anchor='w')
        ttk.Label(box, text='默认合并全部材料；可用 Ctrl / Shift 选择范围。仅处理此文件夹，不递归子文件夹。',
                  wraplength=730).pack(anchor='w', pady=(8, 4))
        area = ttk.Frame(box)
        area.pack(fill='both', expand=True)
        self.listbox = tk.Listbox(area, selectmode=tk.EXTENDED, exportselection=False,
                                 font=('Microsoft YaHei UI', 10), height=12)
        scroll = ttk.Scrollbar(area, command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=scroll.set)
        self.listbox.pack(side='left', fill='both', expand=True)
        scroll.pack(side='right', fill='y')
        for path in self.files:
            label = path.name + ('  【空文件，需补充或取消选择】' if path.stat().st_size == 0 else '')
            self.listbox.insert(tk.END, label)
        self.listbox.selection_set(0, tk.END)
        self.selection_button = ttk.Button(box, text='全选', command=lambda: self.listbox.selection_set(0, tk.END))
        self.selection_button.pack(anchor='w', pady=5)
        ttk.Label(box, text='支持 Word、Excel、PDF、图片；TXT 核对提醒不合并。\n'
                  'Excel 导出“学生”工作表（没有时导出活动表），按一页宽适配、纵向自动分页。\n'
                  'Word/Excel 转 PDF 需要本机 Office、可自动转换的 WPS 或 LibreOffice。',
                  wraplength=730, foreground='#505050').pack(anchor='w', pady=5)
        output = ttk.Frame(box)
        output.pack(fill='x', pady=5)
        ttk.Label(output, text='保存到：').pack(side='left')
        self.output_entry = ttk.Entry(output, textvariable=self.destination)
        self.output_entry.pack(side='left', fill='x', expand=True, padx=5)
        self.browse_button = ttk.Button(output, text='更改…', command=self.choose_output)
        self.browse_button.pack(side='right')
        ttk.Label(box, textvariable=self.status, wraplength=730).pack(anchor='w', pady=7)
        self.progress = ttk.Progressbar(box, mode='indeterminate')
        self.progress.pack(fill='x')
        actions = ttk.Frame(box)
        actions.pack(fill='x', pady=(10, 0))
        self.merge_button = ttk.Button(actions, text='开始合并', command=self.start)
        self.merge_button.pack(side='left')
        self.open_button = ttk.Button(actions, text='打开合并 PDF', command=self.open_result, state='disabled')
        self.open_button.pack(side='left', padx=8)
        self.close_button = ttk.Button(actions, text='关闭', command=self.close)
        self.close_button.pack(side='right')

    def choose_output(self):
        current = Path(self.destination.get())
        selected = filedialog.asksaveasfilename(parent=self, title='保存合并 PDF',
                    initialdir=str(current.parent if current.parent.exists() else self.folder),
                    initialfile=current.name, defaultextension='.pdf', filetypes=[('PDF', '*.pdf')])
        if selected:
            self.destination.set(selected)

    def start(self):
        selected = [self.files[i] for i in self.listbox.curselection()]
        if not selected:
            messagebox.showwarning('请选择材料', '请至少选择一份材料。', parent=self)
            return
        target_text = self.destination.get().strip()
        if not target_text or Path(target_text).suffix.lower() != '.pdf':
            messagebox.showwarning('保存路径不正确', '请选择以 .pdf 结尾的保存路径。', parent=self)
            return
        output = Path(target_text).resolve()
        if output in [p.resolve() for p in self.files]:
            messagebox.showwarning('不能覆盖原材料', '请将汇总 PDF 保存到其他文件名或“_合并PDF”子文件夹。', parent=self)
            return
        if output.exists() and not messagebox.askyesno('替换汇总 PDF', f'文件已存在，是否替换？\n{output}', parent=self):
            return
        self.result = None
        self.running = True
        self.cancel_event.clear()
        self.status.set('正在准备转换…')
        for widget in (self.merge_button, self.selection_button, self.browse_button,
                       self.output_entry, self.listbox, self.open_button):
            widget.configure(state='disabled')
        self.close_button.configure(text='取消合并')
        self.progress.start(15)

        def work():
            try:
                result = merge_materials(selected, output, cancel=self.cancel_event,
                    progress=lambda text: self.messages.put(('progress', text)))
                self.messages.put(('done', result))
            except MergeCancelled as exc:
                self.messages.put(('cancelled', str(exc)))
            except Exception as exc:
                self.messages.put(('error', str(exc)))

        Thread(target=work, daemon=True).start()
        self.after(100, self.poll)

    def poll(self):
        try:
            while True:
                kind, data = self.messages.get_nowait()
                if kind == 'progress':
                    self.status.set(data)
                    continue
                self.running = False
                self.progress.stop()
                for widget in (self.merge_button, self.selection_button, self.browse_button,
                               self.output_entry, self.listbox):
                    widget.configure(state='normal')
                self.close_button.configure(text='关闭')
                if kind == 'done':
                    self.result = data
                    self.open_button.configure(state='normal')
                    self.status.set(f'已合并 {data.file_count} 份材料，共 {data.page_count} 页。\n{data.output}')
                    messagebox.showinfo('合并完成', f'已合并 {data.file_count} 份材料，共 {data.page_count} 页。\n\n{data.output}', parent=self)
                elif kind == 'error':
                    self.status.set('合并失败，原材料未修改。')
                    messagebox.showerror('合并失败', data, parent=self)
                else:
                    self.status.set(data)
        except Empty:
            pass
        if self.running:
            self.after(100, self.poll)

    def close(self):
        if self.running:
            self.cancel_event.set()
            self.status.set('正在取消；当前文件转换结束后停止，已有汇总 PDF 不变。')
            return
        self.destroy()

    def open_result(self):
        if self.result:
            if sys.platform == 'win32':
                os.startfile(self.result.output)
            else:
                subprocess.Popen(['open' if sys.platform == 'darwin' else 'xdg-open', str(self.result.output)])

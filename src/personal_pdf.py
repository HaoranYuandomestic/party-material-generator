"""Convert one person's material files using Office, then merge the PDFs in order."""
from __future__ import annotations

from contextlib import ExitStack
from dataclasses import dataclass
from pathlib import Path
import os
import re
import shutil
import subprocess
import sys
import tempfile
from threading import Event
from typing import Callable

from pypdf import PdfReader, PdfWriter

WORD_SUFFIXES = {'.doc', '.docx'}
EXCEL_SUFFIXES = {'.xls', '.xlsx'}
IMAGE_SUFFIXES = {'.jpg', '.jpeg', '.png', '.bmp', '.tif', '.tiff', '.webp'}
SUPPORTED_SUFFIXES = WORD_SUFFIXES | EXCEL_SUFFIXES | IMAGE_SUFFIXES | {'.pdf'}


class MergeCancelled(Exception):
    pass


@dataclass
class MergeResult:
    output: Path
    file_count: int
    page_count: int
    entries: list[tuple[str, int]]


def material_sort_key(path: Path) -> tuple:
    match = re.match(r'^[（(\s]*(\d+(?:[-－]\d+)*)', path.stem)
    numbers = tuple(int(n) for n in re.split(r'[-－]', match.group(1))) if match else (10**9,)
    return numbers, path.name.casefold()


def list_materials(folder: Path) -> list[Path]:
    """Read only the personal folder itself, never the previous output subfolder."""
    return sorted((p for p in folder.iterdir() if p.is_file()
                   and p.suffix.lower() in SUPPORTED_SUFFIXES
                   and not p.name.startswith(('~$', '.'))), key=material_sort_key)


def default_output_path(folder: Path) -> Path:
    return folder / '_合并PDF' / f'{folder.name}_{folder.parent.name}_材料汇总.pdf'


class OfficeConverter:
    def __init__(self, scratch: Path):
        self.scratch = scratch
        self.word = None
        self.excel = None
        self.pythoncom = None
        self.com_initialized = False

    def __enter__(self):
        return self

    def _application(self, kind: str):
        current = self.word if kind == 'word' else self.excel
        if current is not None:
            return current
        if sys.platform != 'win32':
            raise RuntimeError('当前系统不支持 Office COM 自动转换。')
        import pythoncom
        from win32com.client import DispatchEx
        if not self.com_initialized:
            pythoncom.CoInitialize()
            self.pythoncom = pythoncom
            self.com_initialized = True
        programs = ('Word.Application', 'KWPS.Application', 'WPS.Application') if kind == 'word' else (
            'Excel.Application', 'KET.Application', 'ET.Application')
        for program in programs:
            app = None
            try:
                app = DispatchEx(program)
                app.Visible = False
                app.DisplayAlerts = 0
                # Never execute macros in materials being exported.
                app.AutomationSecurity = 3
                if kind == 'word':
                    self.word = app
                else:
                    self.excel = app
                return app
            except Exception:
                if app is not None:
                    try:
                        app.Quit()
                    except Exception:
                        pass
        raise RuntimeError('未找到可自动转换的 Word/Excel 或 WPS；请安装相应办公软件或 LibreOffice。')

    @staticmethod
    def _libreoffice() -> str | None:
        found = shutil.which('soffice') or shutil.which('libreoffice')
        if found:
            return found
        candidates = [Path('/Applications/LibreOffice.app/Contents/MacOS/soffice')]
        for variable in ('ProgramFiles', 'ProgramFiles(x86)'):
            if os.environ.get(variable):
                candidates.append(Path(os.environ[variable]) / 'LibreOffice/program/soffice.exe')
        return next((str(p) for p in candidates if p.is_file()), None)

    def _convert_libreoffice(self, source: Path, destination: Path, executable: str) -> None:
        staging = destination.parent / (destination.stem + '_lo')
        staging.mkdir()
        convert_source = source
        if source.suffix.lower() == '.xls':
            raise RuntimeError('使用 LibreOffice 时，请先将 .xls 另存为 .xlsx；Office/WPS 可直接转换 .xls。')
        # Personal generated tables contain both student and other reference sheets.
        # Hide reference sheets in a temporary copy; the source workbook stays intact.
        if source.suffix.lower() == '.xlsx':
            import openpyxl
            book = openpyxl.load_workbook(source)
            try:
                sheet = book['学生'] if '学生' in book.sheetnames else book.active
                for item in book:
                    item.sheet_state = 'visible' if item == sheet else 'hidden'
                book.active = book.index(sheet)
                sheet.page_setup.fitToWidth = 1
                sheet.page_setup.fitToHeight = 0
                sheet.sheet_properties.pageSetUpPr.fitToPage = True
                if not sheet.print_area:
                    sheet.print_area = sheet.calculate_dimension()
                convert_source = staging / source.name
                book.save(convert_source)
            finally:
                book.close()
        profile = (self.scratch / 'libreoffice-profile').as_uri()
        options = {'creationflags': subprocess.CREATE_NO_WINDOW} if sys.platform == 'win32' else {}
        completed = subprocess.run(
            [executable, f'-env:UserInstallation={profile}', '--headless', '--convert-to', 'pdf',
             '--outdir', str(staging), str(convert_source)],
            capture_output=True, timeout=180, **options,
        )
        converted = staging / (convert_source.stem + '.pdf')
        if completed.returncode or not converted.exists():
            raise RuntimeError('LibreOffice 未能导出 PDF，请检查文件是否损坏或需要密码。')
        shutil.move(str(converted), str(destination))

    def convert(self, source: Path, destination: Path) -> None:
        kind = 'word' if source.suffix.lower() in WORD_SUFFIXES else 'excel'
        try:
            app = self._application(kind)
        except Exception:
            libreoffice = self._libreoffice()
            if libreoffice:
                self._convert_libreoffice(source, destination, libreoffice)
                return
            raise
        if kind == 'word':
            document = None
            try:
                document = app.Documents.Open(
                    FileName=str(source), ConfirmConversions=False, ReadOnly=True,
                    AddToRecentFiles=False, Visible=False, NoEncodingDialog=True,
                    PasswordDocument='__pdf_export_no_password__',
                    WritePasswordDocument='__pdf_export_no_password__',
                )
                document.ExportAsFixedFormat(str(destination), 17, OpenAfterExport=False)
            finally:
                if document is not None:
                    document.Close(False)
        else:
            workbook = None
            try:
                workbook = app.Workbooks.Open(
                    Filename=str(source), UpdateLinks=0, ReadOnly=True,
                    IgnoreReadOnlyRecommended=True, Notify=False, AddToMru=False,
                    Password='__pdf_export_no_password__',
                    WriteResPassword='__pdf_export_no_password__',
                )
                try:
                    sheet = workbook.Worksheets('学生')
                except Exception:
                    sheet = workbook.ActiveSheet
                setup = sheet.PageSetup
                setup.Zoom = False
                setup.FitToPagesWide = 1
                setup.FitToPagesTall = False
                if not setup.PrintArea:
                    # Excel remembers the user's previous Find settings; specify all
                    # options so a remembered format filter cannot truncate the table.
                    find_options = dict(What='*', After=sheet.Cells(1, 1), LookIn=-4123,
                                        LookAt=2, SearchDirection=2, MatchCase=False, SearchFormat=False)
                    last_row = sheet.Cells.Find(SearchOrder=1, **find_options)
                    last_col = sheet.Cells.Find(SearchOrder=2, **find_options)
                    if last_row is not None and last_col is not None:
                        setup.PrintArea = sheet.Range(sheet.Cells(1, 1), sheet.Cells(last_row.Row, last_col.Column)).Address
                sheet.ExportAsFixedFormat(0, str(destination), 0, True, False, OpenAfterPublish=False)
            finally:
                if workbook is not None:
                    workbook.Close(False)

    def __exit__(self, *_args):
        for app in (self.word, self.excel):
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
        if self.com_initialized:
            self.pythoncom.CoUninitialize()


def _image_to_pdf(source: Path, destination: Path) -> None:
    from PIL import Image, ImageOps, ImageSequence
    pages = []
    try:
        with Image.open(source) as image:
            for frame in ImageSequence.Iterator(image):
                page = ImageOps.exif_transpose(frame).convert('RGBA')
                background = Image.new('RGB', page.size, 'white')
                background.paste(page, mask=page.getchannel('A'))
                pages.append(background)
        pages[0].save(destination, 'PDF', save_all=True, append_images=pages[1:], resolution=150)
    finally:
        for page in pages:
            page.close()


def merge_materials(
    sources: list[Path], output: Path, *, progress: Callable[[str], None] = lambda _: None,
    cancel: Event | None = None,
) -> MergeResult:
    """Publish only after every selected file converts successfully; leave originals intact."""
    sources = sorted((Path(p).resolve() for p in sources), key=material_sort_key)
    output = Path(output).resolve()
    if not sources:
        raise ValueError('请至少选择一份材料。')
    if output in sources:
        raise ValueError('输出文件不能与选中的原始 PDF 相同，请换一个保存位置。')
    if len(set(sources)) != len(sources):
        raise ValueError('合并清单中有重复文件。')

    def check_cancel():
        if cancel is not None and cancel.is_set():
            raise MergeCancelled('已取消；原文件和已有汇总 PDF 未修改。')

    entries = []
    with tempfile.TemporaryDirectory(prefix='personal_material_pdf_') as temporary:
        scratch = Path(temporary)
        with OfficeConverter(scratch) as converter, ExitStack() as handles, PdfWriter() as writer:
            for index, source in enumerate(sources, 1):
                check_cancel()
                progress(f'正在处理 {index}/{len(sources)}：{source.name}')
                try:
                    if source.suffix.lower() not in SUPPORTED_SUFFIXES:
                        raise ValueError('不支持的文件格式')
                    if not source.is_file() or source.stat().st_size == 0:
                        raise ValueError('文件不存在或为空文件')
                    pdf = scratch / f'{index:04d}.pdf'
                    if source.suffix.lower() == '.pdf':
                        pdf = source
                    elif source.suffix.lower() in IMAGE_SUFFIXES:
                        _image_to_pdf(source, pdf)
                    else:
                        converter.convert(source, pdf)
                    stream = handles.enter_context(pdf.open('rb'))
                    reader = PdfReader(stream)
                    if reader.is_encrypted and not reader.decrypt(''):
                        raise ValueError('PDF 有密码，请先解密')
                    count = len(reader.pages)
                    if not count:
                        raise ValueError('转换后 PDF 没有页面')
                    writer.append(reader, outline_item=source.stem)
                    entries.append((source.name, count))
                except Exception as exc:
                    raise RuntimeError(f'材料“{source.name}”处理失败：{exc}\n本次未保存合并文件，请处理此文件后重试。') from exc
            check_cancel()
            writer.add_metadata({'/Title': output.stem, '/Creator': '党员发展材料生成器'})
            output.parent.mkdir(parents=True, exist_ok=True)
            pending = None
            try:
                with tempfile.NamedTemporaryFile(dir=output.parent, suffix='.pdf', delete=False) as file:
                    pending = Path(file.name)
                    writer.write(file)
                with pending.open('rb') as check:
                    page_count = len(PdfReader(check).pages)
                if page_count != sum(count for _, count in entries):
                    raise RuntimeError('合并后页数校验失败，未替换原有输出。')
                check_cancel()
                os.replace(pending, output)
            finally:
                if pending and pending.exists():
                    pending.unlink()
    progress(f'合并完成：{len(entries)} 份材料，共 {page_count} 页。')
    return MergeResult(output, len(entries), page_count, entries)

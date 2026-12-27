"""金山文档辅助导入：监测用户导出的完整 Excel，不读取浏览器认证信息。"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
import hashlib
import os
from pathlib import Path
import tempfile
from time import monotonic
from urllib.parse import urlsplit
import zipfile


DEFAULT_KDOCS_URL = ""  # 在导入对话框中粘贴自己的链接，勿在源码中保存分享地址。
NAME_HEADERS = ("姓名", "学生姓名")
BRANCH_HEADERS = ("支部", "所属支部", "党支部", "党支部名称", "支部名称")
BATCH_HEADERS = ("积极分子批次", "发展对象批次")
FLOW_SHEETS = (
    ("积极分子时间流程梳理", "积极分子时间流程整理"),
    ("党员发展时间流程梳理", "党员发展时间流程整理"),
)
MAIN_SHEET_NAME = "党支部成员信息收集表"


def find_main_sheet(sheet_names: tuple[str, ...] | list[str]) -> str | None:
    """先匹配通用表名，再匹配带支部前缀的旧表名，最后兼容首张表。"""
    if MAIN_SHEET_NAME in sheet_names:
        return MAIN_SHEET_NAME
    for sheet_name in sheet_names:
        if sheet_name.strip() == MAIN_SHEET_NAME:
            return sheet_name
    for sheet_name in sheet_names:
        if sheet_name.rstrip().endswith(MAIN_SHEET_NAME):
            return sheet_name
    return sheet_names[0] if sheet_names else None


class ImportValidationError(ValueError):
    """下载文件不能作为党员信息表使用。"""


def validate_kdocs_url(value: str) -> str:
    value = value.strip()
    try:
        parts = urlsplit(value)
        host = (parts.hostname or "").lower()
        port = parts.port
        valid = (
            parts.scheme.lower() == "https"
            and (host == "kdocs.cn" or host.endswith(".kdocs.cn"))
            and not parts.username and not parts.password
            and port in (None, 443)
            and not any(char.isspace() or ord(char) < 32 for char in value)
        )
    except ValueError:
        valid = False
    if not valid:
        raise ValueError("请输入 https:// 开头的金山文档链接（kdocs.cn），不能包含账号或密码。")
    return value


def default_download_dir() -> Path:
    """兼容 Windows 重定向的下载目录；Mac 使用标准 Downloads。"""
    if os.name == "nt":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders") as key:
                value, _kind = winreg.QueryValueEx(key, "{374DE290-123F-4565-9164-39C4925E467B}")
                candidate = Path(os.path.expandvars(value))
                if candidate.is_dir():
                    return candidate
        except OSError:
            pass
    return Path.home() / "Downloads"


def file_signature(path: Path) -> tuple[int, int]:
    stat = path.stat()
    return stat.st_size, stat.st_mtime_ns


def download_snapshot(directory: Path) -> dict[Path, tuple[int, int]]:
    """只扫描目录本层；不处理临时下载、Office 锁文件或符号链接。"""
    result = {}
    for path in directory.iterdir():
        try:
            if (path.suffix.lower() == ".xlsx" and not path.name.startswith(("~$", "."))
                    and not path.is_symlink() and path.is_file()):
                result[path] = file_signature(path)
        except OSError:
            continue
    return result


class DownloadMonitor:
    """以开始监测时的文件为基线，只报告新下载或已改变且稳定的文件。"""
    def __init__(self, directory: Path, stable_seconds: float = 2.0):
        self.directory = directory
        self.baseline = download_snapshot(directory)
        self.stable_seconds = stable_seconds
        self._observed: dict[Path, tuple[tuple[int, int], float]] = {}
        self._reported: dict[Path, tuple[int, int]] = {}

    def poll(self, now: float | None = None) -> list[Path]:
        now = monotonic() if now is None else now
        current = download_snapshot(self.directory)
        found = []
        for path, signature in current.items():
            if not signature[0] or signature == self.baseline.get(path):
                continue
            previous = self._observed.get(path)
            if previous is None or previous[0] != signature:
                self._observed[path] = (signature, now)
                continue
            if (now - previous[1] >= self.stable_seconds
                    and signature != self._reported.get(path)):
                self._reported[path] = signature
                found.append(path)
        self._observed = {path: value for path, value in self._observed.items() if path in current}
        return sorted(found, key=lambda path: current[path][1], reverse=True)


@dataclass(frozen=True)
class WorkbookInfo:
    path: Path
    signature: tuple[int, int]
    sheet_names: tuple[str, ...]
    people_count: int
    active_count: int
    development_count: int
    warnings: tuple[str, ...]

    def summary(self) -> str:
        main_sheet = find_main_sheet(self.sheet_names)
        text = (
            f"文件：{self.path.name}\n人员主表：{main_sheet}\n"
            f"人数：{self.people_count}\n"
            f"有积极分子批次：{self.active_count} 人；有发展对象批次：{self.development_count} 人\n"
            f"保留全部 {len(self.sheet_names)} 张工作表：\n" + "、".join(self.sheet_names)
        )
        if self.warnings:
            text += "\n\n请注意：\n" + "\n".join(self.warnings)
        return text


def _text(value: object) -> str:
    return "" if value is None else str(value).strip()


def validate_workbook(path: Path) -> WorkbookInfo:
    """只读检查识别到的人员主表和批次；不改写工作表或日期。"""
    import openpyxl

    path = Path(path)
    if path.suffix.lower() != ".xlsx":
        raise ImportValidationError("请从金山文档导出完整的 .xlsx 工作簿，不要导出 CSV、PDF 或单张视图。")
    try:
        before = file_signature(path)
        if not before[0] or not zipfile.is_zipfile(path):
            raise ImportValidationError("文件不是有效 Excel，可能仍在下载，或保存成了登录网页。")
        workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            sheets = tuple(workbook.sheetnames)
            if not sheets:
                raise ImportValidationError("Excel 中没有工作表。")
            main_sheet = find_main_sheet(sheets)
            rows = workbook[main_sheet].iter_rows(values_only=True)
            headers = [_text(value) for value in next(rows, ())]
            name_index = next((headers.index(name) for name in NAME_HEADERS if name in headers), None)
            if name_index is None:
                raise ImportValidationError(f"人员主表“{main_sheet}”没有“姓名”列。请检查导出的党员信息表。")
            if not any(header in headers for header in BATCH_HEADERS):
                raise ImportValidationError(f"人员主表“{main_sheet}”缺少“积极分子批次”和“发展对象批次”列，不能用于批量生成。")
            batch_indexes = [headers.index(header) if header in headers else None for header in BATCH_HEADERS]
            people = 0
            counts = [0, 0]
            for row in rows:
                if name_index >= len(row) or not _text(row[name_index]):
                    continue
                people += 1
                for index, column in enumerate(batch_indexes):
                    if column is not None and column < len(row) and _text(row[column]):
                        counts[index] += 1
            if not people:
                raise ImportValidationError(f"人员主表“{main_sheet}”没有可读取的人员，请确认导出内容。")
            if not any(counts):
                raise ImportValidationError("人员主表的批次均为空，请补充积极分子批次或发展对象批次后再导出。")
            warnings = []
            if not any(header in headers for header in BRANCH_HEADERS):
                warnings.append("人员主表缺少支部列；生成前需要补充，否则不能按支部筛选。")
            for index, count in enumerate(counts):
                if not count:
                    warnings.append(f"没有填写“{BATCH_HEADERS[index]}”的人员，该批次对应的阶段无法生成。")
            for names in FLOW_SHEETS:
                if not any(any(name in sheet for name in names) for sheet in sheets):
                    warnings.append(f"缺少“{names[0]}”工作表，将仅使用个人表中已有日期。")
        finally:
            workbook.close()
        if file_signature(path) != before:
            raise ImportValidationError("文件在校验时发生变化，请等待下载或保存完成后重试。")
        return WorkbookInfo(path, before, sheets, people, counts[0], counts[1], tuple(warnings))
    except ImportValidationError:
        raise
    except Exception as exc:
        raise ImportValidationError(f"无法读取 Excel，请确认文件下载完整、没有加密且不是登录网页。\n{exc}") from exc


def _file_hash(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def import_workbook(info: WorkbookInfo, import_dir: Path, now: datetime | None = None) -> Path:
    """原字节复制全部工作表；独占新文件名，不覆盖任何已有数据。"""
    if file_signature(info.path) != info.signature:
        raise ImportValidationError("源文件已发生变化，请重新校验后导入。")
    import_dir.mkdir(parents=True, exist_ok=True)
    handle, temporary = tempfile.mkstemp(prefix=".金山文档导入-", suffix=".partial", dir=import_dir)
    temp_path = Path(temporary)
    reserved: Path | None = None
    try:
        digest = hashlib.sha256()
        with os.fdopen(handle, "wb") as output, info.path.open("rb") as source:
            for block in iter(lambda: source.read(1024 * 1024), b""):
                output.write(block)
                digest.update(block)
            output.flush()
            os.fsync(output.fileno())
        if file_signature(info.path) != info.signature:
            raise ImportValidationError("复制期间源文件发生变化，未导入。请重新校验。")
        if temp_path.stat().st_size != info.signature[0] or _file_hash(temp_path) != digest.hexdigest():
            raise ImportValidationError("文件复制校验失败，未导入。")
        timestamp = (now or datetime.now()).strftime("%Y%m%d_%H%M%S")
        for number in range(10000):
            suffix = f"_{number}" if number else ""
            destination = import_dir / f"党员信息_金山文档_{timestamp}{suffix}.xlsx"
            try:
                with destination.open("xb"):
                    pass
            except FileExistsError:
                continue
            reserved = destination
            os.replace(temp_path, destination)
            reserved = None
            return destination
        raise OSError("同一时间的导入文件过多，请稍后重试。")
    finally:
        temp_path.unlink(missing_ok=True)
        if reserved is not None:
            reserved.unlink(missing_ok=True)

# encoding: utf-8
# ------------------------------------------------------------------
# Author:zhulijun
# Created:2021-09-09
# Description:读取工资 Excel、校验数据、生成并逐人发送工资条
# ------------------------------------------------------------------
import datetime
import math
import os
import re
from dataclasses import dataclass
from decimal import Decimal

from log_unit import mask_email, write_log
from makecontent import build_salary_html, sanitize_subject
from sendmail import MailSendError, MailSender, load_settings
from workspace import get_log_filename


STATUS_SUCCESS = 'success'
STATUS_FAILED = 'failed'
STATUS_SKIPPED = 'skipped'

_XLSX_EXTENSIONS = ('.xlsx', '.xlsm')
_XLS_EXTENSIONS = ('.xls',)


class PayrollError(ValueError):
    """工资表无法读取或格式不符合约定。"""


@dataclass(frozen=True)
class PayrollEntry:
    row_number: int
    name: str
    fields: tuple
    recipient: str
    error: str = ''

    @property
    def sendable(self):
        return not self.error


@dataclass(frozen=True)
class SendResult:
    row_number: int
    name: str
    recipient: str
    status: str
    detail: str = ''
    uncertain: bool = False


def _is_empty(value):
    return value is None or (isinstance(value, str) and value.strip() == '')


def _trim_trailing_empty(row):
    values = list(row)
    while values and _is_empty(values[-1]):
        values.pop()
    return values


def _column_name(index):
    """0 基列号转 Excel 列字母，用于表头为空时的兜底显示。"""
    name = ''
    number = index + 1
    while number:
        number, remainder = divmod(number - 1, 26)
        name = chr(ord('A') + remainder) + name
    return name


def format_cell_value(value):
    """将单元格值转换为邮件中显示的文本。数字统一保留两位小数。"""
    if value is None:
        return ''
    if isinstance(value, bool):
        return '是' if value else '否'
    if isinstance(value, datetime.datetime):
        if value.time() == datetime.time(0, 0):
            return value.strftime('%Y-%m-%d')
        return value.strftime('%Y-%m-%d %H:%M:%S')
    if isinstance(value, datetime.date):
        return value.strftime('%Y-%m-%d')
    if isinstance(value, datetime.time):
        return value.strftime('%H:%M:%S')
    if isinstance(value, (int, float, Decimal)):
        if isinstance(value, float) and not math.isfinite(value):
            return str(value)
        try:
            return format(value, '.2f')
        except (TypeError, ValueError):
            return str(value)
    return str(value).strip()


def format_header_value(value):
    """表头数字不强制补 .00，例如 2026 仍显示为 2026。"""
    if isinstance(value, bool):
        return '是' if value else '否'
    if isinstance(value, (int, float, Decimal)):
        if isinstance(value, float) and not math.isfinite(value):
            return str(value)
        try:
            if float(value).is_integer():
                return str(int(value))
        except (TypeError, ValueError, OverflowError):
            pass
        return str(value)
    return format_cell_value(value)


def is_valid_email(value):
    """基础格式校验：拒绝空白、控制字符、多地址和明显非法字符。"""
    if not isinstance(value, str):
        return False
    if not value or len(value) > 254 or value.count('@') != 1:
        return False
    if any(ch.isspace() or ord(ch) < 32 or ord(ch) == 127 for ch in value):
        return False
    if any(ch in '<>()[],;:\\"' for ch in value):
        return False
    local, domain = value.split('@', 1)
    if not local or not domain:
        return False
    if local.startswith('.') or local.endswith('.') or '..' in local:
        return False
    if domain.startswith('.') or domain.endswith('.') or '..' in domain:
        return False
    return True


def _read_xlsx(file_path):
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise PayrollError(
            "读取 .xlsx/.xlsm 需要安装 openpyxl，请执行：pip install -r requirements.txt"
        ) from exc
    try:
        workbook = load_workbook(filename=file_path, read_only=True, data_only=True)
    except Exception as exc:
        raise PayrollError("无法打开 Excel 文件：" + str(exc)) from exc
    try:
        sheets = workbook.worksheets
        if not sheets:
            raise PayrollError("工作簿中没有工作表")
        sheet = sheets[0]
        raw_rows = []
        for row_number, values in enumerate(sheet.iter_rows(values_only=True), start=1):
            row = _trim_trailing_empty(values or ())
            if row:
                raw_rows.append((row_number, row))
        return raw_rows
    except PayrollError:
        raise
    except Exception as exc:
        raise PayrollError("读取 Excel 失败：" + str(exc)) from exc
    finally:
        workbook.close()


def _read_xls(file_path):
    try:
        import xlrd
    except ImportError as exc:
        raise PayrollError(
            "读取 .xls 需要安装 xlrd，请执行：pip install -r requirements.txt"
        ) from exc
    try:
        workbook = xlrd.open_workbook(filename=file_path, on_demand=True)
    except Exception as exc:
        raise PayrollError("无法打开 .xls 文件：" + str(exc)) from exc
    try:
        if workbook.nsheets == 0:
            raise PayrollError("工作簿中没有工作表")
        sheet = workbook.sheet_by_index(0)
        raw_rows = []
        for r in range(sheet.nrows):
            row = []
            for c in range(sheet.ncols):
                cell = sheet.cell(r, c)
                ctype = cell.ctype
                if ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    value = None
                elif ctype == xlrd.XL_CELL_DATE:
                    try:
                        value = xlrd.xldate.xldate_as_datetime(cell.value, workbook.datemode)
                    except Exception:
                        value = cell.value
                elif ctype == xlrd.XL_CELL_BOOLEAN:
                    value = bool(cell.value)
                elif ctype == xlrd.XL_CELL_ERROR:
                    value = '#ERROR'
                else:
                    value = cell.value
                row.append(value)
            row = _trim_trailing_empty(row)
            if row:
                raw_rows.append((r + 1, row))
        return raw_rows
    except PayrollError:
        raise
    except Exception as exc:
        raise PayrollError("读取 .xls 文件失败：" + str(exc)) from exc
    finally:
        try:
            workbook.release_resources()
        except Exception:
            pass


def _read_raw_table(file_path):
    if not isinstance(file_path, str) or not file_path.strip():
        raise PayrollError("请先选择工资表文件。")
    file_path = os.path.abspath(os.path.expanduser(file_path))
    if not os.path.isfile(file_path):
        raise PayrollError("工资表文件不存在：" + file_path)
    extension = os.path.splitext(file_path)[1].lower()
    if extension in _XLSX_EXTENSIONS:
        raw_rows = _read_xlsx(file_path)
    elif extension in _XLS_EXTENSIONS:
        raw_rows = _read_xls(file_path)
    else:
        raise PayrollError("不支持的工资表类型：" + (extension or '（无扩展名）') +
                           "，请使用 .xlsx、.xlsm 或 .xls 文件。")
    if not raw_rows:
        raise PayrollError("第一个工作表为空。")
    if raw_rows[0][0] != 1:
        raise PayrollError("第一个工作表的第 1 行必须是表头，不能为空白行。")
    header = raw_rows[0][1]
    data_rows = raw_rows[1:]
    if not data_rows:
        raise PayrollError("工资表只有表头，没有数据行。")
    column_count = max([len(header)] + [len(row) for _, row in data_rows])
    if column_count < 3:
        raise PayrollError(
            "工资表列数不足：至少需要 A 列（忽略）、B 列（姓名）、工资项目列和最后一列（邮箱）。"
        )
    header = list(header) + [None] * (column_count - len(header))
    normalized_rows = [
        (row_number, list(row) + [None] * (column_count - len(row)))
        for row_number, row in data_rows
    ]
    return header, normalized_rows, column_count


def load_user_mail(file_path):
    """界面预览用：返回 [姓名列（含表头）, 邮箱列（含表头）]。"""
    header, rows, column_count = _read_raw_table(file_path)
    name_title = format_header_value(header[1]) or '姓名'
    mail_title = format_header_value(header[column_count - 1]) or '邮箱'
    names = [name_title] + [format_cell_value(row[1]) for _, row in rows]
    mails = [mail_title] + [format_cell_value(row[column_count - 1]) for _, row in rows]
    return [names, mails]


def load_payroll(file_path):
    """读取并校验整个工资表；返回每一行的 PayrollEntry（含无效行）。"""
    header, rows, column_count = _read_raw_table(file_path)
    titles = []
    for c in range(column_count):
        titles.append(format_header_value(header[c]) or _column_name(c))
    entries = []
    for row_number, row in rows:
        name = format_cell_value(row[1])
        raw_recipient = row[column_count - 1]
        recipient = format_cell_value(raw_recipient)
        error = ''
        if _is_empty(raw_recipient):
            error = '邮箱为空'
        elif not is_valid_email(recipient):
            error = '邮箱格式无效'
        fields = tuple((titles[c], format_cell_value(row[c])) for c in range(1, column_count - 1))
        entries.append(PayrollEntry(row_number, name, fields, recipient, error))
    return tuple(entries)


_STATUS_LABEL = {
    STATUS_SUCCESS: '发送成功',
    STATUS_FAILED: '发送失败',
    STATUS_SKIPPED: '已跳过',
}


def _log_result(log_filename, result):
    recipient = mask_email(result.recipient)
    name = sanitize_subject(result.name) or '（无姓名）'
    text = f"第 {result.row_number} 行 {name} {recipient} [{_STATUS_LABEL[result.status]}]"
    if result.detail:
        text += ' ' + result.detail
    try:
        write_log(log_filename, text)
    except OSError:
        # 日志写入失败不能中断正在进行的工资条发送。
        pass


def _notify(progress, result):
    if progress is None:
        return
    try:
        progress(result)
    except Exception:
        # 界面回调失败同样不能中断发送。
        pass


def send_payroll(entries, subject_head, sign1, sign2, settings=None, *,
                 progress=None, log_filename=None, mailer_factory=MailSender):
    """按 entry 逐人发送，返回 SendResult 列表。

    entries 可以是 load_payroll 的结果，也可以来自界面已确认的同一批数据。
    邮箱无效的行不会发送，而是以 skipped 结果返回。
    """
    if settings is None:
        settings = load_settings()
    if log_filename is None:
        log_filename = get_log_filename()
    sender = mailer_factory(settings)
    results = []
    try:
        for entry in entries:
            if entry.error:
                result = SendResult(entry.row_number, entry.name, entry.recipient,
                                    STATUS_SKIPPED, entry.error)
            else:
                subject = sanitize_subject((subject_head or '') + entry.name)
                content = build_salary_html(entry.fields, sign1, sign2)
                try:
                    sender.send(entry.recipient, subject, content)
                    result = SendResult(entry.row_number, entry.name, entry.recipient,
                                        STATUS_SUCCESS)
                except MailSendError as exc:
                    result = SendResult(entry.row_number, entry.name, entry.recipient,
                                        STATUS_FAILED, str(exc), uncertain=exc.uncertain)
                except Exception as exc:
                    # 单行内部错误不应导致后续员工收不到工资条。
                    result = SendResult(entry.row_number, entry.name, entry.recipient,
                                        STATUS_FAILED, f"内部错误：{type(exc).__name__}: {exc}")
            results.append(result)
            _log_result(log_filename, result)
            _notify(progress, result)
    finally:
        sender.close()
    return results


def send_by_excel(file_path, subject_head, sign1, sign2, progress=None, settings=None):
    """兼容旧入口：读取 Excel 后逐人发送，返回逐条结果。"""
    entries = load_payroll(file_path)
    return send_payroll(entries, subject_head, sign1, sign2, settings, progress=progress)

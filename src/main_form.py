# encoding: utf-8
# ------------------------------------------------------------------
# Author:zhulijun
# Created:2021-09-09
# Description:邮件发送主GUI窗体（后台发送、发送确认、逐人反馈）
# ------------------------------------------------------------------
import os
import queue
import subprocess
import sys
import threading
import traceback
from dataclasses import replace
import tkinter as tk
from tkinter import messagebox
from tkinter.filedialog import askopenfilename

from config_unit import get_config
from date_unit import get_curdate_last_month
from loadexcel import (
    STATUS_FAILED, STATUS_SKIPPED, STATUS_SUCCESS,
    PayrollError, load_payroll, load_user_mail, send_payroll,
)
from log_unit import get_current_time, mask_email
from sendmail import MailConfigError, load_settings
from workspace import get_config_filename, get_log_path, init_file

APP_VERSION = 'V3.3.0'
MAX_PREVIEW_ROWS = 500
MAX_UI_LOG_LINES = 1000
POLL_INTERVAL_MS = 50


def open_local_path(path):
    """使用操作系统默认程序打开本地文件或目录。"""
    if os.name == 'nt':
        os.startfile(path)  # type: ignore[attr-defined]
    elif sys.platform == 'darwin':
        subprocess.Popen(['open', path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    else:
        subprocess.Popen(['xdg-open', path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


class WindowsMain(tk.Tk):
    def __init__(self, *, show=True, **kwargs):
        super().__init__(**kwargs)
        if not show:
            self.withdraw()
        init_file()
        self.VER = APP_VERSION
        self._sending = False
        self._worker = None
        self._outbox = None
        self._result_counts = {}
        self._batch_total = 0
        self._poll_after_id = None
        self._is_test_batch = False
        self.init_form()
        self.load_default_config()
        self.protocol('WM_DELETE_WINDOW', self._on_close)

    def init_form(self):
        self.title("工资条发送工具 " + self.VER)
        width = 800
        height = 600
        screenwidth = self.winfo_screenwidth()
        screenheight = self.winfo_screenheight()
        alignstr = '%dx%d+%d+%d' % (width, height, (screenwidth - width) / 2, (screenheight - height) / 2)
        self.geometry(alignstr)
        self.resizable(width=False, height=False)

        # 菜单，MacOS下根菜单不显示，所以不使用根菜单
        menu_main = tk.Menu(self)
        menu_file = tk.Menu(menu_main, tearoff=False)
        menu_file.add_command(label='选择工资表', command=self.choose_excel)
        menu_file.add_command(label='测试发送（仅 1 封至测试邮箱）', command=self.send_test_mail)
        menu_file.add_separator()
        menu_file.add_command(label='打开配置文件', command=self.open_config_file)
        menu_file.add_command(label='打开日志目录', command=self.open_log_directory)
        menu_file.add_separator()
        menu_file.add_command(label="退出", command=self._on_close)
        self.menu_file = menu_file
        menu_main.add_cascade(label='文件', menu=menu_file)
        menu_help = tk.Menu(menu_main, tearoff=False)
        menu_help.add_command(label='关于', command=self.show_about_author)
        menu_main.add_cascade(label='帮助', menu=menu_help)
        self.config(menu=menu_main)

        # 工资表
        label_excel = tk.Label(self, text="工资表:")
        label_excel["justify"] = "right"
        label_excel.place(x=20, y=20, width=90, height=30)

        self.entry_excel = tk.Entry(self, width=80)
        self.entry_excel.place(x=130, y=20, width=360, height=30)

        self.test_button = tk.Button(self, text="测试发送", width=10,
                                     command=self.send_test_mail)
        self.test_button.place(x=500, y=20, width=90, height=30)

        self.choose_button = tk.Button(self, text="...", width=10,
                                       command=self.choose_excel)
        self.choose_button.place(x=600, y=20, width=40, height=30)

        self.send_button = tk.Button(self, text="发送工资条", width=10,
                                     command=self.send_salary_mail)
        self.send_button.place(x=660, y=20, width=100, height=30)

        # 发件人
        init_sender_label = tk.Label(self)
        init_sender_label["text"] = "发件人："
        init_sender_label["justify"] = "right"
        init_sender_label.place(x=20, y=60, width=90, height=30)
        self.mailsender_label = tk.Label(self, text=self._config_value('mail_sender'))
        self.mailsender_label.place(x=130, y=60, width=630, height=30)

        init_yearmonth_label = tk.Label(self)
        init_yearmonth_label["text"] = "邮件标题："
        init_yearmonth_label["justify"] = "right"
        init_yearmonth_label.place(x=20, y=100, width=90, height=30)
        self.mailsubject_entry = tk.Entry(self)
        self.mailsubject_entry.place(x=130, y=100, width=630, height=30)
        self.mailsubject_entry.insert(0, get_curdate_last_month() + "工资条-")

        label_mailsign1 = tk.Label(self, text="签名一：")
        label_mailsign1["justify"] = "right"
        label_mailsign1.place(x=20, y=140, width=90, height=30)
        self.entry_mailsign1 = tk.Entry(self)
        self.entry_mailsign1.place(x=130, y=140, width=630, height=30)

        label_mailsign2 = tk.Label(self, text="签名二：")
        label_mailsign2["justify"] = "right"
        label_mailsign2.place(x=20, y=180, width=90, height=30)
        self.entry_mailsign2 = tk.Entry(self)
        self.entry_mailsign2.place(x=130, y=180, width=630, height=30)

        init_data_label = tk.Label(self, text="工资数据：")
        init_data_label["justify"] = "right"
        init_data_label.place(x=20, y=220, width=90, height=30)
        self.data_text = tk.Text(self)
        self.data_text.place(x=130, y=220, width=630, height=200)

        log_label = tk.Label(self, text="发送结果：")
        log_label["justify"] = "right"
        log_label.place(x=20, y=430, width=90, height=30)
        self.log_data_text = tk.Text(self)
        self.log_data_text.place(x=130, y=430, width=630, height=100)

        self.status_var = tk.StringVar(master=self)
        self.status_label = tk.Label(self, textvariable=self.status_var, anchor='w')
        self.status_label.place(x=130, y=535, width=630, height=24)

    def _config_value(self, item):
        try:
            return get_config(get_config_filename(), 'send', item)
        except Exception:
            # 配置损坏不应阻止主窗口打开；点击发送时会给出明确错误。
            return ''

    def load_default_config(self):
        for entry, item in ((self.entry_mailsign1, 'sign1'),
                            (self.entry_mailsign2, 'sign2')):
            entry.delete(0, tk.END)
            entry.insert(0, self._config_value(item))

    def _open_local_resource(self, path, description):
        try:
            open_local_path(path)
        except Exception as exc:
            messagebox.showerror(
                "无法打开",
                f"无法打开{description}：\n{path}\n\n{exc}",
                parent=self,
            )

    def open_config_file(self):
        """用系统默认编辑器打开配置文件。"""
        init_file()
        self._open_local_resource(get_config_filename(), '配置文件')

    def open_log_directory(self):
        """用系统文件管理器打开日志目录。"""
        init_file()
        self._open_local_resource(get_log_path(), '日志目录')

    def choose_excel(self):
        file_path = askopenfilename(
            parent=self,
            title='选择工资表 EXCEL',
            filetypes=[('Excel 工资表', '*.xlsx *.xlsm *.xls'),
                       ('XLSX 工作簿', '*.xlsx *.xlsm'),
                       ('XLS 工作簿', '*.xls')],
        )
        if not file_path:
            return
        try:
            preview = load_user_mail(file_path)
        except PayrollError as exc:
            # 文件路径保留在输入框里，避免用户误以为旧文件仍然可用。
            self.entry_excel.delete(0, tk.END)
            self.entry_excel.insert(0, file_path)
            self.data_text.delete(1.0, tk.END)
            messagebox.showerror("无法读取工资表", str(exc), parent=self)
            return

        self.entry_excel.delete(0, tk.END)
        self.entry_excel.insert(0, file_path)
        self.data_text.delete(1.0, tk.END)
        names, mails = preview
        total = max(0, len(names) - 1)
        self.data_text.insert(tk.END, "姓名\t邮箱地址\n")
        for index in range(1, min(len(names), MAX_PREVIEW_ROWS + 1)):
            name = str(names[index]).replace('\r', ' ').replace('\n', ' ')
            mail = str(mails[index]).replace('\r', ' ').replace('\n', ' ')
            self.data_text.insert(tk.END, f"{name}\t{mail}\n")
        if total > MAX_PREVIEW_ROWS:
            self.data_text.insert(
                tk.END, f"... 仅预览前 {MAX_PREVIEW_ROWS} 行，共 {total} 行数据（发送时会处理全部数据）\n"
            )

    def _notify_send_issue(self, title, message, level='error'):
        """在发送结果区和弹窗中说明具体的阻塞原因。"""
        try:
            self._append_log(f"{title}：{message}")
        except Exception:
            pass
        dialog = {
            'info': messagebox.showinfo,
            'warning': messagebox.showwarning,
            'error': messagebox.showerror,
        }[level]
        dialog(title, message, parent=self)

    def _write_ui_error(self, context, detail, tb_text=''):
        """把未预期异常的完整堆栈写入日志目录，返回日志文件路径。"""
        try:
            log_dir = get_log_path()
            os.makedirs(log_dir, exist_ok=True)
            error_log = os.path.join(log_dir, 'ui-errors.log')
            with open(error_log, 'a', encoding='utf-8', newline='') as fp:
                fp.write(f"[{get_current_time()}] {context}: {detail}\n")
                if tb_text:
                    fp.write(tb_text.rstrip() + '\n')
                fp.write('\n')
            return error_log
        except Exception:
            return ''

    def _report_unexpected_error(self, context, exc, tb_text=''):
        detail = f"{type(exc).__name__}: {exc}"
        error_log = self._write_ui_error(context, detail, tb_text)
        message = (
            f"操作“{context}”失败，具体原因：\n{detail}\n\n"
            "如果当时正在发送，请先查看“发送结果”和当日日志，核对已发送数量，避免重复发送。\n\n"
            f"详细错误记录：{error_log or '（错误日志写入失败）'}"
        )
        try:
            if hasattr(self, 'log_data_text'):
                self._append_log(f"{context}失败：{detail}")
        except Exception:
            pass
        try:
            messagebox.showerror("操作异常", message, parent=self)
        except Exception:
            pass

    def report_callback_exception(self, exc, val, tb):
        """覆盖 Tk 默认的静默处理：所有界面回调异常都弹窗并记录日志。"""
        tb_text = ''.join(traceback.format_exception(exc, val, tb))
        self._report_unexpected_error("界面操作", val, tb_text)

    def _sending_progress(self):
        counts = self._result_counts
        done = sum(counts.get(status, 0) for status in
                   (STATUS_SUCCESS, STATUS_FAILED, STATUS_SKIPPED))
        return (
            f"已处理 {done}/{self._batch_total or done} 封"
            f"（成功 {counts.get(STATUS_SUCCESS, 0)}，"
            f"失败 {counts.get(STATUS_FAILED, 0)}，"
            f"跳过 {counts.get(STATUS_SKIPPED, 0)}）"
        )

    def _set_send_status(self, text):
        """更新窗口底部状态栏和标题，让发送进度在过程中可见。"""
        if hasattr(self, 'status_var'):
            self.status_var.set(text)
        if self._sending:
            self.title(f"工资条发送工具 {self.VER} - {text}")
        else:
            self.title("工资条发送工具 " + self.VER)

    def _explain_sending_in_progress(self):
        worker = self._worker
        if worker is not None and not worker.is_alive():
            # 后台线程可能刚结束，先处理队列中残留的完成通知。
            self._cancel_poll()
            if self._outbox is not None:
                self._poll_results()
            if not self._sending:
                return
            self._cancel_poll()
            self._sending = False
            self._is_test_batch = False
            self._worker = None
            self.send_button.config(state=tk.NORMAL, text='发送工资条')
            self._notify_send_issue(
                "发送线程异常退出",
                "后台发送线程已退出，但未收到完成通知，本批发送可能未全部完成。\n"
                f"{self._sending_progress()}\n\n"
                "请查看“发送结果”和当日日志核对；不要直接整批重发，避免重复。",
                'error',
            )
            return
        self._notify_send_issue(
            "正在发送中",
            "上一批工资条仍在后台发送，请等待完成后再点击发送。\n"
            f"{self._sending_progress()}",
            'info',
        )

    def _load_send_inputs(self, action_prefix):
        file_path = self.entry_excel.get().strip()
        if not file_path:
            self._notify_send_issue(
                action_prefix + "：尚未选择工资表",
                "尚未选择工资表。\n请点击工资表输入框右侧的“...”按钮选择 Excel 文件，"
                "或手动输入文件的完整路径。",
                'error',
            )
            return None
        if not os.path.isfile(file_path):
            self._notify_send_issue(
                action_prefix + "：工资表文件不存在",
                f"找不到工资表文件：\n{file_path}\n\n"
                "请点击“...”重新选择；工资表最后一列必须为邮箱地址，B 列为员工姓名。",
                'error',
            )
            return None
        try:
            entries = load_payroll(file_path)
        except PayrollError as exc:
            self._notify_send_issue(action_prefix + "：工资表读取失败",
                                    f"{exc}\n\n未发送任何邮件。", 'error')
            return None
        try:
            settings = load_settings()
        except MailConfigError as exc:
            self._notify_send_issue(action_prefix + "：邮件配置有误",
                                    f"{exc}\n\n未发送任何邮件。", 'error')
            return None
        return entries, settings

    def send_salary_mail(self):
        try:
            self._send_salary_mail()
        except Exception as exc:
            self._report_unexpected_error("点击“发送工资条”", exc, traceback.format_exc())

    def send_test_mail(self):
        try:
            self._send_test_mail()
        except Exception as exc:
            self._report_unexpected_error("点击“测试发送”", exc, traceback.format_exc())

    def _send_salary_mail(self):
        if self._sending:
            self._explain_sending_in_progress()
            return
        loaded = self._load_send_inputs("无法发送")
        if loaded is None:
            return
        entries, settings = loaded

        valid = [entry for entry in entries if not entry.error]
        invalid = [entry for entry in entries if entry.error]
        if not valid:
            message = f"工资表中没有有效的收件人（{len(invalid)} 行邮箱为空或格式无效），未发送任何邮件。"
            self._notify_send_issue('无法发送', message, 'warning')
            return

        subject_head = self.mailsubject_entry.get()
        sign1 = self.entry_mailsign1.get()
        sign2 = self.entry_mailsign2.get()
        confirm_lines = [
            f"即将通过 {settings.sender} 向 {len(valid)} 位收件人逐人发送工资条。",
            "邮件主题前缀：" + (subject_head or '（空）'),
        ]
        tls_description = getattr(settings, 'tls_description', '')
        if tls_description:
            confirm_lines.append("连接方式：" + tls_description)
        if invalid:
            confirm_lines.append(f"另有 {len(invalid)} 行因邮箱为空或格式无效会被跳过。")
        confirm_lines.append("邮件发出后无法撤回，是否继续？")
        if not messagebox.askyesno(
                '确认发送工资条', "\n\n".join(confirm_lines),
                parent=self, icon='warning', default='no'):
            self._append_log("已取消发送：未发送任何邮件")
            return
        self._start_send_batch(entries, subject_head, sign1, sign2, settings,
                               skipped_count=len(invalid), test_mode=False)

    def _send_test_mail(self):
        if self._sending:
            self._explain_sending_in_progress()
            return
        loaded = self._load_send_inputs("无法测试发送")
        if loaded is None:
            return
        entries, settings = loaded
        valid = [entry for entry in entries if not entry.error]
        if not valid:
            self._notify_send_issue(
                '无法测试发送',
                '工资表中没有有效的收件人，无法取得可用于测试的工资数据，未发送任何邮件。',
                'warning',
            )
            return

        test_recipient = (getattr(settings, 'test_recipient', '') or '').strip()
        if not test_recipient:
            self._notify_send_issue(
                '无法测试发送：未配置测试收件人',
                '配置项 test_recipient 为空。请在配置文件中设置测试收件人，'
                '例如 zhulj@pde.com.cn。\n\n未发送任何邮件。',
                'error',
            )
            return

        sample = valid[0]
        test_entry = replace(sample, recipient=test_recipient)
        subject_head = "【测试】" + self.mailsubject_entry.get()
        sign1 = self.entry_mailsign1.get()
        sign2 = self.entry_mailsign2.get()
        confirm_lines = [
            f"测试发送只会发送 1 封邮件到：{test_recipient}",
            f"工资数据取自工资表第 {sample.row_number} 行（{sample.name or '无姓名'}）。"
            "不会发送给工资表中的任何其他收件人。",
            "邮件主题前缀：" + (subject_head or '（空）'),
        ]
        tls_description = getattr(settings, 'tls_description', '')
        if tls_description:
            confirm_lines.append("连接方式：" + tls_description)
        confirm_lines.append("是否继续？")
        if not messagebox.askyesno(
                '确认测试发送', "\n\n".join(confirm_lines),
                parent=self, icon='warning', default='no'):
            self._append_log("已取消测试发送：未发送任何邮件")
            return
        self._start_send_batch((test_entry,), subject_head, sign1, sign2, settings,
                               skipped_count=0, test_mode=True)

    def _start_send_batch(self, entries, subject_head, sign1, sign2, settings,
                          skipped_count=0, test_mode=False):
        self._sending = True
        self._is_test_batch = test_mode
        self._batch_total = sum(1 for entry in entries if not entry.error)
        self._result_counts = {STATUS_SUCCESS: 0, STATUS_FAILED: 0,
                               STATUS_SKIPPED: 0, 'uncertain': 0}
        try:
            # 保持按钮可点击，发送中再次点击会弹窗说明当前进度，而不是毫无反应。
            self.send_button.config(state=tk.NORMAL, text='发送中...')
            self.log_data_text.delete(1.0, tk.END)
            if test_mode:
                self._append_log(
                    f"开始测试发送：仅 1 封，收件人 <{mask_email(entries[0].recipient)}>"
                )
            else:
                self._append_log(f"开始发送：{self._batch_total} 封，跳过 {skipped_count} 行")
            self._set_send_status(
                f"正在发送：已处理 0/{self._batch_total} 封（成功 0，失败 0，跳过 0）"
            )
            self._outbox = queue.Queue()
            self._worker = threading.Thread(
                target=self._send_worker,
                args=(entries, subject_head, sign1, sign2, settings),
                name='salary-mail-sender',
                daemon=True,
            )
            self._worker.start()
        except Exception:
            self._sending = False
            self._is_test_batch = False
            self._worker = None
            self.send_button.config(state=tk.NORMAL, text='发送工资条')
            raise
        self.after(100, self._poll_results)

    def _send_worker(self, entries, subject_head, sign1, sign2, settings):
        try:
            results = send_payroll(
                entries, subject_head, sign1, sign2, settings,
                progress=lambda result: self._outbox.put(('result', result)),
            )
            self._outbox.put(('done', results))
        except BaseException as exc:
            detail = f"{type(exc).__name__}: {exc}"
            error_log = self._write_ui_error("后台发送", detail, traceback.format_exc())
            if error_log:
                detail += f"\n\n详细错误记录：{error_log}"
            self._outbox.put(('fatal', detail))

    def _poll_results(self):
        self._poll_after_id = None
        terminal = None
        while True:
            try:
                kind, payload = self._outbox.get_nowait()
            except queue.Empty:
                break
            if kind == 'result':
                try:
                    self._handle_result(payload)
                except Exception as exc:
                    # 单条结果展示失败不能中断后续结果的刷新。
                    self._report_unexpected_error("刷新发送结果", exc, traceback.format_exc())
            elif kind == 'done':
                terminal = ('done', payload)
                break
            elif kind == 'fatal':
                terminal = ('fatal', payload)
                break

        # 强制先绘制刚收到的结果和进度，再弹出完成对话框或被其他窗口遮挡。
        try:
            self.update_idletasks()
        except tk.TclError:
            return

        if terminal is not None:
            if terminal[0] == 'done':
                self._finish_sending(terminal[1])
            else:
                self._finish_sending([], fatal=str(terminal[1]))
            try:
                self.update_idletasks()
            except tk.TclError:
                pass
            return

        if self._sending:
            self._poll_after_id = self.after(POLL_INTERVAL_MS, self._poll_results)

    def _cancel_poll(self):
        after_id, self._poll_after_id = self._poll_after_id, None
        if after_id is not None:
            try:
                self.after_cancel(after_id)
            except tk.TclError:
                pass

    def _handle_result(self, result):
        self._result_counts[result.status] = self._result_counts.get(result.status, 0) + 1
        if result.uncertain:
            self._result_counts['uncertain'] = self._result_counts.get('uncertain', 0) + 1
        name = result.name or '（无姓名）'
        mail = mask_email(result.recipient)
        if result.status == STATUS_SUCCESS:
            text = f"第 {result.row_number} 行 {name} <{mail}> 发送成功"
        elif result.status == STATUS_SKIPPED:
            text = f"第 {result.row_number} 行 {name} <{mail}> 已跳过：{result.detail}"
        elif result.uncertain:
            text = f"第 {result.row_number} 行 {name} <{mail}> 结果不确定：{result.detail}"
        else:
            text = f"第 {result.row_number} 行 {name} <{mail}> 发送失败：{result.detail}"
        self._append_log(text)
        if self._sending:
            self._set_send_status("正在发送：" + self._sending_progress())

    def _finish_sending(self, results, fatal=None):
        self._cancel_poll()
        test_mode = self._is_test_batch
        self._sending = False
        self._is_test_batch = False
        self._worker = None
        self.send_button.config(state=tk.NORMAL, text='发送工资条')
        if fatal:
            self._append_log("发送中断：" + fatal)
            self._set_send_status("发送异常，请查看弹窗和日志")
            messagebox.showerror("发送异常", fatal, parent=self)
            return
        counts = self._result_counts
        prefix = "测试发送" if test_mode else "发送"
        summary = (f"{prefix}完成：成功 {counts.get(STATUS_SUCCESS, 0)} 封，"
                   f"失败 {counts.get(STATUS_FAILED, 0)} 封，"
                   f"跳过 {counts.get(STATUS_SKIPPED, 0)} 行。")
        if counts.get('uncertain', 0):
            summary += (f"\n其中 {counts['uncertain']} 封发送结果不确定，"
                        "请到发件箱人工核对，不要直接重发。")
        self._append_log(summary)
        self._set_send_status(f"{prefix}完成：" + self._sending_progress())
        if counts.get(STATUS_FAILED, 0) or counts.get(STATUS_SKIPPED, 0):
            messagebox.showwarning(
                f"{prefix}完成", summary + "\n\n逐人明细见“发送结果”区域和当日日志文件。",
                parent=self,
            )
        else:
            messagebox.showinfo(f"{prefix}完成", summary, parent=self)

    def _append_log(self, message):
        clean = str(message).replace('\r', ' ').replace('\n', ' ')
        self.log_data_text.insert(tk.END, f"{get_current_time()} {clean}\n")
        self.log_data_text.see(tk.END)
        try:
            line_count = int(self.log_data_text.index('end-1c').split('.')[0])
            if line_count > MAX_UI_LOG_LINES:
                self.log_data_text.delete('1.0', f'{line_count - MAX_UI_LOG_LINES + 1}.0')
        except (tk.TclError, ValueError):
            pass

    def _on_close(self):
        if self._sending:
            messagebox.showwarning(
                "正在发送",
                "邮件正在发送，请等待本批发送完成后再关闭窗口。\n" + self._sending_progress(),
                parent=self,
            )
            return
        self.destroy()

    def destroy(self):
        self._cancel_poll()
        super().destroy()

    def show_about_author(self):
        messagebox.showinfo('关于', '工资条发送工具.\n\rzlj20@163.com\n\r' + self.VER, parent=self)


def gui_start():
    app = WindowsMain()
    app.mainloop()


if __name__ == '__main__':
    gui_start()

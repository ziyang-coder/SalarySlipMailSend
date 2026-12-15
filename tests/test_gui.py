# encoding: utf-8
import os
import queue
import sys
import tempfile
import threading
import time
import tkinter as tk
import unittest
from types import SimpleNamespace
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'src'))

from openpyxl import Workbook

import config_unit
import main_form
from loadexcel import SendResult


def write_xlsx(path, rows):
    workbook = Workbook()
    sheet = workbook.active
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    workbook.close()


class GuiSmokeTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.config_path = os.path.join(self.tmp.name, 'mail.ini')
        self.log_dir = os.path.join(self.tmp.name, 'logs')
        for key, value in {
            'mail_sender': 'sender@example.com',
            'sign1': '默认签名一',
            'sign2': '默认签名二',
        }.items():
            config_unit.set_config(self.config_path, 'send', key, value)
        self.xlsx = os.path.join(self.tmp.name, 'payroll.xlsx')
        write_xlsx(self.xlsx, [
            ['序号', '姓名', '基本工资', '邮箱'],
            [1, '张三', 8000, 'zhangsan@example.com'],
            [2, '李四', 7000, 'lisi@example.com'],
        ])
        self.patches = [
            mock.patch.object(main_form, 'init_file'),
            mock.patch.object(main_form, 'get_config_filename', return_value=self.config_path),
            mock.patch.object(main_form, 'get_log_path', return_value=self.log_dir),
        ]
        for patcher in self.patches:
            patcher.start()
            self.addCleanup(patcher.stop)
        try:
            self.app = main_form.WindowsMain(show=False)
        except tk.TclError as exc:
            self.skipTest('当前环境无法创建 Tk 窗口：' + str(exc))
        self.addCleanup(self.app.destroy)

    def test_signatures_load_into_correct_attributes(self):
        self.assertEqual(self.app.entry_mailsign1.get(), '默认签名一')
        self.assertEqual(self.app.entry_mailsign2.get(), '默认签名二')
        self.assertEqual(self.app.mailsender_label.cget('text'), 'sender@example.com')
        self.assertEqual(self.app.entry_excel.get(), '')

    def _menu_command_indexes(self):
        indexes = {}
        for index in range(self.app.menu_file.index('end') + 1):
            if self.app.menu_file.type(index) == 'command':
                indexes[self.app.menu_file.entrycget(index, 'label')] = index
        return indexes

    def test_file_menu_opens_config_and_log_directory(self):
        indexes = self._menu_command_indexes()
        self.assertIn('打开配置文件', indexes)
        self.assertIn('打开日志目录', indexes)
        self.assertIn('测试发送（仅 1 封至测试邮箱）', indexes)

        with mock.patch.object(main_form, 'init_file') as init_file, \
                mock.patch.object(main_form, 'open_local_path') as opener:
            self.app.menu_file.invoke(indexes['打开配置文件'])
        init_file.assert_called_once_with()
        opener.assert_called_once_with(self.config_path)

        log_dir = self.log_dir
        with mock.patch.object(main_form, 'init_file'), \
                mock.patch.object(main_form, 'get_log_path', return_value=log_dir), \
                mock.patch.object(main_form, 'open_local_path') as opener:
            self.app.menu_file.invoke(indexes['打开日志目录'])
        opener.assert_called_once_with(log_dir)

    def test_open_resource_error_is_reported(self):
        with mock.patch.object(main_form, 'init_file'), \
                mock.patch.object(main_form, 'open_local_path', side_effect=OSError('boom')), \
                mock.patch.object(main_form.messagebox, 'showerror') as showerror:
            self.app.open_config_file()
        showerror.assert_called_once()
        self.assertIn('boom', showerror.call_args.args[1])

    def test_choose_excel_updates_entry_and_preview(self):
        with mock.patch.object(main_form, 'askopenfilename', return_value=self.xlsx):
            self.app.choose_excel()
        self.assertEqual(self.app.entry_excel.get(), self.xlsx)
        preview = self.app.data_text.get('1.0', tk.END)
        self.assertIn('张三', preview)
        self.assertIn('zhangsan@example.com', preview)
        self.assertIn('李四', preview)

    def test_choose_excel_bad_file_clears_old_preview(self):
        with mock.patch.object(main_form, 'askopenfilename', return_value=self.xlsx):
            self.app.choose_excel()
        bad = os.path.join(self.tmp.name, 'bad.xlsx')
        with open(bad, 'wb') as fp:
            fp.write(b'not an excel workbook')
        with mock.patch.object(main_form, 'askopenfilename', return_value=bad), \
                mock.patch.object(main_form.messagebox, 'showerror') as error:
            self.app.choose_excel()
        error.assert_called_once()
        self.assertEqual(self.app.entry_excel.get(), bad)
        self.assertEqual(self.app.data_text.get('1.0', tk.END).strip(), '')
        self.assertFalse(self.app._sending)

    def test_cancel_confirmation_does_not_start_thread(self):
        self.app.entry_excel.insert(0, self.xlsx)
        fake_settings = SimpleNamespace(sender='sender@example.com')
        with mock.patch.object(main_form, 'load_settings', return_value=fake_settings), \
                mock.patch.object(main_form.messagebox, 'askyesno', return_value=False) as ask, \
                mock.patch.object(main_form.threading, 'Thread') as thread_class:
            self.app.send_salary_mail()
        ask.assert_called_once()
        thread_class.assert_not_called()
        self.assertFalse(self.app._sending)
        self.assertEqual(str(self.app.send_button.cget('state')), 'normal')

    def test_missing_selection_and_missing_file_explain_reason(self):
        with mock.patch.object(main_form.messagebox, 'showerror') as error:
            self.app.send_salary_mail()
        error.assert_called_once()
        self.assertIn('尚未选择工资表', error.call_args.args[1])

        missing = os.path.join(self.tmp.name, 'does-not-exist.xlsx')
        self.app.entry_excel.insert(0, missing)
        with mock.patch.object(main_form.messagebox, 'showerror') as error:
            self.app.send_salary_mail()
        error.assert_called_once()
        self.assertEqual(error.call_args.args[0], '无法发送：工资表文件不存在')
        self.assertIn('找不到工资表文件', error.call_args.args[1])
        self.assertIn(missing, error.call_args.args[1])
        self.assertFalse(self.app._sending)

    def test_invalid_mail_config_explains_reason(self):
        self.app.entry_excel.insert(0, self.xlsx)
        with mock.patch.object(main_form.messagebox, 'showerror') as error:
            self.app.send_salary_mail()
        error.assert_called_once()
        self.assertEqual(error.call_args.args[0], '无法发送：邮件配置有误')
        self.assertIn('mail_pass', error.call_args.args[1])
        self.assertFalse(self.app._sending)

    def test_unexpected_exception_is_shown_and_logged(self):
        self.app.entry_excel.insert(0, self.xlsx)
        with mock.patch.object(main_form, 'load_settings', side_effect=RuntimeError('boom unexpected')), \
                mock.patch.object(main_form.messagebox, 'showerror') as error:
            self.app.send_salary_mail()
        error.assert_called_once()
        self.assertEqual(error.call_args.args[0], '操作异常')
        self.assertIn('RuntimeError: boom unexpected', error.call_args.args[1])
        error_log = os.path.join(self.log_dir, 'ui-errors.log')
        self.assertTrue(os.path.isfile(error_log))
        with open(error_log, 'r', encoding='utf-8') as fp:
            text = fp.read()
        self.assertIn('boom unexpected', text)
        self.assertIn('RuntimeError', text)
        self.assertFalse(self.app._sending)

    def test_callback_exception_is_shown_and_logged(self):
        boom = RuntimeError('callback boom')
        with mock.patch.object(main_form.messagebox, 'showerror') as error:
            self.app.report_callback_exception(RuntimeError, boom, None)
        error.assert_called_once()
        self.assertIn('callback boom', error.call_args.args[1])
        error_log = os.path.join(self.log_dir, 'ui-errors.log')
        self.assertTrue(os.path.isfile(error_log))
        with open(error_log, 'r', encoding='utf-8') as fp:
            self.assertIn('callback boom', fp.read())

    def test_click_while_sending_explains_current_progress(self):
        self.app._sending = True
        self.app._batch_total = 3
        self.app._result_counts = {'success': 1, 'failed': 0, 'skipped': 0, 'uncertain': 0}
        worker = mock.Mock()
        worker.is_alive.return_value = True
        self.app._worker = worker
        with mock.patch.object(main_form.messagebox, 'showinfo') as info, \
                mock.patch.object(main_form.threading, 'Thread') as thread_class:
            self.app.send_salary_mail()
        info.assert_called_once()
        self.assertEqual(info.call_args.args[0], '正在发送中')
        self.assertIn('已处理 1/3 封', info.call_args.args[1])
        self.assertIn('成功 1', info.call_args.args[1])
        thread_class.assert_not_called()

    def test_dead_worker_is_recovered_with_explanation(self):
        self.app._sending = True
        self.app._batch_total = 2
        self.app._result_counts = {'success': 1, 'failed': 0, 'skipped': 0, 'uncertain': 0}
        self.app._outbox = queue.Queue()
        self.app._worker = mock.Mock()
        self.app._worker.is_alive.return_value = False
        self.app.send_button.config(text='发送中...')
        with mock.patch.object(main_form.messagebox, 'showerror') as error:
            self.app.send_salary_mail()
        error.assert_called_once()
        self.assertEqual(error.call_args.args[0], '发送线程异常退出')
        self.assertIn('已处理 1/2 封', error.call_args.args[1])
        self.assertFalse(self.app._sending)
        self.assertEqual(str(self.app.send_button.cget('state')), 'normal')
        self.assertEqual(self.app.send_button.cget('text'), '发送工资条')

    def test_send_button_remains_clickable_during_send(self):
        self.app.entry_excel.insert(0, self.xlsx)
        fake_settings = SimpleNamespace(sender='sender@example.com')
        fake_thread = mock.Mock()
        fake_thread.is_alive.return_value = True
        with mock.patch.object(main_form, 'load_settings', return_value=fake_settings), \
                mock.patch.object(main_form.messagebox, 'askyesno', return_value=True), \
                mock.patch.object(main_form.threading, 'Thread', return_value=fake_thread), \
                mock.patch.object(self.app, 'after') as after:
            self.app.send_salary_mail()
        fake_thread.start.assert_called_once()
        after.assert_called_once()
        self.assertTrue(self.app._sending)
        self.assertEqual(self.app._batch_total, 2)
        self.assertEqual(str(self.app.send_button.cget('state')), 'normal')
        self.assertEqual(self.app.send_button.cget('text'), '发送中...')
        self.app._sending = False

    def test_test_send_only_sends_one_mail_to_test_recipient(self):
        self.app.entry_excel.insert(0, self.xlsx)
        entries = main_form.load_payroll(self.xlsx)
        self.assertGreater(len(entries), 1)
        self.assertNotEqual(entries[0].recipient, 'zhulj@pde.com.cn')
        fake_settings = SimpleNamespace(
            sender='sender@example.com',
            test_recipient='zhulj@pde.com.cn',
            tls_description='TLS 证书指纹固定',
        )
        fake_thread = mock.Mock()
        with mock.patch.object(main_form, 'load_payroll', return_value=entries), \
                mock.patch.object(main_form, 'load_settings', return_value=fake_settings), \
                mock.patch.object(main_form.messagebox, 'askyesno', return_value=True) as ask, \
                mock.patch.object(main_form.threading, 'Thread', return_value=fake_thread) as thread_class, \
                mock.patch.object(self.app, 'after') as after:
            self.app.send_test_mail()

        self.assertEqual(self.app.test_button.cget('text'), '测试发送')
        thread_class.assert_called_once()
        sent_entries, subject_head, sign1, sign2, settings_arg = thread_class.call_args.kwargs['args']
        self.assertEqual(len(sent_entries), 1)
        self.assertEqual(sent_entries[0].recipient, 'zhulj@pde.com.cn')
        self.assertTrue(subject_head.startswith('【测试】'))
        self.assertIs(settings_arg, fake_settings)
        fake_thread.start.assert_called_once()
        after.assert_called_once()
        self.assertTrue(self.app._sending)
        self.assertTrue(self.app._is_test_batch)
        self.assertEqual(self.app._batch_total, 1)

        confirm = ask.call_args.args[1]
        self.assertIn('只会发送 1 封邮件到：zhulj@pde.com.cn', confirm)
        self.assertIn('不会发送给工资表中的任何其他收件人', confirm)
        self.assertIn('TLS 证书指纹固定', confirm)
        self.app._sending = False
        self.app._is_test_batch = False

    def test_progress_is_visible_while_background_worker_is_still_running(self):
        release = threading.Event()

        def slow_send(entries, subject, sign1, sign2, settings, progress=None, **_kwargs):
            first = SendResult(2, '张三', 'zhangsan@example.com', 'success')
            progress(first)
            release.wait(3)
            second = SendResult(3, '李四', 'lisi@example.com', 'success')
            progress(second)
            return [first, second]

        self.app.entry_excel.insert(0, self.xlsx)
        fake_settings = SimpleNamespace(sender='sender@example.com')
        try:
            with mock.patch.object(main_form, 'load_settings', return_value=fake_settings), \
                    mock.patch.object(main_form.messagebox, 'askyesno', return_value=True), \
                    mock.patch.object(main_form, 'send_payroll', side_effect=slow_send), \
                    mock.patch.object(main_form.messagebox, 'showinfo'), \
                    mock.patch.object(main_form.messagebox, 'showwarning'):
                self.app.send_salary_mail()
                deadline = time.time() + 3
                saw_first = False
                while time.time() < deadline:
                    self.app.update()
                    log = self.app.log_data_text.get('1.0', tk.END)
                    if '张三' in log and '发送成功' in log and self.app._sending:
                        saw_first = True
                        break
                    time.sleep(0.01)
                self.assertTrue(saw_first, '后台仍在发送时应已看到第一条成功结果')
                self.assertIn('正在发送', self.app.status_var.get())
                self.assertIn('已处理 1/2', self.app.status_var.get())
                self.assertIn('成功 1', self.app.status_var.get())
                self.assertIn(main_form.APP_VERSION, self.app.title())
                self.assertNotIn('李四', self.app.log_data_text.get('1.0', tk.END))

                release.set()
                deadline = time.time() + 3
                while self.app._sending and time.time() < deadline:
                    self.app.update()
                    time.sleep(0.01)
                self.assertFalse(self.app._sending)
                self.assertIn('发送完成', self.app.status_var.get())
                self.assertIn('已处理 2/2', self.app.status_var.get())
                self.assertIn('李四', self.app.log_data_text.get('1.0', tk.END))
        finally:
            release.set()
            deadline = time.time() + 2
            while self.app._sending and time.time() < deadline:
                try:
                    self.app.update()
                except tk.TclError:
                    break
                time.sleep(0.01)

    def test_result_handler_error_does_not_stop_refresh(self):
        self.app._sending = True
        self.app._batch_total = 1
        self.app._result_counts = {'success': 0, 'failed': 0, 'skipped': 0, 'uncertain': 0}
        self.app._outbox = queue.Queue()
        self.app._outbox.put(('result', SendResult(2, '张三', 'zhangsan@example.com', 'success')))
        self.app._outbox.put(('done', []))
        with mock.patch.object(self.app, '_handle_result', side_effect=RuntimeError('render failed')), \
                mock.patch.object(main_form.messagebox, 'showerror') as error, \
                mock.patch.object(main_form.messagebox, 'showinfo') as info:
            self.app._poll_results()
        error.assert_called_once()
        self.assertIn('render failed', error.call_args.args[1])
        info.assert_called_once()
        self.assertFalse(self.app._sending)
        self.assertEqual(str(self.app.send_button.cget('state')), 'normal')

    def test_worker_results_update_counts_and_finish_state(self):
        results = [
            SendResult(2, '张三', 'zhangsan@example.com', 'success'),
            SendResult(3, '李四', 'lisi@example.com', 'failed', '模拟失败', uncertain=True),
            SendResult(4, '王五', 'bad-address', 'skipped', '邮箱格式无效'),
        ]

        def fake_send(entries, subject, sign1, sign2, settings, progress=None, **_kwargs):
            for result in results:
                progress(result)
            return results

        self.app._sending = True
        self.app._outbox = queue.Queue()
        self.app._result_counts = {'success': 0, 'failed': 0, 'skipped': 0, 'uncertain': 0}
        self.app.send_button.config(state=tk.DISABLED, text='发送中...')
        with mock.patch.object(main_form, 'send_payroll', side_effect=fake_send), \
                mock.patch.object(main_form.messagebox, 'showwarning') as warning, \
                mock.patch.object(main_form.messagebox, 'showinfo') as info:
            self.app._send_worker([], '主题', '签名一', '签名二', SimpleNamespace())
            self.app._poll_results()

        self.assertFalse(self.app._sending)
        self.assertEqual(self.app._result_counts,
                         {'success': 1, 'failed': 1, 'skipped': 1, 'uncertain': 1})
        self.assertEqual(str(self.app.send_button.cget('state')), 'normal')
        warning.assert_called_once()
        info.assert_not_called()
        log = self.app.log_data_text.get('1.0', tk.END)
        self.assertIn('发送成功', log)
        self.assertIn('结果不确定', log)
        self.assertIn('已跳过', log)
        self.assertIn('发送完成', log)

    def test_close_is_blocked_while_sending(self):
        self.app._sending = True
        with mock.patch.object(main_form.messagebox, 'showwarning') as warning, \
                mock.patch.object(self.app, 'destroy') as destroy:
            self.app._on_close()
        warning.assert_called_once()
        destroy.assert_not_called()


if __name__ == '__main__':
    unittest.main()

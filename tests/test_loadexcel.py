# encoding: utf-8
import datetime
import os
import sys
import tempfile
import unittest
from decimal import Decimal
from types import SimpleNamespace

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'src'))

from openpyxl import Workbook

import loadexcel
from sendmail import MailSendError


def write_xlsx(path, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = '工资表'
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    workbook.close()


class ExcelTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.xlsx = os.path.join(self.tmp.name, 'payroll.xlsx')
        write_xlsx(self.xlsx, [
            ['序号', '姓名', '基本工资', '绩效', '邮箱'],
            [1, '张三', 10000, 500, 'zhangsan@example.com'],
            [2, '李四', 9000.5, 0, 'lisi@example.com'],
            [None, None, None, None, None],
            [3, '王五', 8000, None, 'not-an-email'],
            [4, '赵六', 7000, 100, None],
        ])

    def test_load_payroll_skips_blank_rows_and_marks_bad_recipients(self):
        entries = loadexcel.load_payroll(self.xlsx)
        self.assertEqual(len(entries), 4)
        first = entries[0]
        self.assertEqual(first.row_number, 2)
        self.assertEqual(first.name, '张三')
        self.assertEqual(first.recipient, 'zhangsan@example.com')
        self.assertEqual(first.error, '')
        self.assertEqual(first.fields, (
            ('姓名', '张三'),
            ('基本工资', '10000.00'),
            ('绩效', '500.00'),
        ))

        self.assertEqual(entries[1].row_number, 3)
        self.assertEqual(entries[1].fields[2], ('绩效', '0.00'))
        self.assertEqual(entries[2].row_number, 5)
        self.assertEqual(entries[2].error, '邮箱格式无效')
        self.assertEqual(entries[3].row_number, 6)
        self.assertEqual(entries[3].error, '邮箱为空')

    def test_preview_contains_headers_and_all_nonblank_rows(self):
        names, mails = loadexcel.load_user_mail(self.xlsx)
        self.assertEqual(names[0], '姓名')
        self.assertEqual(mails[0], '邮箱')
        self.assertEqual(names[1:], ['张三', '李四', '王五', '赵六'])
        self.assertEqual(mails[1:],
                         ['zhangsan@example.com', 'lisi@example.com', 'not-an-email', ''])

    def test_numeric_header_and_name_do_not_raise_type_error(self):
        path = os.path.join(self.tmp.name, 'numeric.xlsx')
        write_xlsx(path, [
            ['序号', 2026, '基本工资', '邮箱'],
            [1, 1001, 8000, 'a@example.com'],
        ])
        entries = loadexcel.load_payroll(path)
        self.assertEqual(entries[0].name, '1001.00')
        self.assertEqual(entries[0].fields[0], ('2026', '1001.00'))
        self.assertEqual(entries[0].fields[1], ('基本工资', '8000.00'))

    def test_value_formatting(self):
        self.assertEqual(loadexcel.format_cell_value(Decimal('1234.5')), '1234.50')
        self.assertEqual(loadexcel.format_cell_value(1.5), '1.50')
        self.assertEqual(loadexcel.format_cell_value(True), '是')
        self.assertEqual(loadexcel.format_cell_value(datetime.date(2026, 1, 2)), '2026-01-02')
        self.assertEqual(
            loadexcel.format_cell_value(datetime.datetime(2026, 1, 2, 3, 4, 5)),
            '2026-01-02 03:04:05',
        )
        self.assertEqual(loadexcel.format_cell_value(None), '')

    def test_invalid_email_validation(self):
        for value in ('a@example.com', 'first.last+tag@sub.example.cn', '用户@例子.测试'):
            self.assertTrue(loadexcel.is_valid_email(value), value)
        for value in ('', 'not-an-email', 'a@@b.com', 'a b@example.com',
                      'a@example.com\r\nBcc: x@example.com', 'a@example.com,b@example.com',
                      '.a@example.com', 'a@.example.com'):
            self.assertFalse(loadexcel.is_valid_email(value), repr(value))

    def test_bad_workbook_shapes_produce_friendly_errors(self):
        cases = [
            ('two_columns.xlsx', [['姓名', '邮箱'], ['张三', 'a@example.com']], '列数不足'),
            ('header_only.xlsx', [['序号', '姓名', '基本工资', '邮箱']], '只有表头'),
            ('blank_first.xlsx', [[None, None, None, None],
                                  ['序号', '姓名', '基本工资', '邮箱'],
                                  [1, '张三', 100, 'a@example.com']], '第 1 行必须是表头'),
        ]
        for filename, rows, expected in cases:
            path = os.path.join(self.tmp.name, filename)
            write_xlsx(path, rows)
            with self.assertRaises(loadexcel.PayrollError) as context:
                loadexcel.load_payroll(path)
            self.assertIn(expected, str(context.exception), filename)

        with self.assertRaises(loadexcel.PayrollError):
            loadexcel.load_payroll(os.path.join(self.tmp.name, 'missing.xlsx'))
        unsupported = os.path.join(self.tmp.name, 'data.csv')
        open(unsupported, 'w', encoding='utf-8').close()
        with self.assertRaises(loadexcel.PayrollError):
            loadexcel.load_payroll(unsupported)

    def test_xls_reader_if_xlwt_is_installed(self):
        try:
            import xlwt
        except ImportError:
            self.skipTest('可选开发依赖 xlwt 未安装，跳过 .xls 生成测试')
        path = os.path.join(self.tmp.name, 'payroll.xls')
        workbook = xlwt.Workbook()
        sheet = workbook.add_sheet('工资表')
        rows = [
            ['序号', '姓名', '基本工资', '邮箱'],
            [1, '张三', 8000, 'zhangsan@example.com'],
            [2, '李四', 9000.5, 'lisi@example.com'],
        ]
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                sheet.write(r, c, value)
        workbook.save(path)
        entries = loadexcel.load_payroll(path)
        self.assertEqual(len(entries), 2)
        self.assertEqual(entries[0].name, '张三')
        self.assertEqual(entries[0].fields[1], ('基本工资', '8000.00'))
        self.assertEqual(entries[1].recipient, 'lisi@example.com')


class RecordingMailer:
    last = None

    def __init__(self, settings):
        self.settings = settings
        self.sent = []
        self.closed = False
        RecordingMailer.last = self

    def send(self, recipient, subject, content):
        if recipient == 'uncertain@example.com':
            raise MailSendError('模拟连接中断，结果不确定', uncertain=True)
        self.sent.append((recipient, subject, content))

    def close(self):
        self.closed = True


class SendPayrollTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.log_path = os.path.join(self.tmp.name, 'logs', 'send.log')
        self.settings = SimpleNamespace(sender='sender@example.com')

    def test_results_escaping_skip_failure_and_masked_log(self):
        entries = (
            loadexcel.PayrollEntry(2, '张三\n', (('姓名', '张三'), ('绩效', '<b>900</b>')), 'a@example.com'),
            loadexcel.PayrollEntry(3, '李四', (('姓名', '李四'),), 'b@example.com', '邮箱格式无效'),
            loadexcel.PayrollEntry(4, '王五', (('姓名', '王五'),), 'uncertain@example.com'),
        )
        progress = []
        results = loadexcel.send_payroll(
            entries, '202611工资条-', '<i>签名一</i>', '签名二', self.settings,
            progress=progress.append, log_filename=self.log_path,
            mailer_factory=RecordingMailer,
        )
        self.assertEqual([r.status for r in results],
                         [loadexcel.STATUS_SUCCESS, loadexcel.STATUS_SKIPPED, loadexcel.STATUS_FAILED])
        self.assertTrue(results[2].uncertain)
        self.assertEqual(progress, results)

        mailer = RecordingMailer.last
        self.assertTrue(mailer.closed)
        self.assertEqual(len(mailer.sent), 1)
        recipient, subject, content = mailer.sent[0]
        self.assertEqual(recipient, 'a@example.com')
        self.assertEqual(subject, '202611工资条-张三')
        self.assertIn('&lt;b&gt;900&lt;/b&gt;', content)
        self.assertNotIn('<b>900</b>', content)
        self.assertIn('&lt;i&gt;签名一&lt;/i&gt;', content)
        self.assertNotIn('<i>签名一</i>', content)

        with open(self.log_path, 'r', encoding='utf-8') as fp:
            log = fp.read()
        self.assertIn('[发送成功]', log)
        self.assertIn('[发送失败]', log)
        self.assertIn('[已跳过]', log)
        self.assertIn('a***@example.com', log)
        self.assertNotIn('a@example.com', log)
        self.assertNotIn('uncertain@example.com', log)

    def test_progress_callback_failure_does_not_stop_sending(self):
        entries = (
            loadexcel.PayrollEntry(2, '张三', (('姓名', '张三'),), 'a@example.com'),
            loadexcel.PayrollEntry(3, '李四', (('姓名', '李四'),), 'b@example.com'),
        )

        def broken_progress(_result):
            raise RuntimeError('界面回调坏了')

        results = loadexcel.send_payroll(
            entries, '主题-', '签名', '签名', self.settings,
            progress=broken_progress, log_filename=self.log_path,
            mailer_factory=RecordingMailer,
        )
        self.assertEqual([r.status for r in results], [loadexcel.STATUS_SUCCESS] * 2)
        self.assertEqual(len(RecordingMailer.last.sent), 2)


if __name__ == '__main__':
    unittest.main()

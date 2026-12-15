# encoding: utf-8
import os
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'src'))

from makecontent import build_salary_html, sanitize_subject


class MakeContentTests(unittest.TestCase):
    def test_cell_and_signature_text_is_html_escaped(self):
        result = build_salary_html(
            [('姓名', '<b>张三 & 李四</b>'),
             ('备注', '第一行\n第二行')],
            '<script>alert(1)</script>',
            '签名 "二"',
        )
        self.assertIn('&lt;b&gt;张三 &amp; 李四&lt;/b&gt;', result)
        self.assertNotIn('<script>', result)
        self.assertIn('&lt;script&gt;alert(1)&lt;/script&gt;', result)
        self.assertIn('第一行<br>', result)
        self.assertIn('签名 &quot;二&quot;', result)
        self.assertIn('<!DOCTYPE html>', result)
        self.assertIn("charset='utf-8'", result)

    def test_subject_control_characters_are_removed(self):
        subject = sanitize_subject('202611工资条-张三\r\nBcc: evil@example.com\x00')
        self.assertNotIn('\r', subject)
        self.assertNotIn('\n', subject)
        self.assertNotIn('\x00', subject)
        self.assertIn('202611工资条-张三', subject)


if __name__ == '__main__':
    unittest.main()

# encoding: utf-8
import os
import stat
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'src'))

import config_unit
import workspace


class WorkspaceTests(unittest.TestCase):
    def test_init_file_creates_template_and_log_directory(self):
        with tempfile.TemporaryDirectory() as tmp:
            with mock.patch.object(workspace, 'get_workspace_path', return_value=tmp):
                workspace.init_file()
                config_path = os.path.join(tmp, 'conf', 'mail.ini')
                self.assertTrue(os.path.isfile(config_path))
                self.assertTrue(os.path.isdir(os.path.join(tmp, 'log')))
                with open(config_path, 'r', encoding='utf-8') as fp:
                    content = fp.read()
                for expected in (
                    '[send]', 'mail_host = mail.pde.com.cn', 'mail_security = ssl',
                    'mail_port = 465', 'mail_user = zhulj@pde.com.cn',
                    'mail_ssl_verify = true',
                    'mail_ssl_fingerprint = 3c34740b205540fb15eeb961dc1416d9184ec8717a0896690b61f206e438df74',
                    'test_recipient = zhulj@pde.com.cn',
                    'mail_pass =', 'mail_sender = gongzitiao@pde.com.cn',
                    'sign1 =', 'sign2 =',
                ):
                    self.assertIn(expected, content)
                if os.name != 'nt':
                    mode = stat.S_IMODE(os.stat(config_path).st_mode)
                    self.assertEqual(mode, 0o600)

    def test_empty_old_config_gets_template_but_existing_values_are_kept(self):
        with tempfile.TemporaryDirectory() as tmp:
            with mock.patch.object(workspace, 'get_workspace_path', return_value=tmp):
                os.makedirs(os.path.join(tmp, 'conf'))
                config_path = os.path.join(tmp, 'conf', 'mail.ini')
                open(config_path, 'w', encoding='utf-8').close()
                workspace.init_file()
                with open(config_path, 'r', encoding='utf-8') as fp:
                    self.assertIn('mail_security = ssl', fp.read())

                original = '[send]\nmail_host = smtp.office.example\nsign1 = 原签名\n'
                with open(config_path, 'w', encoding='utf-8') as fp:
                    fp.write(original)
                workspace.init_file()
                with open(config_path, 'r', encoding='utf-8') as fp:
                    self.assertEqual(fp.read(), original)


class ConfigTests(unittest.TestCase):
    def test_utf8_and_percent_roundtrip_after_rewrite(self):
        with tempfile.TemporaryDirectory() as tmp:
            config_path = os.path.join(tmp, 'mail.ini')
            config_unit.set_config(config_path, 'send', 'mail_pass', 'ab%cd授权码')
            config_unit.set_config(config_path, 'send', 'sign1', '工资条内容保密')
            self.assertEqual(config_unit.get_config(config_path, 'send', 'mail_pass'), 'ab%cd授权码')
            self.assertEqual(config_unit.get_config(config_path, 'send', 'sign1'), '工资条内容保密')

            # 触发缺失项补齐和整体重写，验证中文仍以 UTF-8 保存。
            self.assertEqual(config_unit.get_config(config_path, 'send', 'sign2', '补充签名'), '补充签名')
            with open(config_path, 'rb') as fp:
                raw = fp.read()
            self.assertIn('授权码'.encode('utf-8'), raw)
            raw.decode('utf-8')
            self.assertEqual(config_unit.get_config(config_path, 'send', 'sign1'), '工资条内容保密')
            self.assertEqual(config_unit.get_config(config_path, 'send', 'sign2'), '补充签名')

    def test_missing_section_is_created(self):
        with tempfile.TemporaryDirectory() as tmp:
            config_path = os.path.join(tmp, 'conf', 'mail.ini')
            self.assertEqual(config_unit.get_config(config_path, 'send', 'mail_host'), '')
            self.assertTrue(os.path.isfile(config_path))
            with open(config_path, 'r', encoding='utf-8') as fp:
                self.assertIn('[send]', fp.read())

    def test_utf8_bom_config_from_notepad_is_readable(self):
        with tempfile.TemporaryDirectory() as tmp:
            config_path = os.path.join(tmp, 'mail.ini')
            config_unit.set_config(config_path, 'send', 'sign1', '中文签名')
            with open(config_path, 'r', encoding='utf-8') as fp:
                content = fp.read()
            with open(config_path, 'w', encoding='utf-8-sig', newline='') as fp:
                fp.write(content)
            self.assertEqual(config_unit.get_config(config_path, 'send', 'sign1'), '中文签名')


if __name__ == '__main__':
    unittest.main()

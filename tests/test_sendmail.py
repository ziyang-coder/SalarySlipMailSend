# encoding: utf-8
import email
import hashlib
import os
import smtplib
import ssl
import sys
import tempfile
import unittest
from dataclasses import replace
from email.header import decode_header
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'src'))

import config_unit
import sendmail
from sendmail import MailConfigError, MailSendError, MailSender, MailSettings, load_settings


def decode_mime_header(value):
    parts = []
    for item, charset in decode_header(value):
        if isinstance(item, bytes):
            parts.append(item.decode(charset or 'utf-8'))
        else:
            parts.append(item)
    return ''.join(parts)


class FakeSMTP:
    def __init__(self, host, port, timeout=None, context=None, state=None):
        self.host = host
        self.port = port
        self.timeout = timeout
        self.context = context
        self.state = state if state is not None else {}
        self.events = []
        self.login_calls = []
        self.sendmail_calls = []
        self.starttls_contexts = []
        self.quit_count = 0
        self.close_count = 0
        if self.state.get('peer_cert_der') is not None:
            cert_der = self.state['peer_cert_der']

            class FakeSocket:
                def getpeercert(self, binary_form=False):
                    return cert_der if binary_form else {}

            self.sock = FakeSocket()

    def ehlo(self):
        self.events.append('ehlo')
        return 250, b'ok'

    def starttls(self, context=None):
        self.events.append('starttls')
        self.starttls_contexts.append(context)
        return 220, b'ready'

    def login(self, user, password):
        self.events.append('login')
        self.login_calls.append((user, password))
        if self.state.get('login_failures', 0) > 0:
            self.state['login_failures'] -= 1
            raise self.state.get('login_failure_exc', smtplib.SMTPServerDisconnected('login lost'))
        if self.state.get('login_exception') is not None:
            raise self.state['login_exception']

    def sendmail(self, from_addr, to_addrs, msg):
        self.events.append('sendmail')
        self.sendmail_calls.append((from_addr, list(to_addrs), msg))
        actions = self.state.setdefault('send_actions', [])
        if actions:
            action = actions.pop(0)
            if isinstance(action, BaseException):
                raise action
        return {}

    def quit(self):
        self.events.append('quit')
        self.quit_count += 1
        return 221, b'bye'

    def close(self):
        self.events.append('close')
        self.close_count += 1


def make_factory(state):
    instances = []

    def factory(host, port, timeout=None, context=None):
        instance = FakeSMTP(host, port, timeout, context, state)
        instances.append(instance)
        return instance

    return factory, instances


def write_config(path, **overrides):
    values = {
        'mail_host': 'smtp.test.example',
        'mail_user': 'user@test.example',
        'mail_pass': 'p%ss中文授权码',
        'mail_sender': 'user@test.example',
        'mail_sender_name': '人事专员',
        'mail_security': 'ssl',
        'mail_port': '465',
        'mail_timeout': '30',
    }
    values.update(overrides)
    for key, value in values.items():
        config_unit.set_config(path, 'send', key, value)


class LoadSettingsTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.config_path = os.path.join(self.tmp.name, 'mail.ini')

    def test_valid_settings_include_percent_password_and_defaults(self):
        write_config(self.config_path)
        settings = load_settings(self.config_path)
        self.assertEqual(settings.host, 'smtp.test.example')
        self.assertEqual(settings.port, 465)
        self.assertEqual(settings.security, 'ssl')
        self.assertEqual(settings.password, 'p%ss中文授权码')
        self.assertEqual(settings.sender_name, '人事专员')
        self.assertEqual(settings.timeout, 30.0)

    def test_old_config_without_new_keys_defaults_to_ssl_465(self):
        old = {
            'mail_host': 'smtp.old.example',
            'mail_user': 'user@old.example',
            'mail_pass': 'old-auth-code',
            'mail_sender': 'user@old.example',
        }
        for key, value in old.items():
            config_unit.set_config(self.config_path, 'send', key, value)
        settings = load_settings(self.config_path)
        self.assertEqual((settings.security, settings.port, settings.timeout),
                         ('ssl', 465, 30.0))

    def test_starttls_default_port_is_587(self):
        write_config(self.config_path, mail_security='starttls', mail_port='')
        self.assertEqual(load_settings(self.config_path).port, 587)

    def test_invalid_or_incomplete_config_is_rejected(self):
        cases = [
            ({'mail_security': 'tls'}, 'mail_security'),
            ({'mail_host': ''}, 'mail_host'),
            ({'mail_pass': ''}, 'mail_pass'),
            ({'mail_port': 'abc'}, 'mail_port'),
            ({'mail_port': '70000'}, 'mail_port'),
            ({'mail_timeout': '-1'}, 'mail_timeout'),
            ({'mail_sender': 'not-an-email'}, 'mail_sender'),
        ]
        for overrides, expected in cases:
            with self.subTest(overrides=overrides):
                write_config(self.config_path, **overrides)
                with self.assertRaises(MailConfigError) as context:
                    load_settings(self.config_path)
                self.assertIn(expected, str(context.exception))
                self.assertIn(self.config_path, str(context.exception))

    def test_invalid_sender_message_includes_path_and_display_name_hint(self):
        write_config(self.config_path, mail_sender='人事专员')
        with self.assertRaises(MailConfigError) as context:
            load_settings(self.config_path)
        message = str(context.exception)
        self.assertIn(self.config_path, message)
        self.assertIn("mail_sender 不是有效的邮箱地址", message)
        self.assertIn("mail_sender_name", message)

    def test_tls_settings_and_test_recipient_are_parsed(self):
        fingerprint = (':'.join(['AB'] * 32)).upper()
        write_config(self.config_path, mail_ssl_verify='false',
                     mail_ssl_fingerprint=fingerprint,
                     test_recipient='zhulj@pde.com.cn')
        settings = load_settings(self.config_path)
        self.assertFalse(settings.ssl_verify)
        self.assertEqual(settings.ssl_fingerprint, 'ab' * 32)
        self.assertEqual(settings.test_recipient, 'zhulj@pde.com.cn')
        self.assertEqual(settings.tls_description, 'TLS 证书指纹固定')

    def test_test_recipient_defaults_to_login_user(self):
        write_config(self.config_path)
        settings = load_settings(self.config_path)
        self.assertEqual(settings.test_recipient, 'user@test.example')
        self.assertTrue(settings.ssl_verify)
        self.assertEqual(settings.ssl_fingerprint, '')

    def test_old_company_config_gets_builtin_certificate_pin(self):
        write_config(self.config_path, mail_host='mail.pde.com.cn')
        settings = load_settings(self.config_path)
        self.assertTrue(settings.ssl_verify)
        self.assertEqual(
            settings.ssl_fingerprint,
            '3c34740b205540fb15eeb961dc1416d9184ec8717a0896690b61f206e438df74',
        )
        self.assertEqual(settings.tls_description, 'TLS 证书指纹固定')

    def test_invalid_tls_settings_are_rejected(self):
        for overrides, expected in [
            ({'mail_ssl_verify': 'maybe'}, 'mail_ssl_verify'),
            ({'mail_ssl_fingerprint': 'not-a-fingerprint'}, 'mail_ssl_fingerprint'),
            ({'test_recipient': 'not-an-email'}, 'test_recipient'),
        ]:
            with self.subTest(overrides=overrides):
                if os.path.exists(self.config_path):
                    os.remove(self.config_path)
                write_config(self.config_path, **overrides)
                with self.assertRaises(MailConfigError) as context:
                    load_settings(self.config_path)
                self.assertIn(expected, str(context.exception))


class MailSenderTests(unittest.TestCase):
    def setUp(self):
        self.ssl_settings = MailSettings(
            host='smtp.test.example', port=465, security='ssl',
            user='user@test.example', password='secret-auth-code',
            sender='user@test.example', sender_name='人事专员', timeout=12,
        )
        self.starttls_settings = MailSettings(
            host='smtp.test.example', port=587, security='starttls',
            user='user@test.example', password='secret-auth-code',
            sender='user@test.example', timeout=15,
        )

    def test_ssl_login_send_and_message_headers(self):
        state = {}
        factory, instances = make_factory(state)
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(self.ssl_settings, sleep=lambda _: None)
            sender.send(
                'to@example.com',
                '202611工资条-张三\r\nBcc: evil@example.com',
                '<html><body>工资条</body></html>',
            )
            sender.close()

        self.assertEqual(len(instances), 1)
        smtp = instances[0]
        self.assertEqual((smtp.host, smtp.port, smtp.timeout),
                         ('smtp.test.example', 465, 12))
        self.assertIsInstance(smtp.context, ssl.SSLContext)
        self.assertEqual(smtp.login_calls, [('user@test.example', 'secret-auth-code')])
        self.assertEqual(smtp.quit_count, 1)
        self.assertEqual(len(smtp.sendmail_calls), 1)
        from_addr, to_addrs, payload = smtp.sendmail_calls[0]
        self.assertEqual(from_addr, 'user@test.example')
        self.assertEqual(to_addrs, ['to@example.com'])

        self.assertNotIn('\nBcc:', payload)
        parsed = email.message_from_string(payload)
        self.assertEqual(parsed['To'], 'to@example.com')
        self.assertEqual(parsed.get_content_type(), 'text/html')
        self.assertIn('202611工资条-张三', decode_mime_header(parsed['Subject']))
        self.assertIn('人事专员', decode_mime_header(parsed['From']))
        self.assertTrue(parsed['Date'])
        self.assertTrue(parsed['Message-ID'])
        self.assertEqual(parsed.get_payload(decode=True).decode('utf-8'),
                         '<html><body>工资条</body></html>')

    def test_starttls_negotiates_tls_before_login(self):
        state = {}
        factory, instances = make_factory(state)
        with mock.patch.object(smtplib, 'SMTP', side_effect=factory):
            sender = MailSender(self.starttls_settings, sleep=lambda _: None)
            sender.send('to@example.com', '主题', '<p>正文</p>')
            sender.close()
        smtp = instances[0]
        self.assertEqual((smtp.host, smtp.port, smtp.timeout),
                         ('smtp.test.example', 587, 15))
        self.assertEqual(smtp.events[:5], ['ehlo', 'starttls', 'ehlo', 'login', 'sendmail'])
        self.assertEqual(len(smtp.starttls_contexts), 1)
        self.assertIsInstance(smtp.starttls_contexts[0], ssl.SSLContext)

    def test_transient_connect_failure_is_retried(self):
        state = {'login_failures': 1}
        factory, instances = make_factory(state)
        sleeps = []
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(self.ssl_settings, connect_attempts=3,
                                retry_delay=0.25, sleep=sleeps.append)
            sender.send('to@example.com', '主题', '<p>正文</p>')
            sender.close()
        self.assertEqual(len(instances), 2)
        self.assertGreaterEqual(instances[0].close_count, 1)
        self.assertEqual(instances[0].login_calls, [('user@test.example', 'secret-auth-code')])
        self.assertEqual(sleeps, [0.25])
        self.assertEqual(len(instances[1].sendmail_calls), 1)

    def test_authentication_failure_is_not_retried(self):
        state = {'login_exception': smtplib.SMTPAuthenticationError(535, b'bad credentials')}
        factory, instances = make_factory(state)
        sleeps = []
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(self.ssl_settings, connect_attempts=3,
                                retry_delay=0.25, sleep=sleeps.append)
            with self.assertRaises(MailSendError) as context:
                sender.send('to@example.com', '主题', '<p>正文</p>')
        self.assertIn('SMTPAuthenticationError', str(context.exception))
        self.assertEqual(len(instances), 1)
        self.assertEqual(sleeps, [])
        self.assertNotIn('secret-auth-code', str(context.exception))

    def test_temporary_smtp_error_retries_but_permanent_does_not(self):
        state = {'send_actions': [smtplib.SMTPDataError(451, b'temporary failure')]}
        factory, instances = make_factory(state)
        sleeps = []
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(self.ssl_settings, send_retries=2,
                                retry_delay=0.5, sleep=sleeps.append)
            sender.send('to@example.com', '主题', '<p>正文</p>')
            sender.close()
        self.assertEqual(len(instances[0].sendmail_calls), 2)
        self.assertEqual(sleeps, [0.5])

        state = {'send_actions': [smtplib.SMTPDataError(550, b'permanent failure')]}
        factory, instances = make_factory(state)
        sleeps = []
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(self.ssl_settings, send_retries=2,
                                retry_delay=0.5, sleep=sleeps.append)
            with self.assertRaises(MailSendError) as context:
                sender.send('to@example.com', '主题', '<p>正文</p>')
            sender.close()
        self.assertFalse(context.exception.uncertain)
        self.assertEqual(len(instances[0].sendmail_calls), 1)
        self.assertEqual(sleeps, [])

    def test_disconnect_during_send_is_uncertain_and_not_replayed(self):
        state = {'send_actions': [smtplib.SMTPServerDisconnected('connection lost')]}
        factory, instances = make_factory(state)
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(self.ssl_settings, send_retries=2,
                                retry_delay=0.5, sleep=lambda _: None)
            with self.assertRaises(MailSendError) as context:
                sender.send('to@example.com', '主题', '<p>正文</p>')
            self.assertTrue(context.exception.uncertain)
            self.assertIn('无法确认', str(context.exception))
            self.assertEqual(len(instances[0].sendmail_calls), 1)
            self.assertGreaterEqual(instances[0].close_count, 1)

            # 连接已丢弃，下一封会建立新连接；上一封不会被自动重发。
            sender.send('next@example.com', '主题2', '<p>正文2</p>')
            sender.close()
        self.assertEqual(len(instances), 2)
        self.assertEqual(len(instances[1].sendmail_calls), 1)
        self.assertEqual(instances[1].sendmail_calls[0][1], ['next@example.com'])

    def test_permanent_recipient_refusal_is_failure_not_uncertain(self):
        state = {'send_actions': [smtplib.SMTPRecipientsRefused(
            {'bad@example.com': (550, b'no such user')})]}
        factory, instances = make_factory(state)
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(self.ssl_settings, send_retries=2,
                                retry_delay=0.5, sleep=lambda _: None)
            with self.assertRaises(MailSendError) as context:
                sender.send('bad@example.com', '主题', '<p>正文</p>')
            sender.close()
        self.assertFalse(context.exception.uncertain)
        self.assertEqual(len(instances[0].sendmail_calls), 1)

    def test_certificate_fingerprint_pin_allows_self_signed_handshake(self):
        cert_der = b'test certificate der bytes'
        state = {'peer_cert_der': cert_der}
        factory, instances = make_factory(state)
        settings = replace(
            self.ssl_settings,
            ssl_verify=True,
            ssl_fingerprint=hashlib.sha256(cert_der).hexdigest(),
        )
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(settings, sleep=lambda _: None)
            sender.send('to@example.com', '主题', '<p>正文</p>')
            sender.close()
        smtp = instances[0]
        self.assertEqual(smtp.context.verify_mode, ssl.CERT_NONE)
        self.assertFalse(smtp.context.check_hostname)
        self.assertEqual(len(smtp.login_calls), 1)
        self.assertEqual(len(smtp.sendmail_calls), 1)

    def test_fingerprint_mismatch_aborts_before_login(self):
        state = {'peer_cert_der': b'actual certificate der'}
        factory, instances = make_factory(state)
        settings = replace(self.ssl_settings, ssl_fingerprint='0' * 64)
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(settings, connect_attempts=3, sleep=lambda _: None)
            with self.assertRaises(MailSendError) as context:
                sender.send('to@example.com', '主题', '<p>正文</p>')
        self.assertIn('证书指纹不匹配', str(context.exception))
        self.assertEqual(len(instances), 1)
        self.assertEqual(instances[0].login_calls, [])
        self.assertGreaterEqual(instances[0].close_count, 1)

    def test_explicitly_disabled_verification_uses_non_verifying_context(self):
        factory, instances = make_factory({})
        settings = replace(self.ssl_settings, ssl_verify=False, ssl_fingerprint='')
        with mock.patch.object(smtplib, 'SMTP_SSL', side_effect=factory):
            sender = MailSender(settings, sleep=lambda _: None)
            sender.send('to@example.com', '主题', '<p>正文</p>')
            sender.close()
        self.assertEqual(instances[0].context.verify_mode, ssl.CERT_NONE)
        self.assertFalse(instances[0].context.check_hostname)


if __name__ == '__main__':
    unittest.main()

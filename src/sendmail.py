# encoding: utf-8
# ------------------------------------------------------------------
# Author:zhulijun
# Created:2021-09-09
# Description:邮件发送（SSL/STARTTLS、超时、安全重试、连接复用）
# ------------------------------------------------------------------
import hashlib
import hmac
import smtplib
import ssl
import time
from dataclasses import dataclass, field
from email.mime.text import MIMEText
from email.utils import formataddr, formatdate, make_msgid

from config_unit import read_config
from log_unit import mask_email, write_log
from makecontent import sanitize_subject
from workspace import get_config_filename, get_log_filename


DEFAULT_PORTS = {'ssl': 465, 'starttls': 587, 'plain': 25}
VALID_SECURITY = tuple(DEFAULT_PORTS)
CONNECT_ATTEMPTS = 3
SEND_RETRIES = 2
RETRY_BACKOFF_SECONDS = 1.0

# mail.pde.com.cn 当前使用一张自签名且已过期的证书。仅在旧配置既没有
# mail_ssl_verify 也没有 mail_ssl_fingerprint 时，自动使用这个已知指纹，
# 以便旧配置升级后仍能安全连接；服务器证书更新后应移除此回退。
BUILTIN_CERT_FINGERPRINTS = {
    'mail.pde.com.cn': '3c34740b205540fb15eeb961dc1416d9184ec8717a0896690b61f206e438df74',
}


class MailConfigError(ValueError):
    """邮件配置缺失或格式错误。"""


class MailSendError(Exception):
    """一次邮件发送失败。uncertain=True 表示无法确认邮件是否已投递。"""

    def __init__(self, message, *, retryable=False, uncertain=False):
        super().__init__(message)
        self.retryable = retryable
        self.uncertain = uncertain


@dataclass(frozen=True)
class MailSettings:
    host: str
    port: int
    security: str
    user: str
    password: str = field(repr=False)
    sender: str = ''
    sender_name: str = ''
    timeout: float = 30.0
    ssl_verify: bool = True
    ssl_fingerprint: str = ''
    test_recipient: str = ''

    @property
    def tls_description(self):
        if self.security == 'plain':
            return '不加密（plain，不安全）'
        if self.ssl_fingerprint:
            return 'TLS 证书指纹固定'
        if self.ssl_verify:
            return 'TLS 校验证书和主机名'
        return 'TLS 不校验证书（不安全）'


def _to_text(value):
    if isinstance(value, bytes):
        return value.decode('utf-8', errors='replace')
    return str(value)


def _describe_exception(exc):
    text = _to_text(exc)
    return f"{type(exc).__name__}: {text}".replace('\r', ' ').replace('\n', ' ')


def load_settings(config_filename=None):
    """读取并校验 [send] 邮件配置。"""
    if config_filename is None:
        config_filename = get_config_filename()
    try:
        cf = read_config(config_filename)
    except Exception as exc:
        raise MailConfigError(f"无法读取邮件配置 {config_filename}：{_describe_exception(exc)}") from exc
    if not cf.has_section('send'):
        raise MailConfigError(f"邮件配置缺少 [send] 段，请编辑：{config_filename}")

    def option(name, default=''):
        return cf.get('send', name, fallback=default).strip()

    def config_error(message):
        return MailConfigError(f"{message}\n\n当前读取的配置文件：{config_filename}")

    security = option('mail_security', 'ssl').lower() or 'ssl'
    if security not in VALID_SECURITY:
        raise config_error("mail_security 只能是 ssl、starttls 或 plain。")

    port_text = option('mail_port', '')
    if port_text:
        try:
            port = int(port_text)
        except ValueError as exc:
            raise config_error(f"mail_port 必须是 1-65535 的整数：{port_text!r}") from exc
        if not 1 <= port <= 65535:
            raise config_error(f"mail_port 超出范围：{port}")
    else:
        port = DEFAULT_PORTS[security]

    timeout_text = option('mail_timeout', '30') or '30'
    try:
        timeout = float(timeout_text)
    except ValueError as exc:
        raise config_error(f"mail_timeout 必须是数字：{timeout_text!r}") from exc
    if not 0 < timeout <= 600:
        raise config_error("mail_timeout 必须大于 0 且不超过 600 秒。")

    host = option('mail_host')
    user = option('mail_user')
    password = cf.get('send', 'mail_pass', fallback='')
    sender = option('mail_sender')
    sender_name = option('mail_sender_name')

    def parse_bool(name, text, default):
        normalized = (text or '').strip().lower()
        if not normalized:
            return default
        if normalized in ('1', 'true', 'yes', 'on'):
            return True
        if normalized in ('0', 'false', 'no', 'off'):
            return False
        raise config_error(f"{name} 只能是 true 或 false：{text!r}。")

    verify_was_set = cf.has_option('send', 'mail_ssl_verify')
    fingerprint_was_set = cf.has_option('send', 'mail_ssl_fingerprint')
    ssl_verify = parse_bool('mail_ssl_verify', option('mail_ssl_verify', ''), True)
    fingerprint_text = option('mail_ssl_fingerprint', '')
    if not fingerprint_text and not verify_was_set and not fingerprint_was_set:
        fingerprint_text = BUILTIN_CERT_FINGERPRINTS.get(host, '')
    if fingerprint_text:
        normalized_fp = ''.join(fingerprint_text.lower().replace(':', '').replace('-', '').split())
        if len(normalized_fp) != 64 or any(ch not in '0123456789abcdef' for ch in normalized_fp):
            raise config_error("mail_ssl_fingerprint 必须是 64 位十六进制 SHA-256 指纹。")
        fingerprint_text = normalized_fp

    test_recipient = option('test_recipient', '') or user

    missing = []
    if not host:
        missing.append('mail_host')
    if not user:
        missing.append('mail_user')
    if not password.strip():
        missing.append('mail_pass')
    if not sender:
        missing.append('mail_sender')
    if missing:
        raise config_error("邮件配置不完整，缺少：" + '、'.join(missing) + "。")
    if sender.count('@') != 1 or any(ch.isspace() for ch in sender) or '@' in (sender[0], sender[-1]):
        hint = ""
        if '@' not in sender:
            hint = ("\n提示：mail_sender 应填写邮箱地址；像姓名/部门这样的显示名称请填写到 "
                    "mail_sender_name，而不是 mail_sender。")
        raise config_error(f"mail_sender 不是有效的邮箱地址：{sender!r}。{hint}")
    if (test_recipient.count('@') != 1 or any(ch.isspace() for ch in test_recipient)
            or '@' in (test_recipient[0], test_recipient[-1])):
        raise config_error(f"test_recipient 不是有效的邮箱地址：{test_recipient!r}")

    return MailSettings(
        host=host, port=port, security=security, user=user,
        password=password, sender=sender, sender_name=sender_name, timeout=timeout,
        ssl_verify=ssl_verify, ssl_fingerprint=fingerprint_text,
        test_recipient=test_recipient,
    )


class MailSender:
    """复用一个 SMTP 连接，一条连接可发送多封独立的工资条邮件。"""

    def __init__(self, settings, *, connect_attempts=CONNECT_ATTEMPTS,
                 send_retries=SEND_RETRIES, retry_delay=RETRY_BACKOFF_SECONDS,
                 sleep=time.sleep):
        self.settings = settings
        self.connect_attempts = max(1, int(connect_attempts))
        self.send_retries = max(0, int(send_retries))
        self.retry_delay = max(0.0, float(retry_delay))
        self._sleep = sleep
        self._smtp = None
        self._unavailable_error = None

    @staticmethod
    def _connection_retryable(exc):
        # 密码错误、证书错误、服务器不支持加密方式等重试无意义。
        if isinstance(exc, (smtplib.SMTPAuthenticationError, ssl.SSLCertVerificationError,
                            ssl.SSLError, smtplib.SMTPNotSupportedError)):
            return False
        if isinstance(exc, smtplib.SMTPResponseException):
            try:
                return 400 <= int(exc.smtp_code) < 500
            except (TypeError, ValueError):
                return False
        return isinstance(exc, (smtplib.SMTPException, OSError))

    def _open_connection(self):
        settings = self.settings
        context = ssl.create_default_context()
        if settings.security != 'plain' and (settings.ssl_fingerprint or not settings.ssl_verify):
            # 指纹固定模式或明确关闭校验时，Python 不按 CA/有效期/hostname 校验，
            # 指纹固定模式会在握手后严格比对证书 SHA-256。
            context.check_hostname = False
            context.verify_mode = ssl.CERT_NONE
        if settings.security == 'ssl':
            smtp = smtplib.SMTP_SSL(settings.host, settings.port,
                                    timeout=settings.timeout, context=context)
            try:
                self._verify_pinned_certificate(smtp)
            except Exception:
                try:
                    smtp.close()
                except Exception:
                    pass
                raise
            return smtp
        smtp = smtplib.SMTP(settings.host, settings.port, timeout=settings.timeout)
        if settings.security == 'starttls':
            try:
                smtp.ehlo()
                smtp.starttls(context=context)
                smtp.ehlo()
                self._verify_pinned_certificate(smtp)
            except Exception:
                try:
                    smtp.close()
                except Exception:
                    pass
                raise
        return smtp

    def _verify_pinned_certificate(self, smtp):
        expected = self.settings.ssl_fingerprint
        if not expected:
            return
        sock = getattr(smtp, 'sock', None)
        try:
            der = sock.getpeercert(binary_form=True) if sock is not None else None
        except Exception:
            der = None
        actual = hashlib.sha256(der or b'').hexdigest()
        if not hmac.compare_digest(actual, expected):
            raise ssl.SSLCertVerificationError(
                "服务器证书指纹不匹配。期望 mail_ssl_fingerprint=" + expected +
                "，实际证书 SHA-256=" + actual +
                "。如果服务器证书已更新，请更新或清空 mail_ssl_fingerprint。"
            )

    def _connect_once(self):
        smtp = self._open_connection()
        try:
            smtp.login(self.settings.user, self.settings.password)
        except Exception:
            try:
                smtp.close()
            except Exception:
                pass
            raise
        return smtp

    def connect(self):
        if self._smtp is not None:
            return
        if self._unavailable_error is not None:
            # 本批次已经确认无法连接，后续收件人不必反复等待超时/重试。
            raise self._unavailable_error
        last_exc = None
        for attempt in range(1, self.connect_attempts + 1):
            try:
                self._smtp = self._connect_once()
                self._unavailable_error = None
                return
            except Exception as exc:
                last_exc = exc
                retryable = self._connection_retryable(exc)
                if attempt >= self.connect_attempts or not retryable:
                    break
                self._sleep(self.retry_delay * attempt)
        error = MailSendError("连接或登录 SMTP 服务器失败：" + _describe_exception(last_exc),
                              retryable=bool(last_exc and self._connection_retryable(last_exc)))
        self._unavailable_error = error
        raise error from last_exc

    def _drop_connection(self):
        smtp, self._smtp = self._smtp, None
        if smtp is not None:
            try:
                smtp.close()
            except Exception:
                pass

    def close(self):
        smtp, self._smtp = self._smtp, None
        if smtp is not None:
            try:
                smtp.quit()
            except Exception:
                try:
                    smtp.close()
                except Exception:
                    pass

    def _build_message(self, recipient, subject, content):
        message = MIMEText(content, 'html', 'utf-8')
        message['Subject'] = sanitize_subject(subject)
        sender_name = sanitize_subject(self.settings.sender_name)
        message['From'] = (formataddr((sender_name, self.settings.sender))
                           if sender_name else self.settings.sender)
        message['To'] = recipient
        message['Date'] = formatdate(localtime=True)
        domain = self.settings.sender.rsplit('@', 1)[-1] if '@' in self.settings.sender else None
        message['Message-ID'] = make_msgid(domain=domain)
        return message

    def send(self, recipient, subject, content):
        """发送给单个收件人。

        对 SMTP 明确返回的 4xx 临时错误自动重试；对断连等无法确认对方是否
        已接收的错误不自动重试，避免员工收到重复工资条。
        """
        if not recipient or any(ch in recipient for ch in '\r\n'):
            raise MailSendError("收件人地址为空或包含非法字符")
        message = self._build_message(recipient, subject, content)
        payload = message.as_string()
        if self._smtp is None:
            self.connect()

        attempts = 1 + self.send_retries
        for attempt in range(1, attempts + 1):
            try:
                self._smtp.sendmail(self.settings.sender, [recipient], payload)
                return
            except smtplib.SMTPRecipientsRefused as exc:
                codes = [int(code) for code, _ in exc.recipients.values()]
                retryable = bool(codes) and all(400 <= code < 500 for code in codes)
                if retryable and attempt < attempts:
                    self._sleep(self.retry_delay * attempt)
                    continue
                detail = '; '.join(
                    f"{addr}: {code} {_to_text(reason)}"
                    for addr, (code, reason) in exc.recipients.items()
                )
                raise MailSendError("收件人被 SMTP 服务器拒绝：" + detail,
                                    retryable=retryable) from exc
            except smtplib.SMTPResponseException as exc:
                try:
                    code = int(exc.smtp_code)
                except (TypeError, ValueError):
                    code = 0
                retryable = 400 <= code < 500
                if retryable and attempt < attempts:
                    self._sleep(self.retry_delay * attempt)
                    continue
                raise MailSendError(
                    f"SMTP 服务器拒绝发送（{code or '未知'}）：{_to_text(exc.smtp_error)}",
                    retryable=retryable,
                ) from exc
            except smtplib.SMTPServerDisconnected as exc:
                self._drop_connection()
                raise MailSendError(
                    "发送过程中 SMTP 连接中断，邮件是否已投递无法确认；"
                    "为避免重复发送未自动重试，请到邮箱核对后再处理。",
                    uncertain=True,
                ) from exc
            except (smtplib.SMTPException, OSError) as exc:
                self._drop_connection()
                raise MailSendError(
                    "发送过程中出现 SMTP/网络异常，邮件是否已投递无法确认；"
                    "为避免重复发送未自动重试，请到邮箱核对后再处理。",
                    uncertain=True,
                ) from exc

    def __enter__(self):
        self.connect()
        return self

    def __exit__(self, exc_type, exc_value, traceback):
        self.close()
        return False


def sendmail(subject, content, receivers):
    """兼容旧调用方式的单封邮件发送；成功返回 True。新代码请使用 MailSender。"""
    if not receivers:
        return False
    recipient = receivers[0]
    try:
        settings = load_settings()
    except MailConfigError as exc:
        print('error', exc)
        return False
    sender = MailSender(settings)
    status = '发送失败'
    detail = ''
    try:
        sender.send(recipient, subject, content)
        status = '发送成功'
        return True
    except MailSendError as exc:
        detail = ' ' + str(exc)
        print('error', exc)
        return False
    finally:
        sender.close()
        try:
            write_log(get_log_filename(),
                      f"{sanitize_subject(subject)} {mask_email(recipient)} [{status}]{detail}")
        except OSError:
            pass

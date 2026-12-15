# encoding: utf-8
# ------------------------------------------------------------------
# Author:zhulijun
# Created:2021-09-09
# Description:初始化用户空间
# ------------------------------------------------------------------
import os
import time
import path_unit


CONFIG_TEMPLATE = """[send]
# 默认使用企业邮箱发件服务器（SSL 465）
mail_host = mail.pde.com.cn
# 加密方式：ssl（推荐，默认端口 465）、starttls（常用端口 587）
# 仅受信任的内网中继才考虑 plain（不加密，默认端口 25）
mail_security = ssl
# 留空时按加密方式使用默认端口：ssl=465，starttls=587，plain=25
mail_port = 465
# 网络超时（秒）
mail_timeout = 30
# 发件邮箱账号
mail_user = zhulj@pde.com.cn
# 邮箱授权码/密码（仅保存在本机配置文件中，请勿泄露）
mail_pass =
# 默认发件人邮箱地址（SMTP 登录账号仍使用上面的 mail_user）
mail_sender = gongzitiao@pde.com.cn
# 发件人显示名称（可选）
mail_sender_name =
# 默认签名一、签名二（纯文本，会按原样显示，不解析 HTML）
sign1 =
sign2 =
"""


def init_file():
    # 配置
    path_unit.path_create(get_workspace_path())
    path_unit.path_create(get_config_path())
    config_filename = get_config_filename()
    # 新用户或旧版遗留的空文件：创建带说明的模板。
    if not os.path.exists(config_filename) or os.path.getsize(config_filename) == 0:
        with open(config_filename, 'w', encoding='utf-8', newline='') as fp:
            fp.write(CONFIG_TEMPLATE)
        if os.name != 'nt':
            try:
                os.chmod(config_filename, 0o600)
            except OSError:
                pass
    # 日志
    path_unit.path_create(get_log_path())


def get_workspace_path():
    return os.path.join(os.path.expanduser('~'), 'SalarySlipMailSend')


def get_config_path():
    return os.path.join(get_workspace_path(), 'conf')


def get_config_filename():
    return os.path.join(get_config_path(), 'mail.ini')


def get_log_path():
    return os.path.join(get_workspace_path(), 'log')


def get_log_filename():
    return os.path.join(get_log_path(), time.strftime('%Y-%m-%d', time.localtime(time.time())) + '.log')

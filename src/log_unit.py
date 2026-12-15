# encoding: utf-8
# ------------------------------------------------------------------
# Author:zhulijun
# Created:2021-09-09
# Description:日志单元
# ------------------------------------------------------------------
import os
import time


def write_log(log_filename, msg):
    directory = os.path.dirname(os.path.abspath(log_filename))
    os.makedirs(directory, exist_ok=True)
    # 清理异常信息中的换行，保证一行日志对应一次发送结果。
    clean_msg = str(msg).replace('\r', ' ').replace('\n', ' ')
    with open(log_filename, "a", encoding="utf-8") as fp:
        fp.write(get_current_time() + ':' + clean_msg + '\n')


def load_log(log_filename):
    with open(log_filename, "r", encoding="utf-8") as fp:
        return fp.read()


def mask_email(address):
    """日志中只记录脱敏后的邮箱地址。"""
    clean = str(address or '').replace('\r', '').replace('\n', '').strip()
    if '@' not in clean:
        return '***'
    local, domain = clean.rsplit('@', 1)
    if len(local) <= 2:
        masked_local = (local[:1] + '***') if local else '***'
    else:
        masked_local = local[:2] + '***'
    return masked_local + '@' + domain


# 获取当前时间
def get_current_time():
    current_time = time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(time.time()))
    return current_time

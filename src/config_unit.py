# encoding: utf-8
# ------------------------------------------------------------------
# Author:zhulijun
# Created:2021-09-09
# Description:INI配置文件读写（统一使用 UTF-8，关闭 % 插值）
# ------------------------------------------------------------------
import configparser
import os
import tempfile


def _new_parser():
    # 密码、授权码和签名中可能包含 %，关闭默认的插值解析。
    return configparser.ConfigParser(interpolation=None)


def _read(config_filename):
    cf = _new_parser()
    # utf-8-sig 同时兼容 Windows 记事本保存的带 BOM UTF-8 配置。
    cf.read(config_filename, encoding='utf-8-sig')
    return cf


def read_config(config_filename):
    """只读加载配置，不自动创建或补齐配置项。"""
    return _read(config_filename)


def _restrict_permissions(path):
    """配置文件含邮箱凭据，在类 Unix 系统上限制为仅当前用户可读写。"""
    if os.name == 'nt':
        return
    try:
        os.chmod(path, 0o600)
    except OSError:
        pass


def _write(config_filename, cf):
    """使用 UTF-8 原子写入，避免编码错误或写一半时损坏配置。"""
    directory = os.path.dirname(os.path.abspath(config_filename))
    os.makedirs(directory, exist_ok=True)
    fd, temp_path = tempfile.mkstemp(prefix='.mail-', suffix='.tmp', dir=directory)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8', newline='') as fp:
            cf.write(fp)
            fp.flush()
            os.fsync(fp.fileno())
        _restrict_permissions(temp_path)
        os.replace(temp_path, config_filename)
        _restrict_permissions(config_filename)
    except Exception:
        try:
            os.unlink(temp_path)
        except OSError:
            pass
        raise


def get_config(config_filename, section, item, default=''):
    """读取配置项；缺失时补齐为空值并返回 default。"""
    cf = _read(config_filename)
    if not cf.has_section(section):
        cf.add_section(section)
    if not cf.has_option(section, item):
        cf.set(section, item, str(default))
        _write(config_filename, cf)
        return str(default)
    return cf.get(section, item)


def set_config(config_filename, section, item, val):
    cf = _read(config_filename)
    if not cf.has_section(section):
        cf.add_section(section)
    cf.set(section, item, str(val))
    _write(config_filename, cf)

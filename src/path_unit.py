# encoding: utf-8
# ------------------------------------------------------------------
# Author:zhulijun
# Created:2021-09-09
# Description:路径操作单元
# ------------------------------------------------------------------
import os


def path_create(path):
    """递归创建目录，目录已存在时不报错。"""
    os.makedirs(path, exist_ok=True)

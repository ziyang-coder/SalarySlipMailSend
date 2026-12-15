# encoding: utf-8
# ------------------------------------------------------------------
# Author:zhulijun
# Created:2021-09-09
# Description:工资条 HTML 格式（所有表格和签名文本均做 HTML 转义）
# ------------------------------------------------------------------
import html
import re

_CONTROL_CHARS = re.compile(r'[\x00-\x1f\x7f]+')


def escape_text(value):
    """转义为 HTML 文本，并把换行转换为 <br>。"""
    text = html.escape(str(value if value is not None else ''), quote=True)
    return text.replace('\r\n', '\n').replace('\r', '\n').replace('\n', '<br>\n')


def sanitize_subject(value):
    """清理邮件头中的控制字符，避免生成非法或不安全的邮件头。"""
    return _CONTROL_CHARS.sub(' ', str(value if value is not None else '')).strip()


def load_css():
    css = ("<style type='text/css'> \n"
           "body,table{ font-size:12px;} \n"
           "table{table-layout:fixed; empty-cells:show; border-collapse: collapse;margin:0 auto; border:1px solid #cad9ea;color:#666;} \n"
           "td{border:1px solid #cad9ea; padding:4px 8px;} \n"
           "</style>\n")
    return css


def load_sign(sign1, sign2):
    sign = ("<tr><td colspan='2'>" + escape_text(sign1) + "</td></tr> \n"
            "<tr><td colspan='2'>" + escape_text(sign2) + "</td></tr> \n")
    return sign


def build_salary_html(fields, sign1, sign2):
    """生成一份完整、独立的 HTML 工资条。

    fields 为 (项目名, 显示值) 的迭代对象。所有内容均作为纯文本输出，
    因此单元格中的 <、>、& 和引号不会破坏表格或注入 HTML。
    """
    rows = []
    for label, value in fields:
        rows.append("<tr><td>" + escape_text(label) + "</td><td>" + escape_text(value) + "</td></tr>")
    return "\n".join([
        "<!DOCTYPE html>",
        "<html>",
        "<head>",
        "<meta charset='utf-8'>",
        load_css().rstrip("\n"),
        "</head>",
        "<body>",
        "<table border='1'>",
        *rows,
        load_sign(sign1, sign2).rstrip("\n"),
        "</table>",
        "</body>",
        "</html>",
    ])

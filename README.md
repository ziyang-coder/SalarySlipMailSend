# 工资单邮件发送工具

从 Excel 工资表中读取每位员工的工资信息与邮箱地址，按行生成 HTML 工资条并**逐人**发送，支持 Windows、Linux、macOS。

当前版本：`V3.3.0`

## 主要功能

- 支持 `.xlsx`、`.xlsm`（openpyxl）和 `.xls`（xlrd 2.x）。
- 支持 SMTP over SSL、STARTTLS，以及仅用于受信任内网的明文模式。
- 支持 SMTP 服务器证书指纹固定，兼容内部自签名证书；提供只向测试邮箱发 1 封的“测试发送”。
- 发送前确认收件人数；发送过程在后台线程执行，不卡住界面。
- 每封邮件发送结果实时显示；失败、跳过和“结果不确定”分别记录。
- 自动跳过空行及邮箱为空/格式无效的行，不会误发给这些行。
- 表格内容、签名会做 HTML 转义；主题中的控制字符会被清理。
- 配置文件统一使用 UTF-8；在 Linux/macOS 下配置文件权限为 `0600`。

## 环境与安装

要求 Python 3.10 及以上，并带有 Tkinter。

- Windows / macOS：安装 Python 官方发行版通常已包含 Tkinter。
- Ubuntu：`sudo apt install python3-tk`
- CentOS：`sudo yum install python3-tk`

安装依赖：

```shell
python -m pip install -r requirements.txt
```

依赖仅两个：

| 依赖 | 用途 |
|---|---|
| `openpyxl>=3.1,<4` | 读取 `.xlsx` / `.xlsm` |
| `xlrd>=2.0.1,<3` | 读取旧版 `.xls`；不再承担 `.xlsx` 读取 |

> 旧版 README 中列出的 `py-emails` 实际未被代码使用，已移除。

## 运行

```shell
python src/main.py
```

### 邮箱配置

首次启动会在用户目录创建：

- Windows：`%USERPROFILE%\SalarySlipMailSend\conf\mail.ini`
- Linux / macOS：`~/SalarySlipMailSend/conf/mail.ini`

打开并填写配置（建议直接使用邮箱服务商提供的“客户端授权码”，不要把网页登录密码写进去）：

```ini
[send]
# 默认使用企业邮箱发件服务器（SSL 465）
mail_host = mail.pde.com.cn
# 加密方式：ssl（推荐，默认端口 465）、starttls（常用端口 587）
# plain 仅用于受信任的内网中继，不建议使用
mail_security = ssl
# 留空则按加密方式使用默认端口：ssl=465，starttls=587，plain=25
mail_port = 465
# 连接超时（秒）
mail_timeout = 30
# 是否校验证书链和主机名（默认 true）
mail_ssl_verify = true
# mail.pde.com.cn 当前自签名证书的 SHA-256 指纹；证书更新后请清空或更新
mail_ssl_fingerprint = 3c34740b205540fb15eeb961dc1416d9184ec8717a0896690b61f206e438df74
mail_user = zhulj@pde.com.cn
mail_pass = 你的邮箱授权码
mail_sender = gongzitiao@pde.com.cn
# 可选，发件人显示名称
mail_sender_name =
# “测试发送”的唯一收件人
test_recipient = zhulj@pde.com.cn
# 默认签名，纯文本
sign1 =
sign2 =
```

说明：

- 默认模板已预填企业邮箱发件服务器和登录账号：`mail.pde.com.cn`、SSL `465`、`mail_user = zhulj@pde.com.cn`；默认发件人为 `mail_sender = gongzitiao@pde.com.cn`。只需填写 `mail_pass`（邮箱授权码/密码）。截图中的收件服务器 POP3 `995` 仅用于收信，本工具只发信，不需要配置 POP3。
- `mail_security` 省略时默认按 `ssl`、端口 `465` 处理。
- 老版本只有 `mail_host/mail_user/mail_pass/mail_sender/sign1/sign2`，升级后会自动按 SSL 465 处理；如果原服务器只支持 25 端口，请显式设置 `mail_security = plain` 和 `mail_port = 25`。
- `mail.pde.com.cn` 的服务器证书为自签名且已过期（证书标注有效期 2023-08-17 至 2024-08-16）。模板中的 `mail_ssl_fingerprint` 固定了当前证书的 SHA-256 指纹，因此仍能安全连接该服务器；请尽快联系邮件管理员更新证书。证书更新后请清空 `mail_ssl_fingerprint`（恢复标准 CA 和主机名校验），或更新为新的指纹。
- 旧配置如果既没有 `mail_ssl_verify` 也没有 `mail_ssl_fingerprint`，且主机为 `mail.pde.com.cn`，程序会自动使用内置的当前证书指纹。`mail_ssl_verify = false` 可完全关闭证书校验，但不推荐，仅能在确认网络可信时使用。
- 密码/授权码以本机配置文件形式保存，程序不会上传；请勿把该配置文件提交到版本库或发给他人。Linux/macOS 下程序会把权限限制为 `0600`。Windows 请依赖当前用户目录权限，并启用系统磁盘加密。
- 修改配置后需要重新启动程序，界面中的发件人和默认签名才会重新加载。

## 工资表格式

程序只读取**第一个工作表**，模板约定如下：

| Excel 列 | 约定 |
|---|---|
| 第 1 行 | 表头（不能为空行） |
| A 列 | 不进入邮件正文（通常为序号） |
| B 列 | 员工姓名，用于拼接邮件主题；同时作为工资项目显示在正文 |
| C 列至倒数第二列 | 工资项目，每列生成正文中的一行“项目 / 金额” |
| 最后一列 | 收件人邮箱地址；只能有一个地址 |

数据规则：

- 至少有 3 列，且必须有数据行；第一个工作表不能为空。
- 完全空白的行会被静默忽略；有内容但邮箱为空或格式无效的行会被跳过，并在发送结果中提示。
- 数字统一显示为两位小数；日期显示为 `YYYY-MM-DD`（含时间的显示到秒）；布尔值显示为“是/否”。
- 公式单元格读取的是 Excel 最后保存的缓存值，不重新计算公式；没有缓存值的公式可能显示为空。
- 不支持带打开密码/编辑密码的 Excel 文件。
- 工资条**逐人逐封**发送，收件人只能看到自己的邮箱地址，不会看到其他收件人。

## 使用步骤

1. 启动程序，确认“发件人”和“签名”已从配置中正确加载。也可通过菜单“文件 → 打开配置文件”直接编辑配置；日志可通过“文件 → 打开日志目录”查看。修改配置后请重启程序。
2. 点击 `...` 选择工资表，核对“工资数据”中的姓名与邮箱预览。
3. 按需修改邮件标题前缀（默认是上个月的 `YYYYMM工资条-`）和两个签名。
4. **测试时使用“测试发送”按钮（或菜单“文件 → 测试发送”）**：它只发送 **1 封** 邮件到 `test_recipient`，内容取自工资表的第一个有效数据行，主题前缀额外加 `【测试】`，不会发送给工资表中的其他收件人。确认框会显示实际测试收件人、数据行号和连接方式；默认按钮为“否”。
5. 正式发送点击“发送工资条”。确认对话框会显示本次发件邮箱和收件人数；默认按钮为“否”。
6. 确认后发送在后台执行，按钮显示“发送中...”，窗口暂时不能关闭；逐人结果显示在“发送结果”区域，底部状态栏和窗口标题会实时显示“已处理/总数”以及成功、失败、跳过统计。发送中再次点击按钮会提示当前进度，不会重复发送。
7. 完成后核对成功/失败/跳过/结果不确定数量，并查看日志。

安全提示：

- “发送完成”并不等于所有邮件都成功，界面和日志会给出失败与不确定数量。
- 写明“结果不确定”的行表示连接在 SMTP 接收数据期间中断，服务器可能已经接收，也可能没有。为避免重复工资条，程序**不会自动重试**这类发送；请先到发件箱核对，确认未发出后再人工处理。
- SMTP 明确返回 4xx 临时错误的邮件会自动做有限重试；密码错误、证书错误、5xx 永久错误不会重试。
- 界面会防止同一批次重复点击发送。若整批发送完成后再次点击发送，仍会重新发送，请先确认上一次结果。
- 自动化测试和文档中的测试均使用模拟 SMTP，不会发送真实邮件；手动测试请使用“测试发送”，并确认 `test_recipient` 是自己的测试邮箱。

## 日志

日志位置：

- Windows：`%USERPROFILE%\SalarySlipMailSend\log\YYYY-MM-DD.log`
- Linux / macOS：`~/SalarySlipMailSend/log/YYYY-MM-DD.log`

日志按天分文件，内容包含 Excel 行号、姓名、脱敏后的收件人邮箱、状态及错误信息，不记录工资正文。历史日志不会自动删除，请按公司数据留存要求人工清理。

界面未预期异常的完整堆栈会记录到日志目录中的 `ui-errors.log`；出错时会弹窗显示原因和该文件路径。

## 打包

Windows（在项目根目录执行）：

```shell
python -m pip install -r requirements-dev.txt
python -m PyInstaller --noconfirm --clean --onefile --windowed --name SalarySlipMailSend --icon src\app.ico --paths src --hidden-import=openpyxl --hidden-import=xlrd src\main.py
```

生成文件：`dist\SalarySlipMailSend.exe`（单文件、无控制台窗口）。

如果构建环境的 `PATH` 中包含 JDK 等无关工具目录，建议先移除这些目录再构建，避免 PyInstaller 误把无关系统 DLL 一起打包。

macOS：

```shell
cd src
pyinstaller -F -w -i app.icns main.py
```

## 开发与测试

```shell
python -m pip install -r requirements-dev.txt
python -m unittest discover -s tests -v
```

`requirements-dev.txt` 额外包含用于生成 `.xls` 测试文件的 `xlwt` 和 Windows 打包工具 PyInstaller，应用运行并不需要它们。

测试覆盖配置 UTF-8 读写、Excel 读取与校验、HTML 转义、SMTP 加密连接参数、连接复用、安全重试策略、发送结果与界面关键属性的冒烟测试。测试不会连接真实 SMTP 服务器，也不会发送真实邮件。

## 常见问题

- **提示 `UnicodeDecodeError` / 配置无法读取**：旧版本曾可能把配置以系统编码（如 GBK）重写。请用记事本打开 `mail.ini`，另存为 UTF-8（或删除后重新启动生成模板并填写）。当前版本会统一以 UTF-8 读写，并兼容带 BOM 的 UTF-8。
- **连接/登录失败**：确认 `mail_host`、`mail_security`、`mail_port` 与邮箱服务商文档一致；多数邮箱的 `mail_pass` 是“客户端授权码”而不是网页登录密码。
- **SSL 证书自签名/已过期错误**：确认 `mail_ssl_fingerprint` 填写的是服务器当前证书的 SHA-256 指纹；证书更新后需同步更新或清空该配置。不要在不了解网络环境时设置 `mail_ssl_verify = false`。
- **点击“发送工资条”没反应**：新版本会弹窗并在“发送结果”区域说明具体原因，包括尚未选择工资表、文件不存在、Excel 读取失败、邮件配置不完整、没有有效收件人，以及上一批仍在发送和当前进度。若提示界面异常，请把 `log\ui-errors.log` 中的信息发给维护人员。
- **提示“结果不确定”**：不要直接整批重发；先到发件箱核对已发送和已投递记录，再只处理确认未送达的员工。

## 许可

见 [LICENSE](LICENSE)。

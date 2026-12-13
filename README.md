# outlook-graph-otp-reader

零第三方依赖的 Python 命令行工具与库：基于 **Microsoft OAuth2 Refresh Token + Microsoft Graph API** 自动读取 Outlook / Hotmail 邮箱验证码（OTP），自动兼容 `inbox` 与 `junkemail`（垃圾箱）回退。

Zero-dependency Python 3.9+ CLI & library for fetching Outlook / Hotmail verification codes (OTP) via **OAuth2 Refresh Token + Microsoft Graph API**, with automatic `inbox` + `junkemail` fallback and in-memory token caching.

> 完整配置图解与老号选型排查可参考：[Outlook / Hotmail 老号 OAuth2 + Microsoft Graph API 批量自动读信配置教程](https://shop.coolhs.com/blog/outlook-hotmail-oauth2-graph-api-guide)

## 为什么用 Graph API 替代传统 IMAP 密码登录？

微软已全面淘汰个人 Outlook / Hotmail 邮箱的基础认证（Basic Auth），纯账号密码连接 IMAP/POP3 会直接报错。通过 OAuth2 `refresh_token` 换取 `access_token` 并请求 Microsoft Graph `GET /v1.0/me/mailFolders/{folder}/messages`：

- 无需依赖 `imaplib` / 第三方 SDK，仅用 Python 标准库 `urllib` 即可稳定运行。
- 原生返回结构化 JSON（发件人、主题、UTC 接收时间、HTML/纯文本正文）。
- 内置 `inbox` + `junkemail` 双目录合并排序，避免注册验证码落入垃圾箱漏读。
- 内置 `access_token` 缓存与 401 自动续期，高频轮询时不重复触发令牌接口限流。

## 快速开始 / Quick Start

无需安装任何第三方依赖，Python 3.9+ 直接运行：

```bash
git clone https://github.com/yanstu/outlook-graph-otp-reader.git
cd outlook-graph-otp-reader

# 1. 从四段式凭证读取最新验证码（自动查收件箱 + 垃圾箱）
python3 outlook_otp.py \
  --account "user@hotmail.com----password----<client_id>----<refresh_token>" \
  --sender "github.com"

# 2. 轮询等待新验证码（最多等 60 秒，每 4 秒查一次）并输出 JSON
python3 outlook_otp.py \
  --account "user@outlook.com----password----<client_id>----<refresh_token>" \
  --subject "verification" \
  --wait 60 --interval 4 --json

# 3. 列出最近 10 封邮件（排查发件人与主题）
python3 outlook_otp.py \
  --email "user@hotmail.com" \
  --client-id "<client_id>" \
  --refresh-token "<refresh_token>" \
  --list --top 10
```

也可通过 `pip install .` 安装后直接使用全局命令 `outlook-otp`。

## Python API 用法

```python
from datetime import datetime, timezone
from outlook_otp import AccountCredential, MicrosoftGraphClient

cred = AccountCredential.parse("user@hotmail.com----password----<client_id>----<refresh_token>")
client = MicrosoftGraphClient(cred)

started_at = datetime.now(timezone.utc)
hit = client.wait_for_otp(
    timeout_seconds=60,
    poll_interval=4,
    sender_contains="noreply",
    since=started_at,
)
if hit:
    code, message = hit
    print(f"OTP={code} (folder={message.folder}, subject={message.subject})")
```

## 常见报错排查

| 现象 | 原因 | 处理方式 |
| --- | --- | --- |
| `HTTP 400 invalid_grant` | `refresh_token` 失效、密码被改或租户端点不匹配 | 切换 `--tenant common` 重试；若仍报错需重新授权或更换可用 OAuth2 邮箱 |
| 收件箱为空但验证码已发送 | 海外服务验证码常被分流到垃圾箱 | 默认 `--folders inbox,junkemail` 已自动回退，确认未被手动覆盖为仅 `inbox` |
| 匹配到年份或颜色码 | 正文含 `2026` 或 `#123456` 等数字 | 工具已过滤年份和 `#` 色值；如遇特殊格式可通过 `--regex 'code:\s*(\d{6})'` 精准指定 |

## 运行单元测试

```bash
python3 -m unittest discover -s tests -v
```

## 相关资源 / Related Guides

- [Outlook / Hotmail 老号 OAuth2 + Microsoft Graph API 批量自动读信配置教程](https://shop.coolhs.com/blog/outlook-hotmail-oauth2-graph-api-guide)
- [Gmail 教育域名邮箱 vs 域名邮箱 vs 自注册成品号：存活时长与取码方式对照](https://shop.coolhs.com/blog/gmail-edu-domain-vs-self-registered-guide)
- [支持 OAuth2 + Graph API 的 Outlook / Hotmail 测试号合集（牧野小铺）](https://shop.coolhs.com/categories/outlook-hotmail)

## License

MIT

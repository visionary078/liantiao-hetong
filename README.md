# 联条合同（Cursor 插件）

给 Cursor Agent 用的 Skill：改「联条合同」Windows 工具时，按固定规则填 1 月购销合同范本，不重排条款。

本仓库 **只含插件 manifest 和 Skill**，不含 Python 源码、Excel、API Key。

## 装法

1. 本机试装：把本仓库复制到 `%USERPROFILE%\.cursor\plugins\local\liantiao-hetong`，Cursor 里 **Developer: Reload Window**，在 Customize 里应能看到插件。
2. 从 GitHub：Customize → Plugins → From GitHub Repository，填本仓库 URL。
3. 公开市场：提交 [cursor.com/marketplace/publish](https://cursor.com/marketplace/publish)（人工审查，不一定立刻过审）。

## 触发

点名 `liantiao-hetong`，或在已安装插件后处理：联条 Excel、转手链、购销合同、提货权转移通知书、过户入库单、WPS 悬浮窗。

## 硬规则（摘要）

- 所有品类同一份 Word 范本，只换名称与数据。
- 现货主 = 买方公司全称，原货主 = 卖方公司全称；不用 `A01-27` / `B01-07`。
- 日期默认留空，不自动填月末。
- API Key 只存在 `%APPDATA%\联条合同\config.json`。

## 许可

MIT

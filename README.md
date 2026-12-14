# 联条合同（Cursor 插件）

给 Cursor Agent 用的 Skill：改「联条合同」Windows 工具时，按固定规则填 1 月购销合同范本，不重排条款。

本仓库包含插件声明、Skill 和 `app/` 下的 Windows 工具源码及空白合同模板。业务链条表、个人 API Key 和生成结果不进入仓库。

## Windows 工具 0.3.0

完整解压安装包后运行 `启动.bat`；需要桌面快捷方式时运行 `安装到本机.bat`。无需安装 Python。

增强纤维条板流程：读取链条表 → 在独立窗口按合同逐份确认 → 保存 Excel → 人工检查并保存关闭 → 导出购销合同 PDF。每份合同的合同日期、签发日期、过户／仓储截止日独立填写，空项需要明确确认留空。每份 PDF 依次包含购销合同、提货权转移通知书、过户入库单，共三页。

API 设置保存后会持续显示“API Key 已保存”；保存状态和连接测试状态分别显示。标准条板链条可以不使用 API。本机配置保存在 `%APPDATA%\联条合同\config.json`，待确认草稿也仅保存在本机。

其他材料仍可用 `其他品类旧版.bat` 启动原 Word 流程。

开发验证：`python -m unittest discover -s tests -v`。Windows 打包：创建 `.venv` 并安装 `app/requirements.txt` 和 `pyinstaller`，再执行 `tools/build.ps1`。使用包含 Tcl/Tk 的 Windows Python；精简运行时可通过 `TCL_LIBRARY`、`TK_LIBRARY` 和 `LIANTIAO_TK_BIN` 指定同版本的脚本及二进制资源。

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

发布前必须通过 `tools/check_package.py`：检查 exe 内的 tkinter 等必需模块，并在临时用户目录中运行打包程序的隐藏启动自检，覆盖悬浮条、确认窗口和 Key 保存提示。自检失败时不生成发布 ZIP。

## 多品类与原存储卡号

0.3.0 支持增强纤维条板（立方米）、复合纤维材料（吨）、毫米波雷达（个）、高精度图像处理模组（套）的独立模板。单位可人工修改并关联到三页文书；规格型号可填写、修改或明确留空。原存储卡号是独立的人工字段，默认空白，保留前导零，不再从卖方公司生成。更换品类会更新模板单位并清空旧规格，要求重新确认。

0.3.1 在软件窗口图标、悬浮条、API 设置页和确认窗口署名处使用问造社原始 Logo。品牌资源位于 `app/assets/`，随安装包携带。

## 0.3.2 批量合同编号与签订日期

确认窗口提供起始合同号、起始日期和可选流水号位数，预览后按勾选记录的列表顺序排列。编号保留前导零，可仅递增指定末尾序号；可跳过周六周日（不涉及节假日调休）。覆盖已有值前确认，未勾选合同保持不变；应用后可逐份手动改动。签发日、过户日不受影响，草稿可恢复，原 Excel/PDF 不覆盖。

## 0.3.3 储存卡号规则（优先于旧版）

原存储卡号和现储存卡号均为独立人工字段，默认留空，保留前导零，不得从买方或卖方公司推导。转入方、转出方继续关联买卖双方公司全称。旧版 Excel 和 PDF 保留，新版需重新确认、保存和导出。

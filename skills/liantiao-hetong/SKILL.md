---
name: liantiao-hetong
description: >-
  Maintains the 联条合同 Windows tool that parses left-to-right Excel resale
  chains and fills a January Word template into 购销合同, 货物提货权转移通知书,
  and 过户入库单. Use when editing this app, WPS float UI, contract generation,
  转手链 parsing, SiliconFlow/DeepSeek detect, piece count, or warehouse card names.
disable-model-invocation: true
---

# 联条合同

Windows 本地工具：读联条 Excel → 每一环一份三页文书（Word + PDF）。条款版式固定，只换名称与数据。

## Hard rules

1. **同一范本。** 纤维复合材料 / 复合纤维材料 / 无机纤维材料都填 `templates/contract_template.docx`。只换品名、编号前缀、表格数据。不要重排七条条款、页边距、表格框线。
2. **货主写公司全称。** 现储存卡号【货主】= 买方；原存储卡号 = 卖方。禁止把范本里的 `A01-27` / `B01-07` 写进正式合同。条款里的「甲方 / 乙方」是法律用语，保留。
3. **日期默认空。** 看不清或表里没有就留空。不要自动填月末。只有用户在悬浮窗点了「填月末」才写当月最后一天（签发日、过户日；合同日仍不动）。
4. **Key 不进 git。** `api_key` 只写 `%APPDATA%\联条合同\config.json`。仓库 `config.json` 的 `api_key` 必须是 `""`。
5. **不改 Excel 原表。** 不恢复已删除的网页版。

## Layout

| File | Role |
|---|---|
| `wps_float.py` | WPS 悬浮窗：识别 / 编辑 / 生成 |
| `generator.py` | 解析、计税、填范本、调 Word 转 PDF |
| `ai_detect.py` | 不像链条的表：硅基流动 / DeepSeek 抽 JSON |
| `office_bridge.py` | COM 读当前表；openpyxl 读文件 |
| `pdf_generator.py` | 无 Word 时的 reportlab 降级 PDF |
| `launcher.py` / `api_setup.py` | 启动页与填 Key |
| `app_paths.py` | 源码 / 打包 / 用户配置路径 |
| `templates/contract_template.docx` | **唯一**合同范本 |

## Parse vs AI

`wps_float._extract_rows`：

- `looks_like_resale_chain(rows)` 或文件名含「链条」→ `generator.parse_rows`（本地）。
- 否则 → `ai_detect.detect_records`。
- 「识别当前表」必须在 **UI 线程** 调 COM（`pythoncom.CoInitialize`），不要放到 worker。打开文件用 openpyxl，可在后台线程。

横排转手链：上一行公司名（列 0 是根卖方，其后每列是该环买方），下一行 `680吨*2950元/吨=2006000` 或 `680*2965=2016200`。第 N 环卖方 = 第 N−1 环买方。「取消」的环不生成文件，但链条仍续。

品类：文件名/表里匹配 `product_presets` 别名。更长别名优先，避免「复合材料」抢在「纤维复合材料」前面。`复合材料链条` → 复合纤维材料（前缀 `FHQWCL`）。

## Numbers

- 增值税 13%：不含税 = `round(含税 / 1.13, 2)`，税额 = 含税 − 不含税。
- 件数 = `ceil(含税金额 / 300000)`（缺品类单价时用纤维复合材料的 30 万）。不要按「吨÷100」。
- 编号：`{前缀}{年两位}{月两位}{序号零填充}`。纤维复合 `QWFH`/`HM` 宽 2；复合纤维 `FHQWCL` 宽 3；无机纤维 `WJXH` 宽 2。
- 填范本：替换 `_TPL_*` 样本字符串（安围/万盛嘉合、`QWFH260101`、`B01-07` 等），先拼段落全部 run 再替换。

## API

默认通道硅基流动：`https://api.siliconflow.cn/v1`，模型 `deepseek-ai/DeepSeek-V4-Flash`。硅基流动 Key 打到 `api.deepseek.com` 会 401。请求关掉思考：`enable_thinking: false`（硅基）或 `thinking: {type: disabled}`（官方）。

## Do not

- 不要把真实 Key、xlsx、业务表打进插件仓库或 git。
- 不要为了「贴范本」去程序化重写整份 Word（有 `contract_template.docx` 就走 `fill_template_docx`）。
- 不要在 worker 线程里 `GetActiveObject` 读 WPS。

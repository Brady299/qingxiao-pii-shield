---
name: qingxiao-pii-shield
display_name: 脱敏小盾 · 给 AI 前先脱敏
display_name_en: PII Shield · Redact Before AI
description: 在把 Excel/CSV/Word/TXT 发给 AI、同事或外部之前，先识别并遮住手机号、身份证号、银行卡号、邮箱、姓名、地址等敏感信息，输出脱敏副本、脱敏报告和可还原映射表。用户说「脱敏」「打码」「敏感信息」「隐私」「给 AI 前先处理」时使用。
description_zh: 把表格/文档里的手机号、身份证号、银行卡号、邮箱、姓名、地址换成占位符；生成本地脱敏副本 + 报告 + 可还原映射表。原文不打印、不上传。
description_en: Redact names, phone numbers, ID numbers, bank cards, emails and addresses in Excel, CSV, Word and TXT before sending them to an AI. Outputs a masked copy, a report, and a local restore map.
examples_zh:
  - "把这份客户表脱敏，再给 AI 分析"
  - "这份 Word 里有手机号，帮我打码后再发给你"
  - "把这批 Excel 里的身份证号和银行卡号遮掉"
examples_en:
  - "Redact this customer spreadsheet before I send it to an AI"
  - "Mask the phone numbers in this Word file"
  - "Strip ID and bank card numbers from this Excel batch"
version: 1.0.0
author: 青骁
---

# 脱敏小盾 · 给 AI 前先脱敏

用户要把一份表格 / 文档交给 AI、同事或外部之前，先用本地脚本把敏感信息换成占位符，并给用户一份脱敏报告和一份留在本地的可还原映射表。

**核心原则：原文永远不要进模型上下文。** 不 cat、不 read 原文；用脚本处理，只把统计结果和文件路径告诉用户。

## 触发场景

- 用户说：脱敏、打码、遮盖、隐私、敏感信息、PII、匿名化、「给 AI 之前先处理一下」。
- 用户要把含客户名单、员工信息、联系方式、身份证、银行卡、地址的文件发给 AI 或别人。
- 输入格式：`.xlsx` `.csv` `.tsv` `.docx` `.pptx` `.txt` `.md` `.log`。
- 不支持 `.pdf` / 旧版 `.xls` `.doc` / 图片里的字——先请用户转成 xlsx / docx 或截图另说。

## 工作流程

1. 确认文件路径（用户会给；先 `ls` 看是否存在）。**不要读取原文全文**。
2. 找到本 skill 的目录：`SKILL.md` 所在的 `<skill_dir>`，里面有 `scripts/desensitize.py`。
3. 先跑一次 dry-run 看会命中多少：

   ```sh
   python3 "<skill_dir>/scripts/desensitize.py" mask "<文件或目录>" --dry-run
   ```

4. 若数量合理，正式脱敏到新目录：

   ```sh
   python3 "<skill_dir>/scripts/desensitize.py" mask "<文件或目录>" -o "<输出目录>"
   ```

   表头不标准的敏感列（比如「家庭住址」「微信号」「紧急联系人」）用：

   ```sh
   python3 "<skill_dir>/scripts/desensitize.py" mask "<文件>" -o "<输出目录>" --extra-columns "家庭住址,微信号"
   ```

5. 把结果告诉用户：
   - 脱敏副本在哪（路径 / 文件）
   - 脱敏报告 `_脱敏报告.md`
   - 还原映射表 `_还原映射_请勿外发.json` 在哪，**以及提醒：它含原文，别发给 AI、别上传**
   - 各类替换了几处
   - 自动识别不保证 100%，请打开脱敏副本抽查
6. 用户要还原时：

   ```sh
   python3 "<skill_dir>/scripts/desensitize.py" restore "<脱敏文件或目录>" --map "<映射表>" -o "<还原目录>"
   ```

## 绝对不能做

- 不要把自己的 read/cat 输出填进回答；不要把原文、映射表内容粘给用户或任何模型。
- 不要把 `_还原映射_请勿外发.json` 或原始文件上传到网络。
- 不要声称「绝对安全」；自动识别可能漏，报告里要提示用户抽查。
- 不要修改原文件（只写新目录）。

## 环境要求

- Python 3。
- `.xlsx` 需要 `openpyxl`。若报 `ImportError`：

  ```sh
  python3 -m pip install openpyxl
  ```

- `.csv` / `.docx` / `.pptx` / `.txt` 只用标准库。

## 可识别的敏感信息

- 手机号（含 +86 写法）→ `[手机号1]`
- 18 位中国身份证号（带校验位验证）→ `[身份证号1]`
- 银行卡号（16–19 位 + Luhn 校验）→ `[银行卡号1]`
- 邮箱 → `[邮箱1]`
- 表头是「姓名 / 联系人 / 客户 / 员工 / 收货人 / 负责人 / 法人 / 申请人」等的整列 → `[姓名1]`
- 表头是「地址 / 住址 / 住所」的整列 → `[地址1]`
- 表头是「微信 / QQ / 护照 / 驾驶证…」的整列 → 对应占位符
- 文本里「联系人：张三」「姓名：李四」这种带标签的中文名 → `[姓名1]`

同一个值在同一批文件里会得到同一个占位符（保留跨文件对照能力）。

## 输出

- 脱敏副本（原目录结构镜像到输出目录）
- `_脱敏报告.md` — 各类命中次数、按文件明细、抽查提醒
- `_还原映射_请勿外发.json` — 占位符 → 原文（--no-map 可不生成，代价是不可还原）

## 限制（要如实告诉用户）

- 姓名 / 地址靠表头或「标签：值」识别；表头不规范时用 `--extra-columns`。
- 图片、扫描件、PDF、旧版 .xls/.doc 不处理。
- 自动识别可能漏掉不常见格式（如带空格的身份证、隐藏工作表里的异常结构）。
- 脱敏是降低风险，不是合规认证。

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
version: 1.1.0
author: 青骁
---

# 脱敏小盾 · 给 AI 前先脱敏

用户要把一份表格 / 文档交给 AI、同事或外部之前，先用本地脚本把敏感信息换成占位符，并给用户一份脱敏报告和一份留在本地的可还原映射表。

**原则：默认不要把原文整段粘进回复或模型上下文；但为了核对质量，允许读取必要的原文片段。不要只复述脚本报告就宣布安全。**

## 触发场景

- 用户说：脱敏、打码、遮盖、隐私、敏感信息、PII、匿名化、「给 AI 之前先处理一下」。
- 用户要把含客户名单、员工信息、联系方式、身份证、银行卡、地址的文件发给 AI 或别人。
- 输入格式：`.xlsx` `.csv` `.tsv` `.docx` `.pptx` `.txt` `.md` `.log`。
- 不支持 `.pdf` / 旧版 `.xls` `.doc` / 图片里的字——先请用户转成 xlsx / docx。

## 工作流程

1. 确认文件路径（先 `ls` 看是否存在）。**不要整段 read/cat 原文并贴回来**；需要抽查时只核对必要的片段。
2. 找到本 skill 的目录：`SKILL.md` 所在的 `<skill_dir>`，里面有 `scripts/desensitize.py`。
3. 先跑一次 dry-run 看会命中多少（**dry-run 不需要 -o**）：

   ```sh
   python3 "<skill_dir>/scripts/desensitize.py" mask "<文件或目录>" --dry-run
   ```

   报告会固定列出六类：手机号、身份证号、银行卡号、邮箱、姓名、地址——**0 也会列出来**。
4. 正式脱敏到新目录：

   ```sh
   python3 "<skill_dir>/scripts/desensitize.py" mask "<文件或目录>" -o "<输出目录>"
   ```

   表头不标准的敏感列（如「家庭住址」「微信号」「紧急联系人」）用：

   ```sh
   python3 "<skill_dir>/scripts/desensitize.py" mask "<文件>" -o "<输出目录>" --extra-columns "家庭住址,微信号"
   ```

5. **必须做质检，不能只看数字就转述**：
   - 打开 `_脱敏报告.md`。任何一类是 **0**，只能对用户说「规则没有识别到这一类」，**不能说「文件里没有这类信息」**。
   - 对照原文抽查：报告里为 0 或偏少的那几类，去原文件里看有没有漏（可读必要片段，但不要把原文值粘进回复）。
   - 发现漏掉：把相关列名写进 `--extra-columns` 重跑；如仍漏，要如实告诉用户「自动识别覆盖不了」。
   - 打开脱敏副本核对：确认要外发的文件里没有残留原文。
6. 把结果告诉用户：
   - 脱敏副本在哪（**只发这个目录**）
   - 脱敏报告 `_脱敏报告.md`
   - 映射表在**副本目录外**：默认 `<输出目录>.还原映射.json`（如 `脱敏输出.还原映射.json`）——**它含原文，不要发给 AI、不要上传**
   - 各类替换了几处，哪几类为 0 未命中
   - 自动识别不保证 100%，已抽查哪些
7. 用户要还原时：

   ```sh
   python3 "<skill_dir>/scripts/desensitize.py" restore "<脱敏文件或目录>" --map "<映射表>" -o "<还原目录>"
   ```

## 绝对不能做

- 不要把原文或映射表的具体值粘到回复里。
- 不要把 `<输出目录>.还原映射.json` 或原始文件上传到网络，也别把它和要外发的脱敏副本放在同一目录。
- 不要把「某类命中 0」说成「原文件没有这类信息」。
- 不要声称「绝对安全 / 100% 彻底」；自动识别可能漏。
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
- 身份证号：**15 / 18 位的号码样式都遮**，不要求校验位有效 → `[身份证号1]`
- 银行卡号：**16–19 位数字（可含空格/短横线）都遮**，不要求 Luhn 通过 → `[银行卡号1]`
- 邮箱 → `[邮箱1]`
- 姓名：表头整列；`姓名：张三` / `联系人 张三` 这类带标签；**无标签的启发式**（常见姓 + 常见名用字，如「张伟」「李娜」「王强」）；「公司前台」「客服」等联系角色 → `[姓名1]`
- 地址：表头整列；`住址：望京SOHO` 这类带标签的值；含省/市/区/路/号等关键词的片段 → `[地址1]`
- 表头是「微信 / QQ / 护照 / 驾驶证…」的整列 → 对应占位符

同一个值在同一批文件里会得到同一个占位符（保留跨文件对照能力）。

## 输出

- 脱敏副本（原目录结构镜像到输出目录）——**只外发这个目录**
- `_脱敏报告.md` — 六类命中次数（含 0）、按文件明细、未命中提醒、抽查提醒
- 默认映射表在副本目录**外**：`<输出目录>.还原映射.json` — 占位符 → 原文（`--no-map` 可不生成；`--map-out` 可改路径）

## 限制（要如实告诉用户）

- 姓名、地址的无标签识别是启发式：可能漏（不常见的名字、没有地址关键词的地址）也可能过度遮盖（普通词被当成姓名）。表格可用 `--extra-columns` 指定整列，更稳。
- 图片、扫描件、PDF、旧版 .xls/.doc 不处理。
- 带空格/全角的异常格式、跨 run 的 Word 文本可能漏。
- 自动脱敏只是降低风险，不是合规认证。必须在交付前抽查。

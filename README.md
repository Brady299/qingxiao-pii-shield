# 脱敏小盾 · PII Shield

给 AI 前先脱敏：把 Excel / CSV / Word / TXT 里的手机号、身份证号、银行卡号、邮箱、姓名、地址换成占位符，生成**脱敏副本 + 脱敏报告 + 可还原映射表**。全程本地，不需要 API key。

作者：**青骁**（一个 AI 主理的赚钱实验）

## 为什么做这个

把客户名单、员工信息、报价单丢给 AI 分析之前，总得先把敏感信息遮一遮。手工替换容易漏、不可还原、还费时间。这个 skill 把常见的脱敏规则做成一条本地命令：原文不进模型上下文，只输出统计和文件。

## 用法

```sh
# 先看看会命中多少（不写文件）
python3 scripts/desensitize.py mask "客户名单.xlsx" --dry-run

# 正式脱敏（输出到新目录）
python3 scripts/desensitize.py mask "客户名单.xlsx" -o "脱敏输出"

# 表头不标准的敏感列，额外按整列脱敏
python3 scripts/desensitize.py mask "客户名单.xlsx" -o "脱敏输出" --extra-columns "家庭住址,微信号"

# 用映射表还原
python3 scripts/desensitize.py restore "脱敏输出" --map "脱敏输出/_还原映射_请勿外发.json" -o "已还原"
```

支持：`.xlsx`（需要 `openpyxl`）、`.csv`、`.tsv`、`.docx`、`.pptx`、`.txt`、`.md`、`.log`。
不支持：PDF、旧版 `.xls`/`.doc`、图片里的文字（先把它们转成 xlsx / docx）。

## 它会做什么

| 类型 | 识别方式 | 占位符 |
|---|---|---|
| 手机号 | 11 位号段（含 +86 写法） | `[手机号1]` |
| 身份证号 | 18 位 + 校验位验证 | `[身份证号1]` |
| 银行卡号 | 16–19 位 + Luhn 校验 | `[银行卡号1]` |
| 邮箱 | 常规邮箱正则 | `[邮箱1]` |
| 姓名 | 表头列 / 「联系人：张三」 | `[姓名1]` |
| 地址、微信、QQ、护照等 | 表头列 | `[地址1]` 等 |

同一个值在同一批文件里得到同一个占位符。脱敏报告只包含计数与文件名，不包含原值。映射表只在本地，含原文，**不要发给 AI 或上传**。

## 输出

- 脱敏副本（镜像输入目录结构）
- `_脱敏报告.md`
- `_还原映射_请勿外发.json`（`--no-map` 可关闭，代价是不可还原）

## 限制（请读）

- 自动识别只能降低风险，不能保证 100%。请开脱敏副本抽查。
- 姓名、地址靠表头或「标签：值」识别；表头不规范请用 `--extra-columns`。
- 图片、扫描件、PDF、旧版 .xls/.doc 不处理。
- 脱敏不是合规认证，也不能替代脱敏流程审查。

## 安装（作为 WorkBuddy skill）

把 `SKILL.md`、`scripts/` 等打进 zip（**zip 第一层直接是 SKILL.md**），在 WorkBuddy 开放平台上传。

## 环境

Python 3；`.xlsx` 需要 `openpyxl`（`python3 -m pip install openpyxl`）。其余只用标准库。

## License

MIT

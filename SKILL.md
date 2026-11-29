---
name: chinese-ref-crossref-fixer
description: 中文论文/开题报告/课程作业 docx 的参考文献"最后一公里"整理：把乱格式参考文献列表规范为 GB/T 7714-2015 风格，重建 Word 自动编号 + 正文上标 REF 交叉引用，输出修复后 docx 与核对报告。触发词：整理参考文献、参考文献格式、交叉引用、GB/T 7714、引用编号、reference formatting。
---

# chinese-ref-crossref-fixer — 中文论文参考文献格式整理 + 交叉引用重建

把"论文已写完、文末参考文献格式混乱、正文引用是手打 [n]"的 docx，一步整理为：
文献列表 Word 自动编号（`[%1]`）+ 每条书签 + 正文上标 `REF` 交叉引用域（可点击跳转、增删条目后编号自动跟随）。

## 核心契约（必须遵守）

1. **你（宿主 LLM）只做语义工作**：把文献字符串解析成结构化字段、处理存疑项、向用户提问。
2. **所有编号、格式字符串、XML 改写由 `scripts/refkit.py` 确定性完成**。
   - 禁止手写或手改 docx XML。
   - 禁止手改 `rendered` 字符串；要改就改 `fields` 后重跑 `render`。
   - 缺页码/卷期等信息时**绝不编造**，留空并让 warning 进报告。
3. `document.json`（extract 输出）对你只读；`plan.json` 中所有锚点一律指**原始文档**坐标。
4. 存疑条目（`needs_review` 非空或 `confidence < 0.8`）必须先向用户展示 before/after 并获确认；
   用户不答复则设 `keep_original: true` 降级（保留原文，仅编号与建引用）。

## 环境

- Python ≥ 3.9，**零第三方依赖**。脚本路径：`scripts/refkit.py`（相对本 skill 目录）。
- Windows 控制台已内置 UTF-8 处理。

## 工作流（按序执行）

```bash
# 1. 提取文档结构（段落/run/引用候选/文献列表区/编号信息）
python scripts/refkit.py extract 输入.docx -o document.json

# 2. 你来解析：读 document.json 的 list_region.entries[].body，
#    按 references/gbt7714-rules.md 与 references/parsing-examples.md
#    把每条拆成 fields，写 entries.json（schema 见 references/json-schema.md）。
#    label_number 用原手打编号；source_p_index 用 extract 给出的 p_index。

# 3. 确定性渲染 + lint（回填 rendered / warnings）
python scripts/refkit.py render entries.json

# 4. 确认门：把 warnings、needs_review、低置信度条目逐条 before/after 展示给用户，
#    获确认或降级（keep_original）后再继续。

# 5. 生成改写计划（默认按正文首次引用顺序重排；--keep-order 保留原序）
python scripts/refkit.py auto-plan document.json entries.json -o plan.json
#    仅当正文引用不是 [n]→第n条 的默认映射时，你才手工修订 plan.json 的
#    citation_ops[].entry_id；其余字段不要手改。

# 6. 执行 docx 手术
python scripts/refkit.py apply 输入.docx plan.json -o 输出.docx

# 7. 独立校验（11 项断言：编号缓存/无损/域结构/zip 完整性）
python scripts/refkit.py verify 输出.docx --orig 输入.docx --plan plan.json -o report.json

# 8. 人类可读报告
python scripts/refkit.py report report.json -o report.md
```

- verify 失败：读 report.json 的失败项，修订 entries/plan 后重跑 6–7，**最多 2 轮**；
  仍失败则交付原 docx + 诊断说明，不得交付未通过校验的文件。
- 向用户交付：输出.docx + report.md，并提醒"Word 打开后如提示更新域，选是"。

## 识别与排除规则（extract 已内置，解析时须知）

- 引用候选只认 `[1]`–`[999]`；自动排除日期 `[2026-11-20]`、4 位年份、文献列表区自身、已有域缓存。
- 参考文献区 = "参考文献/主要参考文献"标题段后连续的 `[n]` 手打段或 `[%1]` 自动编号段。
- 正文在表格里也能处理（全局段落序遍历）。

## 重排语义

默认 `reorder_by_first_cite=true`：列表按正文首次引用顺序重排（GB/T 7714 顺序编码制），
REF 域指向书签因此自动保持正确；编号缓存由脚本按最终顺序重算。报告含旧→新编号映射。
导师/期刊要求固定顺序时用 `--keep-order`。

## 参考文件

- `references/gbt7714-rules.md` — 字段 schema 摘要 + 渲染规则（中英作者、类型标识、标点）
- `references/json-schema.md` — document/entries/plan/report 四个 JSON 的完整定义
- `references/parsing-examples.md` — 10 条真实难例（arXiv/标准/译著/团体标准/缺页码等）
- `tests/render-cases.json` — 41 条 golden 渲染用例（fields→期望字符串，双端一致性断言）
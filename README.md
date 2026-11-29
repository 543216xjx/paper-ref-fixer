# chinese-ref-crossref-fixer — 中文论文参考文献格式与交叉引用整理 Skill

把中文 Word 文档（论文/开题报告/课程作业）里**手打、格式混乱的参考文献列表**，一键整理成 GB/T 7714-2015 风格：

- 乱格式条目 → 规范著录（作者截断"等/et al."、期号去零、DOI 剥离、类型标识 [J]/[M]/[C]/[D]/[S]/[R]/[EB]）
- 参考文献列表 → Word **自动编号** `[1]…[n]`（悬挂缩进）
- 正文 `[1][2]` 手打引用 → **上标 REF 交叉引用域**，可点击跳转，删改条目后编号自动联动
- 默认按正文**首次引用顺序重排**（可关），报告给出重排映射
- 全程**无损**：表格、图片、样式、其余段落字节级不动，11 项自动校验

## 核心设计：LLM 只做语义，代码做确定性输出

宿主大模型（Qoder / Claude Code / 任意支持 Skill 的 Agent）**只负责把条目解析成结构化字段**（entries.json）；编号、格式渲染、docx XML 改写全部由零依赖 Python 脚本 `scripts/refkit.py` 确定性完成，**杜绝幻觉进入输出文档**。解析存疑的条目会停下来问你，不答则保留原文只建编号和引用。

## 安装

依赖：Python ≥ 3.9（无任何第三方包）。

把整个 `chinese-ref-crossref-fixer/` 文件夹放进宿主 Skill 目录：

| 宿主 | 目录 |
|---|---|
| Qoder | 项目 `.qoder/skills/` 或用户级 skills 目录 |
| Claude Code | `~/.claude/skills/` |
| 其他 Agent | 任何能让模型读到 `SKILL.md` 并按其执行 bash 的环境 |

也可以不装 Skill：直接把你的 Agent 指向 `SKILL.md`，让它按其中工作流执行。

## 使用

对宿主说：

> 帮我整理这篇 docx 的参考文献格式和正文交叉引用：`我的论文.docx`

Agent 会按 SKILL.md 的 8 步执行：extract → 语义解析 → render → **向你确认存疑条目** → auto-plan → apply → verify → report。产出 `xxx-整理后.docx` + `report.md`。

常用开关（告诉 Agent 即可）：
- "保留原编号顺序"（默认按首次引用重排）
- "保留 DOI"（默认剥离）

## 测试教程（5 分钟验收）

**① 渲染 golden 断言**（41 条真实难例 fields→期望字符串，无需任何 docx）：

```bash
python -c "import json,sys; sys.path.insert(0,'scripts'); import refkit; \
g=json.load(open('tests/render-cases.json',encoding='utf-8')); \
bad=[c['id'] for c in g['cases'] if refkit.render_entry(c['fields'],c['options'])[0]!=c['expected']]; \
print('FAIL:',bad) if bad else print('golden 41/41 OK')"
```

**② 无损冒烟**（用你自己的任意 docx，不改内容，验证 XML 往返不损坏）：

```bash
python scripts/refkit.py roundtrip 你的文档.docx -o rt.docx
# 期望：root_tag=True text=True；用 Word 打开 rt.docx 应无异常
```

**③ 完整流程**：把任意含 `[n]` 参考文献列表的 docx 交给装好 Skill 的 Agent，检查输出三件事：
1. 参考文献自动编号 `[1]–[n]`，悬挂缩进对齐；
2. 正文引用全部上标，Ctrl+点击可跳转到对应条目；
3. 表格与其余内容与原文完全一致（verify 报告 11 项全绿）。

## 目录结构

```
SKILL.md                      # 宿主 LLM 工作流契约（8 步 + 禁令）
scripts/refkit.py             # 零依赖引擎：extract/render/auto-plan/apply/verify/report/roundtrip
references/gbt7714-rules.md   # 著录渲染规则（含目标模板实例）
references/json-schema.md     # document/entries/plan/report 四个 JSON schema
references/parsing-examples.md# 10 条真实难例（arXiv/译著/标准/缺页码/零填充…）
tests/render-cases.json       # 41 条 golden 渲染用例
```

## 已知边界

- 输入须为 `.docx`（不支持 .doc / WPS 专有格式，另存为 docx 即可）。
- 只处理"参考文献"标题后的 `[n]` 条目列表与正文 `[n]` 引用；脚注/尾注引用不在 MVP 范围。
- 缺页码等缺失信息**只警告不编造**；arXiv 类型标识等存疑项交人工确认。
- 打开输出文档时 Word 可能提示"更新域"（updateFields 已置位），选"是"即可；缓存编号已写正确，不更新也显示正常。

## Roadmap

- CrossRef / DOI 真实性核验
- 自定义模板克隆模式（以任意 docx 为格式权威）
- 网页版（纯前端，Qoder Sites 在线体验）

## License

MIT
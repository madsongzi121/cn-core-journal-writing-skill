# CN Core Journal Writing Skill (CN核心期刊写作skill)

一套面向中文核心期刊论文、学位论文与毕业设计的**跨平台 AI Agent Skill 套件**（支持 macOS 与 Windows）。

它完整沉淀了**从写作风格学习 → 知网文献检索与分析 → 分类型大纲生成 → 逐章起草与摘要结论 → 三层全文审查 → 降重与降 AIGC 改写 → 一键 Word 规范排版**的全流程方法论，同时支持**按阶段单独调用**——无论是从零起草、修改初稿、降低查重与 AI 痕迹，还是仅将 Markdown 排成符合期刊规范的 Word 文档，都可以直接切入对应模块，无需机械从头执行。

---

## 工作流与按需路径（AI 如何按不同阶段使用本套件）

```mermaid
flowchart TD
    Start["用户输入需求 / 提供材料"] --> Router["SKILL.md 总入口<br/>识别当前写作阶段与已有材料"]
    Router -->|Path A: 从零撰写新论文| S00["00 风格学习<br/>提取个人写作特征"]
    S00 --> S01["01 文献分析<br/>单篇精读 / 多篇对比 / 综述梳理"]
    S01 --> S02["02 大纲生成<br/>按综述/实验/设计/理论型搭骨架"]
    S02 --> S03["03 章节写作<br/>禁词清单 + 句式节奏控制"]
    S03 --> S04["04 摘要与结论<br/>摘要四要素 + 结论三部分"]
    Router -->|Path B: 仅修改与润色初稿| S05["05 全文审查<br/>叙事主线 + 分维度问题 + 10类硬伤"]
    S04 -.完整闭环.-> S05
    Router -->|Path C: 仅降重与去AI味| S06["06 降重改写<br/>降查重率 + 降 AIGC 检测率"]
    S05 -.完整闭环.-> S06
    Router -->|Path D: 仅Markdown转Word排版| S07["07 排版输出<br/>format_docx.py 一键生成规范 .docx"]
    S06 -.完整闭环.-> S07
```

---

## 模块一览（8 个子模块 + 配套脚本）

| 序号 | 模块名称 | 核心职责 | 适用场景 |
| :--- | :--- | :--- | :--- |
| **00** | [`00-风格学习`](skills/00-风格学习.md) | **个人文风特征提取** | 提供 2–3 段本人既往文稿，提取句式与行文习惯，减少机器生成感 |
| **01** | [`01-文献分析`](skills/01-文献分析.md) | **多模式文献精读与对比** | 支持单篇精读、多篇对比与综述梳理；缺文献时可按需调用内置知网配件检索题录 |
| **02** | [`02-大纲生成`](skills/02-大纲生成.md) | **分类型论文大纲设计** | 先确认论文类型（综述型 / 实验型 / 设计型 / 理论型），输出章节结构与字数分配 |
| **03** | [`03-章节写作`](skills/03-章节写作.md) | **正文分章起草** | 按大纲逐章写作，执行 AI 套话禁词清单与长短句节奏控制，严禁编造数据与文献 |
| **04** | [`04-摘要与结论`](skills/04-摘要与结论.md) | **摘要与结论规范核验** | 按「目的 / 方法 / 结果 / 结论」四要素写摘要，确保结论与摘要分工清晰不重复 |
| **05** | [`05-全文审查`](skills/05-全文审查.md) | **三层结构化全文审稿** | 逐段定位叙事主线断裂、论证薄弱与 10 类常见硬伤，每条意见均可直接落地修改 |
| **06** | [`06-降重改写`](skills/06-降重改写.md) | **降查重与降 AIGC 改写** | 通过 8 条预防规则与 6 条改写策略，在保留学术原意和术语前提下降低重复率与 AI 痕迹 |
| **07** | [`07-排版输出`](skills/07-排版输出.md) | **中文期刊规范 Word 排版** | 运行 `scripts/format_docx.py` 自动生成 A4、三线表、引用 `[1-3]` 上标、页码与 GB/T 7714 参考文献悬挂缩进 |

---

## 快速安装与使用

### 1. 加载到 AI 工具（Claude Code / Codex / Antigravity / Cursor / DeepSeek Harness）
将本仓库放入对应工具的 skills 目录即可自动识别：
- **Claude Code**：`~/.claude/skills/cn-core-journal-writing-skill/`
- **Codex / Antigravity**：`.agents/skills/cn-core-journal-writing-skill/` 或 `~/.codex/skills/cn-core-journal-writing-skill/`
- **DeepSeek Harness**：`~/.dsh/skills/cn-core-journal-writing-skill/`

在对话开头可直接说明需求，例如：
> 「请先阅读 `SKILL.md`，根据我提供的选题与写作样本，从 `00-风格学习` 和 `02-大纲生成` 开始执行。」
> 或仅单步调用：「请按 `05-全文审查` 检查这份初稿，列出具体问题位置与修改方案。」

### 2. 本地脚本运行（macOS 与 Windows 通用）

```bash
# 1) 环境依赖自检（macOS/Linux 用 python3，Windows 用 python）
python3 scripts/check_env.py

# 2) 安装 Word 排版依赖
pip3 install python-docx          # Windows: python -m pip install python-docx

# 3) 将 Markdown 论文一键排成规范 Word 文档
python3 scripts/format_docx.py 论文.md 输出成品.docx

# 4)（可选）按需调用内置知网配件检索中文文献题录（需 Node.js 22+ 与本机 Chrome）
node cnki.cjs doctor
node cnki.cjs search --topic "你的研究主题" --out "work/search"
```

> 知网检索、断点续跑与证据交接规范详见 [shared/cnki-workflow.md](shared/cnki-workflow.md)。已有文献或仅改稿/排版时可完全跳过在线检索。

---

## 仓库结构

```text
cn-core-journal-writing-skill/
├── README.md
├── SKILL.md
├── cnki.cjs
├── skills/
│   ├── 00-风格学习.md
│   ├── 01-文献分析.md
│   ├── 02-大纲生成.md
│   ├── 03-章节写作.md
│   ├── 04-摘要与结论.md
│   ├── 05-全文审查.md
│   ├── 06-降重改写.md
│   └── 07-排版输出.md
├── scripts/
│   ├── check_env.py
│   ├── format_docx.py
│   ├── cnki.cjs
│   └── cnki-handoff.cjs
├── shared/
│   └── cnki-workflow.md
├── docs/
└── .agents/skills/cnki-download-local/
```

---

## 核心学术与工程原则

- **先学文风再动笔**：优先提取用户自身写作特征，结合禁词清单与节奏控制，避免千篇一律的 AI 套话。
- **不编造事实与引文**：用户未提供的数据、实验结果、图表或文献一律留白或提示补充，禁止杜撰。
- **真实 Word 结构输出**：排版脚本生成标准 `w:tbl` 三线表、Word `PAGE` 页码域与 `w:outlineLvl` 大纲层级，支持自动目录更新，兼容 Windows 与 macOS 版 Word。
- **跨平台开箱即用**：内置独立知网检索配件，自动兼容 Windows UTF-8 BOM 与终端编码，无需额外配置外部依赖目录。

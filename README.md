# CN核心期刊写作skill · CN Core Journal Writing Skill

> **中文简介**：面向中文核心期刊论文、学位论文与毕业设计的 AI 写作工作流 Skill。把「学你的文风 → 查知网文献 → 定大纲 → 写正文 → 审逻辑 → 降重去 AI 味 → 自动排成 Word」拆成 8 个清晰步骤，按需拿来就能用。
>
> **English Summary**: An end-to-end AI Agent Skill for writing, reviewing, de-AI rewriting, and Word-formatting Chinese core-journal papers and theses (with optional local CNKI retrieval). Works out of the box on macOS and Windows.

![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows-blue)
![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB)
![Node](https://img.shields.io/badge/Node.js-22%2B%20(CNKI%20Optional)-339933)
![License](https://img.shields.io/badge/License-MIT-green)

![CN核心期刊写作skill 流程图](assets/workflow-overview.png)

---

## 一、用大白话说，这玩意儿是干嘛的？

很多人让 AI 写中文论文，最头疼三件事：
1. **AI 味太重**：满篇「综上所述」「显著提升」「值得注意的是」，导师一眼看穿，AIGC 检测直接爆红；
2. **逻辑散、瞎编数**：写到后面忘了前面提过什么问题，还顺手编造不存在的数据和文献；
3. **Word 排版折磨人**：手动调宋体/黑体、三线表、引用角标 `[1-3]` 上标、参考文献悬挂缩进，改一次掉一层皮。

**这套 Skill 就是帮你把这三件事一次解决的「论文施工手册 + 自动化脚本包」**：
- 先喂给 AI 2～3 段你自己以前写的文字，让它**先学你的说话习惯**再动笔；
- 内置 **AI 套话禁词清单** 与 **降重/降 AIGC 改写手法**；
- 写完的 Markdown 论文，跑一行 Python 脚本，**直接变成符合中文期刊规范的 `.docx` Word 文件**（A4 纸、三线表、页码、引用上标、参考文献悬挂缩进全自动搞定）；
- 没文献时，还能按需调用内置的**本地知网检索配件**帮你查题录。

> 💡 **不用从头走到尾！** 你完全可以只用其中一步——比如论文已经写好了，只想让它帮你**全文挑刺**、**降重去 AI 味**，或者**一键排版出 Word**，直接调用对应模块就行。

---

## 二、它适合谁？

| 适合用 👍 | 不适合 / 需注意 ⚠️ |
|---|---|
| 准备投中文核心期刊 / 写毕业论文 / 写课程长论文的研究生、本科生 | 想一键输入标题就凭空「编出」整篇带假数据的论文（本 Skill 严禁编造数据与文献） |
| 已经写了初稿，想系统**查逻辑漏洞、去 AI 味、排 Word 格式** | 需要几百篇文献做统计编码 + 画图（请用姐妹仓库 [CN综述写作skill](https://github.com/madsongzi121/cn-review-writing-skill)） |
| 使用 Claude Code / Codex / Antigravity / DeepSeek / ChatGPT / Gemini 的人 | — |

---

## 三、完整工作流长什么样？

```mermaid
flowchart LR
    A["00 风格学习<br/>学你的文风"] --> B["01 文献分析<br/>单篇/对比/综述"]
    B --> C["02 大纲生成<br/>按论文类型搭骨架"]
    C --> D["03 章节写作<br/>禁词+节奏控制"]
    D --> E["04 摘要与结论<br/>四要素核验"]
    E --> F["05 全文审查<br/>三层挑刺"]
    F --> G["06 降重改写<br/>降查重+降AIGC"]
    G --> H["07 排版输出<br/>一键生成Word"]
```

| 编号 | 模块 | 大白话说明 |
|---|---|---|
| `00` | [风格学习](skills/00-风格学习.md) | 贴 2～3 段自己写的文字，让 AI 模仿你的语气，告别机器味 |
| `01` | [文献分析](skills/01-文献分析.md) | 帮你精读单篇、对比多篇或梳理综述；缺文献时可调用内置知网检索 |
| `02` | [大纲生成](skills/02-大纲生成.md) | 按综述型 / 实验型 / 设计型 / 理论型生成对应章节骨架和字数分配 |
| `03` | [章节写作](skills/03-章节写作.md) | 逐章起草，强制执行禁词表与长短句节奏，不编造事实 |
| `04` | [摘要与结论](skills/04-摘要与结论.md) | 对照「目的/方法/结果/结论」四要素写好摘要，结论不与摘要重复 |
| `05` | [全文审查](skills/05-全文审查.md) | 不说空话表扬，逐段挑出主线断裂、论证薄弱和 10 类常见硬伤 |
| `06` | [降重改写](skills/06-降重改写.md) | 8 条预防规则 + 6 条改写策略，同时压低查重率和 AIGC 检测率 |
| `07` | [排版输出](skills/07-排版输出.md) | 用 `scripts/format_docx.py` 把 `.md` 一键转成规范 Word 文档 |

---

## 四、3 分钟快速上手（Mac / Windows 通用）

### 方式 A：放到 AI 工具的 Skill 目录（推荐）

克隆仓库后，放到你所用工具的 skills 目录即可自动识别：
- **Claude Code**：`~/.claude/skills/cn-core-journal-writing-skill/`
- **Codex**：`~/.codex/skills/cn-core-journal-writing-skill/`
- **DeepSeek Harness**：`~/.dsh/skills/cn-core-journal-writing-skill/`

> 没有 Skill 系统的网页版 AI（ChatGPT / Gemini / Kimi 等）也能用：直接把 [SKILL.md](SKILL.md) 和对应阶段文件的内容粘进对话框即可。

### 方式 B：直接对 AI 这样说（复制即用）

- **从头写论文**：「用 `cn-core-journal-writing-skill`，先学一下我发给你的这三段写作风格，然后帮我查一下【你的选题】的中文文献，再给大纲。」
- **只审稿/改稿**：「用 `05-全文审查` 帮我审这篇初稿，重点查叙事主线和论证漏洞，不要客套。」
- **只降重去 AI 味**：「用 `06-降重改写` 处理下面这三段正文，保留专业术语和原意，去掉 AI 套话。」
- **只排 Word**：「运行 `scripts/format_docx.py` 把我的 `论文.md` 排成规范 Word 文档。」

### 常用本地脚本命令

**1）检查本机环境（装完先跑一次）**
```bash
# macOS / Linux
python3 scripts/check_env.py

# Windows (PowerShell / CMD)
python scripts/check_env.py
```

**2）安装排版必需依赖**
```bash
# macOS / Linux
pip3 install python-docx

# Windows
python -m pip install python-docx
```

**3）把 Markdown 一键排成规范 Word**
```bash
# macOS / Linux
python3 scripts/format_docx.py 论文.md 输出成品.docx

# Windows
python scripts/format_docx.py 论文.md 输出成品.docx
```

**4）（可选）用内置知网配件查题录**（需本机 Chrome + Node.js 22+）
```bash
node cnki.cjs doctor
node cnki.cjs search --topic "你的研究主题" --out "work/search"
```
> 详细知网检索与交接说明见 [shared/cnki-workflow.md](shared/cnki-workflow.md)。已有文献时可完全跳过这一步。

---

## 五、自动 Word 排版包含哪些规范？

| 排版项 | 默认规范（可在 `format_docx.py` 顶部自由修改） |
|---|---|
| 纸张与边距 | A4（21.0×29.7cm），上下 2.54cm、左右 3.0cm |
| 页码 | 页脚居中 `— 1 —`（Word 自动 `PAGE` 域，非手打数字） |
| 标题层级 | 主标题黑体三号 16pt；一级黑体四号 14pt；二级黑体小四 12pt；三级宋体五号 10.5pt（均带大纲级别，可自动生成目录） |
| 正文 | 宋体五号 10.5pt + 西文/数字 Times New Roman，首行缩进 2 字符，1.5 倍行距，支持 `**加粗**` |
| 引用角标 | `[1]`、`[1,3]`、`[2-4]` 自动转为右上标 |
| 表格 | 真实 Word 三线表（顶线/底线 1.5pt，表头栏目线 0.75pt，无竖线） |
| 参考文献 | GB/T 7714 顺序编码，宋体小五 9pt，悬挂缩进 2 字符 |

---

## 六、目录结构

```text
cn-core-journal-writing-skill/
├── SKILL.md                  # AI 技能总入口
├── README.md                 # 本说明文档
├── cnki.cjs                  # 知网本地检索快捷入口
├── skills/                   # 00~07 分阶段写作/审查/降重/排版指南
├── scripts/
│   ├── check_env.py          # 跨平台环境自检（Mac/Windows）
│   ├── format_docx.py        # Markdown → 规范 Word 排版脚本
│   ├── cnki.cjs              # 知网检索入口
│   └── cnki-handoff.cjs      # 知网题录证据交接脚本
├── shared/cnki-workflow.md   # 知网检索与交接规范
├── docs/                     # 使用说明书 / FAQ / 更新日志
└── .agents/skills/cnki-download-local/  # 内置共享知网配件
```

---

## 七、系列仓库

- **CN核心期刊写作skill**（本仓库）：单篇核心期刊 / 学位论文写作、审查、降重、Word 排版
- **[CN综述写作skill](https://github.com/madsongzi121/cn-review-writing-skill)**：大批量文献全景统计、自动制图、多智能体长篇综述与审核闭环
- **[毕设开题研究skill](https://github.com/madsongzi121/thesis-proposal-research-skill)**：12 模块毕设开题、文献计量防伪、学术史谱系与 Word 保护性批注修订

## License

MIT

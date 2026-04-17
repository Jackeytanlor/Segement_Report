# Segement_Report

中文 / English

`Segement_Report` 是一个用于生成细分市场分析报告的 Codex skill 仓库，重点是把研究输入整理成结构化内容，并输出为完整、可阅读、可汇报的 Word 文档。  
`Segement_Report` is a Codex skill repository for building segmented market analysis reports, with a focus on turning research inputs into structured content and exporting them as complete, presentation-ready Word documents.

这个仓库当前围绕 `segment-report-docx` skill 组织，默认方法来自“美国车载冰箱细分市场分析报告生成规范”，同时也支持迁移到相邻细分品类，例如宠物冰箱。  
The repository is centered on the `segment-report-docx` skill. Its default method comes from the "US vehicle fridge segment report specification", and the same framework can also be adapted to adjacent categories such as pet fridges.

## What This Repo Does / 这个仓库解决什么问题

这个仓库适合下面这类任务：  
This repo is designed for tasks like these:

- 生成细分市场报告，而不是只输出零散分析文字。  
  Generate a true segment report instead of loose research notes.
- 对候选细分市场做优先级判断，并落到产品、渠道、定价、服务动作。  
  Prioritize candidate segments and translate conclusions into product, channel, pricing, and service actions.
- 把 `KANO` 与 `$APPEALS` 联动起来，而不是只做竞品横向对比。  
  Connect `KANO` and `$APPEALS` instead of stopping at a simple competitor comparison.
- 输出最终 `.docx` 文件，适合内部汇报、管理层讨论和决策评审。  
  Export a final `.docx` deliverable suitable for internal review, management discussion, and decision making.

## Repository Highlights / 仓库亮点

- `SKILL.md` 定义了 skill 触发条件、输入归一化方式、标准报告结构和 Word 导出规则。  
  `SKILL.md` defines the trigger conditions, input normalization flow, report structure, and Word export rules.
- `scripts/build_report.py` 使用 `python-docx` 将结构化 JSON payload 渲染为 `.docx`。  
  `scripts/build_report.py` uses `python-docx` to render a structured JSON payload into a `.docx` file.
- `examples/pet-fridge/` 提供了“宠物冰箱细分市场”测试样例。  
  `examples/pet-fridge/` includes a pet-fridge sample case for validation.
- `examples/bilingual-guide/` 提供了可直接提交给 AI 的中英文复现手册。  
  `examples/bilingual-guide/` contains a bilingual reproduction guide that can be submitted to an AI directly.
- `tests/test_build_report.py` 提供基础渲染验证，确保 Word 输出稳定。  
  `tests/test_build_report.py` provides basic rendering checks to keep the Word output stable.

## Repo Structure / 仓库结构

```text
.
├─ SKILL.md
├─ README.md
├─ assets/
│  ├─ style_config.json
│  └─ bilingual_guide_style.json
├─ scripts/
│  └─ build_report.py
├─ examples/
│  ├─ pet-fridge/
│  │  ├─ sample_input.md
│  │  ├─ sample_report.json
│  │  └─ pet-fridge-segment-report.docx
│  └─ bilingual-guide/
│     ├─ segment-report-skill-bilingual-guide.json
│     └─ segment-report-skill-bilingual-guide.docx
└─ tests/
   └─ test_build_report.py
```

## Core Workflow / 核心使用流程

推荐按下面的顺序使用这个 skill：  
The recommended workflow is:

1. 先整理输入资料：市场基础盘、量化研究、深访材料、竞品与业务资料。  
   First normalize the inputs: market base data, quantitative research, interviews, and business or competitor materials.
2. 识别分析锚点与切分轴：人群、载体、场景、任务、渠道、价格带、安装约束。  
   Identify the analytical anchor and segmentation axes: user, carrier, scenario, task, channel, price band, and installation constraints.
3. 构建候选细分市场，并做筛选与优先级判断。  
   Build candidate segments, then screen and prioritize them.
4. 对重点细分市场展开 `KANO` 与 `$APPEALS` 分析。  
   Run `KANO` and `$APPEALS` for the priority segments.
5. 形成结构化 payload，并通过脚本导出为 Word。  
   Build a structured payload and export it to Word through the script.

## Skill Output Model / Skill 输出模型

这个仓库的 Word 渲染器基于一个简单稳定的中间层。  
The Word renderer in this repo relies on a simple, stable intermediate structure.

结构化报告至少包含：  
The structured report should contain at least:

- `meta`：标题、副标题、作者、日期等。  
  `meta`: title, subtitle, author, date, and similar metadata.
- `sections`：按顺序排列的内容块。  
  `sections`: ordered report blocks.
- 支持的 block 类型为 `heading`、`paragraph`、`bullet_list`、`table`。  
  Supported block types are `heading`, `paragraph`, `bullet_list`, and `table`.

## Quick Start / 快速开始

### 1. Install Python Dependencies / 安装依赖

```powershell
python -m pip install --user python-docx pytest
```

### 2. Generate the Sample Report / 生成样例报告

```powershell
python "D:\Jackey\docs\superpowers\skills\segment-report-docx\scripts\build_report.py" ^
  --input "D:\Jackey\docs\superpowers\skills\segment-report-docx\examples\pet-fridge\sample_report.json" ^
  --output "D:\Jackey\docs\superpowers\skills\segment-report-docx\examples\pet-fridge\pet-fridge-segment-report.docx" ^
  --style "D:\Jackey\docs\superpowers\skills\segment-report-docx\assets\style_config.json"
```

### 3. Run Tests / 运行测试

```powershell
python -m pytest "D:\Jackey\docs\superpowers\skills\segment-report-docx\tests\test_build_report.py" -q -p no:cacheprovider
```

## AI Reproduction Guide / AI 复现手册

如果你的目标是“把这个 skill 的方法完整交给 AI，让它一步步复现生成细分市场报告”，请直接看下面这组文件：  
If your goal is to hand the full method to an AI and reproduce the report step by step, start with these files:

- [examples/bilingual-guide/segment-report-skill-bilingual-guide.docx](examples/bilingual-guide/segment-report-skill-bilingual-guide.docx)
- [examples/bilingual-guide/segment-report-skill-bilingual-guide.json](examples/bilingual-guide/segment-report-skill-bilingual-guide.json)
- [assets/bilingual_guide_style.json](assets/bilingual_guide_style.json)

这份双语手册不是纯翻译版，而是面向 AI 执行流程整理过的操作文档，覆盖：  
This bilingual guide is not a literal translation. It is an AI-oriented execution manual covering:

- 复现前需要准备的输入 / required inputs before reproduction  
- 分步骤提示词包 / step-by-step prompt pack  
- 标准报告结构 / standard report structure  
- 高频表格模块 / reusable table modules  
- `KANO` 与 `$APPEALS` 联动规则 / integrated `KANO` and `$APPEALS` rules  
- 宠物冰箱测试样例 / pet fridge validation scenario

## Sample Case / 样例说明

仓库当前自带一个“宠物冰箱细分市场”测试样例，用于验证这套方法是否能迁移到相邻品类。  
The repo currently includes a "pet fridge segmented market" sample to verify that the method can be adapted to an adjacent category.

相关文件：  
Related files:

- [examples/pet-fridge/sample_input.md](examples/pet-fridge/sample_input.md)
- [examples/pet-fridge/sample_report.json](examples/pet-fridge/sample_report.json)
- [examples/pet-fridge/pet-fridge-segment-report.docx](examples/pet-fridge/pet-fridge-segment-report.docx)

## Install as a Codex Skill / 安装为 Codex Skill

如果你希望把它安装到本地 Codex skills 目录，可以把仓库中的 `SKILL.md`、`assets`、`scripts`、`examples` 复制到：  
If you want to install it into your local Codex skills directory, copy `SKILL.md`, `assets`, `scripts`, and `examples` into:

```text
C:\Users\<your-user>\.codex\skills\segment-report-docx
```

安装后重启 Codex，即可让 skill 触发更稳定。  
After installation, restart Codex so the skill can be picked up reliably.

## Design Principles / 设计原则

- 结论先行，再给证据、判断和动作。  
  Lead with conclusions, then show evidence, judgment, and action.
- 表格优先，正文负责解释表格，不把表格降级为附件。  
  Prefer tables first; use prose to explain the tables instead of treating them as optional attachments.
- 明确区分事实、推断和假设。  
  Distinguish facts, inferences, and assumptions explicitly.
- 不过度切分，所有切分都必须服务于进入优先级判断。  
  Avoid over-segmentation; every split must serve prioritization.
- 不只做竞品分析，必须落到产品与商业动作。  
  Do not stop at competitor analysis; translate the work into product and commercial actions.

## Current Validation / 当前验证情况

目前仓库已完成的基础验证包括：  
The repository has already been validated at a basic level:

- `build_report.py` 可成功生成 `.docx` 文件。  
  `build_report.py` successfully generates `.docx` files.
- 测试覆盖标题层级、核心章节和外部样式配置读取。  
  Tests cover heading levels, core sections, and external style configuration loading.
- 双语复现手册和宠物冰箱样例都已实际生成 Word 文件。  
  Both the bilingual guide and the pet-fridge sample have already been exported to Word.

## Notes / 说明

仓库名当前保留为 `Segement_Report`，与 skill 名称 `segment-report-docx` 不完全一致，但不影响使用。  
The repository name remains `Segement_Report`, which does not exactly match the skill name `segment-report-docx`, but this does not affect usage.

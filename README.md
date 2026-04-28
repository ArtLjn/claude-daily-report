<div align="center">

# claude-daily-report

**AI 驱动的工作日报生成器** — 自动从 Claude Code 会话记录中提炼工作成果，一键生成专业 docx 日报

[English](#english) | [中文](#中文)

</div>

---

## 中文

### 它做什么？

每天用 Claude Code（或 Ocean CLI）写代码，到下班时不知道日报写啥？这个 Skill 自动读取你今天的所有会话记录，智能提炼工作内容，生成一份格式规范、内容充实的 Word 日报。

**核心特点：**

- **自动采集** — 从 Claude Code 会话记录中提取今天的工作数据，按项目分组
- **智能润色** — 把"改了 XX 文件"自动改写成"实现了 XX 功能"，用自然的职业语言
- **指标提取** — 自动识别会话中提到的量化指标（准确率、性能提升等）
- **项目过滤** — 支持按项目名过滤，只汇总你关心的项目
- **模板输出** — 基于 docx 模板生成格式规范的日报，A4 页面 + 自定义样式
- **格式校验** — 内置校验脚本，确保日报符合最低行数和章节要求

### 生成效果

```
今日工作

project_a
(1) 完成用户认证模块重构，支持 JWT + Refresh Token 双令牌机制
(2) 修复订单列表分页查询性能问题，接口响应时间降低 40%
(3) 对接第三方支付 SDK，完成微信支付和支付宝支付集成
(4) 优化前端打包配置，构建产物体积减少 35%

project_b
(5) 完成 API 文档自动化生成工具，基于 OpenAPI 3.0 规范

需要的支持
暂无

明日计划
(1) 完成支付回调接口的单元测试
(2) 优化 Redis 缓存策略，降低数据库查询压力
(3) 排查并修复用户反馈的登录态丢失问题
```

### 快速开始

#### 前置依赖

- Python 3.10+
- [ocean-dock](https://github.com/ArtLjn/ocean-dock) — Claude Code 会话管理工具
- [python-docx](https://github.com/python-openxml/python-docx) — Word 文档生成

#### 安装

1. 将本项目作为 Claude Code Skill 安装：

```bash
# 克隆到 Claude Code skills 目录
git clone https://github.com/ArtLjn/claude-daily-report.git ~/.claude/skills/daily-report
```

2. 安装 Python 依赖：

```bash
pip install python-docx ocean-dock
```

#### 使用

在 Claude Code / Ocean CLI 中直接说：

```
/daily-report              # 生成今天所有项目的日报
/daily-report my_project   # 只汇总指定项目
```

或者手动运行脚本：

```bash
# 第一步：采集数据
python3 scripts/collect_data.py > /tmp/daily_report_data.json

# 第二步：生成 docx
python3 scripts/generate_docx.py /tmp/daily_report_data.json

# 第三步（可选）：校验格式
python3 scripts/validate_docx.py ~/Desktop/daily-report/今日日报0428.docx
```

### 项目结构

```
claude-daily-report/
├── SKILL.md                 # Skill 定义文件（Claude Code 识别入口）
├── scripts/
│   ├── collect_data.py      # 数据采集：从会话记录提取工作数据
│   ├── generate_docx.py     # 文档生成：结构化数据 → Word 日报
│   └── validate_docx.py     # 格式校验：检查日报是否符合规范
├── templates/
│   └── template.docx        # 日报 Word 模板
├── README.md
└── LICENSE
```

### 自定义

**模板修改** — 编辑 `templates/template.docx`，支持以下占位符：

| 占位符 | 说明 |
|--------|------|
| `{{work_items}}` | 今日工作内容（自动带序号） |
| `{{support}}` | 需要的支持 |
| `{{plan_items}}` | 明日计划 |

**输出路径** — 默认生成到 `~/Desktop/daily-report/`，可通过 `--output` 参数自定义：

```bash
python3 scripts/generate_docx.py data.json --output /path/to/output.docx
```

### 内容规范

Skill 内置了严格的内容规范，确保日报质量：

- 今日工作不低于 5 条（不足时从 decisions、assistant 摘要中补充）
- 明日计划不少于 3 条（基于遗留问题、未完成任务等多维度生成）
- 工作描述自然真实，像正常工程师写的，不像营销文案

---

<a id="english"></a>

## English

### What does it do?

Use Claude Code (or Ocean CLI) every day but struggle to write your daily report? This Skill automatically reads all your session records, extracts work highlights, and generates a professional Word document.

**Key Features:**

- **Auto Collection** — Extract today's work data from Claude Code session records, grouped by project
- **Smart Polishing** — Rewrites "modified XX file" into "implemented XX feature" naturally
- **Metrics Extraction** — Automatically identifies quantitative metrics (accuracy, performance gains, etc.)
- **Project Filtering** — Filter by project name to summarize only what matters
- **Template Output** — Generates formatted reports based on docx template (A4 + custom styles)
- **Format Validation** — Built-in validation script ensuring reports meet minimum requirements

### Quick Start

#### Prerequisites

- Python 3.10+
- [ocean-dock](https://github.com/ArtLjn/ocean-dock) — Claude Code session manager
- [python-docx](https://github.com/python-openxml/python-docx) — Word document generation

#### Install

```bash
# Clone into Claude Code skills directory
git clone https://github.com/ArtLjn/claude-daily-report.git ~/.claude/skills/daily-report

# Install Python dependencies
pip install python-docx ocean-dock
```

#### Usage

In Claude Code / Ocean CLI:

```
/daily-report              # Report for all projects today
/daily-report my_project   # Only specific project(s)
```

Or run scripts manually:

```bash
# Step 1: Collect data
python3 scripts/collect_data.py > /tmp/daily_report_data.json

# Step 2: Generate docx
python3 scripts/generate_docx.py /tmp/daily_report_data.json

# Step 3 (optional): Validate format
python3 scripts/validate_docx.py ~/Desktop/daily-report/daily_report_0428.docx
```

### Project Structure

```
claude-daily-report/
├── SKILL.md                 # Skill definition (entry point for Claude Code)
├── scripts/
│   ├── collect_data.py      # Data collection from session records
│   ├── generate_docx.py     # Document generation (structured data → Word)
│   └── validate_docx.py     # Format validation
├── templates/
│   └── template.docx        # Word template
├── README.md
└── LICENSE
```

### Customization

**Template** — Edit `templates/template.docx` with these placeholders:

| Placeholder | Description |
|-------------|-------------|
| `{{work_items}}` | Today's work items (auto-numbered) |
| `{{support}}` | Support needed |
| `{{plan_items}}` | Tomorrow's plan |

**Output Path** — Default: `~/Desktop/daily-report/`, customizable via `--output`:

```bash
python3 scripts/generate_docx.py data.json --output /path/to/output.docx
```

### License

MIT License — see [LICENSE](LICENSE) for details.

---

<div align="center">

**Keywords**: Claude Code Skill, daily report generator, AI work summary, docx generation, session analysis, Ocean CLI, Claude Code 会话分析, 工作日报, AI 日报, 自动日报生成

</div>

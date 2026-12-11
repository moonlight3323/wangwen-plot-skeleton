# 网文剧情构建骨架 · wangwen-plot-skeleton

[中文](#中文) · [English](#english)

<a name="中文"></a>
## 中文

一个可安装到任意 Agent Skills 环境（DeepSeek Harness / Claude Code / Codex CLI 等）的**网文剧情构建方法 skill**。它把成套中文网文写作方法论，压成一套"能直接往里填剧情"的骨架与工作表。

**四根主梁**：一级结构（单元故事）× 情绪（折线与缺口）× 期待感（钩子台账）× 七步构思法（循环模板）。

### 能做什么

| 你的需求 | 它会给你 |
|---|---|
| 从零开一本新书 | 地基卡（卖点/核心梗/金手指六问/矛盾网）+ 卷一三幕卷纲 |
| 填一个单元故事 | **七步填空表**：①展示优势→②制造信息差→③第一次摩擦→④各方不看好→⑤爆杀→⑥震惊一圈→⑦盘点收获 |
| 没灵感、憋不出来 | 单元构思五法（爽点五步法 / 人物功能 / 高潮逆推 / 价值改变 / 折线先行） |
| 拉期待、加钩子 | 钩子台账（≥2 长线+1 短线）+ 14 种工具 + 爽点阈值体检 |
| 开篇不会写 | 开篇九问 + 金手指问卷 + 人设五步 |
| 已有稿子做体检 | 单元总检 + 症状→病因对照表 + 毒点一票否决清单 |
| 要桥段、刀子、打斗 | 素材库（35 条刀子、拉情绪六件套、情绪词表） |
| 要可填写文件 | 一条命令生成 10 表 xlsx 工作簿 |

### 安装

```bash
git clone https://github.com/<you>/wangwen-plot-skeleton.git
cd wangwen-plot-skeleton
python scripts/install.py                 # 交互式选择
python scripts/install.py --target dsh    # 或 claude / codex / project / 自定义目录
```

装好后在对话里说「用网文骨架帮我搭第一卷」「这个单元我卡住了，帮我填七步」「检查我这段大纲为什么会扑」，或直接 `/wangwen-plot-skeleton`。

### 生成可填写工作表

```bash
pip install -r requirements.txt      # 只有生成 xlsx 需要 openpyxl，其余脚本纯标准库
python scripts/new_workbook.py --out "我的书-剧情工作表.xlsx" --title "我的书" --units 3
```

产出 10 张表：使用说明 / 地基 / 卷纲三幕 / 单元七步(×N) / 期待感台账 / 情绪折线 / 章纲 / 开篇 / 总检 / 素材库。黄色格子＝待填。仅需 `openpyxl`（见 `requirements.txt`）。

### 目录结构

```
SKILL.md                入口：三条底层逻辑 + 七步速查 + 四条硬标准 + 路由表
references/             10 篇方法论（按需加载）
  01 骨架总览 · 02 七步构思法 · 03 单元构思五法 · 04 期待感工具箱
  05 情绪与铺垫 · 06 卷级与矛盾网 · 07 开篇/金手指/人设 · 08 质检清单
  09 案例拆解 · 10 素材库
assets/剧情构建骨架.md   六层完整单文件版（可直接贴给人当模板）
scripts/new_workbook.py  生成 xlsx 工作表
scripts/install.py       安装器
scripts/validate_skill.py 结构自检
```

### 方法论来源

整理自一套中文网文写作教程（一级结构 / 二级结构三幕式 / 情绪折线 / 手弩理论 / 期待感 / 计划-意外 / 矛盾网 / 七步循环模板），按"一级结构 × 情绪 × 期待感 × 七步构思法"重构为可填空骨架。本仓库只含**提炼后的方法论与工具**，不含原教程原文。

### License

[MIT](LICENSE)。可自由用于商业写作；产出作品版权归你。

<a name="english"></a>
## English

An installable **web-novel plot construction skill** for any Agent Skills host (DeepSeek Harness / Claude Code / Codex CLI...). It turns a body of Chinese web-fiction craft methodology into a fill-in-the-blank skeleton you can pour plot into.

**Four pillars**: primary structure (unit story) × emotion (curve & gap) × anticipation (hook ledger) × seven-step template (repeatable loop).

```bash
python scripts/install.py --target dsh     # dsh | claude | codex | project | <dir>
python scripts/new_workbook.py --out plan.xlsx --title "My Book" --units 3
```

Covers: premise/golden-finger/conflict-web setup, three-act volume outline, the 7-step unit fill-in table, 5 ideation methods, anticipation toolbox, foreshadowing and payoff (fast/precise/harsh), emotion downswing rules (avoid "protagonist abuse"), opening checklist, unit QC + "why did my book flop" diagnosis, and a bank of tragedy beats and hype material.

Methodology distilled from Chinese web-fiction craft courses; this repo ships only the distilled framework and tools, not the original course text. MIT licensed — your manuscripts are yours.
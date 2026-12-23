# 中南财经政法大学本科生毕业论文（设计）格式规范 Skill

依据《中南财经政法大学本科生毕业论文（设计）撰写基本规范（2022年6月修订）》（中南财经政法大学教务部）整理的 AI Agent Skill，支持 **Antigravity** 与 **Codex** 等主流 Agent 工具。除本科生毕业论文（设计）外，课程考核论文与学年论文亦可参照使用。

## 功能概览

- **全量规范内置**：完整覆盖论文 10 大组成部分、装订顺序、页面设置（A4、上3/下2.5/左2.5/右2 cm、1.25倍行距）、分节页眉页脚、四级标题层级、表格/插图/公式编排、数字标点、高频异形词红线（`惟一`/`其他`/`人才`）以及脚注与 10 类参考文献著录标准。
- **渐进式参考文档**：主文件 `SKILL.md` 精炼高频硬性指标，`references/` 按需加载细则与终审清单，减少上下文占用。
- **零依赖自动体检脚本（含假标题与非规范编号识别）**：自带纯 Python 标准库脚本 `scripts/check_text_compliance.py`，可直接扫描 `.docx`、`.md`、`.txt` 论文草稿，自动检查 A4 纸张、页边距、页眉文字、**无 Word 大纲级别/同字号的“假标题”**、**`1. / 1.1 / 1.1.1 / 第X章` 非规范多级编号（并输出标题树与建议映射预览）**、未开启防背题（`keepNext`）的标题、禁用异形词（`唯一`/`其它`/`人材`）、美式千分位逗号、百分比简写、禁用图表公式指代词（`见上表/下表`、`式(X)中`）、顺序词顿号、全角数字及表内“同上/同左”等高频扣分点。
- **拿不准先停下来问**：内置强交互护栏，遇到信息缺失、规范正文与示例差异、学院补充细则不明、引文原文是否替换或大范围改动原稿等拿不准的场景时，会先暂停并给出选项向用户确认，不擅自猜测一口气做完。

## 目录结构

```text
skills/
  zuel-thesis-format/
    SKILL.md                                 # 技能主文件（核心指标 + 工作流）
    agents/
      openai.yaml                            # Codex 界面元数据与默认提示词
    references/
      components-and-layout.md               # 组成部分、页面设置、分节页眉页脚、声明原文
      writing-and-elements.md                # 行文、四级标题、图表公式、数字与红线用词
      references-and-citations.md            # 脚注规则与 10 类参考文献著录模板及示例
      audit-checklist.md                     # 交稿前逐项终审核验清单
    scripts/
      check_text_compliance.py               # .docx / .md / .txt 格式合规自动检查脚本
```

## 安装方法

### 方式一：让 AI 帮你自动安装（推荐，复制即用）

#### 1. 通用 AI 助手（Antigravity / Claude Code / Cursor / Windsurf 等）
直接将下面这段话复制发送给你正在使用的 AI 助手，它会自动下载仓库并安装到当前工具对应的本地 Skills 目录：

```text
请帮我从 GitHub 仓库 https://github.com/shuiyu-1/zuel-thesis-format-skill 安装名为 zuel-thesis-format 的 Skill：
1. 获取该仓库中 `skills/zuel-thesis-format/` 下的全部文件（必须完整保留 `SKILL.md`、`agents/`、`references/` 和 `scripts/` 目录）；
2. 自动安装到你当前工具对应的全局 Skills 目录（例如：Antigravity 为 `~/.gemini/config/skills/zuel-thesis-format`，Claude Code 为 `~/.claude/skills/zuel-thesis-format`，Codex 为 `~/.codex/skills/zuel-thesis-format`；如果你有其他默认 Skills 目录，请先告诉我路径并安装到对应位置）；
3. 安装完成后，检查 `SKILL.md` 和 `scripts/check_text_compliance.py` 是否完整可用，并告诉我下一轮对话如何调用。
```

#### 2. Codex 专用一键安装
直接把下面这段话复制发给 Codex：

```text
请使用 $skill-installer 从 https://github.com/shuiyu-1/zuel-thesis-format-skill 安装以下 Skill：
skills/zuel-thesis-format
```

#### 3. 普通网页版 AI（ChatGPT / Kimi / DeepSeek / 豆包等，不支持本地安装）
点击本页右上角 **Code → Download ZIP** 下载并解压，将 `skills/zuel-thesis-format/SKILL.md` 和 `references/` 下的 4 个 `.md` 文件作为附件发给 AI，并复制发送下面这段话：

```text
我上传了《中南财经政法大学本科生毕业论文（设计）撰写基本规范（2022年6月修订）》的 Skill 规则文件（SKILL.md 及 references 参考文档）。请你在接下来的对话中严格按照这些文件里的规范帮我审查、修改或排版论文；凡是遇到信息缺失、规范与示例不一致、标题层级映射不明或任何拿不准的地方，必须先停下来列出问题和建议向我确认，不要自行猜测或一口气改完。
```

---

### 方式二：手动安装

下载本仓库后，将 `skills/zuel-thesis-format` 整个文件夹（**务必保留其中的 `SKILL.md`、`agents/`、`references/`、`scripts/`**）复制到你所用工具的 Skills 目录中：

| 工具 | Windows 默认目录 | macOS / Linux 默认目录 |
| :--- | :--- | :--- |
| **Antigravity** | `%USERPROFILE%\.gemini\config\skills\zuel-thesis-format` | `~/.gemini/config/skills/zuel-thesis-format` |
| **Codex** | `%USERPROFILE%\.codex\skills\zuel-thesis-format` | `~/.codex/skills/zuel-thesis-format` |
| **Claude Code** | `%USERPROFILE%\.claude\skills\zuel-thesis-format` | `~/.claude/skills/zuel-thesis-format` |
| **仅限单个项目** | `<项目根目录>\.agents\skills\zuel-thesis-format` | `<项目根目录>/.agents/skills/zuel-thesis-format` |

> 安装完成后，新建一轮对话即可自动识别并调用 `zuel-thesis-format`。

## 使用示例

### 格式审查（推荐附带 `.docx` 或 `.md` 文件）
```text
请使用 zuel-thesis-format 技能检查我这篇毕业论文初稿的格式问题，先跑自动检查脚本，再结合规范逐项列出需要修改的地方。
```

### 按规范排版 / 改写参考文献
```text
请按中南财经政法大学本科毕业论文格式规范，帮我把下面这 18 条参考文献重新整理格式并按中文在前、外文在后、著作在前、论文在后及作者拼音/字母顺序排序：
[粘贴文献列表]
```

### 单独运行自动检查脚本
```bash
python skills/zuel-thesis-format/scripts/check_text_compliance.py path/to/your_thesis.docx
```

## 说明

- 本 Skill 依据 2022 年 6 月修订版学校基本规范整理；各学院若另有补充细则（如特定学科引注体例），请以所在学院与指导教师最新通知为准。
- 规范正文与附件示例存在少量细微出入（如摘要/目录页脚独立起序、外文署名姓与名连写等），本 Skill 已在参考文档中明确标注并提示以规范正文条款为准。

## 贡献者

- **[@shuiyu-1](https://github.com/shuiyu-1)**：项目发起人，提供中南财经政法大学 2022 版官方规范、交互护栏设计与实测验收。
- **Antigravity（Google DeepMind）**：AI 协作贡献，负责规范条款梳理、Skill 结构编写、假标题与格式合规体检脚本实现及文档维护。

# Paper Format · 中文论文排版

把论文原稿和期刊 Word 模板交给 Codex，先看格式差异和排版计划。确认后，`$paper-format` 会在模板副本上排版，交付一份 DOCX 和一份独立的检查清单。

## 直接安装

**在 Codex 对话框中粘贴这句话即可。**

```text
请用 $skill-installer 从 https://github.com/TobyKSKGD/paper-format/tree/main/skills/paper-format 安装 paper-format。
```

也可以在 macOS 或 Linux 终端运行下面的命令。需要 Python 3 和 Codex 自带的 `skill-installer`。

```bash
python3 "${CODEX_HOME:-$HOME/.codex}/skills/.system/skill-installer/scripts/install-skill-from-github.py" \
  --repo TobyKSKGD/paper-format --path skills/paper-format
```

两种方式任选一种。安装后重启 Codex，在新对话里输入 `$paper-format` 即可调用。若提示目标目录已存在，请先检查已安装的版本，保留自己的修改。

## 第一次使用

在同一工作目录放入论文原稿和期刊模板（均为 `.docx`）。有投稿须知时也一起放入，然后把下面的文件名换成你的实际文件名。

**只想知道哪里不符合模板？**

```text
$paper-format 对照《期刊模板.docx》检查《论文原稿.docx》。
重点看摘要、各级标题、图表题注和参考文献编号。
只列出差异、依据和需要我确认的问题，不生成新稿。
```

**想按模板生成排版稿？**

```text
$paper-format 请把《论文原稿.docx》按《期刊模板.docx》排版。
保留模板末尾的授权书和编辑部填写栏，正文和参考文献顺序不变。
先给我看替换范围和编号对照，等我确认后再生成副本和检查清单，放进 output/。
```

## 如何看结果

| 位置或标记 | 含义 |
| --- | --- |
| `output/` | 排版稿及对应的检查清单。先看未验证项、待补资料和需要复核的图表。 |
| `work/` | 临时副本、对象清单、审计记录和渲染结果，供核对和修订使用。 |
| 红色文字 | 缺少作者信息等资料时保留的模板示例。请用真实内容替换。 |
| 蓝色文字或图题 | 已有内容需要作者复核或修改，例如需要重绘的图片。 |

原稿和模板保持原样。投稿前请检查所有标记，移除提示并恢复正式文字颜色。在目标 Word 或 WPS 环境中复核分页、字体和复杂对象，特别是跨页表格、公式和浮动图片。缺少渲染工具或所需字体时，清单会注明哪些页面尚未验证。

## 单独检查 DOCX 元数据

随附的 [审计脚本](skills/paper-format/scripts/audit_docx.py) 只用 Python 3 标准库，可独立运行。安装后，在稿件所在目录执行以下命令。

```bash
python3 "${CODEX_HOME:-$HOME/.codex}/skills/paper-format/scripts/audit_docx.py" \
  "排版稿.docx" --template "期刊模板.docx" > audit.json
```

脚本只读文件，将文档属性、批注、修订标记、外部链接、媒体哈希等写入 JSON。可省略 `--template` 及其文件名。提供模板时，`template_part_comparison` 会标明两份文件共有的属性、批注和人员信息等指定部件是否逐字节相同。版式和正文仍需另外核对。

**分享前请检查隐私。** 审计报告可能含本地路径、作者姓名、批注原文和链接。脚本不会清除数据，也无法覆盖所有图片元数据或私有格式。

## 技能文件

- [SKILL.md](skills/paper-format/SKILL.md) 说明如何识别输入、确认保留区域、制定计划和交付稿件。
- [DOCX 操作与检查](skills/paper-format/references/docx-method.md) 介绍样式继承、图表迁移、编号、分页和视觉核验方法。
- [openai.yaml](skills/paper-format/agents/openai.yaml) 定义 Codex 中的显示名称和默认提示词。

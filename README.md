# de-ai-coursework-ppt — 去 AI 感课程作业 PPT

用于中文大学课程作业 PPT 的 Agent Skill：创建、优化或只做诊断，改善空泛表达、重复模板、证据不足和可读性。保留原稿内容及教师要求，不把配色、句式或版式当作 AI 来源证明。

## 使用方式

把此仓库链接及以下指令发给支持安装 skill 的 agent：

> 从这个仓库安装 de-ai-coursework-ppt：将仓库内同名文件夹放入你的 skills 目录。不要把整个仓库目录当作 skill。

也可将 `de-ai-coursework-ppt/` 整个文件夹复制到当前 agent 的技能目录。例如 Codex 用户级 `~/.codex/skills/` 或项目级 `.agents/skills/`；其他工具按其安装文档选择目录。重新加载技能或新开会话。

示例请求：

- “只诊断这份 PPT，列出问题和证据，不修改文件。”
- “优化第 3–5 页措辞，保留图片、数据、页数和其他页面。”
- “按这些材料制作 8 页课堂汇报，5 分钟，附来源与备注。”
- “优化整份阅读稿，先诊断后改，运行 reading 配置检查并逐页渲染。”

优先提供实际材料、评分标准、时长、页数和使用场景。姓名、学号、教师等信息只在任务需要时提供。

## 环境

- 质检：Python 3.9+，`python -m pip install -r requirements.txt`。
- 编辑：可使用环境已有的 PPTX 工具。
- 正式成品需要逐页视觉复核：PowerPoint、LibreOffice 或其他可用渲染服务均可；PDF 路径还需转图及图片查看能力。
- 无法渲染时只能标记为未完成视觉验收的草稿。纯聊天环境可以参考文字规则，但不能声称运行过脚本或看过渲染图。

## 静态质检

```bash
python de-ai-coursework-ppt/scripts/slop_check.py deck.pptx --profile projection
python de-ai-coursework-ppt/scripts/slop_check.py deck.pptx --profile reading --json --output report.json
python de-ai-coursework-ppt/scripts/slop_check.py deck.pptx --roles roles.json --strict
```

支持普通文本、表格及嵌套组合；统计常见显式/继承字体、字号和主题色，并报告未解析属性。按标题、正文、图注、来源与页脚使用不同规则；角色可手工覆盖。详细参数、计数口径、覆盖限制及角色示例见 [质检方法](de-ai-coursework-ppt/references/quality-check.md)。

默认检查完成返回 0；`--strict` 在存在 error 时返回 1；执行/参数错误返回 2。警告和人工复核项不会使 strict 失败。**返回 0 不代表通过视觉或内容验收。**

## 核心原则

不编造事实、引用、调研和个人经历；不因“去 AI 感”覆盖教师要求、固定页数或用户指定风格。颜色、留白和结构服从内容，而非强制禁用某种样式。原稿论点、数据、图片及备注有保留记录，正式交付须核对来源和逐页视觉效果。

## 仓库结构

```text
de-ai-coursework-ppt/
  SKILL.md
  references/
    ai-tells-checklist.md
    design-system.md
    rewrite-patterns.md
    quality-check.md
  scripts/slop_check.py
tests/test_slop_check.py
requirements.txt
CHANGELOG.md
LICENSE
```

## 回归测试

```bash
python -m unittest discover -s tests -v
```

测试动态生成临时 PPTX，覆盖表格、组合、格式继承、主题色、文字角色、阈值、待补内容和命令行行为，不将测试文件写入 skill 目录。测试通过不等于完整改稿流程已经过视觉验收。

变更详见 [CHANGELOG.md](CHANGELOG.md)。

## 来源与许可

本仓库的代码与技能文本按 MIT 许可提供。引用第三方代码、资料或素材时，应记录准确链接、使用范围和对应许可；仓库许可不替代第三方素材的使用条件。

使用者仍应遵守课程的引用及 AI 使用披露要求。

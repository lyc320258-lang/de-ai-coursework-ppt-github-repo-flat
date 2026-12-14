# de-ai-coursework-ppt — 去 AI 感课程作业 PPT

一个通用的 Agent Skill（标准 `SKILL.md` 格式），专门解决大学生用 AI 生成课程作业 PPT 时“一眼 AI 感”的问题：全篇同一版式、紫蓝渐变、图标＋短句卡片阵列、空洞套话标题、配图与内容无关、行距忽宽忽窄、行间空一大块……

它要求 agent **先逐页诊断，再按内容层 / 结构层 / 视觉层三层动手改，最后用量化质检脚本＋逐页渲染目检收尾**，而不是换一套模板了事。

## 核心规则（节选）

- 标题写成结论句，不用“市场分析”“总结与展望”这类主题标签
- 不编造：缺课程名称、姓名、学号等信息时留占位符，并列出待补清单
- 设计系统先行：字体两套封顶、文字色 ≤6 个 token、版式原型轮换
- **逐页适配**：字号、行距按每页实际内容量浮动；正文行距 1.15–1.3 倍，任何两行文字之间不出现超过约 1.5 倍行距的大块空白，禁用空行/空段落撑版面
- 保留原稿实质内容与图片；改完必须渲染逐页看图，确认无溢出、遮挡、错位才交付

## 让 agent 自动安装（推荐）

把这个仓库地址发给任何有代码执行能力的 agent（Claude Code、Codex、DeepSeek Harness、Muse 等），并这样说：

> 帮我从 GitHub 安装这个 skill：把仓库里的 `de-ai-coursework-ppt` 文件夹下载到你的 skills 目录，装好后告诉我。

agent 会自己完成下载与放置。装好后这样使用：

> 用 de-ai-coursework-ppt 优化这份作业 PPT（文件路径：xxx.pptx）。课程是《××》，汇报人××、学号××、指导教师××。先逐页诊断再改，改完跑 slop_check.py 并渲染逐页检查。

## 手动安装

把仓库中的 `de-ai-coursework-ppt/` 整个文件夹复制到对应 agent 的 skills 目录：

| Agent | 目录 |
|---|---|
| Claude Code | `~/.claude/skills/` 或项目 `.claude/skills/` |
| Codex | `~/.codex/skills/` 或项目 `.agents/skills/` |
| DeepSeek Harness (dsh) | `~/.dsh/skills/` 或项目 `.dsh/skills/`、`.agents/skills/` |
| Muse | `~/workspace/custom-skills/` |
| 其他支持 Agent Skills 的 agent | 其文档指定的 skills 目录 |

放好后新开一个会话即可生效。不支持 skill 机制的纯聊天型 agent，可将 `SKILL.md` 全文粘贴为指令使用（只能用文字规则，无法跑脚本与渲染检查）。

## 环境要求（供 agent 执行时使用）

- Python 3 + `pip install python-pptx`（质检脚本 `scripts/slop_check.py` 仅依赖它）
- LibreOffice（可选，用于交付前把 PPT 逐页转图目检）

## 仓库结构

```
.
├── README.md
├── LICENSE
└── de-ai-coursework-ppt/
    ├── SKILL.md                        # 主文件：铁律 + 六步流程
    ├── references/
    │   ├── ai-tells-checklist.md       # AI 感信号全清单（含判定标准）
    │   ├── design-system.md            # 色板/字体/字号/逐页适配/版式细则
    │   └── rewrite-patterns.md         # 中文套话改写对照表
    └── scripts/
        └── slop_check.py               # 量化质检：字体、颜色、字号、字数、套话、行距/段距/空段落
```

## 设计来源

本 skill 调研并整合了 GitHub 上多个公开 PPT skill 的优点（结论句标题、先定设计系统、渲染目检 QA、量化 slop check 等做法），并针对中文课程作业场景重写。详细出处见 SKILL.md 与 references。

## License

MIT

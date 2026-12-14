# 静态质检、角色与视觉验收

## 环境与命令

Python 3.9+，在完整仓库中安装根目录 requirements.txt。若只安装了 skill 文件夹，运行 `python -m pip install "python-pptx>=1.0.2,<2"` 即可安装所需依赖；不用依赖仓库外的参考文件。安装依赖后不需要联网运行检查。脚本不修改 PPTX。

```bash
python -m pip install -r requirements.txt
python de-ai-coursework-ppt/scripts/slop_check.py deck.pptx --profile projection
python de-ai-coursework-ppt/scripts/slop_check.py deck.pptx --profile reading --json --output report.json
python de-ai-coursework-ppt/scripts/slop_check.py deck.pptx --max-chars 120 --strict
```

从 skill 目录运行时，路径改成 `scripts/slop_check.py`。默认 projection；无参数时显示用法并退出 2。

## 统一口径

| 配置 | 正文字符提醒 | 正文字号提醒下限 | 图注下限 | 来源/页脚下限 |
|---|---|---|---|---|
| projection | 80 | 18pt | 10pt | 8pt |
| reading | 260 | 10pt | 8pt | 8pt |

字符是去除空白后的 Unicode 字符，含标点、英文和数字。全页 total_chars 与 body_chars 都输出；正文上限仅检查 body，不含 title/source/caption/footer。表格默认 body，合并单元格不重复统计。没有编辑文本的页面标记为人工检查，不判定空白或合格。

字号下限是宽松提醒，推荐设计起点见 design-system.md。已解析字体超过两种、文字色超过六种、显式行距超过 1.5 倍及正文段距超过 12pt 均为提示，不是绝对禁令。

固定行距以段内已解析最大字号为基准；例如 40pt 字号配 44pt 行距不提示。混合字号和继承段落间距仍需目检。

## 文字角色与覆盖配置

占位符标题/页脚可识别；以“来源：”“数据来源：”“Source:”等开头的文本框推断为 source。其他文本框及表格默认 body。自动识别可能不准确，报告 objects 列出每个非空文本对象的 role、role_origin 和摘要。

手工覆盖示例 roles.json：

```json
{
  "roles": {
    "1:shape[1]": "title",
    "1:shape[2]": "source",
    "2:shape[3]/shape[1]": "caption",
    "3:shape[1]/cell[1,2]": "body"
  }
}
```

```bash
python de-ai-coursework-ppt/scripts/slop_check.py deck.pptx --roles roles.json --json
```

页码、顶层 shape、组合内 shape 和 cell 行列均从 1 开始。键使用报告实际 object 路径；只有非空文本对象能匹配。无效角色或未匹配键会报错，避免静默忽略配置。编辑形状顺序后需重新检查配置。

支持角色：title、body、source、caption、footer。角色影响正文计数和字号阈值，不会屏蔽残留物、待补项检测。

## 报告、覆盖率与退出码

- error：疑似模型/模板残留及非身份类待补项。核实合法代码、引文中的命中，保留例外理由，不盲删。
- warning：字数、字号、措辞、空段落、间距、字体/颜色数量、身份信息待补等建议。
- manual-review：角色推断、无法解析的属性、非文本对象、字段格式等未完成项目。

默认诊断完成返回 0，即使有 findings；加 --strict 后，存在 error 返回 1。参数、文件、配置、输出写入等执行错误返回 2。warning/manual-review 不触发 strict 失败，因此退出 0 不代表已经验收。

JSON 包含 schema_version、profile、thresholds、status、summary、coverage、slides、objects、stats、findings 和 limitations。findings 含级别、编码、页码、对象路径与文本摘要。--output 另存与标准输出相同格式；不得用输入 PPTX 作为报告路径。

coverage 中字体按文字脚本样本计数，中英混合 run 可有两份字体；字号和颜色按非空 run 计数，不是字符比例或实际屏幕面积。显示 resolved/total/unresolved，未知值不计入达标数量。

解析常见 run、段落默认格式、文本框列表样式、占位符布局、母版和 presentation 默认属性；主题字体及可解析主题色也计入。东亚字体与拉丁字体独立处理，无法确定时不猜测。表格样式链、主题覆盖、部分颜色变换、透明度和实际字体回退未完全解析，必须结合覆盖率复核。

措辞搜索按段落进行，可跨同段 run，不跨段落或独立文本框拼接。软换行和字段文字计入字符，但字段格式标记未检查。图片文字、图表文字、SmartArt、公式、嵌入对象、引用真实性和备注质量不由此脚本保证。

## 渲染与交付

可用 PowerPoint、LibreOffice 或环境内可用的 PPTX 渲染服务。LibreOffice 是可选实现，视觉复核本身是正式成品的必要步骤。若走 PDF 路径，还需要可用的 PDF 转图和图片查看工具；不将转换成功当作已看图。

逐页核对溢出、遮挡、字体回退、图像比例、对比度、图例和内容保留。脚本只能提供线索，不能准确推断渲染后文本框是否溢出。

不能渲染时，交付“尚未完成视觉验收”的草稿、检查记录及阻塞项；有待补来源、材料缺口或合法检测例外时逐项说明，不声称已可正式提交。

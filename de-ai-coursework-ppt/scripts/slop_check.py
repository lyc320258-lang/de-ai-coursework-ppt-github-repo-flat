#!/usr/bin/env python3
"""slop_check.py — 课程作业 PPT 的 AI 感量化质检（与 de-ai-coursework-ppt skill 配套）。

用法: python3 slop_check.py <deck.pptx> [--max-chars 260]
依赖: python-pptx (pip install python-pptx)。不依赖任何厂商工具。

输出: 字体族/文字色统计、字号分布、每页字数、套话与指纹句式命中、
      emoji 与模型残留物命中、行距/段距/空段落命中（行间大空白检查）。
      改前/改后各跑一次即可对比。
判定阈值见 references/ai-tells-checklist.md。
"""
import re
import sys
import collections
from pptx import Presentation

CLICHES = ["赋能", "助力", "打造", "引领", "保驾护航", "全面提升", "显著提升",
           "具有重要意义", "意义深远", "综上所述", "值得注意的是", "不难发现",
           "随着", "不断发展", "在当今", "背景下", "新格局", "新篇章",
           "全方位", "多维度", "高质量发展", "专家表示", "有研究表明"]
ARTIFACTS = ["oaicite", "contentReference", "Lorem", "TODO", "[insert", "XXX"]
EMOJI = re.compile(r"[\U0001F000-\U0001FAFF☀-➿⬀-⯿]")

def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 1
    path = sys.argv[1]
    max_chars = 260
    if "--max-chars" in sys.argv:
        max_chars = int(sys.argv[sys.argv.index("--max-chars") + 1])

    prs = Presentation(path)
    fonts, colors, sizes = collections.Counter(), collections.Counter(), collections.Counter()
    cliche_hits = collections.Counter()
    artifact_hits, emoji_hits = [], []
    spacing_hits = []  # (页码, 问题描述): 行距过大/段距过大/正文空段落
    bushibushi = 0
    problems = []

    print(f"文件: {path}")
    print(f"页数: {len(prs.slides._sldIdLst)}  画布: "
          f"{prs.slide_width/914400:.2f} x {prs.slide_height/914400:.2f} in\n")

    for idx, slide in enumerate(prs.slides, 1):
        chars = 0
        slide_text = []
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            paras = list(sh.text_frame.paragraphs)
            nonempty = [i for i, p in enumerate(paras) if p.text.strip()]
            if nonempty:
                for i in range(nonempty[0], nonempty[-1] + 1):
                    p = paras[i]
                    if not p.text.strip():
                        spacing_hits.append((idx, "正文中夹空段落（疑似用空行撑间距）"))
                        continue
                    ls = p.line_spacing
                    if isinstance(ls, float) and ls > 1.5:
                        spacing_hits.append((idx, f"行距 {ls:.2f} 倍 > 1.5"))
                    elif ls is not None and not isinstance(ls, float):
                        try:
                            if ls.pt > 30:
                                spacing_hits.append((idx, f"固定行距 {ls.pt:.0f}pt 过大"))
                        except Exception:
                            pass
                    for attr, label in (("space_after", "段后距"), ("space_before", "段前距")):
                        v = getattr(p, attr)
                        if v is not None:
                            try:
                                if v.pt > 12:
                                    spacing_hits.append((idx, f"{label} {v.pt:.0f}pt > 12pt"))
                            except Exception:
                                pass
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    t = r.text
                    slide_text.append(t)
                    chars += len(re.sub(r"\s+", "", t))
                    if r.font.name:
                        fonts[r.font.name] += 1
                    if r.font.size:
                        sizes[round(r.font.size.pt, 1)] += 1
                    try:
                        c = r.font.color
                        if c is not None and c.type is not None and c.rgb is not None:
                            colors[str(c.rgb)] += 1
                    except Exception:
                        pass
        full = "".join(slide_text)
        for w in CLICHES:
            n = full.count(w)
            if n:
                cliche_hits[w] += n
        bushibushi += len(re.findall(r"不是[^。；\n]{0,30}而是", full))
        for a in ARTIFACTS:
            if a.lower() in full.lower():
                artifact_hits.append((idx, a))
        if EMOJI.search(full):
            emoji_hits.append(idx)
        flag = "  <-- 超过建议字数" if chars > max_chars else ""
        print(f"  第 {idx:2d} 页: {chars:4d} 字{flag}")
        if chars > max_chars:
            problems.append(f"第 {idx} 页字数 {chars} > {max_chars}（考虑拆页或移入备注）")

    print(f"\n字体族 {len(fonts)} 种: {fonts.most_common()}")
    if len(fonts) > 2:
        problems.append(f"字体族 {len(fonts)} 种 > 2（收敛为标题+正文两套）")
    print(f"文字色 {len(colors)} 种: {colors.most_common()}")
    if len(colors) > 6:
        problems.append(f"文字色 {len(colors)} 种 > 6（建 token 表吸附近似色）")
    small = sum(n for s, n in sizes.items() if s < 10)
    print(f"字号分布: {sorted(sizes.items())}")
    if small:
        problems.append(f"小于 10pt 的 run 有 {small} 个（检查是否为硬塞文字）")
    print(f"套话命中: {dict(cliche_hits) if cliche_hits else '无'}")
    print(f"'不是…而是…' 出现: {bushibushi} 次" + ("（>2 次建议改直陈句）" if bushibushi > 2 else ""))
    if bushibushi > 2:
        problems.append("'不是…而是…' 密集出现")
    print(f"行距/段距/空段落命中: {len(spacing_hits)} 处")
    for pg, desc in spacing_hits[:20]:
        print(f"    第 {pg} 页: {desc}")
    if spacing_hits:
        problems.append(f"行间空白问题 {len(spacing_hits)} 处（行距收回 1.15–1.3 倍、段距 ≤12pt、删正文空段落）")
    if artifact_hits:
        problems.append(f"模型残留物: {artifact_hits}（必须删除）")
    if emoji_hits:
        problems.append(f"emoji 出现在第 {emoji_hits} 页（删除）")

    print("\n== 结论 ==")
    if problems:
        for p in problems:
            print(" -", p)
    else:
        print("量化指标未发现问题（仍需人工渲染目检与内容复检）")
    return 0

if __name__ == "__main__":
    sys.exit(main())

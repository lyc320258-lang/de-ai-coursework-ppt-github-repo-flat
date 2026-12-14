#!/usr/bin/env python3
"""Read-only PPTX lint (Python >=3.9, python-pptx>=1.0.2).

Static style hints cannot identify AI authorship or replace visual inspection.
Run --help for profiles, JSON reports, role overrides and strict exit codes.
"""
import argparse
import collections
import json
from pathlib import Path
import re
import sys

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

PROFILES = {
    'projection': dict(max_chars=80, body_min=18, source_min=8, caption_min=10),
    'reading': dict(max_chars=260, body_min=10, source_min=8, caption_min=8),
}
ROLES = {'title', 'body', 'source', 'caption', 'footer'}
CLICHES = ['赋能', '助力', '打造', '引领', '保驾护航', '全面提升', '显著提升',
           '具有重要意义', '意义深远', '综上所述', '值得注意的是', '不难发现',
           '随着', '不断发展', '在当今', '背景下', '新格局', '新篇章',
           '全方位', '多维度', '高质量发展', '专家表示', '有研究表明']
ARTIFACT = re.compile(r'oaicite|contentReference|\bLorem\b|\bTODO\b|\bXXX\b|\[insert', re.I)
PENDING = re.compile(r'\[(?:待填写|待补充|待补|来源待补|待核实|source needed)[^\]]*\]', re.I)
EMOJI = re.compile(r'[\U0001F000-\U0001FAFF☀-➿⬀-⯿]')
CJK = re.compile(r'[\u3400-\u9fff]')
NS = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'}


def child(node, path):
    return node.find(path, NS) if node is not None else None


def tag(node):
    return etree.QName(node).localname


class Styles:
    """Common DrawingML inheritance; unsupported styles remain unresolved."""

    def __init__(self, prs, slide):
        self.prs, self.slide = prs, slide
        self.master = slide.slide_layout.slide_master
        self.theme = None
        for rel in self.master.part.rels.values():
            if rel.reltype.endswith('/theme') and not rel.is_external:
                self.theme = etree.fromstring(rel.target_part.blob)
        self.color_map = dict(bg1='lt1', tx1='dk1', bg2='lt2', tx2='dk2')
        mapping = child(self.master._element, 'p:clrMap')
        if mapping is not None:
            self.color_map.update(mapping.attrib)
        for element in (slide.slide_layout._element, slide._element):
            mapping = child(element, 'p:clrMapOvr/a:overrideClrMapping')
            if mapping is not None:
                self.color_map.update(mapping.attrib)

    def layers(self, shape, paragraph, run, role):
        nodes = [child(run._r, 'a:rPr')]
        level = paragraph.level

        def add_text(owner, para=None):
            if owner is None or not owner.has_text_frame:
                return
            if para is not None:
                nodes.append(child(para._p, 'a:pPr/a:defRPr'))
            nodes.append(child(owner.text_frame._txBody, f'a:lstStyle/a:lvl{level+1}pPr/a:defRPr'))
            nodes.append(child(owner.text_frame._txBody, 'a:lstStyle/a:defPPr/a:defRPr'))

        # Table cell text has a paragraph but no owning text shape.
        if shape is None:
            nodes.append(child(paragraph._p, 'a:pPr/a:defRPr'))
        add_text(shape, paragraph)
        if shape is not None and shape.is_placeholder:
            layout = next((s for s in self.slide.slide_layout.placeholders
                           if s.placeholder_format.idx == shape.placeholder_format.idx), None)
            kind = layout.placeholder_format.type if layout is not None else shape.placeholder_format.type
            master = next((s for s in self.master.placeholders if s.placeholder_format.type == kind), None)
            for owner in (layout, master):
                para = None
                if owner is not None and owner.has_text_frame:
                    para = next((p for p in owner.text_frame.paragraphs if p.level == level), None)
                add_text(owner, para)
        # Table styles need a separate cascade: do not borrow unrelated master defaults.
        if shape is not None:
            kind = 'otherStyle'
            if shape.is_placeholder:
                placeholder_kind = str(shape.placeholder_format.type).split(' ')[0]
                kind = 'titleStyle' if placeholder_kind in ('TITLE', 'CENTER_TITLE', 'VERTICAL_TITLE') else 'otherStyle' if placeholder_kind in ('FOOTER', 'DATE', 'SLIDE_NUMBER') else 'bodyStyle'
            nodes.append(child(self.master._element, f'p:txStyles/p:{kind}/a:lvl{level+1}pPr/a:defRPr'))
            nodes.append(child(self.prs._element, f'p:defaultTextStyle/a:lvl{level+1}pPr/a:defRPr'))
            nodes.append(child(self.prs._element, 'p:defaultTextStyle/a:defPPr/a:defRPr'))
        return [node for node in nodes if node is not None]

    def font(self, layers, east_asian=False):
        for node in layers:
            face = child(node, 'a:ea' if east_asian else 'a:latin')
            if face is None or not face.get('typeface'):
                continue
            name = face.get('typeface')
            if name.startswith('+'):
                family = 'majorFont' if name.startswith('+mj') else 'minorFont' if name.startswith('+mn') else None
                if family is None:
                    return None
                fontset = child(self.theme, f'a:themeElements/a:fontScheme/a:{family}')
                target = child(fontset, 'a:ea' if east_asian else 'a:latin')
                name = target.get('typeface') if target is not None else None
                if not name and east_asian and fontset is not None:
                    target = next((n for n in fontset if tag(n) == 'font' and n.get('script') == 'Hans'), None)
                    name = target.get('typeface') if target is not None else None
                return name or None
            return name
        return None

    @staticmethod
    def size(layers):
        for node in layers:
            if node.get('sz') is not None:
                return int(node.get('sz')) / 100
        return None

    def color(self, layers):
        for node in layers:
            fill = next((n for n in node if tag(n) in
                         ('solidFill', 'noFill', 'gradFill', 'pattFill', 'blipFill', 'grpFill')), None)
            if fill is None:
                continue
            if tag(fill) != 'solidFill' or len(fill) != 1:
                return None
            color = fill[0]
            kind, value, transforms = tag(color), color.get('val'), list(color)
            if kind == 'schemeClr':
                key = self.color_map.get(value, value)
                theme_color = child(self.theme, f'a:themeElements/a:clrScheme/a:{key}')
                if theme_color is None or len(theme_color) != 1:
                    return None
                base = theme_color[0]
                value = base.get('val') if tag(base) == 'srgbClr' else base.get('lastClr')
                transforms = list(base) + transforms
            elif kind == 'sysClr':
                value = color.get('lastClr')
            elif kind != 'srgbClr':
                return None
            if not value or not re.fullmatch('[0-9a-fA-F]{6}', value):
                return None
            channels = [int(value[i:i+2], 16) / 255 for i in (0, 2, 4)]
            for transform in transforms:
                kind, amount = tag(transform), int(transform.get('val', '0')) / 100000
                if kind == 'tint':
                    channels = [c * amount + (1 - amount) for c in channels]
                elif kind == 'shade':
                    channels = [c * amount for c in channels]
                elif kind == 'alpha' and amount == 1:
                    pass
                else:
                    return None  # Unsupported transforms/transparency need rendering context.
            return ''.join(f'{max(0, min(255, round(c*255))):02X}' for c in channels)
        return None


def walk_shapes(shapes, prefix=''):
    for index, shape in enumerate(shapes, 1):
        location = f'{prefix}shape[{index}]'
        yield shape, location
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from walk_shapes(shape.shapes, location + '/')


def infer_role(shape, text):
    if re.match(r'^\s*(来源|数据来源|图片来源|资料来源|参考文献|source|sources)\s*[:：]', text, re.I):
        return 'source', 'heuristic'
    if shape.is_placeholder:
        kind = str(shape.placeholder_format.type).split(' ')[0]
        if kind in ('TITLE', 'CENTER_TITLE', 'VERTICAL_TITLE'):
            return 'title', 'placeholder'
        if kind in ('FOOTER', 'DATE', 'SLIDE_NUMBER'):
            return 'footer', 'placeholder'
    return 'body', 'default'


def load_roles(path):
    if path is None:
        return {}
    data = json.loads(Path(path).read_text(encoding='utf-8'))
    if not isinstance(data, dict) or set(data) != {'roles'} or not isinstance(data['roles'], dict):
        raise ValueError('roles 文件必须是 {"roles": {"页码:对象路径": "角色"}}')
    for key, role in data['roles'].items():
        if not isinstance(key, str) or not re.fullmatch(r'\d+:shape\[\d+\](?:/shape\[\d+\])*(?:/cell\[\d+,\d+\])?', key):
            raise ValueError(f'无效的对象定位: {key}')
        if role not in ROLES:
            raise ValueError(f'无效的文字角色: {role}')
    return data['roles']


def analyze(path, profile='projection', max_chars=None, roles=None):
    config = dict(PROFILES[profile])
    if max_chars is not None:
        config['max_chars'] = max_chars
    roles = roles or {}
    prs = Presentation(path)
    findings, slides, objects = [], [], []
    fonts, sizes, colors, cliches = (collections.Counter() for _ in range(4))
    coverage = {key: {'resolved': 0, 'total': 0} for key in ('font', 'size', 'color')}
    used_roles, repeated_pattern = set(), 0

    def issue(severity, code, slide, obj, message, text=''):
        findings.append(dict(severity=severity, code=code, slide=slide, object=obj,
                             message=message, excerpt=text[:100]))

    for number, slide in enumerate(prs.slides, 1):
        styles, counts, seen_content = Styles(prs, slide), collections.Counter(), False
        for shape, location in walk_shapes(slide.shapes):
            frames = []
            if shape.has_table:
                for row, cells in enumerate(shape.table.rows, 1):
                    for col, cell in enumerate(cells.cells, 1):
                        if not cell.is_spanned:
                            frames.append((cell.text_frame, f'{location}/cell[{row},{col}]', None))
            elif shape.has_text_frame:
                frames.append((shape.text_frame, location, shape))
            elif shape.shape_type != MSO_SHAPE_TYPE.GROUP:
                issue('manual-review', 'unsupported_object', number, location,
                      f'对象 {shape.name}（{shape.shape_type}）未检查其图像/图表文字、内容与排版。')
            for frame, obj, owner in frames:
                if not frame.text.strip():
                    continue
                seen_content = True
                key = f'{number}:{obj}'
                if key in roles:
                    role, origin = roles[key], 'override'
                    used_roles.add(key)
                elif owner is None:
                    role, origin = 'body', 'table-default'
                else:
                    role, origin = infer_role(owner, frame.text)
                objects.append(dict(slide=number, object=obj, role=role,
                                    role_origin=origin, excerpt=frame.text[:100]))
                if origin in ('default', 'table-default', 'heuristic'):
                    counts['inferred_roles'] += 1
                paragraphs = list(frame.paragraphs)
                nonempty = [i for i, p in enumerate(paragraphs) if p.text.strip()]
                for index, paragraph in enumerate(paragraphs):
                    text = paragraph.text
                    char_count = len(re.sub(r'\s+', '', text))
                    counts['total_chars'] += char_count
                    if role == 'body':
                        counts['body_chars'] += char_count
                    if not text.strip():
                        if nonempty and nonempty[0] < index < nonempty[-1]:
                            issue('warning', 'blank_paragraph', number, obj, '内容中夹有空段落，请检查是否用于撑间距。')
                        continue
                    for word in CLICHES:
                        cliches[word] += text.count(word)
                    matches = list(ARTIFACT.finditer(text))
                    if matches:
                        issue('error', 'artifact', number, obj,
                              '疑似模板/模型残留；核实是否为代码、引用等合法内容: ' + ', '.join(m.group() for m in matches), text)
                    for match in PENDING.finditer(text):
                        metadata = match.group().startswith('[待填写') and any(word in match.group() for word in ('课程', '姓名', '学号', '教师', '学院', '专业', '日期', '成员'))
                        issue('warning' if metadata else 'error', 'pending', number, obj,
                              '存在待补内容，正式交付前核实并记录: ' + match.group(), text)
                    if EMOJI.search(text):
                        issue('warning', 'emoji', number, obj, '含符号/emoji；判断是否具有信息用途，不自动删除。', text)
                    repeated_pattern += len(re.findall(r'不是[^。；\n]{0,30}而是', text))
                    para_sizes = []
                    for run in paragraph.runs:
                        if not run.text.strip():
                            continue
                        layers = styles.layers(owner, paragraph, run, role)
                        resolved = {'size': styles.size(layers), 'color': styles.color(layers)}
                        scripts = ([True] if CJK.search(run.text) else []) + ([False] if re.search(r'[A-Za-z0-9]', run.text) else [])
                        for east_asian in scripts or [False]:
                            font = styles.font(layers, east_asian)
                            coverage['font']['total'] += 1
                            if font:
                                coverage['font']['resolved'] += 1
                                fonts[font] += 1
                        for kind, value in resolved.items():
                            coverage[kind]['total'] += 1
                            if value is not None:
                                coverage[kind]['resolved'] += 1
                                (sizes if kind == 'size' else colors)[value] += 1
                        size = resolved['size']
                        if size is not None:
                            para_sizes.append(size)
                            minimum = config['source_min'] if role in ('source', 'footer') else config['caption_min'] if role == 'caption' else config['body_min'] if role == 'body' else None
                            if minimum and size < minimum:
                                issue('warning', 'small_text', number, obj,
                                      f'{role} 字号 {size:g}pt 低于 {profile} 建议值 {minimum}pt。', run.text)
                    spacing = paragraph.line_spacing
                    if isinstance(spacing, float) and spacing > 1.5:
                        issue('warning', 'line_spacing', number, obj, f'显式行距 {spacing:g} 倍，需结合段落用途检查。', text)
                    elif spacing is not None and not isinstance(spacing, float):
                        if para_sizes and spacing.pt / max(para_sizes) > 1.5:
                            issue('warning', 'line_spacing', number, obj,
                                  f'固定行距 {spacing.pt:g}pt 超过已解析最大字号的 1.5 倍。', text)
                        elif not para_sizes:
                            issue('manual-review', 'unknown_spacing_basis', number, obj, '固定行距缺少可解析字号，无法判断。', text)
                    for attr in ('space_before', 'space_after'):
                        gap = getattr(paragraph, attr)
                        if role == 'body' and gap is not None and gap.pt > 12:
                            issue('warning', 'paragraph_spacing', number, obj,
                                  f'正文 {attr} 为 {gap.pt:g}pt，请检查段落分组。', text)
                if frame._txBody.xpath('.//a:fld'):
                    issue('manual-review', 'field_format', number, obj, '字段文字已计数，字段格式未解析。')
        if not seen_content:
            issue('manual-review', 'no_editable_text', number, None, '本页没有可提取文字；不代表内容为空或已通过检查。')
        if counts['body_chars'] > config['max_chars']:
            issue('warning', 'body_chars', number, None,
                  f"正文 {counts['body_chars']} 个非空白字符 > 建议值 {config['max_chars']}；不含标题、来源、图注、页脚。")
        slides.append(dict(slide=number, total_chars=counts['total_chars'],
                           body_chars=counts['body_chars'], inferred_roles=counts['inferred_roles']))
    for key in set(roles) - used_roles:
        raise ValueError(f'角色配置没有匹配到非空文本对象: {key}')
    for kind, count in coverage.items():
        count['unresolved'] = count['total'] - count['resolved']
        if count['unresolved']:
            issue('manual-review', 'unresolved_' + kind, None, None,
                  f"{kind} 有 {count['unresolved']}/{count['total']} 个样本未解析，统计不完整。")
    if any(s['inferred_roles'] for s in slides):
        issue('manual-review', 'role_inference', None, None, '部分文字角色使用默认值或来源前缀推断；请核对 objects，可用 --roles 覆盖。')
    if len(fonts) > 2:
        issue('warning', 'font_families', None, None, f'已解析字体 {len(fonts)} 种；检查是否有合理中西文回退或专业符号字体。')
    if len(colors) > 6:
        issue('warning', 'text_colors', None, None, f'已解析文字色 {len(colors)} 种；检查近似色与语义色。')
    cliches = +cliches
    if cliches:
        issue('warning', 'cliches', None, None, '存在措辞提示，结合学科术语与上下文判断: ' + str(dict(cliches)))
    if repeated_pattern > 2:
        issue('warning', 'repeated_pattern', None, None, f'“不是…而是…”出现 {repeated_pattern} 次，请检查表达节奏。')
    summary = dict(collections.Counter(item['severity'] for item in findings))
    for level in ('error', 'warning', 'manual-review'):
        summary.setdefault(level, 0)
    status = 'needs_changes' if summary['error'] else 'needs_manual_review' if summary['manual-review'] else 'review_suggested' if summary['warning'] else 'no_lint_findings'
    return dict(schema_version=1, file=str(path), profile=profile, thresholds=config,
                status=status, summary=summary, coverage=coverage, slides=slides, objects=objects,
                stats=dict(fonts=dict(fonts), sizes=dict(sizes), colors=dict(colors),
                           cliches=dict(cliches), repeated_pattern=repeated_pattern),
                findings=findings, limitations=[
                    '静态风格与结构检查，不是 AI 来源鉴定，也不是视觉验收。',
                    '只读可编辑文本；图片、图表、SmartArt、公式、嵌入对象需人工核对。',
                    '格式解析覆盖常见显式/段落/列表/占位符/母版/主题属性；未知属性不算达标。',
                    '仅检查显式段落间距；继承间距、实际字体回退、溢出、遮挡和对比度需渲染确认。',
                    '不自动验证事实、引用有效性、图片授权和演讲者备注质量。'])


def positive_int(value):
    number = int(value)
    if number < 1:
        raise argparse.ArgumentTypeError('必须是正整数')
    return number


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('deck', help='输入 PPTX；脚本不会修改它')
    parser.add_argument('--profile', choices=PROFILES, default='projection')
    parser.add_argument('--max-chars', type=positive_int, help='覆盖每页正文非空白字符建议上限')
    parser.add_argument('--roles', help='JSON 角色覆盖，键为 页码:对象路径；见 references/quality-check.md')
    parser.add_argument('--json', action='store_true', help='向标准输出写 JSON')
    parser.add_argument('--output', help='另存报告；配合 --json 可写 JSON 文件')
    parser.add_argument('--strict', action='store_true', help='存在 error 时退出 1；warning/manual-review 不阻塞')
    args = parser.parse_args(argv)
    try:
        if args.output and Path(args.output).resolve() == Path(args.deck).resolve():
            raise ValueError('报告路径不得覆盖输入 PPTX')
        report = analyze(args.deck, args.profile, args.max_chars, load_roles(args.roles))
        if args.json:
            output = json.dumps(report, ensure_ascii=False, indent=2)
        else:
            lines = [f"文件: {report['file']}", f"模式: {report['profile']}  状态: {report['status']}",
                     '计数口径：正文非空白字符（含标点、英文和数字），标题/来源/图注/页脚另计。']
            lines += [f"第 {s['slide']} 页: 总计 {s['total_chars']}，正文 {s['body_chars']}" for s in report['slides']]
            lines += [f"{kind} 解析覆盖: {count['resolved']}/{count['total']}" for kind, count in report['coverage'].items()]
            lines += [f"统计: {json.dumps(report['stats'], ensure_ascii=False)}"]
            lines += [f"[{f['severity']}] 页 {f['slide'] or '-'} {f['object'] or '-'}: {f['message']}" for f in report['findings']]
            lines += [f"汇总: {report['summary']}", '结果仅供静态诊断，仍需逐页渲染与内容复核。']
            output = '\n'.join(lines)
        if args.output:
            Path(args.output).write_text(output + '\n', encoding='utf-8')
        print(output)
        return 1 if args.strict and report['summary']['error'] else 0
    except Exception as error:
        print(f'无法检查 ({type(error).__name__}): {error}', file=sys.stderr)
        return 2


if __name__ == '__main__':
    sys.exit(main())

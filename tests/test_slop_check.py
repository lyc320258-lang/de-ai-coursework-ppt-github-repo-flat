"""Regression tests use real temporary PPTX files, never the user's documents."""
import contextlib
import hashlib
import importlib.util
import io
import json
from pathlib import Path
import tempfile
import unittest

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

SCRIPT = Path(__file__).resolve().parents[1] / 'de-ai-coursework-ppt/scripts/slop_check.py'
SPEC = importlib.util.spec_from_file_location('slop_check', SCRIPT)
lint = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(lint)


class LintTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.directory = Path(self.temp.name)
        self.prs = Presentation()
        self.slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.deck = self.directory / 'deck.pptx'

    def box(self, text, size=24, shapes=None):
        shape = (self.slide.shapes if shapes is None else shapes).add_textbox(
            Inches(1), Inches(1), Inches(8), Inches(2))
        shape.text = text
        for p in shape.text_frame.paragraphs:
            for run in p.runs:
                if size is not None:
                    run.font.size = Pt(size)
        return shape

    def report(self, **kwargs):
        self.prs.save(self.deck)
        return lint.analyze(self.deck, **kwargs)

    @staticmethod
    def codes(report):
        return {item['code'] for item in report['findings']}

    def cli(self, *arguments):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            result = lint.main(list(arguments))
        return result, out.getvalue(), err.getvalue()

    def test_table_text_and_artifact_are_not_skipped(self):
        table = self.slide.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(8), Inches(2)).table
        table.cell(0, 0).text = 'TODO ' + '测' * 300
        report = self.report()
        self.assertEqual(report['slides'][0]['total_chars'], 304)
        self.assertIn('artifact', self.codes(report))
        self.assertIn('body_chars', self.codes(report))
        self.assertEqual(report['objects'][0]['object'], 'shape[1]/cell[1,1]')

    def test_merged_cells_count_once(self):
        table = self.slide.shapes.add_table(1, 2, Inches(1), Inches(1), Inches(8), Inches(2)).table
        table.cell(0, 0).merge(table.cell(0, 1))
        table.cell(0, 0).text = 'merged'
        self.assertEqual(self.report()['slides'][0]['total_chars'], 6)

    def test_nested_groups_are_checked(self):
        outer = self.slide.shapes.add_group_shape()
        inner = outer.shapes.add_group_shape()
        self.box('TODO ' + '测' * 300, shapes=inner.shapes)
        report = self.report()
        self.assertEqual(report['slides'][0]['total_chars'], 304)
        self.assertIn('artifact', self.codes(report))
        self.assertEqual(report['objects'][0]['object'], 'shape[1]/shape[1]/shape[1]')

    def test_paragraph_font_and_size_inheritance(self):
        for name in ('Arial', 'Calibri', 'Times New Roman'):
            p = self.box('Example', size=None).text_frame.paragraphs[0]
            p.font.name, p.font.size = name, Pt(8)
        report = self.report()
        self.assertEqual(set(report['stats']['fonts']), {'Arial', 'Calibri', 'Times New Roman'})
        self.assertIn('font_families', self.codes(report))
        self.assertIn('small_text', self.codes(report))

    def test_layout_placeholder_inheritance(self):
        self.slide = self.prs.slides.add_slide(self.prs.slide_layouts[1])
        self.slide.shapes.title.text = 'Inherited title'
        layout_title = next(s for s in self.slide.slide_layout.placeholders
                            if str(s.placeholder_format.type).startswith('TITLE '))
        p = layout_title.text_frame.paragraphs[0]
        p.font.size, p.font.name = Pt(35), 'Georgia'
        report = self.report()
        self.assertIn('Georgia', report['stats']['fonts'])
        self.assertIn(35.0, report['stats']['sizes'])

    def test_east_asian_and_latin_faces_are_independent(self):
        run = self.box('中文ABC').text_frame.paragraphs[0].runs[0]
        run.font.name = 'Arial'
        ea = OxmlElement('a:ea')
        ea.set('typeface', 'SimSun')
        run._r.get_or_add_rPr().append(ea)
        report = self.report()
        self.assertEqual(set(report['stats']['fonts']), {'Arial', 'SimSun'})
        self.assertEqual(report['coverage']['font']['total'], 2)

    def test_theme_font_is_resolved(self):
        run = self.box('ABC').text_frame.paragraphs[0].runs[0]
        run.font.name = '+mn-lt'
        report = self.report()
        self.assertEqual(report['coverage']['font']['unresolved'], 0)
        self.assertNotIn('+mn-lt', report['stats']['fonts'])

    def test_theme_color_is_resolved(self):
        run = self.box('ABC').text_frame.paragraphs[0].runs[0]
        run.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
        report = self.report()
        self.assertEqual(report['coverage']['color']['unresolved'], 0)
        self.assertEqual(len(report['stats']['colors']), 1)

    def test_unsupported_color_transform_stays_unknown(self):
        run = self.box('ABC').text_frame.paragraphs[0].runs[0]
        run.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
        run.font.color.brightness = 0.2
        report = self.report()
        self.assertEqual(report['coverage']['color']['unresolved'], 1)
        self.assertIn('unresolved_color', self.codes(report))

    def test_source_9pt_is_not_body_warning(self):
        self.box('来源：课程材料', 9)
        report = self.report()
        self.assertNotIn('small_text', self.codes(report))
        self.assertEqual(report['slides'][0]['body_chars'], 0)

    def test_title_fixed_spacing_uses_font_size(self):
        p = self.box('研究结果', 40).text_frame.paragraphs[0]
        p.line_spacing = Pt(44)
        self.assertNotIn('line_spacing', self.codes(self.report(roles={'1:shape[1]': 'title'})))

    def test_excessive_fixed_spacing_still_warns(self):
        p = self.box('正文', 20).text_frame.paragraphs[0]
        p.line_spacing = Pt(50)
        self.assertIn('line_spacing', self.codes(self.report()))

    def test_profiles_have_different_density_and_size_limits(self):
        self.box('测' * 100, 12)
        projection = self.report()
        reading = self.report(profile='reading')
        self.assertIn('body_chars', self.codes(projection))
        self.assertIn('small_text', self.codes(projection))
        self.assertNotIn('body_chars', self.codes(reading))
        self.assertNotIn('small_text', self.codes(reading))

    def test_role_override_excludes_caption_from_body(self):
        self.box('图注' * 60, 12)
        report = self.report(roles={'1:shape[1]': 'caption'})
        self.assertEqual(report['slides'][0]['body_chars'], 0)
        self.assertNotIn('body_chars', self.codes(report))

    def test_pending_source_is_error_but_identity_warning(self):
        self.box('[来源待补] [待填写：课程名称]')
        findings = [f for f in self.report()['findings'] if f['code'] == 'pending']
        self.assertEqual([f['severity'] for f in findings], ['error', 'warning'])

    def test_cliches_create_visible_warning(self):
        self.box('赋能助力具有重要意义')
        report = self.report()
        self.assertIn('cliches', self.codes(report))
        self.assertNotEqual(report['status'], 'no_lint_findings')

    def test_separate_shapes_do_not_form_fake_phrase(self):
        self.box('不是方法失败')
        self.box('而是测试条件改变')
        self.assertEqual(self.report()['stats']['repeated_pattern'], 0)

    def test_separate_runs_in_paragraph_are_searched_together(self):
        p = self.box('').text_frame.paragraphs[0]
        p.add_run().text = 'oaici'
        p.add_run().text = 'te'
        self.assertIn('artifact', self.codes(self.report()))

    def test_soft_break_text_is_counted(self):
        self.box('甲\v乙')
        self.assertEqual(self.report()['slides'][0]['total_chars'], 2)

    def test_empty_page_is_manual_review(self):
        report = self.report()
        self.assertIn('no_editable_text', self.codes(report))
        self.assertNotEqual(report['status'], 'no_lint_findings')

    def test_json_and_strict_do_not_modify_input(self):
        self.box('TODO')
        self.prs.save(self.deck)
        original = hashlib.sha256(self.deck.read_bytes()).hexdigest()
        output = self.directory / 'report.json'
        code, text, err = self.cli(str(self.deck), '--json', '--strict', '--output', str(output))
        self.assertEqual(code, 1, err)
        self.assertEqual(json.loads(text), json.loads(output.read_text(encoding='utf-8')))
        self.assertEqual(hashlib.sha256(self.deck.read_bytes()).hexdigest(), original)
        self.assertEqual(self.cli(str(self.deck))[0], 0)

    def test_warning_and_manual_review_do_not_fail_strict(self):
        self.box('赋能', 9)
        self.prs.save(self.deck)
        self.assertEqual(self.cli(str(self.deck), '--strict')[0], 0)

    def test_report_cannot_overwrite_deck(self):
        self.box('test')
        self.prs.save(self.deck)
        before = self.deck.read_bytes()
        self.assertEqual(self.cli(str(self.deck), '--output', str(self.deck))[0], 2)
        self.assertEqual(self.deck.read_bytes(), before)

    def test_invalid_file_returns_execution_error(self):
        self.deck.write_text('not a pptx', encoding='utf-8')
        code, text, err = self.cli(str(self.deck), '--json')
        self.assertEqual(code, 2)
        self.assertFalse(text)
        self.assertTrue(err)

    def test_invalid_or_unmatched_role_mapping_fails(self):
        self.box('body')
        self.prs.save(self.deck)
        path = self.directory / 'roles.json'
        path.write_text(json.dumps({'roles': {'1:shape[1]': 'invalid'}}))
        self.assertEqual(self.cli(str(self.deck), '--roles', str(path))[0], 2)
        path.write_text(json.dumps({'roles': {'1:shape[99]': 'body'}}))
        self.assertEqual(self.cli(str(self.deck), '--roles', str(path))[0], 2)

    def test_explicit_color_and_custom_limit(self):
        run = self.box('a' * 100).text_frame.paragraphs[0].runs[0]
        run.font.color.rgb = RGBColor(0x12, 0x34, 0x56)
        report = self.report(max_chars=120)
        self.assertIn('123456', report['stats']['colors'])
        self.assertNotIn('body_chars', self.codes(report))

    def test_chart_is_explicitly_not_certified(self):
        data = CategoryChartData()
        data.categories = ['A', 'B']
        data.add_series('Values', (1, 2))
        self.slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,
                                    Inches(1), Inches(1), Inches(6), Inches(3), data)
        report = self.report()
        self.assertIn('unsupported_object', self.codes(report))
        self.assertIn('no_editable_text', self.codes(report))

    def test_valid_role_file_controls_cli(self):
        self.box('Caption ' * 20, 12)
        self.prs.save(self.deck)
        path = self.directory / 'roles.json'
        path.write_text(json.dumps({'roles': {'1:shape[1]': 'caption'}}))
        code, output, err = self.cli(str(self.deck), '--roles', str(path), '--json')
        self.assertEqual(code, 0, err)
        self.assertEqual(json.loads(output)['slides'][0]['body_chars'], 0)

    def test_source_placeholder_with_course_name_is_still_error(self):
        self.box('[来源待补：课程统计]')
        findings = [f for f in self.report()['findings'] if f['code'] == 'pending']
        self.assertEqual(findings[0]['severity'], 'error')

    def test_default_list_style_is_used(self):
        shape = self.box('Text', size=None)
        style = OxmlElement('a:defPPr')
        props = OxmlElement('a:defRPr')
        props.set('sz', '700')
        style.append(props)
        shape.text_frame._txBody.find('{http://schemas.openxmlformats.org/drawingml/2006/main}lstStyle').append(style)
        report = self.report()
        self.assertIn(7.0, report['stats']['sizes'])
        self.assertIn('small_text', self.codes(report))


if __name__ == '__main__':
    unittest.main()

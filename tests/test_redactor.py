import io
import os
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml.ns import qn
from PIL import Image, ImageDraw, ImageFont
from presidio_analyzer import RecognizerResult

import main


class RedactorTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.source = Path(temp.name) / 'fixture.docx'
        self.output = self.source.with_stem('output')
        self.truth = self.source.with_suffix('.txt')

    def test_split_match_keeps_unaffected_runs_and_controls(self):
        doc = Document()
        p = doc.add_paragraph()
        p.add_run('label: ').bold = True
        p.add_run('fixture@').italic = True
        p.add_run('example.test')
        p.add_run('  tail\tend\nnext').underline = True
        doc.add_paragraph().add_run('untouched').bold = True
        doc.save(self.source)
        mappings, _, _ = main.Redactor().run(self.source, self.output)
        result = Document(self.output)
        p = result.paragraphs[0]
        self.assertNotIn('fixture@example.test', p.text)
        self.assertEqual(p.runs[0].text, 'label: ')
        self.assertTrue(p.runs[0].bold)
        self.assertEqual(p.runs[1].text, mappings['fixture@example.test'])
        self.assertTrue(p.runs[1].italic)
        self.assertEqual(p.runs[-1].text, '  tail\tend\nnext')
        self.assertTrue(p.runs[-1].underline)
        self.assertEqual(result.paragraphs[1].text, 'untouched')

    def test_crossing_spans_cover_union_without_corrupting_neighbors(self):
        hits = [RecognizerResult('WEBSITE', 1, 5, .6),
                RecognizerResult('EMAIL_ADDRESS', 3, 7, .9)]
        with patch.object(main, 'get_analyzer') as analyzer:
            analyzer.return_value.analyze.return_value = hits
            self.assertEqual(main.Redactor().redact('XabcdefY'), 'X[REDACTED]Y')

    def test_evaluation_counts_misses_across_stories_without_printing_them(self):
        doc = Document()
        section = doc.sections[0]
        section.first_page_header.paragraphs[0].text = 'head@example.test'
        section.even_page_footer.paragraphs[0].text = 'foot@example.test'
        cell = doc.add_table(1, 1).cell(0, 0).add_table(1, 1).cell(0, 0)
        cell.text = 'nested@example.test'
        p = doc.add_paragraph('anchor')
        doc.add_comment(p.runs, 'comment@example.test', author='Fixture')
        for story, reltype in [('footnotes', RT.FOOTNOTES), ('endnotes', RT.ENDNOTES)]:
            xml = (f'<w:{story} xmlns:w="{qn("w:p").split("}")[0][1:]}"><w:p>'
                   f'<w:r><w:t>{story}@example.test</w:t></w:r></w:p></w:{story}>')
            part = Part(PackURI(f'/word/{story}.xml'),
                        f'application/vnd.openxmlformats-officedocument.wordprocessingml.{story}+xml',
                        xml.encode(), doc.part.package)
            doc.part.relate_to(part, reltype)
        values = ['head', 'foot', 'nested', 'comment', 'footnotes', 'endnotes']
        self.truth.write_text(''.join(f'EMAIL_ADDRESS|{v}@example.test\n' for v in values), encoding='utf-8')
        doc.save(self.source)
        console = io.StringIO()
        with redirect_stdout(console):
            report = main.evaluate(self.source, self.source, {}, self.truth)
        self.assertEqual(report['leaked'], len(values))
        self.assertNotIn('@example.test', console.getvalue())
        mappings, _, _ = main.Redactor().run(self.source, self.output)
        with redirect_stdout(console):
            report = main.evaluate(self.source, self.output, mappings, self.truth)
        self.assertEqual(report['leaked'], 0)
        self.assertEqual(set(mappings), {f'{v}@example.test' for v in values})

    def test_image_removal_keeps_neighbor_text_and_drops_shared_media(self):
        doc = Document()
        header = doc.sections[0].header.paragraphs[0]
        body = doc.add_table(1, 1).cell(0, 0).add_table(1, 1).cell(0, 0).paragraphs[0]
        for p in (header, body):
            run = p.add_run('keep')
            run.add_picture(self.image())
        doc.save(self.source)
        with patch.object(main, 'get_ocr_reader') as reader:
            reader.return_value.readtext.return_value = [(None, 'ocr@example.test', .98)]
            _, _, removed = main.Redactor().run(self.source, self.output)
        self.assertEqual(removed, 2)
        result = Document(self.output)
        self.assertEqual(result.sections[0].header.paragraphs[0].text, 'keep')
        cell = result.tables[0].cell(0, 0).tables[0].cell(0, 0)
        self.assertEqual(cell.paragraphs[0].text, 'keep')
        with ZipFile(self.output) as package:
            self.assertFalse(any(name.startswith('word/media/') for name in package.namelist()))

    def test_uncertain_ocr_keeps_images_and_reports_review(self):
        outcomes = [(ValueError('private fixture'), 'failed'), ([], 'no text'),
                    ([(None, 'fixture', .25)], 'low confidence')]
        for response, label in outcomes:
            with self.subTest(label=label):
                doc = Document()
                doc.add_picture(self.image())
                doc.save(self.source)
                with patch.object(main, 'get_ocr_reader') as reader, redirect_stdout(io.StringIO()) as console:
                    call = reader.return_value.readtext
                    if isinstance(response, Exception):
                        call.side_effect = response
                    else:
                        call.return_value = response
                    status = main.cli([str(self.source), '-o', str(self.output)])
                self.assertEqual(status, 3)
                self.assertIn(label, console.getvalue().lower())
                self.assertNotIn('private fixture', console.getvalue())
                self.assertEqual(len(Document(self.output).inline_shapes), 1)
                self.output.unlink()

    def test_external_image_is_flagged_without_fetching_it(self):
        doc = Document()
        doc.add_picture(self.image())
        blip = doc.element.body.xpath('.//a:blip')[0]
        del blip.attrib[qn('r:embed')]
        blip.set(qn('r:link'), doc.part.relate_to('https://example.test/fixture.png', RT.IMAGE, is_external=True))
        doc.save(self.source)
        with redirect_stdout(io.StringIO()) as console:
            status = main.cli([str(self.source), '-o', str(self.output)])
        self.assertEqual(status, 3)
        self.assertIn('unsupported', console.getvalue().lower())
        self.assertNotIn('example.test', console.getvalue())

    def test_external_cli_is_opt_in_and_does_not_overwrite(self):
        doc = Document()
        doc.add_paragraph('cli-fixture@example.test')
        doc.save(self.source)
        cmd = [sys.executable, str(Path(main.__file__)), str(self.source), '-o', str(self.output)]
        run = subprocess.run(cmd, capture_output=True, text=True)
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertNotIn('ground truth', run.stdout.lower())
        self.assertNotIn('cli-fixture@example.test', Document(self.output).paragraphs[0].text)
        saved = self.output.read_bytes()
        run = subprocess.run(cmd, capture_output=True, text=True)
        self.assertEqual(run.returncode, 2, run.stderr)
        self.assertIn('exists', run.stderr)
        self.assertEqual(self.output.read_bytes(), saved)

    def test_cli_flag_known_miss_without_printing_fixture_value(self):
        doc = Document()
        doc.add_paragraph('a generated specimen')
        doc.save(self.source)
        self.truth.write_text('PERSON|generated specimen\n', encoding='utf-8')
        with redirect_stdout(io.StringIO()) as console:
            status = main.cli([str(self.source), '--ground-truth', str(self.truth)])
        self.assertEqual(status, 3)
        self.assertIn('Still present: 1', console.getvalue())
        self.assertNotIn('generated specimen', console.getvalue())
        self.assertTrue(self.source.with_stem('fixture_REDACTED').is_file())

    def test_legacy_picture_relationship_is_scanned(self):
        doc = Document()
        doc.add_picture(self.image())
        drawing = doc.element.body.xpath('.//w:drawing')[0]
        rid = drawing.xpath('.//a:blip')[0].get(qn('r:embed'))
        pict = drawing.makeelement(qn('w:pict'))
        imagedata = pict.makeelement('{urn:schemas-microsoft-com:vml}imagedata')
        imagedata.set('{urn:schemas-microsoft-com:office:office}relid', rid)
        pict.append(imagedata)
        drawing.getparent().replace(drawing, pict)
        doc.save(self.source)
        with patch.object(main, 'get_ocr_reader') as reader:
            reader.return_value.readtext.return_value = [(None, 'ocr@example.test', .99)]
            _, _, removed = main.Redactor().run(self.source, self.output)
        self.assertEqual(removed, 1)
        with ZipFile(self.output) as package:
            self.assertFalse(any(name.startswith('word/media/') for name in package.namelist()))

    @unittest.skipUnless(os.getenv('PII_REAL_OCR') == '1', 'optional EasyOCR end-to-end smoke')
    def test_real_ocr_removes_picture_with_synthetic_email(self):
        image = Image.new('RGB', (950, 140), 'white')
        ImageDraw.Draw(image).text((35, 30), 'fixture@example.com', fill='black', font=ImageFont.load_default(size=64))
        data = io.BytesIO()
        image.save(data, format='PNG')
        data.seek(0)
        doc = Document()
        doc.sections[0].header.paragraphs[0].add_run().add_picture(data)
        doc.save(self.source)
        with redirect_stdout(io.StringIO()) as console:
            status = main.cli([str(self.source), '-o', str(self.output)])
        self.assertEqual(status, 0, console.getvalue())
        self.assertIn('Pictures removed: 1', console.getvalue())
        with ZipFile(self.output) as package:
            self.assertFalse(any(name.startswith('word/media/') for name in package.namelist()))

    def test_tab_preserved_across_replacement(self):
        doc = Document()
        p = doc.add_paragraph()
        p.add_run('Name:').bold = True
        p.add_run('\t')
        p.add_run('John Doe').italic = True
        p.add_run('\n')
        p.add_run('End.').underline = True
        doc.save(self.source)
        mappings, _, _ = main.Redactor().run(self.source, self.output)
        result = Document(self.output)
        p = result.paragraphs[0]
        self.assertIn('\t', p.text)
        self.assertIn('\n', p.text)
        self.assertTrue(p.runs[0].bold)
        self.assertTrue(p.runs[2].italic)
        self.assertTrue(p.runs[-1].underline)
        self.assertEqual(p.runs[2].text, mappings['John Doe'])

    @staticmethod
    def image():
        data = io.BytesIO()
        Image.new('RGB', (16, 16), 'white').save(data, format='PNG')
        data.seek(0)
        return data


if __name__ == '__main__':
    unittest.main()

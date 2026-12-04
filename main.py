import argparse
from collections import Counter
from functools import cache
from importlib.util import find_spec
from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from faker import Faker
from lxml import etree
from presidio_analyzer import AnalyzerEngine, Pattern, PatternRecognizer
from presidio_analyzer.nlp_engine import NlpEngineProvider
from presidio_analyzer.predefined_recognizers import EmailRecognizer

MODEL = 'en_core_web_lg'
PATTERNS = {
    'AADHAAR': (r'\b\d{4}[\s-]?\d{4}[\s-]?\d{4}\b', 0.8),
    'PAN': (r'\b[A-Z]{5}\d{4}[A-Z]\b', 0.9),
    'CIN': (r'\b[LU]\d{5}[A-Z]{2}\d{4}[A-Z]{3}\d{6}\b', 0.9),
    'SEBI_REG_NO': (r'\bIN[A-Z]{1,3}\d{6,9}\b', 0.9),
    'FIRM_REG_NO': (r'\b\d{6}W\b', 0.7),
    'PINCODE': (r'\b\d{3}[\s-]?\d{3}\b', 0.6),
    'WEBSITE': (r'(?i)(?<!@)\b(?:https?://)?(?:www\.)?[a-z0-9-]+\.[a-z]{2,}(?:/[^\s]*)?\b(?!@)', 0.6),
    'PHONE_NUMBER': (r'(?:\+?\s*91[\s-]?)(?:\(?\d{2,4}\)?[\s-]?)?\d{2,6}(?:[\s-]?\d{2,6}){0,4}'
                     r'|0\d{2,4}[\s-]?\d{6,8}|\b[6-9]\d{9}\b', 0.85),
}
ENTITIES = ['PERSON', 'EMAIL_ADDRESS', *PATTERNS]
TEMPLATES = {
    'PHONE_NUMBER': '+91 ##########', 'AADHAAR': '#### #### ####',
    'PAN': '?????####?', 'CIN': 'L#####??####???######', 'SEBI_REG_NO': 'IN??######',
    'FIRM_REG_NO': '######W', 'PINCODE': '### ###',
}
STORY_TYPES = {RT.HEADER, RT.FOOTER, RT.FOOTNOTES, RT.ENDNOTES, RT.COMMENTS}
DRAWINGS = {qn('w:drawing'), qn('w:pict')}
TEXT_BREAKS = DRAWINGS | {qn(f'w:{tag}') for tag in ('tab', 'br', 'cr', 'fldChar', 'instrText')}
REL_ATTRS = {qn(f'r:{tag}') for tag in ('id', 'embed', 'link')} | {'{urn:schemas-microsoft-com:office:office}relid'}
IMAGE_TAGS = {qn('a:blip'), '{urn:schemas-microsoft-com:vml}imagedata'}
W_P, W_T = qn('w:p'), qn('w:t')
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
OCR_CONFIDENCE = 0.5
fake = Faker()


@cache
def get_analyzer():
    if find_spec(MODEL) is None:
        raise RuntimeError('Install the spaCy model with: python -m spacy download en_core_web_lg')
    provider = NlpEngineProvider(nlp_configuration={
        'nlp_engine_name': 'spacy', 'models': [{'lang_code': 'en', 'model_name': MODEL}],
    })
    analyzer = AnalyzerEngine(nlp_engine=provider.create_engine())
    # The stock email validator can fetch a suffix list; use its pattern offline.
    analyzer.registry.remove_recognizer('EmailRecognizer')
    analyzer.registry.add_recognizer(PatternRecognizer('EMAIL_ADDRESS', patterns=EmailRecognizer.PATTERNS))
    for entity, (pattern, score) in PATTERNS.items():
        analyzer.registry.add_recognizer(PatternRecognizer(entity, patterns=[Pattern(entity, pattern, score)]))
    return analyzer


@cache
def get_ocr_reader():
    import easyocr

    return easyocr.Reader(['en'], gpu=False, verbose=False)


def story_parts(doc):
    yield doc.part, doc.element
    seen = set()
    for rel in doc.part.rels.values():
        if rel.reltype in STORY_TYPES and not rel.is_external and rel.target_part not in seen:
            part = rel.target_part
            seen.add(part)
            yield part, part.element if hasattr(part, 'element') else parse_xml(part.blob)


def text_segments(root):
    def own_nodes(parent):
        for child in parent:
            if child.tag in TEXT_BREAKS or child.tag == W_T:
                yield child
            elif child.tag != W_P:
                yield from own_nodes(child)

    for paragraph in root.iter(W_P):
        nodes = []
        for node in own_nodes(paragraph):
            if node.tag == W_T:
                if node.text:
                    nodes.append(node)
            elif node.tag in DRAWINGS | {qn('w:tab'), qn('w:br'), qn('w:cr')}:
                if nodes:
                    yield nodes
                    nodes = []
        if nodes:
            yield nodes


class Redactor:
    def __init__(self, *, skip_ocr=False):
        self.skip_ocr = skip_ocr
        self.mappings = {}
        self.images = Counter()
        self._ocr_failed = False

    def fake_for(self, entity, original):
        key = (entity, original)
        if key not in self.mappings:
            if entity == 'PERSON':
                value = fake.name()
            elif entity == 'EMAIL_ADDRESS':
                value = fake.email()
            elif entity == 'WEBSITE':
                value = fake.domain_name()
            elif entity in TEMPLATES:
                value = fake.bothify(TEMPLATES[entity], letters='ABCDEFGHIJKLMNOPQRSTUVWXYZ')
            else:
                value = '[REDACTED]'
            self.mappings[key] = value if value.casefold() != original.casefold() else '[REDACTED]'
        return self.mappings[key]

    @staticmethod
    def _hits(text):
        return get_analyzer().analyze(text=text, entities=ENTITIES, language='en') if text.strip() else []

    def _edits(self, text):
        hits = sorted(self._hits(text), key=lambda r: (r.start, -r.end, -r.score, r.entity_type))
        groups = []
        for hit in hits:
            if groups and hit.start < groups[-1][1]:
                first, end = groups[-1]
                groups[-1] = first, max(end, hit.end)
            else:
                groups.append((hit, hit.end))
        for first, end in reversed(groups):
            # Crossing spans have no trustworthy single type; mask the entire union.
            entity = first.entity_type if first.end == end else None
            yield first.start, end, self.fake_for(entity, text[first.start:end])

    def redact(self, text):
        for start, end, replacement in self._edits(text):
            text = text[:start] + replacement + text[end:]
        return text

    def _redact_xml_part(self, root):
        for nodes in text_segments(root):
            slots = []
            offset = 0
            for node in nodes:
                end = offset + len(node.text)
                slots.append((offset, end, node))
                offset = end
            for start, end, replacement in self._edits(''.join(node.text for node in nodes)):
                for left, right, node in slots:
                    if left < end and start < right:
                        insert = replacement if left <= start else ''
                        node.text = node.text[:max(0, start - left)] + insert + node.text[end - left:]
                        if node.text != node.text.strip():
                            node.set(XML_SPACE, 'preserve')

    def _inspect_image(self, blob):
        if self.skip_ocr:
            return 'skipped'
        if self._ocr_failed:
            return 'failed'
        try:
            reader = get_ocr_reader()
        except Exception:
            self._ocr_failed = True
            return 'failed'
        try:
            words = [(text, score) for _, text, score in reader.readtext(blob) if text.strip()]
        except Exception:
            return 'failed'
        if not words:
            return 'no text'
        if self._hits(' '.join(text for text, _ in words)):
            return 'removed'
        return 'low confidence' if any(score < OCR_CONFIDENCE for _, score in words) else 'no match'

    def _remove_pii_images(self, part, root, scanned):
        def own_nodes(parent):
            for child in parent:
                if child.tag not in DRAWINGS:
                    yield child
                    yield from own_nodes(child)

        removed_ids = set()
        for drawing in reversed(list(root.iter(*DRAWINGS))):
            image_ids = set()
            picture = False
            for node in own_nodes(drawing):
                picture |= node.tag in IMAGE_TAGS
                for attr in REL_ATTRS.intersection(node.attrib):
                    rid = node.get(attr)
                    rel = part.rels.get(rid)
                    if node.tag in IMAGE_TAGS or (rel is not None and rel.reltype == RT.IMAGE):
                        image_ids.add(rid)
            if not image_ids and not picture:
                continue
            statuses = set() if image_ids else {'unsupported'}
            for rid in sorted(image_ids):
                rel = part.rels.get(rid)
                if rel is None or rel.is_external or rel.reltype != RT.IMAGE:
                    statuses.add('unsupported')
                    continue
                image = rel.target_part
                if image not in scanned:
                    scanned[image] = self._inspect_image(image.blob)
                statuses.add(scanned[image])
            if 'removed' in statuses:
                drawing.getparent().remove(drawing)
                removed_ids.update(image_ids)
                self.images['removed'] += 1
            else:
                self.images.update(statuses - {'no match'} or {'no match'})
        if removed_ids:
            live_ids = {node.get(attr) for node in root.iter() for attr in REL_ATTRS.intersection(node.attrib)}
            for rid in removed_ids - live_ids:
                rel = part.rels.get(rid)
                if rel is not None and rel.reltype == RT.IMAGE:
                    del part.rels[rid]

    def run(self, in_path, out_path=None):
        in_path = Path(in_path)
        out_path = Path(out_path) if out_path else in_path.with_stem(in_path.stem + '_REDACTED')
        if out_path.exists():
            raise FileExistsError(out_path)
        self.mappings.clear()
        self.images.clear()
        self._ocr_failed = False
        doc = Document(in_path)
        scanned = {}
        for part, root in story_parts(doc):
            self._redact_xml_part(root)
            self._remove_pii_images(part, root, scanned)
            if not hasattr(part, 'element'):
                part._blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        with out_path.open('xb') as output:
            try:
                doc.save(output)
            except Exception:
                output.close()
                out_path.unlink()
                raise
        return {original: value for (_, original), value in self.mappings.items()}, str(out_path), self.images['removed']


def extract_text(path):
    return '\n'.join(''.join(node.text for node in nodes)
                     for _, root in story_parts(Document(path)) for nodes in text_segments(root))


def load_ground_truth(path):
    truth = {}
    with open(path, encoding='utf-8-sig') as source:
        for number, line in enumerate(source, 1):
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            entity, sep, value = line.partition('|')
            if not sep or not entity.strip() or not value.strip():
                raise ValueError(f'Invalid ground truth on line {number}; expected TYPE|value.')
            truth.setdefault(entity.strip(), set()).add(value.strip().casefold())
    return truth


def evaluate(original_path, redacted_path, mappings, truth_path):
    return evaluate_truth(redacted_path, mappings, load_ground_truth(truth_path))


def evaluate_truth(redacted_path, mappings, truth):
    red_text = extract_text(redacted_path).casefold()
    leaked = sum(value in red_text for values in truth.values() for value in values)
    total = sum(map(len, truth.values()))
    recall = (total - leaked) / total if total else 0
    all_values = set().union(*truth.values())
    precision = sum(value.casefold() in all_values for value in mappings) / len(mappings) if mappings else 0
    f1 = 2 * recall * precision / (recall + precision) if recall + precision else 0
    print(f'Ground truth values: {total} | Still present: {leaked} | Not found: {total - leaked}')
    print(f'Fixture recall: {recall:.1%} | Fixture precision: {precision:.1%} | F1: {f1:.1%}')
    return {'recall': recall, 'precision': precision, 'f1': f1, 'total_truth': total, 'leaked': leaked}


def cli(argv=None):
    parser = argparse.ArgumentParser(
        description='Replace detected PII in a DOCX copy; remove pictures with detected PII.',
        epilog='Exit codes: 0 completed, 2 error, 3 copy saved but review flagged. Always review before sharing.',
    )
    parser.add_argument('input', type=Path, help='source .docx file (never overwritten)')
    parser.add_argument('-o', '--output', type=Path, help='new .docx file (default: INPUT_REDACTED.docx)')
    parser.add_argument('--ground-truth', type=Path, help='optional UTF-8 TYPE|value fixture; prints counts only')
    parser.add_argument('--skip-ocr', action='store_true', help='keep embedded pictures without scanning; flag for review')
    args = parser.parse_args(argv)
    if args.input.suffix.lower() != '.docx' or (args.output and args.output.suffix.lower() != '.docx'):
        parser.error('Input and output must use the .docx extension.')
    if not args.input.is_file():
        parser.error('Input file does not exist or is not a file.')
    truth = None
    if args.ground_truth is not None:
        try:
            truth = load_ground_truth(args.ground_truth)
        except (OSError, UnicodeError):
            parser.error('Cannot read ground truth; provide a readable UTF-8 file.')
        except ValueError as exc:
            parser.error(str(exc))
    if find_spec(MODEL) is None:
        parser.error('Install the spaCy model with: python -m spacy download en_core_web_lg')
    redactor = Redactor(skip_ocr=args.skip_ocr)
    try:
        mappings, output, removed = redactor.run(args.input, args.output)
    except FileExistsError:
        parser.error('Output already exists; choose a new path with --output.')
    except (BadZipFile, PackageNotFoundError, etree.XMLSyntaxError, KeyError, ValueError):
        parser.error('Could not process this DOCX; check that it is a valid, readable Word document.')
    except OSError:
        parser.error('Could not read the input or write the output; check file permissions and the output directory.')
    print(f'Redacted copy: {output}')
    print(f'Unique text values replaced: {len(mappings)} | Pictures removed: {removed} | '
          f'Pictures with no OCR match: {redactor.images["no match"]}')
    review = {reason: count for reason, count in redactor.images.items() if reason not in {'removed', 'no match'}}
    if review:
        details = ', '.join(f'{reason}: {count}' for reason, count in sorted(review.items()))
        print(f'WARNING: Review retained pictures (OCR {details}).')
        if redactor.images['failed']:
            print('Check EasyOCR installation and model availability, then retry or inspect the pictures manually.')
    missed = truth is not None and evaluate_truth(output, mappings, truth)['leaked'] > 0
    print('Review the copy before sharing; automated detection is not a guarantee.')
    return 3 if review or missed else 0


if __name__ == '__main__':
    raise SystemExit(cli())

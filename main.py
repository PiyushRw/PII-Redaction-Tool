import sys
from pathlib import Path

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from presidio_analyzer import AnalyzerEngine, Pattern, PatternRecognizer
from presidio_analyzer.nlp_engine import NlpEngineProvider
from faker import Faker


_ocr_reader = None


def get_ocr_reader():
    global _ocr_reader
    if _ocr_reader is None:
        import easyocr
        _ocr_reader = easyocr.Reader(["en"], gpu=False)
    return _ocr_reader

fake = Faker()

config = {
    'nlp_engine_name': 'spacy',
    'models': [{'lang_code': 'en', 'model_name': 'en_core_web_lg'}]
}
provider = NlpEngineProvider(nlp_configuration=config)
nlp_engine = provider.create_engine()
analyzer = AnalyzerEngine(nlp_engine=nlp_engine)


aadhaar_pattern = Pattern(name="aadhaar", regex=r"\b\d{4}[\s-]?\d{4}[\s-]?\d{4}\b", score=0.8)
pan_pattern = Pattern(name="pan", regex=r"\b[A-Z]{5}\d{4}[A-Z]\b", score=0.9)
cin_pattern = Pattern(name="cin", regex=r"\b[LU]\d{5}[A-Z]{2}\d{4}[A-Z]{3}\d{6}\b", score=0.9)
sebi_pattern = Pattern(name="sebi", regex=r"\bIN[A-Z]{1,3}\d{6,9}\b", score=0.9)
firm_pattern = Pattern(name="firm", regex=r"\b\d{6}W\b", score=0.7)
pincode_pattern = Pattern(name="pincode", regex=r"\b\d{3}[\s-]?\d{3}\b", score=0.6)

url_pattern = Pattern(name="url", regex=r"(?i)(?<!@)\b(?:https?://)?(?:www\.)?[a-z0-9-]+\.[a-z]{2,}(?:/[^\s]*)?\b(?!@)", score=0.6)

phone_pattern = Pattern(
    name="indian_phone",
    regex=r"(?:\+?\s*91[\s-]?)(?:\(?\d{2,4}\)?[\s-]?)?\d{2,6}(?:[\s-]?\d{2,6}){0,4}"
          r"|0\d{2,4}[\s-]?\d{6,8}"
          r"|\b[6-9]\d{9}\b",
    score=0.85
)

analyzer.registry.add_recognizer(PatternRecognizer(supported_entity="AADHAAR", patterns=[aadhaar_pattern]))
analyzer.registry.add_recognizer(PatternRecognizer(supported_entity="PAN", patterns=[pan_pattern]))
analyzer.registry.add_recognizer(PatternRecognizer(supported_entity="CIN", patterns=[cin_pattern]))
analyzer.registry.add_recognizer(PatternRecognizer(supported_entity="SEBI_REG_NO", patterns=[sebi_pattern]))
analyzer.registry.add_recognizer(PatternRecognizer(supported_entity="FIRM_REG_NO", patterns=[firm_pattern]))
analyzer.registry.add_recognizer(PatternRecognizer(supported_entity="PINCODE", patterns=[pincode_pattern]))
analyzer.registry.add_recognizer(PatternRecognizer(supported_entity="WEBSITE", patterns=[url_pattern]))
analyzer.registry.add_recognizer(PatternRecognizer(supported_entity="PHONE_NUMBER", patterns=[phone_pattern]))

ENTITIES = ["PERSON", "EMAIL_ADDRESS", "PHONE_NUMBER", "AADHAAR", "PAN", "CIN", "SEBI_REG_NO", "FIRM_REG_NO", "WEBSITE", "PINCODE"]

W_P = qn("w:p")
W_T = qn("w:t")


class Redactor:
    def __init__(self):
        self.mappings = {}

    def fake_for(self, etype, original):
        key = f"{etype}:{original}"
        if key not in self.mappings:
            if etype == "PERSON":
                self.mappings[key] = fake.name()
            elif etype == "EMAIL_ADDRESS":
                self.mappings[key] = fake.email()
            elif etype == "PHONE_NUMBER":
                self.mappings[key] = fake.numerify("+91 ##########")
            elif etype == "AADHAAR":
                self.mappings[key] = fake.numerify("#### #### ####")
            elif etype == "PAN":
                self.mappings[key] = fake.bothify("?????####?")
            elif etype == "CIN":
                self.mappings[key] = fake.bothify("L#####??####???######")
            elif etype == "SEBI_REG_NO":
                self.mappings[key] = fake.bothify("IN??######")
            elif etype == "FIRM_REG_NO":
                self.mappings[key] = fake.numerify("######W")
            elif etype == "PINCODE":
                self.mappings[key] = fake.numerify("### ###")
            elif etype == "WEBSITE":
                self.mappings[key] = fake.domain_name()
            else:
                self.mappings[key] = f"[REDACTED_{etype}]"
        return self.mappings[key]

    def redact(self, text):
        if not text.strip():
            return text
        results = analyzer.analyze(text=text, entities=ENTITIES, language="en")
        results = sorted(results, key=lambda r: r.start, reverse=True)
        for r in results:
            orig = text[r.start:r.end]
            text = text[:r.start] + self.fake_for(r.entity_type, orig) + text[r.end:]
        return text

    def _own_text_elements(self, p):
        result = []
        for t in p.findall(f".//{W_T}"):
            ancestor = t.getparent()
            while ancestor is not None and ancestor.tag != W_P:
                ancestor = ancestor.getparent()
            if ancestor is p:
                result.append(t)
        return result

    def _redact_xml_part(self, root):

        for p in root.iter(W_P):
            t_elements = self._own_text_elements(p)
            if not t_elements:
                continue
            full_text = "".join(t.text or "" for t in t_elements)
            if not full_text.strip():
                continue
            new_text = self.redact(full_text)
            t_elements[0].text = new_text
            for t in t_elements[1:]:
                t.text = ""

    def _redact_headers_footers(self, doc):
        for section in doc.sections:
            for hf in (section.header, section.footer,
                       section.first_page_header, section.first_page_footer,
                       section.even_page_header, section.even_page_footer):
                if hf is not None and hf.part is not None:
                    self._redact_xml_part(hf.part.element)

    def _redact_footnotes_endnotes(self, doc):

        from lxml import etree
        for rel in doc.part.rels.values():
            if rel.reltype in (RT.FOOTNOTES, RT.ENDNOTES):
                part = rel.target_part
                if hasattr(part, "element"):
                    self._redact_xml_part(part.element)
                    continue
                root = etree.fromstring(part.blob)
                self._redact_xml_part(root)
                part._blob = etree.tostring(
                    root, xml_declaration=True, encoding="UTF-8", standalone=True
                )

    def _image_has_pii(self, blob):
        reader = get_ocr_reader()
        try:
            ocr = reader.readtext(blob, detail=0, paragraph=True)
        except Exception:
            try:
                ocr = reader.readtext(blob, detail=0)
            except Exception:
                return False
        text = " ".join(ocr)
        if not text.strip():
            return False
        results = analyzer.analyze(text=text, entities=ENTITIES, language="en")
        return len(results) > 0

    def _remove_pii_images(self, doc):
        removed = 0
        targets = []
        for p in list(doc.paragraphs):
            for drawing in p._element.xpath(".//w:drawing"):
                targets.append(drawing)
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for drawing in p._element.xpath(".//w:drawing"):
                            targets.append(drawing)


        rid_refcount = {}
        for drawing in targets:
            for blip in drawing.xpath(".//a:blip"):
                rId = blip.get(qn("r:embed"))
                if rId:
                    rid_refcount[rId] = rid_refcount.get(rId, 0) + 1

        for drawing in targets:
            for blip in drawing.xpath(".//a:blip"):
                rId = blip.get(qn("r:embed"))
                if not rId:
                    continue
                rel = doc.part.rels.get(rId)
                if not rel or rel.reltype != RT.IMAGE:
                    continue
                part = rel.target_part
                if self._image_has_pii(part.blob):
                    run = drawing.getparent()  # w:r
                    if run is not None and run.getparent() is not None:
                        run.getparent().remove(run)
                        removed += 1
                    rels = doc.part.rels
                    if rId in rels:
                        del rels[rId]
                    still_referenced = any(
                        r.target_part is part for r in doc.part.rels.values()
                    )
                    if not still_referenced:
                        try:
                            part._blob = b""
                        except Exception:
                            pass
        return removed

    def run(self, in_path, out_path=None):
        in_path = Path(in_path)
        if out_path is None:
            out_path = in_path.with_stem(in_path.stem + "_REDACTED")

        doc = Document(str(in_path))
        removed = self._remove_pii_images(doc)


        self._redact_xml_part(doc.element.body)

        self._redact_headers_footers(doc)

        self._redact_footnotes_endnotes(doc)

        doc.save(str(out_path))
        return {k.split(":", 1)[1]: v for k, v in self.mappings.items()}, str(out_path), removed


def extract_text(path):
    doc = Document(path)
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                if cell.text.strip():
                    parts.append(cell.text)
    for section in doc.sections:
        for hf in (section.header, section.footer):
            if hf is not None:
                for p in hf.paragraphs:
                    if p.text.strip():
                        parts.append(p.text)
    return "\n".join(parts)


def load_ground_truth(path):
    truth = {}
    with open(path) as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith("#"):
                etype, original = line.split("|", 1)
                truth.setdefault(etype, set()).add(original)
    return truth


def evaluate(original_path, redacted_path, mappings, truth_path):
    red_text = extract_text(redacted_path).lower()
    truth = load_ground_truth(truth_path)

    leaks = []
    for etype, items in truth.items():
        for item in items:
            if item.lower() in red_text:
                leaks.append({"type": etype, "text": item})

    total_truth = sum(len(v) for v in truth.values())
    leaked = len(leaks)
    recalled = total_truth - leaked
    recall = recalled / total_truth if total_truth else 0

    all_truth_items = {item for items in truth.values() for item in items}
    real_mapped = sum(1 for original in mappings if original in all_truth_items)
    precision = real_mapped / len(mappings) if mappings else 0
    f1 = 2 * recall * precision / (recall + precision) if (recall + precision) else 0

    print(f"Ground truth PII: {total_truth} | Leaked: {leaked} | Recalled: {recalled}")
    print(f"Recall: {recall:.1%} | Precision: {precision:.1%} | F1: {f1:.1%}")
    if leaks:
        print(f"Leaked items: {[l['text'] for l in leaks]}")

    return {"recall": recall, "precision": precision, "f1": f1,
            "total_truth": total_truth, "leaked": leaked}


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python main.py <path_to_docx> [ground_truth_path]")
        sys.exit(1)

    input_path = sys.argv[1]
    truth_path = sys.argv[2] if len(sys.argv) > 2 else str(Path(__file__).parent / "ground_truth.txt")

    redactor = Redactor()
    mappings, out_path, removed = redactor.run(input_path)
    print(f"Redacted file saved to: {out_path}")
    print(f"Redacted {len(mappings)} unique PII items | Images removed (PII in OCR): {removed}")
    print("\n=== EVALUATION ===")
    evaluate(input_path, out_path, mappings, truth_path)

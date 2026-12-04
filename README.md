# PII Redaction Tool

Make a `.docx` copy with detected personally identifiable information replaced by synthetic values. The CLI uses Presidio and spaCy for English entity detection and patterns for emails, websites, and Indian identifiers (including PAN, Aadhaar, phone numbers, and postal PIN codes). A replacement is reused for the same value and entity type within one document.

## Install and run

Use Python 3.12 in a virtual environment. Install the dependencies (including the large spaCy model):

```sh
python -m pip install -r requirements.txt
python main.py --help
python main.py fixture.docx --output fixture-redacted.docx
```

Without `--output`, `fixture.docx` becomes `fixture_REDACTED.docx` beside the input. The input and any existing output are never overwritten.

To inspect pictures, install `easyocr==1.7.2` (`python -m pip install easyocr==1.7.2`); on Windows or Linux you can install CPU-only `torch` and `torchvision` from PyTorch's CPU index first. EasyOCR runs locally; its first image scan can download model weights. Use `--skip-ocr` for text-only processing; any retained pictures are flagged. The CLI never fetches linked images.

| Exit | Meaning |
| --- | --- |
| `0` | Copy saved; no specific review issue was flagged. **Still review before sharing.** |
| `2` | Invalid arguments, missing model, or input/output error. |
| `3` | Copy saved; inspect retained pictures or an evaluation miss before sharing. |

## What gets scanned

- Word paragraph text in the body (including nested tables and Word text boxes), existing headers/footers (including first/even variants), footnotes, endnotes, and comments. Text is matched across adjacent runs without moving unrelated text or losing run formatting, tabs, or line breaks. A replacement inherits the first matched run's formatting. Crossing detections are masked once over their full union.
- Embedded pictures in those same parts are removed when OCR finds a supported entity. Removal leaves adjacent run text intact. Failed, skipped, empty, low-confidence (below `0.5`), or unsupported OCR is reported as counts; uncertain images stay in the copy for manual review. A high-confidence OCR result with no match is not proof a picture is safe.

This is a **best-effort review aid**, not a document sanitizer. It does not scrub metadata, hyperlink destinations, image alt text, deleted revisions, embedded objects, fields, or arbitrary package parts. Matches do not span paragraphs, cells, tabs, or hard breaks. Names, addresses, and identifiers may be missed; numeric and domain patterns can also overmatch. Replacements can change text wrapping. Inspect the entire output, including retained images, before sharing.

## Evaluate with synthetic ground truth

Evaluation is opt-in. Create a separate UTF-8 file with one `TYPE|value` per line, for example `EMAIL_ADDRESS|fixture@example.test`, and run:

```sh
python main.py fixture.docx --output fixture-redacted.docx --ground-truth synthetic-truth.txt
```

The CLI reports only aggregate counts and fixture metrics, never raw values or OCR text. Fixture recall is the share of listed values not found by a case-insensitive substring check of covered output text; fixture precision compares unique replaced strings with the fixture. Neither metric measures picture coverage or proves a file is safe.

## Tests and CI

```sh
python -m pip install 'Pillow>=10.1,<14'
python -m unittest discover -s tests -v
```

GitHub Actions runs the same suite against generated DOCX fixtures, with the real text analyzer and controlled OCR responses. With EasyOCR installed, set `PII_REAL_OCR=1` when running the suite to also scan a generated picture with the real OCR engine. No source documents or real PII are needed.

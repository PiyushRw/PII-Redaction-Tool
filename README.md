# PII Redactor — README

## Approach

The redactor combines two detection layers over a `.docx` file 

1. **NER model (Presidio + spaCy `en_core_web_lg`)** — used for open-ended
   entity types that don't have a fixed format, primarily `PERSON`,
   `EMAIL_ADDRESS`, and website hostnames. Presidio's `AnalyzerEngine` wraps
   spaCy's named-entity recognizer and applies its own scoring/context rules
   on top.
2. **Regex-based custom recognizers** — used for India-specific identifiers
   that have a fixed structure and wouldn't be reliably caught by a general
   NER model: Aadhaar numbers, PAN, CIN, SEBI registration numbers, firm
   registration numbers, phone numbers, and  postal
   PIN codes.

Each detected span is replaced with a **fake value of the same type**,
generated with the `Faker` library and cached per unique original string
(so the same original always maps to the same fake value throughout the
document, keeping cross-references internally consistent).

For images, embedded pictures are OCR'd with **EasyOCR**; if the extracted
text trips any of the same recognizers, the image is stripped from the
document rather than redacted in place . I though of just blurring first but
because the blur may be removed with ai i removed the whole image..

## Tradeoffs and known false positives / negatives

- **Phone regex is intentionally loose.** To catch India's many phone
  formats (`+91 xx xxxx xxxx`, `0xx-xxxxxxxx`, 10-digit mobile numbers
  starting 6–9, with optional spaces/dashes), this pattern also matches some 
  non numbers so that can also be misleading
- **Website regex is similarly loose** (`word.tld`-shaped strings), and can
  occasionally match non-URL text that happens to contain a dot followed by
  letters (e.g. abbreviations).
- **PIN code regex** (`\d{3}[\s-]?\d{3}`) is unavoidably ambiguous on its
  own — so any six digit no. could be calssifies as a pin code.
- **False negatives cluster around names split across table cells.**
  It sometimes doesn't work well for tables.
- **State/country names are intentionally not treated as PII.** "Maharashtra"
  or "India" appearing alone so I didn't remove them just removed the Pin code.

## Evaluation caveat

The redactor's output is scored against a ground-truth file
(`ground_truth.txt`) of real PII values manually extracted and verified
from the source document. This ground truth is a large, hand-checked
sample (127 items) but I can't say it's 100% complete i could have missed some.
also i couldn't do anything about the physical adrresses.

to run the main.py use this
```
 python main.py "C:\Users\piyu1\Downloads\Red Herring Prospectus.docx"
 
 ```

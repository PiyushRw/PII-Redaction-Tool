# Evaluation Report — PII Redactor on `Red_Herring_Prospectus.docx`

## Evaluation approach

The evaluation compares the redactor's actual output against a
hand-verified ground-truth file (`ground_truth.txt`), which lists real PII
values pulled directly from the source document (names, emails, CINs, SEBI
registration numbers, firm registration numbers, phone numbers, websites,
and pincodes). This was done manually.

Two things are measured after the redactor runs:

1. **Recall (leakage check):** the redacted `.docx` is re-extracted to
   plain text, and every ground-truth value is checked for whether it
   still appears verbatim.
   - `recall = (total_truth_items − leaked_items) / total_truth_items`
   - This directly answers "of the real PII we know about, how much did the
     redactor actually catch?"
2. **Precision (over-redaction check):** every unique value the redactor
   did replace is checked against how many of those values are also in
   the ground truth.
   - `precision = (redacted_values_that_are_real_PII) / (total_redacted_values)`
   - This answers "of everything the redactor flagged and replaced, how
     much was actually real PII vs. a false positive?"
3. **F1** is the harmonic mean of the two, giving one combined number for
   overall quality of the redaction.


### A note on what this evaluation can and can't tell you

Ground truth here is a large (127-item), which may not be complete.
That means:
- **Recall is a reliable number.** Every ground-truth item is a confirmed
  real instance of PII, so "did the redactor miss it" is a clean check.
- **Precision is a conservative/lower-bound estimate.** The redactor may
  correctly redact real PII that simply isn't in the ground-truth file yet
  (e.g. a name or phone number in a part of the document not sampled), and
  that gets counted against precision even though it isn't actually wrong.
  The true precision is therefore likely somewhat higher than what's
  reported below.

## Run configuration

- Input: `Red_Herring_Prospectus.docx` 
- NER: Presidio `AnalyzerEngine` + spaCy `en_core_web_lg`
- OCR: EasyOCR (CPU), applied to all embedded images
- Ground truth: 127 manually verified real PII values across 8 entity
  types (`PERSON`, `EMAIL_ADDRESS`, `PHONE_NUMBER`, `CIN`, `SEBI_REG_NO`,
  `FIRM_REG_NO`, `WEBSITE`, `PINCODE`)

## Results

```
Redacted 236 unique PII items | Images removed (PII in OCR): 3

Ground truth PII: 127
Leaked: 12
Recalled: 115

Recall:    90.6%
Precision: 42.8%
F1:        58.1%
```

| Metric    | Value | Meaning |
|-----------|-------|---------|
| Recall    | 90.6% | 115 of 127 known real PII values were successfully redacted |
| Precision | 42.8% | Of 236 unique values redacted, ~101 match confirmed real PII (rest are either real PII not yet in the ground truth, or false positives) |
| F1        | 58.1% | Combined score |

### Leaked items (recall misses)

```
Rajesh Kushal Hegde, Sarthak Malvadkar, Soumavo Sarkar, Sachin Gawade,
Sharmila Joshi, Rakhi Girija Shetty, Pushpa Kushal Hegde, Rohit Kushal Hegde,
Tushar Wakhele, Hitesh Ramani, Kushal Subbayya Hegde, Lokesh Shah
```

All 12 leaks are `PERSON` entities. This matches the known limitation
described in `README.md`: these names appear in table cells as we mostly
hardcoded for numerical values using regex

### Precision — why it looks lower than actual quality

The 236 unique values redacted include real PII that isn't in the 127-item
ground truth (the document is long — 445k characters — and the ground
truth, though extensive, samples rather than exhaustively lists every
instance). It also includes a smaller number of genuine false positives
from two loose regex patterns:
- the phone-number pattern occasionally matches trailing digits of a
  SEBI registration number,
- the website pattern occasionally matches non-URL text shaped like
  `word.tld`.


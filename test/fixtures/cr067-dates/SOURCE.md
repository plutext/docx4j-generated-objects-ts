# Word's reading of a date with no time (CR-028)

docx4j's date-forms probe (docx4j CR-067 sections 12.1 and 12.2; docx4j `c58e36e64`,
`docx4j-core-tests/src/test/resources/fields/cr067-dates/`). Jason opened it in Word 365 (version 2608, build 20326.20232), in
Sydney's zone, and saved it, on 28 October 2026.

- `source/word/document.xml` is the main part of `date-forms-r1.docx` (SHA-1 `298bab552653bf353ff0ab368a69b67a474d0129`).
- `word365/word/document.xml` is the main part of Word's save, `date-forms-r1-word365.docx` (SHA-1
  `f303be2acf74f312455eadef222299a745dba407`).

The parts are the archives' bytes, unedited. Their SHA-256: source `b5c4f6f5…`, Word's save `735fcd9a…`. Nothing else was taken from the
archives: Part 1 of the probe reads core properties, which this package doesn't interpret.

| Case | Where | Source | Word showed | Word's save |
|---|---|---|---|---|
| R01 | `w:ins/@w:date` | `2024-02-03` | 3/02/2024 12:00:00 AM | `2024-02-03T00:00:00Z` |
| R02 | the same | `2025-06-07T08:09:10` | 7/06/2025 8:09 AM | `2025-06-07T08:09:00Z` |
| R03 | the same | `2025-01-02T03:04:05Z` | 2/01/2025 3:04 AM | `2025-01-02T03:04:00Z` |
| B01 | `w:sdtPr/w:date/@w:fullDate` | `2024-02-03` | the picker on 3 Feb 2024 | `2024-02-03T00:00:00Z` |
| B02 | the same | `2025-06-07T08:09:10` | the picker on 7 Jun 2025 | `2025-06-07T08:09:00Z` |
| B03 | the same | `2025-01-02T03:04:05Z` | the picker on 2 Jan 2025 | `2025-01-02T03:04:00Z` |

B01 to B03 don't show that Word read the attribute: each control's text is its value, and Word's save takes `w:fullDate` from the
control's text (CR-028 section 2.3, measured on 30 December 2026).

# ISO's password attributes, `w:cnfStyle`'s twelve and custom number formats, as Word 365 writes them (CR-027)

15 parts of the Word rounds behind docx4j's CR-088 (its `CR-088-notes/phase0-findings.md`), run through the Word bridge (`958f35f`) in
Word 365 16.0.20326.20440 on Windows on 29 December 2026, each opened silently. docx4j built the probes from scratch, by
script; none is a corpus document. The one thing from outside is q01 to q05's five `w:format` strings, Word's own names, found by the
portfolio's count of real files. `test/word365-iso.mjs` reads the parts. They were copied the same day with docx4j's leave (docx4j-ce).

`<round>/<probe>/word365/word/<part>.xml` is a part of Word's save of the probe, and `source` a part of the probe itself.

| Round | Probe | Part | What it holds |
|---|---|---|---|
| cr088-w1 | p01, p02 (`source`) | `settings.xml` | a password on `w:documentProtection`: ISO's four attributes alone (p01), and beside the older form's (p02) |
| cr088-w1 | p03, p04, p09 | `document.xml` | tables whose `w:cnfStyle` the probe gave as the twelve alone, as disagreeing with `w:val`, and in a Strict document. Word's save writes both forms, right and alike, in all 176 |
| cr088-w1 | p05, p06 | `numbering.xml` | zero-padded formats, which the probe gave in an `mc:AlternateContent` (p05) and bare (p06). Word writes both in one |
| cr088-w2 | q01 to q05 | `numbering.xml` | the Greek (small and capital), Turkish (small and capital) and Bulgarian formats |
| cr088-w3 | g01, g02 | `numbering.xml` | the Greek formats at more start values |
| cr088-w4 | j03 | `numbering.xml` | the formats' marks, at chosen start values |

- **Why p01 and p02 are the probes, not Word's saves:** Word's save of each has `w:enforcement="0"` and no password in either form,
  which docx4j's findings leave unexplained. Word writes the form in real files: 111 of the 132 counted name Word 16. The hashes
  are of test values made up for the probes.
- **p09 is Word's transitional save** of a Strict document, not the Strict markup, which this package's facade doesn't read. docx4j
  has that as `cnfStyle/attributes-strict.docx` in its core tests (`56c8370a4`).
- **Not here:** Word's saves of docx4j's own output (rounds w3 and w5), which repeat these forms, and Word's saves of probes whose
  format it turned into a built-in one, which 0.10.0 already kept.

The parts are the archives' bytes, unedited. `manifest.json` gives, for each part: its package's name and SHA-256, the part's
SHA-256, which the test checks, the probe's SHA-256, and what the job's `result.json` recorded (Word's build, the bridge, `opened`,
the dialogs counted, and `complete`). Before extraction each probe was checked against its round's `.sha256` pin, and each save
against its `result.json`.

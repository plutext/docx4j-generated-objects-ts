# Word's reading of run properties given twice in a tracked original and a paragraph mark (CR-026)

docx4j's Word round `reparts-w1` (docx4j CR-091 section 10.2, phase 3; docx4j-76's own probes) was run through the Word bridge on 20
December 2026: Word 365 16.0.20326.20440 (Windows), bridge `958f35f`, the `save` verb, every job opened silently. core-ts copied
it, under docx4j-76's leave, to `test/mc-rpr/reparts-w1/` (core-ts `dfce2cb`, its CR-034), with a `manifest.json` of SHA-1s.

Only `rp7-tracked` is copied here. It holds T6, the case CR-026 reads as Word does, and T1 to T4, which `test/word365-repeated.mjs`
states as differences:
- `rp7-tracked/source/word/document.xml` is the main part of `rp7-tracked.docx` (SHA-1 `fbf958e5bc20499bd2a6a307ce82e7801c1a4ec7`).
- `rp7-tracked/word365/word/document.xml` is the main part of Word's save, `rp7-tracked.word.docx` (SHA-1
  `d00500b9db1840224a141925e6d4ef582c335825`).

The parts were extracted from the archives with nothing changed. Their SHA-256: source `3fa42d5b…`, Word's save `ad0e493a…`.

Each paragraph after the title is a case:

| Case | Where | Given twice, plainly or in a branch |
|---|---|---|
| T1 | a run's tracked original, `w:rPrChange/w:rPr` | `w:rFonts` (Courier New, then MS Mincho for East Asian) and `w:color` (red, then green), plainly |
| T2 | the same | `w:rFonts` twice, in an `mc:Choice` |
| T3 | a paragraph mark's tracked original | as T1 |
| T4 | the same | as T1, in an `mc:Choice`, with a blue `mc:Fallback` |
| T5 | a tracked original's paragraph properties, `w:pPrChange/w:pPr` | `w:spacing` and `w:ind`, plainly |
| T6 | a paragraph mark's own `w:rPr` | as T1 |

Word's save writes one `w:rFonts` holding all three faces, and the later `w:color`, in each. One `w:spacing` and one `w:ind` hold
both copies' attributes in T5. The PDF in core-ts draws the merged faces.

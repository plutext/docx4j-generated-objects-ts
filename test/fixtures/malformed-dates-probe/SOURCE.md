# Malformed dates, as Word 365 reads them (CR-028)

This package's own Word rounds `objects-ts-malformed-dates` and `objects-ts-malformed-dates-2`, run through the Word bridge (`958f35f`) in
Word 365 16.0.20326.20440 on Windows on 30 December 2026. The probes were built from scratch, by script; none is a corpus document.
Each has one malformed date, beside good ones, and was run twice; the two runs agree, and the first is here. All 35 opened silently.
`test/word365-dates.mjs` reads the parts.

`<probe>/source/word/<part>.xml` is a part of the probe, and `<probe>/word365/word/<part>.xml` the same part of Word's save of it. The part
is `document.xml`, or `comments.xml` where the date is a comment's.

| Probes | Where the date is |
|---|---|
| `md-00` | the control: every date good |
| `md-01` to `md-21` | `w:ins/@w:date`, 21 forms |
| `md-43` to `md-45` | `w:comment/@w:date`: a date alone, LibreOffice's zeros, empty |
| `md-46` to `md-48` | `w:rPrChange/@w:date`, the same three |
| `md-49` to `md-51` | `w:ins/@w16du:dateUtc`, the same three, beside a good `w:date` |
| `md-52` to `md-54` | `w:moveFromRangeStart/@w:date`, the same three |
| `md2-05` | a `w:ins` with no `w:date` |

- **Not here:** the other probes of both rounds, whose date is a date control's `w:fullDate`. Word's save takes that from the control's
  text, so those saves don't show what Word read (CR-028 section 2.3).
- **`w:fullDate` in these parts:** each probe's good control lost it in Word's save, since its text (`GOODDATE`) is no date.

The parts are the archives' bytes, unedited. `manifest.json` gives, for each probe: the attribute and its value, each part's SHA-256, which
the test checks, its package's SHA-256, and what the job's `result.json` recorded (Word's build, the bridge, `opened`, the dialogs counted,
and `complete`). Before extraction each probe was checked against its build's manifest, and each save against its `result.json`.

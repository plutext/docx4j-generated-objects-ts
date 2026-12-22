# Word's reading of universal measures, percentage widths, cell margins and nested math revisions (CR-025)

The Word rounds behind docx4j 17.3.8's `LenientInteger` and `CellMargins` (docx4j CR-089 section 8 U8) and behind docx4j's nested
math revisions (`28b5a4e91`, `c8c09a13d`). Each was run through the Word bridge (`958f35f`) in Word 365 on Windows.
`test/word365-measures.mjs` reads them (CR-025 D6 (a)).

They were copied on 23 December 2026 with their owners' leave: docx4j-76 for the cr089 and mathrev rounds, and docx4j-python for
the cr043 rounds.

## What is here

For each job, `<round>/<job>/source/word/document.xml` is the main part of the job's input, and
`<round>/<job>/word365/word/document.xml` is the main part of Word's save of it. Nothing else was taken from the inputs or the saves:
- the mathrev inputs' `settings.xml` and `styles.xml`;
- the packages' content types and relationships, `docProps` (the bridge's neutral author), the PDFs and the logs.

The parts are the archives' bytes, unedited. `manifest.json` gives, for each job:
- its input's file name and SHA-256, as the set's `.sha256` pins it;
- the file name and SHA-256 of Word's save;
- the SHA-256 of both parts, which the test checks;
- what the job's `result.json` recorded: Word's build, the bridge, `opened`, the dialogs counted, and `complete`.

Each input was checked against its set's pin before extraction. For the share's rounds, the copy of the input in the job's result
folder was checked too.

## The rounds

| Round | Owner, builder | Word | Jobs | Source |
|---|---|---|---|---|
| cr089-j1 | docx4j (docx4j-76) | 16.0.20326.20318, 29 Nov 2026 | 13: `j00` (a twips baseline) to `j12`, one run each | the share's `bridge/staging/cr089-j1/`; saves `bridge/portfolio/<job>/<stem>.word.docx` |
| cr089-w1 | docx4j (docx4j-76) | the same | 32: `w01` to `w16`, each run twice (`-a`, `-b`) | `staging/cr089-w1/`, as above |
| cr089-w2 | docx4j (docx4j-76) | the same | 22: `c00` (the round's own control) to `c10`, each run twice | `staging/cr089-w2/`, as above |
| cr043-c | docx4j-python, `out/cr043-c/build.py` | the same | 17: `p01` to `p09`, `p09` once | `staging/cr043-c/`; saves `portfolio/cr043-<stem>-<run>/` |
| cr043-c2 | docx4j-python, the same bytes | the same | 11: `p09-b`, `p10` to `p14`, each twice but `p09` | `staging/cr043-c2/`; saves `portfolio/cr043-c2-<stem>-<run>/` |
| cr043-d1 | docx4j-python, `out/cr043-c/build_d1.py` | the same | 28: `d01` to `d14`, each twice | `staging/cr043-d1/`, as above |
| mathrev-w1 | docx4j (docx4j-76), `mathrev-w1-src/build.py` | 16.0.20326.20440, 20 Dec 2026 | 3: `forms`, `wrappers`, `moves` | docx4j-76's archive, `mathrev-w1-results/`; Word's save `<job>/golden/resaved__<stem>.docx` |
| mathrev-w2 | docx4j (docx4j-76), `mathrev-w2-src/build.py` | 16.0.20326.20440, 22 Dec 2026 | 2: `nested` (ECMA-376's nested form), `outer` | `mathrev-w2-results/`, as above |

What is not here, and why:
- **Each set's `-control` jobs.** The shared control document is not a probe.
- **cr043-c's `s00` to `s12`.** They are docx4j-python's saves of cr089-j1's inputs, a check of its own save path, and not its
  probes.
- **cr043-c's last 11 jobs.** cr043-c stopped at 44 of its 56 jobs when its runner ran out of memory, and cr043-c2 ran the rest from
  the same bytes. Each job is in exactly one round.
- **A save of `p11` (`w:pgMar` `10MM`) or `p12` (`w:ind` `w:left="1e1mm"`).** Word refused to open either, in both runs ("Word
  experienced an error trying to open the file"; `result.json` records `opened` `refused` and `complete` `false`). That refusal is
  the measurement.
- **What `opened` records for the mathrev rounds.** They ran through `golden.ps1` (ShowMarkup inline), not the save verb, and
  `golden.ps1` doesn't record it, so `opened` is `null`. No job raised a dialog.

Every job that has a save opened silently. In cr089-w1, cr089-w2, cr043-c and cr043-d1, the two runs of a probe agreed.

## What Word's saves show

- **Every value read by rule:** a universal measure or a percentage, Word's save writes it as an integer. A width's type becomes
  `dxa` or `pct`.
- **The stated differences:**
  - `w13`, a `w:tblInd` of `10%`. Word ignores a percentage indent and writes its own.
  - `w15`, a cell margin's start of `5.40pt`, 108 twips. That is Word's default, so Word leaves it out and writes `w:tblInd` 108.
- **p14,** `w:sz` of `-12pt`. Word's save writes 65512, -24 in 16 unsigned bits. This package holds -24 and reports it through
  `onOutOfRange`.
- **cr089-w2:** Word's save writes a margin's `w:start` as `w:left` and its `w:end` as `w:right`, whichever comes first, in
  `w:tblCellMar` and `w:tcMar`.
- **The mathrev rounds:** Word writes a deletion in inserted math as a `w:del` in the `w:ins`. In a math run that is
  `m:r/w:ins/w:del`. In an equation structure it is in the `m:ctrlPr`'s `w:ins`. Word's saves of `wrappers` and `outer` write that
  form for markup the inputs gave otherwise.

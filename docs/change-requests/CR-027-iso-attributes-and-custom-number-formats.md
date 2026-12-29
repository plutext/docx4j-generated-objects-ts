# CR-027: ISO's password attributes, `w:cnfStyle`'s twelve and a level's custom number format, kept

**Status:** Released in 0.11.0 (2026-12-29, tag `8eca6f0`), after core-ts's go (section 6) and docx4j's push of `6ccfaaa53`.
Implemented the same day as `cc81375` and `9b7e4fe`, D1 to D4 as recommended (Jason: "CR-027 decisions as recommended; build it").
Proposed the same day.
**Requested by:** docx4j's hand-off through docx4j-portfolio, 2026-12-29. It answers CR-019 D4 (its section 7).
**Depends on:** docx4j CR-088 parts 1 to 3 (`6ba991b67`, `56c8370a4`, `6ccfaaa53` on `VERSION_17_3_10`, pushed 2026-12-29). Nothing from the runtime or the compiler.
**Consumers:** core-ts, which checks the commit before a release and ports the numbering after it; docx4j-ts-editor through core-ts.

## 1. Summary

Up to 0.10.0 a save lost three things ISO/IEC 29500 has and docx4j's `wml.xsd` lacked. docx4j has added them, and `modules/` is
regenerated from it. One line in `src/wml-globals.mts` goes with it, or a list level's `w:numFmt` would stay a DOM node where docx4j
types it.

| Lost by a read and a save in 0.10.0 | What was left | Documents, of 3,242,806 |
|---|---|---|
| `w:algorithmName`, `w:hashValue`, `w:saltValue`, `w:spinCount` on `w:documentProtection` and `w:writeProtection` | the restriction, without its password | 132 |
| `w:cnfStyle`'s twelve attributes | `w:val`, or an empty element in the 178 documents that have elements without it | 41,958 |
| a level's custom format in Word's form, an `mc:AlternateContent` in the `w:lvl` | no `w:numFmt`, so `001` numbers as decimal | 1,130 |
| the same format bare, `bahtText` or `dollarText` | `<w:numFmt/>`, which is invalid | 1 with a bare `w:format`; none with `bahtText` or `dollarText` |

## 2. The change

- **`modules/`** regenerated from docx4j `6ccfaaa53` with compiler `a314237`. Six files change: `org_docx4j_wml`'s `.js`, `.mjs`,
  `.d.ts`, `.el.d.mts` and `.factory.d.mts`, and `org_docx4j_mce.d.ts` (`AlternateContent`'s `PARENT` gains `Lvl`).
  - `CTDocProtect` and `CTWriteProtection` gain `algorithmName`, `hashValue`, `saltValue` and `spinCount`.
  - `CTCnf` gains the twelve, typed `STOnOff` so the source's spelling is kept, and its `val` becomes optional.
  - `Lvl` gains `alternateContent`, `NumFmt` gains `format`, and `NumberFormat` gains `bahtText`, `dollarText` and `custom`.
- **`src/wml-globals.mts`** gains `numFmt: 'NumFmt'` in list B. docx4j roots the class by annox, which the compiler doesn't see (as
  CR-009 found for the other 61). `numFmt` is the only root docx4j has added since `c8c09a13d`.

**What a caller sees for a level in Word's form:** `lvl.numFmt` is undefined and `lvl.alternateContent` is typed, each branch holding a
`NumFmt`. `mcBranchOf(lvl.alternateContent)` gives the `w14` Choice, which is the one Word reads. This is docx4j's shape too
(`Lvl.getNumFmt()` is null there). docx4j's reader for it, `ListLevel.numFmt`, is in docx4j-core, so its counterpart is core-ts's.

**A `w:val` no edition has** still reads as nothing, is reported to `onWordReading`, and is saved as `<w:numFmt/>`, as in 0.10.0. The
same now holds inside a branch, whose `w:numFmt` is typed.

## 3. Measured

- **The tooling:** `c8c09a13d` regenerates 0.10.0's `modules/` with no difference, so the six files are CR-088's alone. The real
  regeneration is byte-identical to the dry run.
- **Word's files:** docx4j's rounds cr088-w1 to w5, each probe beside Word's save of it (Word 16.0.20326.20440), 271 transitional
  parts read and saved through the facade and compared canonically. 0.10.0 changes 46; now none changes, and nothing is dropped or
  reported. All 498 branches of the 249 levels in Word's form are typed; without the globals line, all 498 are DOM.
- **Everything else:** all 341 fidelity hashes are the same. No fidelity part has any of these forms, so that shows only that
  nothing else moves.
- **Malformed values:** a bad `w:hashValue` doesn't fail the part. It is read as the older `w:hash` already is, by dropping what
  isn't base64, so it is written changed. `w:spinCount` takes CR-015's integer rule, which Word wasn't measured for here.

## 4. Tests and docs

- **`test/smoke.mjs`:** a CR-027 block for each form in section 1, both ways, with each branch's type and `PARENT`. Two counts moved:
  integer attributes 178 to 180 (the two `w:spinCount`), and the global elements 70 to 71.
- **`test/word365-iso.mjs`** (D3) reads 15 parts of docx4j's rounds (`test/fixtures/cr088-probe/`, 165 KB, copied with docx4j's leave):
  Word's 13 saves of docx4j's own probes that 0.10.0 changes (its saves of docx4j's output repeat them), and two probes' settings
  with ISO passwords, since Word's save of those has no password (docx4j's phase 0 leaves that unexplained). Each saves canonically
  equal, and the model holds what the DOM says: 2 passwords, 176 `w:cnfStyle` and 77 levels in 8 formats.
- **Each half is needed:** both tests fail on 0.10.0's modules, and both fail without the globals line.
- **Docs:** `CLAUDE.md`, `README.md` (61 roots to 62, and what a save now keeps), and the header of `wml-globals.mts`.
- **CR-019 section 7** gave the `w:numFmt` counts as documents. They are levels, and it says so now.

## 5. Decisions

Decided 2026-12-29, all as recommended (Jason: "CR-027 decisions as recommended; build it").

| | Question | Decided |
|---|---|---|
| D1 | Regenerate from docx4j `6ccfaaa53` now? | Yes. The commit may be made before docx4j pushes, as CR-019's was, but the release follows docx4j's push, so the commit it cites can be found: pushed the same day, with no later change to `xsd/`. `wml.xsd` was unchanged since when checked just before the regeneration, and docx4j's `japaneseCounting` follow-up doesn't touch it. |
| D2 | Declare `numFmt` globally? | Yes. It is a docx4j root, and core-ts's numbering would otherwise read DOM. |
| D3 | Keep Word's files as a test? | Yes, the 15 parts, with docx4j's leave to copy them, as for CR-025. |
| D4 | The version? | 0.11.0. Saved output changes, `CTCnf.val` becomes optional and `NumberFormat` widens. A `^0.10.0` range then doesn't take it before core-ts has ported the numbering. |

## 6. Consumers

- **core-ts:** its go, 2026-12-29, on this build before it was committed (`dist/` and `modules/`):
  - its typecheck is clean, and 2,414 of its 2,418 tests pass. The other four assert the losses this ends, and it changes them in
    its raise.
  - 38,562 parts in 3,336 files, saved under 0.10.0 and this: 31 differ, 28 by `w:cnfStyle`'s twelve and 3 by the custom number
    format, each now as the source has it.
  - an edited save keeps the passwords of p01 and p02, and Word's number format with both branches.
  - not checked: Strict files, and whether Word opens these saves. The published tarball has the `dist/` and `modules/` it checked.
  - its labels for these formats stay decimal until it ports docx4j's formatters (docx4j CR-088 D7), after the release.
- **A caller reading `lvl.numFmt`** finds nothing on a level in Word's form, as in 0.10.0, but can now look in `alternateContent`.
- **A caller reading `cnfStyle.val`** gets `string | undefined`.

## 7. Not in this CR

- `w:tc`'s `w:id`, which no counted document has (docx4j CR-088 D9).
- Leaving out a `w:numFmt` with no `w:val` on a save. 0.10.0 writes it too, and what Word does with one wasn't looked up.
- Numbering the custom formats, which is core-ts's.
- **What else ISO has that a save drops.** ISO's transitional `wml.xsd` was walked against the regenerated model, type by type, from the
  part roots (2026-12-29), and each candidate tried through the facade. 0.10.0 loses the same list, and each needs docx4j's schema
  first. The portfolio counted them the same day over its 3,242,806 kept documents (`owed/2026-12-29-objects-cr027/`), a producer being
  what `app.xml` says:

  | Form | What a save leaves | Documents | Producers |
  |---|---|---|---|
  | an `m:r` in a `w:sdt` or `w:hyperlink` inside an equation | the control or link, empty: its math is lost | 14 (9 and 5) | Word, 12.0 to 16.0 |
  | `w:tblBorders`' `w:start` or `w:end` | no border there | 35 | mostly LibreOffice, Apache POI; 2 say Word |
  | a tab stop's `w:val` of `start` or `end` | a `w:tab` with no `w:val`, invalid | 2 | 1 says Word |
  | `w:charset/@w:characterSet` | the element without it | 596 | LibreOffice, in those looked at |
  | `w:conformance="transitional"` | `w:document` without it | 59 | mostly R7-Office and WPS |
  | art borders `triangle1`, `triangle2`, `triangleCircle1`, `triangleCircle2`, `shapes2` | the border with no `w:val` | 2, 4, 9, 6, 1 | |
  | `w:sdtPr/w:label` | nothing | 2 | |

  - **The equation is the one that matters:** Word writes it, and content goes. Word's own shapes were tried here: an equation
    placeholder control, and a link between two runs. The read reports it to `onUnexpectedElement`. ISO's content there is `w:r`, so
    the `m:r` is Word's form, not the schema's. At Jason's word docx4j
    has drafted its CR-105 for it, for his review; the rest stays as it is.
  - **None at all:** a `w:smartTag`, `w:fldSimple` or `w:customXml` in an equation, `w:tabIndex`, `w:label` in `w:ffData`,
    `w:tcPr/w:headers`, `w:contentPart`, custom page-border art, the four calendar types, the crypt attributes' `custom`, and the
    `webSettings.xml` forms (`w:optimizeForBrowser/@w:target`, a frame's `w:title` and `w:longDesc`).
  - `w:tcBorders`, `w:tblCellMar`, `w:jc`, `w:lvlJc` and `w:ind` keep their `start` and `end`.

# CR-025: Universal measures, percentage widths and a cell's start and end margins, read as Word reads them

**Status:** Released in 0.10.0 (2026-12-23, tag `7669df4`; Jason: "release 0.10.0"), after core-ts's go on `2deff20` (section 7).
Implemented 2026-12-23 (Jason: "build CR-025") and committed as `da09f52` and `2deff20`, D1 to D6: D6 (b), the rounds' cases in the
smoke, and D6 (a), the rounds' files beside Word's saves as fixtures, copied the same day under docx4j-76's and docx4j-python's leave.
Decided 2026-12-23 (Jason: "decisions as recommended"), D1 to D4 and D6 as recommended; D5 decided 2026-12-22 (Jason: "yes,
regenerate CR-025 from c8c09a13d"): the regeneration is from docx4j `c8c09a13d`, which adds a math run's and an equation structure's
nested `w:del`. Proposed 2026-11-29, revised 2026-12-21 and 2026-12-22, and amended 2026-12-23 after a review of the recommendations.
**Requested by:** Jason, 2026-11-29, through docx4j-core-ts. core-ts asked "Should I ask the objects session to propose (1) ...?",
Jason answered "do it", and core-ts relayed it the same day. The portfolio had routed docx4j CR-089 phase 5's two items here earlier that
day, at docx4j-76's request.
**Depends on:**
- docx4j CR-089, all on `VERSION_17_3_8`, pushed by 2026-11-29:
  - phase 4 J (`8005a5dda`);
  - phase 5 (`5a2d20619`);
  - `3bd768f02`, which types `ST_MeasurementOrPercent` as an `xsd:integer` restriction, so that a port's generator types
    `CT_TblWidth/@w:w` as a number. It was done on this package's report (section 2.3; Jason: "yes").
- docx4j `c8c09a13d` (`VERSION_17_3_10`, pushed 2026-12-22), the regeneration's input (D5). It descends from `3bd768f02`, and its
  `xsd/` adds two changes:
  - `28b5a4e91` (pushed 2026-12-21): `shared-math-2ed.xsd`'s `EG_MathRunTrackChangeContent` takes `w:ins` and `w:del`, so a math
    run's `w:ins` can hold a `w:del` (round mathrev-w1, section 3.4);
  - `c8c09a13d`: `wml.xsd`'s `CT_RPrChange` takes an optional `w:del` of its own type after its `w:rPr`, so a structure's `m:ctrlPr`
    `w:ins` can hold a `w:del` (round mathrev-w2, section 3.5).
- The regeneration also takes docx4j CR-091 phase 1 (`350e25971`), since every commit with `CT_TcMar`'s new elements comes after it.
- No runtime or compiler change.

**Counterparts:**
- **docx4j** reads these forms in `LenientInteger` (`parseMeasure`, `universal`, `parseWidth`, `percentage`, `typeWidth`) from 17.3.8,
  and settles a width's type in `TblWidth.afterUnmarshal`. Its `LenientIntegerTest` and `CellMarginsTest` hold the rounds' values.
- **docx4j-python** reads the same (docx4j `1ca584053`, CR-089 section 8 U8).
- **core-ts** is the consumer. Its CR-035, a proposal, raises to this release and takes docx4j's `StyleUtil` merges (start over left,
  end over right; a negative `w:sz` merged as absent).

## 1. Summary

Word reads a measure with a unit (`10mm`, `0.5in`, `36pt`) in the twips and half-point attributes, and a unit or a percentage
(`5cm`, `50%`) in a table width. 0.9.1 drops every one of them and reports `'value.refused'`. Its comment says Word refuses
letters, which holds for `abc`, the one form CR-015 measured, and not for these.

A save then writes the element without the attribute. Where the attribute is required, the result is invalid: `<w:sz/>`, `<w:pgSz/>`,
`<w:ind/>`. And `w:tcMar` has no `w:start` or `w:end` in the model, so a cell's leading and trailing margins are dropped on read.
core-ts refuses an edited save of such a document (`SaveLossException`).

Decided (section 5):
- **Universal measures:** the facade's `wordInvalidValue` reads a unit form in each of the 47 attributes docx4j's schema types as a
  twips measure, a half-point measure or a table width (D1). It reads them by docx4j's rules, which Word 16.0.20326.20318 measured
  (section 3).
- **Table widths:** a width read from a unit becomes `dxa`, and one read from a percentage becomes `pct`, whatever `w:type` said. This
  is settled once the element is read (D2).
- **The record:** `onWordReading` gets two kinds, `'value.universal'` and `'value.percentage'` (D3). `onOutOfRange` reports a value so
  read as it reports the same integer written plainly (D4).
- **The regeneration:** `modules/` is regenerated from docx4j `c8c09a13d` (D5, decided):
  - `CT_TcMar` gains `start` and `end`;
  - run properties gain CR-091's `mc:AlternateContent`;
  - a math run's `w:ins` holds a `w:del`, Word's form for inserted math another author deleted. 0.9.1 refuses the part at the
    default options, and drops the deleted text when told to skip;
  - an equation structure's `w:ins`, in its `m:ctrlPr`, holds a `w:del`, Word's form for a structure one author inserted and another
    deleted. 0.9.1 drops that `w:del` without a word at the default options, so the structure reads as inserted.

## 2. What is there

### 2.1 The reading

Every facade read that doesn't pass its own `onInvalidValue` passes `strictIntegers` (CR-015 phase 2). So any text other than an
optional sign and digits reaches `wordInvalidValue`. A unit or a percentage form isn't a number, so it reaches the `onInvalidValue` in
use either way. `wordInvalidValue` reads a Word-mapping integer through `wordInteger`:
- `WORD_NUMBER`, a sign, digits and a fraction, is truncated;
- `NO_DIGITS` is 0;
- anything else is `undefined`, so the attribute is dropped and recorded as `'value.refused'`.

`src/index.mts`'s comment on `WORD_NUMBER` says Word refuses "letters". Measured on 0.9.1, Node 22, at the default options, every
form below is dropped and recorded as `'value.refused'`:
- `w:spacing` `before="10mm"`, `after="0.5in"` and `line="36pt"`;
- `w:ind` `left="1in"` and `hanging="-12pt"`;
- `w:sz` `"36pt"` and `w:position` `"-3pt"`;
- `w:tblW` `"50%"`, `w:tblInd` `"1cm"`, `w:tcW` and `w:gridCol` `"2in"`;
- `w:pgSz` `"210mm"` by `"297mm"`.

The save writes `<w:spacing/>`, `<w:ind/>`, `<w:sz/>`, `<w:position/>`, `<w:gridCol/>` and `<w:pgSz/>`.

### 2.2 `w:tcMar`

`CT_TcMar` (`modules/org_docx4j_wml.mjs`, `TcMar`) has `top`, `left`, `bottom` and `right`, as docx4j's schema had until 17.3.8.
`CT_TblCellMar` already has `start` and `end`. A cell's `w:start` and `w:end` are unexpected elements: the read drops them, and the
save writes an empty `<w:tcMar/>`.

### 2.3 The type a regeneration would give

At `5a2d20619`, docx4j's new `ST_MeasurementOrPercent` restricted `xsd:string`. docx4j binds it to `BigInteger` through a `javaType`
in its `bindings.xjb`, and the compiler has no counterpart. So a regeneration from there would have typed `TblWidth.w` as `string`.
That would break core-ts, the editor and this package's builders. This package reported it, and docx4j `3bd768f02` restricts
`xsd:integer` instead. A regeneration from there keeps `TblWidth.w` a number (section 4.5).

### 2.4 A math run's nested `w:del`

`CTMathRunTrackChange` (`w:ins` and `w:del` in an `m:r`) has no `w:ins` or `w:del` in its content list. Given Word's form,
`<m:r><w:ins><w:del><m:t>y</m:t></w:del></w:ins></m:r>`, 0.9.1 reads the inner `w:del` by its global declaration as a `RunDel`, whose
content has no `m:t`. Measured on 0.9.1, Node 22:
- **At the default options,** the read throws: `m:t` "could not be unmarshalled as is not known in this context". The whole part is
  refused.
- **With an `onUnexpectedElement` that skips** (jsonix-CR-015, as core-ts reads), the `m:t` is dropped, and the save writes
  `<w:ins><w:del/></w:ins>`.

docx4j dropped the whole `w:del` before `28b5a4e91`.

### 2.5 A structure's nested `w:del`

docx4j types an equation structure's `m:ctrlPr` `w:ins` and `w:del` as `CT_RPrChange`, which before `c8c09a13d` held only a `w:rPr`.
In Word's form for a structure one author inserted and another deleted, `<m:ctrlPr><w:ins …><w:del …><w:rPr>…</w:rPr></w:del></w:ins>
</m:ctrlPr>`, the `w:del` stands in place of the `w:ins`'s `w:rPr`. Measured on 0.9.1, Node 22, on the two forms of docx4j's
`MathStructureNestedRevisionTest` (S1, a fraction and its runs; S2, the fraction alone, both Word's re-saves):
- **At the default options,** S2 reads without a report, and the `w:del` is gone: the save writes `<w:ins …/>` alone, so the structure
  reads and saves as inserted. S1 throws, for its runs (section 2.4).
- **With an `onUnexpectedElement` that skips,** the `w:del` is reported and dropped, with the same save.

A `28b5a4e91` build does the same for both, S1 included. docx4j lost the `w:del` the same way before `c8c09a13d`.

## 3. Word's reading

Each rule was measured in Word 16.0.20326.20318 on 29 November 2026, in five rounds:
- cr089-j1: 13 cases, recorded in docx4j `8005a5dda`'s message;
- cr043-c: 14 probes;
- cr043-d1: 14 probes;
- cr089-w1: 16 probes;
- cr089-w2: 11 cases.

The portfolio's readings of each round are in its session's scratchpad, `cr043-c/word.md` to `cr089-w2/word.md`. Every probe in those
four rounds was run twice, and the two runs agreed.

### 3.1 A universal measure in a twips or half-point attribute

- **The form:** `([+-]?)([0-9]+(\.[0-9]*)?|\.[0-9]+)(mm|cm|in|pt|pc|pi)`, matched whole. `.5in`, `10.mm` and `+1cm` are read.
  Word refuses the whole document for `10MM` and `1e1mm`, so those stay `'value.refused'`. docx4j tries the form only on a text
  ending in a letter (`LenientInteger.parseMeasure`). `10px` and `10 mm` don't match, and are refused as any other letters are
  (`LenientIntegerTest`).
- **Twips per unit:** mm 56.7, not 1440/25.4. cm 567, in 1,440, pt 20, pc and pi 240. The product is truncated, so `148mm` is 8391
  and `210mm` 11907. A half-point value is a tenth of the twips, truncated: `24pt` is 48 and `11.3pt` is 22.
- **The minus sign:**
  - **Twips, signed or unsigned:** dropped. `-0.5cm` on `w:ind` `left`, `right`, `firstLine` or `hanging` is +283, laid out as
    positive. This is Word defect WD-005, and docx4j follows Word (Jason: "follow Word's dropped sign"). A negative integer keeps its
    sign as before: only the unit form loses it.
  - **Half-points, signed or unsigned:** kept. `w:position "-3pt"` is -6, and the text is lowered. `w:sz "-12pt"` is -24, which Word
    holds in 16 unsigned bits as 65512 and draws at its largest size (WD-006).

### 3.2 `CT_TblWidth/@w:w`

This covers `w:tblW`, `w:tcW`, `w:tblInd`, `w:tblCellSpacing`, `w:wBefore`, `w:wAfter`, and the cell margins of `w:tblCellMar` and
`w:tcMar`.
- **A unit** is read as twips at the same rates, keeping its sign. `tblInd "-1cm"` is -567, and the table moves 1 cm into the margin.
  `tblW "-5cm"` is -2835. Its type becomes `dxa` whatever `w:type` says: `pct`, `auto`, `nil` or absent (d10 to d12, w12).
- **A percentage, `N%`:**
  - The number before the sign is read as Word reads an integer attribute: a sign, digits, a dot and digits, with either digit group
    empty.
  - Its fraction is discarded, so it counts whole percents, truncated toward zero, which are multiplied by 50. So `50%` is 2500,
    `33.3%` and `33.339%` are 1650, `100.0%` is 5000, `+50%` is 2500, `.5%` is 0, `5.%` is 250 and `-50%` is -2500.
  - docx4j tries a percentage only on a text ending in `%` (`LenientInteger.parseWidth`). `50 %`, `50%%`, `5e1%` and `5,5%` don't
    match, and are dropped with the type kept (`LenientIntegerTest`; unmeasured in Word).
  - Its type becomes `pct` whatever `w:type` says: `dxa`, `auto`, `nil` or absent (w01 to w04).
  - No form was refused.
- **Word's save** writes the integer and the new type.
- **For the layout, not the reading:** Word ignores a percentage on `w:tblInd` (w13), and lays out a negative or zero width as automatic.

### 3.3 `w:start` and `w:end` in a cell's margins

In `w:tblCellMar` and in `w:tcMar`, Word takes `w:start` over `w:left` and `w:end` over `w:right`, in either order, and saves the
winner as `w:left` or `w:right` (cr089-w2, c01 to c10). That is a merge, which belongs to core-ts. Here the model needs only to hold
both.

### 3.4 A deletion in an inserted math run

Round mathrev-w1 (Word 16.0.20326.20440, 20 December 2026, docx4j's purpose-built probes): when one author deletes math another
inserted, Word saves `<m:r><w:ins …><w:del …>…<m:t>y</m:t></w:del></w:ins></m:r>`, and draws the run struck through, as deleted.
docx4j's `28b5a4e91` message has the round. Resolving the two changes is a reader's work, docx4j's `Resolver` and core-ts's. Here the
model needs only to hold the nesting.

### 3.5 A deletion in an inserted structure

Round mathrev-w2 (Word 16.0.20326.20440, 22 December 2026, docx4j's purpose-built probes): Word reads ECMA-376's form for a structure
one author inserted and another deleted (`CT_MathCtrlIns`, section 2.5) without a word, and keeps it on save. For an outer `w:ins`
around an equation whose structure is deleted, or a `w:del` around the structure, Word's save writes that form itself. It draws the
structure deleted, in the deleter's colour. docx4j's `c8c09a13d` message has the round. As in section 3.4, resolving the two changes is
a reader's work, and the model needs only to hold the nesting.

## 4. The change

`src/index.mts` and `src/helpers/wml.mts`, then a regeneration.

### 4.1 The attributes (D1)

`helpers/wml` exports `WORD_MEASURES`, by `TYPE_NAME` and property, keyed as `WORD_INTEGER_STORAGE` is. Each entry says which rule
applies: `'twips'`, `'halfPoints'` or `'width'`. It holds every attribute docx4j's `wml.xsd` types as `ST_TwipsMeasure` (30),
`ST_SignedTwipsMeasure` (14), `ST_SignedHpsMeasure` (1) or `ST_MeasurementOrPercent` (1), plus `CT_HpsMeasure/@w:val` (1). That is
47 attributes in 20 classes, the ones docx4j's `bindings.xjb` routes to `parseMeasure` and `parseWidth`:
- **`'twips'`:**
  - `CTTwipsMeasure.val` and `CTSignedTwipsMeasure.val`;
  - `CTFitText.val`, `CTHeight.val` and `CTTabStop.pos`;
  - `CTFramePr`: `w`, `h`, `x`, `y`, `hSpace` and `vSpace`;
  - `PPrBase.Spacing`: `before`, `after` and `line`;
  - `PPrBase.Ind`: `left`, `right`, `start`, `end`, `firstLine` and `hanging`;
  - `CTObject`: `dxaOrig` and `dyaOrig`;
  - `CTLineNumber.distance`, `CTColumn`'s `w` and `space`, and `CTColumns.space`;
  - `SectPr.PgSz`: `w` and `h`;
  - `SectPr.PgMar`'s seven;
  - `TblGridCol.w`;
  - `CTTblPPr`'s six;
  - `Lvl.Legacy`: `legacySpace` and `legacyIndent`.
- **`'halfPoints'`:** `HpsMeasure.val` (`w:sz`, `w:szCs` and `w:kern`) and `CTSignedHpsMeasure.val` (`w:position`).
- **`'width'`:** `TblWidth.w`.

These aren't `WORD_INTEGER_STORAGE`'s entries. That table holds what Word's storage was measured for: it has `CTPageNumber.start`,
`CTTextScale.val` and a border's `sz` and `space`, which take no unit, and it leaves out `Lvl.Legacy`. The generated mapping can't
give the set either, because it types every one of these `Integer` or `UnsignedLong`, as it does a count or an id.

The lookup walks a class's base types, as `rangedProperties` does for `WORD_INTEGER_STORAGE` (`src/index.mts`). None of the 20
classes has a subtype in the mapping today, so this costs nothing, and it still holds if a regeneration adds one.

### 4.2 The reading

`wordInvalidValue`, for an entry of `WORD_MEASURES`:
- **`'twips'`:** a universal measure (section 3.1) in twips, its sign dropped. Following Word here (WD-005), not the standard, is
  Jason's choice. docx4j records it in `LenientInteger.universal`'s comment and in its CR-089 section 8 U8. `WORD_MEASURES`'s comment
  will say so too, so that nobody "fixes" it to the standard.
- **`'halfPoints'`:** the same, a tenth, its sign kept.
- **`'width'`:** a universal measure in twips, its sign kept, or a percentage in fiftieths of whole percents (section 3.2).
- **Which form is tried:** as in docx4j, a universal measure only on a text ending in a letter, and a width's percentage only on one
  ending in `%`.
- **Anything else:** `wordInteger`, as now. So `10MM`, `1e1mm`, `10px`, `10 mm`, `50 %` and `abc` are still dropped, and a plain
  decimal is still truncated.

**The arithmetic is exact.** docx4j multiplies `BigDecimal`s. In JavaScript, `0.7 * 1440` is `1007.9999999999999`, so truncating that
product reads `0.7in` as 1007, where docx4j reads 1008, the exact value. Among 0 to 300 units at up to three decimals, 2,608 twips and
half-point readings differ that way (`0.7in`, `1.4in`, `2.8in`, ...). No value the rounds measured is among them. So the reading works
on the digits, in `BigInt`, since a value's digits are unbounded:
- take the number without its dot;
- multiply by the unit's rate in tenths of a twip: mm 567, cm 5,670, in 14,400, pt 200, pc and pi 2,400;
- divide by 10 to the power of its decimal places, times 10 for twips or 100 for half-points, truncating toward zero.

So `0.7in` is 7 × 14,400 / 100 = 1008, `148mm` is 148 × 567 / 10 = 8391, and `11.3pt` in half-points is 113 × 200 / 1,000 = 22.

`BigInt` needs the `es2020.bigint` lib, which `tsconfig.json` and `tsconfig.build.json` gain. The target stays `es2019`, which has no
`BigInt` literals, so the code calls `BigInt()`. Nothing `BigInt` is in a public declaration, so a consumer's settings don't change.

For every other integer attribute, nothing changes.

`WORD_NUMBER`'s comment is corrected: Word refuses letters in an integer attribute that isn't a measure, and reads a unit form in one
that is.

### 4.3 A width's type (D2)

When `wordInvalidValue` reads a width from a unit or a percentage, it notes `'dxa'` or `'pct'` against the source element, in a module
`WeakMap`. The facade's composed unmarshal `onElement` runs once the element's value is complete, both attributes read. It sets the
`TblWidth`'s `type` from that note, before the caller's `onElement`. A width written plainly keeps its type as read.

`TblWidth.type` is declared a `string`, and the mapping lists four values. A `w:type` outside them is kept as read, with nothing
reported (measured on 0.9.1: `w:type="foo"` holds `"foo"`). Under a unit or a percentage width the note replaces whatever was read,
as Word does whatever `w:type` said.

### 4.4 The record and the range report (D3, D4)

- **The record:** `WordReading['kind']` gains `'value.universal'` and `'value.percentage'`, docx4j's `UNIVERSAL` and `PERCENTAGE`.
  `value` is the number held. A unit form Word refuses stays `'value.refused'`.
- **The range report:** `onOutOfRange` reports a value so read as it reports the same integer written plainly. `w:sz "-12pt"` holds
  -24 and is reported with `wordReads` 65512, `uint16`, as `w:sz "-24"` is today (measured on 0.9.1). `"1000in"` in a margin is
  1,440,000, out of every 16-bit width, and is reported. `tblInd "-1cm"`, -567, is not.

### 4.5 The regeneration (D5)

From docx4j `c8c09a13d` and compiler `a314237` (jar 3.0.0), as `generate.md` says. The repository's regeneration (2026-12-23) changed
exactly the eight files below and is identical to the 2026-12-22 dry run's.

Dry runs, each in a clone of `d05fd63`:
- **2026-11-29:** a generation from `f960df59e`, the last regeneration's input, reproduced `modules/` exactly.
- **2026-12-20:** generations from `3bd768f02` and `28b5a4e91`, side by side.
- **2026-12-22:** a generation from `c8c09a13d`, in a clone with CR-026's changes applied.

From `3bd768f02`, four files change, all by addition:
- `org_docx4j_wml.js`, `.mjs` and `.d.ts`, and `org_docx4j_mce.d.ts`.
- **`TcMar`** gains `start?: TblWidth` and `end?: TblWidth`, after `left` and `right`.
- **`RPr` and `ParaRPr`** gain `alternateContent?: AlternateContent`, after `rStyle` (CR-091). `CTParaRPrOriginal`'s and
  `CTRPrChange.RPr`'s `egrPrBase` admit it.
- **`AlternateContent.PARENT`** widens to match.
- **`TblWidth.w`** stays `Integer`.

`28b5a4e91` changes those four the same way, and the wml mapping, declarations, factory and element functions further (eight files):
- **`CTMathRunTrackChange`**'s content list takes `w:ins` and `w:del` of its own type, and it joins its own `PARENT` union,
  `CTTrackChange`'s and `CTMarkup`'s.
- **The factory** gains `createCTMathRunTrackChangeIns` and `createCTMathRunTrackChangeDel`.
- **`el.ins` and `el.del`** now name two types each, by scope. So, as the compiler does for every such name (its CR-010), they leave
  `TYPE_NAME` to the caller, and take and return `RunIns | CTMathRunTrackChange` (`RunDel | CTMathRunTrackChange`). Neither core-ts nor
  the editor calls them.

`c8c09a13d` changes the same eight files as `28b5a4e91`, and the wml mapping and its declarations further:
- **`CTRPrChange`** gains `del?: CTRPrChange`, after `rPr`, and joins its own `PARENT` union, `CTTrackChange`'s and `CTMarkup`'s.
- **No factory or element function** is added: the `w:del` is a local element of the type.
- **`CTRPrChange.rPr` stays required** in the declaration, since docx4j's schema keeps `minOccurs="1"`. But in Word's nested form the
  outer `w:ins` has no `w:rPr`: its `w:del` holds it. So there a value read has `rPr` `undefined`, though the type says otherwise.
  0.9.1 reads that `w:ins` the same way, and a save writes it without a `w:rPr` and without an error (section 8).

On the `c8c09a13d` build:
- typecheck and `npm test` pass, and the 341 fidelity parts' marshalled hashes are identical to 0.9.1's;
- a cell's `w:start` and `w:end` read and save whole;
- an emoji run's `<w:rPr><mc:AlternateContent>` around its `w:rFonts` reads and saves whole, where 0.9.1 drops it;
- Word's nested form in a math run (section 3.4) reads and saves whole at the default options, the inner `w:del` a
  `CTMathRunTrackChange` whose `PARENT` is the `w:ins`. 0.9.1 throws there (section 2.4);
- Word's nested form in a structure (section 3.5), S1 and S2, reads and saves whole at the default options, the inner `w:del` a
  `CTRPrChange` whose `PARENT` is the `w:ins`, and a save read again saves the same. 0.9.1 and a `28b5a4e91` build drop it (section
  2.5);
- a value from `el.ins`, now with no `TYPE_NAME`, marshals in a paragraph as 0.9.1's does.

None of the fidelity parts holds any of the four.

## 5. Decisions

| | Question | Options | Recommended, and decided |
|---|---|---|---|
| D1 | How the facade knows a measure attribute | (a) `WORD_MEASURES`, a table in `helpers/wml` from docx4j's `wml.xsd` (section 4.1), held by the smoke to the context and, with `../docx4j` checked out, to `wml.xsd`; (b) `WORD_INTEGER_STORAGE`'s entries, with a flag; (c) a compiler CR putting each attribute's simple type name in the mapping, so the facade keys by type as docx4j does | **Decided: (a)** (Jason, 2026-12-23: "decisions as recommended"). Looked up through a class's base types (section 4.1). (b) holds four attributes in three classes that take no unit, and lacks `Lvl.Legacy`'s two, and its subject is storage. (c) changes every generated module for one table's worth of information, and needs a runtime change too: the mapping's property carries only `typeInfo: 'Integer'`, and the runtime has no place for a simple type's name |
| D2 | Where a width's `dxa`/`pct` is set | (a) the facade's composed unmarshal `onElement`, from a note `wordInvalidValue` makes against the source element; (b) the same `onElement`, from the source's `w:w` text alone; (c) not set: the value read, the type left | **Decided: (a)** (Jason, 2026-12-23: "decisions as recommended"). The type follows the reading: a caller composing `wordInvalidValue` in its own `onInvalidValue` gets it, and one replacing it doesn't. (b) would retype a width a caller read its own way, and (c) holds 2835 under `pct` |
| D3 | The record's kinds | (a) `'value.universal'` and `'value.percentage'`; (b) `'value.truncated'` for both, as an integer read by rule; (c) one kind with a `unit` field | **Decided: (a)** (Jason, 2026-12-23: "decisions as recommended"). docx4j's two counts, and CR-015's N5, which added kinds rather than reusing one. A width's new type follows from its kind and its holder. (b) would hide from `onWordReading` that a width's type was changed. The union grows, which breaks a consumer's closed copy of it: core-ts's (section 7), or an add-in's exhaustive `switch`. The release is a minor (0.10.0) under any option. Values are read where 0.9.1 dropped them, a width's `w:type` is rewritten, and the regeneration widens types and changes `el.ins` and `el.del` |
| D4 | `onOutOfRange` for a value so read | (a) as the same integer written plainly; (b) not reported: a unit form is Word's own | **Decided: (a)** (Jason, 2026-12-23: "decisions as recommended"). Word's storage is the same whatever form the value came in: `-12pt` is 65512 in Word, as `-24` is |
| D5 | The regeneration | (a) in this CR, from `c8c09a13d`, taking CR-091's `mc:AlternateContent` in run properties as typed content and a math run's and a structure's nested `w:del`; (b) the same, from `3bd768f02`, leaving the math changes to a later regeneration; (c) a CR of its own, before this one | **Decided: (a)** (Jason, 2026-12-22: "yes, regenerate CR-025 from c8c09a13d"). `c8c09a13d` descends from `3bd768f02`, and its `xsd/` adds only the two math changes, so one regeneration takes all four. Nothing in `src/` changes for the regeneration. CR-091's element and the nested deletions round-trip here, where 0.9.1 drops the first, refuses or drops a run's, and drops a structure's. Choosing the run properties' branch as it is read, as docx4j's `McRunProperties` does, is not in this CR (section 8) |
| D6 | The oracle the tests hold | (a) the rounds' probe parts beside Word's saves, as fixtures (`test/word365-measures.mjs`), as CR-015 and CR-016 hold theirs; (b) the rounds' cases as data, from the portfolio's tables and docx4j's `LenientIntegerTest`, in the smoke | **Decided: (a) and (b)** (Jason, 2026-12-23: "decisions as recommended"). (b) in the smoke, landing with the code, and (a) for every round, following when the owners' leave arrives, so that copying doesn't hold up the release. Every round's inputs and Word's saves can be had (the portfolio, 2026-12-22):<br>• the five units rounds on the share's `Office 2016/bridge/`: inputs under `staging/<set>/`, pinned by `<set>.sha256`; Word's saves and PDFs under `portfolio/<job>/`. cr043-c's last 11 jobs were rerun as cr043-c2;<br>• mathrev-w1 and mathrev-w2 in `~/claude-scratch-archive/docx4j/`.<br>Copying needs the owners' leave, as reparts-w1 did (CR-026): docx4j-76's for the cr089 and mathrev rounds, docx4j-python's for cr043 |

## 6. Tests and docs

- **The smoke, a CR-025 block:**
  - `WORD_MEASURES` held to the context: each entry an integer attribute of its class. With `../docx4j` checked out, it is held to
    `wml.xsd` too: every attribute of the five types, and no other.
  - Each round's cases read through the facade, as section 3 gives them. The refused forms are still dropped and recorded.
  - A width's type under each `w:type`, and a plain width's kept. The two kinds recorded.
  - `onOutOfRange` on read and on save for `-12pt` and `1000in`.
  - A save writing the integers.
  - A caller's own `onInvalidValue` taking precedence, with no type set.
  - `TcMar`'s `start` and `end`, an `mc:AlternateContent` in run properties, and a math run's `w:del` in its `w:ins` (Word's form,
    section 3.4), read and written whole. The nested `w:del` is typed `CTMathRunTrackChange`, with `PARENT` its `w:ins`.
  - A structure's `w:del` in its `m:ctrlPr` `w:ins` (S1 and S2 of docx4j's `MathStructureNestedRevisionTest`, section 3.5), read and
    written whole, and the same read again. The nested `w:del` is typed `CTRPrChange`, with `PARENT` its `w:ins`.
- **`test/word365-measures.mjs`** (D6 (a), 2026-12-23): the eight rounds' parts against Word's saves, `test/fixtures/cr025-probe/`.
  It covers 128 jobs, copied under docx4j-76's leave (cr089-j1, cr089-w1, cr089-w2, mathrev-w1, mathrev-w2) and docx4j-python's
  (cr043-c and cr043-c2's `p01` to `p14`, cr043-d1). It joins `package.json`'s `test` script, and CLAUDE.md's list and count of tests.
  - **Each value read by rule:** 136 in all, and 130 are the value Word's save writes at the same path, a width's type too, and this
    package's save writes the same.
  - **Stated, strict both ways:**
    - `w13`: a `w:tblInd` of `10%`, read as 500 `pct`, as docx4j reads it. Word ignores a percentage indent and writes its own.
    - `w15`: a cell margin's start of `5.40pt`, 108 twips. That is Word's default, which its save leaves out; its `w:tblInd` of 108
      shows the reading.
  - **`p14`:** `-12pt` in `w:sz`, held as -24. Word stores it as 65512, which `onOutOfRange` reports (D4).
  - **`p11` and `p12`,** which Word refused to open: each value is dropped and recorded as refused.
  - **cr089-w2's 20 cell margins:** saved as read, their sides compared by name. Word's save holds each start as `w:left` and each end
    as `w:right`.
  - **The math rounds:** the probes and Word's saves read with nothing unexpected and save canonically equal, and Word's 12 nested run
    and 9 nested structure revisions are typed.
  - **Mutants:** the five rule mutants below that Word measured are caught here too. Floating point isn't: no round's value differs in
    it (section 4.2).
- **Unchanged:** the full suite, and the 341 fidelity hashes, against 0.9.1's tarball. Both held on 2026-12-23.
- **Mutants** of `dist/index.mjs`, each caught by the smoke (2026-12-23):
  - the sign kept in twips, or dropped in half-points;
  - 1440/25.4 for mm;
  - a width's type left;
  - a percentage's fraction kept;
  - the product taken in floating point (`0.7in` must read 1008);
  - and four more: the note left unspent after its read, the lookup without its base types, a percentage read outside a width, and
    the record's kind left out.
- **Docs:**
  - `CLAUDE.md`: the smoke's block and a CR-025 paragraph. CR-015's paragraph says "any other form ... is dropped"; it gains "in an
    attribute that isn't a measure".
  - The CR index.
  - The regeneration commit cites the compiler and docx4j commits.

## 7. Consumers

- **core-ts:** its CR-035 raises to this release and takes `StyleUtil`'s merges: start over left and end over right in `w:tblCellMar`
  and `w:tcMar`, and a negative `w:sz`, `w:szCs` or `w:kern` merged as absent.
  - An edited save of a document with unit forms writes the values Word reads, where 0.9.1 left them out.
  - One with a cell's `w:start` is no longer refused.
  - Its `ValueKeptWarning.code` is a closed union of today's four kinds, filled from `reading.kind` (`src/parts/XmlPart.mts`). So
    the raise fails its typecheck until its CR-035 widens that union (D3).
  - **A math run's or a structure's nested `w:del`:** core-ts skips the run's `m:t` and the structure's `w:del` today, so it refuses
    an edited save and leaves the deletion out of its listing. Once the model keeps them, core-ts's listing, accept and reject, and
    readers meet a change inside a change, which they don't handle. So core-ts takes this release together with a port of docx4j
    `28b5a4e91`'s and `c8c09a13d`'s revision and text rules (their `MathNestedRevisionTest` and `MathStructureNestedRevisionTest`),
    not as a bare raise (core-ts, 2026-12-21 and 2026-12-22). Jason ordered the port on 2026-12-23 ("push then do the port"), and
    core-ts built it as its CR-041.
  - **Its go on `2deff20`** (2026-12-23), with that port: its typecheck clean, once its warning code is widened and `RPr`'s and
    `ParaRPr`'s `alternateContent` are excluded from its property catalogue; its full suite, 2,411 tests, passing; 9,200 parts in 555
    files saved with the same hashes under 0.9.1 and `2deff20`, and the same 19 files refused under both; the mathrev rounds' inputs
    and Word's saves loaded with nothing skipped. It raises to `^0.10.0` with its CR-041, at Jason's word.
- **docx4j-ts-editor:** takes it through core-ts. `TcMar`, `RPr`, `ParaRPr` and `CTRPrChange` gain optional properties, and no
  existing type narrows.
- **A caller of `el.ins` or `el.del`** (none in core-ts or the editor): the value is no longer given `TYPE_NAME` `RunIns` or `RunDel`,
  and the declared types widen (section 4.5). Marshalling one in a paragraph is unchanged, since the paragraph's list declares the type.
  A caller that needs the class sets `TYPE_NAME` or uses the factory's scoped functions.
- **An Office JS add-in** using the facade alone reads these documents' margins, sizes and widths, where it read none. An exhaustive
  `switch` over `WordReading['kind']` meets the two new kinds (D3).

## 8. Not in this CR

- **Choosing an `mc:AlternateContent` branch in run properties as it is read** (docx4j CR-091's `McRunProperties`). This CR keeps it
  typed and round-tripped. `readRunOptions` doesn't look inside it, so an emoji run's fonts in its Choice aren't read: the same as
  0.9.1, which lost them. That is a CR of its own, if Jason wants it.
- **`CTRPrChange.rPr` as optional.** The declaration keeps it required, as docx4j's schema does, though a structure's outer `w:ins`
  in Word's nested form has none (section 4.5), as it had none in 0.9.1. docx4j's Java returns `null` there. Making it optional would
  change the type every reader of a `w:rPrChange` meets, where Word always writes a `w:rPr`. That is docx4j's schema's call first.
- **Resolving a math run's or a structure's nested changes,** accepting or rejecting either. That is a reader's work (sections 3.4
  and 3.5).
- **The merges:** start over left and end over right, and a negative font size as inherited. These are core-ts's (its CR-035) and
  docx4j's `StyleUtil`, a layout's reading of the model.
- **A required attribute dropped on save:** a form Word refuses still leaves `<w:sz/>`, as CR-015 does today. Word refuses such a
  document whole, so no Word save holds one.
- **Unmeasured:**
  - a negative unit form in signed half-point attributes other than `w:position`;
  - a unit form in `w:wAfter` and `w:tblpPr`'s positions;
  - a percentage's no-digit forms (`%`, `-%`), which docx4j reads as 0, as an integer's;
  - a negative percentage under one percent (`-0.9%`), whose whole percents are 0, so docx4j reads it as 0;
  - `ST_TextScale`'s percentage form (`w:w="50%"` in run properties), which docx4j doesn't read either.
- **Writing a unit form.** The model holds integers, and a save writes them, as Word's does.

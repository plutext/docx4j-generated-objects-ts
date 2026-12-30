# CR-028: A malformed date, read as Word reads it

**Status:** Released in 0.11.1 (2026-12-31, tag `8222e17`), after core-ts's go (section 5). Implemented 2026-12-30 as `2b4544b`, D1 decided by
Jason the same day as (a) (section 4).
**Requested by:** docx4j-core-ts, 2026-12-30, on Jason's word there ("have the objects agent fix the tracked change dated without a time
issue"). Jason widened it the same day to every date that fails a part: "measure what Word does with a malformed date", then D1.
**Depends on:** nothing. No change to the runtime, the compiler or `modules/`.
**Counterparts:** docx4j's `TrackedChange.dateOf` and `BindingTraverserXSLT.parseStoredDate`, measured by its CR-067 section 12.2;
docx4j-python's CR-025 section 13.
**Consumers:** core-ts, whose date readers needed a fix of their own for a date with no zone (section 5); docx4j-ts-editor through it.

## 1. Summary

Up to 0.11.0, `<w:ins w:id="1" w:author="A" w:date="2024-02-03">` fails the whole part. The attribute is an `xsd:dateTime`, the runtime
refuses a date with no time, and `wordInvalidValue` rethrew what it refused. So does any other text `xsd:dateTime` doesn't allow. Word 365
refuses no document for a date, and the facade now fails no part for one: it holds what Word reads, and leaves the date out where Word
reads nothing.

Two such texts have real producers. LibreOffice 6.1 wrote `0-00-00T00:00:00Z` on a `w:ins` (one local document, whose main part couldn't be
read here), and docx4j's own `Differencer` writes `""` on its paragraph path (its TODO says so). A scan of 116,775 local packages, many of
them copies, with 2,553,452 date values, found no other but the probes' own.

## 2. What Word does

### 2.1 A date with no time

docx4j's date-forms probe (Jason, Word 365 build 20326.20232, Sydney, 28 October 2026), copied to `test/fixtures/cr067-dates/`:

| Source | A revision's `w:date` | Word's save |
|---|---|---|
| `2024-02-03` | midnight on the local clock | `2024-02-03T00:00:00Z` |
| `2025-06-07T08:09:10` | 8:09 AM as written | `2025-06-07T08:09:00Z` |
| `2025-01-02T03:04:05Z` | 3:04 AM, the `Z` ignored | `2025-01-02T03:04:00Z` |

Its date controls gave the same, but each control's text was the value itself, which section 2.3 shows is where Word's save takes it from.

### 2.2 A revision's or a comment's date

The round `objects-ts-malformed-dates` (30 December 2026, Word 16.0.20326.20440): 54 probes, each with one bad date, each run twice, the two
runs agreeing. **Word refused no file.** With the date on a revision, a comment or a move, every file opened silently, with its text. What
Word's save wrote for a `w:ins`:

| Source | Word's save | |
|---|---|---|
| `2024-02-03`, `2024-02-03Z`, `2024-02-03+05:00`, `20240203`, `2024-02-03 10:11:12` | `2024-02-03T00:00:00Z` | the day; the zone, or the time after a space, is lost |
| `2024-02`; `2024`; `2024-2-3T10:11:12Z` | `2024-02-01T00:00:00Z`; `2024-01-01T00:00:00Z`; the same | read as far as it goes: an unpadded month stops it at the year |
| `2024-02-03T10:11`, `2024-02-03T10:11Z` | `2024-02-03T10:11:00Z` | |
| `2024-02-03T10:11:12+0500` | `2024-02-03T05:11:00Z` | the offset applied |
| `2024-02-30T10:11:12Z`, `2024-13-01T10:11:12Z`, `2024-02-03T24:00:00Z`, `2024-02-03T25:00:00Z` | the same, to the minute | so a file Word saved can hold a date that isn't one |
| `""`, `0-00-00T00:00:00Z`, `0000-00-00T00:00:00Z`, `yesterday`, `03/02/2024`, a good value with a space either side | `1900-01-01T00:00:00Z` | nothing read |

A comment, a `w:rPrChange` and a move's range start did the same for the three forms tried (a date alone, LibreOffice's, `""`). In a
`w16du:dateUtc`, a date alone is midnight, and the other two are left out. A `w:ins` with no `w:date` stays without one.

### 2.3 A date control's `w:fullDate`

**What Word reads from the attribute isn't known.** Its save takes `w:fullDate` from the control's text. The first round's controls had text
that was no date, and every save dropped the attribute. The second, `objects-ts-malformed-dates-2` (the same day and build, 47 probes run
twice), gave each of the 21 forms, and a good value, text that is a date:

- **Text naming another date** (`2019-07-08 09:10`): all 22 saved `2019-07-08T09:10:00Z`, the good value's too.
- **Text naming the same date:** the save agrees with the text, so it doesn't show that the attribute was read.
- **Four forms open with Word's "unreadable content" repair,** the control and its text kept: `03/02/2024`, `0-00-00T00:00:00Z`,
  `yesterday`, and a good value with a space either side. The other 17 open silently.

So a program that changes `w:fullDate` and not the control's text has its change undone by Word's next save.

## 3. The change

`wordInvalidValue` (`src/index.mts`) reads a text `xsd:dateTime` refuses, in a date attribute of Word's own mappings, by section 2.2's table.

- **The value** is the calendar the runtime gives for the date written out: `2024-02-03` is `2024-02-03T00:00:00`'s, with `timezone` `NaN`,
  the runtime's unset. A `Z` or an offset beside a time is kept, as for a well-formed date; Word applies an offset when it saves.
- **A date there isn't** (`2024-02-30T10:11:12Z`, month 13, hour 24) is held in a plain object with a calendar's fields, since the runtime's
  own class refuses it, and is written as it was. A reader making a `Date` of it gets another day.
- **Nothing read:** the attribute is absent. Word shows 1 January 1900 there, which a reader would take for a real date.
- **Forms Word wasn't given:** one the table's shapes don't have (`2024-02-03T10`) is left out. A zero month or day is left out as a zero
  year is. The shapes combine (`2024-02-30` alone is held at midnight), and any other field out of range is held as written.
- **The attributes** are the five the mappings declare: `w:date` on a revision or a comment (`CTTrackChange`) and on a move's range start
  (`CTMoveBookmark`), `w16du:dateUtc`, `w16cex:dateUtc` and `w:fullDate`. In the last two the rule is carried over from `w:date`, not
  measured. In a `w:fullDate`, holding a date that isn't one is this package's choice: Word replaces it from the text.
- **The record:** `onWordReading` receives `'value.kept.invalid'` with `value` the date as text (`'2024-02-03T00:00:00'`), or undefined
  where it is left out, so neither type of `WordReading` changes. It isn't `'value.refused'`, which is for a form Word refuses the
  document for, and which stops core-ts saving a changed part.
- **A save** writes `2024-02-03T00:00:00`, with no `Z`. Word's save adds one, but reads both the same (section 2.1). Adding it would mean
  rewriting every date with no zone, which only docx4j-python does (the portfolio's `date_handling_across_ports.md` section 3.6).
- **Other mappings** (a presentation comment's `dt`, a workbook's dates) still fail the part, and a caller's own `onInvalidValue` comes
  first.

## 4. D1, decided

What to do with the dates other than one with no time. Jason, 2026-12-30: **(a)**.

- **(a) Read what Word reads,** in the same five attributes, as section 3 has it.
- (b) Drop each and report it, so the part loads. Simpler, but it loses dates Word reads.
- (c) Leave them failing the part.

## 5. Checked

- **`test/word365-dates.mjs`**: 34 probes of the first round and one of the second, each beside Word's save
  (`test/fixtures/malformed-dates-probe/`). Each is read and written again, and every date must be the one Word's save has: 19 malformed ones
  read, 14 left out, a good one, and a `w:ins` with none. Each is reported once, and a second read and save changes nothing.
- **`test/smoke.mjs`**, a CR-028 block: docx4j's probe; the five attributes, held to the context, each with 25 forms, what a save writes and
  the record; a `deepCopy`; the calendar's fields for a date there isn't; a presentation comment unchanged; a caller's own callback.
- **17 wrong versions of the rule** each fail one of the two, among them each form dropped, an offset dropped or its sign lost, a `Z` added,
  noon, a zero field held, and the kind or the record wrong.
- **Typecheck and the full `npm test`** pass on Node 24. The 341 fidelity hashes are identical to npm's 0.11.0.
- **core-ts's go**, on `2b4544b`: its suite passes but for its own test of the old refusal. It read and saved 3,756 files under 0.11.0 and under
  this, about 43,850 parts, and one file differs: docx4j's date-forms probe, which 0.11.0 couldn't load. 126 files fail to read or load under
  both, and are compared only as far as they read.
- **core-ts's `revisionDateOf` gave `Invalid Date`** for a date with no zone, on 0.11.0 already: it tested `timezone` against `undefined`, and
  the runtime's unset is `NaN`. core-ts has fixed it there.
- **Not checked:** whether Word opens this package's own save of such a file; a browser; what Word displays for these dates, as distinct from
  what it saves.

# CR-026: A paragraph mark's repeated `w:rFonts` merged, and `wml()`'s declarations in scope

**Status:** Released in 0.10.0 with CR-025 (2026-12-23, tag `7669df4`; Jason: "release 0.10.0"), after core-ts's go on `2deff20`.
Implemented 2026-12-21 (Jason: "do items 1 and 3"), and committed as `289a676` at Jason's word ("commit CR-025 and CR-026").
**Requested by:** Jason, 2026-12-21, of the three follow-ups core-ts sent from its CR-034 section 11 (core-ts `dfce2cb`, relayed by
docx4j-core-ts on 2026-12-20, at Jason's word). Items 1 and 3 are this CR. Item 2 is not (section 6).
**Depends on:** nothing. No change to the runtime, the compiler or `modules/`.
**Counterparts:**
- **Item 1:** docx4j's `RepeatedChildren` (CR-079), and docx4j CR-091.3's rule for a property given twice in run properties. core-ts's
  CR-034 reads Word's merge in an `mc:AlternateContent`'s branch, and pins T6 as a plain repeat this package read otherwise.
- **Item 3:** none. docx4j has no `wml()`. core-ts reads `Requires` from the declarations themselves, so it doesn't depend on this.

## 1. Summary

- **A paragraph mark's `w:rPr` giving `w:rFonts` twice** now merges the two attribute by attribute, as a run's `w:rPr` has since CR-022.
  Word does the same: docx4j's round reparts-w1, case T6 (section 2). 0.9.1 kept only the later copy.
- **A `wml()` fragment's namespace declarations** are now copied onto its wrapper, or onto a global element, with `setAttributeNS` in the
  XMLNS namespace, not `setAttribute`. From a `preprocess` hook, `lookupNamespaceURI` now resolves every prefix of `NAMESPACE_PREFIXES`
  from any element, an `mc:Choice`'s `Requires` among them. In 0.9.1 it resolved none, not even `w`.

Nothing else read or saved changes: the 341 fidelity parts' marshalled hashes are identical to 0.9.1's.

## 2. A mark's `w:rFonts` given twice

**What was there.** CR-022's `MERGED_IN` (`src/repeated.mts`) merged `w:rFonts` in a run's `w:rPr` (`RPr`, measured by `sm-73`). A
paragraph mark's `w:rPr` is a class of its own, `ParaRPr`, which had no entry. Its comment and CR-022 section 3 called the case
unmeasured. So the runtime kept the last copy whole: given `<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:rFonts
w:eastAsia="MS Mincho"/>`, the save wrote `<w:rFonts w:eastAsia="MS Mincho"/>`, and the mark lost Courier New.

**Word's reading.** Round reparts-w1 (docx4j CR-091 section 10.2, docx4j-76's probes; Word 365 16.0.20326.20440, 20 December 2026, every
job silent). In `rp7-tracked`'s T6, Word's save writes one `w:rFonts` with `ascii`, `hAnsi` and `eastAsia`, and the later of two
`w:color`s. The PDF draws the merged faces.

**The change.** `MERGED_IN` gains `ParaRPr: ['rFonts']`. `RFonts` is already in `MERGED`, so the smoke's check that `MERGED` is exactly
the classes merged still holds. The later copy's attributes win, the earlier's stay, and `PARENT` is the mark's `w:rPr`. The second
`w:color` needs no rule: the runtime's last is Word's.

## 3. `wml()`'s declarations

**What was there.** `parseFragment` (`src/builders/wml.mts`) parses a fragment inside a neutral `w:fragment` element that declares
`NAMESPACE_PREFIXES`. It then builds the wrapper chain around the fragment, or, for a global element (`wrapper: 'none'`), makes that
element the root, and copies the neutral element's declarations onto the new root with `setAttribute(name, value)`.
- **On xmldom** (0.9.12), `lookupNamespaceURI` reads only the in-scope map the parser builds, or `setAttributeNS` in the XMLNS namespace
  updates. A plain `setAttribute` updates neither, so from `preprocess`, every lookup returned `null`. The serialiser also wrote `xmlns:w`
  twice on the wrapper: once copied, and once for the wrapper's own `w:` name.
- **In a browser,** the DOM's lookup reads attributes in the XMLNS namespace, which `setAttribute` doesn't make either. This wasn't run
  in a browser: every test here runs on xmldom.

The unmarshal itself was unaffected: the runtime reads each element's own namespace, and CR-011's record needs no table prefix. Only a
`preprocess` hook reading a prefix (an `mc:Choice`'s `Requires`, an `mc:Ignorable`) could see the difference. core-ts found it in its
CR-034.

**The change.** Both copies use `setAttributeNS('http://www.w3.org/2000/xmlns/', name, value)`. `WmlOptions.preprocess`'s comment says the
declarations are in scope.

## 4. Tests and docs

- **`test/smoke.mjs`:**
  - CR-022's block: a mark's two `w:rFonts` now merge (the assertion that they kept the last is reversed), with `PARENT` checked.
  - A new CR-026 block: under each wrapper (`body` inferred, `p`, `tr`, `tc`, `r`) and for a global element, `lookupNamespaceURI` from
    a `preprocess` hook resolves `w`, `w14` and `mc` from the innermost `w:t`. An `mc:Choice`'s `Requires` resolves. The serialised DOM
    declares `w` once.
- **`test/word365-repeated.mjs`:** reparts-w1's `rp7-tracked` (`test/fixtures/reparts-w1/`, its main part and Word's save, with a
  `SOURCE.md`). Each case's paragraph is read through the facade, written again, and compared with Word's save, property by path.
  - T6, the mark, now equals Word's save, as T5 (a tracked original's `w:spacing` and `w:ind`, CR-022) did.
  - T1 to T4 are stated, strict both ways: section 6's item 2, and an `mc:AlternateContent` in a tracked original (T2, T4), which 0.9.1's
    model drops and core-ts's CR-034 resolves.
- **Mutants,** each caught: `ParaRPr`'s entry removed, caught by the smoke and by `word365-repeated.mjs`; each of the two `setAttributeNS`
  reverted alone, caught by the smoke (the global element's case, and the wrappers').
- **Unchanged:** typecheck and the full suite pass, and the 341 fidelity hashes are identical to 0.9.1's build.
- **Docs:** `CLAUDE.md`, CR-022's sections 3 and 4 (a mark's `w:rFonts` now measured and merged), and the CR index.

## 5. Consumers

- **core-ts:** a mark's repeated `w:rFonts` reads as Word's. Its CR-034 names T6 among the plain repeats this package read otherwise,
  so whatever it pins there sees Word's reading once it takes this. Its `preprocess` sees the declarations, though it no longer needs
  them. Its pin of T6 moved to Word's reading when it checked `2deff20` and gave its go (2026-12-23).
- **docx4j-ts-editor:** takes it through core-ts.
- No public type, export or option changes, so alone this would have been a patch. It was released with CR-025, in 0.10.0, a minor.

## 6. Not in this CR

- **Item 2: a tracked original's run properties giving a property twice** (reparts-w1 T1 for a run's `w:rPrChange/w:rPr`, T3 for a
  mark's). Word writes one merged `w:rFonts` and the later `w:color`. Both classes, `CTRPrChange.RPr` and `CTParaRPrOriginal`, hold
  their properties as one list, `egrPrBase`, so a second copy is no overwrite, and jsonix-CR-016's `onOverwrittenElement` never fires.
  Reading it needs a reading of the list, a design of its own. docx4j leaves the same case to its CR-079. Not done: Jason asked for
  items 1 and 3.
- **Other parts of reparts-w1:** core-ts reports that its paragraph properties given twice (styles, defaults, header, footnote, level,
  T5) read as Word's saves already. Only `rp7-tracked` is copied here.

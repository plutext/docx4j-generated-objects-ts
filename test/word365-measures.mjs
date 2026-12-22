// Runtime check of CR-025 against Word 365: the rounds behind docx4j 17.3.8's LenientInteger and CellMargins (Word
// 16.0.20326.20318, 29 November 2026) and its nested math revisions (Word 16.0.20326.20440, 20 and 22 December 2026).
// test/fixtures/cr025-probe/ holds each job's main part beside Word's save of it, with a SOURCE.md and manifest.json.
// - The measure rounds (cr089-j1, cr089-w1, cr043-c, cr043-c2, cr043-d1): Word's save is the oracle. Each value the
//   facade reads by Word's rule must be the value Word's save writes at the same place, a width's type too, and so
//   must the facade's own save. Where Word refused the file, the oracle is the refusal: each value is dropped and
//   recorded as refused.
// - The cell margins round (cr089-w2): the model holds w:start and w:end beside w:left and w:right, and a save writes
//   the part as read. Word's save writes the start as w:left and the end as w:right (CellMargins' merge, core-ts's).
// - The math rounds (mathrev-w1, mathrev-w2): each part, the probe and Word's save, reads with nothing unexpected and
//   saves canonically equal, and each nested w:ins/w:del is typed in the model with its PARENT.
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { unmarshalString, marshalString, unwrap } from '../dist/index.mjs';
import { compareCanonically } from './lib/canonical.mjs';

const DIR = new URL('./fixtures/cr025-probe/', import.meta.url);
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MANIFEST = JSON.parse(readFileSync(new URL('manifest.json', DIR), 'utf8'));
const part = (round, job, side) => readFileSync(new URL(`${round}/${job}/${side}/word/document.xml`, DIR));
const parse = (xml) => new DOMParser().parseFromString(xml, 'text/xml');
const strict = { onUnexpectedElement: (e) => assert.fail(`unexpected ${e?.nodeName ?? e}`) };

// The parts are the share's and the archive's bytes, unedited.
let jobs = 0;
for (const [round, entries] of Object.entries(MANIFEST)) {
  for (const [job, entry] of Object.entries(entries)) {
    jobs++;
    assert.equal(createHash('sha256').update(part(round, job, 'source')).digest('hex'), entry.sourcePartSha256, `${job}: the probe's part`);
    if (entry.save) assert.equal(createHash('sha256').update(part(round, job, 'word365')).digest('hex'), entry.savePartSha256, `${job}: Word's save`);
  }
}
assert.equal(jobs, 128);

/** An element's steps from the root: namespace, local name and position among same-named siblings. */
function stepsOf(element) {
  const steps = [];
  for (let e = element; e && e.nodeType === 1; e = e.parentNode) {
    let index = 0;
    for (let s = e.previousSibling; s; s = s.previousSibling) if (s.nodeType === 1 && s.namespaceURI === e.namespaceURI && s.localName === e.localName) index++;
    steps.unshift([e.namespaceURI, e.localName, index]);
  }
  return steps;
}

/** The element at those steps in another document, if there is one. */
function elementAt(doc, steps) {
  let e = doc.documentElement;
  if (e.namespaceURI !== steps[0][0] || e.localName !== steps[0][1]) return undefined;
  for (const [ns, local, index] of steps.slice(1)) {
    let n = -1;
    let found;
    for (let c = e.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.namespaceURI === ns && c.localName === local && ++n === index) { found = c; break; }
    if (!found) return undefined;
    e = found;
  }
  return e;
}

const pathOf = (steps) => steps.map(([, local, i]) => `w:${local}[${i + 1}]`).join('/');
const attribute = (e, local) => (e && e.hasAttributeNS(W, local) ? e.getAttributeNS(W, local) : undefined);

/** A cell margin's w:start and w:end, which Word's save writes as w:left and w:right (round cr089-w2). */
const MARGINS = new Set(['tblCellMar', 'tcMar']);
const SAVED_AS = { start: 'left', end: 'right' };
function wordsElement(word, steps) {
  const found = elementAt(word, steps);
  if (found) return found;
  const [ns, local, index] = steps[steps.length - 1];
  if (MARGINS.has(steps[steps.length - 2]?.[1]) && SAVED_AS[local]) return elementAt(word, [...steps.slice(0, -1), [ns, SAVED_AS[local], index]]);
  return undefined;
}

/**
 * Where Word's save writes another value, each stated, strict both ways: the job and the attribute's path, why, and where
 * one is, the attribute in Word's save that shows the reading. A value Word stores wrapped (p14's -12pt, held as -24, which
 * Word stores as 65512) isn't here: it is checked against onOutOfRange's report, as D4 has it.
 */
const W13 = 'w:document[1]/w:body[1]/w:tbl[1]/w:tblPr[1]/w:tblInd[1]/@w:w';
const W15 = 'w:document[1]/w:body[1]/w:tbl[1]/w:tblPr[1]/w:tblCellMar[1]/w:start[1]/@w:w';
const IGNORED = { why: 'a percentage indent, read as 500 pct (docx4j too); Word ignores it and its save writes its own indent (CR-025 section 3.2, w13)' };
const DEFAULT = { why: "5.40pt is 108 twips, Word's default cell margin, which its save leaves out; its w:tblInd of 108 is that margin, as w16's is 280",
  witness: ['w:document[1]/w:body[1]/w:tbl[1]/w:tblPr[1]/w:tblInd[1]', 'w'] };
const KNOWN = {
  [`cr089-w1-w13-tblind-10pct-a ${W13}`]: IGNORED, [`cr089-w1-w13-tblind-10pct-b ${W13}`]: IGNORED,
  [`cr089-w1-w15-tblcellmar-start-5.40pt-a ${W15}`]: DEFAULT, [`cr089-w1-w15-tblcellmar-start-5.40pt-b ${W15}`]: DEFAULT,
};
const stepsFrom = (path) => path.split('/').map((step) => { const [, local, n] = step.match(/^w:(\w+)\[(\d+)\]$/); return [W, local, Number(n) - 1]; });

// The measure rounds.
const MEASURE_ROUNDS = ['cr089-j1', 'cr089-w1', 'cr043-c', 'cr043-c2', 'cr043-d1'];
/** Jobs with no value Word reads by rule: cr089-j1's twips baseline. */
const BASELINES = new Set(['j00-twips']);
const kinds = {};
const unexplained = [];
const known = new Set();
let compared = 0;
let refused = 0;
let typed = 0;
let startAsLeft = 0;
let wrapped = 0;
for (const round of MEASURE_ROUNDS) {
  for (const [job, entry] of Object.entries(MANIFEST[round])) {
    const records = [];
    const ranges = new Map();
    const value = await unmarshalString(part(round, job, 'source').toString('utf8'), { ...strict, onWordReading: (r) => records.push(r),
      onOutOfRange: (o) => ranges.set(`${pathOf(stepsOf(o.element))}/@w:${o.attribute.localPart}`, o) });
    for (const r of records) kinds[r.kind] = (kinds[r.kind] ?? 0) + 1;
    if (BASELINES.has(job)) { assert.deepEqual(records, [], `${job}: nothing read by rule`); continue; }
    assert.ok(records.length > 0, `${job}: a value read by rule`);
    if (!entry.save) {
      // Word refused the file ("Word experienced an error trying to open the file"): the form is one Word refuses.
      assert.deepEqual([entry.opened, entry.complete], ['refused', false], `${job}: Word refused it`);
      assert.ok(records.every((r) => r.kind === 'value.refused' && r.value === undefined), `${job}: each value dropped and recorded as refused`);
      refused += records.length;
      continue;
    }
    assert.deepEqual([entry.opened, entry.dialogs], ['silent', 0], `${job}: Word opened it silently`);
    const word = parse(part(round, job, 'word365').toString('utf8'));
    const ours = parse(await marshalString(value));
    for (const r of records) {
      const steps = stepsOf(r.element);
      const local = r.attribute.localPart;
      const key = `${job} ${pathOf(steps)}/@w:${local}`;
      const wordElement = wordsElement(word, steps);
      if (wordElement && wordElement.localName !== steps[steps.length - 1][1]) startAsLeft++;
      const oursElement = elementAt(ours, steps);
      const got = { read: r.value === undefined ? undefined : String(r.value), saved: attribute(oursElement, local), type: attribute(oursElement, 'type') };
      const words = { read: attribute(wordElement, local), saved: attribute(wordElement, local), type: attribute(wordElement, 'type') };
      if (KNOWN[key] !== undefined) {
        known.add(key);
        const { witness } = KNOWN[key];
        if (witness) assert.equal(attribute(elementAt(word, stepsFrom(witness[0])), witness[1]), got.read, `${key}: ${KNOWN[key].why}`);
        continue;
      }
      compared++;
      if (got.type !== undefined || words.type !== undefined) typed++;
      if (JSON.stringify(got) === JSON.stringify(words)) continue;
      // Word stores the value wrapped (D4): held and saved as read, reported with what Word reads and writes.
      const range = ranges.get(`${pathOf(steps)}/@w:${local}`);
      if (range && String(range.wordReads.written) === words.saved && got.read === got.saved && JSON.stringify({ ...got, read: undefined, saved: undefined }) === JSON.stringify({ ...words, read: undefined, saved: undefined })) { wrapped++; continue; }
      unexplained.push(`${key} "${r.text}" (${r.kind}): ours ${JSON.stringify(got)}, Word's ${JSON.stringify(words)}`);
    }
  }
}
assert.deepEqual(unexplained, [], 'each value read as Word\'s save writes it');
assert.deepEqual([...known].sort(), Object.keys(KNOWN).sort(), 'each stated difference still found');

/** The part with each cell margin's sides in name order. */
function marginsByName(xml) {
  const doc = parse(xml);
  for (const name of MARGINS) {
    for (const mar of Array.from(doc.getElementsByTagNameNS(W, name))) {
      const sides = Array.from(mar.childNodes).filter((c) => c.nodeType === 1);
      for (const side of sides.sort((a, b) => a.localName.localeCompare(b.localName))) mar.appendChild(side);
    }
  }
  return new XMLSerializer().serializeToString(doc);
}

// The cell margins round: the model holds both, and Word's save holds the start as the left, the end as the right.
let margins = 0;
for (const [job] of Object.entries(MANIFEST['cr089-w2'])) {
  const source = part('cr089-w2', job, 'source').toString('utf8');
  const value = await unmarshalString(source, strict);
  const saved = await marshalString(value);
  // A margin's sides are written in the schema's sequence (w:left before w:start), as docx4j writes them: compared by name.
  const same = compareCanonically(marginsByName(source), marginsByName(saved));
  assert.ok(same.equal, `${job}: saved as read: ${JSON.stringify(same)}`);
  const doc = parse(source);
  const word = parse(part('cr089-w2', job, 'word365').toString('utf8'));
  for (const name of MARGINS) {
    for (const mar of Array.from(doc.getElementsByTagNameNS(W, name))) {
      const side = (local) => { for (let c = mar.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName === local) return attribute(c, 'w'); return undefined; };
      const words = elementAt(word, stepsOf(mar));
      const wordSide = (local) => { for (let c = words?.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName === local) return attribute(c, 'w'); return undefined; };
      const [start, left, end, right] = [side('start'), side('left'), side('end'), side('right')];
      if (start === undefined && end === undefined) continue;
      margins++;
      // A side the probe doesn't give, Word's save fills with its default (10): not compared.
      const given = (lead, plain) => (lead ?? plain) !== undefined;
      assert.deepEqual([given(start, left) ? wordSide('left') : 'not given', given(end, right) ? wordSide('right') : 'not given', wordSide('start'), wordSide('end')],
        [start ?? left ?? 'not given', end ?? right ?? 'not given', undefined, undefined],
        `${job} ${pathOf(stepsOf(mar))}: Word's save holds the start as the left, the end as the right`);
    }
  }
  // The model's own: each w:start and w:end typed, with its PARENT.
  const all = [];
  (function walk(v, seen = new Set()) {
    if (!v || typeof v !== 'object' || seen.has(v)) return; seen.add(v);
    if (v.TYPE_NAME === 'org_docx4j_wml.TcMar' || v.TYPE_NAME === 'org_docx4j_wml.CTTblCellMar') all.push(v);
    for (const [k, c] of Object.entries(v)) if (k !== 'PARENT') walk(c, seen);
  })(unwrap(value));
  for (const mar of all) for (const side of ['start', 'end']) if (mar[side]) assert.equal(mar[side].PARENT, mar, `${job}: ${side}'s PARENT`);
}
assert.equal(margins, 20, "c01 to c10, each run twice: every one with a start or an end");

// The math rounds: each part reads with nothing unexpected and saves canonically equal; each nested form is typed.
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const nestedIn = (doc, host) => [...doc.getElementsByTagNameNS(W, 'del'), ...doc.getElementsByTagNameNS(W, 'ins')].filter((e) => {
  const p = e.parentNode;
  return p.namespaceURI === W && (p.localName === 'ins' || p.localName === 'del') && p.parentNode.namespaceURI === M && p.parentNode.localName === host;
}).length;
const nested = { run: 0, structure: 0 };
let mathParts = 0;
for (const round of ['mathrev-w1', 'mathrev-w2']) {
  for (const job of Object.keys(MANIFEST[round])) {
    for (const side of ['source', 'word365']) {
      const xml = part(round, job, side).toString('utf8');
      const value = await unmarshalString(xml, strict);
      const same = compareCanonically(xml, await marshalString(value));
      assert.ok(same.equal, `${job} ${side}: saved as read: ${JSON.stringify(same)}`);
      const doc = parse(xml);
      const runs = [];
      const structures = [];
      (function walk(v, seen = new Set()) {
        if (!v || typeof v !== 'object' || seen.has(v)) return; seen.add(v);
        if (v.TYPE_NAME === 'org_docx4j_wml.CTMathRunTrackChange' && v.PARENT?.TYPE_NAME === 'org_docx4j_wml.CTMathRunTrackChange') runs.push(v);
        if (v.TYPE_NAME === 'org_docx4j_wml.CTRPrChange' && v.del) { assert.equal(v.del.PARENT, v, `${job}: a structure's w:del's PARENT`); structures.push(v.del); }
        for (const [k, c] of Object.entries(v)) if (k !== 'PARENT') walk(c, seen);
      })(unwrap(value));
      assert.deepEqual([runs.length, structures.length], [nestedIn(doc, 'r'), nestedIn(doc, 'ctrlPr')], `${job} ${side}: each nested form typed`);
      nested.run += runs.length;
      nested.structure += structures.length;
      mathParts++;
    }
  }
}
assert.deepEqual(nested, { run: 12, structure: 9 }, "the nested forms: the ECMA probe's, both sides, and Word's own in its saves of the wrappers");

console.log(`word365 measures (CR-025): ${jobs} jobs of eight Word rounds. ${compared - wrapped} values read by rule as Word's saves write them `
  + `(${typed} widths with their type, ${startAsLeft} a margin's start Word saves as its left), ours saved the same; ${wrapped} Word stores wrapped, `
  + `each reported by onOutOfRange; ${known.size} stated; `
  + `${refused} refused where Word refused the file; ${margins} cell margins held whole beside Word's merge; ${mathParts} math parts saved as read, `
  + `${nested.run} nested run and ${nested.structure} nested structure revisions typed. Kinds: ${JSON.stringify(kinds)}`);

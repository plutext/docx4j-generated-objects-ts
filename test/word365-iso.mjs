// Runtime check of CR-027 against Word 365 (16.0.20326.20440, 29 December 2026): docx4j CR-088's rounds cr088-w1 to w4.
// test/fixtures/cr088-probe/ holds 15 parts with a SOURCE.md and manifest.json: 13 Word saved, and two probes' settings with
// ISO's password attributes, which Word's own save of them left out.
// - Each part reads with nothing unexpected, refused or reported, and saves canonically equal. 0.10.0 changed all 15.
// - What the model holds is what the part says, read from the DOM: a password's bytes, each w:cnfStyle attribute as spelled,
//   and each level's custom format, in the branch mcBranchOf selects.
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import { DOMParser } from '@xmldom/xmldom';
import { unmarshalString, marshalString, unwrap } from '../dist/index.mjs';
import { mcBranchOf } from '../dist/builders/wml.mjs';
import { compareCanonically } from './lib/canonical.mjs';

const DIR = new URL('./fixtures/cr088-probe/', import.meta.url);
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const MANIFEST = JSON.parse(readFileSync(new URL('manifest.json', DIR), 'utf8'));
const elements = (node, ns, name) => Array.from(node.getElementsByTagNameNS(ns, name));
const wAttributes = (element) => Object.fromEntries(Array.from(element.attributes).filter((a) => a.namespaceURI === W).map((a) => [a.localName, a.value]));

// w:cnfStyle's w:val, bit by bit. No corner bit is set in these parts, so the last four's order isn't witnessed here
// (docx4j's CR-088 has it from the standard).
const TWELVE = ['firstRow', 'lastRow', 'firstColumn', 'lastColumn', 'oddVBand', 'evenVBand', 'oddHBand', 'evenHBand', 'firstRowLastColumn', 'firstRowFirstColumn', 'lastRowLastColumn', 'lastRowFirstColumn'];

/** Every value of a type in a tree, in the order the model holds them. */
function valuesOf(root, typeName) {
  const found = [];
  const visit = (value) => {
    if (value === null || typeof value !== 'object' || value.nodeType !== undefined) return;
    if (value.TYPE_NAME === typeName) found.push(value);
    for (const key of Object.keys(value)) if (key !== 'PARENT') visit(value[key]);
  };
  visit(root);
  return found;
}

const counts = { passwords: 0, cnfStyles: 0, levels: 0 };
const formats = new Set();
const paths = Object.keys(MANIFEST);
assert.equal(paths.length, 15);
for (const path of paths) {
  const bytes = readFileSync(new URL(path, DIR));
  assert.equal(createHash('sha256').update(bytes).digest('hex'), MANIFEST[path].partSha256, `${path}: the archive's bytes, unedited`);
  const source = bytes.toString('utf8');
  const report = (what) => (x) => assert.fail(`${path}: ${what} ${x?.text ?? x?.nodeName ?? x?.name ?? x}`);
  const element = await unmarshalString(source, {
    onUnexpectedElement: report('unexpected element'), onUnexpectedAttribute: report('unexpected attribute'),
    onWordReading: report('read otherwise'), onMisplaced: report('misplaced'), onOutOfRange: report('out of range'),
  });
  const written = await marshalString(element, { onNormalised: report('normalised'), onMisplaced: report('misplaced'), onOutOfRange: report('out of range') });
  const comparison = compareCanonically(source, written);
  assert.ok(comparison.equal, `${path} line ${comparison.line}:\n  ${comparison.before}\n  ${comparison.after}`);

  const dom = new DOMParser().parseFromString(source, 'text/xml');
  const value = unwrap(element);

  for (const protection of elements(dom, W, 'documentProtection').filter((e) => e.hasAttributeNS(W, 'hashValue'))) {
    counts.passwords++;
    const a = wAttributes(protection);
    const { algorithmName, hashValue, saltValue, spinCount } = value.documentProtection;
    assert.deepEqual([algorithmName, Buffer.from(hashValue).toString('base64'), Buffer.from(saltValue).toString('base64'), String(spinCount)], [a.algorithmName, a.hashValue, a.saltValue, a.spinCount], path);
  }

  const cnfStyles = valuesOf(value, 'org_docx4j_wml.CTCnf');
  const cnfElements = elements(dom, W, 'cnfStyle');
  assert.equal(cnfStyles.length, cnfElements.length, path);
  cnfElements.forEach((e, i) => {
    counts.cnfStyles++;
    const { TYPE_NAME, PARENT, ...held } = cnfStyles[i];
    assert.deepEqual(held, wAttributes(e), `${path}: w:cnfStyle ${i + 1}, as spelled`);
    assert.equal(TWELVE.map((name) => held[name]).join(''), held.val, `${path}: w:cnfStyle ${i + 1}: Word writes both forms alike`);
  });

  const levels = valuesOf(value, 'org_docx4j_wml.Lvl');
  elements(dom, W, 'lvl').forEach((e, i) => {
    const [ac] = elements(e, MC, 'AlternateContent');
    if (!ac) return;
    counts.levels++;
    const [choice, fallback] = elements(ac, W, 'numFmt').map(wAttributes);
    const lvl = levels[i];
    assert.equal(lvl.numFmt, undefined, `${path}: level ${i + 1} has no numFmt of its own`);
    const [selected] = mcBranchOf(lvl.alternateContent);
    assert.equal(selected.value.TYPE_NAME, 'org_docx4j_wml.NumFmt');
    assert.deepEqual([selected.value.val, selected.value.format], ['custom', choice.format], `${path}: level ${i + 1}`);
    assert.equal(selected.value.PARENT.PARENT.PARENT, lvl);
    assert.deepEqual([fallback.val, lvl.alternateContent.fallback.any[0].value.val], ['decimal', 'decimal'], "Word's Fallback is always decimal");
    formats.add(choice.format);
  });
}
assert.equal(counts.passwords, 2);
console.log(`word365 iso (CR-027): 15 parts read and saved whole: ${counts.passwords} ISO passwords, ${counts.cnfStyles} w:cnfStyle with Word's w:val and the twelve alike, ${counts.levels} levels in ${formats.size} custom formats, each in the w14 Choice mcBranchOf selects`);

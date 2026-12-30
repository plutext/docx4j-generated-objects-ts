// Runtime check of CR-028 against Word 365 (16.0.20326.20440, 30 December 2026): this package's two rounds of malformed dates.
// test/fixtures/malformed-dates-probe/ holds each probe's part beside Word's save of it, with a SOURCE.md and a manifest.json.
// Each case is one date. Read through the facade and written again, it must be the date Word's save writes, the oracle:
// - to the minute, as Word keeps it, with an offset applied, as Word applies it;
// - left out where Word reads nothing. Word's save writes 1900-01-01T00:00:00Z there on a w:date, and leaves out a dateUtc.
// An element with no date at all stays so in Word's save. A date control's w:fullDate isn't here: Word's save takes it from the
// control's text, so it doesn't show what Word read (CR-028 section 2.3).
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import { DOMParser } from '@xmldom/xmldom';
import { unmarshalString, marshalString } from '../dist/index.mjs';

const DIR = new URL('./fixtures/malformed-dates-probe/', import.meta.url);
const MANIFEST = JSON.parse(readFileSync(new URL('manifest.json', DIR), 'utf8'));
const DATED = new Set(['w:ins', 'w:comment', 'w:rPrChange', 'w:moveFrom', 'w:moveTo', 'w:moveFromRangeStart', 'w:moveToRangeStart']);
const NOTHING_READ = '1900-01-01T00:00:00Z';

/** Each dated element's w:date and w16du:dateUtc, in document order; null where there is none. */
const datesOf = (xml) => Array.from(new DOMParser().parseFromString(xml, 'text/xml').getElementsByTagName('*'))
  .filter((e) => DATED.has(e.tagName)).map((e) => [e.tagName, ...['w:date', 'w16du:dateUtc'].map((a) => (e.hasAttribute(a) ? e.getAttribute(a) : null))]);

/** A date as Word's save writes it: its clock to the minute, an offset applied. String by string, since some are no date. */
function asWordSaves(date) {
  const [, clock, sign, hours, minutes] = /^(\d{4}-\d\d-\d\dT\d\d:\d\d):\d\d(?:\.\d+)?(?:Z|([+-])(\d\d):(\d\d))?$/.exec(date);
  if (!sign) return `${clock}:00Z`;
  const offset = (Number(hours) * 60 + Number(minutes)) * (sign === '-' ? -1 : 1);
  return new Date(Date.parse(`${clock}:00Z`) - offset * 60000).toISOString().replace('.000Z', 'Z');
}

const counts = { read: 0, nothing: 0, good: 0, none: 0 };
for (const [name, entry] of Object.entries(MANIFEST)) {
  const part = (which) => {
    const bytes = readFileSync(new URL(`${name}/${which}/${entry[which].part}`, DIR));
    assert.equal(createHash('sha256').update(bytes).digest('hex'), entry[which].partSha256, `${name}: the archive's bytes, unedited`);
    return bytes.toString('utf8');
  };
  const source = datesOf(part('source'));
  const word = datesOf(part('word365'));
  const readings = [];
  const written = await marshalString(await unmarshalString(part('source'), { onWordReading: (r) => readings.push(r) }));
  const ours = datesOf(written);
  assert.deepEqual(ours.map(([element, date, utc], i) => [element, date !== null ? asWordSaves(date) : source[i][1] === null ? null : NOTHING_READ, utc === null ? null : asWordSaves(utc)]), word, name);

  // What onWordReading received: the case's value alone, with what the save writes for it, and nothing for a good date.
  if (entry.value === null || /^md-00/.test(name)) { counts[entry.value === null ? 'none' : 'good']++; assert.deepEqual(readings, [], name); continue; }
  assert.deepEqual(readings.map((r) => [r.text, r.kind]), [[entry.value, 'value.kept.invalid']], name);
  const [{ value, attribute, element }] = readings;
  assert.ok(entry.attribute.includes(`${element.nodeName}/@`) && entry.attribute.includes(attribute.localPart), name);
  const column = attribute.localPart === 'dateUtc' ? 2 : 1;
  assert.equal(value ?? null, ours[source.findIndex((dates) => dates[column] === entry.value)][column], name);
  counts[value === undefined ? 'nothing' : 'read']++;

  // Written once, it is stable: read again, each date is what it was.
  assert.equal(await marshalString(await unmarshalString(written)), written, name);
}
assert.deepEqual(counts, { read: 19, nothing: 14, good: 1, none: 1 });
console.log(`CR-028: ${counts.read} malformed dates read as Word 365 reads them, and ${counts.nothing} left out where it reads nothing OK`);

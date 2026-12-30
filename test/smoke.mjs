// Runtime check of the facade against a small WordprocessingML document.
import { existsSync, readFileSync } from 'node:fs';
import assert from 'node:assert/strict';
import { unmarshalString, unmarshalNode, marshalString, unmarshalPackage, marshalPackage, unwrap, deepCopy, deepCopyAs, deepCopyAsSync, getContext, getContextSync, resetContext, NAMESPACE_PREFIXES, IGNORABLE_PREFIX_ALIASES, IGNORABLE_EXTENSION_NAMESPACES, MODULE_NAMES, MODULES, modulesFor, WML_GLOBAL_ELEMENTS, Jsonix } from '../dist/index.mjs';
import { createRequire } from 'node:module';
import { highlightHexValue, isCustomStyle } from '../dist/helpers/wml.mjs';

const xml = readFileSync(new URL('./fixtures/document.xml', import.meta.url), 'utf8');
const element = await unmarshalString(xml);
assert.equal(element.name.localPart, 'document');
const doc = unwrap(element);
assert.equal(doc.TYPE_NAME, 'org_docx4j_wml.Document');
assert.equal(doc.body.TYPE_NAME, 'org_docx4j_wml.Body');
assert.equal(doc.body.PARENT, doc, 'parent pointers are on by default');
const [p, tbl] = doc.body.content.map(unwrap);
assert.equal(p.TYPE_NAME, 'org_docx4j_wml.P');
assert.equal(tbl.TYPE_NAME, 'org_docx4j_wml.Tbl');
assert.equal(p.PARENT, doc.body);
const run = unwrap(p.content[0]);
assert.equal(run.TYPE_NAME, 'org_docx4j_wml.R');
assert.equal(unwrap(run.content[0]).value, 'Hello, generated-objects-ts');
assert.equal(highlightHexValue(run.rPr.highlight), '#FFFF00');
assert.equal(isCustomStyle({}), false);

const copy = deepCopy(p);
assert.notEqual(copy, p);
assert.equal(unwrap(copy.content[0]).PARENT, copy, 'children re-linked to the copy');
assert.equal(copy.PARENT, undefined, "a copy's own PARENT is unset");
assert.ok(Jsonix.Util.Type.isEqual(copy, p));

const out = await marshalString(element);
const again = unwrap(await unmarshalString(out));
assert.equal(again.body.content.length, doc.body.content.length);

// v:line marshals as id style from to (docx4j #469, compiler CR-007)
const ctx = await getContext();
const line = ctx.createMarshaller().marshalString({ name: { namespaceURI: 'urn:schemas-microsoft-com:vml', localPart: 'line' },
  value: { TYPE_NAME: 'org_docx4j_vml.CTLine', from: '0,0', to: '1,1', vmlId: 'l1', style: 'x' } }).replace(/ xmlns[^ >]*/g, '');
assert.match(line, /line id="l1" style="x" from="0,0" to="1,1"/);
// The UMD mappings stay CommonJS-loadable (no "type": "module" in package.json), also by package self-reference.
const require = createRequire(import.meta.url);
assert.equal(require('../modules/org_docx4j_wml.js').org_docx4j_wml.name, 'org_docx4j_wml');
assert.equal(require('@docx4j/generated-objects-ts/modules/org_docx4j_wml').org_docx4j_wml.name, 'org_docx4j_wml');
const { org_docx4j_wml } = await import('@docx4j/generated-objects-ts/modules/org_docx4j_wml');
assert.equal(org_docx4j_wml.name, 'org_docx4j_wml');
// Flat OPC package as Office JS getOoxml() returns it: the w:document inside pkg:xmlData is typed.
const flat = `<?xml version="1.0" standalone="yes"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>
<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>${xml.replace(/^<\?xml[^>]*>\s*/, '')}</pkg:xmlData></pkg:part>
<pkg:part pkg:name="/word/commentsExtensible.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"><pkg:xmlData>
<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w16cex"><w16cex:commentExtensible w16cex:durableId="1A2B3C4D" w16cex:dateUtc="2026-09-16T10:30:00Z"/></w16cex:commentsExtensible></pkg:xmlData></pkg:part></pkg:package>`;
const raw = await unmarshalString(flat);
assert.equal(raw.value.TYPE_NAME, 'org_docx4j_xmlPackage.Package');
assert.equal(typeof raw.value.part[1].xmlData.any.nodeType, 'number', 'the schema says skip: plain unmarshalling yields DOM');
const pkgElement = await unmarshalPackage(flat);
const docPart = pkgElement.value.part.find((p) => p.name === '/word/document.xml');
assert.equal(docPart.xmlData.any.value.TYPE_NAME, 'org_docx4j_wml.Document', 'unmarshalPackage types the known parts');
assert.equal(docPart.xmlData.any.value.body.content[0].value.TYPE_NAME, 'org_docx4j_wml.P');
const relsPart = pkgElement.value.part.find((p) => p.name === '/_rels/.rels');
assert.equal(relsPart.xmlData.any.value.TYPE_NAME, 'org_docx4j_relationships.Relationships');
unwrap(docPart.xmlData.any.value.body.content[0]).content[0].value.content[0].value.value = 'HELLO';
// The w16cex module (docx4j CR-018): word/commentsExtensible.xml is typed like any known root element.
const cexPart = pkgElement.value.part.find((p) => p.name === '/word/commentsExtensible.xml');
assert.equal(cexPart.xmlData.any.value.TYPE_NAME, 'org_docx4j_w16cex.CTCommentsExtensible', 'unmarshalPackage types a w16cex part');
assert.equal(cexPart.xmlData.any.value.commentExtensible[0].durableId, '1A2B3C4D');
assert.equal(cexPart.xmlData.any.value.commentExtensible[0].dateUtc.year, 2026, 'dateUtc is a calendar');
assert.equal(cexPart.xmlData.any.value.ignorable, 'w16cex', 'mc:Ignorable on the w16cex root (CR-018)');

const packaged = await marshalPackage(pkgElement);
assert.match(packaged, /pkg:package/);
assert.match(packaged, /<w:t>HELLO<\/w:t>/);
assert.equal(docPart.xmlData.any.value.TYPE_NAME, 'org_docx4j_wml.Document', 'marshalPackage does not modify its input');
const roundTripped = await unmarshalPackage(packaged);
assert.equal(unwrap(roundTripped.value.part.find((p) => p.name === '/word/document.xml').xmlData.any).body.content.length, 2);

// CR-001: docx4j's prefixes; the root declares what the tree uses and what mc:Ignorable names, nothing else.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const declarations = (xml) => Object.fromEntries([...xml.slice(0, xml.indexOf('>')).matchAll(/ xmlns(?::([^=]+))?="([^"]*)"/g)].map((m) => [m[1] ?? '', m[2]]));
const ignorable = await marshalString(await unmarshalString(
  `<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="${MC}" mc:Ignorable="w14 w15"><w:body><w:p w14:paraId="1"><w:r><w:t xml:space="preserve"> x</w:t></w:r></w:p></w:body></w:document>`,
));
assert.deepEqual(declarations(ignorable), { w: W, mc: MC, w14: W14, w15: W15 }, 'conventional prefixes; w15 declared because mc:Ignorable names it; nothing unused; no xmlns:xml');
assert.match(ignorable, /<w:p w14:paraId="1"><w:r><w:t xml:space="preserve"> x<\/w:t>/);
const relationships = await marshalString(await unmarshalString(`<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="http://x" Target="styles.xml"/></Relationships>`));
assert.deepEqual(declarations(relationships), { '': RELS }, 'a Relationships root uses the default namespace');
assert.match(relationships, /^<Relationships [^>]*><Relationship Id="rId1" Target="styles.xml" Type="http:\/\/x"\/><\/Relationships>$/, 'children unprefixed, nothing redeclared');
assert.deepEqual(declarations(packaged), { pkg: 'http://schemas.microsoft.com/office/2006/xmlPackage' }, 'a package root declares only pkg; each part declares its own');
// ECMA-376 Transitional ST_OnOff admits on/off beside true/false/1/0 (pandoc writes w:val="off"); the runtime reads them since
// @docx4j/jsonix 3.4.1 (jsonix-CR-007), the floor of 0.3.2, and writes them back as false/true, the forms ECMA-376 admits and Office itself writes.
const onOff = await unmarshalString(`<w:style xmlns:w="${W}" w:type="paragraph" w:styleId="SourceCode"><w:pPr><w:keepNext w:val="on"/><w:wordWrap w:val="off"/></w:pPr></w:style>`);
assert.equal(onOff.value.pPr.wordWrap.val, false, 'w:val="off" is false');
assert.equal(onOff.value.pPr.keepNext.val, true, 'w:val="on" is true');
assert.match(await marshalString(onOff), /<w:keepNext w:val="true"\/><w:wordWrap w:val="false"\/>/, 'written back as true and false');
resetContext();
await getContext({ namespacePrefixes: { ...NAMESPACE_PREFIXES, [W14]: 'wx14' } });
assert.match(await marshalString(await unmarshalString(`<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body><w:p w14:paraId="1"/></w:body></w:document>`)), /xmlns:wx14="[^"]*"[^>]*><w:body><w:p wx14:paraId="1"\/>/, 'a table passed to getContext replaces the default');
resetContext();

// CR-005: the registry is the list of modules, and `modules` builds a context over fewer of them.
assert.equal(MODULE_NAMES.length, Object.keys(MODULES).length, 'MODULE_NAMES is the registry keys');
assert.deepEqual([...MODULE_NAMES].sort(), Object.keys(MODULES).sort());
assert.equal(MODULES.org_docx4j_wml.name, 'org_docx4j_wml', 'the registry holds the mappings themselves');
// The option is read when the context is BUILT, so a caller wanting another one resets first; a
// caller that forgets gets the context that exists, as with every other option.
// The mappings reference each other, so a hand-picked list fails at context build; modulesFor
// takes the closure from each mapping's own `dependencies`.
const wmlOnly = modulesFor('org_docx4j_wml');
assert.ok(wmlOnly.length > 1 && wmlOnly.length < MODULE_NAMES.length, `a closure, not everything: ${wmlOnly.length} of ${MODULE_NAMES.length}`);
assert.ok(wmlOnly.some((m) => m.name === 'org_docx4j_com_microsoft_schemas_office_drawing_x2010_main'),
  'the closure reaches a14, which a hand-picked list of wml and its neighbours misses');
assert.throws(() => modulesFor('org_docx4j_not_a_module'), /not a module of this package/);
const full = await getContext();
assert.equal(await getContext({ modules: wmlOnly }), full, 'options are read when the context is built, not after');
resetContext();
const small = await getContext({ modules: wmlOnly });
assert.notEqual(small, full);
assert.match(await marshalString(await unmarshalString(`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>`)),
  /<w:t>x<\/w:t>/, 'a context over a subset of the modules marshals a w:p');
await assert.rejects(unmarshalString(`<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="http://x" Target="s.xml"/></Relationships>`)
  .then(() => {}), /not known in this context|Relationships/, 'and knows nothing of the modules it was not given');
resetContext();
const byLoader = await getContext({ modules: () => Promise.resolve(wmlOnly) });
assert.notEqual(byLoader, full, 'modules may be a function, for a caller that loads them itself');
resetContext();

// CR-007: per-call options reach the runtime, and nothing is wired by default.
{
  const W_ = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const SML_ = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const XR_ = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';

  // An attribute no type declares is dropped; the callback names it where it was dropped.
  const dropped = [];
  await unmarshalString(`<w:document xmlns:w="${W_}" xmlns:zz="urn:zz"><w:body><w:p zz:mine="1"/></w:body></w:document>`,
    { onUnexpectedAttribute: (name) => dropped.push(`${name.namespaceURI}}${name.localPart}`) });
  assert.deepEqual(dropped, ['urn:zz}mine'], 'onUnexpectedAttribute reports the dropped attribute');

  // Nothing is reported when nothing is dropped, and a namespace declaration is not dropped content.
  const quiet = [];
  await unmarshalString(`<w:document xmlns:w="${W_}"><w:body><w:p/></w:body></w:document>`,
    { onUnexpectedAttribute: (name) => quiet.push(name.localPart), onUnexpectedElement: (name) => quiet.push(name.localPart) });
  assert.deepEqual(quiet, [], 'no callback fires for a part the model reads whole');

  // An element the parent does not accept is reported at the parent (the kind-2 case of CR-004 section 10.1).
  const elements = [];
  await unmarshalString(`<w:document xmlns:w="${W_}"><w:body><w:p/></w:body><w:sectPr/></w:document>`,
    { onUnexpectedElement: (name) => elements.push(name.localPart) });
  assert.deepEqual(elements, ['sectPr'], 'onUnexpectedElement reports an element its parent does not accept');

  // onElement records what a marshal wrote.
  const written = [];
  await marshalString(await unmarshalString(`<w:document xmlns:w="${W_}"><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>`),
    { onElement: (element) => written.push(element.localName) });
  assert.deepEqual(written.slice(0, 4), ['document', 'body', 'p', 'r'], 'onElement records the elements written');

  // A per-call prefix table applies to this call only. It governs names that carry no prefix of
  // their own: a QName unmarshalled from input keeps the prefix the input used, which is the
  // runtime's documented behaviour and was true of the hand-rolled derivation this replaced. So the
  // element here is built rather than parsed.
  const parsed = await unmarshalString(`<w:document xmlns:w="${W_}"><w:body><w:p/></w:body></w:document>`);
  const built = { name: { namespaceURI: W_, localPart: 'document' }, value: unwrap(parsed) };
  const mine = await marshalString(built, { namespacePrefixes: { ...NAMESPACE_PREFIXES, [W_]: 'ww' } });
  assert.match(mine, /^<ww:document /, 'the call sees its own table');
  const next = await marshalString(built);
  assert.match(next, /^<w:document /, 'and the shared context is unchanged by it');
  assert.match(await marshalString(parsed), /^<w:document /, 'a parsed root keeps the prefix its input used');
  const rels = await marshalString(await unmarshalString(`<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="http://x" Target="s.xml"/></Relationships>`),
    { namespacePrefixes: { ...NAMESPACE_PREFIXES, [SML_]: 'sx' } });
  assert.match(rels, /^<Relationships xmlns="/, "CR-001's per-root rule still applies over a caller's table");

  // The facade sets no reporting callback of its own: a drop is some callers' mechanism (CR-007 section 6). Its
  // onInvalidValue (CR-013) reads a value as Word does, and reports only to an onWordReading the caller passes.
  const sheet = `<worksheet xmlns="${SML_}" xmlns:xr="${XR_}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr"><sheetData><row r="1"><c r="A1" xr:uid="{1}"/></row></sheetData></worksheet>`;
  let fired = false;
  await unmarshalString(sheet);                                    // no options: silent
  await unmarshalString(sheet, { onUnexpectedAttribute: () => { fired = true; } });
  assert.equal(fired, true, 'xr:uid on a cell is not bound, and is reported when asked for');
  console.log('CR-007: per-call unmarshal and marshal options, and no default callback OK');
}

console.log('generated-objects-ts smoke: unmarshal, parent pointers, deepCopy, marshal, v:line order, flat OPC package round trip, namespace prefixes OK');

// Element factories (compiler CR-010): docx4j's ObjectFactory names, TYPE_NAME on wrapped literals,
// the same XML as a literal, and the public subpaths ./factory/* and ./el/*.
{
  const { createP, createR, createText, createRElement, createRT, createPElement, createSdtPrAlias, createSdtPrAliasElement } = await import('@docx4j/generated-objects-ts/factory/org_docx4j_wml');
  const el = await import('@docx4j/generated-objects-ts/el/org_docx4j_wml');
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const viaFactory = createPElement(createP({ content: [createRElement(createR({ content: [createRT(createText({ value: 'Hello' }))] }))] }));
  const viaEl = el.p({ content: [el.r({ content: [el.t({ value: 'Hello' })] })] });
  const literal = { name: { namespaceURI: W, localPart: 'p' }, value: { content: [{ name: { namespaceURI: W, localPart: 'r' }, value: { content: [{ name: { namespaceURI: W, localPart: 't' }, value: { value: 'Hello' } }] } }] } };
  const expected = await marshalString(literal);
  assert.equal(await marshalString(viaFactory), expected);
  assert.equal(await marshalString(viaEl), expected);
  assert.equal(viaFactory.value.TYPE_NAME, 'org_docx4j_wml.P');
  assert.equal(viaEl.value.TYPE_NAME, 'org_docx4j_wml.P', 'el.p sets TYPE_NAME on a literal');
  assert.equal(viaEl.value.content[0].value.content[0].value.TYPE_NAME, 'org_docx4j_wml.Text');
  assert.equal(el.sdt({}).value.TYPE_NAME, undefined, 'el.sdt has four types by scope and leaves TYPE_NAME alone');
  assert.equal(el.sdt({}).name.localPart, 'sdt');
  assert.equal(createSdtPrAliasElement(createSdtPrAlias({ val: 'x' })).value.TYPE_NAME, 'org_docx4j_wml.SdtPr.Alias');
  assert.equal(typeof el.object, 'function', 'a reserved-word element name is exported with `as`');
  assert.equal(el.r({}).name.namespaceURI, W, 'el.r is w:r; m:r (a foreign namespace declared in WML scopes) is not in el');
  console.log('factories: ObjectFactory names, TYPE_NAME and marshalling agree with literals');
}

// CR-001 section 7: every prefix mc:Ignorable names is declared on the root (docx4j's
// McIgnorableNamespaceDeclarator). Word and Excel repair a file where one is not; found by an
// @docx4j/core-ts Excel run over xl/workbook.xml, whose xr2, xr6 and xr10 nothing in the tree uses.
const SML = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const declarationsOf = (xml) => {
  const root = xml.slice(0, xml.indexOf('>') + 1);
  const declared = [...root.matchAll(/xmlns:([a-z0-9]+)=/g)].map((m) => m[1]);
  const ignorable = (root.match(/mc:Ignorable="([^"]*)"/) || [, ''])[1].split(/\s+/).filter(Boolean);
  return { declared, ignorable, undeclared: ignorable.filter((p) => !declared.includes(p)) };
};
const workbook = `<workbook xmlns="${SML}" xmlns:mc="${MC}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:xr6="http://schemas.microsoft.com/office/spreadsheetml/2016/revision6" xmlns:xr10="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10" xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2" mc:Ignorable="x15 xr xr6 xr10 xr2"><sheets><sheet name="S1" sheetId="1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></sheets></workbook>`;
const workbookOut = declarationsOf(await marshalString(await unmarshalString(workbook)));
assert.deepEqual(workbookOut.undeclared, [], 'every mc:Ignorable prefix is declared (xr2, xr6, xr10 are not used by the tree)');
assert.ok(['xr2', 'xr6', 'xr10'].every((p) => workbookOut.declared.includes(p)), 'the revision prefixes are declared from NAMESPACE_PREFIXES');
const wordOut = declarationsOf(await marshalString(await unmarshalString(
  `<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="${MC}" mc:Ignorable="w14 w15"><w:body><w:p/></w:body></w:document>`)));
assert.deepEqual(wordOut.undeclared, [], 'w15 is declared although nothing uses it');
assert.deepEqual(wordOut.ignorable, ['w14', 'w15']);
const unknownOut = declarationsOf(await marshalString(await unmarshalString(
  `<w:document xmlns:w="${W}" xmlns:mc="${MC}" mc:Ignorable="w14 zz"><w:body><w:p/></w:body></w:document>`)));
assert.deepEqual(unknownOut.ignorable, ['w14'], 'a prefix no table entry resolves is dropped from mc:Ignorable');
assert.deepEqual(unknownOut.undeclared, []);
// An mc:Choice's Requires names prefixes too, declared whether or not its branch uses them: Word's
// chartex Choice says Requires="cx1" (2015/9/8) over content in cx (2014), and with nothing in cx1
// its declaration was stripped, leaving a Requires no reader resolves (core-ts, once its CR-010
// phase 4 kept branches by default, 2026-10-19; docx4j CR-049 declares the same).
{
  const CX1 = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex';
  const kept = (requires, declaration) => unmarshalString(`<w:document xmlns:w="${W}" xmlns:mc="${MC}"><w:body><w:p><w:r><mc:AlternateContent>`
    + `<mc:Choice ${declaration} Requires="${requires}"><w:drawing/></mc:Choice><mc:Fallback><w:t>chart</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p></w:body></w:document>`);
  const choiceXml = await marshalString(await kept('cx1', `xmlns:cx1="${CX1}"`));
  assert.ok(declarationsOf(choiceXml).declared.includes('cx1'), 'a Requires prefix nothing in its branch uses is declared on the root');
  assert.match(choiceXml, new RegExp(`xmlns:cx1="${CX1}"`), 'as NAMESPACE_PREFIXES has it');
  const warn = console.warn, warned = [];
  console.warn = (message) => warned.push(message);
  const fromSource = await marshalString(await kept('zz', 'xmlns:zz="urn:zz"'));
  assert.match(fromSource, /xmlns:zz="urn:zz"/, 'CR-011: a Requires prefix only the source declared is declared from the source');
  assert.equal(warned.length, 0);
  const unknownChoice = await marshalString(await kept('zz', '')).finally(() => { console.warn = warn; });
  assert.match(unknownChoice, /Requires="zz"/, 'a Requires prefix nothing resolves is kept, since dropping it would change the branch a reader takes');
  assert.match(warned.join('\n'), /Requires names zz/, 'and warned about');
}

// CR-011: a prefix only the source bound - one NAMESPACE_PREFIXES and the aliases cannot give, or
// give for another namespace - is recorded at unmarshal, on the Choice's own object (so it travels
// wherever an edit moves the Choice) and on the part root (for mc:Ignorable), and declared from
// that record before the table. The editor's fixture, docx4j's extraction-probe.docx (declared on
// mc:AlternateContent; shape2010 a second prefix for wps) and core-ts's insertOoxml are the cases.
// CR-012: a Requires prefix so declared goes on its mc:Choice, ahead of Requires, as Word writes it,
// unless the root already declares that binding; an mc:Ignorable prefix stays on the root. A
// Choice's own mc:Ignorable and mc:MustUnderstand follow its Requires (docx4j CR-052's D1 (b)).
{
  const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
  const { wml } = await import('../dist/builders/wml.mjs');
  const ac = (declaration = 'xmlns:zz9="urn:zz9"', requires = 'zz9') => `<mc:AlternateContent ${declaration}><mc:Choice Requires="${requires}"><w:t>round</w:t></mc:Choice><mc:Fallback><w:t>flat</w:t></mc:Fallback></mc:AlternateContent>`;
  const documentXml = (body, rootDeclarations = '') => `<w:document xmlns:w="${W}" xmlns:mc="${MC}" ${rootDeclarations}><w:body>${body}</w:body></w:document>`;
  const declares = (xml, prefix = 'zz9', namespaceURI = 'urn:zz9') => xml.includes(`xmlns:${prefix}="${namespaceURI}"`);
  const onChoice = (xml, prefix = 'zz9', namespaceURI = 'urn:zz9') => new RegExp(`<mc:Choice [^>]*xmlns:${prefix}="${namespaceURI}"[^>]* Requires="`).test(xml);
  const onRoot = (xml, prefix = 'zz9', namespaceURI = 'urn:zz9') => xml.slice(0, xml.indexOf('>')).includes(`xmlns:${prefix}="${namespaceURI}"`);
  const warn = console.warn, warned = [];
  console.warn = (message) => warned.push(String(message));
  try {
    const editors = await marshalString(await unmarshalString(documentXml(`<w:p><w:r>${ac('')}</w:r></w:p>`, 'xmlns:zz9="urn:zz9" mc:Ignorable="zz9"')));
    assert.ok(onRoot(editors) && /mc:Ignorable="zz9"/.test(editors), 'declared on the root: mc:Ignorable keeps zz9 and the Requires resolves');
    assert.equal(editors.split('xmlns:zz9=').length, 2, 'and the Choice doesn\'t repeat the root\'s binding');
    const rootOnly = await marshalString(await unmarshalString(documentXml(`<w:p><w:r>${ac('')}</w:r></w:p>`, 'xmlns:zz9="urn:zz9"')));
    assert.ok(onChoice(rootOnly) && !onRoot(rootOnly), 'a root declaration mc:Ignorable doesn\'t name moves to the Choice');
    const probe = await marshalString(await unmarshalString(documentXml(`<w:p><w:r>${ac()}</w:r><w:r>${ac(`xmlns:shape2010="${WPS}"`, 'shape2010')}</w:r></w:p>`)));
    assert.ok(onChoice(probe) && onChoice(probe, 'shape2010', WPS), 'declared on mc:AlternateContent, and a second prefix for a namespace the table knows: each on its Choice');
    assert.ok(!onRoot(probe) && !onRoot(probe, 'shape2010', WPS), 'not on the root');
    assert.equal(warned.length, 0, 'none of that warns');

    // Moved in from another source: a paragraph of another unmarshalled tree, and a wml() fragment.
    const destination = await unmarshalString(documentXml('<w:p/>'));
    const source = await unmarshalString(documentXml(`<w:p><w:r>${ac()}</w:r></w:p>`));
    const moved = source.value.body.content[0];
    destination.value.body.content.push(moved);
    const [fragment] = await wml(`<w:p xmlns:shape2010="${WPS}"><w:r>${ac('', 'shape2010')}</w:r></w:p>`);
    destination.value.body.content.push(fragment);
    const destinationXml = await marshalString(destination);
    assert.ok(onChoice(destinationXml) && onChoice(destinationXml, 'shape2010', WPS), 'the record travels with the Choice when content moves between trees');
    assert.ok(onChoice(await marshalString(moved)), 'a paragraph marshalled on its own declares what its Choice needs');
    const copied = await unmarshalString(documentXml('<w:p/>'));
    copied.value.body.content.push(deepCopy(moved, copied.value.body));
    assert.ok(onChoice(await marshalString(copied)), 'deepCopy carries the record');
    assert.match(await marshalString(deepCopy(await unmarshalString(documentXml('<w:p/>', 'xmlns:zz9="urn:zz9" mc:Ignorable="zz9"')))), /mc:Ignorable="zz9"/, 'and the root\'s');

    // A flat OPC part: its root's bindings and its Choices' are its own.
    const flat = `<pkg:package xmlns:pkg="${PKG}"><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>${documentXml(`<w:p><w:r>${ac()}</w:r></w:p>`)}</pkg:xmlData></pkg:part></pkg:package>`;
    const flatXml = await marshalPackage(await unmarshalPackage(flat));
    assert.ok(onChoice(flatXml) && !/<w:document[^>]*xmlns:zz9=/.test(flatXml), 'a flat OPC part declares zz9 on its Choice');

    // A table declaration kept only because a Requires names its prefix goes; the Choice declares the source's.
    const superseded = await marshalString(await unmarshalString(documentXml(`<w:p><w:r>${ac('xmlns:w14="urn:not-w14"', 'w14')}</w:r></w:p>`)));
    assert.ok(onChoice(superseded, 'w14', 'urn:not-w14') && !onRoot(superseded, 'w14', W14), 'the source\'s w14, since nothing in the tree uses w14');
    assert.equal(warned.length, 0);

    // The tree's w14 outside the Choice doesn't stop the Choice declaring the source's.
    const both = await marshalString(await unmarshalString(documentXml(`<w:p w14:paraId="00000001"><w:r>${ac('xmlns:w14="urn:not-w14"', 'w14')}</w:r></w:p>`, `xmlns:w14="${W14}"`)));
    assert.ok(onRoot(both, 'w14', W14) && onChoice(both, 'w14', 'urn:not-w14'), 'w14:paraId keeps the tree\'s w14, and the Choice keeps the source\'s');
    assert.equal(warned.length, 0);

    // A declaration the Choice's own content uses is never rebound; the source's other meaning is warned about.
    const clash = await marshalString(await unmarshalString(documentXml(`<w:p><w:r><mc:AlternateContent xmlns:w14="urn:not-w14"><mc:Choice Requires="w14"><w:p xmlns:w14="${W14}" w14:paraId="00000001"/></mc:Choice><mc:Fallback><w:t>flat</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>`)));
    assert.ok(/w14:paraId="00000001"/.test(clash) && onRoot(clash, 'w14', W14) && !onChoice(clash, 'w14', 'urn:not-w14'), 'the Choice\'s w14:paraId keeps the tree\'s w14');
    assert.equal(warned.length, 1);
    assert.match(warned.splice(0)[0], /source bound w14 to urn:not-w14, but the tree uses it/);

    // One prefix bound two ways in one part keeps both meanings, each on its Choice; one root's
    // mc:Ignorable and a Choice, too.
    const twoWays = await marshalString(await unmarshalString(documentXml(`<w:p><w:r>${ac('xmlns:zz9="urn:A"')}</w:r><w:r>${ac('xmlns:zz9="urn:B"')}</w:r></w:p>`)));
    assert.ok(onChoice(twoWays, 'zz9', 'urn:A') && onChoice(twoWays, 'zz9', 'urn:B'));
    const rootAndChoice = await marshalString(await unmarshalString(documentXml(`<w:p><w:r>${ac('xmlns:zz9="urn:B"')}</w:r></w:p>`, 'xmlns:zz9="urn:A" mc:Ignorable="zz9"')));
    assert.ok(onRoot(rootAndChoice, 'zz9', 'urn:A') && onChoice(rootAndChoice, 'zz9', 'urn:B'));
    assert.equal(warned.length, 0);

    // A Choice's own mc:Ignorable and mc:MustUnderstand, as Requires: docx4j's
    // aChoicesOwnIgnorableAndMustUnderstandAreDeclared, whose table prefixes go on the root.
    const own = `<w:p><w:r><mc:AlternateContent xmlns:zz9="urn:zz9" xmlns:wps="${WPS}" xmlns:w14="${W14}"><mc:Choice Requires="wps" mc:Ignorable="zz9" mc:MustUnderstand="w14"><w:t>round</w:t></mc:Choice><mc:Fallback><w:t>flat</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>`;
    const ownDocument = await unmarshalString(documentXml(own));
    const ownXml = await marshalString(ownDocument);
    assert.ok(onRoot(ownXml, 'wps', WPS) && onRoot(ownXml, 'w14', W14), 'the table\'s wps and w14 on the root');
    assert.match(ownXml, /<mc:Choice xmlns:zz9="urn:zz9" Requires="wps" mc:Ignorable="zz9" mc:MustUnderstand="w14">/, 'the source\'s zz9 on the Choice, ahead of its attributes, which keep their order');
    assert.ok(!onRoot(ownXml), 'not on the root');
    assert.ok(onChoice(await marshalString(ownDocument.value.body.content[0])), 'the record travels with the Choice');
    assert.equal(warned.length, 0);
    const unresolved = await marshalString(await unmarshalString(documentXml(`<w:p><w:r><mc:AlternateContent><mc:Choice Requires="w14" mc:Ignorable="w14 qq" mc:MustUnderstand="rr"><w:t>round</w:t></mc:Choice><mc:Fallback><w:t>flat</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>`
      + `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="w14" mc:Ignorable="qq"><w:t>round</w:t></mc:Choice><mc:Fallback><w:t>flat</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>`)));
    assert.match(unresolved, /mc:Ignorable="w14" mc:MustUnderstand="rr">/, 'a MustUnderstand prefix nothing resolves is kept, and an Ignorable one dropped from the Choice');
    assert.match(unresolved, /<mc:Choice Requires="w14">/, 'with its mc:Ignorable, where it named nothing else');
    assert.deepEqual(warned.splice(0), [
      'marshal: an mc:Choice\'s mc:MustUnderstand names rr, which no declaration or NAMESPACE_PREFIXES entry resolves; kept',
      'marshal: an mc:Choice\'s mc:Ignorable names qq, which no declaration or NAMESPACE_PREFIXES entry resolves; dropped']);

    // A caller's own onElement still sees every element, on both sides.
    const unmarshalled = [], marshalled = [];
    const reported = await unmarshalString(documentXml(`<w:p><w:r>${ac()}</w:r></w:p>`), { onElement: (element) => unmarshalled.push(element.localName) });
    assert.ok(onChoice(await marshalString(reported, { onElement: (element) => marshalled.push(element.localName) })));
    assert.deepEqual(unmarshalled, ['t', 'Choice', 't', 'Fallback', 'AlternateContent', 'r', 'p', 'body', 'document'], 'children first (jsonix-CR-008)');
    assert.deepEqual(marshalled, ['document', 'body', 'p', 'r', 'AlternateContent', 'Choice', 't', 'Fallback', 't']);
  } finally {
    console.warn = warn;
  }
}
console.log('CR-011, CR-012: prefixes only the source bound are declared from the source, a Requires prefix on its Choice (and its own mc:Ignorable and mc:MustUnderstand), wherever the content goes OK');

// CR-006: a prefix mc:Ignorable names that the table cannot produce, because its namespace is
// written as the default. Excel's slicer cache: x is the SpreadsheetML main namespace, which this
// package writes as the default, so the prefix is declared beside the default rather than the token
// dropped (docx4j's getPreDeclaredNamespaceUris2, its CR-024). Found by test/fidelity.mjs.
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XR10 = 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision10';
const slicerCacheXml = await marshalString(await unmarshalString(
  `<slicerCacheDefinition xmlns="${X14}" xmlns:mc="${MC}" mc:Ignorable="x xr10" xmlns:x="${SML}" xmlns:xr10="${XR10}" name="S" sourceName="R" xr10:uid="{1}"><pivotTables><pivotTable tabId="3" name="P"/></pivotTables><data><tabular pivotCacheId="1"><items count="0"/></tabular></data></slicerCacheDefinition>`));
const slicerCache = declarationsOf(slicerCacheXml);
assert.deepEqual(slicerCache.ignorable, ['x', 'xr10'], 'CR-006: the x token survives');
assert.deepEqual(slicerCache.undeclared, [], 'CR-006: and is declared');
assert.match(slicerCacheXml, new RegExp(`xmlns:x="${SML}"`), 'CR-006: x is declared as the SpreadsheetML main namespace');
// Excel writes that root's own namespace as the default; this package writes it with the table's
// prefix (CR-001), which is a prefix choice and not a difference in content.
assert.match(slicerCacheXml, /^<x14:slicerCacheDefinition /, "the root uses the table's prefix for x14");
assert.ok(!slicerCacheXml.slice(0, slicerCacheXml.indexOf('>')).includes(' xmlns='), 'and declares no default namespace');
assert.equal(IGNORABLE_PREFIX_ALIASES.x, SML, 'the alias table is exported, as NAMESPACE_PREFIXES is');

// CR-008: a part root that binds mc:Ignorable lists the Office extension namespaces its tree uses,
// by the prefix the call's table gives, after what it already lists. ECMA-376 Part 3 makes extension
// markup that is not declared ignorable an error for a reader that does not understand it; core-ts
// met it writing w16du:dateUtc, then in a caller's w15 content spliced in by insertOoxml.
{
  const W16DU = 'http://schemas.microsoft.com/office/word/2023/wordml/word16du';
  const X14AC = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';
  const X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
  const marshalled = async (xml, options) => marshalString(await unmarshalString(xml), options);
  const ins = '<w:ins w:id="1" w:author="A" w:date="2026-10-04T00:00:00Z" w16du:dateUtc="2026-10-04T00:00:00Z"><w:r><w:t>x</w:t></w:r></w:ins>';
  const datedXml = `<w:document xmlns:w="${W}" xmlns:w16du="${W16DU}"><w:body><w:p>${ins}</w:p></w:body></w:document>`;

  // Section 5's four. A document with no mc:Ignorable, as a created one has, whose w:ins carries dateUtc:
  const dated = await marshalled(datedXml);
  assert.deepEqual(declarationsOf(dated).ignorable, ['w16du'], 'CR-008: w16du:dateUtc lists w16du');
  assert.equal(declarations(dated).w16du, W16DU, 'CR-008: and declares it');
  // A loaded document keeps Word's ten, in order, and gains nothing it does not use.
  const WORD = 'w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14';
  const loaded = await marshalled(`<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:w16du="${W16DU}" xmlns:mc="${MC}" mc:Ignorable="${WORD}"><w:body><w:p w14:paraId="1">${ins}</w:p></w:body></w:document>`);
  assert.deepEqual(declarationsOf(loaded).ignorable, WORD.split(' '), 'CR-008: a loaded list is unioned, never replaced');
  // A root whose type binds no mc:Ignorable gains none: the schema does not admit it there.
  const paragraph = await marshalled(`<w:p xmlns:w="${W}" xmlns:w14="${W14}" xmlns:w16du="${W16DU}" w14:paraId="1">${ins}</w:p>`);
  assert.ok(!paragraph.includes('Ignorable'), 'CR-008: w:p binds no mc:Ignorable, so none is written');
  // The prefix is the call's table's. A SpreadsheetML part, whose main namespace is the default and
  // so has no prefix to list (CR-006), lists x14ac; the slicer cache above kept "x xr10" whole, and
  // its root's own x14 is not added. A per-call table's prefix is the one listed.
  const sheet = await marshalled(`<worksheet xmlns="${SML}" xmlns:x14ac="${X14AC}"><sheetData><row r="1" x14ac:dyDescent="0.25"/></sheetData></worksheet>`);
  assert.deepEqual(declarationsOf(sheet).ignorable, ['x14ac'], 'CR-008: x14ac:dyDescent lists x14ac');
  assert.equal(declarations(sheet).x14ac, X14AC);
  assert.equal(declarations(sheet)[''], SML, 'CR-008: and the default namespace is untouched');
  const renamed = await marshalString({ name: { namespaceURI: W, localPart: 'document' }, value: unwrap(await unmarshalString(datedXml)) },
    { namespacePrefixes: { ...NAMESPACE_PREFIXES, [W16DU]: 'du' } });
  assert.deepEqual(declarationsOf(renamed).ignorable, ['du'], "CR-008: the prefix listed is the call's table's");
  assert.equal(declarations(renamed).du, W16DU);

  // Section 8's two: content a caller brings in. A literal w:document (no TYPE_NAME, so the root's
  // type comes from its element name) whose content control was built from a fragment with a w15
  // element, as core-ts's insertOoxml splices one in:
  const { wml } = await import('@docx4j/generated-objects-ts/builders/wml');
  const control = await wml('<w:sdt><w:sdtPr><w15:appearance w15:val="tags"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>');
  const created = await marshalString({ name: { namespaceURI: W, localPart: 'document' }, value: { body: { content: control } } });
  assert.deepEqual(declarationsOf(created).ignorable, ['w15'], 'CR-008: a w15 element in w:sdtPr lists w15');
  assert.equal(declarations(created).w15, W15);
  // And a root that already lists w15, as core-ts's own declareIgnorable leaves it, is unchanged.
  const declared = await marshalled(`<w:document xmlns:w="${W}" xmlns:w15="${W15}" xmlns:mc="${MC}" mc:Ignorable="w14 w15"><w:body><w:sdt><w:sdtPr><w15:appearance w15:val="tags"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt></w:body></w:document>`);
  assert.deepEqual(declarationsOf(declared).ignorable, ['w14', 'w15'], 'CR-008: a list already naming w15 is unchanged');

  // Where Office does not list a namespace it uses, nor does this: in a branch whose mc:Choice
  // requires it (but in one requiring something else it counts), below an extension list's ext,
  // and as the root's own namespace (Excel's x15 timelines). w14:x is unknown to the model, so it is
  // held as a DOM node: the walk is over the marshalled DOM, and wildcard content counts like typed.
  const branch = (requires) => marshalled(`<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="${MC}"><w:body><w:p><w:r><mc:AlternateContent><mc:Choice Requires="${requires}"><w14:x/></mc:Choice><mc:Fallback><w:t>a</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p></w:body></w:document>`);
  assert.deepEqual(declarationsOf(await branch('w14')).ignorable, [], 'CR-008: not inside an mc:Choice that requires it');
  assert.deepEqual(declarationsOf(await branch('wps')).ignorable, ['w14'], 'CR-008: but inside one requiring another namespace');
  const styles = await marshalled(`<styleSheet xmlns="${SML}"><extLst><ext uri="{9260A510-F301-46a8-8635-F512D64BE5F5}" xmlns:x15="${X15}"><x15:timelineStyles defaultTimelineStyle="TimeSlicerStyleLight1"/></ext></extLst></styleSheet>`);
  assert.ok(!styles.includes('Ignorable'), 'CR-008: not below an extension list\'s ext');
  const timelines = await marshalled(`<timelines xmlns="${X15}"><timeline name="Date" cache="C" caption="Date" level="2" selectionLevel="2" scrollPosition="2026-05-19T00:00:00"/></timelines>`);
  assert.ok(!timelines.includes('Ignorable'), "CR-008: not the root's own namespace");

  assert.ok(Object.isFrozen(IGNORABLE_EXTENSION_NAMESPACES) && IGNORABLE_EXTENSION_NAMESPACES.includes(W16DU), 'the table is exported');
  console.log('CR-008: extension namespaces a part root uses are listed in its mc:Ignorable OK');
}

// CR-002: builders/wml. Fragments wrapped in the container docx4j would use, text sugar over el,
// the run mapping shared with core-ts's Font view, and traversal.
{
  const { wml, wmlOne, p, r, t, br, tab, tbl, tr, tc, inlinePicture, rPrToElements, rPrFromElements, walkAll, mcBranchOf, sdt, W15_NAMESPACE, sdtPr, nextSdtId, sdtProperty, sdtKindOf, textOf, runItemsOf, walk, find, linkParents, applyRunOptions, readRunOptions } = await import('@docx4j/generated-objects-ts/builders/wml');
  const el = await import('@docx4j/generated-objects-ts/el/org_docx4j_wml');
  const types = (elements) => elements.map((e) => e.value.TYPE_NAME);
  const names = (elements) => elements.map((e) => e.name.localPart);
  // Each wrapper row: the fragment's elements come back typed, in order, PARENT linked below the top level.
  const blocks = await wml('<w:p><w:r><w:t>a</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>');
  assert.deepEqual(types(blocks), ['org_docx4j_wml.P', 'org_docx4j_wml.Tbl']);
  assert.deepEqual(names(blocks), ['p', 'tbl']);
  assert.equal(blocks[0].value.PARENT.TYPE_NAME, 'org_docx4j_wml.Body', 'the top-level PARENT is the throw-away wrapper');
  assert.equal(blocks[0].value.content[0].value.PARENT, blocks[0].value, 'PARENT linked below the top level');
  assert.deepEqual(types(await wml('<w:r><w:t>a</w:t></w:r><w:hyperlink r:id="rId1"><w:r><w:t>b</w:t></w:r></w:hyperlink>')), ['org_docx4j_wml.R', 'org_docx4j_wml.P.Hyperlink']);
  assert.deepEqual(types(await wml('<w:tr><w:tc><w:p/></w:tc></w:tr>')), ['org_docx4j_wml.Tr']);
  assert.deepEqual(types(await wml('<w:tc><w:p/></w:tc>')), ['org_docx4j_wml.Tc']);
  assert.deepEqual(types(await wml('<w:t>a</w:t><w:br/><w:tab/>')), ['org_docx4j_wml.Text', 'org_docx4j_wml.Br', 'org_docx4j_wml.R.Tab']);
  assert.deepEqual(types(await wml('<w:document><w:body><w:p/></w:body></w:document>')), ['org_docx4j_wml.Document'], 'a global element is unmarshalled as it is');
  assert.deepEqual(types(await wml('<w:bookmarkStart w:id="0" w:name="x"/>')), ['org_docx4j_wml.CTBookmark'], 'the same type at both levels: w:body');
  const [withId] = await wml('<w:p w14:paraId="1A2B3C4D"><w:r><w:t xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">x</w:t></w:r></w:p>');
  assert.equal(withId.value.paraId, '1A2B3C4D', 'the standard prefixes are declared for the fragment');
  assert.equal(withId.value.content[0].value.content[0].value.TYPE_NAME, 'org_docx4j_wml.Text', 'a declaration inside the fragment wins');
  await assert.rejects(wmlOne('<w:p/><w:p/>'), /Expected one element, found 2/);
  await assert.rejects(wml('<w:p><w:r></w:p>'), /mismatch/, 'malformed XML throws the parser\'s error');
  await assert.rejects(wml('<w:bogus/>'), /not known in this context/, 'an unknown element throws the runtime\'s error');
  // The content control inference: the wrapper decides the type there (a run-level w:sdt unmarshals under w:body, as SdtBlock).
  assert.deepEqual(types(await wml('<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>')), ['org_docx4j_wml.SdtRun']);
  assert.deepEqual(types(await wml('<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>', { wrapper: 'body' })), ['org_docx4j_wml.SdtBlock'], 'wrapper overrides the inference');
  const [nestedBlock] = await wml('<w:sdt><w:sdtContent><w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt></w:sdtContent></w:sdt>');
  assert.deepEqual([nestedBlock.value.TYPE_NAME, nestedBlock.value.sdtContent.content[0].value.TYPE_NAME], ['org_docx4j_wml.SdtBlock', 'org_docx4j_wml.SdtBlock'], 'nested: decided by the first decisive descendant');
  const [nestedRun] = await wml('<w:sdt><w:sdtContent><w:sdt><w:sdtContent><w:r/></w:sdtContent></w:sdt></w:sdtContent></w:sdt>');
  assert.deepEqual([nestedRun.value.TYPE_NAME, nestedRun.value.sdtContent.content[0].value.TYPE_NAME], ['org_docx4j_wml.SdtRun', 'org_docx4j_wml.SdtRun']);
  assert.deepEqual(types(await wml('<w:sdt><w:sdtContent><w:bookmarkStart w:id="0" w:name="x"/><w:r/></w:sdtContent></w:sdt>')), ['org_docx4j_wml.SdtRun'], 'a bookmark before the run is not decisive');
  assert.deepEqual(types(await wml('<w:sdt><w:sdtContent><w:tr><w:tc><w:p/></w:tc></w:tr></w:sdtContent></w:sdt>')), ['org_docx4j_wml.CTSdtRow'], 'a row control');
  assert.deepEqual(types(await wml('<w:sdt><w:sdtContent/></w:sdt>')), ['org_docx4j_wml.SdtBlock'], 'nothing decisive: body');
  assert.deepEqual(types(await wml('<w:sdt><w:sdtPr><w:alias w:val="x"/></w:sdtPr></w:sdt>')), ['org_docx4j_wml.SdtBlock']);
  assert.deepEqual(types(await wml('<w:customXml w:element="x"><w:r/></w:customXml>')), ['org_docx4j_wml.CTCustomXmlRun']);
  // The tagged form: a typed value marshals in place, text is escaped, wml.raw is verbatim.
  const [tagged] = await wml`<w:p>${r('bold', { bold: true })}${'<&>'}${wml.raw('<w:r><w:t>raw</w:t></w:r>')}</w:p>`;
  assert.equal(await marshalString(tagged), `<w:p xmlns:w="${W}"><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>bold</w:t></w:r><w:r><w:t>raw</w:t></w:r></w:p>`);
  assert.equal((await wmlOne`<w:p>${[r('a'), r('b')]}</w:p>`).value.content.length, 2, 'an array interpolates item by item');
  let hooked;
  await wml('<w:p/>', { preprocess: (doc) => { hooked = doc.documentElement.localName; } });
  assert.equal(hooked, 'body', 'preprocess sees the wrapped DOM before unmarshalling');
  // Text sugar.
  assert.deepEqual([t(' a').value.space, t('a ').value.space, t('a  b').value.space, t('a b').value.space], ['preserve', 'preserve', 'preserve', undefined]);
  assert.deepEqual(names(r('a\tb\nc').value.content), ['t', 'tab', 't', 'br', 't']);
  assert.equal(br('page').value.type, 'page');
  assert.equal(br().value.type, undefined);
  assert.equal(tab().value.TYPE_NAME, 'org_docx4j_wml.R.Tab');
  assert.equal(await marshalString(p('Hi', { style: 'Heading1', bold: true, runStyle: 'Strong' })),
    `<w:p xmlns:w="${W}"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Strong"/><w:b/><w:bCs/></w:rPr><w:t>Hi</w:t></w:r></w:p>`);
  assert.equal(p([r('a'), r('b')]).value.content.length, 2);
  assert.equal(p('x', { bold: false }).value.content[0].value.rPr, undefined, 'no empty w:rPr');
  const grid = tbl([['a', 'b'], ['c']], { widths: [1000, 2000], style: 'TableGrid' });
  assert.deepEqual(grid.value.tblGrid.gridCol.map((g) => g.w), [1000, 2000]);
  assert.equal(grid.value.tblPr.tblStyle.val, 'TableGrid');
  assert.equal(grid.value.content[1].value.content.length, 2, 'a short row is padded with empty cells');
  assert.deepEqual(tbl([['a', 'b', 'c']]).value.tblGrid.gridCol.map((g) => g.w), [3008, 3008, 3010], 'equal columns sum to the table width');
  assert.doesNotMatch(await marshalString(el.body({ content: [tbl([['x']])] })), /xsi:type/);
  const [rich] = await wml('<w:p><w:r><w:t xml:space="preserve">a </w:t><w:tab/></w:r><w:hyperlink><w:r><w:t>b</w:t></w:r></w:hyperlink><w:del><w:r><w:delText>X</w:delText></w:r></w:del><w:ins><w:r><w:t>c</w:t></w:r></w:ins><w:sdt><w:sdtContent><w:r><w:br/><w:t>d</w:t><w:sym w:font="Wingdings" w:char="F0FC"/></w:r></w:sdtContent></w:sdt></w:p>');
  assert.equal(textOf(rich), 'a \tbc\nd', 'textOf: t, tab, br, sym; hyperlink, ins and sdt read; del skipped');
  assert.equal(textOf(rich.value.content[0]), 'a \t', 'textOf a run');
  assert.equal(textOf(doc.body), 'Hello, generated-objects-ts\ncell ', 'textOf a body: paragraphs and table cells joined with \\n');
  assert.equal(textOf(element), textOf(doc.body), 'textOf a document element');
  assert.equal(textOf(tbl([['a', 'b'], ['c', 'd']])), 'a\nb\nc\nd');
  // The run mapping (moved from core-ts): the round trip, removals, the throw, the defaults, and r() using it.
  const full = { bold: true, italic: true, underline: true, strikeThrough: true, doubleStrikeThrough: true, subscript: true, superscript: false, name: 'Arial', size: 11.5, color: '#ff0000', highlightColor: '#FFFF00', style: 'Strong' };
  const rPr = applyRunOptions({}, full);
  assert.deepEqual(rPr, { b: {}, bCs: {}, i: {}, iCs: {}, u: { val: 'single' }, strike: {}, dstrike: {}, vertAlign: { val: 'subscript' }, rFonts: { ascii: 'Arial', hAnsi: 'Arial' }, sz: { val: 23 }, szCs: { val: 23 }, color: { val: 'FF0000' }, highlight: { val: 'yellow' }, rStyle: { val: 'Strong' } });
  assert.deepEqual(readRunOptions(rPr), { ...full, underline: 'Single', color: '#FF0000' });
  assert.equal(readRunOptions(applyRunOptions({}, { underline: 'Double' })).underline, 'Double');
  assert.equal(readRunOptions(applyRunOptions({}, { underline: false })).underline, 'None');
  assert.equal(applyRunOptions({}, { color: 'auto' }).color.val, 'auto');
  assert.deepEqual(applyRunOptions(applyRunOptions({}, { bold: true, underline: 'Double', name: 'A', color: 'auto', highlightColor: 'yellow', style: 'S' }), { bold: false, underline: 'None', name: '', color: '', highlightColor: null, style: '' }), {}, 'each removal value deletes its property');
  assert.throws(() => applyRunOptions({}, { highlightColor: 'darkYellow' }), /Not a highlight colour/);
  assert.deepEqual(readRunOptions(undefined), { bold: false, italic: false, underline: 'None', strikeThrough: false, doubleStrikeThrough: false, subscript: false, superscript: false, name: '', size: 0, color: '', highlightColor: null, style: '' });
  assert.deepEqual({ ...r('x', { bold: true, size: 12 }).value.rPr, TYPE_NAME: undefined }, { ...applyRunOptions({}, { bold: true, size: 12 }), TYPE_NAME: undefined }, 'r() writes w:rPr through applyRunOptions');
  // Traversal.
  const [para] = await wml('<w:p><w:r><w:t>a</w:t></w:r><w:r><w:t>b</w:t></w:r></w:p>');
  const seen = [];
  walk(para, (v, parent, key) => { seen.push(`${v.TYPE_NAME}@${key}`); if (v.TYPE_NAME === 'org_docx4j_wml.R' && key === 0) return false; });
  assert.deepEqual(seen, ['org_docx4j_wml.P@', 'org_docx4j_wml.R@0', 'org_docx4j_wml.R@1', 'org_docx4j_wml.Text@0'], 'walk: typed objects with their key; false skips the subtree');
  assert.equal(find(para, 'org_docx4j_wml.Text').length, 2);
  const built = p('x', { bold: true });
  assert.equal(built.value.content[0].value.PARENT, undefined, 'el builders do not link parents');
  linkParents(built, undefined);
  const builtRun = built.value.content[0].value;
  assert.equal(builtRun.PARENT, built.value);
  assert.equal(builtRun.rPr.PARENT, builtRun);
  assert.deepEqual(Object.getOwnPropertyDescriptor(builtRun, 'PARENT'), { value: built.value, writable: true, enumerable: false, configurable: true }, 'PARENT as the unmarshaller defines it');
  assert.equal(find(built, 'org_docx4j_wml.Text').length, 1, 'find from the parent after linking');
  const domSeen = [];
  walk(pkgElement, (v) => { domSeen.push(v.nodeType === undefined ? 'typed' : 'DOM'); });
  assert.ok(domSeen.length > 0 && !domSeen.includes('DOM'), 'walk does not enter DOM nodes');
  // CR-003 section 3.4: run lists live under three property names; w:moveTo is the document's text, w:moveFrom is not.
  const [moved] = await wml('<w:p><w:r><w:t xml:space="preserve">kept </w:t></w:r><w:moveTo w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>moved</w:t></w:r></w:moveTo><w:moveFrom w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>gone</w:t></w:r></w:moveFrom><w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t xml:space="preserve"> inserted</w:t></w:r></w:ins></w:p>');
  assert.equal(textOf(moved), 'kept moved inserted', 'textOf reads w:moveTo (accOrBarOrBox) and skips w:moveFrom');
  const [moveTo, moveFrom, ins] = moved.value.content.slice(1);
  assert.equal(runItemsOf(moveTo.value).length, 1, 'runItemsOf: w:moveTo keeps its runs under accOrBarOrBox');
  assert.equal(runItemsOf(moveFrom.value).length, 1, 'runItemsOf: w:moveFrom too');
  assert.equal(runItemsOf(ins.value).length, 1, 'runItemsOf: w:ins keeps its runs under customXmlOrSmartTagOrSdt');
  assert.equal(runItemsOf(moved.value)[0].name.localPart, 'r', 'runItemsOf: a paragraph uses content');
  const [sdtRun] = await wml('<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent><w:r><w:t>in a control</w:t></w:r></w:sdtContent></w:sdt>', { wrapper: 'p' });
  assert.equal(runItemsOf(sdtRun.value).length, 1, 'runItemsOf: a run-level content control reads through sdtContent');
  assert.equal(runItemsOf({}), undefined, 'runItemsOf: no run list');
  // CR-003 section 3.1: content controls in the four forms, their kind elements, and the readers.
  const blockSdt = sdt([p('inside')], { kind: 'PlainText', tag: 'a-tag', title: 'A title', id: 7 });
  assert.equal(blockSdt.value.TYPE_NAME, 'org_docx4j_wml.SdtBlock', 'paragraph content gives the block form');
  assert.equal(blockSdt.value.sdtContent.TYPE_NAME, 'org_docx4j_wml.SdtContentBlock');
  assert.equal(await marshalString(blockSdt),
    `<w:sdt xmlns:w="${W}"><w:sdtPr><w:alias w:val="A title"/><w:tag w:val="a-tag"/><w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>inside</w:t></w:r></w:p></w:sdtContent></w:sdt>`,
    'w:sdtPr writes alias, tag, id then the kind element');
  assert.equal(sdt([r('x')], { id: 1 }).value.TYPE_NAME, 'org_docx4j_wml.SdtRun', 'a run gives the run form');
  const [aRow] = await wml('<w:tr><w:tc><w:p/></w:tc></w:tr>');
  assert.equal(sdt([aRow], { id: 1 }).value.TYPE_NAME, 'org_docx4j_wml.CTSdtRow', 'a w:tr gives the row form');
  const [aCell] = await wml('<w:tc><w:p/></w:tc>');
  assert.equal(sdt([aCell], { id: 1 }).value.TYPE_NAME, 'org_docx4j_wml.CTSdtCell', 'a w:tc gives the cell form');
  const [bookmark] = await wml('<w:bookmarkStart w:id="1" w:name="b"/>');
  assert.equal(sdt([bookmark], { id: 1 }).value.TYPE_NAME, 'org_docx4j_wml.SdtBlock', 'a bookmark, the same at both levels, infers block');
  assert.equal(sdt([bookmark], { id: 1, form: 'run' }).value.TYPE_NAME, 'org_docx4j_wml.SdtRun', 'form overrides the inference');
  assert.throws(() => sdt([r('x')], { id: 1, form: 'block' }), TypeError, 'but not into content the form never admits (CR-017)');
  assert.throws(() => sdt([r('x')], { kind: 'RepeatingSection' }), /block-level control/);
  const checkbox = sdt([r('x')], { kind: 'CheckBox', id: 2 });
  assert.equal(sdtProperty(checkbox.value.sdtPr, 'checkbox', W14).value.checked.val, false, 'w14:checked is a boolean since 0.1.3');
  assert.equal(sdtKindOf(checkbox.value.sdtPr), 'CheckBox');
  assert.equal(sdtKindOf(sdt([p('x')], { id: 3 }).value.sdtPr), 'RichText', 'an untyped control is rich text');
  for (const kind of ['PlainText', 'Picture', 'BuildingBlockGallery', 'ComboBox', 'DropDownList', 'DatePicker', 'RepeatingSection', 'RepeatingSectionItem', 'Group', 'Citation', 'Bibliography', 'Equation']) {
    assert.equal(sdtKindOf(sdtPr({ kind })), kind, `sdtKindOf round trip: ${kind}`);
  }
  assert.equal(sdtProperty(blockSdt.value.sdtPr, 'tag').value.val, 'a-tag');
  assert.equal(sdtProperty(blockSdt.value.sdtPr, 'nope'), undefined);
  // Word writes a repeating section's binding as w15:dataBinding, so sdtProperty takes a list or '*'.
  const [boundSdt] = await wml('<w:sdt><w:sdtPr><w:id w:val="9"/><w15:dataBinding w:xpath="/root[1]/a[1]" w:storeItemID="{GUID}"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>');
  const boundPr = boundSdt.value.sdtPr;
  assert.equal(sdtProperty(boundPr, 'dataBinding'), undefined, 'the wml default does not see the w15 twin');
  assert.equal(sdtProperty(boundPr, 'dataBinding', W15_NAMESPACE)?.value.xpath, '/root[1]/a[1]');
  assert.equal(sdtProperty(boundPr, 'dataBinding', [W, W15_NAMESPACE])?.value.storeItemID, '{GUID}', 'an array looks in both');
  assert.equal(sdtProperty(boundPr, 'dataBinding', '*')?.value.xpath, '/root[1]/a[1]', "'*' is any namespace");
  assert.ok(nextSdtId(blockSdt) !== 7 && Number.isInteger(nextSdtId(blockSdt)), 'nextSdtId avoids the ids in the tree');
  assert.equal(textOf(blockSdt), 'inside', 'textOf reads a control built by sdt');

  // CR-003 sections 3.2 and 3.3: rows and cells (tbl rebuilt over them), and the inline picture
  // docx4j's createImageInline writes. Attributes are emitted sorted by name (see "What the
  // declarations promise"). A standalone w:tc / w:tbl / w:drawing root carried xsi:type until
  // CR-009 declared them globally; now it marshals as docx4j's root classes do, without one.
  assert.equal(await marshalString(tc('a', { width: 1000 })),
    `<w:tc xmlns:w="${W}"><w:tcPr><w:tcW w:type="dxa" w:w="1000"/></w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>`);
  assert.equal(await marshalString(tc([])),
    `<w:tc xmlns:w="${W}"><w:p/></w:tc>`,
    'an empty cell still gets the w:p Word requires, and nothing else');
  assert.equal(await marshalString(tr(['a', 'b'], { widths: [100, 200] })),
    `<w:tr xmlns:w="${W}"><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="100"/></w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="200"/></w:tcPr><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr>`);
  assert.equal(textOf(tr([tc('x'), 'y'])), 'x\ny', 'tr takes built cells and strings');
  assert.match(await marshalString(tbl([['Item', 'Qty'], ['Widget', '3']], { style: 'TableGrid' })),
    /<w:tblPr><w:tblStyle w:val="TableGrid"\/><w:tblW w:type="dxa" w:w="9026"\/><\/w:tblPr><w:tblGrid><w:gridCol w:w="4513"\/><w:gridCol w:w="4513"\/><\/w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="4513"\/>/,
    'tbl over tr/tc writes the grid it always did');

  const picture = inlinePicture('rId9', { cx: 914400, cy: 457200, id: 3, name: 'image1.png', descr: 'alt', title: 'Title' });
  const pictureXml = await marshalString(picture);
  assert.match(pictureXml, /<wp:inline distB="0" distL="0" distR="0" distT="0"><wp:extent cx="914400" cy="457200"\/>/);
  assert.match(pictureXml, /<wp:docPr descr="alt" id="3" name="image1.png" title="Title"\/>/, 'docPr carries descr and the title docx4j CR-018 added');
  assert.match(pictureXml, /<a:graphicFrameLocks noChangeAspect="true"\/>/);
  assert.match(pictureXml, /<a:graphicData uri="http:\/\/schemas.openxmlformats.org\/drawingml\/2006\/picture"><pic:pic>/);
  assert.match(pictureXml, /<a:blip r:embed="rId9"\/><a:stretch><a:fillRect\/><\/a:stretch>/);
  assert.match(pictureXml, /<a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom>/);
  assert.equal(find(picture, 'org_docx4j_dml_picture.Pic').length, 1, 'the pic is reachable by TYPE_NAME');
  assert.equal(picture.value.anchorOrInline[0].docPr.PARENT, picture.value.anchorOrInline[0], 'inlinePicture links PARENT');

  // CR-003 section 2 and 3.5: deepCopyAs for w:pPrChange, and w:rPr as the EG_RPrBase element list.
  const [styled] = await wml('<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/><w:rPr><w:b/></w:rPr></w:pPr></w:p>');
  const asBase = await deepCopyAs(styled.value.pPr, 'org_docx4j_wml.PPrBase');
  assert.equal(asBase.TYPE_NAME, 'org_docx4j_wml.PPrBase');
  assert.deepEqual(Object.keys(asBase).filter((k) => k !== 'TYPE_NAME'), ['pStyle', 'jc'], 'properties PPrBase does not declare are dropped');
  assert.ok(styled.value.pPr.rPr, 'the original is untouched');
  styled.value.pPr.pPrChange = { id: 1, author: 'A', pPr: asBase };
  const changed = await marshalString(styled);
  assert.match(changed, /<w:pPrChange w:id="1" w:author="A"><w:pPr><w:pStyle w:val="Heading1"\/><w:jc w:val="center"\/><\/w:pPr><\/w:pPrChange>/, 'no xsi:type, as Word writes it');
  await assert.rejects(deepCopyAs(styled.value.pPr, 'org_docx4j_wml.RPr'), /not org_docx4j_wml.PPr or one of its base types/);
  // core-ts records a w:pPrChange inside synchronous Office JS-shaped setters, so both forms exist.
  const syncCopy = deepCopyAsSync(styled.value.pPr, 'org_docx4j_wml.PPrBase');
  assert.deepEqual(Object.keys(syncCopy), Object.keys(asBase), 'deepCopyAsSync agrees with the async form');
  assert.throws(() => deepCopyAsSync(styled.value.pPr, 'org_docx4j_wml.RPr'), /not org_docx4j_wml.PPr or one of its base types/);
  assert.ok(getContextSync(), 'the context is built by now');

  const [rich2] = await wml('<w:r><w:rPr><w:rStyle w:val="Strong"/><w:b/><w:color w:val="FF0000"/><w:shadow/><w:u w:val="single"/><w14:glow w14:rad="1"><w14:srgbClr w14:val="FF0000"/></w14:glow><w14:shadow w14:blurRad="1"><w14:srgbClr w14:val="00FF00"/></w14:shadow><w14:ligatures w14:val="standard"/></w:rPr></w:r>', { wrapper: 'p' });
  const asElements = rPrToElements(rich2.value.rPr);
  assert.deepEqual(asElements.map((e) => (e.name.namespaceURI === W14 ? 'w14:' : '') + e.name.localPart),
    ['rStyle', 'b', 'shadow', 'color', 'u', 'w14:glow', 'w14:shadow', 'w14:ligatures'],
    'EG_RPrBase order, wml shadow before color, the w14 effects last');
  const backToRPr = rPrFromElements(asElements);
  assert.deepEqual(Object.keys(backToRPr).filter((k) => k !== 'TYPE_NAME' && k !== 'PARENT').sort(),
    ['b', 'color', 'glow', 'ligatures', 'rStyle', 'shadow', 'shadow14', 'u'], 'w14:shadow comes back as shadow14, not shadow');
  assert.equal(backToRPr.shadow14.blurRad, 1, 'the w14 effect keeps its value');
  assert.equal(rPrToElements(undefined).length, 0);
  assert.equal(rPrFromElements(undefined).TYPE_NAME, 'org_docx4j_wml.RPr');

  // CR-003 section 3.6: walkAll enters the DOM an xs:any property holds.
  const domSeenAll = [];
  walkAll(pkgElement, () => {}, (node) => { if (node.getAttribute && node.getAttribute('w:val')) domSeenAll.push(node.nodeName); });
  const typedSeen = [];
  walkAll(pkgElement, (v) => { typedSeen.push(v); }, () => {});
  assert.ok(typedSeen.length > 0, 'walkAll visits typed objects like walk');

  // CR-003 section 3.8, as CR-021 has it: the mc:AlternateContent branch a reader takes.
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const alt = (branches) => `<w:p xmlns:w="${W}" xmlns:mc="${MC}" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:zz="urn:not-known"><w:r><w:t xml:space="preserve">a </w:t></w:r><mc:AlternateContent>${branches}</mc:AlternateContent></w:p>`;
  const paragraphOf = async (xml) => unwrap(await unmarshalString(xml));
  const choiceWps = '<mc:Choice Requires="wps"><w:r><w:t>wps</w:t></w:r></mc:Choice>';
  const choiceUnknown = '<mc:Choice Requires="zz"><w:r><w:t>unknown</w:t></w:r></mc:Choice>';
  const fallback = '<mc:Fallback><w:r><w:t>fallback</w:t></w:r></mc:Fallback>';
  assert.equal(textOf(await paragraphOf(alt(choiceUnknown + choiceWps + fallback))), 'a wps', 'rule 1: the first understood Choice');
  assert.equal(textOf(await paragraphOf(alt(choiceUnknown + fallback))), 'a fallback', 'rule 2: the Fallback when no Choice is understood');
  assert.equal(textOf(await paragraphOf(alt(choiceUnknown))), 'a ', 'rule 3: nothing understood and no Fallback selects nothing, as Word does (CR-021)');
  assert.equal(textOf(await paragraphOf(alt(''))), 'a ', 'rule 4: no branches, no text');
  const withBoth = await paragraphOf(alt(choiceUnknown + choiceWps + fallback));
  const ac = withBoth.content[1].value;
  assert.equal(mcBranchOf(ac).length, 1);
  assert.equal(textOf(mcBranchOf(ac)[0]), 'wps', 'mcBranchOf returns the branch items');
  assert.equal(textOf(mcBranchOf(ac, { understoodNamespaces: ['urn:not-known'] })[0]), 'unknown', 'a caller can say what it understands');
  assert.equal(textOf(mcBranchOf(ac, { understoodNamespaces: [] })[0]), 'fallback', 'nothing understood: the Fallback');
  assert.equal(mcBranchOf(undefined), undefined);

  console.log('builders/wml: fragments (content controls by first decisive descendant), tagged form, text sugar, run mapping, traversal OK');
}

// CR-009: the WordprocessingML elements docx4j declares as roots are declared globally by one more
// mapping, so a kept mc:Choice or mc:Fallback types its w:drawing and w:pict as docx4j's context does.
// CR-017 M7 adds nine that are not docx4j roots (list C), so a misplaced one reads typed.
{
  resetContext();
  const ctx = await getContext();
  const names = Object.keys(WML_GLOBAL_ELEMENTS);
  assert.equal(names.length, 71, 'CR-009 lists 61, CR-027 numFmt, and CR-017 M7 nine more');
  assert.deepEqual(names.slice(62), ['instrText', 'delInstrText', 'object', 'ruby', 'footnoteReference', 'endnoteReference', 'dir', 'bdo', 'subDoc'], "list C: CR-017 M7's nine, beyond docx4j's roots");
  const wmlGlobals = new Set(MODULES.org_docx4j_wml.elementInfos.filter((e) => !e.scope).map((e) => e.elementName.localPart ?? e.elementName));
  for (const [localPart, type] of Object.entries(WML_GLOBAL_ELEMENTS)) {
    const info = ctx.getElementInfo({ key: `{${W}}${localPart}` }, undefined);
    assert.equal(info?.typeInfo?.name, `org_docx4j_wml.${type}`, `w:${localPart} resolves globally to ${type}`);
    assert.ok(!wmlGlobals.has(localPart), `w:${localPart} is not declared globally by the generated module itself (a regeneration that does retires it here)`);
  }
  assert.ok(modulesFor('org_docx4j_wml').some((m) => m.name === 'org_docx4j_wml_globals'), 'modulesFor adds the globals to a closure holding wml');
  assert.ok(!modulesFor('org_docx4j_dml').some((m) => m.name === 'org_docx4j_wml_globals'), 'and not to one without it');
  const V = 'urn:schemas-microsoft-com:vml';
  const kept = await unmarshalString(`<w:p xmlns:w="${W}" xmlns:mc="${MC}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:v="${V}" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w14="${W14}"><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0"><wp:extent cx="1" cy="2"/></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shapetype id="_x0000_t202" w14:anchorId="7969C50B" o:spt="202" path="m,l,21600r21600,l21600,xe"/></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`);
  const ac = unwrap(kept).content[0].value.content[0].value;
  assert.equal(ac.choice[0].any[0].value.TYPE_NAME, 'org_docx4j_wml.Drawing', 'a kept Choice types its w:drawing');
  assert.equal(ac.fallback.any[0].value.TYPE_NAME, 'org_docx4j_wml.Pict', 'a kept Fallback types its w:pict');
  assert.equal(ac.fallback.any[0].value.anyAndAny[0].value.TYPE_NAME, 'org_docx4j_vml.CTShapetype', 'and the VML inside it');
  const written = await marshalString(kept);
  assert.match(written, /<w:drawing><wp:inline distT="0"><wp:extent cx="1" cy="2"\/><\/wp:inline><\/w:drawing>/, 'the Choice marshals whole');
  assert.match(written, /<v:shapetype [^>]*w14:anchorId="7969C50B"[^>]*o:spt="202"/, 'the Fallback keeps w14:anchorId (docx4j CR-048) and writes o:spt as read');
  assert.equal(unwrap(await unmarshalString(`<w:drawing xmlns:w="${W}"/>`)).TYPE_NAME, 'org_docx4j_wml.Drawing', 'each of the 62 is a valid root now, as docx4j\'s root classes are');
  console.log('CR-009: 62 WordprocessingML elements declared globally as docx4j roots them, and CR-017 M7\'s nine beyond them; kept mc branches typed as docx4j types them OK');
}

// docx4j CR-051 (xsd 1cff2cd5c): mc:AlternateContent is admitted in EG_ContentBlockContent,
// EG_ContentRowContent and EG_ContentCellContent, where every desktop Word reads it. The runtime
// already typed it there, since an elementRefs property resolves an element it doesn't list
// among the context's global ones; the regeneration lists it, and the declarations admit it.
{
  for (const local of ['Body', 'CTCustomXmlBlock', 'CTFtnEdn', 'CTTxbxContent', 'Comments.Comment', 'Hdr', 'Ftr', 'SdtContentBlock', 'Tc', 'Tbl', 'CTSdtContentRow', 'CTCustomXmlRow', 'Tr', 'CTSdtContentCell', 'CTCustomXmlCell']) {
    const typeInfo = MODULES.org_docx4j_wml.typeInfos.find((t) => t.localName === local);
    const refs = typeInfo.propertyInfos.find((pi) => pi.name === 'content').elementTypeInfos;
    assert.ok(refs.some((r) => r.elementName.localPart === 'AlternateContent' && r.elementName.namespaceURI === MC), `${local}'s content lists mc:AlternateContent`);
  }
  const branch = (choice, fallback) => `<mc:AlternateContent><mc:Choice Requires="w14">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
  const block = branch('<w:p><w:r><w:t>new</w:t></w:r></w:p>', '<w:p><w:r><w:t>old</w:t></w:r></w:p>');
  const cell = branch('<w:tc><w:p/></w:tc>', '<w:tc><w:p/></w:tc>');
  const row = branch(`<w:tr>${cell}</w:tr>`, '<w:tr><w:tc><w:p/></w:tc></w:tr>');
  const xml = `<w:document xmlns:w="${W}" xmlns:mc="${MC}" xmlns:w14="${W14}"><w:body>${block}<w:tbl>${row}</w:tbl></w:body></w:document>`;
  const doc = await unmarshalString(xml);
  const [blockAc, tbl] = doc.value.body.content;
  assert.equal(blockAc.value.TYPE_NAME, 'org_docx4j_mce.AlternateContent', 'block level: in w:body');
  assert.equal(blockAc.value.PARENT, doc.value.body);
  assert.equal(blockAc.value.choice[0].any[0].value.TYPE_NAME, 'org_docx4j_wml.P', 'its branches typed (CR-009)');
  const rowAc = tbl.value.content[0];
  assert.equal(rowAc.value.TYPE_NAME, 'org_docx4j_mce.AlternateContent', 'row level: in w:tbl');
  const tr = rowAc.value.choice[0].any[0];
  assert.equal(tr.value.TYPE_NAME, 'org_docx4j_wml.Tr');
  assert.equal(tr.value.content[0].value.TYPE_NAME, 'org_docx4j_mce.AlternateContent', 'cell level: in w:tr');
  const written = await marshalString(doc);
  assert.ok(written.includes(`<w:body>${block}<w:tbl>${row}</w:tbl></w:body>`), 'all three marshal back as read');
  console.log('docx4j CR-051: mc:AlternateContent listed at block, row and cell level, typed and marshalled whole OK');
}

// CR-013: run properties read as Word 365 reads them (Jason's probes, 2026-10-24; test/word365.mjs reads the probes
// themselves). Phase A, helpers/wml's colour table and readRunOptions; phase B, the facade's onInvalidValue.
{
  const { readRunOptions } = await import('../dist/builders/wml.mjs');
  const { WORD_COLOR_NAMES, wordColor } = await import('../dist/helpers/wml.mjs');
  const { wordInvalidValue } = await import('../dist/index.mjs');
  const W_ = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const W14_ = 'http://schemas.microsoft.com/office/word/2010/wordml';
  const WP_ = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';

  // Phase A, without the runtime: w:highlight outside ST_HighlightColor (case-exact) is none, as Word repairs it.
  for (const val of ['YELLOW', 'bogus', 'none']) assert.equal(readRunOptions({ highlight: { val } }).highlightColor, null, `highlight ${val}`);
  assert.equal(readRunOptions({ highlight: { val: 'yellow' } }).highlightColor, '#FFFF00');
  // w:color: hex with #, any case, padded; exactly auto; the names Word reads; anything else as if absent.
  const color = (val) => readRunOptions({ color: { val } }).color;
  for (const val of ['FF0000', 'ff0000', '#ff0000', '#FF0000', ' FF0000 ', 'FF0000 ', ' #Ff0000', 'red', 'RED', 'Red', ' red ']) assert.equal(color(val), '#FF0000', `color ${JSON.stringify(val)}`);
  assert.equal(color('auto'), 'auto');
  for (const [val, hex] of [['darkGray', '#A9A9A9'], ['lightgrey', '#D3D3D3'], ['lightgoldenrodyellow', '#FAFAD2'], ['Navy', '#000080'], ['DarkRed', '#8B0000'], ['papayawhip', '#FFEFD5'], ['dimgray', '#696969']]) assert.equal(color(val), hex, val);
  for (const val of ['Auto', 'AUTO', ' auto', 'auto ', '#auto', 'grey', 'lightGray', 'darkYellow', 'darkgrey', 'rebeccapurple', 'transparent', 'windowtext', 'dark red', '#red', 'F00', '0xFF0000', 'FF00000', 'FF000', 'GG0000', '', ' ']) {
    assert.equal(color(val), '', `color ${JSON.stringify(val)} reads as absent`);
  }
  assert.equal(readRunOptions({}).color, '', 'absent');
  // wordColor itself: the same rule; undefined where Word rejects the value, for the caller's place to read.
  assert.equal(wordColor(undefined), undefined);
  assert.equal(wordColor('auto'), 'auto');
  assert.equal(wordColor('\t#00ff7f\n'), '#00FF7F', 'trimmed as Java trims');
  assert.equal(wordColor(' SpringGreen '), '#00FF7F', 'a name, trimmed, in any case (docx4j CR-060 D7)');
  for (const val of ['Auto', 'grey', 'F00', '', 'constructor', 'toString', '__proto__']) assert.equal(wordColor(val), undefined, JSON.stringify(val));
  // The table: 140 classic HTML names, lower-case, to RRGGBB; CSS 3's 147 less six grey spellings and lightgray.
  const names = Object.keys(WORD_COLOR_NAMES);
  assert.equal(names.length, 140);
  assert.ok(Object.isFrozen(WORD_COLOR_NAMES) && Object.getPrototypeOf(WORD_COLOR_NAMES) === null);
  assert.ok(names.every((n) => /^[a-z]+$/.test(n)) && Object.values(WORD_COLOR_NAMES).every((h) => /^[0-9A-F]{6}$/.test(h)));
  for (const n of ['grey', 'darkgrey', 'darkslategrey', 'dimgrey', 'lightslategrey', 'slategrey', 'lightgray']) assert.ok(!(n in WORD_COLOR_NAMES), `${n} is not a name Word reads`);
  for (const n of ['lightgrey', 'gray', 'darkgray', 'darkslategray', 'dimgray', 'lightslategray', 'slategray']) assert.ok(n in WORD_COLOR_NAMES, n);
  // Held to docx4j's WordColorValues, name for name and value for value, where docx4j is checked out beside.
  const java = new URL('../../docx4j/docx4j-generated-objects/src/main/java/org/docx4j/wml/WordColorValues.java', import.meta.url);
  let docx4jTable = 'not checked (no ../docx4j)';
  try {
    const source = readFileSync(java, 'utf8');
    const body = source.slice(source.indexOf('HTML = table(') + 'HTML = table('.length);
    const strings = [...body.slice(0, body.indexOf(');')).matchAll(/"([^"]*)"/g)].map((m) => m[1]);
    const pairs = Object.fromEntries(strings.flatMap((s, i) => i % 2 === 0 ? [[s, strings[i + 1]]] : []));
    assert.deepEqual({ ...WORD_COLOR_NAMES }, pairs, "WORD_COLOR_NAMES is docx4j's WordColorValues table");
    docx4jTable = "docx4j's WordColorValues";
  } catch (e) {
    if (e.code !== 'ENOENT') throw e;
  }
  // underline: a value outside ST_Underline (set by hand, or kept by a caller's own onInvalidValue) is no underline.
  assert.equal(readRunOptions({ u: { val: 'bogus' } }).underline, 'None', 'not Mixed');
  assert.equal(readRunOptions({ u: {} }).underline, 'None', 'a bare w:u');

  // Phase B, with the runtime: on/off (core-ts CR-015 rule 1). Off is exactly false, off or 0; anything else is on.
  const rPrOf = async (inner, options) => unwrap(await unmarshalString(`<w:rPr xmlns:w="${W_}" xmlns:w14="${W14_}">${inner}</w:rPr>`, options));
  for (const val of ['true', '1', 'on', 'yes', 'FALSE', 'False', 'OFF', ' false', 'false ', '00', 'no', '', ' ']) {
    assert.equal(readRunOptions(await rPrOf(`<w:b w:val="${val}"/>`)).bold, true, `w:b ${JSON.stringify(val)} is on`);
  }
  for (const val of ['false', 'off', '0']) assert.equal(readRunOptions(await rPrOf(`<w:b w:val="${val}"/>`)).bold, false, `w:b ${val} is off`);
  assert.equal((await rPrOf('<w:caps w:val="yes"/>')).caps.val, true, 'every wml boolean, not only w:b');
  // An enumeration value outside its list is dropped (as if absent, so a style's value shows): w:u, w:vertAlign, w:em.
  const invalid = await rPrOf('<w:u w:val="Single" w:color="FF0000"/><w:vertAlign w:val="Superscript"/><w:em w:val="DOT"/>');
  assert.deepEqual([invalid.u.val, invalid.u.color, invalid.vertAlign.val, invalid.em.val], [undefined, 'FF0000', undefined, undefined]);
  const read = readRunOptions(invalid);
  assert.deepEqual([read.underline, read.superscript, read.subscript], ['None', false, false]);
  assert.equal((await rPrOf('<w:u w:val="bogus"/>')).u.val, undefined);
  // Except w:u's on/off words, exactly, which Word reads as none (round 6); True and yes are invalid like any other.
  for (const val of ['true', 'false', 'on', 'off', '1', '0']) {
    const rPr = await rPrOf(`<w:u w:val="${val}"/>`);
    assert.equal(rPr.u.val, 'none', `w:u ${val} is none`);
    assert.match(await marshalString({ name: { namespaceURI: W_, localPart: 'rPr' }, value: rPr }), /<w:u w:val="none"\/>/, `and saves as none`);
  }
  for (const val of ['True', 'TRUE', 'yes', 'no']) assert.equal((await rPrOf(`<w:u w:val="${val}"/>`)).u.val, undefined, `w:u ${val} is absent`);
  // A dropped value isn't written; a refused boolean is written true, which Word reads the same. The valueless
  // w:vertAlign and w:em are left out by phase C's normaliser, as Word's repair does, and kept with it off.
  const refused = await unmarshalString(`<w:rPr xmlns:w="${W_}"><w:b w:val="yes"/><w:u w:val="Single"/><w:vertAlign w:val="Superscript"/><w:em w:val="DOT"/></w:rPr>`);
  assert.match(await marshalString(refused, { normaliseOnSave: false }), /><w:b w:val="true"\/><w:u\/><w:vertAlign\/><w:em\/><\/w:rPr>$/, 'no refused value is written back');
  assert.match(await marshalString(refused), /><w:b w:val="true"\/><w:u\/><\/w:rPr>$/, 'and phase C leaves out the valueless ones');
  // Scope (core-ts CR-015's D10): Word's own WordprocessingML mappings. w14's CT_OnOff is a boolean, so TRUE is on.
  const checkbox = unwrap(await unmarshalString(`<w:sdtPr xmlns:w="${W_}" xmlns:w14="${W14_}"><w14:checkbox><w14:checked w14:val="TRUE"/></w14:checkbox></w:sdtPr>`));
  assert.equal(checkbox.rPrOrAliasOrLock[0].value.checked.val, true, 'w14:checked TRUE is on');
  // w14's own ST_OnOff enumeration is written on the property, where the runtime doesn't read it: a string, never refused.
  // (If a regeneration types them as an enumeration, this fails, and wordInvalidValue needs their rule: CR-013 section 3.5.)
  const w14 = await rPrOf('<w14:textFill><w14:gradFill><w14:lin w14:ang="0" w14:scaled="on"/></w14:gradFill></w14:textFill><w14:stylisticSets><w14:styleSet w14:id="1" w14:val="yes"/></w14:stylisticSets>');
  assert.deepEqual([w14.textFill.gradFill.lin.scaled, w14.stylisticSets.styleSet[0].val], ['on', 'yes']);
  // Every other mapping stays strict: a DrawingML boolean or a wml integer in the same part still fails it.
  const inDocument = (inner) => `<w:document xmlns:w="${W_}" xmlns:wp="${WP_}"><w:body><w:p><w:r><w:rPr><w:b w:val="yes"/></w:rPr>${inner}</w:r></w:p></w:body></w:document>`;
  await assert.rejects(unmarshalString(inDocument('<w:drawing><wp:anchor behindDoc="FALSE"/></w:drawing>')), /behindDoc/, 'wp:anchor behindDoc="FALSE" fails the part');
  await assert.rejects(unmarshalString(inDocument('<w:drawing><wp:inline><wp:docPr id="1" name="x" hidden="yes"/></wp:inline></w:drawing>')), /hidden/, 'wp:docPr hidden="yes" too');
  // A refused wml integer is CR-015's, a date CR-028's: a form Word can't read is dropped. The runtime refuses no other type of
  // attribute these mappings have, so none fails its part.
  assert.equal((await rPrOf('<w:sz w:val="big"/>')).sz.val, undefined, 'a refused wml integer is dropped (CR-015)');
  assert.equal(unwrap(unwrap(await unmarshalString(`<w:p xmlns:w="${W_}"><w:ins w:id="1" w:author="a" w:date="bogus"/></w:p>`)).content[0]).date, undefined, 'a refused wml dateTime is dropped (CR-028)');
  // Every facade unmarshal: a flat OPC package and a wml() fragment.
  const flatBold = `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>${inDocument('')}</pkg:xmlData></pkg:part></pkg:package>`;
  const flatPart = (await unmarshalPackage(flatBold)).value.part[0].xmlData.any;
  assert.equal(flatPart.value.body.content[0].value.content[0].value.rPr.b.val, true, 'unmarshalPackage');
  const { wml } = await import('../dist/builders/wml.mjs');
  assert.equal((await wml('<w:r><w:rPr><w:i w:val="yes"/></w:rPr></w:r>'))[0].value.rPr.i.val, true, 'wml()');
  // The record (core-ts CR-015's D8, O6): onWordReading, the data for the caller's warnings; nothing to the console.
  const readings = [];
  await rPrOf('<w:b w:val=" false"/><w:i w:val="yes"/><w:u w:val="true"/><w:vertAlign w:val=" superscript"/><w:em w:val="DOT"/><w:sz w:val="24"/>', { onWordReading: (r) => readings.push(r) });
  assert.deepEqual(readings.map((r) => [r.element.localName, r.attribute.localPart, r.text, r.value, r.kind]), [
    ['b', 'val', ' false', true, 'value.kept.exact'],
    ['i', 'val', 'yes', true, 'value.kept.invalid'],
    ['u', 'val', 'true', 'none', 'value.kept.invalid'],
    ['vertAlign', 'val', ' superscript', undefined, 'value.kept.exact'],
    ['em', 'val', 'DOT', undefined, 'value.kept.invalid'],
  ]);
  // A caller's own onInvalidValue takes precedence, and onWordReading is then not called; wordInvalidValue composes.
  const mine = [];
  const own = await rPrOf('<w:b w:val="yes"/><w:u w:val="Single"/>', { onInvalidValue: (text) => { mine.push(text); return text === 'yes' ? false : 'double'; }, onWordReading: () => assert.fail('not called') });
  assert.deepEqual([own.b.val, own.u.val, mine], [false, 'double', ['yes', 'Single']]);
  const composed = await rPrOf('<w:b w:val="yes"/>', { onInvalidValue: (...args) => { mine.push('composed'); return wordInvalidValue(...args); } });
  assert.deepEqual([composed.b.val, mine.at(-1)], [true, 'composed']);
  await assert.rejects(rPrOf('<w:b w:val="yes"/>', { onInvalidValue: (text, p, c, n, error) => { throw error; } }), /w:b\/@w:val/, "a caller can restore the runtime's strictness");
  console.log(`CR-013: colours (${docx4jTable}), highlight, on/off, enumerations and w:u's on/off words read as Word 365 reads them; the scope, the record and the caller's precedence OK`);
}

// CR-013 phase C: what a save writes, run properties in their normal form (docx4j CR-060 with CR-061, value for value;
// test/word365.mjs holds every probe to docx4j's own saves). On jsonix-CR-011's marshal-side adapters, @docx4j/jsonix 3.8.0.
{
  const { setNormaliseOnSave, marshalNode } = await import('../dist/index.mjs');
  const W_ = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const W15_ = 'http://schemas.microsoft.com/office/word/2012/wordml';
  const snapshot = (v) => JSON.stringify(v, (k, x) => (k === 'PARENT' ? undefined : x));
  const runOf = (xml, marker) => { const i = xml.indexOf(`>${marker}<`); return xml.substring(Math.max(xml.lastIndexOf('<w:r>', i), xml.lastIndexOf('<w:r ', i)), xml.indexOf('</w:r>', i)); };
  // docx4j's ColourNormalFormTest.synthetic(): a theme colour, a revision's former properties, a paragraph mark's.
  const rev = ' w:author="A" w:date="2026-10-24T00:00:00Z"';
  const document = `<w:document xmlns:w="${W_}" xmlns:w15="${W15_}"><w:background w:color="navy"/><w:body>`
    + '<w:p><w:r><w:rPr><w:color w:val="bogus" w:themeColor="accent1"/></w:rPr><w:t>T1_THEME</w:t></w:r></w:p>'
    + `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="1"${rev}><w:rPr><w:color w:val="F00"/><w:highlight w:val="YELLOW"/><w:vertAlign/><w:em w:val="DOT"/>`
    + '<w:u w:val="single" w:color="red"/><w:shd w:val="clear" w:color="auto" w:fill="bogus"/></w:rPr></w:rPrChange></w:rPr><w:t>T2_REVISION</w:t></w:r></w:p>'
    + `<w:p><w:r><w:rPr><w:i/><w:rPrChange w:id="2"${rev}><w:rPr><w:color w:val="red"/><w:highlight w:val="green"/></w:rPr></w:rPrChange></w:rPr><w:t>T3_REVISION_NAME</w:t></w:r></w:p>`
    + `<w:p><w:pPr><w:rPr><w:b/><w:rPrChange w:id="3"${rev}><w:rPr><w:color w:val="F00"/><w:highlight w:val="bogus"/><w:color w:val="navy"/></w:rPr></w:rPrChange></w:rPr></w:pPr><w:r><w:t>T4_MARK_REVISION</w:t></w:r></w:p>`
    // and beyond docx4j's: a theme tint or shade alone, a paragraph border, a pattern colour, w15's colour (not normalised, as docx4j).
    + '<w:p><w:pPr><w:pBdr><w:top w:val="single" w:color="F00"/><w:bottom w:val="single" w:color="lime"/></w:pBdr></w:pPr><w:r><w:rPr><w:color w:val="" w:themeTint="99"/><w:shd w:val="pct50" w:color="Navy" w:fill="ffffff"/><w:highlight w:val="none"/></w:rPr><w:t>T5_TINT</w:t></w:r></w:p>'
    + '<w:p><w:r><w:rPr><w:color w:val="Auto" w:themeShade="BF"/><w:highlight/></w:rPr><w:t>T6_SHADE</w:t></w:r></w:p>'
    + '<w:sdt><w:sdtPr><w15:color w:val="red"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>'
    + '</w:body></w:document>';
  const element = await unmarshalString(document);
  const before = snapshot(element);
  const records = [];
  const xml = await marshalString(element, { onNormalised: (n) => records.push(n) });
  assert.equal(snapshot(element), before, 'marshal-only: the tree keeps what it read (docx4j D6)');
  assert.match(runOf(xml, 'T1_THEME'), /<w:color w:themeColor="accent1" w:val="auto"\/>/, 'a rejected value beside a theme colour is auto');
  const t2 = runOf(xml, 'T2_REVISION');
  for (const left of ['<w:color', '<w:highlight', '<w:vertAlign', '<w:em']) assert.ok(!t2.includes(left), `a revision's former ${left} is left out`);
  assert.ok(t2.includes('<w:u w:color="FF0000" w:val="single"/>') && t2.includes('w:fill="auto"'), "a revision's former properties are written as live ones");
  assert.ok(runOf(xml, 'T3_REVISION_NAME').includes('<w:color w:val="FF0000"/><w:highlight w:val="green"/>'));
  const mark = xml.substring(xml.lastIndexOf('<w:p>', xml.indexOf('T4_MARK_REVISION')), xml.indexOf('T4_MARK_REVISION'));
  assert.ok(!mark.includes('F00"') && !mark.includes('<w:highlight') && mark.includes('<w:color w:val="000080"/>'), "a paragraph mark's former properties");
  assert.ok(xml.includes('<w:pBdr><w:top w:color="auto" w:val="single"/><w:bottom w:color="00FF00" w:val="single"/></w:pBdr>'), 'a CT_Border under any of its names');
  assert.ok(runOf(xml, 'T5_TINT').includes('<w:color w:themeTint="99" w:val="auto"/><w:highlight w:val="none"/><w:shd w:color="000080" w:fill="FFFFFF" w:val="pct50"/>'), 'beside a theme tint alone; none kept; a pattern colour');
  assert.ok(runOf(xml, 'T6_SHADE').includes('<w:rPr><w:color w:themeShade="BF" w:val="auto"/></w:rPr>'), 'beside a theme shade alone; a valueless highlight left out');
  assert.ok(xml.includes('<w:background w:color="000080"/>') && xml.includes('<w15:color w:val="red"/>'), "the page colour; w15's colour as read, as docx4j");
  const former = (i) => unwrap(element).body.content[i].value.content[0].value.rPr.rPrChange.rPr.egrPrBase;
  assert.equal(former(2)[0].value.val, 'red', 'the former w:color still reads red in memory');
  assert.equal(former(1).length, 6, 'and the elements left out are still there');
  // The report: one record per value rewritten or left out, with where it is and what it was.
  assert.equal(records.length, 19);
  const at = (path) => records.find((n) => n.path === path);
  assert.deepEqual({ ...at('/w:document/w:body[1]/w:p[1]/w:r[1]/w:rPr[1]/w:color[1]/@w:val'), element: undefined }, { element: undefined, path: '/w:document/w:body[1]/w:p[1]/w:r[1]/w:rPr[1]/w:color[1]/@w:val', before: 'bogus', after: 'auto' });
  const highlight = at('/w:document/w:body[1]/w:p[2]/w:r[1]/w:rPr[1]/w:rPrChange[1]/w:rPr[1]/w:highlight');
  assert.deepEqual([highlight.before, highlight.after, highlight.element.localName], ['YELLOW', null, 'rPr'], 'an element left out: its parent, its w:val');
  assert.equal(at('/w:document/w:body[1]/w:p[2]/w:r[1]/w:rPr[1]/w:rPrChange[1]/w:rPr[1]/w:vertAlign').before, undefined);
  assert.equal(at('/w:document/w:background/@w:color')?.after, undefined, 'positions after the root only');
  assert.equal(at('/w:document/w:background[1]/@w:color').after, '000080');
  // A style's run properties and the document defaults.
  const styles = await unmarshalString(`<w:styles xmlns:w="${W_}"><w:docDefaults><w:rPrDefault><w:rPr><w:color w:val="maroon"/></w:rPr></w:rPrDefault></w:docDefaults>`
    + '<w:style w:type="character" w:styleId="S"><w:rPr><w:color w:val="F00"/><w:highlight w:val="Yellow"/><w:u w:val="double" w:color="bogus"/></w:rPr></w:style></w:styles>');
  const stylesXml = await marshalString(styles);
  assert.ok(stylesXml.includes('<w:rPrDefault><w:rPr><w:color w:val="800000"/></w:rPr></w:rPrDefault>') && stylesXml.includes('<w:rPr><w:u w:val="double"/></w:rPr></w:style>'), 'styles');
  // The opt-out: per call, and process-wide with a call's setting winning; off writes as read, with no records.
  const quiet = [];
  const asRead = await marshalString(element, { normaliseOnSave: false, onNormalised: (n) => quiet.push(n) });
  assert.ok(asRead.includes('<w:color w:themeColor="accent1" w:val="bogus"/>') && asRead.includes('<w:vertAlign/>') && asRead.includes('<w:background w:color="navy"/>'));
  setNormaliseOnSave(false);
  try {
    assert.equal(await marshalString(element, { onNormalised: (n) => quiet.push(n) }), asRead);
    assert.equal(await marshalString(element, { normaliseOnSave: true }), xml);
  } finally {
    setNormaliseOnSave(true);
  }
  assert.equal(quiet.length, 0);
  // A caller's own adapters are asked first: an answer wins, undefined falls through to the normaliser.
  const own = await marshalString(element, {
    onAttributeValue: (value, text, owner, propertyInfo, classInfo) => (classInfo.name === 'org_docx4j_wml.CTBackground' ? 'ABCDEF' : undefined),
    omitElement: (value, name) => (name.localPart === 'highlight' ? false : undefined),
  });
  assert.ok(own.includes('<w:background w:color="ABCDEF"/>') && own.includes('<w:highlight w:val="YELLOW"/>') && own.includes('<w:color w:themeColor="accent1" w:val="auto"/>'));
  // Every facade marshal: marshalNode, and marshalPackage's typed parts.
  assert.ok((await marshalNode(element)).getElementsByTagNameNS(W_, 'background')[0].getAttributeNS(W_, 'color') === '000080', 'marshalNode');
  const flatColour = `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="${W_}"><w:body><w:p><w:r><w:rPr><w:color w:val="red"/></w:rPr></w:r></w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;
  assert.match(await marshalPackage(await unmarshalPackage(flatColour)), /<w:color w:val="FF0000"\/>/, 'marshalPackage');
  console.log('CR-013 phase C: colours in their normal form, the repaired elements left out, in run, paragraph mark, revision and style properties; the tree unchanged; the report, the opt-out and a caller\'s adapters OK');
}

// CR-014: the highlight palette as Word and Office JS read it. core-ts's check 61 (Word 365 through Office JS: 18
// reads, 45 writes) and check 62 (7,225 colours written to font.highlightColor), copied under test/fixtures/check61/
// and check62/.
{
  const { applyRunOptions, readRunOptions } = await import('../dist/builders/wml.mjs');
  const { HIGHLIGHT_COLORS, highlightNameForColor, WORD_COLOR_NAMES } = await import('../dist/helpers/wml.mjs');
  const check61 = JSON.parse(readFileSync(new URL('./fixtures/check61/61-highlights-word365.json', import.meta.url), 'utf8'));
  const check62 = JSON.parse(readFileSync(new URL('./fixtures/check62/62-highlight-snap-word365.json', import.meta.url), 'utf8'));
  assert.deepEqual([check61.reads.length, check61.writes.length, check62.points.length], [18, 45, 7225]);

  // Reads: the sixteen names in Word's palette, as font.highlightColor reads them; none and a shading alone, no highlight.
  const palette = Object.fromEntries(HIGHLIGHT_COLORS.map(([name, hex]) => [name, '#' + hex]));
  assert.deepEqual(palette, Object.fromEntries(check61.reads.filter((x) => x.highlightColor !== null).map((x) => [x.name, x.highlightColor])), "HIGHLIGHT_COLORS is Word's palette");
  for (const { name, highlightColor } of check61.reads) {
    const rPr = name === 'shd' ? { shd: { val: 'clear', color: 'auto', fill: 'FFFF00' } } : { highlight: { val: name } };
    assert.equal(highlightHexValue(name === 'shd' ? undefined : name) ?? null, highlightColor, `highlightHexValue ${name}`);
    assert.equal(readRunOptions(rPr).highlightColor, highlightColor, `read ${name}`);
  }

  // Writes: what Word stores and reads back for each value Office JS was given; refused as Office JS refuses; null removes.
  for (const w of check61.writes) {
    const before = { highlight: { val: 'red' } };
    if (w.value === null) {
      assert.deepEqual(applyRunOptions(before, { highlightColor: null }), {}, 'null removes');
    } else if (w.set !== undefined) {
      assert.match(w.set, /InvalidArgument/);
      assert.equal(highlightNameForColor(w.value), undefined, w.value);
      assert.throws(() => applyRunOptions(before, { highlightColor: w.value }), /Not a highlight colour/, w.value);
    } else {
      assert.equal(highlightNameForColor(w.value), w.stored.highlight, `stored for ${w.value}`);
      const rPr = applyRunOptions(before, { highlightColor: w.value });
      assert.deepEqual(rPr, { highlight: { val: w.stored.highlight } }, `written for ${w.value}`);
      assert.equal(readRunOptions(rPr).highlightColor, w.highlightColor, `read back for ${w.value}`);
    }
    assert.equal(w.stored.shd, null, 'never a shading');
  }

  // The snap (H4 (c)): every colour of check 62 is stored as Word stored it, the hex in either case.
  const nameOf = Object.fromEntries(HIGHLIGHT_COLORS.map(([name, hex]) => [hex, name]));
  let stored = 0;
  for (const [hex, read, extra] of check62.points) {
    const word = nameOf[read];
    assert.ok(word !== undefined && (extra === undefined || extra.stored === word), `${hex}: Word's read and store agree`);
    if (extra !== undefined) stored++;
    assert.equal(highlightNameForColor('#' + hex), word, `#${hex}`);
    assert.equal(highlightNameForColor('#' + hex.toLowerCase()), word, `#${hex.toLowerCase()}`);
  }
  assert.equal(stored, 75, 'the stored names spot-checked through getOoxml');
  // Every palette value round-trips through the run mapping.
  for (const [name, hex] of HIGHLIGHT_COLORS) assert.equal(readRunOptions(applyRunOptions({}, { highlightColor: '#' + hex.toLowerCase() })).highlightColor, '#' + hex, name);
  // A colour check 62 didn't measure follows the rule: the hue sectors, the dark bound and the grey bands.
  const measured = new Set(check62.points.map(([hex]) => hex));
  for (const [hex, name] of [['FF0012', 'magenta'], ['C00001', 'darkRed'], ['C10001', 'red'], ['3F3F40', 'black'], ['404041', 'darkGray'], ['A0A0A1', 'lightGray'], ['E0E0E1', 'white'], ['FFD701', 'yellow'], ['123457', 'darkCyan']]) {
    assert.ok(!measured.has(hex), `${hex} is unmeasured`);
    assert.equal(highlightNameForColor('#' + hex), name, `#${hex}`);
  }

  // Names (H3): CSS Color 3's 147, in any case, each stored as its colour is; the seven spellings Word's w:color refuses too.
  const extra = { darkgrey: 'darkgray', darkslategrey: 'darkslategray', dimgrey: 'dimgray', grey: 'gray', lightgray: 'lightgrey', lightslategrey: 'lightslategray', slategrey: 'slategray' };
  const css = [...Object.keys(WORD_COLOR_NAMES), ...Object.keys(extra)];
  assert.equal(new Set(css).size, 147);
  for (const name of css) {
    const stored = highlightNameForColor('#' + WORD_COLOR_NAMES[extra[name] ?? name]);
    for (const spelling of [name, name.toUpperCase(), name[0].toUpperCase() + name.slice(1)]) assert.equal(highlightNameForColor(spelling), stored, spelling);
  }
  for (const [name, stored] of [['green', 'darkGreen'], ['lime', 'green'], ['olive', 'darkYellow'], ['navy', 'darkBlue'], ['teal', 'darkCyan'], ['silver', 'lightGray'], ['gray', 'darkGray'], ['darkGray', 'darkGray'], ['lightGray', 'lightGray'], ['gold', 'yellow'], ['DarkMagenta', 'darkMagenta']]) {
    assert.equal(highlightNameForColor(name), stored, name);
  }
  // Refused: no CSS name (a highlight name CSS lacks; CSS 4's), a hex without its #, three digits, other forms; a padded name.
  for (const value of ['darkYellow', 'none', 'rebeccapurple', 'transparent', 'FFFF00', '#FF0', '#FFFF000', 'rgb(255, 255, 0)', '#GGGGGG', ' yellow', '', 'constructor', '__proto__']) {
    assert.equal(highlightNameForColor(value), undefined, JSON.stringify(value));
  }
  assert.equal(highlightNameForColor(' #ffff00 '), 'yellow', 'a hex is trimmed');
  assert.equal(highlightNameForColor(undefined), undefined);
  assert.deepEqual(applyRunOptions({ highlight: { val: 'red' } }, { highlightColor: '' }), {}, "'' removes");
  console.log("CR-014: Word's palette read (check 61's 18 reads), Office JS's input written (its 45 writes), the snap on check 62's 7,225 colours, CSS's 147 names OK");
}

// CR-015: a decimal in an integer attribute of Word's own mappings, read as Word 365 reads it: truncated toward zero; a
// form Word refuses the whole document for, dropped. test/word365-integers.mjs holds the readings to Word's own saves
// of docx4j CR-065's probe; here, the scope, the record, a caller's precedence and the save. Phase 2 passes jsonix-CR-012's
// strictIntegers (@docx4j/jsonix 3.9.0), so the forms the runtime's Number() would read reach the same rule.
{
  const { wordInvalidValue } = await import('../dist/index.mjs');
  const W_ = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const WP_ = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const WORD = new Set(['org_docx4j_wml', 'org_docx4j_w14', 'org_docx4j_w15', 'org_docx4j_w15symex', 'org_docx4j_w16', 'org_docx4j_w16cex', 'org_docx4j_w16cid']);
  const INTEGERS = new Set(['Integer', 'Long', 'Int', 'Short', 'Byte', 'NonNegativeInteger', 'NonPositiveInteger', 'NegativeInteger', 'PositiveInteger', 'UnsignedLong', 'UnsignedInt', 'UnsignedShort', 'UnsignedByte']);
  const context = await getContext();
  // The scope: every integer attribute of Word's own mappings, keyed by type; every other mapping's reads as before
  // strictIntegers, through the runtime's own parse, or fails with its error.
  let word = 0;
  let others = 0;
  for (const classInfo of Object.values(context.typeInfos)) {
    if (classInfo.CLASS_NAME !== 'Jsonix.Model.ClassInfo' || !classInfo.module) continue;
    for (const property of classInfo.properties ?? []) {
      if (property.CLASS_NAME !== 'Jsonix.Model.AttributePropertyInfo' || !INTEGERS.has(property.typeInfo.name)) continue;
      const error = new Error('refused');
      if (!WORD.has(classInfo.module.name)) {
        others++;
        assert.throws(() => wordInvalidValue('7.9', property, classInfo, null, error), /Argument \[7\.9\] must be an integer\./, `${classInfo.name}.${property.name}`);
        assert.deepEqual(['0x10', '', ' 240 ', '1e3'].map((t) => wordInvalidValue(t, property, classInfo, null, error)), [16, 0, 240, 1000], 'as before strictIntegers');
        continue;
      }
      word++;
      const read = (text) => wordInvalidValue(text, property, classInfo, null, error);
      assert.deepEqual([read('7.9'), read('-7.9'), read('+240.5'), read('.5'), read('240.')], [7, -7, 240, 0, 240], `${classInfo.name}.${property.name}`);
      assert.ok(Object.is(read('-0.5'), 0), 'never -0');
      for (const refused of [' 7.9 ', '7.9 ', '7,9', '2.5e0', '0x1.8', 'abc', 'Infinity', 'NaN', ' 240 ', '\t240', '0x10', '1e3', '1.5e2', '. ', '++']) assert.equal(read(refused), undefined, JSON.stringify(refused));
      assert.deepEqual(['', '.', '+', '-', '+.', '10206.0'].map(read), [0, 0, 0, 0, 0, 10206], 'the forms with no digit as 0 (round 6, group E), and a decimal with no fraction');
    }
  }
  assert.equal(word, 180, "180 integer attributes on Word's own mappings (CR-027's two w:spinCount among them)");
  assert.ok(others > 0);
  assert.equal(wordInvalidValue('141.99999999999994', { attributeName: {}, typeInfo: { name: 'Integer' } }, { module: { name: 'org_docx4j_wml' } }, null, new Error()), 141, 'the integer part, not the nearest');

  // The record: a truncated value and a refused form, each with its kind; a caller's own onInvalidValue takes precedence.
  const doc = (pPr, attrs = '') => `<w:document xmlns:w="${W_}" xmlns:wp="${WP_}"><w:body><w:p${attrs}><w:pPr>${pPr}</w:pPr><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>`;
  const readings = [];
  const read = unwrap(await unmarshalString(doc('<w:spacing w:before="120.5" w:after="240,5" w:line="259.2"/><w:ind w:left="-720.5"/>'), { onWordReading: (r) => readings.push(r) }));
  const pPr = read.body.content[0].value.pPr;
  assert.deepEqual([pPr.spacing.before, pPr.spacing.after, pPr.spacing.line, pPr.ind.left], [120, undefined, 259, -720]);
  assert.deepEqual(readings.map((r) => [r.element.localName, r.attribute.localPart, r.text, r.value, r.kind]), [
    ['spacing', 'after', '240,5', undefined, 'value.refused'],
    ['spacing', 'before', '120.5', 120, 'value.truncated'],
    ['spacing', 'line', '259.2', 259, 'value.truncated'],
    ['ind', 'left', '-720.5', -720, 'value.truncated'],
  ].sort((a, b) => readings.findIndex((r) => r.text === a[2]) - readings.findIndex((r) => r.text === b[2])));
  assert.equal(unwrap(await unmarshalString(doc('<w:spacing w:before="120.5"/>'))).body.content[0].value.pPr.spacing.before, 120, 'without onWordReading too');
  // Phase 2: what the runtime's Number() would read reaches Word's rule, and is reported.
  const strict = [];
  const strictRead = unwrap(await unmarshalString(doc('<w:spacing w:before=" 240 " w:after="" w:line="10206.0"/><w:ind w:left="0x10" w:right="+240"/>'), { onWordReading: (r) => strict.push(r) }));
  const strictPPr = strictRead.body.content[0].value.pPr;
  assert.deepEqual([strictPPr.spacing.before, strictPPr.spacing.after, strictPPr.spacing.line, strictPPr.ind.left, strictPPr.ind.right], [undefined, 0, 10206, undefined, 240]);
  assert.deepEqual(strict.map((r) => [r.attribute.localPart, r.text, r.value, r.kind]).sort(), [
    ['after', '', 0, 'value.kept.invalid'], ['before', ' 240 ', undefined, 'value.refused'],
    ['left', '0x10', undefined, 'value.refused'], ['line', '10206.0', 10206, 'value.truncated'],
  ]);
  // strictIntegers: false asks for the runtime's reading; a caller's own onInvalidValue keeps it unless it asks too.
  const lenient = unwrap(await unmarshalString(doc('<w:spacing w:before=" 240 " w:line="259.2"/>'), { strictIntegers: false })).body.content[0].value.pPr.spacing;
  assert.deepEqual([lenient.before, lenient.line], [240, 259]);
  const callers = [];
  const theirs = unwrap(await unmarshalString(doc('<w:spacing w:before=" 240 " w:line="259.2"/>'), { onInvalidValue: (text) => { callers.push(text); return 1; } })).body.content[0].value.pPr.spacing;
  assert.deepEqual([theirs.before, theirs.line, callers], [240, 1, ['259.2']], "a caller's own onInvalidValue: today's reading");
  callers.length = 0;
  await unmarshalString(doc('<w:spacing w:before=" 240 "/>'), { onInvalidValue: (text) => { callers.push(text); return 1; }, strictIntegers: true });
  assert.deepEqual(callers, [' 240 '], 'and strictIntegers when it asks');
  const own = unwrap(await unmarshalString(doc('<w:spacing w:before="120.5"/>'), { onInvalidValue: () => 121, onWordReading: () => assert.fail('not called beside its own') }));
  assert.equal(own.body.content[0].value.pPr.spacing.before, 121, "a caller's own onInvalidValue");
  // Other mappings fail as before: DrawingML's extent.
  await assert.rejects(unmarshalString(`<w:document xmlns:w="${W_}" xmlns:wp="${WP_}"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="12.5" cy="10"/></wp:inline></w:drawing></w:r></w:p></w:body></w:document>`), /must be an integer/);
  // The save writes the integer; a caller's own non-integer still throws (N6), with the normaliser or without.
  assert.ok((await marshalString(await unmarshalString(doc('<w:spacing w:line="259.2"/>')))).includes('<w:spacing w:line="259"/>'));
  const set = await unmarshalString(doc('<w:spacing w:line="240"/>'));
  unwrap(set).body.content[0].value.pPr.spacing.line = 259.2;
  await assert.rejects(marshalString(set), /must be an integer/);
  await assert.rejects(marshalString(set, { normaliseOnSave: false }), /must be an integer/);

  // N7: an empty rsid is left out on save, as Word's save leaves it out, and reported; the tree keeps it; the opt-out writes it.
  const ssrs = await unmarshalString(doc('', ' w:rsidR="" w:rsidRDefault="00AB12CD" w:rsidP=""'));
  const normalised = [];
  const saved = await marshalString(ssrs, { onNormalised: (n) => normalised.push(n) });
  assert.ok(saved.includes('<w:p w:rsidRDefault="00AB12CD">'), 'empty rsids left out, a non-empty one kept');
  assert.deepEqual(normalised.map((n) => [n.path, n.before, n.after]), [
    ['/w:document/w:body[1]/w:p[1]/@w:rsidP', '', null], ['/w:document/w:body[1]/w:p[1]/@w:rsidR', '', null],
  ]);
  assert.equal(unwrap(ssrs).body.content[0].value.rsidR, '', 'the tree keeps what it read');
  assert.ok((await marshalString(ssrs, { normaliseOnSave: false })).includes('w:rsidR=""'), 'the opt-out writes as read');
  console.log("CR-015: 178 integer attributes of Word's own mappings read as Word does (truncated; a refused form dropped), other mappings as before; the record, a caller's precedence; the save writes integers and leaves out empty rsids OK");
}

// CR-016: integer attributes within Word's range. test/word365-ranges.mjs holds wordIntegerReading and onOutOfRange to
// Word's saves of docx4j CR-066's round 5; here, the table against the mapping, the channel and the builders' guard.
{
  const { WORD_INTEGER_STORAGE, wordIntegerReading } = await import('../dist/helpers/wml.mjs');
  const { applyRunOptions, tbl, tc, tr } = await import('../dist/builders/wml.mjs');
  const W_ = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const INTEGERS = new Set(['Integer', 'Long', 'Int', 'Short', 'Byte', 'NonNegativeInteger', 'NonPositiveInteger', 'NegativeInteger', 'PositiveInteger', 'UnsignedLong', 'UnsignedInt', 'UnsignedShort', 'UnsignedByte']);
  const context = await getContext();
  // The table names wml's own attributes: each an integer attribute of its class, in w's namespace, by its local name.
  let entries = 0;
  let unmeasured = 0;
  for (const [typeName, properties] of Object.entries(WORD_INTEGER_STORAGE)) {
    const classInfo = context.getTypeInfoByName(typeName);
    for (const [name, storage] of Object.entries(properties)) {
      const property = classInfo.properties.find((p) => p.name === name);
      assert.ok(property && property.CLASS_NAME === 'Jsonix.Model.AttributePropertyInfo' && INTEGERS.has(property.typeInfo.name), `${typeName}.${name}`);
      assert.deepEqual([property.attributeName.namespaceURI, property.attributeName.localPart], [W_, name]);
      entries++;
      if (!storage.measured) unmeasured++;
    }
  }
  assert.deepEqual([entries, unmeasured], [49, 3], '42 twips attributes (29 ST_TwipsMeasure, 13 signed) and 7 others; 3 unmeasured after round 6 (gridCol, dxaOrig, dyaOrig)');
  assert.equal(wordIntegerReading('org_docx4j_wml.Lvl.Start', 'val', 70000), undefined, 'not in the table');
  // A numbering level's w:legacy: Word 365 drops the element, so it reads none of its values (round 6's group N); left
  // out, as docx4j CR-066's table ignores it (Jason, 2026-10-28).
  assert.equal(wordIntegerReading('org_docx4j_wml.Lvl.Legacy', 'legacyIndent', 7205001), undefined, 'w:legacy is not in the table');
  const legacyReports = [];
  const numbering = await unmarshalString(`<w:numbering xmlns:w="${W_}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:legacy w:legacy="1" w:legacySpace="70000" w:legacyIndent="7205001"/></w:lvl></w:abstractNum></w:numbering>`, { onOutOfRange: (r) => legacyReports.push(r) });
  const legacyXml = await marshalString(numbering, { onOutOfRange: (r) => legacyReports.push(r) });
  assert.deepEqual(legacyReports, [], 'w:legacy: nothing reported on read or on save');
  assert.ok(legacyXml.includes('w:legacyIndent="7205001"') && legacyXml.includes('w:legacySpace="70000"'), 'w:legacy: written as held');
  // The reading: wrapped, clamped, the rule in the sign; an unmeasured attribute only outside -32768..65535.
  assert.deepEqual(wordIntegerReading('org_docx4j_wml.PPrBase.Ind', 'left', 7205001), { value: -3959, written: -3959, kept: false, storage: 'int16' });
  assert.deepEqual(wordIntegerReading('org_docx4j_wml.SectPr.PgSz', 'w', 40000), { value: 31681, written: 31681, kept: false, storage: 'uint16, then 144..31681' });
  assert.deepEqual(wordIntegerReading('org_docx4j_wml.PPrBase.Spacing', 'line', 65535, 'exact'), { value: 1, written: 1, rule: 'atLeast', kept: false, storage: 'int16, the sign the rule' });
  assert.equal(wordIntegerReading('org_docx4j_wml.PPrBase.Spacing', 'before', -1).kept, true, "before's -1 is Word's own 65535");
  assert.deepEqual(wordIntegerReading('org_docx4j_wml.TblGridCol', 'w', 70000), { value: null, written: null, kept: false, storage: 'unmeasured: changed outside -32768..65535' });
  assert.equal(wordIntegerReading('org_docx4j_wml.TblGridCol', 'w', 40000).kept, true, 'unmeasured, inside the certain range');
  // Round 6: firstLine and hanging share one field; a frame's height keeps 15 bits; a column's negative width is computed.
  assert.deepEqual(wordIntegerReading('org_docx4j_wml.PPrBase.Ind', 'firstLine', 32768), { value: 32768, written: 32768, attribute: 'hanging', kept: false, storage: 'int16, shared by firstLine (+) and hanging (-)' });
  assert.equal(wordIntegerReading('org_docx4j_wml.PPrBase.Ind', 'hanging', 32768).kept, true);
  assert.deepEqual(wordIntegerReading('org_docx4j_wml.CTFramePr', 'h', 32768, 'exact'), { value: 0, written: 0, rule: 'auto', kept: false, storage: '15 bits, bit 15 clearing exact' });
  assert.deepEqual(wordIntegerReading('org_docx4j_wml.CTColumn', 'w', -1), { value: null, written: null, kept: false, storage: 'int16, a negative computed' });
  assert.equal(wordIntegerReading('org_docx4j_wml.CTHeight', 'val', 7205001, 'auto').kept, true, 'a row height under auto is ignored');

  // The channel: on read, the tree keeps the value; on save, written as held, with or without the normaliser.
  const doc = `<w:document xmlns:w="${W_}"><w:body><w:p><w:pPr><w:spacing w:before="240" w:after="70000" w:line="65535" w:lineRule="exact"/><w:ind w:left="7205001"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>`;
  const read = [];
  const tree = await unmarshalString(doc, { onOutOfRange: (r) => read.push(r) });
  assert.deepEqual(read.map((r) => [r.element.localName, r.attribute.localPart, r.value, r.wordReads.value, r.wordReads.rule]).sort(), [
    ['ind', 'left', 7205001, -3959, undefined], ['spacing', 'after', 70000, 4464, undefined], ['spacing', 'line', 65535, 1, 'atLeast'],
  ]);
  // Each report names the table entry it comes from (core-ts's ask, 2026-10-27): the key pair, the entry itself, and
  // the rule the tree holds beside a sign-carried attribute, so a consumer need not find the entry back from the prose.
  const entryOf = (r) => [r.typeName, r.property, r.storage === WORD_INTEGER_STORAGE[r.typeName][r.property], 'rule' in r ? r.rule : '(absent)'];
  const expectedEntries = [
    ['org_docx4j_wml.PPrBase.Ind', 'left', true, '(absent)'], ['org_docx4j_wml.PPrBase.Spacing', 'after', true, '(absent)'],
    ['org_docx4j_wml.PPrBase.Spacing', 'line', true, 'exact'],
  ];
  assert.deepEqual(read.map(entryOf).sort(), expectedEntries, 'on read: the entry, by identity, and the rule written');
  const pPr = unwrap(tree).body.content[0].value.pPr;
  assert.deepEqual([pPr.ind.left, pPr.spacing.after, pPr.spacing.line], [7205001, 70000, 65535], 'held as written');
  pPr.spacing.before = 70000; // set by code
  for (const normaliseOnSave of [true, false]) {
    const saved = [];
    const savedReports = [];
    const xml = await marshalString(tree, { normaliseOnSave, onOutOfRange: (r) => { saved.push([r.path, r.value]); savedReports.push(r); } });
    assert.ok(xml.includes('w:left="7205001"') && xml.includes('w:before="70000"'), 'never rewritten');
    assert.deepEqual(savedReports.map(entryOf).sort(), [...expectedEntries, ['org_docx4j_wml.PPrBase.Spacing', 'before', true, '(absent)']].sort(),
      `on save, normaliseOnSave ${normaliseOnSave}: the entry and the rule, though w:lineRule is written after w:line`);
    assert.ok(savedReports.every((r) => r.property === r.attribute.localPart && r.storage.measured === true));
    assert.deepEqual(saved.sort(), [
      ['/w:document/w:body[1]/w:p[1]/w:pPr[1]/w:ind[1]/@w:left', 7205001],
      ['/w:document/w:body[1]/w:p[1]/w:pPr[1]/w:spacing[1]/@w:after', 70000],
      ['/w:document/w:body[1]/w:p[1]/w:pPr[1]/w:spacing[1]/@w:before', 70000],
      ['/w:document/w:body[1]/w:p[1]/w:pPr[1]/w:spacing[1]/@w:line', 65535],
    ], `on save, normaliseOnSave ${normaliseOnSave}`);
  }
  assert.ok((await marshalString(tree)).includes('w:left="7205001"'), 'not passed: nothing reported, nothing changed');

  // The builders refuse a measure Word can't hold (G4), and take the boundaries.
  assert.equal(tc('a', { width: 32767 }).value.tcPr.tcW.w, 32767);
  for (const width of [32768, -1, NaN, Infinity]) assert.throws(() => tc('a', { width }), RangeError, `cell width ${width}`);
  assert.throws(() => tr(['a', 'b'], { widths: [100, 40000] }), /Cell width 40000 is outside Word's range: a table or cell width is stored in 16 bits, 0 to 32767 twips/);
  assert.throws(() => tbl([['a']], { width: 40000 }), /Table width 40000/);
  assert.throws(() => tbl([['a', 'b']], { widths: [20000, 20000] }), /Table width \(the columns' total\) 40000/);
  assert.equal(tbl([['a', 'b']], { widths: [20000, 12767] }).value.tblPr.tblW.w, 32767);
  assert.equal(applyRunOptions({}, { size: 32767.5 }).sz.val, 65535);
  for (const size of [32768, -1, NaN, Infinity]) assert.throws(() => applyRunOptions({}, { size }), /Font size .* is outside Word's range: w:sz is stored in 16 bits, 0 to 32767.5 points/, `size ${size}`);
  console.log("CR-016: Word's integer storage (49 attributes, 3 at the certain range; w:legacy, which Word drops, left out) read as rounds 5 and 6 measured; onOutOfRange on read and on save, nothing rewritten; the builders' widths and size within Word's range OK");
}

// CR-017: misplaced children. docx4j CR-064's checkParent sets, a child tested by its class, core-ts CR-016's name rule
// and docx4j's messages: the builders refuse (a TypeError), onMisplaced reports on read and on save, M7's nine read typed.
{
  const { CONTAINERS, REFUSED, SDT_CONTENT_TYPES, CLASS_NAMES, SDT_DECLARED } = await import('../dist/misplaced.mjs');
  const { p, r, t, br, tab, tc, tr, tbl, sdt, wml, inlinePicture } = await import('../dist/builders/wml.mjs');
  const el = await import('../modules/org_docx4j_wml.el.mjs');
  const context = await getContext();
  const all = context.modules.flatMap((m) => m.typeInfos ?? []);
  const w = (localPart) => ({ namespaceURI: W, localPart, prefix: 'w' });

  // The tables, held to the context: each container's list; no subtype of a container or a refused class (so a
  // TYPE_NAME tested exactly is docx4j's instanceof); each refused class's element names; w:sdt as each list declares it.
  const watched = new Set([...Object.keys(CONTAINERS), ...Object.values(REFUSED).flatMap((set) => [...set]), ...SDT_CONTENT_TYPES]);
  for (const ti of all) for (let base = ti.baseTypeInfo; base; base = base.baseTypeInfo) assert.ok(!watched.has(base.name), `${ti.name} extends ${base.name}: test it as that class too`);
  const namesOf = new Map();
  const note = (qn, info) => { if (qn?.namespaceURI === W && info?.name) { if (!namesOf.has(info.name)) namesOf.set(info.name, new Set()); namesOf.get(info.name).add(qn.localPart); } };
  for (const m of context.modules) {
    for (const ti of m.typeInfos ?? []) for (const property of ti.properties ?? []) { note(property.elementName, property.typeInfo); for (const e of property.elementTypeInfos ?? []) note(e.elementName, e.typeInfo); }
    for (const e of m.elementInfos ?? []) note(e.elementName, e.typeInfo);
  }
  for (const [type, names] of Object.entries(CLASS_NAMES)) assert.deepEqual([...(namesOf.get(type) ?? [])].sort(), [...names].sort(), `the element names of ${type}`);
  for (const [type, spec] of Object.entries(CONTAINERS)) {
    const list = context.getTypeInfoByName(type)?.properties?.find((property) => property.name === spec.list);
    assert.ok(list?.elementTypeInfos?.length > 0, `${type}.${spec.list} is its content list`);
    const sdtDeclared = list.elementTypeInfos.find((e) => e.elementName.namespaceURI === W && e.elementName.localPart === 'sdt')?.typeInfo?.name;
    assert.equal(sdtDeclared, SDT_DECLARED[spec.set ?? type], `w:sdt in ${type}`);
  }

  // The builders refuse, before anything is built, with docx4j's message naming the container and the fix (M1, M4).
  const refuses = [
    [() => tc([r('a')]), /^You can't add a run \(w:r\) directly to a table cell \(w:tc\); add it to a paragraph \(w:p\) and add that\.$/],
    [() => tc([tc('a')]), /a table cell \(w:tc\) to a table cell \(w:tc\); a cell goes in a row \(w:tr\), in a table \(w:tbl\)/],
    [() => tc([tr(['a'])]), /a table row \(w:tr\) to a table cell \(w:tc\); a row goes in a table/],
    [() => tc(['a']), /a string to a table cell \(w:tc\); put it in text \(w:t\), in a run \(w:r\), in a paragraph \(w:p\)/],
    [() => tc([t('a')]), /text \(w:t\) directly to a table cell/],
    [() => p([tbl([['a']])]), /^You can't add a table \(w:tbl\) inside a paragraph \(w:p\); it should be a sibling of the paragraph\.$/],
    [() => p([p('a')]), /^You can't nest a paragraph \(w:p\) inside a paragraph \(w:p\)\.$/],
    [() => p([t('a')]), /text \(w:t\) directly to a paragraph \(w:p\); add it to a run \(w:r\) and add that/],
    [() => p([{ name: w('instrText'), value: { TYPE_NAME: 'org_docx4j_wml.Text', value: 'PAGE' } }]), /text \(w:instrText\) directly to a paragraph/],
    [() => p([br()]), /a break \(w:br\) directly to a paragraph/],
    [() => p([inlinePicture('rId1', { cx: 1, cy: 1 })]), /a drawing \(w:drawing\) directly to a paragraph/],
    [() => p(['a']), /a string to a paragraph \(w:p\); put it in text \(w:t\), in a run \(w:r\), and add the run/],
    [() => p([sdt([p('a')])]), /^You can't add a block-level content control \(SdtBlock\) to a paragraph \(w:p\); it goes beside a paragraph \(in the body, a cell, a header or the like\); a run-level content control \(SdtRun\) goes here\.$/],
    // docx4j CR-064's addendum (ce87ec6d7): deleted text where text is refused, a tab where a break is, a control at the wrong level.
    [() => p([tab()]), /^You can't add a tab \(w:tab\) directly to a paragraph \(w:p\); add it to a run \(w:r\) and add that\.$/],
    [() => tc([tab()]), /a tab \(w:tab\) directly to a table cell \(w:tc\); add it to a run \(w:r\) in a paragraph \(w:p\) and add the paragraph/],
    [() => p([el.delText({ value: 'gone' })]), /^You can't add deleted text \(w:delText\) directly to a paragraph \(w:p\); add it to a run \(w:r\) and add that\.$/],
    [() => tc([el.delText({ value: 'gone' })]), /deleted text \(w:delText\) directly to a table cell/],
    [() => tc([sdt([r('a')])]), /a run-level content control \(SdtRun\) to a table cell \(w:tc\); it goes in a paragraph \(w:p\); a block-level content control \(SdtBlock\) goes here/],
    [() => tc([sdt([tr(['a'])])]), /a row-level content control \(CTSdtRow\) to a table cell/],
    [() => tr([sdt([p('a')])]), /a block-level content control \(SdtBlock\) to a table row \(w:tr\); it goes beside a paragraph .*; a cell-level content control \(CTSdtCell\) goes here/],
    [() => tr([p('a')]), /a paragraph \(w:p\) directly to a table row \(w:tr\); add it to a cell \(w:tc\)/],
    [() => tr([r('a')]), /a run \(w:r\) directly to a table row/],
    [() => tr([tbl([['a']])]), /nest a table \(w:tbl\) in a table row/],
    [() => sdt([r('a')], { form: 'block' }), /a run \(w:r\) directly to block-level sdt content \(w:sdtContent\)/],
    [() => sdt([p('a'), r('b')]), /a run \(w:r\) directly to block-level sdt content/],
    [() => sdt([p('a')], { form: 'run' }), /nest a paragraph \(w:p\) inside run-level sdt content/],
  ];
  for (const [build, message] of refuses) assert.throws(build, (e) => e instanceof TypeError && message.test(e.message), String(build));
  await assert.rejects(wml`<w:p>${tbl([['a']])}</w:p>`, (e) => e instanceof TypeError && /a table \(w:tbl\) inside a paragraph \(w:p\)/.test(e.message), 'an interpolated table lands in a paragraph');
  await assert.rejects(wml`<w:tc>${r('z')}</w:tc>`, (e) => e instanceof TypeError && /a run \(w:r\) directly to a table cell/.test(e.message), 'an interpolated run lands in a cell');
  // The accepted children pass: a hyperlink, a field, w:ins, a content control and mc:AlternateContent in a paragraph;
  // a table, a content control and custom XML in a cell; a cell, a row-level content control and custom XML in a row.
  const inline = await wml(`<w:hyperlink><w:r><w:t>h</w:t></w:r></w:hyperlink><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple><w:ins w:id="1" w:author="a"><w:r><w:t>i</w:t></w:r></w:ins><mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="w14"><w:r><w:t>c</w:t></w:r></mc:Choice></mc:AlternateContent>`, { wrapper: 'p' });
  p([r('a'), ...inline, sdt([r('b')])]);
  const blockXml = await wml(`<w:customXml w:element="x"><w:p/></w:customXml>`, { wrapper: 'body' });
  tc([p('a'), tbl([['b']]), sdt([p('c')]), ...blockXml]);
  const rowXml = await wml(`<w:customXml w:element="x"><w:tc><w:p/></w:tc></w:customXml>`, { wrapper: 'tr' });
  tr([tc('a'), sdt([tc('b')]), ...rowXml]);
  await wml`<w:p>${r('a')}</w:p>`;
  await wml('<w:p><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl></w:p>'); // the plain form is the caller's markup: read, not refused

  // On save: each mistake pushed into a model's array is reported with its path and message, and written as held.
  const document = (blocks) => ({ name: w('document'), value: { TYPE_NAME: 'org_docx4j_wml.Document', body: { TYPE_NAME: 'org_docx4j_wml.Body', content: blocks } } });
  const pushed = (container, ...items) => { container.value.content.push(...items); return container; };
  const run = pushed(r('r'), r('x'), p('x'), tbl([['x']]));
  const para = pushed(p('p'), tbl([['x']]), p('x'), t('x'), br(), { name: w('instrText'), value: { TYPE_NAME: 'org_docx4j_wml.Text', value: 'PAGE' } });
  const table = pushed(tbl([['a']]), tc('x'), p('x'), r('x'), tbl([['x']]));
  table.value.content[0].value.content.push(p('x'), r('x'), tbl([['x']])); // the row's
  table.value.content[0].value.content[0].value.content.push(r('x')); // the cell's
  const tree = document([pushed(para, run), r('x'), t('x'), br(), el.drawing({}), tc('x'), tr(['x']), table]);
  const saved = [];
  const xml = await marshalString(tree, { onMisplaced: (report) => saved.push([report.path, report.rule, report.child.localPart ?? report.child]) });
  assert.deepEqual(saved, [
    ['/w:document/w:body[1]/w:r[1]', 'misplaced', 'r'],
    ['/w:document/w:body[1]/w:t[1]', 'misplaced', 't'],
    ['/w:document/w:body[1]/w:br[1]', 'misplaced', 'br'],
    ['/w:document/w:body[1]/w:drawing[1]', 'misplaced', 'drawing'],
    ['/w:document/w:body[1]/w:tc[1]', 'misplaced', 'tc'],
    ['/w:document/w:body[1]/w:tr[1]', 'misplaced', 'tr'],
    ['/w:document/w:body[1]/w:p[1]/w:tbl[1]', 'misplaced', 'tbl'],
    ['/w:document/w:body[1]/w:p[1]/w:p[1]', 'misplaced', 'p'],
    ['/w:document/w:body[1]/w:p[1]/w:t[1]', 'misplaced', 't'],
    ['/w:document/w:body[1]/w:p[1]/w:br[1]', 'misplaced', 'br'],
    ['/w:document/w:body[1]/w:p[1]/w:instrText[1]', 'misplaced', 'instrText'],
    ['/w:document/w:body[1]/w:p[1]/w:r[2]/w:r[1]', 'misplaced', 'r'],
    ['/w:document/w:body[1]/w:p[1]/w:r[2]/w:p[1]', 'misplaced', 'p'],
    ['/w:document/w:body[1]/w:p[1]/w:r[2]/w:tbl[1]', 'misplaced', 'tbl'],
    ['/w:document/w:body[1]/w:tbl[1]/w:tc[1]', 'misplaced', 'tc'],
    ['/w:document/w:body[1]/w:tbl[1]/w:p[1]', 'misplaced', 'p'],
    ['/w:document/w:body[1]/w:tbl[1]/w:r[1]', 'misplaced', 'r'],
    ['/w:document/w:body[1]/w:tbl[1]/w:tbl[1]', 'misplaced', 'tbl'],
    ['/w:document/w:body[1]/w:tbl[1]/w:tr[1]/w:p[1]', 'misplaced', 'p'],
    ['/w:document/w:body[1]/w:tbl[1]/w:tr[1]/w:r[1]', 'misplaced', 'r'],
    ['/w:document/w:body[1]/w:tbl[1]/w:tr[1]/w:tbl[1]', 'misplaced', 'tbl'],
    ['/w:document/w:body[1]/w:tbl[1]/w:tr[1]/w:tc[1]/w:r[1]', 'misplaced', 'r'],
  ], 'on save, each container\'s whole list as it is opened, containers in document order');
  assert.ok(!/xsi:type/.test(xml) && xml.includes('<w:p><w:r><w:t>p</w:t></w:r><w:tbl>') && xml.includes('<w:br/><w:instrText>PAGE</w:instrText><w:r>'), 'written as held, w:instrText without an xsi:type (M7)');
  assert.equal(await marshalString(tree), xml, 'no callback: the same output, nothing reported');

  // On read: the same file, each mistake reported where it stands; the tree as read marshals as written.
  const read = [];
  const reread = await unmarshalString(xml, { onMisplaced: (report) => read.push([report.element.nodeName, report.index, report.rule, report.child.localPart, report.childElement?.localName]) });
  assert.equal(read.length, saved.length, 'on read, the same children');
  assert.ok(read.every(([, , rule, child, source]) => rule === 'misplaced' && child === source), 'each with its own source element');
  assert.equal(await marshalString(reread), xml, 'kept as read');

  // Property elements in content are reported on save; on read they are absorbed into their property and written first.
  const props = (name, type) => ({ name: w(name), value: { TYPE_NAME: `org_docx4j_wml.${type}` } });
  const centred = pushed(p('x'), props('pPr', 'PPr'));
  centred.value.pPr = { jc: { val: 'center' } };
  const bold = pushed(r('y', { bold: true }), props('rPr', 'RPr'));
  const framed = pushed(tbl([['x']]), props('tblPr', 'TblPr'));
  framed.value.content[0].value.content.push(props('trPr', 'TrPr'));
  framed.value.content[0].value.content[0].value.content.push(props('tcPr', 'TcPr'));
  const withProps = document([centred, p([bold]), props('sectPr', 'SectPr'), props('tcPr', 'TcPr'), framed]);
  const propReports = [];
  await marshalString(withProps, { onMisplaced: (report) => propReports.push([report.path, report.message]) });
  assert.deepEqual(propReports.map(([path]) => path), [
    '/w:document/w:body[1]/w:sectPr[1]', '/w:document/w:body[1]/w:tcPr[1]', '/w:document/w:body[1]/w:p[1]/w:pPr[2]', '/w:document/w:body[1]/w:p[2]/w:r[1]/w:rPr[2]',
    '/w:document/w:body[1]/w:tbl[1]/w:tblPr[2]', '/w:document/w:body[1]/w:tbl[1]/w:tr[1]/w:trPr[1]', '/w:document/w:body[1]/w:tbl[1]/w:tr[1]/w:tc[1]/w:tcPr[2]',
  ], "a step counts the property element the marshal writes before the list (pPr, rPr, tblPr, tcPr), not one written after it (the body's sectPr)");
  assert.match(propReports[0][1], /section properties \(w:sectPr\) to the content of the body \(w:body\); set the body's sectPr, or pPr\.sectPr/);
  assert.match(propReports[1][1], /^You can't add cell properties \(w:tcPr\) to the body \(w:body\); cell properties belong to a table cell \(w:tc\), as its tcPr\.$/);
  assert.match(propReports[2][1], /paragraph properties \(w:pPr\) to the content of a paragraph \(w:p\); set them as the paragraph's pPr/);
  assert.match(propReports[3][1], /run properties \(w:rPr\) to a run's content; set them as the run's rPr/);
  assert.match(propReports[6][1], /^You can't add cell properties \(w:tcPr\) to a table cell's content; set them as the cell's tcPr\.$/);
  const absorbed = [];
  const runWithRPr = await unmarshalString(`<w:p xmlns:w="${W}"><w:r><w:t>x</w:t><w:rPr><w:b/></w:rPr></w:r><w:pPr><w:jc w:val="center"/></w:pPr></w:p>`, { onMisplaced: (report) => absorbed.push(report) });
  assert.deepEqual([absorbed.length, unwrap(runWithRPr).pPr.jc.val, !!unwrap(runWithRPr).content[0].value.rPr.b], [0, 'center', true], 'absorbed on read, not reported');

  // A string in a run is reported before the runtime refuses it; a callback that throws stops the save with its own error.
  const stray = r('x');
  stray.value.content.push('stray');
  const strings = [];
  await assert.rejects(marshalString(document([p([stray])]), { onMisplaced: (report) => strings.push([report.path, report.child, report.message]) }), /Property is not mixed/);
  assert.deepEqual(strings, [['/w:document/w:body[1]/w:p[1]/w:r[1]', '#text', "You can't add a string to a run (w:r); put it in text (w:t) and add that."]]);
  class Refused extends Error {}
  await assert.rejects(marshalString(document([p([stray])]), { onMisplaced: (report) => { throw new Refused(report.path); } }), (e) => e instanceof Refused && e.message === '/w:document/w:body[1]/w:p[1]/w:r[1]');

  // The name rule: a name and value that disagree, and content controls at the wrong level (only on save: a read always agrees).
  const names = [];
  const nested = sdt([p('d')]);
  nested.value.sdtContent.content.push({ name: w('sdtContent'), value: { TYPE_NAME: 'org_docx4j_wml.SdtContentBlock', content: [] } });
  const disagreeing = document([{ name: w('p'), value: tbl([['m']]).value }, pushed(p('x'), sdt([p('b')])), sdt([r('c')]), nested]);
  const written = await marshalString(disagreeing, { onMisplaced: (report) => names.push([report.path, report.rule, report.message]) });
  assert.deepEqual(names.map(([path, rule]) => [path, rule]), [
    ['/w:document/w:body[1]/w:p[1]', 'name-value'],
    ['/w:document/w:body[1]/w:sdt[1]', 'misplaced'],
    ['/w:document/w:body[1]/w:p[2]/w:sdt[1]', 'misplaced'],
    ['/w:document/w:body[1]/w:sdt[2]/w:sdtContent[1]/w:sdtContent[1]', 'misplaced'],
  ], 'the name rule; content controls at the wrong level (a class rule since docx4j CR-064\'s addendum); sdt content directly in sdt content');
  assert.match(names[0][2], /a w:p whose value is a table \(w:tbl\) to the body \(w:body\); there a w:p is a paragraph \(w:p\)/);
  assert.equal(names[1][2], "You can't add a run-level content control (SdtRun) to the body (w:body); it goes in a paragraph (w:p); a block-level content control (SdtBlock) goes here.");
  // In a run, any content control is refused; in a table any but a row-level one, in a row any but a cell-level one.
  const controls = [];
  const inRun = pushed(r('x'), sdt([r('y')]));
  const inTable = pushed(tbl([['x']]), sdt([p('y')]));
  inTable.value.content[0].value.content.push(sdt([tr(['z'])]));
  await marshalString(document([p([inRun]), inTable]), { onMisplaced: (report) => controls.push([report.path, report.message]) });
  assert.deepEqual(controls, [
    ['/w:document/w:body[1]/w:p[1]/w:r[1]/w:sdt[1]', "You can't add a content control (w:sdt) inside a run (w:r); a run-level content control (SdtRun) goes in the paragraph, beside the run."],
    ['/w:document/w:body[1]/w:tbl[1]/w:sdt[1]', "You can't add a block-level content control (SdtBlock) to a table (w:tbl); it goes beside a paragraph (in the body, a cell, a header or the like); a row-level content control (CTSdtRow) goes here."],
    ['/w:document/w:body[1]/w:tbl[1]/w:tr[1]/w:sdt[1]', "You can't add a row-level content control (CTSdtRow) to a table row (w:tr); it goes in a table (w:tbl); a cell-level content control (CTSdtCell) goes here."],
  ]);
  assert.match(names[3][2], /nest sdt content \(w:sdtContent\) directly inside block-level sdt content \(w:sdtContent\); nest a content control \(w:sdt\) that holds it/);
  assert.match(written, /<w:p xsi:type="[^"]+">/, 'what the rule is: the marshal writes the mismatch with an xsi:type');
  // The class rule comes first, as docx4j tests the value a JAXBElement wraps: a w:p whose value is a run is a run in the body.
  const classFirst = [];
  await marshalString(document([{ name: w('p'), value: r('m').value }]), { onMisplaced: (report) => classFirst.push([report.rule, report.childType, report.message]) });
  assert.deepEqual(classFirst, [['misplaced', 'org_docx4j_wml.R', "You can't add a run (w:r) directly to the body (w:body); add it to a paragraph (w:p) and add that."]]);
  // A value built without its TYPE_NAME is tested as the class the marshal writes it as: the type its name declares
  // where it stands, or the root's declaration (core-ts's report on 0.7.0: its CR-016 section 2's second escape).
  const untyped = [];
  const untypedReport = (report) => untyped.push([report.path, report.container]);
  await marshalString({ name: w('document'), value: { body: { content: [p('BEFORE'), r('MISPLACED')] } } }, { onMisplaced: untypedReport });
  await marshalString(document([{ name: w('p'), value: { content: [r('x'), tbl([['t']])] } }]), { onMisplaced: untypedReport });
  await marshalString({ name: w('p'), value: { content: [tbl([['t']])] } }, { onMisplaced: untypedReport });
  const inChoice = await unmarshalString(`<w:document xmlns:w="${W}" xmlns:mc="${MC}"><w:body><mc:AlternateContent><mc:Choice Requires="w14"><w:p/></mc:Choice></mc:AlternateContent></w:body></w:document>`);
  inChoice.value.body.content[0].value.choice[0].any = [{ name: w('p'), value: { content: [tbl([['t']])] } }];
  await marshalString(inChoice, { onMisplaced: untypedReport });
  assert.deepEqual(untyped, [
    ['/w:document/w:body[1]/w:r[1]', 'org_docx4j_wml.Body'],
    ['/w:document/w:body[1]/w:p[1]/w:tbl[1]', 'org_docx4j_wml.P'],
    ['/w:p/w:tbl[1]', 'org_docx4j_wml.P'],
    ['/w:document/w:body[1]/mc:AlternateContent[1]/mc:Choice[1]/w:p[1]/w:tbl[1]', 'org_docx4j_wml.P'],
  ], 'an untyped document and body, paragraph in a body, root paragraph and paragraph in a branch, each tested as written');
  // The class comes through omitElement, so a caller's own is still asked first and still leaves its element out.
  const omitted = await marshalString(p([r('x', { bold: true })]), { onMisplaced: () => {}, omitElement: (value, name) => name.localPart === 'b' || undefined });
  assert.doesNotMatch(omitted, /<w:b\/>/, "a caller's omitElement still applies beside onMisplaced");

  // mc:AlternateContent's branches are tested by their host's set; on read and on save.
  const branches = [];
  const mcXml = `<w:p xmlns:w="${W}" xmlns:mc="${MC}"><w:r><mc:AlternateContent><mc:Choice Requires="w14"><w:p/></mc:Choice><mc:Fallback><w:t>f</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>`;
  const mcTree = await unmarshalString(mcXml, { onMisplaced: (report) => branches.push(['read', report.via, report.child.localPart]) });
  await marshalString(mcTree, { onMisplaced: (report) => branches.push(['saved', report.path, report.child.localPart]) });
  assert.deepEqual(branches, [
    ['read', 'mc:AlternateContent[1]/mc:Choice[1]', 'p'],
    ['saved', '/w:p/w:r[1]/mc:AlternateContent[1]/mc:Choice[1]/w:p[1]', 'p'],
  ], "a paragraph in a run's Choice is misplaced; text in its Fallback is not");

  // A run-level control in a paragraph's Choice, and everything below it, is typed at the paragraph's level (CR-018), and
  // tested as the paragraph's own children are: a legal document reports nothing; a real misplacement below it still does.
  const branchTyped = async (choice) => {
    const reports = [];
    const xml = `<w:document xmlns:w="${W}" xmlns:mc="${MC}"><w:body><w:p><mc:AlternateContent><mc:Choice Requires="w14">${choice}</mc:Choice><mc:Fallback><w:r><w:t>f</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p></w:body></w:document>`;
    const branchTree = await unmarshalString(xml, { onMisplaced: (report) => reports.push(['read', report.container, report.child.localPart ?? report.child]) });
    await marshalString(branchTree, { onMisplaced: (report) => reports.push(['saved', report.path]) });
    return reports;
  };
  assert.deepEqual(await branchTyped('<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>'), [], 'a run-level control in a paragraph\'s Choice is legal');
  assert.deepEqual(await branchTyped('<w:sdt><w:sdtContent><w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt><w:customXml w:element="e"><w:r><w:t>y</w:t></w:r></w:customXml></w:sdtContent></w:sdt>'), [], 'and a control and custom XML nested in it');
  assert.deepEqual(await branchTyped('<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>'), [
    ['read', 'org_docx4j_wml.CTSdtContentRun', 'p'], ['saved', '/w:document/w:body[1]/w:p[1]/mc:AlternateContent[1]/mc:Choice[1]/w:sdt[1]/w:sdtContent[1]/w:p[1]'],
  ], 'a paragraph inside it is misplaced, at the run level its host gives');

  // M7 (d): a misplaced w:instrText reads typed and is reported; a w:moveFrom inside a run still fails the read.
  const m7 = [];
  const instr = await unmarshalString(`<w:p xmlns:w="${W}"><w:instrText>PAGE</w:instrText></w:p>`, { onMisplaced: (report) => m7.push(report.message) });
  assert.equal(unwrap(instr).content[0].value.TYPE_NAME, 'org_docx4j_wml.Text');
  assert.deepEqual(m7, ["You can't add text (w:instrText) directly to a paragraph (w:p); add it to a run (w:r) and add that."]);
  await assert.rejects(unmarshalString(`<w:p xmlns:w="${W}"><w:r><w:moveFrom w:id="1" w:author="a"/></w:r></w:p>`), /w:moveFrom.*is not known in this context/);

  // core-ts's check 72 forms (its fixtures/check72/build.mjs), one misplaced child each between BEFORE and AFTER: each
  // reported on read and on save, but the string in a run, which the read drops as Word does: reported on read through
  // jsonix-CR-013's onUnexpectedText (3.10.0), and with nothing left in the tree, not on save.
  const P = (text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const row = (inner) => `<w:tbl><w:tr><w:tc>${P('CELL A1')}</w:tc>${inner}</w:tr></w:tbl>`;
  const check72 = {
    '72a': '<w:r><w:t>MISPLACED</w:t></w:r>', '72b': '<w:t>MISPLACED</w:t>', '72c': `<w:tc>${P('MISPLACED')}</w:tc>`, '72d': `<w:tr><w:tc>${P('MISPLACED')}</w:tc></w:tr>`,
    '72e': '<w:br/>', '72f': `<w:tbl><w:tr><w:tc>${P('CELL')}<w:r><w:t>MISPLACED</w:t></w:r></w:tc></w:tr></w:tbl>`,
    '72g': `<w:p><w:r><w:t>x</w:t></w:r><w:tbl><w:tr><w:tc>${P('MISPLACED')}</w:tc></w:tr></w:tbl></w:p>`, '72h': `<w:p><w:r><w:t>x</w:t></w:r>${P('MISPLACED')}</w:p>`,
    '72i': '<w:p><w:t>MISPLACED</w:t></w:p>', '72j': '<w:p><w:r><w:t>a</w:t></w:r><w:br/><w:r><w:t>b</w:t></w:r></w:p>',
    '72k': '<w:p><w:r><w:r><w:t>MISPLACED</w:t></w:r></w:r></w:p>', '72l': `<w:p><w:r><w:t>outer</w:t>${P('MISPLACED')}</w:r></w:p>`, '72m': '<w:p><w:r>MISPLACED string in a run</w:r></w:p>',
    '72n': `<w:tbl><w:tr><w:tc>${P('a')}</w:tc></w:tr><w:tc>${P('MISPLACED')}</w:tc></w:tbl>`, '72o': `<w:tbl><w:tr><w:tc>${P('a')}</w:tc></w:tr>${P('MISPLACED')}</w:tbl>`,
    '72p': `<w:tbl><w:tr><w:tc>${P('a')}</w:tc></w:tr><w:tbl><w:tr><w:tc>${P('MISPLACED')}</w:tc></w:tr></w:tbl></w:tbl>`,
    '72q': row(P('MISPLACED')), '72r': row('<w:r><w:t>MISPLACED</w:t></w:r>'),
  };
  for (const [form, inner] of Object.entries(check72)) {
    const counts = { read: 0, saved: 0 };
    const formTree = await unmarshalString(`<w:document xmlns:w="${W}"><w:body>${P('BEFORE')}${inner}${P('AFTER')}</w:body></w:document>`, { onMisplaced: () => counts.read++ });
    await marshalString(formTree, { onMisplaced: () => counts.saved++ });
    assert.deepEqual(counts, form === '72m' ? { read: 1, saved: 0 } : { read: 1, saved: 1 }, `check 72's ${form}`);
  }
  // A string a file holds where its container admits none: dropped by the runtime, reported on read as '#text' with the
  // string and where it stood (objects-ts/CR-017.text, jsonix-CR-013). Not text inside a class that is no container, nor
  // indentation; a lone no-break space in a run is a string there (jsonix-CR-013's T1). A caller's own callback still runs.
  const dropped = async (inner) => {
    const reports = [];
    const callerSaw = [];
    await unmarshalString(`<w:document xmlns:w="${W}" xmlns:mc="${MC}"><w:body>${inner}</w:body></w:document>`, {
      onMisplaced: (report) => reports.push([report.container, report.child, report.index, report.via, report.text, report.rule, report.message]),
      onUnexpectedText: (text) => callerSaw.push(text),
    });
    return { reports, callerSaw };
  };
  assert.deepEqual(await dropped('<w:p><w:r><w:t>a</w:t>MISPLACED<w:t>b</w:t></w:r></w:p>'), {
    reports: [['org_docx4j_wml.R', '#text', 1, undefined, 'MISPLACED', 'misplaced', "You can't add a string to a run (w:r); put it in text (w:t) and add that."]],
    callerSaw: ['MISPLACED'],
  }, 'a string in a run, between its first and second w:t');
  assert.deepEqual((await dropped('<w:p/>loose<w:p/>')).reports.map((r) => [r[0], r[2], r[4]]), [['org_docx4j_wml.Body', 1, 'loose']], 'a string in the body');
  // A string that is its container's only child: the runtime leaves the list unset (core-ts's rerun found it unreported).
  for (const [inner, expected] of [
    ['<w:p><w:r>ONLY</w:r></w:p>', [['org_docx4j_wml.R', 0, 'ONLY']]],
    ['<w:p>ONLYP</w:p>', [['org_docx4j_wml.P', 0, 'ONLYP']]],
    ['<w:p><w:r>FIRST<w:t>b</w:t></w:r></w:p>', [['org_docx4j_wml.R', 0, 'FIRST']]],
    ['<w:p><w:r><w:t>a</w:t>LAST</w:r></w:p>', [['org_docx4j_wml.R', 1, 'LAST']]],
  ]) assert.deepEqual((await dropped(inner)).reports.map((r) => [r[0], r[2], r[4]]), expected, inner);
  assert.deepEqual(await dropped('<w:p><w:r><w:rPr><w:b>x</w:b></w:rPr><w:t>a</w:t></w:r></w:p>'), { reports: [], callerSaw: ['x'] }, 'text inside w:b is no misplaced child');
  assert.deepEqual((await dropped('<w:p><w:r><w:t>a</w:t>\u00A0</w:r></w:p>')).reports.map((r) => r[4]), ['\u00A0'], 'a lone no-break space in a run');
  assert.deepEqual((await dropped('<w:p><w:r><mc:AlternateContent><mc:Choice Requires="w14">stray<w:t>c</w:t></mc:Choice></mc:AlternateContent></w:r></w:p>')).reports.map((r) => [r[0], r[3], r[4]]),
    [['org_docx4j_wml.R', 'mc:AlternateContent[1]/mc:Choice[1]', 'stray']], "a string in a run's Choice, by its host's set");
  assert.deepEqual(await dropped('<w:p>\n  <w:r>\n    <w:t>a</w:t>\n  </w:r>\n</w:p>'), { reports: [], callerSaw: [] }, 'indentation is not a string');

  console.log("CR-017: docx4j CR-064's sets by class with core-ts's name rule, held to the context; p, tc, tr, sdt and wml's interpolation refuse with docx4j's messages; onMisplaced on read and on save (before a container's children, so a string is reported before the runtime's throw), mc branches by their host's set, check 72's 18 forms; a file's string read where none is admitted reported as '#text' (jsonix 3.10.0); M7's nine read typed OK");
}

// CR-018: a w:sdt directly in a kept mc:AlternateContent branch, typed at its host's level, through jsonix-CR-014's
// wildcardTypeInfo (3.11.0): read by the host's lists, written with no xsi:type. docx4j CR-051 section 11.3's counterpart.
{
  const { HOST_LEVEL, SDT_AT_LEVEL, branchSdtType } = await import('../dist/branches.mjs');
  const { CONTAINERS } = await import('../dist/misplaced.mjs');
  const { textOf, walkAll, sdt, p } = await import('../dist/builders/wml.mjs');
  const { compareCanonically } = await import('./lib/canonical.mjs');
  const context = await getContext();
  const all = context.modules.flatMap((m) => m.typeInfos ?? []);
  const propertiesOf = (ti) => { const out = []; for (let t = ti; t; t = t.baseTypeInfo) out.push(...(t.properties ?? [])); return out; };
  const LEVEL = Object.fromEntries(Object.entries(SDT_AT_LEVEL).map(([level, type]) => [type, level]));

  // The context: HOST_LEVEL is every element whose list declares w:sdt, at the level of the class it declares there,
  // but w:sdtContent and w:customXml, whose level is their host's.
  const sdtLevelOf = new Map();
  for (const ti of all) for (const property of propertiesOf(ti)) for (const e of property.elementTypeInfos ?? []) {
    if (e.elementName.namespaceURI === W && e.elementName.localPart === 'sdt') sdtLevelOf.set(ti.name, LEVEL[e.typeInfo.name]);
  }
  const hosts = {};
  const noteHost = (qn, info) => { if (qn?.namespaceURI === W && sdtLevelOf.has(info?.name) && qn.localPart !== 'sdtContent' && qn.localPart !== 'customXml') hosts[qn.localPart] = sdtLevelOf.get(info.name); };
  for (const m of context.modules) {
    for (const ti of m.typeInfos ?? []) for (const property of ti.properties ?? []) { noteHost(property.elementName, property.typeInfo); for (const e of property.elementTypeInfos ?? []) noteHost(e.elementName, e.typeInfo); }
    for (const e of m.elementInfos ?? []) noteHost(e.elementName, e.typeInfo);
  }
  assert.deepEqual(Object.fromEntries(Object.entries(hosts).sort()), Object.fromEntries(Object.entries(HOST_LEVEL).sort()), 'HOST_LEVEL is the context\'s');
  // And w:sdt is the only name a CR-017 container's list declares as another class than the global declaration gives
  // (the others agree, or aren't global and stay DOM in a branch), so answering for it alone covers every branch.
  const differing = new Set();
  for (const [type, spec] of Object.entries(CONTAINERS)) {
    for (const e of propertiesOf(context.getTypeInfoByName(type)).find((property) => property.name === spec.list)?.elementTypeInfos ?? []) {
      const global = context.getElementInfo(e.elementName);
      if (global && global.typeInfo !== e.typeInfo) differing.add(`{${e.elementName.namespaceURI}}${e.elementName.localPart}`);
    }
  }
  assert.deepEqual([...differing], [`{${W}}sdt`], 'w:sdt is the only name a branch would type otherwise than its host');
  assert.equal(branchSdtType({ namespaceURI: W, localPart: 'p' }, null), undefined, 'only w:sdt is answered');

  const P = (text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const ac = (choice, fallback = '') => `<mc:AlternateContent><mc:Choice Requires="w14">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
  const docOf = (inner) => `<w:document xmlns:w="${W}" xmlns:mc="${MC}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"><w:body>${inner}</w:body></w:document>`;
  const sdtTypes = (tree) => { const types = []; walkAll(unwrap(tree), (v) => { if (/^org_docx4j_wml\.(Sdt(Block|Run)|CTSdt(Row|Cell)|SdtContentBlock|CTSdtContent(Run|Row|Cell)|CTCustomXml(Block|Run|Row|Cell))$/.test(v?.TYPE_NAME ?? '')) types.push(v.TYPE_NAME.replace('org_docx4j_wml.', '')); }); return types; };
  const forms = {
    run: [`<w:p><w:r><w:t>before </w:t></w:r>${ac('<w:sdt><w:sdtContent><w:r><w:t>IN CONTROL</w:t></w:r><w:customXml w:element="e"><w:sdt><w:sdtContent><w:r><w:t> NESTED</w:t></w:r></w:sdtContent></w:sdt></w:customXml></w:sdtContent></w:sdt>', '<w:r><w:t>F</w:t></w:r>')}<w:r><w:t> after</w:t></w:r></w:p>`,
      ['SdtRun', 'CTSdtContentRun', 'CTCustomXmlRun', 'SdtRun', 'CTSdtContentRun'], 'before IN CONTROL NESTED after'],
    row: [`<w:tbl><w:tr><w:tc>${P('A1')}</w:tc></w:tr>${ac(`<w:sdt><w:sdtContent><w:tr><w:tc>${P('B1')}</w:tc></w:tr></w:sdtContent></w:sdt>`)}</w:tbl>`, ['CTSdtRow', 'CTSdtContentRow']],
    cell: [`<w:tbl><w:tr><w:tc>${P('A1')}</w:tc>${ac(`<w:sdt><w:sdtContent><w:tc><w:sdt><w:sdtContent>${P('C')}</w:sdtContent></w:sdt></w:tc></w:sdtContent></w:sdt>`)}</w:tr></w:tbl>`,
      ['CTSdtCell', 'CTSdtContentCell', 'SdtBlock', 'SdtContentBlock']],
    block: [`${P('before')}${ac(`<w:sdt><w:sdtContent>${P('IN')}</w:sdtContent></w:sdt>`, P('F'))}`, ['SdtBlock', 'SdtContentBlock']],
    'a branch in a branch\'s control': [`<w:p>${ac(`<w:sdt><w:sdtContent>${ac('<w:sdt><w:sdtContent><w:r><w:t>DEEP</w:t></w:r></w:sdtContent></w:sdt>')}</w:sdtContent></w:sdt>`)}</w:p>`,
      ['SdtRun', 'CTSdtContentRun', 'SdtRun', 'CTSdtContentRun'], 'DEEP'],
    'below a paragraph in a branch': [ac(`<w:p><w:sdt><w:sdtContent><w:r><w:t>IN P</w:t></w:r></w:sdtContent></w:sdt></w:p>`, P('F')), ['SdtRun', 'CTSdtContentRun']],
  };
  for (const [form, [inner, types, text]] of Object.entries(forms)) {
    const xml = docOf(inner);
    const reports = [];
    const tree = await unmarshalString(xml, { onMisplaced: (report) => reports.push(report.message) });
    assert.deepEqual(sdtTypes(tree), types, `${form}: read at its host's level`);
    if (text !== undefined) assert.equal(textOf(unwrap(tree)), text, `${form}: textOf`);
    const saved = await marshalString(tree, { onMisplaced: (report) => reports.push(report.message) });
    assert.deepEqual(reports, [], `${form}: nothing misplaced`);
    assert.ok(!saved.includes('xsi:type'), `${form}: no xsi:type`);
    const same = compareCanonically(xml, saved);
    assert.ok(same.equal, `${form}: saved as read (${JSON.stringify(same)})`);
  }

  // PARENT, a caller's onElement seeing the final class, and a nested Choice's CR-011 record kept through a control.
  const seen = [];
  const nested = await unmarshalString(docOf(`<w:p>${ac(`<w:sdt><w:sdtContent><mc:AlternateContent><mc:Choice xmlns:zz9="urn:example:zz9" Requires="zz9"><w:r><w:t>z</w:t></w:r></mc:Choice><mc:Fallback/></mc:AlternateContent></w:sdtContent></w:sdt>`)}</w:p>`),
    { onElement: (element, value) => { if (element.localName === 'sdt') seen.push(value.TYPE_NAME); } });
  assert.deepEqual(seen, ['org_docx4j_wml.SdtRun'], "a caller's onElement sees the class the host's level gives");
  const control = unwrap(nested).body.content[0].value.content[0].value.choice[0].any[0].value;
  assert.equal(control.sdtContent.PARENT, control, 'PARENT');
  assert.equal(control.PARENT.TYPE_NAME, 'org_docx4j_mce.AlternateContent.Choice');
  assert.match(await marshalString(nested), /<mc:Choice xmlns:zz9="urn:example:zz9" Requires="zz9">/, "the nested Choice's source-only prefix is still declared on it (CR-011, CR-012)");

  // A caller's own answer comes first; a control of another class in a branch keeps its xsi:type, and CR-017 reports it
  // as it would outside a branch (B3: the allowances are retired).
  const callerTree = await unmarshalString(docOf(`<w:p>${ac('<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>')}</w:p>`),
    { wildcardTypeInfo: (name) => (name.localPart === 'sdt' ? context.getTypeInfoByName('org_docx4j_wml.SdtBlock') : undefined) });
  assert.deepEqual(sdtTypes(callerTree).slice(0, 1), ['SdtBlock'], "a caller's answer first");
  const misplacedTree = await unmarshalString(docOf(`<w:p>${ac('<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>')}</w:p>`));
  const choiceItems = unwrap(misplacedTree).body.content[0].value.content[0].value.choice[0].any;
  choiceItems[0] = sdt([p('a')], { id: 1 }); // a block-level control, built by code, in a paragraph's Choice
  const misplacedReports = [];
  const misplacedXml = await marshalString(misplacedTree, { onMisplaced: (report) => misplacedReports.push([report.path, report.message]) });
  assert.deepEqual(misplacedReports, [['/w:document/w:body[1]/w:p[1]/mc:AlternateContent[1]/mc:Choice[1]/w:sdt[1]',
    "You can't add a block-level content control (SdtBlock) to a paragraph (w:p); it goes beside a paragraph (in the body, a cell, a header or the like); a run-level content control (SdtRun) goes here."]]);
  assert.match(misplacedXml, /<w:sdt xsi:type="w:SdtBlock">/, 'written with the xsi:type its class differs by');

  console.log("CR-018: a w:sdt in a kept mc branch typed at its host's level (run, row, cell; nested; HOST_LEVEL held to the context) through jsonix-CR-014's wildcardTypeInfo, saved as read with no xsi:type; textOf reads it; a caller's answer first; CR-017 tests branches as their host's own OK");
}

// CR-019: w:stylePaneFormatFilter's fifteen attributes, kept. docx4j's wml.xsd types the element CT_StylePaneFilter (its CR-078),
// so all sixteen are read and written as the source spells them, and nothing keeps w:val and the attributes in step (D3).
{
  const WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const settingsOf = (inner) => `<w:settings xmlns:w="${WML}">${inner}</w:settings>`;
  const filterOf = (element) => unwrap(element).stylePaneFormatFilter;
  const attributesOf = (xml) => Object.fromEntries([...xml.match(/<w:stylePaneFormatFilter[^>]*>/)[0].matchAll(/w:(\w+)="([^"]*)"/g)].map(([, name, value]) => [name, value]));
  // Word's own form, as NumberingImplicitNumId.docx holds it: 3F01, each attribute one bit of it.
  const WORDS = {
    val: '3F01', allStyles: '1', customStyles: '0', latentStyles: '0', stylesInUse: '0', headingStyles: '0', numberingStyles: '0', tableStyles: '0',
    directFormattingOnRuns: '1', directFormattingOnParagraphs: '1', directFormattingOnNumbering: '1', directFormattingOnTables: '1',
    clearFormatting: '1', top3HeadingStyles: '1', visibleStyles: '0', alternateStyleNames: '0',
  };
  const filterXml = (attributes) => settingsOf(`<w:stylePaneFormatFilter ${Object.entries(attributes).map(([name, value]) => `w:${name}="${value}"`).join(' ')}/>`);

  const classInfo = (await getContext()).getTypeInfoByName('org_docx4j_wml.CTStylePaneFilter');
  assert.deepEqual(classInfo.properties.map((property) => property.name).sort(), Object.keys(WORDS).sort(), 'the sixteen, and no more');

  const dropped = [];
  const read = await unmarshalString(filterXml(WORDS), { onUnexpectedAttribute: (name) => dropped.push(name.localPart) });
  assert.deepEqual(dropped, [], 'nothing dropped');
  assert.equal(filterOf(read).TYPE_NAME, 'org_docx4j_wml.CTStylePaneFilter');
  assert.equal(filterOf(read).allStyles, '1', 'held as spelled');
  assert.equal(filterOf(read).val, '3F01');
  assert.deepEqual(attributesOf(await marshalString(read)), WORDS, "written as Word's form");

  const spelled = { allStyles: 'on', customStyles: 'off', latentStyles: 'true', stylesInUse: 'false' };
  assert.deepEqual(attributesOf(await marshalString(await unmarshalString(filterXml(spelled)))), spelled, "s:ST_OnOff's spellings kept (D2)");

  const noVal = await unmarshalString(filterXml({ allStyles: '1' }));
  assert.equal(filterOf(noVal).val, undefined, 'w:val is optional');
  assert.deepEqual(attributesOf(await marshalString(noVal)), { allStyles: '1' });

  // D3. Word ignores w:val when any attribute is beside it (docx4j CR-078), so a caller changing val alone changes nothing Word reads.
  const outOfStep = await unmarshalString(filterXml(WORDS));
  filterOf(outOfStep).val = 'FFFF';
  assert.deepEqual(attributesOf(await marshalString(outOfStep)), { ...WORDS, val: 'FFFF' }, 'written as given: neither derives from the other');

  for (const val of ['0000', 'name']) {
    const sort = await unmarshalString(settingsOf(`<w:stylePaneSortMethod w:val="${val}"/>`));
    assert.equal(unwrap(sort).stylePaneSortMethod.TYPE_NAME, 'org_docx4j_wml.CTShortHexNumber', 'w:stylePaneSortMethod keeps its type');
    assert.match(await marshalString(sort), new RegExp(`<w:stylePaneSortMethod w:val="${val}"/>`));
  }

  console.log("CR-019: w:stylePaneFormatFilter's sixteen attributes read and written as spelled; w:val optional and unsynchronised; w:stylePaneSortMethod unchanged");
}

// CR-027: docx4j CR-088's schema. ISO/IEC 29500's password attributes, w:cnfStyle's twelve, and a list level's custom
// number format, which Word writes in an mc:AlternateContent in the w:lvl: each kept, where 0.10.0 dropped it.
{
  const { mcBranchOf } = await import('../dist/builders/wml.mjs');
  const NS = `xmlns:w="${W}" xmlns:mc="${MC}" xmlns:w14="${W14}"`;
  const read = async (xml) => {
    const lost = [];
    const element = await unmarshalString(xml, { onUnexpectedAttribute: () => lost.push('attribute'), onUnexpectedElement: () => lost.push('element'), onWordReading: (r) => lost.push(r.text) });
    return { element, value: unwrap(element), lost, written: await marshalString(element) };
  };

  // The passwords, on both elements, beside the older form's attributes.
  const PASSWORD = { algorithmName: 'SHA-512', hashValue: [0, 1, 2], saltValue: [3, 4, 5], spinCount: 100000 };
  const iso = 'w:algorithmName="SHA-512" w:hashValue="AAEC" w:saltValue="AwQF" w:spinCount="100000"';
  const settings = await read(`<w:settings ${NS}><w:writeProtection ${iso}/><w:documentProtection w:edit="readOnly" w:enforcement="1" ${iso} w:hash="AAEC"/></w:settings>`);
  assert.deepEqual(settings.lost, []);
  for (const name of ['writeProtection', 'documentProtection']) {
    const { algorithmName, hashValue, saltValue, spinCount } = settings.value[name];
    assert.deepEqual({ algorithmName, hashValue: [...hashValue], saltValue: [...saltValue], spinCount }, PASSWORD, name);
    const tag = settings.written.match(new RegExp(`<w:${name} [^>]*>`))[0];
    for (const attribute of iso.split(' ')) assert.ok(tag.includes(attribute), `${name} writes ${attribute}`);
  }
  assert.deepEqual([...settings.value.documentProtection.hash], [0, 1, 2], "the older form's w:hash beside it");

  // w:cnfStyle: the twelve as spelled, w:val optional, neither kept in step with the other.
  const TWELVE = ['firstRow', 'lastRow', 'firstColumn', 'lastColumn', 'oddVBand', 'evenVBand', 'oddHBand', 'evenHBand', 'firstRowFirstColumn', 'firstRowLastColumn', 'lastRowFirstColumn', 'lastRowLastColumn'];
  const twelve = TWELVE.map((name, i) => `w:${name}="${['1', '0', 'true', 'off'][i % 4]}"`);
  const cnf = (attributes) => read(`<w:p ${NS}><w:pPr><w:cnfStyle ${attributes}/></w:pPr></w:p>`);
  const alone = await cnf(twelve.join(' '));
  assert.deepEqual(alone.lost, []);
  assert.deepEqual(TWELVE.map((name) => alone.value.pPr.cnfStyle[name]), TWELVE.map((_, i) => ['1', '0', 'true', 'off'][i % 4]));
  assert.equal(alone.value.pPr.cnfStyle.val, undefined);
  for (const attribute of twelve) assert.ok(alone.written.includes(attribute), attribute);
  assert.doesNotMatch(alone.written, /w:val=/, 'no w:val made up');
  const both = await cnf('w:val="100000000000" w:firstRow="0"');
  assert.match(both.written, /<w:cnfStyle w:firstRow="0" w:val="100000000000"\/>/, 'disagreeing, written as given');

  // A level's custom format as Word writes it: no numFmt, both branches typed and kept, and the Choice is Word's.
  const level = (numFmt) => read(`<w:numbering ${NS} mc:Ignorable="w14"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>${numFmt}<w:lvlText w:val="%1."/></w:lvl></w:abstractNum></w:numbering>`);
  const FORMAT = '001, 002, 003, ...';
  const word = await level(`<mc:AlternateContent><mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="${FORMAT}"/></mc:Choice><mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>`);
  assert.deepEqual(word.lost, []);
  const lvl = word.value.abstractNum[0].lvl[0];
  assert.equal(lvl.numFmt, undefined, 'a level in Word\'s form has no numFmt of its own');
  assert.equal(lvl.alternateContent.PARENT, lvl);
  const [choice] = lvl.alternateContent.choice;
  const custom = choice.any[0].value;
  assert.deepEqual([custom.TYPE_NAME, custom.val, custom.format, custom.PARENT === choice], ['org_docx4j_wml.NumFmt', 'custom', FORMAT, true]);
  assert.deepEqual([lvl.alternateContent.fallback.any[0].value.TYPE_NAME, lvl.alternateContent.fallback.any[0].value.val], ['org_docx4j_wml.NumFmt', 'decimal']);
  assert.equal(mcBranchOf(lvl.alternateContent)[0].value, custom, 'mcBranchOf takes the w14 Choice');
  assert.match(word.written, /<w:start w:val="1"\/><mc:AlternateContent><mc:Choice Requires="w14"><w:numFmt w:format="001, 002, 003, \.\.\." w:val="custom"\/><\/mc:Choice><mc:Fallback><w:numFmt w:val="decimal"\/><\/mc:Fallback><\/mc:AlternateContent><w:lvlText /);
  for (const [xml, val, format] of [[`<w:numFmt w:val="custom" w:format="${FORMAT}"/>`, 'custom', FORMAT], ['<w:numFmt w:val="bahtText"/>', 'bahtText', undefined], ['<w:numFmt w:val="dollarText"/>', 'dollarText', undefined]]) {
    const bare = await level(xml);
    assert.deepEqual(bare.lost, []);
    const { numFmt } = bare.value.abstractNum[0].lvl[0];
    assert.deepEqual([numFmt.val, numFmt.format], [val, format]);
    assert.ok(bare.written.includes(`w:val="${val}"/>`), `${val} written, where 0.10.0 wrote <w:numFmt/>`);
  }
  // A value no edition has is still refused, reported and left out.
  const unknown = await level('<w:numFmt w:val="nonsense"/>');
  assert.deepEqual([unknown.lost, unknown.value.abstractNum[0].lvl[0].numFmt.val], [['nonsense'], undefined]);
  console.log("CR-027: ISO's passwords, w:cnfStyle's twelve and a level's custom number format, in Word's mc:AlternateContent and bare, read typed and written whole OK");
}

// CR-028: a date xsd:dateTime refuses in a date attribute of Word's own, which failed the part up to 0.11.0, read as Word 365 reads it.
// Here, docx4j's probe (its CR-067 section 12.2, test/fixtures/cr067-dates/) and each attribute; test/word365-dates.mjs has the round.
{
  const { wordInvalidValue } = await import('../dist/index.mjs');
  const NS = `xmlns:w="${W}" xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du"`;
  const clockOf = ({ year, month, day, hour, minute }) => [year, month, day, hour, minute];
  const datesOf = (value, found = []) => {
    if (Array.isArray(value)) for (const v of value) datesOf(v, found);
    else if (value && typeof value === 'object') for (const [key, v] of Object.entries(value)) {
      if (key === 'PARENT') continue;
      if (['date', 'fullDate'].includes(key) && v?.year !== undefined) found.push(v); else datesOf(v, found);
    }
    return found;
  };

  // The probe against Word's save of it, the oracle: three revisions and three date controls, to the minute, as Word keeps them.
  // (Each control's text is its value, and Word's save takes w:fullDate from the text: CR-028 section 2.3.)
  const part = (which) => readFileSync(new URL(`./fixtures/cr067-dates/${which}/word/document.xml`, import.meta.url), 'utf8');
  const records = [];
  const element = await unmarshalString(part('source'), { onWordReading: (r) => records.push([r.element.nodeName, r.attribute.localPart, r.text, r.value, r.kind]) });
  const word = datesOf(await unmarshalString(part('word365'), { onWordReading: () => assert.fail("Word's save has nothing to read by rule") }));
  assert.equal(word.length, 6);
  assert.deepEqual(datesOf(element).map(clockOf), word.map(clockOf), "each date's clock is the one Word's save writes");
  assert.deepEqual(records, [['w:ins', 'date'], ['w:date', 'fullDate']].map((at) => [...at, '2024-02-03', '2024-02-03T00:00:00', 'value.kept.invalid']));
  const written = await marshalString(element);
  assert.deepEqual([...written.matchAll(/ w:(?:date|fullDate)="([^"]*)"/g)].map((m) => m[1]), [1, 2].flatMap(() => ['2024-02-03T00:00:00', '2025-06-07T08:09:10', '2025-01-02T03:04:05Z']), 'written with its midnight, the others as read');
  await unmarshalString(written, { onWordReading: () => assert.fail('read again, nothing read by rule') });

  // Every date attribute of Word's own mappings, with no callback passed: the same value as the midnight written out.
  const W16CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
  const ATTRIBUTES = {
    'org_docx4j_wml.CTTrackChange.date': [(v) => `<w:p ${NS}><w:ins w:id="1" w:author="A" w:date="${v}"/></w:p>`, (value) => unwrap(value.content[0]).date],
    'org_docx4j_wml.CTTrackChange.dateUtc': [(v) => `<w:p ${NS}><w:ins w:id="1" w:author="A" w16du:dateUtc="${v}"/></w:p>`, (value) => unwrap(value.content[0]).dateUtc],
    'org_docx4j_wml.CTSdtDate.fullDate': [(v) => `<w:p ${NS}><w:sdt><w:sdtPr><w:date w:fullDate="${v}"/></w:sdtPr></w:sdt></w:p>`, (value) => datesOf(value)[0]],
    'org_docx4j_wml.CTMoveBookmark.date': [(v) => `<w:p ${NS}><w:moveFromRangeStart w:id="1" w:name="m" w:author="A" w:date="${v}"/></w:p>`, (value) => unwrap(value.content[0]).date],
    'org_docx4j_w16cex.CTCommentExtensible.dateUtc': [(v) => `<w16cex:commentsExtensible xmlns:w16cex="${W16CEX}"><w16cex:commentExtensible w16cex:durableId="00000001" w16cex:dateUtc="${v}"/></w16cex:commentsExtensible>`, (value) => value.commentExtensible[0].dateUtc],
  };
  const FORMS = {
    '2024-02-03Z': '2024-02-03T00:00:00', '2024-02-03+11:00': '2024-02-03T00:00:00', '2024-02-03 10:11:12': '2024-02-03T00:00:00', 20240203: '2024-02-03T00:00:00',
    '2024-02': '2024-02-01T00:00:00', 2024: '2024-01-01T00:00:00', '2024-2-3T10:11:12Z': '2024-01-01T00:00:00',
    '2024-02-03T10:11': '2024-02-03T10:11:00', '2024-02-03T10:11Z': '2024-02-03T10:11:00Z', '2024-02-03T10:11:12+0500': '2024-02-03T10:11:12+05:00',
    '2024-02-30T10:11:12Z': '2024-02-30T10:11:12Z', '2024-13-01T10:11:12.5Z': '2024-13-01T10:11:12.5Z', '2024-02-03T24:00:00Z': '2024-02-03T24:00:00Z', '2024-02-30': '2024-02-30T00:00:00',
    '': undefined, '0-00-00T00:00:00Z': undefined, '0000-00-00T00:00:00Z': undefined, '2024-00-03': undefined, '2024-02-00': undefined, yesterday: undefined, '03/02/2024': undefined,
    ' 2024-02-03': undefined, '2024-02-03T10:11:12Z ': undefined, '2024-02-03T10': undefined,
  };
  const { typeInfos } = await getContext();
  const declared = Object.values(typeInfos).filter((t) => /^org_docx4j_(wml|w14|w15|w15symex|w16|w16cex|w16cid)$/.test(t.module?.name) && Array.isArray(t.properties))
    .flatMap((t) => t.properties.filter((q) => q.attributeName && q.typeInfo?.name === 'DateTime').map((q) => `${t.name}.${q.name}`));
  assert.deepEqual(declared.sort(), Object.keys(ATTRIBUTES).sort(), 'the date attributes of the mappings Word reads');
  for (const [name, [xmlOf, dateOf]] of Object.entries(ATTRIBUTES)) {
    const alone = dateOf(unwrap(await unmarshalString(xmlOf('2024-02-03'))));
    assert.deepEqual([alone.hour, alone.minute, alone.second, alone.timezone], [0, 0, 0, NaN], name);
    assert.deepEqual(alone, dateOf(unwrap(await unmarshalString(xmlOf('2024-02-03T00:00:00')))), name);
    // The other forms, each with what a save writes: undefined where the value is dropped. No text fails the part.
    for (const [text, saved] of Object.entries(FORMS)) {
      const reports = [];
      const read = await unmarshalString(xmlOf(text), { onWordReading: (r) => reports.push([r.text, r.value, r.kind]) });
      assert.deepEqual(reports, [[text, saved, 'value.kept.invalid']], `${name} ${JSON.stringify(text)}`);
      for (const tree of [read, deepCopy(read)]) assert.equal(/ (?:w|w16du|w16cex):(?:date|dateUtc|fullDate)="([^"]*)"/.exec(await marshalString(tree))?.[1], saved, `${name} ${JSON.stringify(text)}, written`);
    }
  }
  // A date there isn't is held in the calendar's own fields; one there is, is the runtime's calendar.
  const [insertionOf, insertionDate] = ATTRIBUTES['org_docx4j_wml.CTTrackChange.date'];
  const held = async (text) => insertionDate(unwrap(await unmarshalString(insertionOf(text))));
  assert.deepEqual(await held('2024-02-30T10:11:12.5-0330'), { year: 2024, month: 2, day: 30, hour: 10, minute: 11, second: 12, fractionalSecond: 0.5, timezone: -210 });
  assert.deepEqual(await held('2024-02-30'), { year: 2024, month: 2, day: 30, hour: 0, minute: 0, second: 0, fractionalSecond: 0, timezone: NaN });
  assert.equal((await held('2024-02-03T24:00:00Z')).timezone, 0);
  assert.deepEqual(await held('2024-02-03T10:11:12+0500'), await held('2024-02-03T10:11:12+05:00'));

  // Any other mapping's dates are as before, and a caller's own onInvalidValue comes first.
  await assert.rejects(unmarshalString('<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cm authorId="0" dt="2024-02-03" idx="1"/></p:cmLst>'), /does not match/, "a presentation comment's dt");
  const [insOf, dateOf] = ATTRIBUTES['org_docx4j_wml.CTTrackChange.date'];
  assert.equal(dateOf(unwrap(await unmarshalString(insOf('2024-02-03'), { onInvalidValue: () => undefined, onWordReading: () => assert.fail('not called beside its own') }))), undefined);
  assert.equal(dateOf(unwrap(await unmarshalString(insOf('2024-02-03'), { onInvalidValue: (...a) => wordInvalidValue(...a) }))).day, 3, "a caller's composing wordInvalidValue");
  console.log(`CR-028: a date xsd:dateTime refuses read as Word 365 reads it, or left out, in the ${declared.length} date attributes of Word's own mappings OK`);
}

// CR-020: a character XML 1.0 excludes, refused when the facade writes a string.
{
  const { marshalNode } = await import('../dist/index.mjs');
  const { wml, r } = await import('../dist/builders/wml.mjs');
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const documentOf = (text) => `<w:document ${NS}><w:body><w:p><w:bookmarkStart w:id="1" w:name="b"/><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`;
  const childrenOf = (document) => { const p = unwrap(document).body.content[0]; return (p.value ?? p).content; };
  const holding = async (text) => {
    const document = await unmarshalString(documentOf('x'));
    const run = childrenOf(document)[1];
    (run.value ?? run).content[0].value.value = text;
    return document;
  };
  const refuses = (code) => (e) => e instanceof RangeError && e.message.includes(`holds U+${code}, which XML 1.0 excludes`);

  for (const code of [0x0000, 0x0008, 0x000B, 0x000C, 0x000E, 0x001F, 0xFFFE, 0xFFFF, 0xD83D, 0xDE00]) {
    const hex = code.toString(16).toUpperCase().padStart(4, '0');
    await assert.rejects(marshalString(await holding(`a${String.fromCharCode(code)}b`)), refuses(hex), `U+${hex} refused`);
  }
  for (const text of ['a\tb', 'a\nb', 'a\rb', 'a\u007Fb', 'a\u0085b', 'a b', 'a퟿b', 'ab', 'a�b', 'a\u{1F600}b', 'a\u{10FFFF}b']) {
    await marshalString(await holding(text));
  }

  const inAttribute = await unmarshalString(documentOf('x'));
  const bookmark = childrenOf(inAttribute)[0];
  (bookmark.value ?? bookmark).name = 'a\u000Bb';
  await assert.rejects(marshalString(inAttribute), refuses('000B'), 'in an attribute');

  const fromFile = await unmarshalString(documentOf('a\u000Bb'));
  await assert.rejects(marshalString(fromFile), refuses('000B'), 'read from a file, then written');

  const held = await marshalString(fromFile, { checkCharacters: false });
  assert.ok(held.includes('a\u000Bb'), 'checkCharacters: false writes the string as held');
  await assert.rejects(marshalString(fromFile), (e) => e.message.startsWith('The XML holds') && e.message.includes(`(character ${held.indexOf('\u000B')}, after "`)
    && e.message.includes('<w:t>a"'), 'the message gives the position and what comes before');

  assert.equal((await marshalNode(fromFile)).nodeName, 'w:document', 'marshalNode writes no string, so it is not checked (D3)');
  await assert.rejects(wml`<w:p>${r('a\u000Bb')}</w:p>`, refuses('000B'), "wml()'s interpolation, since a browser's parser couldn't read it back (D4)");

  const part = (name, data) => `<pkg:part pkg:name="${name}" pkg:contentType="application/xml"><pkg:xmlData>${data}</pkg:xmlData></pkg:part>`;
  const packageOf = (...parts) => `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">${parts.join('')}</pkg:package>`;
  await assert.rejects(marshalPackage(await unmarshalPackage(packageOf(part('/word/document.xml', documentOf('x')), part('/word/typed.xml', documentOf('a\u000Bb'))))),
    (e) => e instanceof RangeError && e.message.startsWith('Part /word/typed.xml holds U+000B'), 'a typed part, named');
  await assert.rejects(marshalPackage(await unmarshalPackage(packageOf(part('/customXml/item1.xml', '<z:v xmlns:z="urn:z">a\u000Bb</z:v>')))),
    (e) => e instanceof RangeError && e.message.startsWith('Part /customXml/item1.xml holds U+000B'), 'a part left as DOM');
  await marshalPackage(await unmarshalPackage(packageOf(part('/word/document.xml', documentOf('fine')))));

  console.log("CR-020: characters XML 1.0 excludes refused by marshalString, marshalPackage and wml()'s interpolation, naming the character and the part; checkCharacters: false and marshalNode as before");
}

// CR-023: malformed XML refused on every read. These are the documents a browser's DOMParser returns, as Chromium and Firefox
// returned them (2026-11-07), written out so xmldom can read them: nothing here runs in a browser.
{
  const { wml, textOf } = await import('../dist/builders/wml.mjs');
  const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const chromiumError = '<parsererror xmlns="http://www.w3.org/1999/xhtml" style="display: block"><h3>This page contains the following errors:</h3>'
    + '<div style="font-family:monospace">error on line 1 at column 146: Invalid character U+000B\n</div><h3>Below is a rendering of the page up to the first error.</h3></parsererror>';
  const paragraph = '<w:p><w:r><w:t>FIRST</w:t></w:r></w:p>';
  const chromium = `<w:document ${W_NS}>${chromiumError}<w:body>${paragraph}</w:body></w:document>`;
  const chromiumNoRoot = `<html xmlns="http://www.w3.org/1999/xhtml"><body>${chromiumError}</body></html>`;
  const firefox = '<parsererror xmlns="http://www.mozilla.org/newlayout/xml/parsererror.xml" dir="ltr">XML Parsing Error: not well-formed\n'
    + 'Location: about:blank\nLine Number 1, Column 146:<sourcetext>&lt;w:document&gt;a long source line\n---^</sourcetext></parsererror>';
  const chromiumSays = (e) => e instanceof SyntaxError && e.message === 'Malformed XML: error on line 1 at column 146: Invalid character U+000B';
  const firefoxSays = (e) => e instanceof SyntaxError && e.message === 'Malformed XML: XML Parsing Error: not well-formed Location: about:blank Line Number 1, Column 146:';

  await assert.rejects(unmarshalString(chromium), chromiumSays, "Chromium's document, which read as the paragraphs before the fault");
  await assert.rejects(unmarshalString(chromiumNoRoot), chromiumSays, 'Chromium with nothing parsed');
  await assert.rejects(unmarshalString(firefox), firefoxSays, "Firefox's, without its source line");
  await assert.rejects(unmarshalPackage(`<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">${chromiumError}</pkg:package>`), chromiumSays, 'a package');
  await assert.rejects(wml(chromiumError), chromiumSays, "wml()'s parse");

  const node = Jsonix.DOM.parse(chromium);
  await assert.rejects(unmarshalNode(node), chromiumSays, 'unmarshalNode, a document');
  await assert.rejects(unmarshalNode(node.documentElement), chromiumSays, 'unmarshalNode, its root');

  const elsewhere = await unmarshalString(`<w:document ${W_NS}><x:parsererror xmlns:x="urn:x"/><w:body>${paragraph}</w:body></w:document>`);
  assert.equal(textOf(elsewhere.value), 'FIRST', 'a parsererror in another namespace is only an element');
  await assert.rejects(unmarshalString('<w:document'), (e) => !(e instanceof SyntaxError), "xmldom's own throw is left as it is");
  console.log('CR-023: the documents Chromium and Firefox give for malformed XML refused by unmarshalString, unmarshalNode, unmarshalPackage and wml(), with the parser\'s message');
}

// CR-021: mcBranchOf by namespace, over the understood set, selecting nothing as Word does.
{
  const { requiresNamespaces } = await import('../dist/index.mjs');
  const { wml, mcBranchOf, textOf, UNDERSTOOD_NAMESPACES } = await import('../dist/builders/wml.mjs');
  const WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
  const C16R2 = 'http://schemas.microsoft.com/office/drawing/2015/06/chart';
  const CX5 = 'http://schemas.microsoft.com/office/drawing/2016/5/11/chartex';
  const choice = (requires, words = 'choice') => `<mc:Choice Requires="${requires}"><w:r><w:t>${words}</w:t></w:r></mc:Choice>`;
  const fallback = '<mc:Fallback><w:r><w:t>fallback</w:t></w:r></mc:Fallback>';
  const altOf = async (branches, declarations = '') => unwrap(await unmarshalString(
    `<w:p xmlns:w="${WML}" xmlns:mc="${MC}" ${declarations}><mc:AlternateContent>${branches}</mc:AlternateContent></w:p>`)).content[0].value;
  const selected = (value, options) => { const branch = mcBranchOf(value, options); return branch && branch.map(textOf).join(''); };

  // The set: docx4j's, not the marshalling table.
  assert.equal(UNDERSTOOD_NAMESPACES.size, 114);
  assert.ok(UNDERSTOOD_NAMESPACES.has(C16R2) && UNDERSTOOD_NAMESPACES.has(W14), 'what Word understands');
  assert.ok(!UNDERSTOOD_NAMESPACES.has(CX5), 'cx5 is in NAMESPACE_PREFIXES, and Word does not understand it');
  const published = new URL('../../docx4j/docx4j-core/src/main/resources/org/docx4j/jaxb/understood-namespaces.txt', import.meta.url);
  let setHeld = 'docx4j not checked out beside';
  if (existsSync(published)) {
    const uris = readFileSync(published, 'utf8').split(/\r?\n/).map((line) => line.trim()).filter((line) => line && !line.startsWith('#'));
    assert.deepEqual([...UNDERSTOOD_NAMESPACES], uris, "docx4j's published list, in its order");
    setHeld = "held to docx4j's list";
  }

  // By namespace: the source's binding, then the table, then the aliases.
  const bound = await altOf(choice('q') + fallback, `xmlns:q="${W14}"`);
  assert.deepEqual(requiresNamespaces(bound.choice[0]), [W14], "the source's binding");
  assert.equal(selected(bound), 'choice', 'an understood namespace under any prefix');
  assert.deepEqual(requiresNamespaces(deepCopy(bound).choice[0]), [W14], 'a deepCopy keeps the record');
  assert.equal(selected(await altOf(choice('w14') + fallback, `xmlns:w14="${W14}"`)), 'choice', 'the conventional prefix, which leaves no record');
  const rebound = await altOf(choice('w14') + fallback, 'xmlns:w14="urn:other"');
  assert.deepEqual(requiresNamespaces(rebound.choice[0]), ['urn:other'], 'a table prefix bound to something else');
  assert.equal(selected(rebound), 'fallback');
  assert.equal(selected(await altOf(choice('c16r2') + fallback, `xmlns:c16r2="${C16R2}"`)), 'choice', 'understood, with no table entry');
  assert.equal(selected(await altOf(choice('cx5') + fallback, `xmlns:cx5="${CX5}"`)), 'fallback', 'in the table, not understood');
  assert.equal(selected(await altOf(choice(`w14 q`) + fallback, `xmlns:w14="${W14}" xmlns:q="urn:other"`)), 'fallback', 'every prefix must be understood');
  const [fragment] = await wml`<w:p xmlns:q="${W14}"><mc:AlternateContent>${wml.raw(choice('q'))}</mc:AlternateContent></w:p>`;
  assert.equal(selected(fragment.value.content[0].value), 'choice', 'a wml() fragment is read through the facade');

  // A tree built by hand: the table alone, and a prefix it doesn't hold is not understood (D4).
  assert.deepEqual(requiresNamespaces({ requires: 'wps w14' }), ['http://schemas.microsoft.com/office/word/2010/wordprocessingShape', W14]);
  assert.deepEqual(requiresNamespaces({ requires: 'x' }), ['http://schemas.openxmlformats.org/spreadsheetml/2006/main'], 'an alias');
  assert.deepEqual(requiresNamespaces({ requires: 'c16r2' }), [undefined], 'no table entry and no record');
  assert.deepEqual(requiresNamespaces({ requires: '  ' }), []);
  assert.equal(mcBranchOf({ choice: [{ requires: 'c16r2', any: [] }] }), undefined);
  assert.equal(mcBranchOf({ choice: [{ requires: '  ', any: [] }] }), undefined, 'an empty Requires is not understood (REQ-304)');

  // Nothing selected: undefined, and a report (REQ-305).
  const reports = [];
  const onNothingSelected = (report) => reports.push(report);
  const nothing = await altOf(choice('q') + choice('r wx') + choice('wx'), `xmlns:q="urn:one" xmlns:r="urn:two" xmlns:wx="urn:one"`);
  assert.equal(mcBranchOf(nothing, { onNothingSelected }), undefined);
  assert.deepEqual(reports.map((report) => report.namespaces), [['urn:one', 'urn:two']], 'each namespace once, in order');
  assert.equal(reports[0].value, nothing);
  reports.length = 0;
  mcBranchOf(bound, { onNothingSelected });
  mcBranchOf(rebound, { onNothingSelected });
  assert.equal(mcBranchOf(await altOf(''), { onNothingSelected }), undefined, 'no branches');
  assert.equal(reports.length, 0, 'a Choice, a Fallback or no branches at all: no report');

  // The root (rw-24): the third step is gone there too.
  const root = await unmarshalString(`<mc:AlternateContent xmlns:mc="${MC}" xmlns:w="${WML}" xmlns:z="urn:z"><mc:Choice Requires="z"><w:document><w:body/></w:document></mc:Choice></mc:AlternateContent>`);
  assert.equal(mcBranchOf(unwrap(root), { onNothingSelected }), undefined, 'an mc:AlternateContent root selecting nothing');
  assert.deepEqual(reports[0].namespaces, ['urn:z']);

  console.log(`CR-021: selection by namespace through CR-011's records, over the 114 of the understood set (${setHeld}); nothing selected, and reported, where nothing is understood and there is no Fallback`);
}

// CR-022: a child given more than once where the model holds one, read as Word 365 reads it (WD REQ-322), through
// jsonix-CR-016's onOverwrittenElement (3.13.0). docx4j's RepeatedChildren (17.3.6) is the counterpart, rule for rule;
// test/word365-repeated.mjs holds the reading to Word's saves.
{
  const { JOINED, MERGED_IN, MERGED, AS_THE_RUNTIME_LEAVES, FIRST_IN_HEADER_FOOTER, HEADER_FOOTER_STORIES, OTHER_STORIES } = await import('../dist/repeated.mjs');
  const { wordOverwritten } = await import('../dist/index.mjs');
  const { wml, textOf, walk, find } = await import('../dist/builders/wml.mjs');
  const WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const VML = 'urn:schemas-microsoft-com:vml';
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const context = await getContext();
  const propertiesOf = (ti) => { const out = []; for (let t = ti; t; t = t.baseTypeInfo) out.push(...(t.properties ?? [])); return out; };
  const propertyOf = (type, name) => propertiesOf(context.getTypeInfoByName(type)).find((property) => property.name === name);

  // The tables, held to the context: each pair a single-valued property of its holder; a joined one a class holding a content
  // list, a merged one a class MERGED names, and MERGED exactly the classes merged.
  for (const [holder, properties] of Object.entries(JOINED)) for (const name of Object.keys(properties)) {
    const property = propertyOf(holder, name);
    assert.ok(property && !property.collection, `${holder}.${name} is single-valued`);
    assert.ok(propertiesOf(property.typeInfo).some((p) => p.name === 'content' && p.collection), `${holder}.${name} holds a content list`);
  }
  const mergedTypes = new Set();
  for (const [holder, names] of Object.entries(MERGED_IN)) for (const name of names) {
    const property = propertyOf(holder, name);
    assert.ok(property && !property.collection, `${holder}.${name} is single-valued`);
    mergedTypes.add(property.typeInfo.name);
  }
  assert.deepEqual([...mergedTypes].sort(), [...MERGED].sort(), 'MERGED is the classes merged');
  for (const name of AS_THE_RUNTIME_LEAVES) assert.ok(propertyOf('org_docx4j_wml.TblPr', name), `TblPr.${name}`);
  assert.ok(propertyOf('org_docx4j_wml.SectPr', 'egHdrFtrReferences').collection, 'a w:sectPr\'s references are one list');

  const parentsWrong = (root) => {
    let walked = 0, wrong = 0;
    walk(root, (value, parent) => { if (value.TYPE_NAME && parent) { walked++; if (value.PARENT !== parent) wrong++; } });
    return { walked, wrong };
  };
  const doc = (body) => `<w:document xmlns:w="${WML}" xmlns:r="${REL}" xmlns:v="${VML}" xmlns:mc="${MC}">${body}</w:document>`;
  const para = (words, pPr = '') => `<w:p>${pPr}<w:r><w:t>${words}</w:t></w:r></w:p>`;

  // Three bodies: joined in order, the closing w:sectPr applied in order (the third's size with the second's orientation, the
  // first's margins), a body with none passed over, and only the first copy's references, a header and a footer together.
  const three = doc(
    `<w:body>${para('A')}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/>`
    + `<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body>`
    + `<w:body>${para('B')}</w:body>`
    + `<w:body>${para('C')}<w:sectPr><w:headerReference w:type="first" r:id="rId3"/><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:titlePg/></w:sectPr></w:body>`
    + `<w:body>${para('D')}<w:sectPr><w:footerReference w:type="even" r:id="rId4"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>`);
  const joined = await unmarshalString(three);
  const body = unwrap(joined).body;
  assert.equal(textOf(unwrap(joined)), 'A\nB\nC\nD', 'the bodies joined in order');
  assert.deepEqual({ ...body.sectPr.pgSz, TYPE_NAME: undefined }, { TYPE_NAME: undefined, w: 12240, h: 15840, orient: 'landscape' }, 'attribute by attribute');
  assert.equal(body.sectPr.pgMar.top, 1440, 'the first\'s w:pgMar stays');
  assert.ok(body.sectPr.titlePg, 'the third\'s w:titlePg stays');
  assert.deepEqual(body.sectPr.egHdrFtrReferences.map((ref) => [ref.TYPE_NAME.replace('org_docx4j_wml.', ''), ref.type, ref.id]),
    [['HeaderReference', 'default', 'rId1'], ['FooterReference', 'default', 'rId2']], 'only the first copy\'s references stand');
  assert.deepEqual(parentsWrong(unwrap(joined)), { walked: 19, wrong: 0 }, 'PARENT after the join: the body, four paragraphs, runs and texts, the w:sectPr, two references, w:pgSz, w:pgMar, w:titlePg');
  const written = await marshalString(joined);
  assert.equal(written.match(/<w:body>/g).length, 1);
  assert.equal(written.match(/<w:sectPr\b/g).length, 1);
  let overwritten = 0;
  await unmarshalString(written, { onOverwrittenElement() { overwritten++; } });
  assert.equal(overwritten, 0, 'a save read again repeats nothing');
  assert.equal(await marshalString(deepCopy(joined)), written, 'a deepCopy writes the same');

  // w:pPr in a paragraph: property by property, and w:ind, the mark's w:rPr and a w:sectPr in it merging in turn; w:rPr in a run,
  // its w:rFonts attribute by attribute, an off w:b replaced whole by a later <w:b/>.
  const merged = await unmarshalString(doc(`<w:body><w:p>`
    + `<w:pPr><w:jc w:val="center"/><w:ind w:left="720"/><w:rPr><w:b/></w:rPr><w:sectPr><w:pgSz w:orient="landscape"/></w:sectPr></w:pPr>`
    + `<w:pPr><w:spacing w:after="0"/><w:ind w:hanging="360"/><w:rPr><w:i/></w:rPr><w:sectPr><w:pgSz w:w="12240"/></w:sectPr></w:pPr>`
    + `<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:b w:val="0"/><w:color w:val="FF0000"/></w:rPr><w:rPr><w:rFonts w:hAnsi="Arial"/><w:b/></w:rPr><w:t>T</w:t></w:r>`
    + `</w:p></w:body>`));
  const p0 = unwrap(merged).body.content[0].value;
  const pPr = p0.pPr;
  assert.equal(pPr.jc.val, 'center');
  assert.equal(pPr.spacing.after, 0);
  assert.deepEqual([pPr.ind.left, pPr.ind.hanging], [720, 360]);
  assert.deepEqual([!!pPr.rPr.b, !!pPr.rPr.i], [true, true], 'the mark\'s w:rPr merges');
  assert.deepEqual([pPr.sectPr.pgSz.orient, pPr.sectPr.pgSz.w], ['landscape', 12240], 'a w:pPr\'s w:sectPr merges');
  const rPr = p0.content[0].value.rPr;
  assert.deepEqual([rPr.rFonts.ascii, rPr.rFonts.hAnsi], ['Arial', 'Arial']);
  assert.equal(rPr.b.val, undefined, 'the later <w:b/> whole: on');
  assert.equal(rPr.color.val, 'FF0000');
  assert.deepEqual(parentsWrong(unwrap(merged)), { walked: 17, wrong: 0 }, 'PARENT after the merges: the body, the paragraph, its w:pPr and five children, two in its w:rPr, one in its w:sectPr, the run, its w:rPr and three children, the text');

  // A child given twice in one parent: w:ind, w:numPr and the mark's w:rPr in one w:pPr, w:rFonts in a run's or a mark's w:rPr
  // (CR-026, docx4j's round reparts-w1 T6), w:pgSz in one w:sectPr merge.
  const oneParent = unwrap(await unmarshalString(doc(`<w:body><w:p><w:pPr>`
    + `<w:numPr><w:ilvl w:val="1"/></w:numPr><w:numPr><w:numId w:val="2"/></w:numPr><w:ind w:left="720"/><w:ind w:right="360"/>`
    + `<w:rPr><w:rFonts w:ascii="Arial"/><w:rFonts w:hAnsi="Arial"/><w:b/></w:rPr><w:rPr><w:i/></w:rPr></w:pPr>`
    + `<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:rFonts w:hAnsi="Arial"/></w:rPr><w:t>T</w:t></w:r></w:p>`
    + `<w:sectPr><w:pgSz w:orient="landscape"/><w:pgSz w:w="12240"/></w:sectPr></w:body>`))).body;
  const onePPr = oneParent.content[0].value.pPr;
  const oneRPr = oneParent.content[0].value.content[0].value.rPr;
  assert.deepEqual([onePPr.numPr.ilvl.val, onePPr.numPr.numId.val], [1, 2]);
  assert.deepEqual([onePPr.ind.left, onePPr.ind.right], [720, 360]);
  assert.deepEqual([!!onePPr.rPr.b, !!onePPr.rPr.i], [true, true]);
  assert.deepEqual([onePPr.rPr.rFonts.ascii, onePPr.rPr.rFonts.hAnsi], ['Arial', 'Arial'], 'a mark\'s w:rFonts merges');
  assert.equal(onePPr.rPr.rFonts.PARENT, onePPr.rPr);
  assert.deepEqual([oneRPr.rFonts.ascii, oneRPr.rFonts.hAnsi], ['Arial', 'Arial']);
  assert.deepEqual([oneParent.sectPr.pgSz.orient, oneParent.sectPr.pgSz.w], ['landscape', 12240]);
  // A list is the later copy's, as docx4j's merge leaves it (a list has no setter there): w:cols' w:col, unmeasured by Word.
  const columns = unwrap(await unmarshalString(doc(`<w:body>${para('A')}<w:sectPr><w:cols w:num="2" w:equalWidth="0"><w:col w:w="3000"/><w:col w:w="4000"/></w:cols>`
    + `<w:cols w:space="720"/></w:sectPr></w:body>`))).body.sectPr.cols;
  assert.deepEqual([columns.num, columns.equalWidth, columns.space, columns.col], [2, false, 720, undefined]);

  // w:sdtContent at run level joined in order; w:txbxContent in a VML box joined in reverse; w:tblPr merged with w:tblW the
  // later's, none where the later states none.
  const controls = unwrap(await unmarshalString(doc(`<w:body><w:p><w:sdt><w:sdtContent><w:r><w:t>A</w:t></w:r></w:sdtContent>`
    + `<w:sdtContent><w:r><w:t>B</w:t></w:r></w:sdtContent></w:sdt>`
    + `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${para('X')}</w:txbxContent><w:txbxContent>${para('Y')}</w:txbxContent>`
    + `<w:txbxContent>${para('Z')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`
    + `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:jc w:val="center"/></w:tblPr><w:tblPr><w:tblInd w:w="10" w:type="dxa"/></w:tblPr>`
    + `<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${para('CELL')}</w:tc></w:tr></w:tbl></w:body>`)));
  const runControl = find(controls, 'org_docx4j_wml.SdtRun')[0];
  assert.equal(textOf(runControl.sdtContent), 'AB');
  const [box] = find(controls, 'org_docx4j_wml.CTTxbxContent');
  assert.equal(textOf(box), 'Z\nY\nX', 'the later\'s content first');
  const tblPr = find(controls, 'org_docx4j_wml.TblPr')[0];
  assert.deepEqual([tblPr.tblW, tblPr.jc.val, tblPr.tblInd.w], [undefined, 'center', 10]);
  assert.deepEqual(parentsWrong(controls).wrong, 0);

  // A pair not in the table is left to the runtime, the last whole: two w:tcPr.
  const calls = [];
  const counting = (...args) => { calls.push([args[3].name, args[2].name, wordOverwritten(...args)]); };
  const cell = unwrap(await unmarshalString(doc(`<w:body><w:tbl><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>`
    + `<w:tcPr><w:tcW w:w="100" w:type="dxa"/></w:tcPr><w:tcPr><w:vAlign w:val="center"/></w:tcPr>${para('C')}</w:tc></w:tr></w:tbl></w:body>`),
  { onOverwrittenElement: counting }));
  const tcPr = find(cell, 'org_docx4j_wml.TcPr')[0];
  assert.deepEqual([tcPr.tcW, tcPr.vAlign.val], [undefined, 'center']);
  assert.deepEqual(calls, [['org_docx4j_wml.Tc', 'tcPr', false]], 'wordOverwritten says it applied nothing');

  // A caller's callback replaces the facade's (D3): with one that does nothing, the runtime keeps the last; one that calls
  // wordOverwritten reads as Word does and can count.
  const lastOnly = await unmarshalString(three, { onOverwrittenElement() {} });
  assert.equal(textOf(unwrap(lastOnly)), 'D');
  calls.length = 0;
  assert.equal(textOf(unwrap(await unmarshalString(three, { onOverwrittenElement: counting }))), 'A\nB\nC\nD');
  assert.deepEqual(calls.map((call) => call[2]), [true, true, true], 'three overwrites, each read as Word reads it');

  // Every facade read alike: unmarshalNode, unmarshalPackage, wml(), and a footnote (by class, D1, where docx4j reads the main
  // document part's alone; a header's and a footer's w:pPr are D7's, below).
  const { DOMParser } = await import('@xmldom/xmldom');
  assert.equal(textOf(unwrap(await unmarshalNode(new DOMParser().parseFromString(three, 'application/xml')))), 'A\nB\nC\nD');
  const flat = `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>${three}</pkg:xmlData></pkg:part></pkg:package>`;
  assert.equal(textOf(unwrap((await unmarshalPackage(flat)).value.part[0].xmlData.any)), 'A\nB\nC\nD');
  const [fragment] = await wml(`<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:pPr><w:ind w:left="720"/></w:pPr></w:p>`);
  assert.deepEqual([fragment.value.pPr.jc.val, fragment.value.pPr.ind.left], ['center', 720]);
  const notes = unwrap(await unmarshalString(`<w:footnotes xmlns:w="${WML}"><w:footnote w:id="1"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:pPr><w:ind w:left="720"/></w:pPr></w:p></w:footnote></w:footnotes>`));
  const note = notes.footnote[0].content[0].value;
  assert.deepEqual([note.pPr.jc.val, note.pPr.ind.left], ['center', 720], 'a footnote too');

  // CR-017's report and CR-011's record pass through a join: each copy's list tested once, before the join; a Choice's
  // source-only binding moves with it.
  const misplaced = [];
  const withMistake = doc(`<w:body><w:r><w:t>M</w:t></w:r>${para('A')}</w:body><w:body>${para('B')}`
    + `<w:p><mc:AlternateContent><mc:Choice xmlns:zz9="urn:zz9" Requires="zz9"><w:r><w:t>Z</w:t></w:r></mc:Choice></mc:AlternateContent></w:p></w:body>`);
  const reread = await unmarshalString(withMistake, { onMisplaced: (report) => misplaced.push(report) });
  assert.equal(misplaced.length, 1, 'the first body\'s misplaced w:r reported once');
  assert.match(await marshalString(reread), /<mc:Choice xmlns:zz9="urn:zz9" Requires="zz9">/);

  // D7 (c): in a header or a footer, a paragraph's repeated w:pPr keeps the first copy whole, as Word reads it there (header-repeats,
  // header-footer-repeats); its nearest story decides, through a table and a text box (a header's text box reads as its header,
  // notes-comments-repeats' nr-tb-20 and nr-tb-21). The tables, held to the context.
  for (const [holder, names] of Object.entries(FIRST_IN_HEADER_FOOTER)) for (const name of names) {
    assert.ok(MERGED_IN[holder]?.includes(name), `${holder}.${name} is a merged pair, kept first in a header or a footer`);
  }
  const wmlElements = new Set();
  for (const m of context.modules) {
    for (const ti of m.typeInfos ?? []) for (const property of ti.properties ?? []) {
      if (property.elementName?.namespaceURI === WML) wmlElements.add(property.elementName.localPart);
      for (const e of property.elementTypeInfos ?? []) if (e.elementName.namespaceURI === WML) wmlElements.add(e.elementName.localPart);
    }
    for (const e of m.elementInfos ?? []) if (e.elementName.namespaceURI === WML) wmlElements.add(e.elementName.localPart);
  }
  for (const name of [...HEADER_FOOTER_STORIES, ...OTHER_STORIES]) assert.ok(wmlElements.has(name), `w:${name} is a WordprocessingML element`);
  const twoPPr = (words) => `<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:b/></w:rPr></w:pPr><w:pPr><w:ind w:left="720"/></w:pPr><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>${words}</w:t></w:r></w:p>`;
  const story = async (tag, content) => unwrap(await unmarshalString(`<w:${tag} xmlns:w="${WML}" xmlns:v="${VML}">${content}</w:${tag}>`));
  for (const tag of ['hdr', 'ftr']) {
    const kept = (await story(tag, twoPPr('H'))).content[0].value;
    assert.deepEqual([kept.pPr.jc.val, kept.pPr.ind, !!kept.pPr.rPr.b], ['center', undefined, true], `w:${tag}: the first of three copies, whole`);
    assert.equal(kept.pPr.PARENT, kept);
    assert.ok(kept.pPr.jc.PARENT === kept.pPr && kept.pPr.rPr.PARENT === kept.pPr, `w:${tag}: PARENT re-linked, by identity`);
  }
  const emptyFirst = (await story('hdr', '<w:p><w:pPr/><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>E</w:t></w:r></w:p>')).content[0].value;
  assert.equal(emptyFirst.pPr.jc, undefined, 'an empty first copy keeps nothing (hf-14)');
  const inTable = find(await story('hdr', `<w:tbl><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>${twoPPr('T')}</w:tc></w:tr></w:tbl>`), 'org_docx4j_wml.P')[0];
  assert.deepEqual([inTable.pPr.jc.val, inTable.pPr.ind], ['center', undefined], 'through a table: the header\'s story');
  const inBox = find(await story('hdr', `<w:p><w:r><w:pict><v:rect><v:textbox><w:txbxContent>${twoPPr('X')}</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>`), 'org_docx4j_wml.P')
    .find((value) => textOf(value) === 'X');
  assert.deepEqual([inBox.pPr.jc.val, inBox.pPr.ind], ['center', undefined], 'through a header\'s text box: the header\'s story');
  const boxIn = async (root) => find(unwrap(await unmarshalString(root)), 'org_docx4j_wml.P').find((value) => textOf(value) === 'X');
  const boxed = `<w:p><w:r><w:pict><v:rect><v:textbox><w:txbxContent>${twoPPr('X')}</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>`;
  for (const [where, root] of [['the main part', `<w:document xmlns:w="${WML}" xmlns:v="${VML}"><w:body>${boxed}</w:body></w:document>`],
    ['a footnote', `<w:footnotes xmlns:w="${WML}" xmlns:v="${VML}"><w:footnote w:id="1">${boxed}</w:footnote></w:footnotes>`],
    ['a comment', `<w:comments xmlns:w="${WML}" xmlns:v="${VML}"><w:comment w:id="0" w:author="A">${boxed}</w:comment></w:comments>`]]) {
    const merged = await boxIn(root);
    assert.deepEqual([merged.pPr.jc.val, merged.pPr.ind.left], ['right', 720], `a text box in ${where}: merged`);
  }
  const [loose] = await wml(twoPPr('L'));
  assert.deepEqual([loose.value.pPr.jc.val, loose.value.pPr.ind.left], ['right', 720], 'a wml() fragment: merged');
  const headerRun = (await story('hdr', '<w:p><w:r><w:rPr><w:b/></w:rPr><w:rPr><w:i/></w:rPr><w:t>R</w:t></w:r></w:p>')).content[0].value.content[0].value;
  assert.deepEqual([!!headerRun.rPr.b, !!headerRun.rPr.i], [true, true], 'a header\'s repeated w:rPr still merges');

  console.log(`CR-022: a repeated w:body, w:sdtContent, w:txbxContent, w:pPr, w:rPr, w:sectPr and w:tblPr read as Word reads them; ${Object.values(MERGED_IN).flat().length} merged and ${Object.values(JOINED).length} joined pairs, held to the context; in a header or a footer, and their text boxes, a paragraph's repeated w:pPr keeps the first copy; anything else left to the runtime`);
}

// CR-024: a save's report paths found only for a report, each in time linear in the part (the editor's ED-015: a 255-page
// save took 32 s in Chromium, 93% of it finding paths no report used). Counted, not timed: every element the marshal
// creates reads its previousSibling through a counter, so the counts are exact on any machine.
{
  const { p, r } = await import('../dist/builders/wml.mjs');
  const { DOMImplementation } = await import('@xmldom/xmldom');
  const documentPrototype = Object.getPrototypeOf(new DOMImplementation().createDocument(null, null));
  const createElementNS = documentPrototype.createElementNS;
  let reads = 0;
  documentPrototype.createElementNS = function (...args) {
    const element = createElementNS.apply(this, args);
    let previous = element.previousSibling;
    Object.defineProperty(element, 'previousSibling', { get() { reads++; return previous; }, set(node) { previous = node; }, enumerable: true, configurable: true });
    return element;
  };
  try {
    const w = (localPart) => ({ namespaceURI: W, localPart, prefix: 'w' });
    // n paragraphs, each with an empty w:rsidR (left out and reported by the normaliser) and a run whose w:sz Word can't
    // hold (reported out of range), and after each, when asked, a run straight in the body (misplaced).
    const tree = (n, misplaced) => {
      const blocks = [];
      for (let k = 0; k < n; k++) {
        const run = r('x');
        run.value.rPr = { TYPE_NAME: 'org_docx4j_wml.RPr', sz: { TYPE_NAME: 'org_docx4j_wml.HpsMeasure', val: 70000 } };
        const para = p([run]);
        para.value.rsidR = '';
        blocks.push(para);
        if (misplaced) blocks.push(r('m'));
      }
      return { name: w('document'), value: { TYPE_NAME: 'org_docx4j_wml.Document', body: { TYPE_NAME: 'org_docx4j_wml.Body', content: blocks } } };
    };
    const save = async (value, options) => {
      const reports = [];
      const record = (kind) => (report) => reports.push([kind, report.path]);
      reads = 0;
      await marshalString(value, { ...options, ...(options.onNormalised ? { onNormalised: record('normalised') } : {}),
        ...(options.onOutOfRange ? { onOutOfRange: record('range') } : {}), ...(options.onMisplaced ? { onMisplaced: record('misplaced') } : {}) });
      return { reads, reports };
    };
    const all = { normaliseOnSave: true, onNormalised: true, onOutOfRange: true, onMisplaced: true };

    // Nothing misplaced: onMisplaced reads no sibling the save doesn't read anyway.
    const quiet = tree(300, false);
    const plain = await save(quiet, { normaliseOnSave: false });
    const watched = await save(quiet, { normaliseOnSave: false, onMisplaced: true });
    assert.deepEqual(watched, plain, 'onMisplaced with nothing misplaced: no path found');
    assert.ok(plain.reads > 0, 'the counter counts');

    // A report of each kind for every paragraph: every path as before, and the reads twice as many for twice the paragraphs.
    const small = await save(tree(200, true), all);
    const large = await save(tree(400, true), all);
    const expected = (n) => Array.from({ length: n }, (_, i) => [
      ['range', `/w:document/w:body[1]/w:p[${i + 1}]/w:r[1]/w:rPr[1]/w:sz[1]/@w:val`],
      ['normalised', `/w:document/w:body[1]/w:p[${i + 1}]/@w:rsidR`],
    ]).flat();
    const sorted = (reports) => [...reports].sort(([a, x], [b, y]) => a.localeCompare(b) || x.localeCompare(y, 'en', { numeric: true }));
    assert.deepEqual(sorted(large.reports.filter(([kind]) => kind !== 'misplaced')), sorted(expected(400)), 'each path as before');
    assert.deepEqual(large.reports.filter(([kind]) => kind === 'misplaced').map(([, path]) => path),
      Array.from({ length: 400 }, (_, i) => `/w:document/w:body[1]/w:r[${i + 1}]`), 'each misplaced run\'s path');
    assert.ok(large.reads < 2.5 * small.reads, `linear: ${small.reads} sibling reads for 200 paragraphs, ${large.reads} for 400`);

    console.log(`CR-024: a path found only for a report, in linear time; ${small.reads} sibling reads for 600 reports, ${large.reads} for 1,200`);
  } finally {
    documentPrototype.createElementNS = createElementNS;
  }
}

// CR-026: wml()'s declarations in scope. A fragment is parsed inside a neutral element declaring NAMESPACE_PREFIXES, and its wrapper,
// or a global element, takes them as declarations (setAttributeNS): from a preprocess hook, lookupNamespaceURI resolves a prefix from
// any element, an mc:Choice's Requires too, and the DOM declares each prefix once. CR-026's other half, a mark's w:rFonts merged, is
// in CR-022's block and test/word365-repeated.mjs.
{
  const { wml } = await import('../dist/builders/wml.mjs');
  const { XMLSerializer } = await import('@xmldom/xmldom');
  const WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const W14NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
  const MCNS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const choice = '<mc:AlternateContent><mc:Choice Requires="w14"><w:p><w:r><w:t>C</w:t></w:r></w:p></mc:Choice>'
    + '<mc:Fallback><w:p><w:r><w:t>F</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent>';
  const forms = [
    ['body, inferred', `<w:p><w:r><w:t>x</w:t></w:r></w:p>${choice}`, undefined],
    ['p', '<w:r><w:t>x</w:t></w:r>', 'p'],
    ['tr', '<w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>', 'tr'],
    ['tc', '<w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc>', 'tc'],
    ['r', '<w:t>x</w:t>', 'r'],
    ['none, a global element', '<w:p><w:r><w:t>x</w:t></w:r></w:p>', 'none'],
  ];
  for (const [label, fragment, wrapper] of forms) {
    const seen = {};
    await wml(fragment, { ...(wrapper ? { wrapper } : {}), preprocess(doc) {
      const t = doc.getElementsByTagNameNS(WML, 't')[0];
      seen.prefixes = ['w', 'w14', 'mc'].map((prefix) => t.lookupNamespaceURI(prefix));
      const c = doc.getElementsByTagNameNS(MCNS, 'Choice')[0];
      seen.requires = c?.lookupNamespaceURI(c.getAttribute('Requires'));
      seen.declarations = new XMLSerializer().serializeToString(doc).split(' xmlns:w=').length - 1;
    } });
    assert.deepEqual(seen.prefixes, [WML, W14NS, MCNS], `${label}: each prefix resolves from the fragment's text`);
    assert.equal(seen.declarations, 1, `${label}: w declared once`);
    if (label.startsWith('body')) assert.equal(seen.requires, W14NS, `${label}: the Choice's Requires resolves`);
  }
  console.log('CR-026: wml()\'s declarations in scope from preprocess, under each wrapper and for a global element; a mark\'s w:rFonts merged (CR-022\'s block)');
}

// CR-025: universal measures and percentage widths, read as Word 365 reads them (Word 16.0.20326.20318, rounds cr089-j1,
// cr043-c, cr043-d1, cr089-w1 and cr089-w2; the cases as docx4j's LenientIntegerTest and CellMarginsTest hold them, CR-025
// section 3), in exact arithmetic. And the regeneration from docx4j c8c09a13d: a cell's w:start and w:end, CR-091's
// mc:AlternateContent in run properties, and a math run's and an equation structure's nested w:del, read and written whole.
{
  const { WORD_MEASURES } = await import('../dist/helpers/wml.mjs');
  const { wordInvalidValue } = await import('../dist/index.mjs');
  const { DOMParser } = await import('@xmldom/xmldom');
  const W_ = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const WNS = `xmlns:w="${W_}"`;
  const INTEGERS = new Set(['Integer', 'Long', 'Int', 'Short', 'Byte', 'NonNegativeInteger', 'NonPositiveInteger', 'NegativeInteger', 'PositiveInteger', 'UnsignedLong', 'UnsignedInt', 'UnsignedShort', 'UnsignedByte']);
  const context = await getContext();
  const findAll = (value, predicate, found = [], seen = new Set()) => {
    if (!value || typeof value !== 'object' || seen.has(value)) return found;
    seen.add(value);
    if (predicate(value)) found.push(value);
    for (const [key, child] of Object.entries(value)) if (key !== 'PARENT') findAll(child, predicate, found, seen);
    return found;
  };

  // The table against the context: each entry an integer attribute of its class, in w's namespace, by its local name.
  const rules = { twips: 0, halfPoints: 0, width: 0 };
  for (const [typeName, properties] of Object.entries(WORD_MEASURES)) {
    const classInfo = context.getTypeInfoByName(typeName);
    assert.ok(classInfo, typeName);
    for (const [name, rule] of Object.entries(properties)) {
      const property = classInfo.properties.find((p) => p.name === name);
      assert.ok(property && property.CLASS_NAME === 'Jsonix.Model.AttributePropertyInfo' && INTEGERS.has(property.typeInfo.name), `${typeName}.${name}`);
      assert.deepEqual([property.attributeName.namespaceURI, property.attributeName.localPart], [W_, name]);
      rules[rule]++;
    }
  }
  assert.deepEqual([Object.keys(WORD_MEASURES).length, rules], [20, { twips: 44, halfPoints: 2, width: 1 }], '47 attributes in 20 classes');
  // And to docx4j's wml.xsd: every attribute typed ST_TwipsMeasure, ST_SignedTwipsMeasure, ST_SignedHpsMeasure or
  // ST_MeasurementOrPercent, and CT_HpsMeasure/@w:val, by its owner (a named type, or the anonymous type of a named element).
  const xsd = new URL('../../docx4j/xsd/wml/wml.xsd', import.meta.url);
  let schema = 'not held to wml.xsd (no ../docx4j)';
  if (existsSync(xsd)) {
    const XS = 'http://www.w3.org/2001/XMLSchema';
    const RULE = { ST_TwipsMeasure: 'twips', ST_SignedTwipsMeasure: 'twips', ST_SignedHpsMeasure: 'halfPoints', ST_MeasurementOrPercent: 'width' };
    const inSchema = [];
    const walk = (node, owner) => {
      for (let child = node.firstChild; child; child = child.nextSibling) {
        if (child.nodeType !== 1 || child.namespaceURI !== XS) continue;
        const name = child.getAttribute('name') ?? '';
        if (child.localName === 'attribute') {
          const type = (child.getAttribute('type') ?? '').replace(/^.*:/, '');
          const rule = RULE[type] ?? (owner.join('/') === 'CT_HpsMeasure' && name === 'val' ? 'halfPoints' : undefined);
          if (rule) inSchema.push(`${owner.join('/')}/@${name} ${rule}`);
        }
        walk(child, name && ['complexType', 'element', 'group', 'attributeGroup'].includes(child.localName) ? [...owner, name] : owner);
      }
    };
    walk(new DOMParser().parseFromString(readFileSync(xsd, 'utf8'), 'text/xml').documentElement, []);
    const ANONYMOUS = { 'org_docx4j_wml.PPrBase.Spacing': 'CT_PPrBase/spacing', 'org_docx4j_wml.PPrBase.Ind': 'CT_PPrBase/ind',
      'org_docx4j_wml.SectPr.PgSz': 'EG_SectPrContents/pgSz', 'org_docx4j_wml.SectPr.PgMar': 'EG_SectPrContents/pgMar', 'org_docx4j_wml.Lvl.Legacy': 'CT_Lvl/legacy' };
    const inTable = Object.entries(WORD_MEASURES).flatMap(([typeName, properties]) => {
      const owner = ANONYMOUS[typeName] ?? context.getTypeInfoByName(typeName).typeName.localPart;
      return Object.entries(properties).map(([name, rule]) => `${owner}/@${name} ${rule}`);
    });
    assert.deepEqual([...inTable].sort(), [...inSchema].sort(), "WORD_MEASURES is wml.xsd's measure attributes, each by its type's rule");
    schema = `held to wml.xsd's ${inSchema.length}`;
  }
  // A class's subtype reads as it does: the lookup walks base types (no class of the 20 has a subtype in the mapping today).
  const tblWidthInfo = context.getTypeInfoByName('org_docx4j_wml.TblWidth');
  const subtype = { name: 'test.SubWidth', module: tblWidthInfo.module, baseTypeInfo: tblWidthInfo, properties: [] };
  const holder = new DOMParser().parseFromString(`<w:tblW ${WNS} w:w="5cm"/>`, 'text/xml').documentElement;
  assert.equal(wordInvalidValue('5cm', tblWidthInfo.properties.find((p) => p.name === 'w'), subtype, holder, new Error('refused')), 2835, 'through a base type');

  const doc = (body) => `<w:document ${WNS}><w:body>${body}</w:body></w:document>`;
  const read = async (body, options = {}) => {
    const records = [];
    const value = unwrap(await unmarshalString(doc(body), { onWordReading: (r) => records.push(r), ...options }));
    return { body: value.body, records, element: value };
  };
  const para = (b) => unwrap(b.content[0]);
  const AT = {
    ind: (a, t) => [`<w:p><w:pPr><w:ind w:${a}="${t}"/></w:pPr></w:p>`, (b) => para(b).pPr.ind[a]],
    spacing: (a, t) => [`<w:p><w:pPr><w:spacing w:${a}="${t}"/></w:pPr></w:p>`, (b) => para(b).pPr.spacing[a]],
    tab: (a, t) => [`<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="${t}"/></w:tabs></w:pPr></w:p>`, (b) => para(b).pPr.tabs.tab[0].pos],
    pgMar: (a, t) => [`<w:sectPr><w:pgMar w:${a}="${t}"/></w:sectPr>`, (b) => b.sectPr.pgMar[a]],
    pgSz: (a, t) => [`<w:sectPr><w:pgSz w:${a}="${t}"/></w:sectPr>`, (b) => b.sectPr.pgSz[a]],
    pgNumType: (a, t) => [`<w:sectPr><w:pgNumType w:${a}="${t}"/></w:sectPr>`, (b) => b.sectPr.pgNumType[a]],
    rPr: (el, t) => [`<w:p><w:r><w:rPr><w:${el} w:val="${t}"/></w:rPr></w:r></w:p>`, (b) => unwrap(para(b).content[0]).rPr[el].val],
    bdr: (a, t) => [`<w:p><w:r><w:rPr><w:bdr w:val="single" w:${a}="${t}"/></w:rPr></w:r></w:p>`, (b) => unwrap(para(b).content[0]).rPr.bdr[a]],
  };
  // [case, where, attribute or element, text, value read (undefined: dropped), the record's kind]
  const U = 'value.universal';
  const R = 'value.refused';
  const CASES = [
    // cr089-j1: the units, a millimetre at 56.7 twips, truncated; a half-point measure a tenth
    ['j01', 'spacing', 'before', '10mm', 567, U], ['j02', 'spacing', 'after', '1cm', 567, U], ['j03', 'ind', 'left', '0.5in', 720, U],
    ['j04', 'spacing', 'before', '36pt', 720, U], ['j05', 'spacing', 'before', '3pc', 720, U], ['j06, pi a pica', 'spacing', 'before', '3pi', 720, U],
    ['j07, 720.09', 'pgMar', 'left', '12.7mm', 720, U], ['j08, 8391.6 truncated', 'pgSz', 'h', '148mm', 8391, U], ['j08', 'pgSz', 'w', '210mm', 11907, U],
    ['j09, signed twips', 'ind', 'right', '2cm', 1134, U], ['j10, the sign dropped', 'ind', 'left', '-0.5cm', 283, U],
    ['j12', 'rPr', 'sz', '24pt', 48, U], ["w:pgMar's top, signed", 'pgMar', 'top', '10mm', 567, U],
    // cr043-c: the twips sign drop on firstLine, hanging and right; a half-point measure's sign kept
    ['p01', 'ind', 'firstLine', '-0.5cm', 283, U], ['p02', 'ind', 'hanging', '-0.5cm', 283, U], ['p03', 'ind', 'right', '-0.5cm', 283, U],
    ['p04, the text lowered', 'rPr', 'position', '-3pt', -6, U], ['position, positive', 'rPr', 'position', '3pt', 6, U],
    ['position -1mm, 5.67 truncated toward zero (unmeasured)', 'rPr', 'position', '-1mm', -5, U],
    ['p05', 'spacing', 'before', '.5in', 720, U], ['p06', 'spacing', 'before', '10.mm', 567, U], ['p07', 'spacing', 'before', '+1cm', 567, U],
    ['p08, p09', 'spacing', 'line', '12pt', 240, U], ['p13, 22.6 truncated', 'rPr', 'sz', '11.3pt', 22, U],
    ['p14, the sign kept (Word holds 65512)', 'rPr', 'sz', '-12pt', -24, U], ['szCs', 'rPr', 'szCs', '36pt', 72, U], ['kern', 'rPr', 'kern', '8pt', 16, U],
    ['a tab stop, signed twips', 'tab', 'pos', '1in', 1440, U],
    ['no minus zero in half-points', 'rPr', 'position', '-0.01pt', 0, U],
    // exact: in floating point 0.7 * 1440 is 1007.999..., 1.4 * 1440 2015.999...
    ['0.7in, exact', 'ind', 'left', '0.7in', 1008, U], ['1.4in, exact', 'spacing', 'after', '1.4in', 2016, U], ['2.8in, exact', 'pgSz', 'w', '2.8in', 4032, U],
    // refused: p12, and forms that aren't a universal measure; and a unit where the attribute isn't a measure
    ['p12, Word refuses the document', 'rPr', 'sz', '1e1mm', undefined, R], ['10MM', 'spacing', 'before', '10MM', undefined, R],
    ['10px', 'spacing', 'before', '10px', undefined, R], ['10 mm', 'spacing', 'before', '10 mm', undefined, R],
    ['a percentage, not a width', 'ind', 'left', '50%', undefined, R], ['abc, as before', 'ind', 'left', 'abc', undefined, R],
    ["a border's size, not a measure", 'bdr', 'sz', '4pt', undefined, R], ["a page number's start, not a measure", 'pgNumType', 'start', '10mm', undefined, R],
    // a plain decimal, as before (CR-015)
    ['a decimal, truncated as before', 'ind', 'left', '720.5', 720, 'value.truncated'],
  ];
  for (const [label, where, name, text, expected, kind] of CASES) {
    const [body, pick] = AT[where](name, text);
    const { body: b, records } = await read(body);
    assert.equal(pick(b), expected, `${label}: ${name}="${text}"`);
    assert.deepEqual(records.map((r) => [r.attribute.localPart, r.text, r.value, r.kind]), [[name === 'pos' ? 'pos' : AT[where] === AT.rPr ? 'val' : name, text, expected, kind]], `${label}: the record`);
  }

  // Table widths (cr043-d1, cr089-w1): a unit in twips with its sign, type dxa; a percentage in fiftieths of whole percents,
  // type pct; whatever w:type said. [case, the element's XML, where it is, w, type]
  const P = 'value.percentage';
  const tblPr = (inner) => `<w:tbl><w:tblPr>${inner}</w:tblPr><w:tblGrid/></w:tbl>`;
  const tcPr = (inner) => `<w:tbl><w:tblGrid/><w:tr><w:tc><w:tcPr>${inner}</w:tcPr><w:p/></w:tc></w:tr></w:tbl>`;
  const WIDTHS = [
    ['d01', tblPr('<w:tblW w:w="5cm" w:type="dxa"/>'), 2835, 'dxa', U], ['d07, 113.4 truncated', tblPr('<w:tblCellSpacing w:w="2mm" w:type="dxa"/>'), 113, 'dxa', U],
    ['d03', tblPr('<w:tblInd w:w="1cm" w:type="dxa"/>'), 567, 'dxa', U], ['d05', tblPr('<w:tblCellMar><w:left w:w="5mm" w:type="dxa"/></w:tblCellMar>'), 283, 'dxa', U],
    ['d04, the sign kept', tblPr('<w:tblInd w:w="-1cm" w:type="dxa"/>'), -567, 'dxa', U], ['d14', tblPr('<w:tblW w:w="-5cm" w:type="dxa"/>'), -2835, 'dxa', U],
    ['d02', tcPr('<w:tcW w:w="3cm" w:type="dxa"/>'), 1701, 'dxa', U], ['d06', tcPr('<w:tcMar><w:left w:w="5mm" w:type="dxa"/></w:tcMar>'), 283, 'dxa', U],
    ['d08', '<w:tbl><w:tblGrid/><w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="2cm" w:type="dxa"/></w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl>', 1134, 'dxa', U],
    ['d10, pct', tblPr('<w:tblW w:w="5cm" w:type="pct"/>'), 2835, 'dxa', U], ['d11, auto', tblPr('<w:tblW w:w="5cm" w:type="auto"/>'), 2835, 'dxa', U],
    ['d12, none', tblPr('<w:tblW w:w="5cm"/>'), 2835, 'dxa', U], ['nil (unmeasured)', tblPr('<w:tblW w:w="5cm" w:type="nil"/>'), 2835, 'dxa', U],
    ['w15, a start margin', tblPr('<w:tblCellMar><w:start w:w="5mm" w:type="pct"/></w:tblCellMar>'), 283, 'dxa', U],
    ['an integer keeps its type', tblPr('<w:tblW w:w="2835" w:type="pct"/>'), 2835, 'pct', undefined],
    ['a decimal keeps its type', tblPr('<w:tblW w:w="2835.5" w:type="pct"/>'), 2835, 'pct', 'value.truncated'],
    ['d09', tblPr('<w:tblW w:w="50%" w:type="pct"/>'), 2500, 'pct', P], ['d13', tcPr('<w:tcW w:w="50%" w:type="pct"/>'), 2500, 'pct', P],
    ['w01, dxa', tblPr('<w:tblW w:w="50%" w:type="dxa"/>'), 2500, 'pct', P], ['w02, auto', tblPr('<w:tblW w:w="50%" w:type="auto"/>'), 2500, 'pct', P],
    ['w03, none', tblPr('<w:tblW w:w="50%"/>'), 2500, 'pct', P], ['w04, nil', tblPr('<w:tblW w:w="50%" w:type="nil"/>'), 2500, 'pct', P],
    ['w05', tblPr('<w:tblW w:w="33.3%" w:type="pct"/>'), 1650, 'pct', P], ['w06', tblPr('<w:tblW w:w="33.339%" w:type="pct"/>'), 1650, 'pct', P],
    ['w07', tblPr('<w:tblW w:w="-50%" w:type="pct"/>'), -2500, 'pct', P], ['w08', tblPr('<w:tblW w:w="100.0%" w:type="pct"/>'), 5000, 'pct', P],
    ['w09', tblPr('<w:tblW w:w="+50%" w:type="pct"/>'), 2500, 'pct', P], ['w10', tblPr('<w:tblW w:w=".5%" w:type="pct"/>'), 0, 'pct', P],
    ['w11', tblPr('<w:tblW w:w="5.%" w:type="pct"/>'), 250, 'pct', P], ['-0.9%, 0, never minus zero (unmeasured)', tblPr('<w:tblW w:w="-0.9%" w:type="dxa"/>'), 0, 'pct', P],
    ['w13, an indent', tblPr('<w:tblInd w:w="10%" w:type="pct"/>'), 500, 'pct', P],
    ['a cell margin', tcPr('<w:tcMar><w:end w:w="10%" w:type="dxa"/></w:tcMar>'), 500, 'pct', P],
    // not a form Word reads: dropped, the type kept
    ['50 %', tblPr('<w:tblW w:w="50 %" w:type="dxa"/>'), undefined, 'dxa', R], ['50%%', tblPr('<w:tblW w:w="50%%" w:type="dxa"/>'), undefined, 'dxa', R],
    ['5e1%', tblPr('<w:tblW w:w="5e1%" w:type="dxa"/>'), undefined, 'dxa', R], ['x%', tblPr('<w:tblW w:w="x%" w:type="dxa"/>'), undefined, 'dxa', R],
    ['5,5%', tblPr('<w:tblW w:w="5,5%" w:type="dxa"/>'), undefined, 'dxa', R], ['5cm%', tblPr('<w:tblW w:w="5cm%" w:type="dxa"/>'), undefined, 'dxa', R],
    ['5px', tblPr('<w:tblW w:w="5px" w:type="pct"/>'), undefined, 'pct', R],
  ];
  for (const [label, body, w, type, kind] of WIDTHS) {
    const { body: b, records } = await read(body);
    const widths = findAll(b, (v) => v.TYPE_NAME === 'org_docx4j_wml.TblWidth');
    assert.equal(widths.length, 1, label);
    assert.deepEqual([widths[0].w, widths[0].type], [w, type], label);
    assert.deepEqual(records.map((r) => r.kind), kind ? [kind] : [], `${label}: the record`);
  }

  // A save writes the integers and the types, and reads again as it was; onOutOfRange as for the same integer written
  // plainly, on read and on save (D4): w:sz -12pt holds -24, which Word holds as 65512; 1000in in a margin is 1,440,000.
  // tblInd -1cm, -567, is in Word's range.
  const SOURCE = '<w:p><w:pPr><w:spacing w:before="10mm" w:after="0.5in" w:line="36pt"/><w:ind w:left="1in" w:hanging="-12pt"/></w:pPr>'
    + '<w:r><w:rPr><w:position w:val="-3pt"/><w:sz w:val="-12pt"/></w:rPr><w:t>x</w:t></w:r></w:p>'
    + tblPr('<w:tblW w:w="50%" w:type="dxa"/><w:tblInd w:w="-1cm" w:type="pct"/>')
    + '<w:sectPr><w:pgSz w:w="210mm" w:h="297mm"/><w:pgMar w:top="1in" w:bottom="1in" w:left="1000in" w:right="0.7in" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
  const rangeOf = (r) => [r.attribute.localPart, r.value, r.wordReads.value, r.wordReads.storage];
  const onRead = [];
  const { element: saved } = await read(SOURCE, { onOutOfRange: (r) => onRead.push(rangeOf(r)) });
  assert.deepEqual(onRead, [['val', -24, 65512, 'uint16'], ['left', 1440000, 63744, 'uint16']], 'on read');
  const onSave = [];
  const written = await marshalString({ name: { namespaceURI: W_, localPart: 'document' }, value: saved }, { onOutOfRange: (r) => onSave.push([...rangeOf(r), r.path]) });
  assert.deepEqual(onSave, [['val', -24, 65512, 'uint16', '/w:document/w:body[1]/w:p[1]/w:r[1]/w:rPr[1]/w:sz[1]/@w:val'],
    ['left', 1440000, 63744, 'uint16', '/w:document/w:body[1]/w:sectPr[1]/w:pgMar[1]/@w:left']], 'on save, with the path');
  for (const form of ['<w:spacing w:after="720" w:before="567" w:line="720"/>', '<w:ind w:hanging="240" w:left="1440"/>', '<w:position w:val="-6"/>',
    '<w:sz w:val="-24"/>', '<w:tblW w:type="pct" w:w="2500"/>', '<w:tblInd w:type="dxa" w:w="-567"/>', '<w:pgSz w:h="16839" w:w="11907"/>',
    '<w:pgMar w:bottom="1440" w:footer="0" w:gutter="0" w:header="0" w:left="1440000" w:right="1008" w:top="1440"/>']) {
    assert.ok(written.includes(form), `written: ${form}`);
  }
  const again = [];
  assert.equal(await marshalString(await unmarshalString(written, { onWordReading: (r) => again.push(r) })), written, 'read again, the same');
  assert.deepEqual(again, [], 'read again, nothing read by rule');

  // A caller's own onInvalidValue comes first, and no type is set; one composing wordInvalidValue gets the type.
  const own = await read(tblPr('<w:tblW w:w="50%" w:type="dxa"/>'), { onInvalidValue: () => 7 });
  assert.deepEqual([own.body.content.map(unwrap)[0].tblPr.tblW.w, own.body.content.map(unwrap)[0].tblPr.tblW.type, own.records], [7, 'dxa', []], "a caller's own");
  const composed = await read(tblPr('<w:tblW w:w="50%" w:type="dxa"/>'), { onInvalidValue: (...a) => wordInvalidValue(...a) });
  assert.deepEqual([unwrap(composed.body.content[0]).tblPr.tblW.w, unwrap(composed.body.content[0]).tblPr.tblW.type], [2500, 'pct'], "a caller's composing wordInvalidValue");
  // The same DOM read twice: the note is spent by the first read, so a second read its own way keeps the type.
  const dom = new DOMParser().parseFromString(doc(tblPr('<w:tblW w:w="50%" w:type="dxa"/>')), 'text/xml');
  const widthOf = (element) => findAll(unwrap(element), (v) => v.TYPE_NAME === 'org_docx4j_wml.TblWidth')[0];
  const first = widthOf(await unmarshalNode(dom));
  const second = widthOf(await unmarshalNode(dom, { onInvalidValue: () => 7 }));
  assert.deepEqual([first.w, first.type, second.w, second.type], [2500, 'pct', 7, 'dxa'], 'the same element read again its own way: no note left over');

  // The regeneration (D5). Each read with onUnexpectedElement, so a dropped element fails.
  const NS = `${WNS} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"`;
  const strict = { onUnexpectedElement: (e) => assert.fail(`unexpected ${e?.nodeName ?? e}`) };
  const bare = (s) => s.replace(/ xmlns:\w+="[^"]*"/g, '').replace(/ mc:Ignorable="[^"]*"/g, '');
  const whole = async (xml, inner) => {
    const value = await unmarshalString(xml, strict);
    const out = bare(await marshalString(value));
    assert.ok(out.includes(inner), `written whole: ${inner}\n${out}`);
    assert.equal(bare(await marshalString(await unmarshalString(await marshalString(value), strict))), out, 'read again, the same');
    return unwrap(value);
  };
  // A cell's w:start and w:end (cr089-w2, c07 to c10), beside w:left and w:right: the model holds both.
  const margins = '<w:tcMar><w:left w:w="280" w:type="dxa"/><w:start w:w="560" w:type="dxa"/><w:right w:w="420" w:type="dxa"/><w:end w:w="840" w:type="dxa"/></w:tcMar>';
  const cell = await whole(`<w:document ${NS}><w:body>${tcPr(margins)}</w:body></w:document>`, '<w:start w:type="dxa" w:w="560"/>');
  const tcMar = findAll(cell, (v) => v.TYPE_NAME === 'org_docx4j_wml.TcMar')[0];
  assert.deepEqual([tcMar.left.w, tcMar.start.w, tcMar.right.w, tcMar.end.w, tcMar.start.PARENT === tcMar], [280, 560, 420, 840, true], "a cell's margins");
  // CR-091's mc:AlternateContent in run properties (an emoji run's fonts), typed and kept; nothing selects its branch here.
  const emoji = '<mc:AlternateContent><mc:Choice Requires="w14"><w:rFonts w:ascii="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji"/></mc:Choice><mc:Fallback><w:rFonts w:ascii="Calibri"/></mc:Fallback></mc:AlternateContent>';
  const emojiRun = await whole(`<w:document ${NS}><w:body><w:p><w:r><w:rPr>${emoji}<w:b/></w:rPr><w:t>x</w:t></w:r></w:p></w:body></w:document>`, `<w:rPr>${emoji}<w:b/></w:rPr>`);
  const rPr = findAll(emojiRun, (v) => v.TYPE_NAME === 'org_docx4j_wml.RPr')[0];
  assert.deepEqual([rPr.alternateContent.TYPE_NAME, rPr.alternateContent.PARENT === rPr], ['org_docx4j_mce.AlternateContent', true], "a run's properties' mc:AlternateContent");
  // A math run's w:del in its w:ins (round mathrev-w1, section 3.4): 0.9.1 refused the part.
  const D = ' w:date="2026-12-20T00:00:00Z"';
  const mathRun = await whole(`<w:document ${NS}><w:body><w:p><m:oMathPara><m:oMath><m:r><m:t>x+</m:t></m:r><m:r><w:ins w:id="1" w:author="A"${D}><w:del w:id="2" w:author="B"${D}><m:t>y</m:t></w:del></w:ins></m:r></m:oMath></m:oMathPara></w:p></w:body></w:document>`,
    `<m:r><w:ins w:id="1" w:author="A"${D}><w:del w:id="2" w:author="B"${D}><m:t>y</m:t></w:del></w:ins></m:r>`);
  const [outer, inner] = findAll(mathRun, (v) => v.TYPE_NAME === 'org_docx4j_wml.CTMathRunTrackChange');
  assert.deepEqual([outer.author, inner.author, inner.PARENT === outer], ['A', 'B', true], "a math run's nested w:del, a CTMathRunTrackChange in its w:ins");
  // An equation structure's w:del in its m:ctrlPr's w:ins (round mathrev-w2, section 3.5; S1 and S2 of docx4j's
  // MathStructureNestedRevisionTest, Word's re-saves): 0.9.1 dropped it, so the structure read as inserted.
  const RPR = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
  const DATE = ' w:date="2026-12-22T00:00:00Z"';
  const insDel = (id, c) => `<w:ins w:id="${id}" w:author="Probe B"${DATE}><w:del w:id="${id + 1}" w:author="Probe A"${DATE}>${c}</w:del></w:ins>`;
  const mr = (t) => `<m:r>${RPR}<m:t>${t}</m:t></m:r>`;
  const structure = (num, den) => `<w:document ${NS}><w:body><w:p><w:r><w:t xml:space="preserve">Case: </w:t></w:r><m:oMath>${mr('q=')}<m:f><m:fPr><m:ctrlPr>${insDel(5, RPR)}</m:ctrlPr></m:fPr><m:num>${num}</m:num><m:den>${den}</m:den></m:f></m:oMath></w:p></w:body></w:document>`;
  const ctrlPr = `<m:ctrlPr>${insDel(5, RPR)}</m:ctrlPr>`;
  for (const [label, xml] of [['S1', structure(`<m:r>${insDel(7, `${RPR}<m:t>a</m:t>`)}</m:r>`, `<m:r>${insDel(9, `${RPR}<m:t>b</m:t>`)}</m:r>`)], ['S2', structure(mr('a'), mr('b'))]]) {
    const value = await whole(xml, ctrlPr);
    const ctrl = findAll(value, (v) => v.TYPE_NAME === 'org_docx4j_math.CTCtrlPr')[0];
    const ins = ctrl.ins;
    assert.deepEqual([ins.TYPE_NAME, ins.author, ins.rPr, ins.del.TYPE_NAME, ins.del.author, ins.del.PARENT === ins, ins.del.rPr.TYPE_NAME],
      ['org_docx4j_wml.CTRPrChange', 'Probe B', undefined, 'org_docx4j_wml.CTRPrChange', 'Probe A', true, 'org_docx4j_wml.CTRPrChange.RPr'],
      `${label}: the structure's nested w:del, a CTRPrChange in its w:ins, which holds no w:rPr of its own (CR-025 section 8)`);
  }

  console.log(`CR-025: ${CASES.length} measures and ${WIDTHS.length} widths read as Word reads them, exactly; WORD_MEASURES ${schema}; the regeneration's elements read and written whole`);
}

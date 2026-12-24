/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree', 'node_modules/@mokrew');
const load = path => import(pathToFileURL(resolve(tree, path)).href);
const runtime = 'growth.document.xlsx/dist/engine/xlsxRuntime/';
const { createXlsxDocumentSession, createEmptyXlsxDocumentSession } = await load(runtime + 'session.js');
const { openXlsxPackage } = await load(runtime + 'parser/package.js');
const { processMarkupCompatibility } = await load('document/dist/opc/ooxml/mce.js');
const { OOXML_NAMESPACE:ns, SUPPORTED_DOCX_NAMESPACES, SUPPORTED_PPTX_NAMESPACES, SUPPORTED_XLSX_NAMESPACES } = await load('document/dist/opc/ooxml/namespaces.js');
const { parseOoxmlXml, serializeOoxmlXml } = await load('document/dist/opc/ooxml/xmlAst.js');

const opts = { preview: false };
const sheet = 'workbook:sheet:1';
const types = '[Content_Types].xml';
const root = '_rels/.rels';
const book = 'xl/workbook.xml';
const rels = 'xl/_rels/workbook.xml.rels';
const page = 'xl/worksheets/sheet1.xml';
const sml = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const doc = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const base = unzipSync(createEmptyXlsxDocumentSession('base.xlsx', opts).serialize());
const str = bytes => Buffer.from(bytes).toString('utf8');
const source = path => str(base[path]);
const archive = parts => Buffer.from(zipSync({ ...base, ...parts }));
const open = bytes => createXlsxDocumentSession('case.xlsx', bytes, opts);
const parse = parts => open(archive(parts));
const xml = (path, from, to) => ({ [path]: Buffer.from(source(path).replace(from, to)) });
const cell = (session, addr) => session.readWorkbookView({ view: 'xlsx-agent-ast',
  selector: { scope: 'cell', sheetId: sheet, cell: addr } }).xlsx.cell;
function save(session) {
  session.apply({ kind: 'sheet.setCell', sheet, cell: 'B5', value: 25 });
  const { bytes } = session.compile({ mode: 'full' });
  const after = open(bytes);
  assert.equal(String(cell(after, 'B5').value), '25');
  return { after, parts: unzipSync(bytes) };
}

test('S-01 profile follows markup and relationship family, including edits', () => {
  for (const strict of [false, true]) {
    const profile = strict ? 'strict' : 'transitional';
    const namespace = strict ? 'http://purl.oclc.org/ooxml/spreadsheetml/main' : sml;
    const family = strict ? 'http://purl.oclc.org/ooxml/officeDocument/relationships' : doc;
    const parts = Object.fromEntries(Object.keys(base).map(key => [key, Buffer.from(source(key)
      .replaceAll(sml, namespace).replaceAll(doc, family).replace('<workbook ', '<workbook conformance="' + profile + '" '))]));
    const bytes = archive(parts);
    const session = open(bytes);
    assert.deepEqual(Buffer.from(session.serialize()), bytes);
    const edited = save(session);
    for (const ast of [session.ast(), edited.after.ast()]) {
      assert.equal(ast.source.family, profile);
      assert.equal(ast.source.relationships.find(r => !r.source).type, family + '/officeDocument');
    }
    assert.match(str(edited.parts[book]), new RegExp('conformance="' + profile + '"'));
    assert.ok(str(edited.parts[page]).includes(namespace));
    if (strict) {
      assert.throws(() => parse({ ...parts, [root]: base[root] }), /officeDocument/);
      assert.throws(() => parse({ ...parts, [page]: base[page] }), /namespace/);
    }
  }
  assert.throws(() => parse(xml(book, '<workbook ', '<workbook conformance="strict" ')), /conformance/);
});

// Write variants independently of the reader. The one-entry archive only tests
// physical framing, so no workbook is needed beyond the content-types stream.
function physical({ signature, wide = false, growth = false } = {}) {
  const raw = Buffer.from(zipSync({ [types]: base[types] }, { level: 0 }));
  const offset = raw.readUInt32LE(raw.length - 6);
  const local = raw.subarray(0, offset);
  const central = raw.subarray(offset, -22);
  const trailer = raw.subarray(-22);
  const size = base[types].length;
  const crc = raw.readUInt32LE(14);
  const data = [];
  if (signature !== undefined) {
    local.writeUInt16LE(8, 6);
    central.writeUInt16LE(8, 8);
    local.fill(0, 14, 26);
    const d = Buffer.alloc(12);
    d.writeUInt32LE(crc);
    d.writeUInt32LE(size, 4);
    d.writeUInt32LE(size, 8);
    if (signature) data.push(Buffer.from('504b0708', 'hex'));
    data.push(d);
  }
  let extra = Buffer.alloc(0);
  if (wide) {
    // Only the local header offset is a ZIP64 field in this directory.
    central.writeUInt32LE(0xffffffff, 42);
    central.writeUInt16LE(45, 6);
    local.writeUInt16LE(45, 4);
    extra = Buffer.from('010008000000000000000000', 'hex');
    central.writeUInt16LE(extra.length, 30);
  }
  let pad = Buffer.alloc(0);
  if (growth) {
    pad = Buffer.from('20a2080028a0040000000000', 'hex');
    local.writeUInt16LE(pad.length, 28);
  }
  const start = 30 + Buffer.byteLength(types);
  const head = Buffer.concat([local.subarray(0, start), pad, local.subarray(start), ...data]);
  const end = Buffer.concat([central, extra]);
  trailer.writeUInt32LE(head.length, 16);
  trailer.writeUInt32LE(end.length, 12);
  if (!wide) return Buffer.concat([head, end, trailer]);
  const z = Buffer.alloc(76);
  z.writeUInt32LE(0x06064b50);
  z.writeBigUInt64LE(44n, 4);
  z.writeUInt16LE(45, 12);
  z.writeUInt16LE(45, 14);
  z.writeBigUInt64LE(1n, 24);
  z.writeBigUInt64LE(1n, 32);
  z.writeBigUInt64LE(BigInt(end.length), 40);
  z.writeBigUInt64LE(BigInt(head.length), 48);
  z.writeUInt32LE(0x07064b50, 56);
  z.writeBigUInt64LE(BigInt(head.length + end.length), 64);
  z.writeUInt32LE(1, 72);
  trailer.fill(0xff, 8, 20);
  return Buffer.concat([head, end, z, trailer]);
}

test('S-02 ZIP headers, methods, descriptors, CRC, partial ZIP64 fields and conflicting directory', () => {
  for (const config of [{}, { signature: false }, { signature: true }, { wide: true }]) {
    const data = physical(config);
    assert.equal(str(openXlsxPackage(data).entries.get(types)), source(types));
    if (config.signature !== undefined) {
      data[data.readUInt32LE(data.length - 6) - 1] ^= 1;
      assert.throws(() => openXlsxPackage(data), /descriptor.*Content_Types/);
    }
  }
  for (const [offset, error] of [[8, /header/], [14, /checksum/], [30, /header/], [70, /checksum/]]) {
    const changed = physical();
    changed[offset] ^= 1;
    assert.throws(() => openXlsxPackage(changed), error);
  }
  const wide = physical({ wide: true });
  wide[wide.length - 22 - 76 - 10] = 4;
  assert.throws(() => openXlsxPackage(wide), /central directory/);
  const nonAscii = physical();
  nonAscii[30] = nonAscii[nonAscii.readUInt32LE(nonAscii.length - 6) + 46] = 0xc0;
  assert.throws(() => openXlsxPackage(nonAscii), /central directory/);
  assert.throws(() => openXlsxPackage(archive({ 'XL/WORKBOOK.XML': base[book] })), /Duplicate OPC/);
});

test('S-03 physical names, equivalent aliases and slash-derived parts never overwrite', () => {
  for (const name of ['/a.xml', 'a//b.xml', 'a/./b.xml', 'a/../b.xml', 'a/b.', 'a/%2E%2E/b', 'a/%2f.xml', '%ZZ']) {
    assert.throws(() => openXlsxPackage(archive({ [name]: base[book] })), /Unsafe OPC/, name);
  }
  assert.throws(() => parse({ 'XL/%77orkbook.xml': base[book] }), /Duplicate OPC/);
  assert.throws(() => parse({ 'XL/WORKBOOK.xml/note.txt': Buffer.from('x') }), /derives from another part/);
  const name = 'records/%E6%9C%AC.xml';
  const input = { [name]: Buffer.from('<other/>') };
  assert.equal(str(save(parse(input)).parts[name]), '<other/>');
});

test('S-04 content types, unused defaults, equivalent overrides and new table', () => {
  const changes = { ...xml(types, '</Types>', '<Default Extension="XYZ" ContentType="text/plain"/>' +
    '<Default Extension="unused" ContentType="text/plain"/></Types>'),
    'a.XyZ': Buffer.from('ok') };
  const incomplete = parse({ ...changes, 'no.mime': Buffer.from('none') });
  const session = parse(changes);
  assert.match(str(unzipSync(session.serialize())[types]), /Extension="unused"/);
  const part = (ast, path) => ast.source.parts.find(item => item.path === path);
  assert.equal(part(session.ast(), page).declaration, 'Override');
  assert.equal(part(session.ast(), 'a.XyZ').contentType, 'text/plain');
  assert.equal(part(incomplete.ast(), 'no.mime').declaration, 'missing');
  assert.throws(() => save(incomplete), /content type is missing for no.mime/);
  for (const [key, value] of [['Default', 'Extension="XmL"'], ['Override', 'PartName="/XL/WORKBOOK.XML"']]) {
    assert.throws(() => parse(xml(types, '</Types>', '<' + key + ' ' + value + ' ContentType="text/plain"/></Types>')), /Duplicate OPC/);
  }
  session.apply({ kind: 'sheet.addTable', sheetId: sheet, name: 'Checks', range: 'C1:D3', columns: ['One', 'Two'] });
  const { after, parts } = save(session);
  const table = after.ast().source.parts.find(row => row.path.includes('/tables/'));
  assert.equal(table.declaration, 'Override');
  assert.equal(table.contentType, 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml');
  // An unrelated edit must leave this legal, currently unused mapping intact.
  assert.match(str(parts[types]), /Extension="unused"/);
  assert.ok(after.ast().source.parts.every(item => item.declaration !== 'missing'));
  assert.equal(part(after.ast(), 'a.XyZ').contentType, 'text/plain');
});

test('S-05 declarations, byte order, prohibited DTDs, binary bytes and optional growth hint', () => {
  for (const be of [false, true]) {
    const data = Buffer.from('\ufeff' + source(page).replace('UTF-8', 'UTF-16'), 'utf16le');
    const { parts } = save(parse({ [page]: be ? data.swap16() : data, 'raw.bin': Buffer.from([255, 0, 128]),
      ...xml(types, '</Types>', '<Default Extension="bin" ContentType="application/octet-stream"/></Types>') }));
    assert.match(str(parts[page]), /encoding="UTF-8"/i);
    assert.deepEqual([...parts['raw.bin']], [255, 0, 128]);
  }
  for (const bad of ['UTF-16', 'ISO-8859-1']) {
    assert.throws(() => parse(xml(types, 'UTF-8', bad)), /encoding.*Content_Types/);
  }
  assert.throws(() => parse(xml(rels, '<Relationships ', '<!DOCTYPE Relationships><Relationships ')), /Document type/);
  assert.throws(() => parse(xml(page, '<worksheet ', '<q:worksheet ')), /prefix|namespace/);
  const padded = physical({ growth: true });
  assert.equal(str(openXlsxPackage(padded).entries.get(types)), source(types));
  padded[30 + types.length + 4] ^= 1;
  assert.throws(() => openXlsxPackage(padded), /growth hint/);
  const input = zipSync({ ...base, [page]: [base[page], { extra: { 0xa220: Buffer.from('28a0040000000000', 'hex') } }] });
  const s = open(input);
  assert.deepEqual(Buffer.from(s.serialize()), Buffer.from(input));
  const output = save(s).after.serialize();
  assert.equal(Buffer.from(output).includes(Buffer.from('20a2080028a0', 'hex')), false);
});

const rel = (id, target, mode = '', type = 'urn:other/worksheet') =>
  '<Relationship Id="' + id + '" Type="' + type + '" Target="' + target + '"' +
    (mode ? ' TargetMode="' + mode + '"' : '') + '/>';
const more = extra => xml(rels, '</Relationships>', extra + '</Relationships>');

test('S-08 relationship ownership, ids, URI diagnostics, targets and invalid modes', () => {
  const additions = rel('外部', 'https://example.invalid/%41?q=%2F#p', 'External') +
    rel('bad', 'https://example.invalid/%ZZ', 'External');
  const missing = parse(more(rel('absent', 'missing.bin')));
  assert.equal(missing.ast().source.diagnostics.find(r => r.id === 'absent').issue, 'missing-target');
  assert.throws(() => save(missing), /dangling/);
  const session = parse(more(additions));
  const { after, parts } = save(session);
  for (const ast of [session.ast(), after.ast()]) {
    const byId = id => ast.source.relationships.find(r => r.id === id);
    assert.equal(byId('外部').issue, undefined);
    assert.equal(byId('外部').source, book);
    assert.equal(byId('bad').issue, 'invalid-uri');
    assert.equal(byId('bad').target, 'https://example.invalid/%ZZ');
  }
  assert.ok(str(parts[rels]).includes(additions));
  for (const [extra, reason] of [[rel('rId1', 'extra'), /Duplicate relationship/], [rel('1bad', 'x'), /Id/],
    [rel('x', 'a', 'internal'), /TargetMode/], [rel('x', 'a', '', 'urn:%GG'), /Type/],
    [rel('x', ''), /incomplete/], [rel('x', 'https://example.invalid/'), /absolute URI/]]) {
    assert.throws(() => parse(more(extra)), reason);
  }
  const orphan = parse({ 'unknown/_rels/file.xml.rels': more(rel('outside', 'https://example.invalid', 'External'))[rels] });
  assert.equal(orphan.ast().source.relationships.find(r => r.id === 'outside').issue, 'missing-source');
});

test('S-09 unfamiliar relationships and binary payload, invalid and interleaved parts', () => {
  const blob = Buffer.from([0, 0x91, 0xff, 4]);
  const parts = { ...base, ...more(rel('extra', '../survey/data.raw')),
    ...xml(types, '</Types>', '<Default Extension="raw" ContentType="application/octet-stream"/></Types>'),
    'survey/data.raw': blob, 'unused.raw': blob, [page + '/[0].piece']: base[page].slice(0, 90),
    [page + '/[1].last.piece']: base[page].slice(90) };
  delete parts[page];
  const session = open(zipSync(parts));
  const result = save(session);
  assert.equal(result.after.ast().source.relationships.find(r => r.id === 'extra').resolved, 'survey/data.raw');
  assert.ok(result.parts[page]);
  assert.ok(!Object.keys(result.parts).some(n => n.endsWith('.piece')));
  for (const key of ['survey/data.raw', 'unused.raw']) assert.deepEqual([...result.parts[key]], [...blob]);
  assert.throws(() => parse(parts), /mixes whole/);
  delete parts[page + '/[0].piece'];
  assert.throws(() => open(zipSync(parts)), /OOXML interleaved sequence is incomplete for xl\/worksheets\/sheet1\.xml: missing index 0$/u);
});

test('S-10 workbook and worksheet targets must come from the unique root and scoped Id', () => {
  const path = 'records/ledger.xml';
  const target = 'data/region.xml';
  const custom = { ...xml(root, book, path), [path]: base[book], [target]: base[page],
    'records/sharedStrings.xml': base['xl/sharedStrings.xml'],
    [types]: Buffer.from(source(types).replace(book, path).replace(page, target)
      .replace('xl/sharedStrings.xml', 'records/sharedStrings.xml')),
    'records/_rels/ledger.xml.rels': xml(rels, 'worksheets/sheet1.xml', '../data/region.xml')[rels] };
  const session = open(zipSync(custom));
  assert.equal(session.ast().source.workbookPart, path);
  assert.ok(session.ast().source.parts.some(item => item.path === 'records/sharedStrings.xml'));
  assert.equal(session.ast().workbook.sheets[0].partPath, target);
  const { parts, after } = save(session);
  assert.equal(after.ast().workbook.sheets[0].partPath, target);
  assert.ok(!parts[book] && !parts[page]);
  assert.throws(() => parse(xml(root, '</Relationships>', rel('other', book, '', doc + '/officeDocument') + '</Relationships>')), /multiple officeDocument/);
  assert.throws(() => parse(xml(root, 'officeDocument/2006/relationships/officeDocument', 'other')), /officeDocument relationship is missing/);
  assert.throws(() => parse(xml(rels, 'Id="rId1"', 'Id="other"')), /sheet relationship is missing/);
  assert.throws(() => parse(xml(rels, 'worksheets/sheet1.xml', 'absent.xml')), /target is missing/);
});

const scope = 'xmlns:mc="' + mc + '" xmlns:s="' + sml + '" xmlns:u="urn:unknown" xmlns:v="urn:unknown" mc:Ignorable="u"';
const row = i => '<row r="' + i + '"><c r="A' + i + '"><v>' + i + '</v></c></row>';
const wrap = body => '<s:worksheet ' + scope + '>' + body + '</s:worksheet>';
const pageWith = (body, attrs = '', ext = '') => ({ [page]: Buffer.from(source(page)
  .replace('<worksheet ', '<worksheet ' + scope + ' ' + attrs + ' ')
  .replace('<sheetData/>', '<sheetData>' + body + '</sheetData>' + ext)) });
const project = body => serializeOoxmlXml(processMarkupCompatibility(parseOoxmlXml(wrap(body), page), SUPPORTED_XLSX_NAMESPACES));
const rows = session => session.ast().worksheets.get(sheet).rows.map(item => item.index);
const required = ' mc:MustUnderstand="u"';
const alt = body => '<mc:AlternateContent>' + body + '</mc:AlternateContent>';
const choice = (requires, content, attrs = '') => '<mc:Choice Requires="' + requires + '"' + attrs + '>' + content + '</mc:Choice>';
const fallback = content => '<mc:Fallback>' + content + '</mc:Fallback>';

test('S-15 aliases use namespace URI, a nested prefix override ends with its scope', () => {
  const body = '<v:item v:id="a"/><s:row u:flag="gone" xmlns:u="urn:other" v:flag="gone">' +
    '<u:item/><v:item/></s:row><u:item/>';
  const active = project(body);
  assert.match(active, /<u:item\/>/);
  assert.equal((active.match(/:item/g) ?? []).length, 1);
  assert.ok(!active.includes('v:flag') && active.includes('u:flag'));
  assert.doesNotMatch(active, /mc:Ignorable/);
  const session = parse(pageWith('<v:block>' + row(1) + '</v:block>' + row(2)));
  assert.deepEqual(rows(session), [2]);
  const { parts, after } = save(session);
  assert.deepEqual(rows(after), [2, 5]);
  assert.match(str(parts[page]), /<v:block>/);
});

test('S-16 only process listed wrappers, keep child order and attribute ownership after editing', () => {
  const children = '<v:box key="owner">' + row(1) + row(2) + '</v:box><v:other>' + row(3) + '</v:other>' + row(4);
  const active = project('<s:sheetData mc:ProcessContent="u:box">' + children + '</s:sheetData>');
  assert.doesNotMatch(active, /key="owner"|:box|:other|ProcessContent|r="A3"/);
  assert.ok(active.indexOf('A1') < active.indexOf('A2') && active.indexOf('A2') < active.indexOf('A4'));
  for (const listed of [true, false]) {
    const session = parse(pageWith(children, listed ? 'mc:ProcessContent="u:box"' : ''));
    const expected = listed ? [1, 2, 4] : [4];
    assert.deepEqual(rows(session), expected);
    const { parts, after } = save(session);
    assert.deepEqual(rows(after), [...expected, 5]);
    assert.match(str(parts[page]), /<v:box key="owner"><row/);
  }
});

test('S-17 ignored and dormant MustUnderstand never block an edit, surviving requirements do', () => {
  const ignored = '<v:skip' + required + '>' + row(1) + '</v:skip>';
  const dormant = alt(choice('u', row(2), required) + choice('s', row(3)) + fallback('<s:row' + required + '/>'));
  const session = parse(pageWith(ignored + dormant));
  assert.deepEqual(rows(session), [3]);
  assert.deepEqual(rows(save(session).after), [3, 5]);
  for (const body of ['<s:row' + required + '/>', alt(choice('s', row(1), required)),
    '<u:box mc:ProcessContent="u:box"' + required + '/>', alt(choice('u', row(1)) + fallback('<s:row' + required + '/>'))]) {
    assert.throws(() => project(body), /MustUnderstand namespace is unavailable: urn:unknown/);
  }
  assert.throws(() => parse(xml(book, '<workbook ', '<workbook ' + scope + required + ' ')), /MustUnderstand/);
});

test('S-18 require all prefixes, select first matching branch, fallback or nothing, report invalid order', () => {
  const body = alt(choice('s u', row(1)) + choice('s', row(2)) + choice('s', row(3)) + fallback(row(4))) +
    alt(choice('u', row(5)) + fallback(row(6))) + alt(choice('u', row(7))) + alt(fallback(row(8)));
  const session = parse(pageWith(body));
  assert.deepEqual(rows(session), [2, 6, 8]);
  const report = session.inspectPackage({ view: 'workbook-compatibility', part: page });
  assert.match(report.diagnostic, /Choice elements followed by at most one Fallback/);
  const valid = parse(pageWith(body.replace(alt(fallback(row(8))), '')));
  const trace = valid.inspectPackage({ view: 'workbook-compatibility', part: page });
  assert.deepEqual(trace.rows.filter(r => r.category === 'alternate').map(r => r.selected), [1, 'fallback', null]);
  assert.deepEqual(rows(save(valid).after), [2, 5, 6]);
});


test('S-18 unqualified Requires controls choice regardless of the order of ignorable attributes',()=>{
  const active='<c r="A1"><v>41</v></c>';
  const dormant=choice('s','<c r="A1"><v>73</v></c>')+fallback('<c r="A1"><v>90</v></c>');
  for(const profile of ['strict','transitional'])for(const first of [true,false]){
    const marker=key=>'<u:marker key="'+key+'"/>';
    const attrs=first?'u:Requires="u" Requires="s"':'Requires="s" u:Requires="u"';
    const body=alt(marker('before')+'<mc:Choice '+attrs+'>'+active+'</mc:Choice>'+marker('between')+dormant+marker('after'));
    const pageParts=pageWith('<row r="1">'+body+'</row>');
    const parts=Object.fromEntries(Object.entries({...base,...pageParts}).map(([path,bytes])=>[path,Buffer.from(profile==='strict'
      ?str(bytes).replaceAll(sml,ns.strictSpreadsheetml).replaceAll(doc,ns.strictRelationshipAttributes)
        .replace('<workbook ','<workbook conformance="strict" '):str(bytes))]));
    const s=parse(parts);
    const check=(book,value)=>{
      assert.equal(cell(book,'A1').value,value);
      const trace=book.inspectPackage({view:'workbook-compatibility',part:page});
      assert.equal(trace.diagnostic,undefined);
      const record=trace.rows.find(r=>r.category==='alternate');
      assert.equal(record.selected,0);
      assert.deepEqual(record.choices.map(c=>c.requires.map(r=>r.prefix)),[['s'],['s']]);
    };
    try{
      check(s,41);
      s.apply({kind:'sheet.setCell',sheet,cell:'A1',value:42});check(s,42);
      assert.ok(s.undo());check(s,41);assert.ok(s.redo());check(s,42);
      for(const mode of ['incremental','full']){
        const bytes=s.compile({mode}).bytes,xml=str(unzipSync(bytes)[page]);
        const saved=open(bytes);
        try{check(saved,42)}finally{saved.close()}
        for(const key of ['before','between','after'])assert.ok(xml.includes(marker(key)));
        assert.ok(xml.includes(dormant)&&xml.includes(attrs));
      }
    }finally{s.close()}
  }
});

test('S-18 DOCX and PPTX compatibility projection keeps legacy defaults and resolves mixed attributes',()=>{
  for(const [uri,known] of [[ns.wordprocessingml,SUPPORTED_DOCX_NAMESPACES],[ns.presentationml,SUPPORTED_PPTX_NAMESPACES]]){
    const read=body=>{
      const root='<p:r xmlns:p="'+uri+'" xmlns:mc="'+mc+'" xmlns:u="urn:extra" mc:Ignorable="u">'+alt(body)+'</p:r>';
      let result;
      processMarkupCompatibility(parseOoxmlXml(root),known,{onAlternate:r=>{result=r.selected}});
      return result;
    };
    assert.equal(read(choice('p','')+fallback('')),0);
    assert.equal(read(choice('u','')+fallback('')),'fallback');
    assert.equal(read(choice('u','')),null);
    assert.equal(read('<mc:Choice u:Requires="u" Requires="p"/>'+fallback('')),0);
    assert.equal(read('<mc:Choice u:Requires="p" Requires="u"/>'+fallback('')),'fallback');
    assert.equal(read('<mc:Choice u:Requires="p"/>'+fallback('')),0);
    assert.equal(read(choice('p\u00a0p','')+fallback('')),0);
  }
});

test('S-15 to S-18 compatibility checks distinguish names, namespace aliasing and XML list separators',()=>{
  const verify=(body,attributes='')=>processMarkupCompatibility(
    parseOoxmlXml(wrap(body).replace('<s:worksheet ','<s:worksheet '+attributes+' '),page),
    new Set(SUPPORTED_XLSX_NAMESPACES),{validateDirectives:true,validateOrder:true});
  const checkInvalid=(body,diagnostic)=>{
    assert.throws(()=>verify(body),diagnostic);
    const doc=parse(pageWith(row(1)+body));
    try{
      const issue=doc.inspectPackage({view:'workbook-compatibility',part:page}).diagnostic;
      assert.match(issue,diagnostic);
      assert.equal(cell(doc,'A1').value,1);
    }finally{doc.close()}
  };
  checkInvalid('<u:ignored mc:Ignorable="mc"/>',/Ignorable.*compatibility namespace/iu);
  checkInvalid('<row r="2" mc:MustUnderstand="mc"/>',/MustUnderstand.*compatibility namespace/iu);
  checkInvalid('<row r="2" mc:ProcessContent="s:box"/>',/ProcessContent.*ignorable/iu);
  checkInvalid('<row r="2" mc:ProcessContent="v:1bad"/>',/ProcessContent.*name/iu);
  checkInvalid('<row r="2" mc:ProcessContent="v:box\u00a0v:later"/>',/ProcessContent.*name/iu);
  checkInvalid(alt(choice('mc','')),/Requires.*compatibility namespace/iu);
  checkInvalid(alt(choice('s\u00a0u','')),/Choice Requires/iu);
  checkInvalid(alt('<mc:Choice u:Requires="s"/>'),/Choice Requires/iu);
  checkInvalid(alt(choice('s','',' extra="unqualified"')),/Choice.*attribute/iu);
  checkInvalid(alt(choice('s','')+'<mc:Fallback selected="0"/>'),/Fallback.*attribute/iu);
  checkInvalid(alt(choice('s','')).replace('<mc:AlternateContent>','<mc:AlternateContent s:item="extra">'),/AlternateContent.*attribute/iu);
  checkInvalid(alt(choice('s','')+'<s:other/>'),/Choice elements followed by at most one Fallback/iu);
  checkInvalid('<mc:Choice Requires="s"/>',/Choice.*AlternateContent/iu);
  checkInvalid('<mc:Fallback/>',/Fallback.*AlternateContent/iu);
  const text=serializeOoxmlXml(verify('<v:数据><s:row r="5"/></v:数据><v:discard><s:row r="6"/></v:discard>',
    'mc:ProcessContent="u:数据"'));
  assert.ok(text.includes('r="5"')&&!text.includes('r="6"'));
  const choices=alt('<u:extra/>'+choice('s&#9;s&#13;s&#10;s','<s:row r="1"/>')+fallback('')+'<v:trace/>');
  assert.ok(serializeOoxmlXml(verify(choices)).includes('r="1"'));
  const permitted='<s:row mc:Ignorable="u" mc:ProcessContent="u:*"><v:box><s:c r="A1"/></v:box></s:row>';
  assert.ok(serializeOoxmlXml(verify(permitted)).includes('r="A1"'));
  const unselected=alt(choice('s','<s:row r="2"/>')+choice('u','<s:row mc:MustUnderstand="u"/>'));
  assert.ok(serializeOoxmlXml(verify(unselected)).includes('r="2"'));
});

test('S-19 application extension lists preserve payload and order without consuming private directives', () => {
  const payload = '<v:private' + required + '><u:x/></v:private>';
  const ext = '<extLst><ext uri="urn:one">' + payload + '</ext><ext uri="urn:two"><u:x/></ext></extLst>';
  const session = parse(pageWith('<v:private/>' + row(1), '', ext));
  assert.deepEqual(rows(session), [1]);
  const { parts, after } = save(session);
  const result = str(parts[page]);
  assert.ok(result.includes(ext));
  assert.deepEqual(rows(after), [1, 5]);
  for (const ns of [sml, 'http://purl.oclc.org/ooxml/spreadsheetml/main']) {
    const xml = wrap('<v:private/>' + ext.replace('<extLst>', '<extLst xmlns="' + ns + '">'));
    const projection = serializeOoxmlXml(processMarkupCompatibility(parseOoxmlXml(xml, page), SUPPORTED_XLSX_NAMESPACES));
    assert.equal((projection.match(/<v:private/g) ?? []).length, 1);
    assert.ok(projection.includes(payload));
  }
});

test('S-16/18 insert a cell between two selected siblings without changing the dormant copy', () => {
  const dormant = '<c r="B1"><v>91</v></c>';
  const branch = choice('s', '<c r="A1"><v>1</v></c><c r="C1"><v>3</v></c>') + fallback(dormant);
  const session = parse(pageWith('<row r="1">' + alt(branch) + '</row>'));
  session.apply({ kind: 'sheet.setCell', sheet, cell: 'B1', value: 2 });
  const { parts, after } = save(session);
  assert.deepEqual(['A1', 'B1', 'C1'].map(addr => Number(cell(after, addr).value)), [1, 2, 3]);
  assert.ok(str(parts[page]).includes(fallback(dormant)));
});

test('I10 distinguish index 0, an explicit empty string, a styled blank and an invalid shared string', () => {
  const first = createEmptyXlsxDocumentSession('index.xlsx', opts);
  for (const [address, text] of [['A1', 'first'], ['B1', '']]) {
    first.apply({ kind: 'sheet.setSharedString', sheetId: sheet, cell: address, item: { kind: 'plain', text } });
  }
  const parts = unzipSync(first.serialize());
  first.close();
  const third = xml => open(zipSync({ ...parts, [page]: Buffer.from(str(parts[page]).replace('</row>', xml + '</row>')) }));
  const placeholder = '<c r="C1" t="s" s="0"/>';
  const input = third(placeholder);
  try {
    input.apply({ kind: 'sheet.setCell', sheet, cell: 'D1', value: 23 });
    for (const mode of ['incremental', 'full']) {
      const { bytes } = input.compile({ mode });
      assert.ok(str(unzipSync(bytes)[page]).includes(placeholder));
      const after = open(bytes);
      try {
        assert.deepEqual(['A1', 'B1', 'C1', 'D1'].map(address => cell(after, address).value), ['first', '', null, 23]);
      } finally { after.close(); }
    }
  } finally { input.close(); }
  const broken = third('<c r="C1" t="s"><v>721</v></c>');
  try {
    assert.throws(() => cell(broken, 'C1'), /不可读|unreadable/);
    assert.throws(() => broken.compile({ mode: 'full' }), /shared string index.*721/);
  } finally { broken.close(); }
});

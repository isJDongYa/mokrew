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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-package');
const load = name => readFileSync(join(fixtures, name));
const packageModule = (name, file) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', file)));
const { create } = await packageModule('growth.document.pptx', 'format.js');
const { createPptxDocumentSession, createPptxDocumentSessionWithPassword } = await packageModule('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText } = await packageModule('document', 'opc/opc/package.js');
const { inspectOfficeCompoundContainer } = await packageModule('document', 'opc/ooxml/encryption.js');
const { firstOoxmlElement, parseOoxmlXml } = await packageModule('document', 'opc/ooxml/xmlAst.js');
const { OOXML_NAMESPACE: ns } = await packageModule('document', 'opc/ooxml/namespaces.js');

const plain = 'pptx-36-dispatch-package.pptx';
const strict = 'pptx-37-strict-channel-survey.pptx';
const pieces = 'pptx-38-interleaved-dispatch.pptx';
const invalidSchema = 'comparison-38-schema-invalid.pptx';
const signed = 'pptx-39-signed-dispatch-register.pptx';
const standard = 'comparison-39-standard-dispatch-vault.pptx';
const agile = 'comparison-39-agile-dispatch-vault.pptx';
const legacy = 'comparison-38-legacy-labelled.ppt';
const secret = 'Fictitious-Dispatch-39';
const main = 'package/dispatch.xml';
const firstSlide = 'package/hall/inspection.xml';
const secondSlide = 'ppt/slides/slide2.xml';
const mainRels = 'package/_rels/dispatch.xml.rels';
const slideRels = 'package/hall/_rels/inspection.xml.rels';
const picture = 'ppt/media/DECK%20detail.png';
const orphan = 'package/sensors/receipt.bin';
const thumb = 'docProps/transfer-thumbnail.png';
const origin = '_xmlsignatures/origin.sigs';
const signature = '_xmlsignatures/dispatch.xml';
const certificate = '_xmlsignatures/fictitious-transfer.cer';
const nativeMime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';
const title = 'Dock transfer inspection';
const amended = 'Dock transfer inspection verified';

const open = (name = plain, bytes = load(name)) => createPptxDocumentSession(name, bytes);
const list = (session, section, extra) => session.inspectPackage({ section, ...extra }).rows;
const find = (rows, key) => rows.find(row => row.key === key).detail;
const current = (session, page = 0) => session.ast().presentation.slides[page];
const shape = session => current(session).elements.find(element => element.id === '2');
const nativeEdit = (session, search = title, replacement = amended) => {
  const command = { kind: 'presentation.replaceText', slideId: current(session).id, search, replacement, matchCase: true };
  assert.equal(session.apply(command).changed, true);
};
const writeCase = (name, data) => {
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, name), data);
  return data;
};
const changed = (old, currentBytes) => {
  const a = readOoxmlArchive(old);
  const b = readOoxmlArchive(currentBytes);
  assert.deepEqual([...a.keys()].sort(), [...b.keys()].sort());
  return [...a].filter(([part, bytes]) => !Buffer.from(bytes).equals(Buffer.from(b.get(part)))).map(([part]) => part);
};
function patchPart(bytes, path, fun) {
  const entries = readOoxmlArchive(bytes);
  const source = readArchiveText(entries, path);
  const next = fun(source);
  assert.notEqual(next, source, path);
  entries.set(path, Buffer.from(next));
  return writeOoxmlArchive(entries);
}
const replacePart = (bytes, part, before, after) => patchPart(bytes, part, source => source.replace(before, after));
const formatOpen = (engine, name, bytes, password) => engine.open({ id: name, name, bytes, password, history: [], cursor: 0, cleanCursor: 0 });

test('PPTX-P002/P005–P009/P013/P015/P025/P027/P034/P036–P038/P045/P055/P057/P058 resolve and retain the native package', () => {
  const before = load(plain);
  const native = open();
  try {
    const summary = find(list(native, 'overview'), main);
    assert.deepEqual([summary.identity, summary.contentType, summary.family, summary.thumbnail], ['pptx', nativeMime, 'transitional', thumb]);
    const model = native.preview({ resourceUrlBuilder: (_name, id) => 'case://asset/' + id });
    assert.equal(model.presentation.partPath, main);
    assert.equal(model.presentation.slides[0].partPath, firstSlide);
    assert.equal(shape(native).meta.sourceAnchor.locator, firstSlide + '#shape=2');
    assert.equal(model.resources[picture]?.url, 'case://asset/' + picture);
    assert.equal(model.resources[picture]?.mimeType, 'image/png');
    assert.equal(find(list(native, 'parts', { query: picture }), picture).contentType, 'image/png');
    assert.equal(find(list(native, 'parts', { query: main }), main).contentType, nativeMime);
    assert.match(find(list(native, 'parts', { query: orphan }), orphan).contentType, /^application\/octet-stream$/u);
    const pictureRel = list(native, 'relationships', { query: 'Deck%20detail' }).find(row => row.detail.target?.startsWith('../../ppt')).detail;
    assert.equal(pictureRel.resolvedTarget, picture);
    assert.equal(pictureRel.part, slideRels);
    assert.equal(pictureRel.mode, 'Internal');
    const slideRel = list(native, 'relationships', { query: './hall/inspection.xml' })[0].detail;
    assert.equal(slideRel.target, './hall/inspection.xml');
    assert.equal(slideRel.resolvedTarget, firstSlide);
    assert.equal(slideRel.source, main);
    const rootRel = list(native, 'relationships', { query: '/officeDocument' })
      .find(row => row.detail.type.endsWith('/officeDocument'));
    assert.equal(rootRel.detail.source, '/');
    assert.equal(rootRel.detail.resolvedTarget, main);
    const outside = list(native, 'relationships', { query: 'deck%2Fview' })[0].detail;
    assert.equal(outside.mode, 'External');
    assert.equal(outside.target, 'https://example.com/deck%2Fview?gate=A#top');
    assert.equal(outside.resolvedTarget, outside.target);
    const invalid = find(list(native, 'relationships', { query: 'invalidExampleUri' }), 'invalidExampleUri');
    assert.equal(invalid.diagnostic, 'invalid-external-uri');
    assert.equal(invalid.target, 'https://example.com/a%Q0');
    assert.equal(find(list(native, 'overview'), 'title').value, title);
    const spoofed = patchPart(before, 'docProps/core.xml', source => source.replace(/<\/(?:cp:)?coreProperties>$/u,
      end => '<fake:title xmlns:fake="urn:fictitious:title">Forged title</fake:title>' + end));
    const hidden = open(plain, spoofed);
    assert.equal(find(list(hidden, 'overview'), 'title').value, title);
    hidden.close();
    nativeEdit(native);
    const saved = writeCase('pptx-36-dispatch-package-reopened.pptx', native.serialize());
    assert.deepEqual(changed(before, saved), [firstSlide]);
    const reopened = open(plain, saved);
    try {
      assert.equal(shape(reopened).text, amended);
      assert.deepEqual(reopened.readPreviewResource(picture).bytes, native.readPreviewResource(picture).bytes);
      assert.deepEqual(reopened.readPart(thumb), reopened.readPart(picture));
      assert.deepEqual(reopened.readPart(orphan), Buffer.from('BRG-36\0RADIO-CHANNEL-12\0PRESERVE\xff', 'latin1'));
      assert.equal(shape(reopened).meta.nodeId, shape(native).meta.nodeId);
    } finally { reopened.close() }
  } finally { native.close() }
});

test('PPTX-P016/P017/P019–P024/P053/P054/P060/P061/P063/P064 preserve both compatibility branches and opaque XML', () => {
  const source = load(plain);
  const before = readOoxmlArchive(source);
  const native = open();
  try {
    assert.equal(shape(native).text, title);
    assert.equal(current(native, 1).elements.find(value => value.id === '2').text, 'Dispatch receipt ready');
    assert.ok(current(native).elements.some(value => value.text === 'Readings reviewed at the east dispatch desk.'));
    const mce = list(native, 'compatibility', { part: firstSlide });
    for (const [attr, value] of Object.entries({
      Ignorable: 'q', ProcessContent: 'q:pass', PreserveElements: 'q:retired', PreserveAttributes: 'q:receipt',
    })) {
      const directive = find(mce, 'mc:' + attr);
      assert.equal(directive.value, value);
      assert.equal(directive.bindings, 'q = urn:echoink:fixture:transfer');
      assert.ok(directive.position >= 0);
    }
    assert.equal(find(mce, 'q:receipt').kind, 'preserved');
    assert.equal(find(mce, 'q:retired').kind, 'preserved');
    assert.equal(find(mce, 'q:ignore').kind, 'ignored-attribute');
    assert.equal(find(mce, 'x:unknown').kind, 'unknown-element');
    assert.equal(find(mce, 'x:stamp').kind, 'unknown-attribute');
    assert.equal(find(mce, 'mc:AlternateContent').selected, 'choice 2');
    assert.equal(find(mce, 'Choice 1').requires, 'a q');
    assert.equal(find(mce, 'Choice 1').supported, false);
    assert.equal(find(mce, 'Choice 2').selected, true);
    assert.equal(find(mce, 'Choice 3').supported, true);
    assert.equal(find(mce, 'Choice 3').selected, false);
    assert.equal(find(list(native, 'compatibility', { part: secondSlide }), 'mc:AlternateContent').selected, 'fallback');
    nativeEdit(native);
    const after = readOoxmlArchive(native.serialize());
    const rawBefore = readArchiveText(before, firstSlide);
    const rawAfter = readArchiveText(after, firstSlide);
    const normalized = source => source.replace(/\s+\/>/gu, '/>').replace(/<\?xml[^>]*\?>/u, '');
    const selectedOld = normalized(rawBefore).replace(title, amended);
    assert.equal(normalized(rawAfter), selectedOld);
    assert.match(rawAfter, /<q:payload label="intake"><q:value>FR-91<\/q:value><\/q:payload>/u);
    assert.deepEqual(after.get(secondSlide), before.get(secondSlide));
    const reopened = open(plain, native.serialize());
    assert.equal(shape(reopened).text, amended);
    assert.equal(find(list(reopened, 'compatibility', { part: firstSlide }), 'mc:AlternateContent').selected, 'choice 2');
    reopened.close();
  } finally { native.close() }
});

test('PPTX-P014/P065 and PPTX-V005/V006 validate Strict, Transitional and invalid effective XML', async () => {
  const loose = open(), exact = open(strict), invalid = open(invalidSchema);
  try {
    const result = await loose.validateSchema({});
    assert.deepEqual([result.family, result.invalidParts, result.checkedParts], ['transitional', 1, 19]);
    assert.equal(result.issues[0].part, slideRels);
    assert.equal(result.issues[0].relationshipId, 'invalidExampleUri');
    assert.equal(result.issues[0].code, 'invalid-target-uri');
    assert.equal(result.issues[0].origin, 'inherited');
    assert.equal(result.verdict, 'invalid');
    const ok = await exact.validateSchema({});
    assert.deepEqual([ok.family, ok.invalidParts, ok.checkedParts], ['strict', 0, 19]);
    const wrong = await invalid.validateSchema({ part: firstSlide });
    assert.deepEqual([wrong.invalidParts, wrong.checkedParts], [1, 1]);
    assert.equal(wrong.issues[0].part, firstSlide);
    assert.match(wrong.issues[0].xpath, /prstGeom$/u);
    assert.match(wrong.issues[0].detail, /not-a-native-preset/u);
    nativeEdit(exact, 'Strict channel survey', 'Strict channel survey verified');
    const saved = writeCase('pptx-37-strict-channel-survey-reopened.pptx', exact.serialize());
    const again = open(strict, saved);
    const entries = readOoxmlArchive(saved);
    const source = parseOoxmlXml(readArchiveText(entries, 'ppt/slides/slide1.xml'), 'slide1.xml');
    assert.ok(firstOoxmlElement(source, ns.strictPresentationml, 'sld'));
    assert.equal(shape(again).text, 'Strict channel survey verified');
    const checked = await again.validateSchema({});
    assert.equal(checked.family, 'strict');
    assert.equal(checked.invalidParts, 0);
    again.close();
  } finally { loose.close(); exact.close(); invalid.close() }
});

test('PPTX-P039/P041/P042/P056 and PPTX-V008 open physical ZIP pieces and preserve a clean file byte for byte', () => {
  const original = load(pieces);
  const native = open(pieces);
  try {
    const physical = list(native, 'zip', { query: '.piece' });
    assert.equal(physical.length, 2);
    const records = physical.map(({ key, detail }) => [key, detail.part, detail.piece, detail.last]);
    assert.deepEqual(records, [[firstSlide + '/[0].piece', firstSlide, 0, false],
      [firstSlide + '/[1].last.piece', firstSlide, 1, true]]);
    assert.equal(find(list(native, 'zip', { query: 'docProps/core.xml' }), 'docProps/core.xml').compression, 0);
    assert.equal(find(list(native, 'zip', { query: '[0].piece' }), firstSlide + '/[0].piece').compression, 8);
    assert.equal(shape(native).text, title);
    assert.deepEqual(native.serialize(), original);
    nativeEdit(native);
    const file = writeCase('pptx-38-interleaved-dispatch-reopened.pptx', native.serialize());
    assert.deepEqual(changed(original, file), [firstSlide]);
    const reopened = open(pieces, file);
    assert.equal(shape(reopened).text, amended);
    assert.ok(list(reopened, 'zip', { query: '.piece' }).length === 0);
    reopened.close();
  } finally { native.close() }
});

test('PPTX-P001/P003/P004/P010–P012/P018/P030–P033/P035/P040/P043/P044/P062 provide precise diagnostics', async () => {
  const bridge = create();
  try {
    assert.equal(bridge.probe('legacy.ppt'), true);
    assert.equal(bridge.probe('master.potm'), true);
    assert.equal(inspectOfficeCompoundContainer(load(legacy)).kind, 'legacy-presentation');
    await assert.rejects(() => formatOpen(bridge, legacy, load(legacy)), /旧版 PowerPoint 二进制格式/u);
    await assert.rejects(() => formatOpen(bridge, 'relabelled-legacy.pptx', load(legacy)), /旧版 PowerPoint 二进制格式/u);
    await assert.rejects(() => formatOpen(bridge, 'not-a-zip.pptx', Buffer.from('clear')), /OOXML ZIP 文件签名/u);
    const bytes = load(plain);
    await assert.rejects(() => formatOpen(bridge, 'relabelled-zip.ppt', bytes), /扩展名 \.ppt 与 Office Open XML 封装不符/u);
    const noType = replacePart(bytes, '[Content_Types].xml', nativeMime, 'application/xml');
    await assert.rejects(() => formatOpen(bridge, 'relabelled-opc.pptx', noType), /main part content type is invalid/u);
    for (const extension of ['pptx', 'potx', 'ppsx', 'pptm', 'potm', 'ppsm']) {
      const name = extension === 'pptx' ? plain : 'comparison-38-identity.' + extension;
      const input = load(name);
      await formatOpen(bridge, name, input);
      const detail = (await bridge.project(name, { view: 'presentation-package' })).rows[0].detail;
      assert.equal(detail.identity, extension);
      assert.equal(detail.mismatch, undefined);
      assert.deepEqual(await bridge.serialize(name, true), input);
      bridge.close(name);
    }
    const relabelled = 'wrong-show-extension.pptx';
    await formatOpen(bridge, relabelled, load('comparison-38-identity.ppsx'));
    {
      const detail = (await bridge.project(relabelled, { view: 'presentation-package' })).rows[0].detail;
      assert.deepEqual([detail.identity, detail.mismatch], ['ppsx', 'pptx']);
    }
    const withBadPath = path => zipSync({ ...Object.fromEntries(readOoxmlArchive(bytes)), [path]: new Uint8Array([1,2,3]) });
    const duplicateId = source => source.replace('</Relationships>', '<Relationship Id="invalidExampleUri" Target="https://example.com/" '
      + 'TargetMode="External" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"/></Relationships>');
    const withExtraType = rest => patchPart(bytes, '[Content_Types].xml', source => source.replace('</Types>', rest + '</Types>'));
    const badCrc = Buffer.from(bytes);
    for (let index = 0; index < badCrc.length - 46; index++) {
      if (badCrc.readUInt32LE(index) !== 0x02014b50) continue;
      const name = badCrc.subarray(index + 46, index + 46 + badCrc.readUInt16LE(index + 28)).toString();
      if (name === firstSlide) { badCrc[index + 16] ^= 1; break }
    }
    const checks = [
      ['duplicate normalized package part', withBadPath('ppt/media/deck%20DETAIL.png'), /Duplicate OPC part after URI normalization/u],
      ['missing target', replacePart(bytes, mainRels, './hall/inspection.xml', './hall/missing.xml'), /target is missing.+hall\/missing.xml/ui],
      ['out of package target', replacePart(bytes, mainRels, './hall/inspection.xml', '../../missing.xml'), /Unsafe OPC relationship target: \.\.\/\.\.\/missing\.xml/u],
      ['unknown MustUnderstand', replacePart(bytes, firstSlide, 'mc:Ignorable="q"', 'mc:Ignorable="q" mc:MustUnderstand="q"'), /MustUnderstand namespace is unavailable/u],
      ['unsafe empty segment', withBadPath('package//sensor.bin'), /Unsafe OPC part name/u],
      ['bad percent encoding', withBadPath('package/case%QM.bin'), /invalid percent encoding/u],
      ['duplicate per-part relationship ID', patchPart(bytes, slideRels, duplicateId), /Duplicate relationship Id invalidExampleUri/u],
      ['reserved and wrongly derived relationship part', withBadPath('package/routing.rels'), /Invalid OPC relationship part name/u],
      ['corrupt CRC', badCrc, /ZIP checksum.*package\/hall\/inspection.xml/u],
      ['duplicate Default', withExtraType('<Default Extension="PNG" ContentType="image/png"/>'), /Duplicate OPC Default/u],
      ['duplicate Override', withExtraType('<Override PartName="/PACKAGE/DISPATCH.XML" ContentType="application/xml"/>'), /Duplicate OPC Override/u],
      ['malformed MCE order', replacePart(bytes, firstSlide, '<mc:Choice Requires="a q">', '<mc:Fallback/><mc:Choice Requires="a q">'),
        /AlternateContent must have Choice/u],
      ['excessive group recursion', replacePart(bytes, firstSlide, '<p:spTree>', '<p:spTree>' + '<p:grpSp>'.repeat(520) + '</p:grpSp>'.repeat(520)),
        /XML depth limit exceeded/u],
      ['excessive animation recursion', replacePart(bytes, firstSlide, '<p:extLst>', '<p:timing>' + '<p:par>'.repeat(520) + '</p:par>'.repeat(520) + '</p:timing><p:extLst>'),
        /XML depth limit exceeded/u],
    ];
    for (const [meaning, data, error] of checks) {
      await assert.rejects(() => formatOpen(bridge, meaning + '.pptx', data), error, meaning);
    }
  } finally { await bridge.release() }
});

test('PPTX-P028/P046–P052/P059 verify real signature coverage, selected relationships and unchanged bytes', () => {
  const original = load(signed);
  const native = open(signed);
  try {
    const rows = list(native, 'signatures');
    const sig = find(rows, signature);
    assert.deepEqual([sig.origin, sig.signingTime, sig.timeFormat, sig.status],
      [origin, '2026-03-18T09:43:21+08:00', 'YYYY-MM-DDThh:mm:ssTZD', 'integrity-valid']);
    const relation = find(rows, mainRels);
    assert.equal(relation.status, 'match');
    assert.match(relation.transforms, /\/RelationshipTransform\n/u);
    assert.equal(relation.selectedIds, 'Re29f6fb19e4d431a');
    assert.equal(relation.selectedTypes, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme');
    assert.equal(find(rows, firstSlide).status, 'match');
    assert.equal(find(rows, certificate).status, 'untrusted');
    assert.match(find(rows, certificate).subject, /Fictitious Test Transfer Desk/u);
    assert.throws(() => nativeEdit(native), /digitally signed/u);
    assert.deepEqual(native.serialize(), original);
    const reopened = open(signed, native.serialize());
    assert.deepEqual(reopened.readPart(certificate), native.readPart(certificate));
    assert.deepEqual(reopened.readPart(mainRels), native.readPart(mainRels));
    assert.deepEqual(list(reopened, 'signatures'), rows);
    reopened.close();
    for (const [part, modified] of [[firstSlide, replacePart(original, firstSlide, title, amended)],
      [mainRels, replacePart(original, mainRels, './hall/inspection.xml', 'hall/inspection.xml')]]) {
      const tampered = open(signed, modified);
      try {
        assert.equal(find(list(tampered, 'signatures'), part).status, 'mismatch');
        assert.equal(find(list(tampered, 'signatures'), signature).status, 'invalid');
      } finally { tampered.close() }
    }
  } finally { native.close() }
});

test('PPTX-P029 and PPTX-E335 accept Standard or Agile passwords and reopen encrypted AST edits', async () => {
  const bridge = create();
  try {
    for (const [file, version] of [[standard, 'standard'], [agile, 'agile']]) {
      const bytes = load(file);
      assert.equal(inspectOfficeCompoundContainer(bytes).method, version);
      await assert.rejects(() => formatOpen(bridge, file, bytes), { code: 'office-password-required' });
      await assert.rejects(() => formatOpen(bridge, file, bytes, 'Incorrect-Dispatch-36'), { code: 'office-password-required' });
      await formatOpen(bridge, file, bytes, secret);
      assert.deepEqual(await bridge.serialize(file, true), bytes);
      const content = await bridge.project(file, {});
      assert.equal(content.presentation.slides[0].elements.find(element => element.id === '2').text, title);
      assert.equal(bridge.apply(file, { kind: 'presentation.replaceText', slideId: '256',
        search: title, replacement: amended }).changed, true);
      await assert.rejects(()=>bridge.serialize(file,false), /encrypted source/u);
      const saveId = 'protected-'+version;
      const name = 'pptx-39-' + version + '-reopened.pptx';
      writeCase(name, await bridge.serialize(file, false, {saveId}));
      const next = readFileSync(join(artifacts,name));
      bridge.saved(file,next,saveId);
      assert.equal(inspectOfficeCompoundContainer(next).method, 'agile');
      const reopened = await createPptxDocumentSessionWithPassword(file, next, { password: secret });
      assert.equal(shape(reopened).text, amended);
      reopened.close();
    }
    await formatOpen(bridge, plain, load(plain));
    const password = 'mokrew-Transfer-Copy';
    const encrypted = await bridge.serialize(plain, false, { password });
    assert.equal(inspectOfficeCompoundContainer(encrypted).method, 'agile');
    const reopened = await createPptxDocumentSessionWithPassword(plain, encrypted, { password });
    assert.equal(shape(reopened).text, title);
    reopened.close();
  } finally { await bridge.release() }
});

test('PPTX-P026: stable shape and time node identifiers after native save and reopen', () => {
  const name = 'pptx-19-object-clipboard-and-trigger.pptx';
  const native = open(name);
  try {
    const slide = current(native);
    const timings = slide.timingNodeIds;
    assert.notEqual(timings.length, 0);
    const oldAnimation = slide.animations[0];
    assert.ok(timings.includes(oldAnimation.id) && timings.includes(oldAnimation.behaviorTimeNodeId));
    const target = slide.elements.find(item => item.id === oldAnimation.targetShapeId);
    const stamp = target.meta.nodeId;
    assert.ok(native.apply({ kind: 'presentation.setShapeName', slideId: slide.id, shapeId: target.id, name: 'Checked transfer cue' }).changed);
    const saved = native.serialize();
    const reopened = open(name, saved);
    assert.deepEqual(current(reopened).timingNodeIds, timings);
    assert.deepEqual(current(reopened).animations[0], oldAnimation);
    assert.equal(current(reopened).elements.find(item => item.name === 'Checked transfer cue').meta.nodeId, stamp);
    reopened.close();
  } finally { native.close() }
});

test('PPTX ST-03 X16–20 derive template and slideshow types from the current AST without changing the active file',()=>{
  for(const [ext,target] of [['potx','pptx'],['ppsx','pptx'],['pptx','potx'],['pptx','ppsx'],['pptm','potm'],['potm','ppsm']]) {
    const name=ext==='pptx'?plain:'comparison-38-identity.'+ext;
    const source=load(name);
    const active=open(name,source);
    try {
      const destination='scope-'+ext+'-to-'+target+'.'+target;
      const copy=writeCase(destination,active.saveAs(destination));
      assert.deepEqual(changed(source,copy),['[Content_Types].xml']);
      const derivative=open(destination,copy);
      try {
        assert.equal(derivative.ast().source.format,target);
        assert.deepEqual(derivative.ast().presentation.masters,active.ast().presentation.masters);
        assert.deepEqual(derivative.ast().presentation.themes,active.ast().presentation.themes);
      } finally { derivative.close() }
      assert.equal(active.ast().source.format,ext);
      assert.deepEqual(Buffer.from(active.serialize()),source);
      assert.throws(()=>active.saveAs('wrong.ppt'),/Cannot save/u);
      assert.throws(()=>active.saveAs(ext.endsWith('m')?'wrong.pptx':'wrong.pptm'),/宏/u);
      if(ext!=='potx') continue;
      nativeEdit(active,'Embedded artwork and links','Edited unsaved template');
      const state=active.state();
      const fresh=open(destination,active.saveAs(destination));
      try {
        assert.equal(fresh.ast().source.format,'pptx');
        assert.equal(shape(fresh).text,'Edited unsaved template');
      } finally { fresh.close() }
      assert.deepEqual(active.state(),state);
      assert.equal(active.undo(),true);
      assert.deepEqual(Buffer.from(active.serialize()),source);
    } finally {active.close()}
  }
  const protectedFile=open(signed);
  try {assert.throws(()=>protectedFile.saveAs('unsigned.potx'),/受保护/u)} finally {protectedFile.close()}
});

import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateSync } from 'node:zlib';
import { createCanvas, DOMMatrix, Image, ImageData, Path2D, loadImage } from '@napi-rs/canvas';

const [mode, fixtureDir, argument, stencilPath] = process.argv.slice(2);
assert.ok(['generate', 'verify'].includes(mode) && fixtureDir && argument);
const fixtures = resolve(fixtureDir);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = (pkg, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', path)).href);
const runtime = path => load('growth.document.pdf', `engine/pdfRuntime/${path}`);
const { parsePdfDocumentModel } = await runtime('document/pdfDocumentModel.js');
const { writePdfWithFullCrossReference } = await runtime('document/pdfIncrementalUpdate.js');
const { decodePdfEmbeddedStreamData } = await runtime('filters/pdfEmbeddedStreamData.js');
const { create: createFormat } = await load('growth.document.pdf', 'format.js');
const { renderPdfPageToCanvas } = await load('document', 'canvas/pdfCanvasDevice.js');
const { replacePdfImageUrls } = await load('document', 'canvas/images.js');
const name = value => ({ kind: 'name', value });
const dict = entries => ({ kind: 'dict', entries });
const hex = data => ({ kind: 'hex-bytes', data });
const hash = (data, algorithm = 'sha256') => createHash(algorithm).update(data).digest('hex');
const date = 'D:20261203090000Z';
const isoDate = '2026-12-03T09:00:00Z';
const names = list => list.map(name);
const fill = (rgb, rect) => `${rgb.join(' ')} rg ${rect.join(' ')} re f\n`;
const defaultBackground = fill([.9, .9, .9], [0, 0, 360, 168]);
const colorants = ['Cyan', 'Magenta', 'Yellow', 'Black'];
const modernFile = 'pdf20-output-color-and-trap-inspection.pdf';
const legacyFile = 'pdf12-legacy-halftone-and-quartz-antialias.pdf';
const vtFile = 'pdf16-variable-dispatch-print-run.pdf';
const stencilFile = 'pdf20-jpx-stencil-coverage.pdf';
const profileUrl = 'https://example.invalid/profiles/press-process.icc';

function makeDocument(version, title) {
  const objects = [];
  const append = value => {
    const ref = { kind: 'ref', objectNumber: objects.length + 1, generationNumber: 0 };
    objects.push({ ref, value });
    return ref;
  };
  const set = (ref, value) => { objects[ref.objectNumber - 1].value = value; };
  const stream = (body, entries = {}) => append({ kind: 'stream', dict: dict(entries), data: Buffer.from(body) });
  const root = append(null);
  const pages = append(null);
  const kids = [];
  const reservePage = () => {
    const page = append(null);
    kids.push(page);
    return page;
  };
  const page = (ref, body, resources = {}, extra = {}) => set(ref, dict({
    Type: name('Page'), Parent: pages, MediaBox: [0, 0, 360, 168], Resources: dict(resources), Contents: stream(body), ...extra,
  }));
  const form = (content, bbox, extra = {}) => stream(content,
    { Type: name('XObject'), Subtype: name('Form'), FormType: 1, BBox: bbox, Resources: dict({}), ...extra });
  const file = (filename, data, relation, mime, fileSystem) => append(dict({
    Type: name('Filespec'), F: filename, UF: filename, AFRelationship: name(relation),
    ...(fileSystem ? { FS: name(fileSystem) } : {}),
    EF: dict({ F: stream(data, { Type: name('EmbeddedFile'), Subtype: name(mime),
      Params: dict({ Size: data.length, ModDate: date, CheckSum: hex(Buffer.from(hash(data, 'md5'), 'hex')) }) }) }),
  }));
  const finish = (catalog = {}, info = {}) => {
    set(root, dict({ Type: name('Catalog'), Pages: pages, ...catalog }));
    set(pages, dict({ Type: name('Pages'), Count: kids.length, Kids: kids }));
    const identifier = hex(Buffer.from(hash(title).slice(0, 32), 'hex'));
    return writePdfWithFullCrossReference(objects, { Root: root, ID: [identifier, identifier],
      Info: append(dict({ Title: title, CreationDate: date, ModDate: date, ...info })) }, version);
  };
  return { append, set, stream, reservePage, page, form, file, finish };
}

function readColorantNames(profile) {
  assert.equal(profile.toString('ascii', 16, 20), 'CMYK');
  const count = profile.readUInt32BE(128);
  for (let index = 0; index < count; index++) {
    const tag = 132 + index * 12;
    if (profile.toString('ascii', tag, tag + 4) !== 'clrt') continue;
    const offset = profile.readUInt32BE(tag + 4);
    const size = profile.readUInt32BE(tag + 8);
    assert.equal(profile.toString('ascii', offset, offset + 4), 'clrt');
    const colors = profile.readUInt32BE(offset + 8);
    assert.equal(size, 12 + colors * 38);
    assert.ok(offset + size <= profile.length);
    return Array.from({ length: colors }, (_, color) => {
      const start = offset + 12 + color * 38;
      const text = profile.toString('ascii', start, start + 32);
      return text.slice(0, text.indexOf('\0'));
    });
  }
  assert.fail('CMYK output profile requires an ICC colorantTableTag');
}

function legacy() {
  const a = makeDocument('1.2', 'Halftone phase and Quartz compatibility');
  const ht = a.append(dict({ Type: name('Halftone'), HalftoneType: 1, Frequency: 40, Angle: 45, SpotFunction: name('Round') }));
  const state = (HTP, antialias) => a.append(dict({ Type: name('ExtGState'), HT: ht, HTP, 'AAPL:AA': antialias }));
  const left = 'q /Left gs .55 g 22 21 144 51 re f .08 .34 .45 rg 22.2 83.7 m 166.3 115.6 l 29.8 151.1 l h f Q\n';
  const right = 'q 1 0 0 1 170 0 cm ' + left.replace('/Left', '/Right').replace(/^q /u, '').trim() + '\n';
  a.page(a.reservePage(), defaultBackground + left + right, { ExtGState: dict({ Left: state([0, 0], false), Right: state([2, 3], true) }) });
  return a.finish();
}

function variable(profile) {
  const a = makeDocument('1.6', 'Variable dispatch print run');
  const dPartRoot = a.append(null);
  const job = a.append(null);
  const leaves = [a.append(null), a.append(null)];
  const pageRefs = leaves.map(() => a.reservePage());
  const metadata = a.stream(`<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about=""
 xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/"
 xmlns:pdfxid="http://www.npes.org/pdfx/ns/id/" xmlns:pdfvtid="http://www.npes.org/pdfvt/ns/id/"
 xmp:CreateDate="${isoDate}" xmp:ModifyDate="${isoDate}" pdf:Producer="mokrew test fixture" pdfxid:GTS_PDFXVersion="PDF/X-4"
 pdfvtid:GTS_PDFVTVersion="PDF/VT-1" pdfvtid:GTS_PDFVTModDate="${isoDate}"><dc:title><rdf:Alt><rdf:li xml:lang="x-default">Variable dispatch print run</rdf:li></rdf:Alt></dc:title></rdf:Description></rdf:RDF></x:xmpmeta>
<?xpacket end="w"?>`, { Type: name('Metadata'), Subtype: name('XML') });
  const output = a.stream(deflateSync(profile), { N: 4, Filter: name('FlateDecode') });
  const intent = a.append(dict({ Type: name('OutputIntent'), S: name('GTS_PDFX'), OutputConditionIdentifier: 'mokrew synthetic process proof',
    Info: 'Four-channel synthetic production fixture', DestOutputProfile: output }));
  const hints = (id, encapsulated) => ({ GTS_XID: `urn:uuid:${id}`, GTS_Scope: name('Global'), GTS_Env: 'mokrew dispatch press plates', GTS_Encapsulated: encapsulated });
  const form = a.form('.6 .13 0 .1 k 0 0 68 37 re f 0 0 0 .12 k 0 14 68 9 re f\n', [0, 0, 68, 37],
    hints('a52ae273-05bf-4d4a-9804-bc92525f2850', false));
  const imageBytes = Buffer.from([0, 120, 180, 16, 125, 50, 0, 33, 60, 0, 119, 7, 40, 74, 0, 0]);
  const image = a.stream(imageBytes, { Type: name('XObject'), Subtype: name('Image'), Width: 2, Height: 2,
    ColorSpace: name('DeviceCMYK'), BitsPerComponent: 8, ...hints('febcac54-2d54-4c51-aad0-d5d1f7dcd9e1', false) });
  a.set(dPartRoot, dict({ Type: name('DPartRoot'), DPartRootNode: job, RecordLevel: 1, NodeNameList: names(['Job', 'Dispatch']) }));
  a.set(job, dict({ Type: name('DPart'), Parent: dPartRoot, DParts: [leaves] }));
  leaves.forEach((leaf, i) => {
    const page = pageRefs[i];
    a.set(leaf, dict({ Type: name('DPart'), Parent: job, Start: page,
      DPM: dict({ GTS_Managed: dict({ Mokrew_Run: 'Dispatch-12', Mokrew_Lane: i + 1 }),
        GTS_Suspect: dict({ Mokrew_Route: i ? 'Awaiting reassignment' : 'Confirm delivery desk' }) }) }));
    a.page(page, '0 0 0 .06 k 0 0 360 168 re f\n' +
      `q 1 0 0 1 34 ${i ? 62 : 92} cm /SharedBrand Do Q q 110 0 0 85 160 42 cm /SharedInk Do Q`,
    { XObject: dict({ SharedBrand: form, SharedInk: image }) }, { DPart: leaf, TrimBox: [8, 8, 352, 160] });
  });
  return a.finish({ DPartRoot: dPartRoot, Metadata: metadata, OutputIntents: [intent] },
    { Producer: 'mokrew test fixture', GTS_PDFXVersion: 'PDF/X-4', Trapped: name('False') });
}

function modern(profile) {
  assert.deepEqual(readColorantNames(profile), colorants);
  const a = makeDocument('2.0', 'Referenced press profile and trap inspection');
  const pressPage = a.reservePage();
  const textPage = a.reservePage();
  const colorProfile = a.stream(deflateSync(profile), { N: 4, Filter: name('FlateDecode') });
  const profileData = a.file(profileUrl, profile, 'Data', 'application/vnd.iccprofile', 'URL');
  const trapProof = a.file('trap-approval.txt', Buffer.from('Edge inspection: neutral gutter.\n'), 'Supplement', 'text/plain');
  const trapSpec = a.file('trap-form.txt', Buffer.from('Orange shape over blue backing.\n'), 'Source', 'text/plain');
  const intent = a.append(dict({ Type: name('OutputIntent'), S: name('GTS_PDFX'), OutputConditionIdentifier: 'mokrew synthetic process proof',
    DestOutputProfileRef: dict({ URLs: [profileData], ProfileCS: 'CMYK', ICCVersion: hex(profile.subarray(8, 12)),
      CheckSum: hex(Buffer.from(hash(profile, 'md5'), 'hex')), ColorantTable: names(colorants) }),
    MixingHints: dict({ PrintingOrder: names(colorants), Solidities: dict({ Cyan: .92, Magenta: .85, Yellow: .75, Black: 1 }) }) }));
  const polygonArt = a.form('1 .95 .77 rg .62 .20 .10 RG 4 w 6 8 m 13 4 17 7 23 4 c 34 5 36 7 43 5 c 60 5 66 10 77 7 c 81 12 84 13 85 16 c 81 24 79 24 77 31 c 74 34 76 41 69 46 c 65 46 66 52 59 54 c 55 58 60 63 52 66 c 49 71 43 72 39 67 c 35 68 37 62 29 59 c 25 56 25 52 21 49 c 14 47 16 43 11 39 c 10 31 7 32 8 25 c 6 20 2 17 6 8 c h B\n', [0, 0, 91, 77]);
  const polygon = a.append(dict({ Type: name('Annot'), Subtype: name('Polygon'), P: pressPage, Rect: [20, 11, 111, 88],
    Vertices: [26, 19, 101, 18, 64, 82], BE: dict({ S: name('C'), I: 1.4 }), F: 4,
    AP: dict({ N: polygonArt }), Contents: 'Scalloped trim boundary' }));
  const trapArt = a.form('.8 .5 .25 rg 5 5 72 32 re f\n.4 .8 .5 RG 4 w 5 39 m 77 39 l S\n',
    [0, 0, 82, 42], { PCM: name('DeviceRGB'), AF: [trapSpec] });
  const trap = a.append(dict({ Type: name('Annot'), Subtype: name('TrapNet'), P: pressPage, Rect: [247, 29, 329, 71],
    F: 4 | 64, AS: name('Approved'), AP: dict({ N: dict({ Approved: trapArt }) }), LastModified: date,
    CA: .32, ca: .61, BM: name('Multiply'), AF: [trapProof], Lang: 'en-GB', Contents: 'Approved gutter trap' }));
  a.page(pressPage, defaultBackground + 'q .7 .15 0 .18 k 20 105 127 38 re f Q\n' + fill([.5, .64, .8], [230, 12, 116, 78]),
    { ColorSpace: dict({ DefaultCMYK: [name('ICCBased'), colorProfile] }) }, { LastModified: date, Annots: [polygon, trap] });

  const glyph = a.stream('46 0 0 0 46 46 d1 0 0 46 46 re f');
  const font = a.append(dict({ Type: name('Font'), Subtype: name('Type3'), FontBBox: [0, 0, 46, 46], FontMatrix: [.01, 0, 0, .01, 0, 0],
    Resources: dict({}), CharProcs: dict({ A: glyph }), Encoding: dict({ Type: name('Encoding'), Differences: [65, name('A')] }),
    FirstChar: 65, LastChar: 65, Widths: [46] }));
  const knockout = TK => a.append(dict({ Type: name('ExtGState'), TK, ca: .5 }));
  const text = (state, x) => `q /${state} gs 0 0 0 rg BT /Block 100 Tf -21 Tc ${x} 59 Td (AA) Tj ET Q\n`;
  const root = a.append(null);
  const part = a.append(null);
  a.page(textPage, fill([1, 1, 1], [0, 0, 360, 168]) + text('Knockout', 55) + text('Accumulate', 216),
    { Font: dict({ Block: font }), ExtGState: dict({ Knockout: knockout(true), Accumulate: knockout(false) }) }, { DPart: part });
  a.set(root, dict({ Type: name('DPartRoot'), DPartRootNode: part }));
  a.set(part, dict({ Type: name('DPart'), Parent: root, Start: textPage,
    DPM: dict({ CIP4_Root: dict({ Type: name('CIP4_Root'), CIP4_Intent: dict({ Type: name('CIP4_Intent'), CIP4_ProductType: name('Insert') }) }) }) }));
  return a.finish({ Lang: 'en-US', OutputIntents: [intent], DPartRoot: root,
    Extensions: dict({ GTSm: [dict({ Type: name('DeveloperExtensions'), BaseVersion: name('1.7'), ExtensionLevel: 1,
      URL: 'https://www.iso.org/standard/74407.html', ExtensionRevision: 'ISO 21812-1:2019' })] }) });
}

function stencilOnly(bytes) {
  const a = makeDocument('2.0', 'JPEG 2000 one-bit stencil control');
  const stencil = decode => a.stream(bytes, { Type: name('XObject'), Subtype: name('Image'), ImageMask: true,
    Width: 16, Height: 16, BitsPerComponent: 1, Filter: name('JPXDecode'), SMaskInData: 0, Decode: decode });
  const row = 'q 100 0 0 90 30 35 cm .75 .25 .125 rg /Stencil Do Q\n' +
    'q 100 0 0 90 145 35 cm .125 .50 .75 rg /Inverse Do Q\n' +
    'q 100 0 0 90 260 35 cm .125 .50 .75 rg /Raw Do Q\n';
  const raw = a.stream(Buffer.from(Array.from({ length: 16 }, () => [0, 255]).flat()),
    { Type: name('XObject'), Subtype: name('Image'), ImageMask: true, Width: 16, Height: 16, BitsPerComponent: 1, Decode: [0, 1] });
  a.page(a.reservePage(), defaultBackground + row, { XObject: dict({ Stencil: stencil([0, 1]), Inverse: stencil([1, 0]), Raw: raw }) });
  return a.finish();
}

if (mode === 'generate') {
  assert.ok(stencilPath, 'provide the independently encoded JPEG 2000 stencil');
  const profile = readFileSync(resolve(argument));
  mkdirSync(fixtures, { recursive: true });
  for (const [filename, bytes] of [[legacyFile, legacy()], [vtFile, variable(profile)], [modernFile, modern(profile)],
    [stencilFile, stencilOnly(readFileSync(stencilPath))]]) writeFileSync(join(fixtures, filename), bytes);
}

function entries(model, value) {
  const object = model.resolve(value);
  return object?.entries ?? object?.dict?.entries;
}

function inspectLegacy(model) {
  const [page] = model.getPages();
  const states = entries(model, page.resources.entries.ExtGState);
  for (const [id, expectedPhase, expectedAA] of [['Left', [0, 0], false], ['Right', [2, 3], true]]) {
    const state = entries(model, states[id]);
    assert.deepEqual(state.HTP, expectedPhase);
    assert.equal(state['AAPL:AA'], expectedAA);
    assert.equal(entries(model, state.HT).Frequency, 40);
  }
}

function inspectVariable(model) {
  const metadata = model.resolve(model.catalog.entries.Metadata).data.toString('utf8');
  assert.match(metadata, /pdfvtid:GTS_PDFVTVersion="PDF\/VT-1"/u);
  assert.equal(metadata.match(/xmp:ModifyDate="([^"]+)/u)?.[1], metadata.match(/pdfvtid:GTS_PDFVTModDate="([^"]+)/u)?.[1]);
  const root = entries(model, model.catalog.entries.DPartRoot);
  const part = entries(model, root.DPartRootNode);
  assert.equal(root.RecordLevel, 1);
  const expectedScopes = [];
  for (const [i, page] of model.getPages().entries()) {
    assert.deepEqual(page.dict.entries.DPart, part.DParts[0][i]);
    const { DPM, Start } = entries(model, page.dict.entries.DPart);
    assert.equal(model.resolve(Start), page.dict);
    const data = entries(model, DPM);
    assert.deepEqual(entries(model, data.GTS_Managed), { Mokrew_Run: 'Dispatch-12', Mokrew_Lane: i + 1 });
    assert.deepEqual(entries(model, data.GTS_Suspect), { Mokrew_Route: i ? 'Awaiting reassignment' : 'Confirm delivery desk' });
    const resources = entries(model, page.resources.entries.XObject);
    expectedScopes.push(resources);
    for (const [id, subtype, expectedId] of [['SharedBrand', 'Form', 'a52ae273-05bf-4d4a-9804-bc92525f2850'],
      ['SharedInk', 'Image', 'febcac54-2d54-4c51-aad0-d5d1f7dcd9e1']]) {
      const object = entries(model, resources[id]);
      assert.equal(object.Subtype.value, subtype);
      assert.equal(object.GTS_XID, 'urn:uuid:' + expectedId);
      assert.equal(object.GTS_Scope.value, 'Global');
      assert.equal(object.GTS_Env, 'mokrew dispatch press plates');
      assert.equal(object.GTS_Encapsulated, false);
    }
  }
  assert.deepEqual(expectedScopes[0], expectedScopes[1]);
}

function inspectModern(model) {
  const [press, text] = model.getPages();
  const catalog = model.catalog.entries;
  const declaration = entries(model, model.resolve(entries(model, catalog.Extensions).GTSm)[0]);
  assert.equal(declaration.ExtensionRevision, 'ISO 21812-1:2019');
  assert.equal(declaration.BaseVersion.value, '1.7');
  assert.equal(declaration.ExtensionLevel, 1);
  const output = entries(model, model.resolve(catalog.OutputIntents)[0]);
  const mixingHints = entries(model, output.MixingHints);
  assert.deepEqual(mixingHints.PrintingOrder, names(colorants));
  assert.deepEqual(entries(model, mixingHints.Solidities), { Cyan: .92, Magenta: .85, Yellow: .75, Black: 1 });
  assert.equal(mixingHints.DotGain, undefined);
  const reference = entries(model, output.DestOutputProfileRef);
  const attachment = entries(model, model.resolve(reference.URLs)[0]);
  assert.deepEqual([attachment.FS, attachment.F], [name('URL'), profileUrl]);
  const embedded = model.resolve(entries(model, attachment.EF).F);
  assert.deepEqual(reference.ColorantTable.map(color => color.value), readColorantNames(embedded.data));
  assert.equal(Buffer.from(reference.CheckSum, 'latin1').toString('hex'), hash(embedded.data, 'md5'));
  const colors = entries(model, press.resources.entries.ColorSpace);
  const [kind, icc] = colors.DefaultCMYK;
  assert.equal(kind.value, 'ICCBased');
  assert.equal(entries(model, icc).N, 4);
  assert.deepEqual(decodePdfEmbeddedStreamData(model.objects, model.resolve(icc)), embedded.data);
  const [polygon, trap] = press.dict.entries.Annots.map(ref => entries(model, ref));
  assert.equal(polygon.Subtype.value, 'Polygon');
  assert.deepEqual(entries(model, polygon.BE), { S: name('C'), I: 1.4 });
  assert.equal(trap.Subtype.value, 'TrapNet');
  assert.equal(trap.F, 4 | 64);
  assert.equal(trap.LastModified, press.dict.entries.LastModified);
  assert.equal(trap.BM.value, 'Multiply');
  assert.deepEqual([trap.CA, trap.ca, trap.Lang], [.32, .61, 'en-GB']);
  assert.equal(entries(model, trap.AF[0]).F, 'trap-approval.txt');
  const appearance = entries(model, entries(model, entries(model, trap.AP).N)[trap.AS.value]);
  assert.equal(appearance.PCM.value, 'DeviceRGB');
  assert.equal(entries(model, appearance.AF[0]).F, 'trap-form.txt');
  const states = entries(model, text.resources.entries.ExtGState);
  assert.equal(entries(model, states.Knockout).TK, true);
  assert.equal(entries(model, states.Accumulate).TK, false);
}

function inspectStencil(model) {
  const [page] = model.getPages();
  const xobjects = entries(model, page.resources.entries.XObject);
  for (const [id, decode] of [['Stencil', [0, 1]], ['Inverse', [1, 0]]]) {
    const stencil = entries(model, xobjects[id]);
    assert.equal(stencil.ImageMask, true);
    assert.equal(stencil.SMaskInData, 0);
    assert.equal(stencil.Filter.value, 'JPXDecode');
    assert.equal(stencil.BitsPerComponent, 1);
    assert.deepEqual(stencil.Decode, decode);
    assert.equal(stencil.ColorSpace, undefined);
  }
}

const probesForStencil = [[50, 80, [191, 64, 32]], [100, 80, [230, 230, 230]],
  [165, 80, [230, 230, 230]], [215, 80, [32, 128, 191]], [280, 80, [32, 128, 191]], [330, 80, [230, 230, 230]]];
const witness = {
  [legacyFile]: { version: '1.2', inspect: inspectLegacy, keys: ['GraphicsStateParameter.HTP', 'GraphicsStateParameter.AAPL:AA'] },
  [vtFile]: { version: '1.6', inspect: inspectVariable, keys: ['DPM.GTS_Managed', 'DPM.GTS_Suspect',
    ...['XObjectFormType1', 'XObjectImage'].flatMap(schema => ['GTS_Encapsulated', 'GTS_Env', 'GTS_Scope', 'GTS_XID'].map(key => schema + '.' + key))] },
  [modernFile]: { version: '2.0', inspect: inspectModern, keys: ['GTSm_DevExtensions.ExtensionRevision', 'ColorSpaceMap.DefaultCMYK',
    'DestOutputProfileRef.ColorantTable', 'OutputIntents.MixingHints', 'GraphicsStateParameter.TK', 'AnnotTrapNetwork.AF',
    'AnnotTrapNetwork.BM', 'AnnotTrapNetwork.CA', 'AnnotTrapNetwork.ca', 'AnnotTrapNetwork.Lang', 'XObjectFormTrapNet.AF', 'AnnotPolygon.BE'] },
  [stencilFile]: { version: '2.0', inspect: inspectStencil, keys: ['XObjectImageMask.SMaskInData'] },
};

async function verify() {
  const output = resolve(argument);
  mkdirSync(output, { recursive: true });
  Object.assign(globalThis, { DOMMatrix, ImageData, Path2D });
  const format = createFormat({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, { spawn });
  const browserRuntime = { window: { Image, DOMException, DOMMatrix }, document: { createElement: () => createCanvas(1, 1) } };
  const qpdf = process.env.MOKREW_QPDF ?? join(tree, 'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
  const poppler = process.env.MOKREW_PDFTOPPM ?? 'pdftoppm';
  const open = (id, bytes) => format.open({ id, name: id + '.pdf', bytes, history: [], cursor: 0, cleanCursor: 0 });
  function probe(canvas, x, y) {
    const [r, g, b, a] = canvas.getContext('2d').getImageData(x, canvas.height - y - 1, 1, 1).data;
    assert.equal(a, 255);
    return [r, g, b];
  }
  function expect(canvas, probes, tolerance = 2) {
    return probes.map(([x, y, expected]) => {
      const rgb = probe(canvas, x, y);
      assert.ok(rgb.every((value, channel) => Math.abs(value - expected[channel]) <= tolerance), JSON.stringify({ x, y, expected, rgb }));
      return { x, y, rgb };
    });
  }
  const independent = (path, page) => execFileSync(poppler, ['-r', '72', '-f', String(page), '-l', String(page), '-singlefile', '-png', path],
    { stdio: ['ignore', 'pipe', 'pipe'] });
  async function draw(id, page, print) {
    const snapshot = await format.project(id, { page, print });
    const [projected] = snapshot.pages;
    const resolved = await replacePdfImageUrls(projected, async imageId => {
      const image = await format.asset(id, imageId);
      return `data:${image.mimeType};base64,${Buffer.from(image.bytes).toString('base64')}`;
    });
    const canvas = createCanvas(1, 1);
    await renderPdfPageToCanvas({ canvas, page: resolved, renderResources: snapshot.renderResources, browserRuntime, scale: 1 });
    assert.deepEqual([canvas.width, canvas.height], [360, 168]);
    return { canvas, snapshot, projected, png: canvas.toBuffer('image/png') };
  }
  const records = [];
  const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
  const write = () => writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({ summary:{ treeLock }, results:records }, null, 2) + '\n');
  for (const [filename, { version, inspect, keys }] of Object.entries(witness)) {
    const source = join(fixtures, filename);
    const bytes = readFileSync(source);
    const original = parsePdfDocumentModel(bytes);
    const id = filename.slice(0, -4);
    const savedId = id + '-native-reopened';
    assert.equal(original.header.version, version);
    inspect(original);
    await open(id, bytes);
    const update = { kind: 'pdf.setMetadata', values: { MokrewReview: 'Inspection copy' } };
    format.apply(id, update);
    assert.equal(format.undo(id), true);
    assert.equal(format.redo(id), true);
    const saved = Buffer.from(await format.serialize(id, false));
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    const reopened = join(output, savedId + '.pdf');
    writeFileSync(reopened, saved);
    const savedModel = parsePdfDocumentModel(readFileSync(reopened));
    assert.equal(savedModel.header.version, version);
    assert.equal(savedModel.getPages().length, original.getPages().length);
    assert.equal(entries(savedModel, savedModel.trailer.entries.Info).MokrewReview, 'Inspection copy');
    inspect(savedModel);
    const { objectNumber, generationNumber } = original.trailer.entries.Info;
    for (const [key, object] of original.objects) {
      if (key !== objectNumber + ' ' + generationNumber) assert.deepEqual(savedModel.objects.get(key).value, object.value, key);
    }
    const syntax = [source, reopened].map(path => execFileSync(qpdf, ['--check', path], { encoding: 'utf8' }));
    await open(id, bytes);
    await open(savedId, saved);
    const record = { source, reopened, version, pages:original.getPages().length, keys, sourceSha256: hash(bytes),
      reopenedSha256: hash(saved), syntax, renders: [] };
    records.push(record);
    write();
    for (let page = 1; page <= original.getPages().length; page++) {
      const print = filename === modernFile && page === 1;
      const before = await draw(id, page, print);
      const after = await draw(savedId, page, print);
      assert.deepEqual(after.png, before.png);
      assert.deepEqual(after.projected.renderOps, before.projected.renderOps);
      const external = independent(source, page);
      assert.deepEqual(independent(reopened, page), external);
      const label = `${id}-${page}`;
      writeFileSync(join(output, label + '-echo.png'), before.png);
      writeFileSync(join(output, label + '-poppler.png'), external);
      const rendered = { page, usage: print ? 'Print' : 'View', nativePng: hash(before.png), popplerPng: hash(external) };
      record.renders.push(rendered);
      if (filename === legacyFile) rendered.artwork = expect(before.canvas, [[38, 41, [140, 140, 140]], [208, 41, [140, 140, 140]]]);
      else if (filename === vtFile) {
        assert.ok(before.projected.renderOps.some(op => op.type === 'drawImage'));
        const { nodes, pageLinks, issues } = before.snapshot.documentParts;
        assert.deepEqual(issues, []);
        assert.equal(pageLinks.find(link => link.pageNumber === page)?.verified, true);
        const part = nodes.find(node => node.pageStart === page);
        assert.equal(part.metadata.GTS_Managed.Mokrew_Lane, page);
        assert.equal(part.metadata.GTS_Suspect.Mokrew_Route, page === 1 ? 'Confirm delivery desk' : 'Awaiting reassignment');
        rendered.documentPart = part.metadata;
        rendered.recurringObject = probe(before.canvas, 42, page === 2 ? 70 : 100);
        assert.notDeepEqual(rendered.recurringObject, probe(before.canvas, 6, 6));
      } else if (filename === modernFile && page === 1) {
        assert.ok(before.projected.renderOps.some(op => op.type === 'setGraphicsBlendMode' && op.mode === 'Multiply'));
        assert.ok(before.projected.renderOps.some(op => op.type === 'setFillColor'));
        // CA and ca apply when generating an appearance. The existing stream defines its own stroke and fill opacity.
        rendered.trapAndPolygon = expect(before.canvas, [[234, 25, [128, 163, 204]], [280, 48, [102, 82, 51]],
          [280, 68, [51, 131, 102]], [61, 38, [255, 242, 196]]]);
        const info = before.projected.annotations.find(item => item.subtype === 'Polygon');
        assert.deepEqual(info?.borderEffect, { style: 'C', intensity: 1.4 });
      } else if (filename === modernFile) {
        assert.deepEqual(before.projected.renderOps.filter(op => op.type === 'setTextKnockout').map(op => op.enabled), [true, false]);
        const independentImage = await loadImage(external);
        const bitmap = createCanvas(independentImage.width, independentImage.height);
        bitmap.getContext('2d').drawImage(independentImage, 0, 0);
        // Probe each renderer inside the overlap independently. Type 3 character spacing
        // places the first glyph at a different x in the two previews.
        rendered.knockoutOverlap = [
          { scope: 'knockout', echo: probe(before.canvas, 65, 75), poppler: probe(bitmap, 90, 75) },
          { scope: 'accumulate', echo: probe(before.canvas, 226, 75), poppler: probe(bitmap, 251, 75) },
        ];
      } else {
        rendered.nativeStencil = probesForStencil.map(([x, y, expected]) => ({ x, y, expected, rgb: probe(before.canvas, x, y) }));
        rendered.stencilSamplesMatch = rendered.nativeStencil.every(({ expected, rgb }) => rgb.every((value, i) => Math.abs(value - expected[i]) <= 2));
      }
      write();
    }
    record.status = filename === stencilFile && !record.renders[0].stencilSamplesMatch ? 'pixel-mismatch' : 'verified';
    write();
  }
  console.log(`Native roundtrip and independent rendering recorded for ${records.length} print witnesses. Stencil pixel match: ${records.at(-1).renders[0].stencilSamplesMatch}.`);
}

if (mode === 'verify') await verify();

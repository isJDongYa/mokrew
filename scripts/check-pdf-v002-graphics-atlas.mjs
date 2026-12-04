import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateSync } from 'node:zlib';
import { createCanvas, DOMMatrix, Image, ImageData, Path2D, loadImage } from '@napi-rs/canvas';

const [action, fixtureDirectory, proofDirectory] = process.argv.slice(2);
assert.ok(['generate', 'verify'].includes(action) && fixtureDirectory);
const fixtures = resolve(fixtureDirectory);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = (pkg, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', path)).href);
const { create: createFormat } = await load('growth.document.pdf', 'format.js');
const runtime = path => load('growth.document.pdf', `engine/pdfRuntime/${path}`);
const { writePdfWithFullCrossReference } = await runtime('document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await runtime('document/pdfDocumentModel.js');
const { decodePdfEmbeddedStreamData } = await runtime('filters/pdfEmbeddedStreamData.js');
const { renderPdfPageToCanvas } = await load('document', 'canvas/pdfCanvasDevice.js');
const { replacePdfImageUrls } = await load('document', 'canvas/images.js');
const name = value => ({ kind: 'name', value });
const dict = entries => ({ kind: 'dict', entries });
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const date = 'D:20261203000000Z';
const paper = [240, 240, 240];
const orange = [191, 64, 32];
const blue = [32, 128, 191];
const helveticaWidths = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
  1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
  667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
  333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
  556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
];
const pageBackground = '.941176 .941176 .941176 rg 0 0 360 205 re f\n';
const title = text => `.08 .16 .22 rg BT /F1 17 Tf 18 178 Td (${text}) Tj ET\n`;
const label = (text, x, y = 33) => `.14 .21 .25 rg BT /F1 9 Tf ${x} ${y} Td (${text}) Tj ET\n`;
const fill = (color, x, y, width, height) => `${color.map(value => value / 255).join(' ')} rg ${x} ${y} ${width} ${height} re f\n`;
const axialSamples = Buffer.from([23, 85, 149, 230, 140, 37]);
const tile = Buffer.from('.12 .35 .52 rg 0 0 4 8 re f\n');
const screens = {
  6: { dimensions: { Width: 4, Height: 4 }, samples: Buffer.from([7, 135, 39, 167, 199, 71, 231, 103, 55, 183, 23, 151, 247, 119, 215, 87]) },
  10: { dimensions: { Xsquare: 3, Ysquare: 2 }, samples: Buffer.from([7, 135, 39, 167, 199, 71, 231, 103, 55, 183, 23, 151, 247]) },
  16: { dimensions: { Width: 4, Height: 4, Width2: 2, Height2: 2 },
    samples: Buffer.from(Array.from({ length: 20 }, (_, index) => Math.round((1 + (index * 7) % 20) * 65534 / 21))
      .flatMap(value => [value >>> 8, value & 255])) },
};

function document(version, title) {
  const objects = [];
  const add = value => {
    const ref = { kind: 'ref', objectNumber: objects.length + 1, generationNumber: 0 };
    objects.push({ ref, value });
    return ref;
  };
  const set = (ref, value) => { objects[ref.objectNumber - 1].value = value; };
  const stream = (data, fields = {}) => add({ kind: 'stream', dict: dict(fields), data: Buffer.from(data) });
  const root = add(null);
  const pages = add(null);
  const kids = [];
  const baseFont = { Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica') };
  if (version === '2.0') {
    Object.assign(baseFont, { Encoding: name('WinAnsiEncoding'), FirstChar: 32, LastChar: 126,
      Widths: helveticaWidths, FontDescriptor: add(dict({ Type: name('FontDescriptor'),
        FontName: name('Helvetica'), Flags: 32, FontBBox: [-166, -225, 1000, 931],
        ItalicAngle: 0, Ascent: 718, Descent: -207, CapHeight: 718, StemV: 88 })) });
  }
  const font = add(dict(baseFont));
  const page = () => {
    const ref = add(null);
    kids.push(ref);
    return ref;
  };
  const body = (ref, content, resources = {}, fields = {}) => set(ref, dict({
    Type: name('Page'), Parent: pages, MediaBox: [0, 0, 360, 205],
    Resources: dict({ Font: dict({ F1: font }), ...resources }), Contents: stream(content), ...fields,
  }));
  function attachment(file, bytes, fields = {}) {
    const payload = stream(bytes, { Type: name('EmbeddedFile'), Params: dict({ Size: bytes.length, ModDate: date }) });
    return add(dict({ Type: name('Filespec'), F: file, UF: file, EF: dict({ F: payload, UF: payload }), ...fields }));
  }
  function external(file, bytes, fields) {
    return stream('', { ...fields, F: attachment(file, deflateSync(bytes)), FFilter: [name('FlateDecode')],
      FDecodeParms: [dict({ Predictor: 1 })] });
  }
  function form(content, box, fields = {}) {
    return stream(content, { Type: name('XObject'), Subtype: name('Form'), FormType: 1,
      BBox: box, Resources: dict({}), ...fields });
  }
  function finish(catalog = {}) {
    set(root, dict({ Type: name('Catalog'), Pages: pages, Lang: 'en-GB', ...catalog }));
    set(pages, dict({ Type: name('Pages'), Count: kids.length, Kids: kids }));
    const id = { kind: 'hex-bytes', data: Buffer.from(sha(title).slice(0, 32), 'hex') };
    return writePdfWithFullCrossReference(objects, { Root: root, Info: add(dict({ Title: title, ModDate: date })), ID: [id, id] }, version);
  }
  return { add, set, stream, external, attachment, page, body, form, finish };
}

function gradientPage(a, direct) {
  const sampledKeys = { FunctionType: 0, Domain: [0, 1], Range: [0, 1, 0, 1, 0, 1], Size: [2], BitsPerSample: 8 };
  const sampled = direct ? a.stream(axialSamples, sampledKeys) : a.external('swatch-samples.bin', axialSamples, sampledKeys);
  const radialFunction = a.add(dict({ FunctionType: 2, Domain: [.2, .9], C0: [1, .9, .49], C1: [.59, .11, .24], N: 1 }));
  const xy = a.stream('{ exch .1 add exch .25 add .3 }', { FunctionType: 4, Domain: [0, 1, 0, 1], Range: [0, 1, 0, 1, 0, 1] });
  const gradient = (type, fields) => a.add(dict({ ShadingType: type, ColorSpace: name('DeviceRGB'), ...fields }));
  const gradients = {
    Function: gradient(1, { Domain: [0, .8, 0, .6], Matrix: [90, 0, 0, 95, 27, 66],
      Function: xy, Background: [.89, .83, .72], AntiAlias: true }),
    Axial: gradient(2, { Coords: [145, 65, 206, 65], Extend: [false, false],
      Function: sampled, Background: [.80, .90, .85] }),
    Radial: gradient(3, { Coords: [286, 95, 4, 286, 95, 34], Domain: [.2, .9], BBox: [250, 55, 323, 134],
      Extend: [true, false], Function: radialFunction, Background: [.85, .84, .92], AntiAlias: true }),
  };
  const patterns = Object.fromEntries(Object.entries(gradients).map(([id, ref]) => [id,
    a.add(dict({ Type: name('Pattern'), PatternType: 2, Shading: ref }))]));
  const tilingKeys = { Type: name('Pattern'), PatternType: 1, PaintType: 1, TilingType: 1,
    BBox: [0, 0, 8, 8], XStep: 8, YStep: 8, Resources: dict({}) };
  patterns.Tiles = direct ? a.stream(tile, tilingKeys) : a.external('mounting-rule.bin', tile, tilingKeys);
  a.body(a.page(), pageBackground + title('Gradient and pattern calibration') +
    '/Pattern cs /Function scn 18 55 95 80 re f /Axial scn 128 55 95 80 re f /Radial scn 238 55 104 80 re f\n' +
    '/Tiles scn 18 144 324 10 re f\n' + label('Function and background', 18) +
    label('Sampled axial function', 128) + label('Clipped radial gradient', 238), { Pattern: dict(patterns) });
}

function maskPage(a) {
  const bounds = [0, 0, 108, 80];
  const group = dict({ Type: name('Group'), S: name('Transparency'), CS: name('DeviceRGB'), I: true });
  const alphaGroup = a.form('.1 .3 .8 rg 0 0 54 80 re f', bounds, { Group: group });
  const lumaGroup = a.form('.5 g 0 0 54 80 re f 1 g 54 0 54 80 re f', bounds, { Group: group });
  const square = a.add(dict({ FunctionType: 2, Domain: [0, 1], Range: [0, 1], C0: [0], C1: [1], N: 2 }));
  const state = fields => a.add(dict({ Type: name('ExtGState'), SMask: dict({ Type: name('Mask'), ...fields }) }));
  const alpha = state({ S: name('Alpha'), G: alphaGroup, BC: [1, 1, 1] });
  const luminosity = state({ S: name('Luminosity'), G: lumaGroup, TR: square });
  a.body(a.page(), pageBackground + title('Soft-mask calibration') +
    'q 1 0 0 1 23 61 cm /Alpha gs\n' + fill(orange, 0, 0, 108, 80) + 'Q\n' +
    'q 1 0 0 1 178 61 cm /Luminance gs\n' + fill(blue, 0, 0, 108, 80) + 'Q\n' +
    label('Alpha shape with ignored backdrop', 23) + label('Squared luminosity transfer', 178),
    { ExtGState: dict({ Alpha: alpha, Luminance: luminosity }) });
}

function screenPage(a, direct) {
  const round = a.add(dict({ Type: name('Halftone'), HalftoneType: 1, HalftoneName: 'Echo Press Round 48',
    Frequency: 48, Angle: 45, SpotFunction: name('Round') }));
  const states = { Round: a.add(dict({ Type: name('ExtGState'), HT: round })) };
  for (const type of [6, 10, 16]) {
    const { dimensions, samples } = screens[type];
    const fields = { Type: name('Halftone'), HalftoneType: type, ...dimensions, DL: samples.length };
    const ht = direct ? a.stream(samples, fields) : a.external(`screen-${type}.bin`, samples, fields);
    states[`T${type}`] = a.add(dict({ Type: name('ExtGState'), HT: ht }));
  }
  const patches = Object.keys(states).map((key, index) => {
    const x = 18 + 85 * index;
    return `q /${key} gs 0 0 0 .55 k ${x} 55 69 80 re f Q\n` + label(key === 'Round' ? 'Round type 1' : `Threshold ${key.slice(1)}`, x);
  });
  a.body(a.page(), pageBackground + title('Four prepress screening patches') + patches.join(''), { ExtGState: dict(states) });
}

function marksPage(a) {
  const page = a.page();
  const markBox = [0, 0, 80, 32];
  const trapBox = [0, 0, 105, 32];
  const chip = (colors, width) => colors.map((color, index) => fill(color, index * width, 0, width, 32)).join('');
  const markArt = chip([orange, blue], 40);
  const trapArt = chip([orange, [62, 44, 38], blue], 35);
  const markSource = document('1.7', 'Registration mark replacement proof');
  markSource.body(markSource.page(), markArt, {}, { MediaBox: markBox });
  const companion = document('1.7', 'Rendered replacement proof');
  companion.body(companion.page(), trapArt, {}, { MediaBox: trapBox });
  const companionBytes = companion.finish();
  const counterpart = a.attachment('trap-replacement.pdf', companionBytes);
  const externalId = parsePdfDocumentModel(companionBytes).trailer.entries.ID.map(value => ({
    kind: 'hex-bytes', data: Buffer.from(value, 'latin1'),
  }));
  const ratio = n => dict({ U: 'mm', C: n, O: name('S'), D: 10 });
  const measure = a.add(dict({ Type: name('Measure'), Subtype: name('RL'), R: '1 pt = 1 mm',
    X: [ratio(1)], D: [ratio(1)], A: [dict({ U: 'sq mm', C: 1 })] }));
  const points = a.add(dict({ Type: name('PtData'), Subtype: name('Cloud'),
    Names: [name('LAT'), name('LON')], XPTS: [[48.123, 7.45], [48.126, 7.458]] }));
  const opi = (file, width, placement, bytes, depth = 8) => {
    const [x, y] = placement;
    return dict({ '1.3': dict({ Type: name('OPI'), Version: 1.3, F: a.attachment(file, bytes),
      Size: [width, 32], CropRect: [0, 0, width, 32], Position: [x,y,x,y+32,x+width,y+32,x+width,y],
      ColorType: name('Spot'), Color: [0, .66, .85, .27, 'Press orange'], Tint: .65,
      ImageType: [1, depth], ...(depth === 1 ? { GrayMap: [0, 65535] } : {}) }) });
  };
  const markForm = a.form(markArt, markBox, { Name: name('PlateControl'), MarkStyle: 'Process control strip',
    StructParent: 1, OPI: opi('mark-replacement.pdf', 80, [18, 103], markSource.finish()), Measure: measure, PtData: points });
  const markAlternative = a.form('/Span <</MCID 0>> BDC\n' + markArt + 'EMC\n', markBox, { StructParents: 2, MarkStyle: 'Accessible control strip' });
  const trapForm = a.form(trapArt, trapBox, { PCM: name('DeviceRGB'), StructParent: 4,
    Ref: dict({ F: counterpart, Page: 0, ID: externalId }), OPI: opi('trap-replacement.pdf', 105, [222, 103], companionBytes),
    Measure: measure, PtData: points, TrapStyles: 'Orange to navy with overlap' });
  const trapRoll = a.form('/Span <</MCID 0>> BDC\n' + chip([blue, orange, blue], 35) + 'EMC\n', trapBox,
    { PCM: name('DeviceRGB'), StructParents: 5 });
  const mark = a.add(dict({ Type: name('Annot'), Subtype: name('PrinterMark'), P: page, Rect: [18,103,98,135],
    F: 68, MN: name('ColorBar'), AS: name('Current'), AP: dict({ N: dict({ Current: markForm, Tagged: markAlternative }) }),
    Contents: 'Two-ink calibration bar', StructParent: 0 }));
  const trap = a.add(dict({ Type: name('Annot'), Subtype: name('TrapNet'), P: page, Rect: [222,103,327,135],
    F: 68, AS: name('Current'), AP: dict({ N: dict({ Current: trapForm }), R: dict({ Current: trapRoll }) }),
    LastModified: date, Contents: 'Two-ink overlap at the boundary', StructParent: 3 }));
  const stencilBytes = Buffer.alloc(32, 15);
  const id = { kind: 'hex-bytes', data: Buffer.from('SHEET-INK-07', 'ascii') };
  const stencil = a.stream(stencilBytes, { Type: name('XObject'), Subtype: name('Image'), ImageMask: true,
    Width: 8, Height: 32, BitsPerComponent: 1, Decode: [0, 1], ID: id,
    OPI: opi('stencil-matte.bin', 8, [115, 103], stencilBytes, 1), Measure: measure, PtData: points });
  a.body(page, pageBackground + title('Registration and trapping check') +
    'q 74 0 0 32 115 103 cm .75 .25 .125 rg /Stencil Do Q\n' +
    label('Printer mark', 18, 83) + label('One-bit stencil', 115, 83) + label('Trap network', 222, 83),
    { XObject: dict({ Stencil: stencil }) }, { Annots: [mark, trap], LastModified: date });
  const parent = a.add(null);
  const documentOwner = a.add(null);
  const objectOwner = (ref, label) => a.add(dict({ Type: name('StructElem'), S: name('Figure'), Pg: page, P: documentOwner,
    Alt: label, K: dict({ Type: name('OBJR'), Pg: page, Obj: ref }) }));
  const markedOwner = (ref, label) => a.add(dict({ Type: name('StructElem'), S: name('Figure'), Pg: page, P: documentOwner,
    Alt: label, K: dict({ Type: name('MCR'), Pg: page, Stm: ref, MCID: 0 }) }));
  const owners = [objectOwner(mark, 'Press color bar'), objectOwner(markForm, 'Color bar artwork'),
    markedOwner(markAlternative, 'Accessible alternate bar'), objectOwner(trap, 'Trap region'),
    objectOwner(trapForm, 'Trap artwork'), markedOwner(trapRoll, 'Trap inspection alternate')];
  a.set(documentOwner, dict({ Type: name('StructElem'), S: name('Document'), P: parent, K: owners }));
  const pairs = owners.flatMap((owner, i) => [i, [2,5].includes(i) ? [owner] : owner]);
  a.set(parent, dict({ Type: name('StructTreeRoot'), K: documentOwner, ParentTreeNextKey: 6,
    ParentTree: a.add(dict({ Nums: pairs })) }));
  return { MarkInfo: dict({ Marked: true }), StructTreeRoot: parent,
    Extensions: dict({ ADBE: dict({ BaseVersion: name('1.7'), ExtensionLevel: 3 }) }) };
}

const graphicsName = 'pdf20-gradient-mask-and-screen-atlas.pdf';
const pressesName = 'pdf17-registration-and-trapping-atlas.pdf';
function modernAtlas(direct) {
  const modern = document('2.0', 'Gradient, mask and screen atlas');
  gradientPage(modern, direct);
  maskPage(modern);
  screenPage(modern, direct);
  return modern.finish();
}

function generate() {
  const legacy = document('1.7', 'Registration and trapping atlas');
  const extensions = marksPage(legacy);
  legacy.body(legacy.page(), pageBackground + title('Press calibration sign-off') + label('Plate and trap replacement files recorded.', 18, 120));
  mkdirSync(fixtures, { recursive: true });
  writeFileSync(join(fixtures, graphicsName), modernAtlas(false));
  writeFileSync(join(fixtures, pressesName), legacy.finish(extensions));
}

if (action === 'generate') generate();

async function rasterCanvas(png) {
  const image = await loadImage(png);
  const canvas = createCanvas(image.width, image.height);
  canvas.getContext('2d').drawImage(image, 0, 0);
  return canvas;
}

function pixel(canvas, x, y) {
  const data = canvas.getContext('2d').getImageData(x, canvas.height - y - 1, 1, 1).data;
  assert.equal(data[3], 255, 'probe must sample the opaque page background or artwork');
  return [...data].slice(0, 3);
}

function expectPixels(canvas, probes, tolerance = 2) {
  return probes.map(([x, y, expected]) => {
    const actual = pixel(canvas, x, y);
    assert.ok(actual.every((value, channel) => Math.abs(value - expected[channel]) <= tolerance),
      JSON.stringify({ x, y, expected, actual }));
    return { x, y, rgb: actual };
  });
}

function inspectGraphics(model) {
  const [gradients, masks, screening] = model.getPages().map(page => page.resources.entries);
  const keys = value => model.resolve(value).entries ?? model.resolve(value).dict.entries;
  const patterns = keys(gradients.Pattern);
  const functionShading = keys(keys(patterns.Function).Shading);
  assert.deepEqual(functionShading.Matrix, [90, 0, 0, 95, 27, 66]);
  assert.deepEqual(functionShading.Domain, [0, .8, 0, .6]);
  assert.equal(functionShading.AntiAlias, true);
  const axial = keys(keys(patterns.Axial).Shading);
  assert.deepEqual(axial.Extend, [false, false]);
  const radial = keys(keys(patterns.Radial).Shading);
  assert.deepEqual(radial.BBox, [250, 55, 323, 134]);
  assert.deepEqual(radial.Domain, [.2, .9]);
  assert.deepEqual(radial.Extend, [true, false]);
  assert.equal(radial.AntiAlias, true);
  const maskStates = keys(masks.ExtGState);
  const alpha = keys(keys(maskStates.Alpha).SMask);
  const luminance = keys(keys(maskStates.Luminance).SMask);
  assert.deepEqual([alpha.Type.value, luminance.Type.value], ['Mask', 'Mask']);
  assert.deepEqual([alpha.S.value, alpha.BC, luminance.S.value, keys(luminance.TR).N], ['Alpha', [1, 1, 1], 'Luminosity', 2]);
  for (const { G } of [alpha, luminance]) assert.equal(keys(keys(G).Group).S.value, 'Transparency');
  const screenStates = keys(screening.ExtGState);
  const round = keys(keys(screenStates.Round).HT);
  assert.deepEqual([round.HalftoneType, round.HalftoneName, round.Frequency, round.Angle, round.SpotFunction.value],
    [1, 'Echo Press Round 48', 48, 45, 'Round']);
  const externalStreams = [[axial.Function, axialSamples], [patterns.Tiles, tile]];
  for (const [type, { dimensions, samples }] of Object.entries(screens)) {
    const ref = keys(screenStates['T' + type]).HT;
    const ht = keys(ref);
    assert.equal(ht.HalftoneType, Number(type));
    assert.equal(ht.DL, samples.length);
    for (const [dimension, length] of Object.entries(dimensions)) assert.equal(ht[dimension], length);
    externalStreams.push([ref, samples]);
  }
  for (const [ref, samples] of externalStreams) {
    const stream = model.resolve(ref);
    const { F, FFilter, FDecodeParms, Length } = stream.dict.entries;
    assert.equal(Length, 0);
    const filespec = keys(F);
    assert.equal(filespec.Type.value, 'Filespec');
    const embedded = keys(keys(filespec.EF).F);
    assert.equal(embedded.Type.value, 'EmbeddedFile');
    assert.deepEqual(FFilter, [name('FlateDecode')]);
    assert.deepEqual(FDecodeParms, [dict({ Predictor: 1 })]);
    assert.deepEqual(decodePdfEmbeddedStreamData(model.objects, stream), samples);
  }
}

function inspectPress(model) {
  const keys = value => model.resolve(value).entries ?? model.resolve(value).dict.entries;
  const page = model.getPages()[0];
  const [mark, trap] = page.dict.entries.Annots.map(keys);
  assert.deepEqual([mark.Subtype.value, mark.MN.value, trap.Subtype.value, trap.LastModified],
    ['PrinterMark', 'ColorBar', 'TrapNet', page.dict.entries.LastModified]);
  const selectNormal = annotation => keys(keys(keys(annotation.AP).N)[annotation.AS.value]);
  const markForm = selectNormal(mark);
  const trapForm = selectNormal(trap);
  const alternatives = [keys(keys(keys(mark.AP).N).Tagged), keys(keys(keys(trap.AP).R).Current)];
  assert.deepEqual([markForm.Name.value, markForm.MarkStyle, trapForm.PCM.value, trapForm.TrapStyles],
    ['PlateControl', 'Process control strip', 'DeviceRGB', 'Orange to navy with overlap']);
  const root = keys(model.trailer.entries.Root);
  const parents = keys(keys(keys(root.StructTreeRoot).ParentTree).Nums[1]);
  assert.deepEqual(keys(parents.K).Obj, page.dict.entries.Annots[0]);
  const ownerEntries = keys(keys(root.StructTreeRoot).ParentTree).Nums;
  assert.deepEqual(ownerEntries.filter((_, index) => index % 2 === 0), [0, 1, 2, 3, 4, 5]);
  assert.deepEqual([mark.StructParent, markForm.StructParent, alternatives[0].StructParents,
    trap.StructParent, trapForm.StructParent, alternatives[1].StructParents], [0, 1, 2, 3, 4, 5]);
  for (const index of [2, 5]) assert.equal(keys(keys(ownerEntries[index * 2 + 1][0]).K).MCID, 0);
  const stencil = keys(keys(page.resources.entries.XObject).Stencil);
  assert.deepEqual([stencil.ImageMask, stencil.BitsPerComponent, stencil.ID], [true, 1, 'SHEET-INK-07']);
  for (const [art, width, kind] of [[markForm, 80, 'mark'], [trapForm, 105, 'trap'], [stencil, 8, 'stencil']]) {
    const opi = keys(keys(art.OPI)['1.3']);
    assert.equal(opi.Version, 1.3);
    assert.deepEqual(opi.Size, [width, 32]);
    assert.deepEqual(opi.CropRect, [0, 0, width, 32]);
    assert.deepEqual([kind === 'stencil' ? 1 : 8], opi.ImageType.slice(1));
    const measure = keys(art.Measure);
    assert.equal(measure.R, '1 pt = 1 mm');
    assert.equal(keys(measure.X[0]).O.value, 'S');
    assert.deepEqual(keys(art.PtData).Names, [name('LAT'), name('LON')]);
  }
  const ref = keys(trapForm.Ref);
  const embedded = model.resolve(keys(keys(ref.F).EF).F);
  const counterpart = parsePdfDocumentModel(embedded.data);
  assert.equal(ref.Page, 0);
  assert.deepEqual(ref.ID, counterpart.trailer.entries.ID);
  assert.deepEqual(counterpart.getPages()[0].dict.entries.MediaBox, trapForm.BBox);
}

async function verify() {
  assert.ok(proofDirectory, 'verify needs a directory for the native roundtrip and reference rasters');
  const output = resolve(proofDirectory);
  mkdirSync(output, { recursive: true });
  Object.assign(globalThis, { DOMMatrix, ImageData, Path2D });
  const format = createFormat({ context: async () => ({ createCanvas, DOMMatrix, Image }) },
    { existsSync, readFileSync }, { spawn });
  const browserRuntime = {
    window: { Image, DOMException, DOMMatrix },
    document: { createElement: () => createCanvas(1, 1) },
  };
  const open = (id, bytes) => format.open({ id, name: id + '.pdf', bytes, history: [], cursor: 0, cleanCursor: 0 });
  const poppler = process.env.MOKREW_PDFTOPPM ?? 'pdftoppm';
  const pdfinfo = process.env.MOKREW_PDFINFO ?? 'pdfinfo';
  const wasmPath = process.env.MOKREW_GS_WASM;
  const wasm = wasmPath && (await import(pathToFileURL(resolve(wasmPath)).href)).default;

  async function nativePage(id, page, print = false) {
    const snapshot = await format.project(id, { page, print });
    const [projectedPage] = snapshot.pages;
    const resolved = await replacePdfImageUrls(projectedPage, async imageId => {
      const image = await format.asset(id, imageId);
      return 'data:' + image.mimeType + ';base64,' + Buffer.from(image.bytes).toString('base64');
    });
    const canvas = createCanvas(1, 1);
    await renderPdfPageToCanvas({ canvas, page: resolved, renderResources: snapshot.renderResources, browserRuntime, scale: 1 });
    assert.deepEqual([canvas.width, canvas.height], [360, 205]);
    return { projectedPage, canvas, png: canvas.toBuffer('image/png') };
  }

  function popplerPage(path, page) {
    return execFileSync(poppler, ['-r', '72', '-f', String(page), '-l', String(page),
      '-singlefile', '-png', path], { stdio: ['ignore', 'pipe', 'pipe'] });
  }

  async function ghostscriptPage(path, page, outputPath, print = false, monochrome = false) {
    const args = ['-q', '-dSAFER', '-dNOPAUSE', '-dBATCH', '-dPrinted=' + print,
      '-sDEVICE=' + (monochrome ? 'pngmono' : 'png16m'), '-r' + (monochrome ? 288 : 72),
      '-dFirstPage=' + page, '-dLastPage=' + page];
    if (wasm) {
      const engine = await wasm({ print: () => {}, printErr: line => console.error(line) });
      engine.FS.writeFile('/source.pdf', readFileSync(path));
      assert.equal(engine.callMain([...args, '-sOutputFile=/out.png', '/source.pdf']), 0);
      writeFileSync(outputPath, engine.FS.readFile('/out.png'));
    } else {
      execFileSync(process.env.MOKREW_GS ?? 'gs', [...args, '-sOutputFile=' + outputPath, path],
        { stdio: ['ignore', 'pipe', 'pipe'] });
    }
    return readFileSync(outputPath);
  }

  function inspectIndependent(path, version, pageCount) {
    const info = execFileSync(pdfinfo, [path], { encoding: 'utf8', env: { ...process.env, LC_ALL: 'C' } });
    assert.equal(info.match(/^PDF version:\s+([\d.]+)/mu)?.[1], version);
    assert.equal(Number(info.match(/^Pages:\s+(\d+)/mu)?.[1]), pageCount);
  }

  const results = [];
  for (const [filename, version, pageCount] of [[graphicsName, '2.0', 3], [pressesName, '1.7', 2]]) {
    const source = join(fixtures, filename);
    const original = readFileSync(source);
    const model = parsePdfDocumentModel(original);
    assert.equal(model.header.version, version);
    assert.equal(model.getPages().length, pageCount);
    inspectIndependent(source, version, pageCount);
    const inspect = version === '2.0' ? inspectGraphics : inspectPress;
    inspect(model);
    const id = filename.slice(0, -4);
    const reopenedId = id + '-native-reopened';
    await open(id, original);
    const update = { kind: 'pdf.setMetadata', values: { Title: 'Native atlas roundtrip ' + version } };
    format.apply(id, update);
    assert.equal(format.undo(id), true);
    assert.equal(format.redo(id), true);
    const saved = Buffer.from(await format.serialize(id, false));
    assert.deepEqual(saved.subarray(0, original.length), original);
    const reopened = join(output, reopenedId + '.pdf');
    writeFileSync(reopened, saved);
    inspectIndependent(reopened, version, pageCount);
    const reopenedModel = parsePdfDocumentModel(readFileSync(reopened));
    assert.equal(reopenedModel.header.version, version);
    assert.equal(reopenedModel.getPages().length, pageCount);
    inspect(reopenedModel);
    const info = model.trailer.entries.Info;
    assert.equal(reopenedModel.resolve(reopenedModel.trailer.entries.Info).entries.Title, update.values.Title);
    for (const [key, object] of model.objects) {
      if (key !== info.objectNumber + ' ' + info.generationNumber) assert.deepEqual(reopenedModel.objects.get(key).value, object.value, key);
    }
    await open(id, original);
    await open(reopenedId, saved);
    const renders = [];
    for (let page = 1; page <= pageCount; page++) {
      const views = version === '1.7' && page === 1 ? [false, true] : [false];
      for (const print of views) {
        const label = id + '-' + page + (print ? '-print' : '');
        const before = await nativePage(id, page, print);
        const after = await nativePage(reopenedId, page, print);
        assert.deepEqual(after.png, before.png, label);
        assert.deepEqual(after.projectedPage.renderOps, before.projectedPage.renderOps, label);
        if (version === '2.0' && page === 3) {
          assert.deepEqual(before.projectedPage.renderOps.filter(op => op.type === 'setHalftone')
            .map(op => op.halftone.halftoneType), [1, 6, 10, 16]);
        }
        writeFileSync(join(output, label + '-echo.png'), before.png);
        renders.push({ label, echo: sha(before.png) });
      }
      const png = popplerPage(source, page);
      assert.deepEqual(popplerPage(reopened, page), png);
      writeFileSync(join(output, id + '-' + page + '-poppler.png'), png);
      renders.push({ label: id + '-' + page, poppler: sha(png) });
    }
    results.push({ source, reopened, version, pages: pageCount, sourceSha256: sha(original),
      reopenedSha256: sha(saved), renders });
    writeFileSync(join(output, 'roundtrip-partial.json'), JSON.stringify({ results }, null, 2) + '\n');
  }

  const nativeControl = join(output, 'pdf20-inline-storage-control.pdf');
  writeFileSync(nativeControl, modernAtlas(true));
  await open('inline-control', readFileSync(nativeControl));
  const inline = await nativePage('inline-control', 1);
  const graphics = results[0];
  const gradient = readFileSync(join(output, graphicsName.replace('.pdf', '-1-echo.png')));
  assert.deepEqual(inline.png, gradient);
  writeFileSync(join(output, 'gradient-inline-echo.png'), inline.png);
  const independentGradient = popplerPage(nativeControl, 1);
  writeFileSync(join(output, 'gradient-inline-poppler.png'), independentGradient);

  // PDF sample centers are x + 0.5 and y + 0.5 at 72 dpi.
  const rgb = values => values.map(value => Math.round(value * 255));
  const evalXY = (x, y) => rgb([((x + .5) - 27) / 90 + .1, ((y + .5) - 66) / 95 + .25, .3]);
  const interpolate = (start, end, t) => start.map((channel, i) => channel + (end[i] - channel) * t);
  const evalAxial = x => interpolate([...axialSamples.subarray(0, 3)], [...axialSamples.subarray(3)], (x + .5 - 145) / 61);
  const evalRadial = (x, y) => {
    const position = (Math.hypot(x + .5 - 286, y + .5 - 95) - 4) / 30;
    return rgb(interpolate([1, .9, .49], [.59, .11, .24], .2 + .7 * Math.max(position, 0)));
  };
  const gradientProbes = [
    [26, 148, rgb([.12, .35, .52])], [30, 148, paper],
    [22, 94, rgb([.89, .83, .72])], [35, 76, evalXY(35, 76)], [70, 104, evalXY(70, 104)],
    [141, 104, rgb([.80, .90, .85])], [156, 104, evalAxial(156)], [175, 104, evalAxial(175)],
    [200, 104, evalAxial(200)], [214, 104, rgb([.80, .90, .85])],
    [240, 94, paper], [255, 56, rgb([.85, .84, .92])], [286, 95, evalRadial(286, 95)],
    [297, 95, evalRadial(297, 95)], [318, 95, evalRadial(318, 95)], [322, 95, rgb([.85, .84, .92])],
  ];
  graphics.gradient = {
    echoEmbedded: expectPixels(await rasterCanvas(gradient), gradientProbes, 4),
    popplerInline: expectPixels(await rasterCanvas(independentGradient), gradientProbes, 4),
  };
  const maskProbes = [[38, 100, orange], [100, 100, paper], [195, 100, interpolate(paper, blue, .5 ** 2)],
    [247, 100, blue], [330, 89, paper]];
  graphics.masks = {};
  for (const renderer of ['echo', 'poppler']) {
    const png = readFileSync(join(output, graphicsName.replace('.pdf', '-2-' + renderer + '.png')));
    graphics.masks[renderer] = expectPixels(await rasterCanvas(png), maskProbes);
  }

  const screenPng = await ghostscriptPage(nativeControl, 3, join(output, 'screen-inline-ghostscript-mono.png'), true, true);
  const context = (await rasterCanvas(screenPng)).getContext('2d');
  graphics.inlineScreenControl = [30, 115, 200, 285].map((x, index) => {
    const { data } = context.getImageData(x * 4, 420, 160, 80);
    let black = 0;
    let horizontalTransitions = 0;
    for (let offset = 0; offset < data.length; offset += 4) {
      const value = data[offset];
      assert.ok(value === 0 || value === 255);
      if (value === 0) black++;
      if (offset % 640 && value !== data[offset - 4]) horizontalTransitions++;
    }
    assert.ok(black > 3000 && black < 8000);
    return { type: [1, 6, 10, 16][index], black, horizontalTransitions };
  });
  assert.ok(new Set(graphics.inlineScreenControl.map(screen => screen.horizontalTransitions)).size === 4);
  graphics.scope = {
    rendered: ['shading domains, matrix, bounds, extend and backgrounds', 'externally stored axial samples and tiling',
      'alpha backdrop handling', 'luminosity transfer function'],
    preserved: ['shading antialias flags', 'halftone settings and threshold bytes'],
    independentControl: 'Poppler renders standard inline swatches. Ghostscript renders inline halftone plates. mokrew screen preview is continuous-tone.',
  };

  const pressSource = join(fixtures, pressesName);
  const press = results[1];
  const ghostscriptPrint = await ghostscriptPage(pressSource, 1, join(output, 'press-ghostscript-print.png'), true);
  const reopenedPrint = await ghostscriptPage(press.reopened, 1, join(output, 'press-ghostscript-reopened-print.png'), true);
  assert.deepEqual(reopenedPrint, ghostscriptPrint);
  const pressProbes = [[30, 120, orange], [80, 120, blue], [125, 120, orange], [180, 120, paper],
    [230, 120, orange], [270, 120, [62, 44, 38]], [310, 120, blue], [344, 120, paper]];
  press.printMarks = { ghostscriptPrint: expectPixels(await rasterCanvas(ghostscriptPrint), pressProbes) };
  for (const renderer of ['echo', 'print-echo', 'poppler']) {
    const png = readFileSync(join(output, pressesName.replace('.pdf', '-1-' + renderer + '.png')));
    press.printMarks[renderer] = expectPixels(await rasterCanvas(png), pressProbes);
  }
  press.scope = {
    rendered: ['selected normal appearances for PrinterMark and TrapNet', 'painted and transparent bits of the one-bit stencil'],
    preserved: ['stencil identifier', 'OPI and image replacement metadata', 'measurement and point dictionaries',
      'structure parent links', 'alternative and rollover appearances', 'embedded reference Form source'],
  };

  const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
  assert.match(treeLock, /^[a-f0-9]{64}$/u);
  for (const result of results) result.status = 'verified';
  writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({
    summary: { treeLock, files: results.length, verified: results.length, unverified: 0 }, results,
  }, null, 2) + '\n');
  console.log('Verified native gradient, transparency, and print artwork and reopened both atlas PDFs.');
}

if (action === 'verify') await verify();

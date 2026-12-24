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
import { installed } from '../../document-check.mjs';
import { engine } from './runtime.mjs';

const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfRef: ref, pdfName: n, pdfDict: d, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const stream = (bytes, fields) => pdfStream(Buffer.from(bytes), fields);
const form = (w, h, body) => stream(body, { Type: n('XObject'), Subtype: n('Form'), BBox: [0, 0, w, h], Resources: d({}) });
const rect = (rgb, x, y, w, h) => 'q ' + rgb + ' rg ' + [x, y, w, h].join(' ') + ' re f Q';
const text = (x, y, size, label) =>
  'BT /F1 ' + size + ' Tf 1 0 0 1 ' + x + ' ' + y + ' Tm (' + label.replace(/[()\\]/gu, '\\$&') + ') Tj ET';
const action = (kind, fields) => d({ Type: n('Action'), S: n(kind), ...fields });
const linkedFile = (file, data) => d({
  Type: n('Filespec'), F: file, UF: file, ...(data && { EF: d({ F: data, UF: data }) }),
});
const triggers = (keys, pointer) => d(Object.fromEntries(keys.split(' ').map(key => [key, pointer])));
const mediaBox = [0, 0, 612, 792];

function book(version, count) {
  const objects = [];
  function add(value) {
    const pointer = ref(objects.length + 1);
    objects.push({ ref: pointer, value });
    return pointer;
  }
  const catalog = d({ Type: n('Catalog'), Pages: ref(2) });
  const root = add(catalog);
  const tree = d({ Type: n('Pages'), Count: count });
  const parent = add(tree);
  const sheets = Array.from({ length: count }, () => d({ Type: n('Page'), Parent: parent }));
  const pages = tree.entries.Kids = sheets.map(add);
  const font = add(d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding') }));
  const resources = d({ Font: d({ F1: font }) });
  function page(index, title, labels, properties = {}) {
    const body = [rect('0.18 0.32 0.5', 0, 672, 612, 120), '1 1 1 rg', text(48, 744, 26, title),
      text(48, 708, 11, 'Inspection atlas / Passive action declarations / PDF ' + version)];
    labels.forEach((label, i) => {
      const y = 622 - i * 43;
      body.push(rect(i % 2 ? '0.89 0.92 0.96' : '0.95 0.96 0.98', 48, y - 6, 510, 31),
        '0.1 0.16 0.25 rg', text(64, y + 4, 14, label));
    });
    Object.assign(sheets[index].entries, {
      Contents: add(stream(body.join('\n') + '\n')), MediaBox: mediaBox, Resources: resources, ...properties,
    });
  }
  function finish(fields) {
    Object.assign(catalog.entries, fields);
    return createPdfFile(objects, root, undefined, version);
  }
  return { add, pages, sheets, resources, page, finish };
}

export function earlyPlan() {
  const doc = book('1.1', 2);
  doc.page(0, 'Early PDF / harbor plan', ['Legacy mast survey and placement key', 'Plans published before PDF linearization']);
  doc.page(1, 'Early PDF / return route', ['Retained survey notes and reference dimensions']);
  return doc.finish();
}

export function chainedActions() {
  const { add, page, finish } = book('1.2', 1);
  const icon = add(form(24, 24, rect('0.8 0.9 0.7', 0, 0, 24, 24)));
  const target = add(d({ Type: n('Annot'), Subtype: n('Text'), Rect: [484, 548, 510, 573], AS: n('Shown'),
    AP: d({ N: d({ Shown: icon }) }), Contents: 'Legacy target' }));
  const link = add(d({ Type: n('Annot'), Subtype: n('Link'), Rect: [48, 572, 558, 654], Border: [0, 0, 0],
    A: action('NOP', { Next: action('SetState', { T: [target], AS: n('Shown') }) }) }));
  page(0, 'PDF actions / 1.2 history', ['NOP / link activation', 'SetState / chained appearance state selection'],
    { Annots: [link, target] });
  return finish();
}

function playback(add, poster) {
  const media = (type, y, h, extra) => add(d({
    Type: n('Annot'), Subtype: n(type), Rect: [484, y, 554, y + h], ...extra,
  }));
  const sound = add(stream([128, 138, 145, 138, 128, 118, 111, 118],
    { Type: n('Sound'), R: 8000, C: 1, B: 8, E: n('Raw') }));
  const AP = d({ N: poster });
  const movie = media('Movie', 112, 37, { T: 'Dock video',
    Movie: d({ F: linkedFile('inspection-video.mov'), Aspect: [160, 90], Poster: true }), AP, A: d({ ShowControls: true }) });
  const handler = media('Screen', 152, 27, { AP });
  const filename = 'inspection-model.gltf';
  const embedded = add(stream('{"asset":{"version":"2.0"},"scene":0,"scenes":[{}]}',
    { Type: n('EmbeddedFile'), Subtype: n('model/gltf+json') }));
  const asset = add(d({ Type: n('Filespec'), F: filename, EF: d({ F: embedded }) }));
  const instance = add(d({ Type: n('RichMediaInstance'), Subtype: n('3D'), Asset: asset }));
  const setup = add(d({ Type: n('RichMediaConfiguration'), Subtype: n('3D'), Instances: [instance] }));
  const view = add(d({ Type: n('3DView'), XN: 'Front', IN: 'Measured front' }));
  const rich = media('RichMedia', 192, 27, { AP,
    RichMediaContent: d({ Assets: d({ Names: [filename, asset] }), Configurations: [setup], Views: [view] }) });
  return { sound, movie, handler, rich, instance, view };
}

export function passiveActions() {
  const child = book('1.7', 1);
  child.page(0, 'Embedded folio', ['Local child PDF for a passive embedded-destination action']);
  const { add, page, pages: [first, last], finish } = book('2.0', 2);
  const parts = d({ Type: n('DPartRoot') }), partRoot = add(parts);
  const part = add(d({ Type: n('DPart'), Start: first, End: last, Parent: partRoot }));
  Object.assign(parts.entries, { DPartRootNode: part, NodeNameList: ['Packet'] });
  const poster = add(form(60, 28, rect('0.77 0.84 0.92', 0, 0, 60, 28)));
  const startup = add(action('JavaScript', { JS: '/* passive document declaration */' }));
  const embedded = add(stream(child.finish(), { Type: n('EmbeddedFile'), Subtype: n('application/pdf') }));
  const childName = 'folio-child.pdf', attachment = add(linkedFile(childName, embedded));
  const route = d({ Type: n('Thread'), I: d({ Title: 'Inspection route' }) }), thread = add(route);
  const item = d({ Type: n('Bead'), T: thread }), bead = add(item);
  route.entries.F = bead;
  Object.assign(item.entries, { N: bead, V: bead, P: first, R: [48, 336, 540, 602] });
  const { sound, movie, handler, rich, instance, view } = playback(add, poster);
  const group = add(d({ Type: n('OCG'), Name: 'Reading layer' }));
  const field = add(d({ Type: n('Annot'), Subtype: n('Widget'), FT: n('Tx'), T: 'release.approval',
    Rect: [48, 115, 278, 151], P: last, V: 'Public review', AP: d({ N: poster }),
    AA: d({ Fo: action('Hide', { T: 'advisory', H: false }), ...triggers('Bl K F V C', startup).entries }) }));
  const outline = d({ Type: n('Outlines') }), parent = add(outline);
  const entry = add(d({ Title: 'Inspection report', Parent: parent, A: action('GoTo', { D: [last, n('Fit')] }) }));
  Object.assign(outline.entries, { First: entry, Last: entry, Count: 1 });

  function links(index, definitions, extraAnnotations, properties) {
    const annotations = Object.entries(definitions).map(([name, values], row) => {
      const y = 622 - row * 43;
      return add(d({ Type: n('Annot'), Subtype: n('Link'), Rect: [48, y - 6, 558, y + 25], Border: [0, 0, 0],
        Contents: name, A: action(name, values), AA: triggers('E X D U PO PC PV PI', startup) }));
    });
    page(index, index ? 'PDF actions atlas / continued' : 'PDF actions atlas',
      Object.keys(definitions).map(name => name + ' / link activation'),
      { Annots: [...annotations, ...extraAnnotations], ...properties, DPart: part });
  }
  links(0, {
    GoToR: { F: linkedFile('pdf-13-actions-and-annotation-properties.pdf'), D: [0, n('Fit')], NewWindow: true },
    GoToE: { D: [0, n('Fit')], T: d({ R: n('C'), N: childName }) },
    GoToDp: { Dp: part }, Launch: { F: linkedFile('nonexistent-fixture-file.pdf') },
    Thread: { D: thread, B: bead }, URI: { URI: 'https://example.invalid/inspection' },
    Sound: { Sound: sound, Volume: .5, Synchronous: true }, Movie: { Annotation: movie, Operation: n('Pause') },
  }, [], { AA: triggers('O C', startup), B: [bead] });
  const clip = d({ S: n('MCD'), CT: 'audio/wav', D: linkedFile('inspection-clip.wav') });
  const transition = action('Trans', { Trans: d({ S: n('Wipe'), D: .5, Di: 90 }) });
  links(1, {
    Hide: { T: [field], H: true },
    SubmitForm: { F: d({ FS: n('URL'), F: 'https://example.invalid/form' }), Fields: [field], Flags: 4 },
    ResetForm: { Fields: ['release.approval'], Flags: 0 }, ImportData: { F: linkedFile('nonexistent-local-fixture.fdf') },
    SetOCGState: { State: [n('Toggle'), group], PreserveRB: false },
    Rendition: { R: d({ S: n('MR'), N: 'Inspection audio only', C: clip }), AN: handler, OP: 3 },
    GoTo3DView: { TA: rich, V: view },
    RichMediaExecute: { TA: rich, TI: instance, CMD: d({ C: 'fixtureMeasure', A: [true, .5, 'sample'] }) },
  }, [movie, handler, rich, field], {
    PresSteps: d({ Type: n('NavNode'), NA: transition, PA: action('Named', { N: n('PrevPage') }) }),
  });
  return finish({
    OpenAction: action('GoTo', { D: [first, n('Fit')], Next: [action('Named', { N: n('NextPage') }), startup] }),
    AA: triggers('WC WS DS WP DP', startup),
    Names: d({ JavaScript: d({ Names: ['Inspection open', startup] }), EmbeddedFiles: d({ Names: [childName, attachment] }) }),
    Outlines: parent, Threads: [thread], DPartRoot: partRoot, AcroForm: d({ Fields: [field] }),
    OCProperties: d({ OCGs: [group], D: d({ Name: 'Reading layers', Order: [group] }) }),
  });
}

const paths = {
  Text: '5 6 19 20 re S 9 14 m 19 14 l 9 19 m 19 19 l S',
  Link: '3 11 m 32 11 l S',
  FreeText: '4 4 29 26 re S 8 20 m 27 20 l 8 13 m 27 13 l S',
  Line: '4 5 m 30 29 l S',
  Square: '7 6 22 24 re S',
  Circle: '31 17 m 31 24 25 30 18 30 c 11 30 5 24 5 17 c 5 10 11 4 18 4 c 25 4 31 10 31 17 c S',
  Polygon: '4 7 m 11 29 l 31 26 l 29 6 l h S',
  PolyLine: '4 6 m 11 27 l 20 14 l 30 29 l S',
  Highlight: '0.99 0.83 0.15 rg 4 12 28 10 re f',
  Underline: '4 10 m 32 10 l S',
  Squiggly: '4 10 m 8 14 l 12 10 l 16 14 l 20 10 l 24 14 l 28 10 l 32 14 l S',
  StrikeOut: '4 17 m 32 17 l S',
  Stamp: '4 6 28 23 re S 8 12 m 28 23 l S',
  Caret: '7 8 m 18 28 l 29 8 l S',
  Ink: '4 8 m 4 28 16 28 18 17 c 19 5 25 8 33 22 c S',
  FileAttachment: '8 29 m 8 11 11 4 18 4 c 28 4 30 9 30 24 c 30 32 16 32 16 24 c 16 18 16 12 21 12 c 24 12 24 19 24 24 c S',
  Widget: '5 6 26 24 re S 10 16 m 15 10 l 27 26 l S',
  Redact: '[2 2] 0 d 4 6 28 24 re S',
};
const colors = { N: '0.18 0.43 0.72', R: '0.19 0.67 0.37', D: '0.66 0.23 0.55', Off: '0.52 0.53 0.54' };

function appearance(add, type) {
  function phase(key) {
    const path = paths[type] ?? '6 6 24 24 re S';
    return add(form(108, 34, 'q 0.94 0.96 1 rg 0 0 108 34 re f 0.15 0.28 0.48 RG 2 w ' +
      path + '\n' + colors[key] + ' rg 46 7 54 20 re f Q\n'));
  }
  if (type !== 'Widget') return d({ N: phase('N') });
  const pair = key => d({ Yes: phase(key), Off: phase('Off') });
  return d({ N: pair('N'), R: pair('R'), D: pair('D') });
}

export function annotationAtlas() {
  const { add, pages, sheets, resources, finish } = book('2.0', 3);
  const witness = add(stream('Synthetic annotation witness\n', { Type: n('EmbeddedFile'), Subtype: n('text/plain') }));
  const file = add(linkedFile('annotation-witness.txt', witness));
  const popup = d({ Type: n('Annot'), Subtype: n('Popup') }), window = add(popup);
  const fields = [];

  function annotation(type, x, y) {
    const vertices = [x + 4, y + 5, x + 35, y + 28, x + 80, y + 21];
    if (['Highlight', 'Underline', 'Squiggly', 'StrikeOut', 'Redact'].includes(type))
      return { QuadPoints: [x, y + 34, x + 108, y + 34, x, y, x + 108, y] };
    return {
      Text: { Name: n('Note') }, Link: { Border: [0, 0, 1], H: n('P'), Dest: [pages[1], n('Fit')] },
      FreeText: { DA: '/F1 12 Tf 0 g' }, Line: { L: vertices.slice(0, 4) }, Polygon: { Vertices: [...vertices, x + 98, y + 4] },
      PolyLine: { Vertices: vertices }, Stamp: { Name: n('Approved'), Popup: window }, Caret: { Sy: n('P') },
      Ink: { InkList: [vertices] }, FileAttachment: { FS: file, Name: n('Paperclip') },
      Widget: { FT: n('Btn'), T: 'reviewed', V: n('Yes'), AS: n('Yes'), H: n('P') },
    }[type];
  }
  function sheet(index, heading, rows) {
    const body = ['0.13 0.24 0.42 rg 0 687 612 105 re f', '1 1 1 rg', text(43, 738, 25, heading),
      text(43, 712, 11, 'Native PDF appearance and visibility witnesses')];
    const items = rows.map((row, i) => {
      const [type, label = type, flags = 4, extra] = Array.isArray(row) ? row : [row];
      const x = i < 6 ? 45 : 331, y = 605 - i % 6 * 82;
      body.push('0.14 0.22 0.37 rg', text(x, y + 45, 13, label), '0.94 0.95 0.97 rg ' + x + ' ' + y + ' 108 34 re f');
      if (type === 'Popup') return window;
      const pointer = add(d({
        Type: n('Annot'), Subtype: n(type), Rect: [x, y, x + 108, y + 34], F: flags, Contents: label, NM: label,
        P: pages[index], ...annotation(type, x, y), AP: appearance(add, type), ...extra,
      }));
      if (type === 'Widget') fields.push(pointer);
      if (type === 'Stamp') Object.assign(popup.entries, {
        Parent: pointer, Rect: [45, 359, 153, 393], P: pages[index], Open: false, NM: 'Popup',
      });
      return pointer;
    });
    Object.assign(sheets[index].entries, {
      MediaBox: mediaBox, Resources: resources, Annots: items, Contents: add(stream(body.join('\n') + '\n')),
    });
  }
  sheet(0, 'Standard annotations / shapes', Object.keys(paths).slice(0, 12));
  sheet(1, 'Standard annotations / state', ['Stamp', 'Caret', 'Ink', 'Popup', 'FileAttachment', 'Widget', 'Redact']);
  sheet(2, 'Annotation visibility controls', [
    ['Text', 'Known Invisible flag', 5], ['HarborVendor', 'Unknown Visible fallback', 4],
    ['HarborVendor', 'Unknown Invisible flag', 5], ['Square', 'Hidden', 6],
    ['Square', 'Print only', 36], ['Square', 'Screen only', 0],
    ['Widget', 'Unresolved appearance state', 4, { FT: n('Sig'), T: 'unknown-state', V: null, AS: n('Missing') }],
  ]);
  return finish({ AcroForm: d({ Fields: fields, DR: resources }) });
}

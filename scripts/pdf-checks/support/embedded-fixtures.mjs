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
import { deflateSync } from 'node:zlib';
import { sha } from './runtime.mjs';

const { createPdfFile, writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfRef: ref, pdfName: n, pdfDict: d, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const stream = (bytes, fields) => pdfStream(Buffer.from(bytes), fields);
const objects = values => values.map((value, i) => ({ value, ref: ref(i + 1) }));
const store = (payload, type) => stream(payload, {
  Type: n('EmbeddedFile'), Subtype: n(type), Params: d({ Size: payload.length }),
});
const spec = (name, data) => d({ Type: n('Filespec'), F: name, UF: name, EF: d({ F: data, UF: data }) });

export const labels = ['Survey volume / page pointer', 'Survey volume / named pointer', 'Return from survey volume'];
export const blue = [18, 75, 146], green = [26, 111, 82];

function volume(sheets, prepare) {
  const catalog = d({ Type: n('Catalog'), Pages: ref(2) });
  const pages = sheets.map(() => d({ Type: n('Page'), Parent: ref(2) }));
  const values = [catalog, d({ Type: n('Pages'), Count: pages.length, Kids: pages.map((_, i) => ref(3 + i)) }), ...pages];
  const add = value => ref(values.push(value));
  const font = add(d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding') }));
  const destination = (key, index) => d({ Dests: add(d({ Names: [key, [ref(index + 3), n('Fit')]] })) });
  const embedded = (name, bytes) => add(spec(name, add(store(bytes, 'application/pdf'))));
  function annotation(kind, rect, fields) {
    const [x, y, x2, y2] = rect, w = x2 - x, h = y2 - y;
    const view = add(stream('0.18 .37 .61 RG 1 w 1 1 ' + (w - 2) + ' ' + (h - 2) + ' re S', {
      Type: n('XObject'), Subtype: n('Form'), BBox: [0, 0, w, h], Resources: d({}),
    }));
    return add(d({ Type: n('Annot'), Subtype: n(kind), P: ref(3), Rect: rect, F: 4, AP: d({ N: view }), ...fields }));
  }
  const { names, links } = prepare({ add, destination, embedded, annotation });
  catalog.entries.Names = names;
  const text = (label, x, y, size) => 'BT /F ' + size + ' Tf ' + x + ' ' + y + ' Td (' + label + ') Tj ET';
  sheets.forEach(([title, caption, rgb, buttons = []], i) => {
    const body = [
      '1 g 0 0 360 230 re f', rgb.map(v => v / 255).join(' ') + ' rg 0 165 360 65 re f', '1 g',
      text(title, 22, 194, 20), '0.07 .13 .19 rg', text(caption, 22, 143, 11),
      ...buttons.map((item, j) => text(item, 32, 111 - 29 * j, 12)),
    ].join('\n');
    Object.assign(pages[i].entries, {
      MediaBox: [0, 0, 360, 230], Resources: d({ Font: d({ F: font }) }), Contents: add(stream(body)),
      ...(i === 0 && links && { Annots: links }),
    });
  });
  const info = add(d({ Title: sheets[0][0] }));
  return createPdfFile(objects(values), ref(1), info, '1.7');
}

export function navigation() {
  const leaf = volume([
    ['Calibration sheet', 'Reference equipment and inspection history', green],
    ['Calibrated gate results', 'Survey verification and two benchmark points', blue],
  ], ({ destination }) => ({ names: destination('benchmarks', 1) }));
  const middle = volume([['Survey volume', 'Calibration sheet is attached here.', green]],
    ({ destination, annotation, embedded }) => ({
      names: destination('evidence', 0),
      links: [annotation('FileAttachment', [25, 85, 49, 109], {
        NM: 'calibration-sheet', Contents: 'Calibration sheet', FS: embedded('calibration.pdf', leaf), Name: n('Paperclip'),
      })],
    }));
  const root = volume([
    ['North pier review dossier', 'Follow the embedded reference links in this dossier.', [159, 91, 34], labels],
    ['Harbor operations', 'Sign-off remains in the current document.', green],
  ], ({ add, embedded, annotation }) => {
    const file = 'survey-volume.pdf', pointer = embedded(file, middle);
    const names = d({ EmbeddedFiles: add(d({ Names: [file, pointer] })) });
    const targets = [{ R: n('C'), P: 0, A: 0 }, { R: n('C'), P: 'evidence', A: 'calibration-sheet' }, { R: n('P') }];
    const links = targets.map((target, i) => annotation('Link', [25, 103 - 29 * i, 286, 124 - 29 * i], {
      NM: 'route-' + i, Contents: labels[i], A: d({
        Type: n('Action'), S: n('GoToE'), NewWindow: false, D: i === 1 ? 'benchmarks' : [1, n('Fit')],
        T: d({ R: n('C'), N: file, T: add(d(target)) }),
      }),
    }));
    return { names, links };
  });
  return { root, leaf, middle };
}

export const title = 'Harbor calibration graphic';
export const unused = '1 0 1 rg 0 0 160 80 re f';

export function tagged() {
  const columns = 32;
  const background = '/Artifact BMC\n.96 .97 .99 rg 0 0 340 205 re f\n';
  const paint = '.09 .28 .62 rg 0 0 160 80 re f\n.94 .46 .13 rg 16 20 128 25 re f\n.94 .96 .98 rg 76 10 12 60 re f\n';
  const plain = Buffer.from(paint.padEnd(columns * Math.ceil(paint.length / columns)));
  const predicted = [];
  for (let i = 0; i < plain.length; i++) {
    if (i % columns === 0) predicted.push(2);
    predicted.push(plain[i] - (plain[i - columns] ?? 0));
  }
  const form = ref(9), figure = ref(6), filespec = ref(8), resource = ref(7);
  const page = { Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 340, 205] };
  const values = [
    d({ Type: n('Catalog'), Pages: ref(2), Lang: 'en-US', StructTreeRoot: ref(5), MarkInfo: d({ Marked: true }) }),
    d({ Type: n('Pages'), Kids: [ref(3), ref(4)], Count: 2 }),
    d({ ...page, Resources: d({ XObject: d({ Cal: form }) }), Contents: ref(10) }),
    d({ ...page, Resources: d({}), Contents: ref(11) }),
    d({ Type: n('StructTreeRoot'), K: [figure], ParentTree: ref(12), ParentTreeNextKey: 5 }),
    d({ Type: n('StructElem'), S: n('Figure'), P: ref(5), Pg: ref(3), Alt: title,
      K: d({ Type: n('OBJR'), Pg: ref(3), Obj: form }) }),
    store(deflateSync(Buffer.from(predicted)), 'application/octet-stream'),
    spec('calibration-operators.bin', resource),
    stream(unused, { Type: n('XObject'), Subtype: n('Form'), FormType: 1, BBox: [0, 0, 160, 80], Resources: d({}),
      F: filespec, FFilter: n('FlateDecode'), FDecodeParms: d({ Predictor: 12, Colors: 1, BitsPerComponent: 8, Columns: columns }),
      StructParent: 4 }),
    stream(background + 'EMC\nq 1 0 0 1 86 65 cm /Cal Do Q\n'),
    stream(background + 'q 1 0 0 1 86 65 cm\n' + paint + 'Q\nEMC\n'),
    d({ Nums: [4, figure] }),
  ];
  const id = { kind: 'hex-bytes', data: Buffer.from(sha(plain).slice(0, 32), 'hex') };
  return { bytes: writePdfWithFullCrossReference(objects(values), { Root: ref(1), ID: [id, id] }, '2.0'),
    refs: { form, figure, resource, filespec } };
}

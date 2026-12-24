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
import { engine } from './runtime.mjs';

const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfRef: ref, pdfName: n, pdfDict: d, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const typed = (type, fields) => d({ Type: n(type), ...fields });
const field = (subtype, name, order, editable = true, visible) => typed('CollectionField', {
  Subtype: n(subtype), N: name, O: order, E: editable, ...(visible !== undefined && { V: visible }),
});
const csv = (data, ModDate) => pdfStream(Buffer.from(data), {
  Type: n('EmbeddedFile'), Subtype: n('text/csv'), Params: d({ Size: Buffer.byteLength(data), ...(ModDate && { ModDate }) }),
});

function thumbnail(Width, Height, left, top, bottom = top) {
  const data = Buffer.alloc(Width * Height * 3);
  for (let y = 0; y < Height; y++) {
    for (let x = 0; x < Width; x++) {
      const color = x < Width / 2 ? left : y < Height / 2 ? top : bottom;
      data.set(color, 3 * (y * Width + x));
    }
  }
  return pdfStream(deflateSync(data), { Type: n('XObject'), Subtype: n('Image'), Width, Height,
    ColorSpace: n('DeviceRGB'), BitsPerComponent: 8, Filter: n('FlateDecode') });
}

function document(catalog, size, contents, objects) {
  const values = [
    typed('Catalog', { Pages: ref(2), ...catalog }),
    typed('Pages', { Count: 1, Kids: [ref(3)] }),
    typed('Page', { Parent: ref(2), MediaBox: [0, 0, ...size], Resources: d({}), Contents: ref(4) }),
    pdfStream(Buffer.from(contents)), ...objects,
  ];
  return createPdfFile(values.map((value, i) => ({ ref: ref(i + 1), value })), ref(1), undefined, '2.0');
}

export function associatedFiles() {
  const file = (F, payload) => typed('Filespec', {
    F, UF: F, AFRelationship: n('Data'), EF: d({ F: payload, UF: payload }), CI: ref(9), Thumb: ref(10),
  });
  const a = 'berth-a.csv', b = 'berth-b.csv', modified = 'D:20251006090000Z';
  return document({ AF: [ref(5), ref(6)], Names: d({ EmbeddedFiles: ref(11) }), Collection: ref(12) }, [240, 140],
    '0.13 0.28 0.47 rg 20 24 96 92 re f\n0.93 0.65 0.24 rg 116 24 104 46 re f\n', [
      file(a, ref(7)), file(b, ref(8)), csv('station,reading\nA,6\n', modified), csv('station,reading\nB,9\n', modified),
      typed('CollectionItem', { Station: 'South berth', Priority: 6, Inspected: 'D:20251006', Serial: 'Station 17',
        Lot: typed('CollectionSubitem', { D: '4', P: 'B-' }), Internal: 'draft' }),
      thumbnail(40, 24, [33, 71, 121], [238, 165, 61], [231, 242, 251]),
      d({ Names: [a, ref(5), b, ref(6)] }),
      typed('Collection', { Schema: ref(13), D: a, View: n('D') }),
      typed('CollectionSchema', {
        Station: field('S', 'Station', 0, true, true), Priority: field('N', 'Priority', 1, true, true),
        Inspected: field('D', 'Inspected', 2, true, true), Serial: field('S', 'Serial number', 3, false, true),
        Lot: field('S', 'Lot', 4, true, true), Internal: field('S', 'Internal', 5, true, false),
      }),
    ]);
}

export function folderTree() {
  const item = (Team, Reading) => typed('CollectionItem', { Team, Reading, Private: 'ignored' });
  const file = 'soundings.csv', key = '<1>' + file;
  return document({ Names: d({ EmbeddedFiles: ref(5) }), Collection: ref(8) }, [224, 128],
    '0.05 0.43 0.37 rg 20 24 96 80 re f\n0.80 0.57 0.18 rg 116 24 80 38 re f\n', [
      d({ Names: [key, ref(6)] }),
      typed('Filespec', { F: file, UF: file, EF: d({ F: ref(7), UF: ref(7) }), Thumb: ref(15) }),
      csv('channel,depth\n1,7\n'),
      typed('Collection', { View: n('C'), Navigator: ref(9), Folders: ref(10), Schema: ref(14), D: key }),
      typed('Navigator', { Layout: n('Tree') }),
      typed('Folder', { ID: 0, Name: 'Harbor survey', Child: ref(11), Free: [3, 2147483647] }),
      typed('Folder', { ID: 1, Name: 'Near channel', Parent: ref(10), Next: ref(12), CI: ref(13), Thumb: ref(15) }),
      typed('Folder', { ID: 2, Name: 'Far channel', Parent: ref(10), CI: item('Crew two', 12), Thumb: ref(15) }),
      item('Crew one', 7),
      typed('CollectionSchema', {
        Team: field('S', 'Survey team', 0), Reading: field('N', 'Readings', 1), Private: field('S', 'Private', 2, true, false),
      }),
      thumbnail(32, 16, [12, 110, 95], [205, 146, 47]),
    ]);
}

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

const { pdfRef: ref, pdfDict: d, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { writePdfWithFullCrossReference: emit } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');

export function intakeForm(role) {
  const destination = role === 'destination';
  const color = destination ? '0.15 0.30 0.49' : '0.20 0.48 0.24';
  const fill = destination ? '0.86 0.94 0.99' : '0.89 0.97 0.86';
  const prefix = destination ? 'ORIGINAL' : 'IMPORT';
  const Resources = d({ Font: d({ F1: ref(5) }) });
  const appearance = (text, width, height) => {
    const code = 'q ' + fill + ' rg 0 0 ' + width + ' ' + height + ' re f ' + color + ' RG 1 w .5 .5 '
      + (width - 1) + ' ' + (height - 1) + ' re S ' + color + ' rg BT /F1 14 Tf 8 9 Td (' + text + ') Tj ET Q';
    return pdfStream(Buffer.from(code), { Type: n('XObject'), Subtype: n('Form'), BBox: [0, 0, width, height], Resources });
  };
  const Type = n('Annot'), Subtype = n('Widget'), P = ref(3);
  const groups = destination ? [prefix, 'RESERVED'] : [prefix];
  const Fields = [], CO = [], Annots = [], controls = [];
  for (const [i, label] of groups.entries()) {
    const number = 6 + i * 4, y = 472 - i * 80;
    const parent = ref(number), child = ref(number + 1), widget = ref(number + 3);
    const V = label + '-CODE';
    Fields.push(parent);
    CO.push(child);
    Annots.push(widget);
    controls.push(
      d({ T: i ? 'Intake (2)' : 'Intake', Kids: [child] }),
      d({ FT: n('Tx'), T: 'Code', Parent: parent, Kids: [widget], V, DV: label + '-DEFAULT' }),
      appearance(V, 264, 33),
      d({ Type, Subtype, Parent: child, P, F: 4, Rect: [44, y, 308, y + 33], AP: d({ N: ref(number + 2) }) }),
    );
  }
  const action = 6 + controls.length;
  Fields.push(ref(action + 2));
  Annots.push(ref(action + 2));
  const code = color + ' rg 0 575 480 89 re f 1 1 1 rg BT /F1 24 Tf 44 618 Td (' + prefix + ' INTAKE FORM) Tj ET';
  const values = [
    d({ Type: n('Catalog'), Pages: ref(2), AcroForm: ref(4) }),
    d({ Type: n('Pages'), Kids: [P], Count: 1 }),
    d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 480, 664], Resources, Contents: ref(action + 3), Annots }),
    d({ Fields, CO, DR: Resources, DA: '/F1 ' + (destination ? 12 : 14) + ' Tf ' + color + ' rg', Q: destination ? 0 : 1 }),
    d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n(destination ? 'Helvetica' : 'Courier'), Encoding: n('WinAnsiEncoding') }),
    ...controls, d({ S: n('ResetForm'), Fields: ['Intake.Code'], Flags: 0 }), appearance('Reset intake code', 173, 31),
    d({ FT: n('Btn'), Ff: 65536, T: 'ClearCode', Type, Subtype, Rect: [44, 315, 217, 346], P,
      A: ref(action), F: 4, AP: d({ N: ref(action + 1) }) }),
    pdfStream(Buffer.from(code), {}),
  ];
  return emit(values.map((value, i) => ({ ref: ref(i + 1), value })), { Size: values.length + 1, Root: ref(1) }, '1.7');
}

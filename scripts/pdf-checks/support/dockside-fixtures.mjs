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
const { pdfRef: ref, pdfDict: d, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { pdfHelveticaWinAnsiWidths } = await engine('font/pdfFontMetrics');
const { pdfPredefinedEncodingNames } = await engine('font/pdfStandardEncodingTables');
const Widths = pdfHelveticaWinAnsiWidths(pdfPredefinedEncodingNames.WinAnsiEncoding).slice(0, 95);
const stamp = 'D:20261203153500Z';
const text = (label, x, y, size = 12, color = '.13 .25 .36') =>
  color + ' rg BT /Body ' + size + ' Tf ' + x + ' ' + y + ' Td (' + label + ') Tj ET';
const action = (kind, fields) => d({ Type: n('Action'), S: n(kind), ...fields });
const hide = (T, H, Next) => action('Hide', { T, H, ...(Next && { Next }) });
const appearance = N => d({ N });
const DA = '/Body 12 Tf 0 g';
const reset = 'Reset vessel call sign';

function document(title, version, count) {
  const pages = Array.from({ length: count }, (_, i) => ref(5 + i));
  const values = [
    null, d({ Type: n('Pages'), Count: count, Kids: pages }),
    d({ Type: n('FontDescriptor'), FontName: n('Helvetica'), Flags: 32, FontBBox: [-166, -225, 1000, 931],
      ItalicAngle: 0, Ascent: 718, Descent: -207, CapHeight: 718, StemV: 88 }),
    d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding'), FontDescriptor: ref(3),
      FirstChar: 32, LastChar: 126, Widths }), ...pages.map(() => null),
  ];
  const add = value => ref(values.push(value));
  const stream = (body, fields = {}) => add(pdfStream(Buffer.from(body), fields));
  const font = { Font: d({ Body: ref(4) }) };
  const panel = (w, h, label, color) => {
    const content = [color + ' rg 0 0 ' + w + ' ' + h + ' re f'];
    if (label) content.push(text(label, 8, Math.round(h / 2) - 4, 12, '1 1 1'));
    return stream(content.join('\n') + '\n', {
      Type: n('XObject'), Subtype: n('Form'), FormType: 1, BBox: [0, 0, w, h], Resources: d(font),
    });
  };
  function sheet(i, lines, fields, heading = title, resources) {
    const content = ['1 1 1 rg 0 0 528 338 re f', '.07 .16 .26 rg 0 277 528 61 re f',
      text(heading, 26, 303, 22, '1 1 1'), ...lines, text('Dockside inspection records', 27, 18, 9),
      text('Page ' + (i + 1), 457, 18, 9), ''];
    values[4 + i] = d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 528, 338],
      Resources: d({ ...font, ...resources }), Contents: stream(content.join('\n')), ...fields });
  }
  function finish(fields) {
    values[0] = d({ Type: n('Catalog'), Pages: ref(2), ...fields });
    const info = add(d({ Title: title, Producer: 'mokrew synthetic PDF conformance specimen', CreationDate: stamp }));
    return createPdfFile(values.map((value, i) => ({ value, ref: ref(i + 1) })), ref(1), info, version);
  }
  const fill = (ptr, fields) => { values[ptr.objectNumber - 1] = d(fields) };
  return { add, fill, panel, sheet, finish, pages, font };
}

function inspection(direct) {
  const { add, fill, panel, sheet, finish, pages, font } = document('Inspection form and review actions', '1.7', 2);
  const [start] = pages;
  const [group, call, departure, verified, shift, button, help] = Array.from({ length: 7 }, () => add(null));
  const widget = (P, Parent, Rect, fields) => add(d({ Type: n('Annot'), Subtype: n('Widget'), P, F: 4, Parent, Rect, ...fields }));
  const label = 'Use the vessel call sign';
  fill(help, { Type: n('Annot'), Subtype: n('FreeText'), P: start, Rect: [286, 208, 483, 238],
    F: 4, NM: 'inspector-control-help', Contents: label, DA, AP: appearance(panel(197, 30, label, '.20 .39 .57')) });
  const fields = pages.map((page, i) => {
    const y = i ? 198 : 208;
    return widget(page, call, [40, y, 249, y + 30], { AP: appearance(panel(209, 30, 'UNSET-17', '.35 .32 .48')),
      MK: d({ BG: [.92, .94, .97], BC: [.43, .49, .61] }), BS: d({ W: 1, S: n('S') }) });
  });
  fill(call, { FT: n('Tx'), Parent: group, Kids: fields, T: 'CallSign', TU: 'Vessel call sign', TM: 'vesselCallSign',
    V: 'UNSET-17', DV: 'ECHO-52', DA, MaxLen: 18 });
  const gate = widget(start, departure, [40, 145, 249, 175], { AP: appearance(panel(209, 30, 'North gate', '.13 .43 .54')) });
  fill(departure, { FT: n('Ch'), Parent: group, Kids: [gate], T: 'Departure', TU: 'Departing gate', TM: 'departureGate',
    Ff: 1 << 17, V: 'north', DV: 'east', Opt: [['north', 'North gate'], ['east', 'East gate']], DA });
  const Off = panel(32, 25, '', '.36 .43 .49'), Yes = panel(32, 25, 'X', '.10 .54 .41');
  const check = widget(start, verified, [40, 84, 72, 109], { AS: n('Yes'), AP: appearance(d({ Off, Yes })) });
  fill(verified, { FT: n('Btn'), Parent: group, Kids: [check], T: 'Verified', TU: 'Supervisor verified', TM: 'supervisorVerified',
    V: n('Yes'), DV: n('Off') });
  const shifts = ['Day', 'Night'].map((name, i) => widget(start, shift, [291 + i * 100, 146, 323 + i * 100, 171],
    { AS: n(i ? 'Off' : 'Day'), AP: appearance(d({ [name]: Yes, Off })) }));
  fill(shift, { FT: n('Btn'), Ff: 1 << 15, Parent: group, Kids: shifts, T: 'Shift', TU: 'Inspection watch', TM: 'inspectionWatch',
    V: n('Day'), DV: n('Night') });
  const [N, R, D] = ['.10 .38 .69', '.17 .55 .72', '.60 .27 .16'].map(color => panel(197, 33, reset, color));
  const show = hide(help, false), close = hide(help, true);
  const trigger = widget(start, button, [286, 75, 483, 108], {
    NM: 'inspection-reset', AP: d({ N, R, D }), MK: d({ CA: reset }),
    A: action('ResetForm', { Fields: [call], Flags: 0, Next: [hide(help, false, close), close] }),
    AA: d({ E: show, X: close, D: show, U: close, PO: close, PC: close, PV: show }),
  });
  fill(button, { FT: n('Btn'), Ff: 1 << 16, Parent: group, Kids: [trigger], T: 'Reset', TU: reset, TM: 'resetVesselCallSign' });
  fill(group, { T: 'Inspection', TU: 'Harbor inspection report', TM: 'inspectionReport', Ff: 0,
    Kids: [call, departure, verified, shift, button] });
  const form = d({ Fields: [group], DR: d(font), DA });
  const AcroForm = direct ? form : add(form);
  sheet(0, [
    text('Vessel call sign', 40, 249), text('Departing gate', 40, 183), text('Inspection watch', 286, 183),
    text('Day', 328, 152), text('Night', 428, 152), text('Supervisor verified', 83, 91),
    text('Reset changes the call sign on both pages.', 40, 48),
  ], { Annots: [fields[0], gate, check, ...shifts, help, trigger] });
  sheet(1, [text('The same terminal field has a second widget on this page.', 40, 244), text('Vessel call sign', 40, 235)],
    { Annots: [fields[1]] }, 'Second copy of the call sign');
  return finish({ AcroForm, AA: d({ DC: action('JavaScript', { JS: 'this.resetForm(["Inspection.CallSign"]);' }) }) });
}

function annex() {
  const { sheet, finish } = document('Pier annex', '1.7', 1);
  sheet(0, [text('Pier annex local destination', 40, 239), '.18 .56 .43 rg 40 91 448 96 re f']);
  return finish();
}

function navigation() {
  const { add, fill, panel, sheet, finish, pages: [P, target] } = document('Review navigation chain', '2.0', 2);
  const group = add(d({ Type: n('OCG'), Name: 'Survey markings' })), screen = add(null), tip = add(null);
  const hidden = hide(tip, true), visible = hide(tip, false);
  const toggle = action('SetOCGState', { State: [n('Toggle'), group], Next: hidden });
  const transition = action('Trans', { Trans: d({ S: n('Dissolve'), D: .3 }), Next: toggle });
  const jump = { D: [target, n('Fit')] };
  const peer = { F: 'pdf-pier-annex-v17.pdf', D: [0, n('Fit')], NewWindow: true };
  const base = kind => ({ Type: n('Annot'), Subtype: n(kind), P, F: 4 });
  const links = [
    [36, 194, 'Activate review sequence', action('GoTo', { ...jump, Next: [transition, visible] })],
    [279, 194, 'Open the local pier annex', action('GoToR', { ...peer, Next: hidden })],
    [279, 144, 'Resolve the annex document', action('GoToE', { ...peer, Next: visible })],
  ].map(([x, y, Contents, A]) => add(d({ ...base('Link'), Contents, Rect: [x, y, x + 199, y + 32], A,
    Border: [0, 0, 0], AP: appearance(panel(199, 32, Contents, '.16 .44 .64')) })));
  fill(tip, { ...base('FreeText'), Rect: [36, 88, 235, 117], Contents: 'Review actions remain inspectable', DA,
    AP: appearance(panel(199, 29, 'Review actions remain visible', '.25 .43 .52')) });
  const T = 'Review screen events', C = [.23, .48, .42];
  const idle = color => d({ Idle: panel(199, 32, T, color) });
  const normal = idle('.23 .48 .42');
  fill(screen, { ...base('Screen'), Rect: [36, 144, 235, 176], NM: 'review-trigger-screen', M: stamp, T, AS: n('Idle'),
    C, Lang: 'en', MK: d({ BC: C, BG: [.93, .95, .95] }), Border: [0, 0, 0],
    AP: d({ N: normal, R: normal, D: idle('.59 .30 .18') }), A: action('GoTo', jump),
    AA: d({ E: visible, X: hidden, D: visible, U: hidden, PO: hidden, PC: hidden, PI: hidden }) });
  sheet(0, [text('Local page jump, transitions and optional-content state', 36, 248),
    text('Peer document actions refer to the supplied annex.', 36, 55)], { Annots: [...links, screen, tip] });
  sheet(1, [text('The navigation sequence points to this local page.', 36, 230),
    '.91 .95 .97 rg 36 72 438 115 re f', '/OC /Survey BDC .83 .29 .16 rg 54 92 402 72 re f EMC',
    text('Survey markings can be switched off independently.', 36, 53)], {}, 'Review destination', { Properties: d({ Survey: group }) });
  return finish({ OCProperties: d({ OCGs: [group], D: d({ Name: 'Survey layers', BaseState: n('ON'), Order: [group] }) }) });
}

export function dockside(record) {
  if (record.formStorage) return inspection(record.formStorage === 'dict');
  return record.companion ? navigation() : annex();
}

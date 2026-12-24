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
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { canvas as surfaceKit, environmentBonds } from './support/raster.mjs';
import { installed, tree, packageFile } from '../document-check.mjs';
import { engine, out as output, sample as fixture, sha as digest } from './support/runtime.mjs';
import { archive } from './support/arlington-fixtures.mjs';

const { createCanvas, DOMMatrix, Image, loadImage } = surfaceKit;
const directory = archive('arlington-form-variants', 'form-variants-source.json', 'pdf20-harbor-form-variants.pdf', 'pdf13-harbor-signature-defaults.pdf');
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { extractPdfAcroFormFields } = await engine('document/pdfAcroformStructure');
const { createPdf2DocumentSession } = await engine('editing/pdfDocumentSession');
const { createPdfPreviewDocumentSource } = await engine('pdfEngine');
const { pdfHelveticaWinAnsiWidths } = await engine('font/pdfFontMetrics');
const { pdfPredefinedEncodingNames } = await engine('font/pdfStandardEncodingTables');
const { encodePdfTextStringHex } = await installed('document/dist/pdf/syntax/pdfTextString.js');

const file = 'pdf20-harbor-form-variants.pdf';
const source = join(directory, file);
const historicalFile = 'pdf13-harbor-signature-defaults.pdf';
const historicalSource = join(directory, historicalFile);
const roster = join(directory, 'form-variants-source.json');
const name = value => ({ kind:'name', value });
const dict = entries => ({ kind:'dict', entries });
const ref = objectNumber => ({ kind:'ref', objectNumber, generationNumber:0 });
const stream = (data, entries = {}) => ({ kind:'stream', dict:dict(entries), data:Buffer.from(data) });
const sha = digest;
const encoded = value => Buffer.from(encodePdfTextStringHex(value), 'hex').toString('latin1');
const ink = '.12 .22 .30';
const paper = '.94 .96 .97';
const teal = '.10 .47 .43';
const blue = '.15 .34 .62';
const amber = '.71 .34 .12';
const normalCaption = 'Check dispatch';
const rolloverCaption = 'Ready to check';
const pressedCaption = 'Checking dispatch';
const checkExport = '完成';
const radioExport = '北门';
const choices = [['SB', 'South basin'], ['WB', 'West basin'], ['IP', 'Intake pier'], ['NG', 'North gate'], ['EB', 'East berth']];
const signatureDefaults = {
  Filter:name('Adobe.PPKLite'),Location:'Main dispatch office',Reason:'Harbor dispatch sign-off',
};
const widths = pdfHelveticaWinAnsiWidths(pdfPredefinedEncodingNames.WinAnsiEncoding);
const measure = (value, size) => [...value].reduce((total, char) => total + widths[char.charCodeAt(0) - 32], 0) * size / 1000;
const text = (value, x, y, size = 12, fill = ink) =>
  `${fill} rg BT /Body ${size} Tf ${x} ${y} Td (${value.replace(/[\\()]/gu, '\\$&')}) Tj ET`;
const block = (x, y, width, height, fill) => `${fill} rg ${x} ${y} ${width} ${height} re f`;
const validation = () => dict({ V:dict({ Type:name('Action'), S:name('JavaScript'), JS:'event.rc = true;' }) });

// Preserve only the recorded producer label so the two archived documents can be rebuilt byte for byte.
const provenance = parsePdfDocumentModel(readFileSync(source));
const producer = provenance.resolve(provenance.trailer.entries.Info).entries.Producer;
assert.match(producer, / PDF fixture$/u);
function generate() {
  const objects = [];
  const add = value => {
    const reference = ref(objects.length + 1);
    objects.push({ ref:reference, value });
    return reference;
  };
  const set = (reference, value) => { objects[reference.objectNumber - 1].value = dict(value); };
  const root = add(null);
  const pages = add(null);
  const descriptor = add(dict({ Type:name('FontDescriptor'), FontName:name('Helvetica'), Flags:32,
    FontBBox:[-166,-225,1000,931], ItalicAngle:0, Ascent:718, Descent:-207, CapHeight:718, StemV:88 }));
  const font = add(dict({ Type:name('Font'), Subtype:name('Type1'), BaseFont:name('Helvetica'),
    Encoding:name('WinAnsiEncoding'), FontDescriptor:descriptor, FirstChar:32, LastChar:255, Widths:widths }));
  const resources = dict({ Font:dict({ Body:font }) });
  const [controls, selection, dispatch] = [add(null), add(null), add(null)];
  const group = add(null);
  const checkbox = add(null);
  const radio = add(null);
  const choice = add(null);
  const textField = add(null);
  const signature = add(null);
  const push = add(null);
  const defaultAppearance = '/Body 12 Tf ' + ink + ' rg';

  function appearance(width, height, operators) {
    const contents = ['q', ...operators, 'Q', ''].join('\n');
    return add(stream(contents, { Type:name('XObject'), Subtype:name('Form'), FormType:1,
      BBox:[0,0,width,height], Resources:resources }));
  }

  function widget(page, rectangle, values) {
    return { Type:name('Annot'), Subtype:name('Widget'), P:page, Rect:rectangle, F:4, ...values };
  }

  const boxOff = appearance(24,24,[block(0,0,24,24,paper), `${ink} RG 1 w .5 .5 23 23 re S`]);
  const boxOn = appearance(24,24,[block(0,0,24,24,teal),'1 1 1 RG 2.7 w 1 J 1 j 6 12 m 10 8 l 18 17 l S']);
  const radOff = appearance(24,24,[block(0,0,24,24,paper), `${ink} RG 1 w .5 .5 23 23 re S`]);
  const radOn = appearance(24,24,[block(0,0,24,24,blue),
    '1 1 1 rg 17 12 m 17 14.761 14.761 17 12 17 c 9.239 17 7 14.761 7 12 c 7 9.239 9.239 7 12 7 c 14.761 7 17 9.239 17 12 c f']);
  function toggle(parent, page, x, y, index, current, on, off) {
    return add(dict(widget(page, [x,y,x+24,y+24], { Parent:parent, AS:name(index === current ? String(index) : 'Off'),
      AP:dict({ N:dict({ Off:off, [index]:on }) }) })));
  }
  const firstCheck = toggle(checkbox, controls, 42,211,0,0,boxOn,boxOff);
  const secondCheck = toggle(checkbox, controls, 280,211,1,0,boxOn,boxOff);
  set(checkbox, { FT:name('Btn'), T:'Verified', Parent:group, Kids:[firstCheck,secondCheck], AA:validation(),
    Opt:[encoded(checkExport),encoded(checkExport)], V:name('0'), DV:name('0') });
  const firstRadio = toggle(radio, controls, 42,118,0,1,radOn,radOff);
  const secondRadio = toggle(radio, controls, 280,118,1,1,radOn,radOff);
  set(radio, { FT:name('Btn'), Ff:1<<15, T:'Gate', Parent:group, Kids:[firstRadio,secondRadio], AA:validation(),
    Opt:[encoded(radioExport),encoded(radioExport)], V:name('1'), DV:name('1') });
  set(group, { T:'Inspection', TU:'Harbor inspection', Kids:[checkbox,radio,choice,textField,signature,push], AA:validation() });

  const topIndex = 2;
  const selectedChoice = 'NG';
  const listWidth = 265;
  const listHeight = 87;
  const listAppearance = [
    block(0,0,listWidth,listHeight,paper), `${ink} RG 1 w .5 .5 264 86 re S`,
    '/Tx BMC', ...choices.slice(topIndex).flatMap(([value, display], index) => {
      const baseline = 65 - index * 26;
      const selected = value === selectedChoice;
      return [
        ...(selected ? [block(2, baseline-6, listWidth-4, 23, blue)] : []),
        text(display, listWidth-11-measure(display,12), baseline, 12, selected ? '1 1 1' : ink),
      ];
    }), 'EMC',
  ];
  set(choice, widget(selection,[42,147,42+listWidth,147+listHeight],{
    FT:name('Ch'), Parent:group, T:'Destination', TU:'Dispatch destination', TM:'dispatch_destination',
    DA:defaultAppearance, Q:2, TI:topIndex, Opt:choices, V:selectedChoice, DV:'IP',
    AP:dict({ N:appearance(listWidth,listHeight,listAppearance) }),
  }));

  const fieldWidth = 310;
  const fieldHeight = 32;
  const textChrome = `${ink} RG 1 w [3 2] 0 d 2.5 .5 m 307.5 .5 l 308.604569 .5 309.5 1.395431 309.5 2.5 c
    309.5 29.5 l 309.5 30.604569 308.604569 31.5 307.5 31.5 c 2.5 31.5 l
    1.395431 31.5 .5 30.604569 .5 29.5 c .5 2.5 l .5 1.395431 1.395431 .5 2.5 .5 c h S`;
  set(textField, widget(selection,[42,62,42+fieldWidth,62+fieldHeight],{
    FT:name('Tx'), Parent:group, T:'Vessel', TM:'vessel_call_sign', DA:defaultAppearance, V:'ECHO-52', DV:'ECHO-00',
    Border:[2,2,1,[3,2]], MK:dict({ BG:[.94,.96,.97], BC:[.12,.22,.30] }),
    AP:dict({ N:appearance(fieldWidth,fieldHeight,[block(0,0,fieldWidth,fieldHeight,paper),textChrome,text('ECHO-52',10,11)]) }),
  }));

  function caption(value, shade) {
    return appearance(222,38,[block(0,0,222,38,shade),text(value,(222-measure(value,12))/2,15,12,'1 1 1')]);
  }
  set(push, widget(dispatch,[42,184,264,222],{
    FT:name('Btn'), Ff:1<<16, Parent:group, T:'CheckDispatch', H:name('P'),
    MK:dict({ CA:normalCaption, RC:rolloverCaption, AC:pressedCaption, TP:0, BG:[.10,.47,.43] }),
    AP:dict({ N:caption(normalCaption,teal), R:caption(rolloverCaption,blue), D:caption(pressedCaption,amber) }),
  }));

  set(signature, widget(dispatch,[42,73,352,118],{
    FT:name('Sig'), Parent:group, T:'Approval', TU:'Dispatch supervisor approval', TM:'dispatch_supervisor',
    AA:validation(), AP:dict({ N:appearance(310,45,[block(0,0,310,45,paper), `${ink} RG .8 w .5 .5 309 44 re S`,
      text('Awaiting supervisor signature',11,17)]) }),
  }));

  function page(reference, title, subtitle, body, annotations, number) {
    const poster = [
      block(0,0,540,340,'1 1 1'), block(0,278,540,62,ink),
      text(title,42,306,22,'1 1 1'), text(subtitle,42,289,10,'1 1 1'),
      ...body, block(42,34,456,1,paper), text('Harbor operations / Dispatch worksheet',42,19,9),
      text(String(number),490,19,9),
    ];
    set(reference, { Type:name('Page'), Parent:pages, MediaBox:[0,0,540,340],
      Resources:resources, Contents:add(stream(poster.join('\n') + '\n')), Annots:annotations });
  }

  page(controls,'Inspection controls','Select the confirmed observations and the assigned gate.',[
    text('Inspection verification',42,244,15), text('Dockside copy',77,219), text('Operations copy',315,219),
    text('Gate assignment',42,151,15), text('Quay station',77,126), text('Control station',315,126),
    text('Each group shares an export label across its two positions.',42,58,11),
  ],[firstCheck,secondCheck,firstRadio,secondRadio],1);
  page(selection,'Dispatch details','Choose a destination and record the vessel call sign.',[
    text('Destination',42,244,15), text('Vessel call sign',42,106,15),
  ],[choice,textField],2);
  page(dispatch,'Supervisor approval','Review dispatch details before signing.',[
    text('Dispatch check',42,235,15), text('Signature',42,130,15),
  ],[push,signature],3);
  set(pages, { Type:name('Pages'), Kids:[controls,selection,dispatch], Count:3 });
  set(root, { Type:name('Catalog'), Pages:pages, Lang:'en', AcroForm:add(dict({ Fields:[group], DR:resources, DA:defaultAppearance })) });
  const info = add(dict({ Title:'Harbor operations - dispatch worksheet', Producer:producer }));
  const bytes = createPdfFile(objects, root, info, '2.0');
  assert.deepEqual(Buffer.from(bytes),readFileSync(source));
  const refs = Object.fromEntries(Object.entries({ group,checkbox,radio,choice,textField,signature,push })
    .map(([key, reference]) => [key,reference.objectNumber]));
  const historical = historicalDocument();
  assert.deepEqual(Buffer.from(historical),readFileSync(historicalSource));
  assert.deepEqual(JSON.parse(readFileSync(roster,'utf8')),{ file, version:'2.0', pages:3, sha256:sha(bytes), refs,
    historical:{ file:historicalFile,version:'1.3',pages:1,sha256:sha(historical),defaultSignatureRef:8,
      authority:'Adobe PDF Reference, 2nd ed., §7.7.1, pp. 452–453 and Table 7.53',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.3.pdf#page=468' },
    authorities:['ISO 32000-2:2020 Table 166', 'Table 192', 'Table 199', 'Table 226', 'Table 228', 'Table 230', 'Table 234', '12.7.5.5'] });
}

function historicalDocument() {
  const resources = dict({ Font:dict({ Body:ref(4) }) });
  const descriptor = dict({ Type:name('FontDescriptor'), FontName:name('Helvetica'), Flags:32,
    FontBBox:[-166,-225,1000,931], ItalicAngle:0, Ascent:718, Descent:-207, CapHeight:718, StemV:88 });
  const font = dict({ Type:name('Font'), Subtype:name('Type1'), BaseFont:name('Helvetica'),
    Encoding:name('WinAnsiEncoding'), FontDescriptor:ref(5), FirstChar:32, LastChar:255, Widths:widths });
  const defaultAppearance = '/Body 12 Tf ' + ink + ' rg';
  const poster = [
    block(0,0,540,340,'1 1 1'),block(0,278,540,62,ink),text('Dispatch sign-off',42,306,22,'1 1 1'),
    text('Legacy signing worksheet',42,289,10,'1 1 1'),text('Watch desk',42,242,15),
    text('Supervisor approval',42,165,15),
    text('Sign-off location  /  ' + signatureDefaults.Location,42,86,11),
    text('Sign-off reason  /  ' + signatureDefaults.Reason,42,68,11),
    block(42,34,456,1,paper),text('Harbor operations / Dispatch worksheet',42,19,9),
  ];
  const appearance = label => stream([block(0,0,310,32,paper),text(label,7,11)].join('\n')+'\n',
    { Type:name('XObject'), Subtype:name('Form'), FormType:1, BBox:[0,0,310,32], Resources:resources });
  const widget = (entries,rect,normal) => dict({ Type:name('Annot'), Subtype:name('Widget'), P:ref(3), F:4,
    Rect:rect, AP:dict({ N:normal }), ...entries });
  const values = [
    dict({ Type:name('Catalog'), Pages:ref(2), AcroForm:ref(6) }),
    dict({ Type:name('Pages'), Count:1, Kids:[ref(3)] }),
    dict({ Type:name('Page'), Parent:ref(2), MediaBox:[0,0,540,340], Resources:resources,
      Contents:ref(7), Annots:[ref(9),ref(10)] }),
    font, descriptor, dict({ Fields:[ref(9),ref(10)], DR:resources, DA:defaultAppearance }),
    stream(poster.join('\n')+'\n'), dict(signatureDefaults),
    widget({ FT:name('Sig'), T:'SupervisorApproval', TM:'supervisor_approval', DV:ref(8) },[42,119,352,151],ref(11)),
    widget({ FT:name('Tx'), T:'WatchDesk', V:'Desk 08', DA:defaultAppearance,
      MK:dict({ BG:[.94,.96,.97] }) },[42,196,352,228],ref(12)),
    appearance('Awaiting supervisor signature'),appearance('Desk 08'),
    dict({ Title:'Harbor operations - legacy signing worksheet', Producer:producer }),
  ];
  return createPdfFile(values.map((value,index)=>({ ref:ref(index+1),value })),ref(1),ref(13),'1.3');
}

generate();

function verifyFields(bytes, manifest, edited) {
  const model = parsePdfDocumentModel(bytes);
  assert.equal(model.getPages().length, manifest.pages);
  const byName = new Map(extractPdfAcroFormFields(model).map(field => [field.name,field]));
  const field = key => byName.get('Inspection.' + key);
  const raw = key => model.resolve(ref(manifest.refs[key])).entries;
  const group = byName.get('Inspection');
  assert.equal(group.terminal,false);
  assert.equal(group.childRefs.length,6);
  for (const [key, snapshot] of [['group',group],['checkbox',field('Verified')],['radio',field('Gate')],['signature',field('Approval')]]) {
    assert.deepEqual(snapshot.additionalActions.map(({ event,action }) => [event,action.type]),[['V','JavaScript']]);
    assert.equal(raw(key).AA.entries.V.entries.JS,'event.rc = true;');
  }
  for (const [key, snapshot, exportValue, current] of [
    ['checkbox',field('Verified'),checkExport,edited?1:0],['radio',field('Gate'),radioExport,edited?0:1],
  ]) {
    assert.equal(snapshot.value,String(current));
    assert.deepEqual(snapshot.options.map(option => option.exportValue),[exportValue,exportValue]);
    assert.deepEqual(snapshot.widgets.map(widget => widget.appearanceState),current===0?['0','Off']:['Off','1']);
    for (const [index,widget] of snapshot.widgets.entries()) {
      assert.equal(widget.pageNumber,1);
      const stateNames = widget.appearance.normal.map(({ state }) => state);
      assert.deepEqual(new Set(stateNames),new Set(['Off',String(index)]));
    }
    assert.equal(raw(key).Kids.length,2);
  }
  const choice = field('Destination');
  assert.deepEqual([choice.quadding,choice.topIndex,choice.value,choice.mappingName],[2,2,'NG','dispatch_destination']);
  assert.deepEqual(choice.options.map(({ exportValue,displayValue }) => [exportValue,displayValue]),choices);
  const listAppearance = model.resolve(raw('choice').AP.entries.N).data.toString();
  for (const [,label] of choices.slice(2)) assert.ok(listAppearance.includes('(' + label + ')'));
  for (const [,label] of choices.slice(0,2)) assert.ok(!listAppearance.includes('(' + label + ')'));
  const vessel = field('Vessel');
  const vesselWidget = vessel.widgets[0];
  assert.equal(vessel.mappingName,'vessel_call_sign');
  assert.equal(vessel.value,edited?'ECHO-07':'ECHO-52');
  assert.deepEqual(vesselWidget.border,[2,2,1]);
  assert.deepEqual(vesselWidget.borderDash,[3,2]);
  assert.ok(raw('textField').BS === undefined);
  assert.ok(raw('textField').Kids === undefined);
  const border = model.resolve(raw('textField').AP.entries.N).data.toString();
  assert.match(border,/\[3 2\] 0 d/u);
  assert.match(border,/ c\s/u);
  const approval = field('Approval');
  assert.equal(approval.mappingName,'dispatch_supervisor');
  assert.equal(approval.value,undefined);
  assert.equal(approval.widgets.length,1);
  const button = field('CheckDispatch').widgets[0];
  const { normalCaption:normal,rolloverCaption:rollover,alternateCaption:pressed } = button.appearanceCharacteristics;
  assert.deepEqual([normal,rollover,pressed],[normalCaption,rolloverCaption,pressedCaption]);
  assert.equal(button.highlightingMode,'P');
  for (const [phase, caption] of [['N',normal],['R',rollover],['D',pressed]]) {
    const appearance=model.resolve(raw('push').AP.entries[phase]);
    assert.ok(appearance.data.toString().includes('(' + caption + ')'));
  }
  return button.id;
}

function verifyHistoricalFields(bytes, manifest, edited) {
  const model = parsePdfDocumentModel(bytes);
  assert.equal(model.getPages().length,manifest.pages);
  const fields = extractPdfAcroFormFields(model);
  const approval = fields.find(field => field.name === 'SupervisorApproval');
  assert.equal(approval.type,'Sig');
  assert.equal(approval.value,undefined);
  assert.equal(approval.mappingName,'supervisor_approval');
  const signatureField = model.resolve(ref(9)).entries;
  assert.equal(signatureField.V,undefined);
  assert.deepEqual(signatureField.DV,ref(manifest.defaultSignatureRef));
  assert.deepEqual(model.resolve(signatureField.DV).entries,signatureDefaults);
  assert.equal(fields.find(field => field.name === 'WatchDesk').value,edited?'Desk 12':'Desk 08');
}

async function verify() {
  mkdirSync(output,{ recursive:true });
  const manifest = JSON.parse(readFileSync(roster,'utf8'));
  const original = readFileSync(source);
  const historical = readFileSync(historicalSource);
  assert.equal(sha(original),manifest.sha256);
  assert.equal(sha(historical),manifest.historical.sha256);
  const qpdf = process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
  execFileSync(qpdf,['--check',source]);
  const editor = createPdf2DocumentSession(file,original);
  for (const [fieldName,value] of [['Verified','1'],['Gate','0'],['Vessel','ECHO-07']]) {
    editor.apply({ kind:'pdf.setFormFieldValue',fieldName:'Inspection.' + fieldName,value });
  }
  assert.equal(editor.undo(),true);
  assert.equal(editor.redo(),true);
  const reopenedBytes = Buffer.from(editor.serialize());
  assert.deepEqual(reopenedBytes.subarray(0,original.length),original);
  const reopened = join(output,'harbor-form-variants-native-reopened.pdf');
  writeFileSync(reopened,reopenedBytes);
  execFileSync(qpdf,['--check',reopened]);
  execFileSync(qpdf,['--check',historicalSource]);
  const legacyEditor = createPdf2DocumentSession(historicalFile,historical);
  legacyEditor.apply({ kind:'pdf.setFormFieldValue',fieldName:'WatchDesk',value:'Desk 12' });
  const historicalReopenedBytes = Buffer.from(legacyEditor.serialize());
  assert.deepEqual(historicalReopenedBytes.subarray(0,historical.length),historical);
  const historicalReopened = join(output,'harbor-signature-defaults-native-reopened.pdf');
  writeFileSync(historicalReopened,historicalReopenedBytes);
  execFileSync(qpdf,['--check',historicalReopened]);

  const { renderPdfPageToCanvas } = await installed('document/dist/canvas/pdfCanvasDevice.js');
  const options = { environmentBonds };
  const browserRuntime = { window:{ Image,DOMMatrix,DOMException },document:{ createElement:()=>createCanvas(1,1) } };
  async function render(reader, page, layers) {
    const content = await reader.createPreviewSnapshot(()=>'',{ pageOffset:page-1,pageLimit:1,layers });
    const canvas = createCanvas(1,1);
    await renderPdfPageToCanvas({ canvas,page:content.pages[0],scale:1,renderResources:content.renderResources,browserRuntime });
    return canvas;
  }
  async function poppler(path,page) {
    const pageArg = String(page);
    const png = execFileSync('pdftoppm',['-r','72','-f',pageArg,'-l',pageArg,'-singlefile','-png',path]);
    const image = await loadImage(png);
    const canvas = createCanvas(image.width,image.height);
    canvas.getContext('2d').drawImage(image,0,0);
    return { canvas,png };
  }
  function rgb(canvas,x,y,wanted) {
    const actual = [...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
    assert.ok(actual.every((channel,index) => Math.abs(channel-wanted[index]) <= 7),JSON.stringify({x,y,actual,wanted}));
  }
  function controlPixels(canvas,edited) {
    const off = [240,245,247], check = [26,120,110], radio = [38,87,158];
    rgb(canvas,46,216,edited?off:check);
    rgb(canvas,284,216,edited?check:off);
    rgb(canvas,46,123,edited?radio:off);
    rgb(canvas,284,123,edited?off:radio);
  }
  function choicePixels(canvas) {
    const { data } = canvas.getContext('2d').getImageData(48,340-226,253,18);
    let rightInk = 0;
    for (let index=0;index<data.length;index+=4) {
      if (data[index] > 210) continue;
      const x = index / 4 % 253;
      assert.ok(x>175,'first visible list choice should be aligned to the right');
      rightInk++;
    }
    assert.ok(rightInk>90,'first visible list choice should have visible glyphs');
    rgb(canvas,54,192,[38,87,158]);
  }
  function borderPixels(canvas) {
    const { data } = canvas.getContext('2d').getImageData(70,340-94,100,1);
    const pixels = [...Array(100)].map((_,index) => data[index*4] < 150);
    assert.equal(pixels.filter(Boolean).length,60);
    assert.ok(pixels.every((value,index) => value===pixels[(index+5)%100]));
  }
  const rasters = [];
  for (const [label,path,bytes,edited] of [['source',source,original,false],['reopened',reopened,reopenedBytes,true]]) {
    const id = verifyFields(bytes,manifest,edited);
    const reader = createPdfPreviewDocumentSource(file,bytes,options);
    for (const page of [1,2,3]) {
      const canvas = await render(reader,page);
      const independent = await poppler(path,page);
      for (const image of [canvas,independent.canvas]) {
        if (page===1) controlPixels(image,edited);
        if (page===2) { choicePixels(image); borderPixels(image); }
        if (page===3) rgb(image,49,193,[26,120,110]);
      }
      const echoFile = join(output,label+'-echo-page-'+page+'.png');
      const popplerFile = join(output,label+'-poppler-page-'+page+'.png');
      writeFileSync(echoFile,canvas.toBuffer('image/png'));
      writeFileSync(popplerFile,independent.png);
      rasters.push({ label,page,echo:echoFile,poppler:popplerFile });
    }
    for (const [phase, fill] of [['R',[38,87,158]],['D',[181,87,31]]]) {
      const canvas = await render(reader,3,{ annotationAppearance:{ id,phase } });
      rgb(canvas,49,193,fill);
      const phaseFile = join(output,label+'-echo-phase-'+phase+'.png');
      writeFileSync(phaseFile,canvas.toBuffer('image/png'));
      rasters.push({ label,page:3,phase,echo:phaseFile });
    }
  }
  const historicalRasters = [];
  for (const [label,path,bytes,edited] of [
    ['source',historicalSource,historical,false], ['reopened',historicalReopened,historicalReopenedBytes,true],
  ]) {
    verifyHistoricalFields(bytes,manifest.historical,edited);
    const reader = createPdfPreviewDocumentSource(historicalFile,bytes,options);
    const canvas = await render(reader,1);
    const independent = await poppler(path,1);
    for (const image of [canvas,independent.canvas]) rgb(image,60,129,[240,245,247]);
    const echoFile = join(output,'signature-defaults-'+label+'-echo.png');
    const popplerFile = join(output,'signature-defaults-'+label+'-poppler.png');
    writeFileSync(echoFile,canvas.toBuffer('image/png'));
    writeFileSync(popplerFile,independent.png);
    historicalRasters.push({ label,page:1,echo:echoFile,poppler:popplerFile });
  }
  const treeLock=sha(readFileSync(join(tree,'tree-lock.json')));
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({ summary:{ treeLock,files:2,verified:2 },results:[{
    status:'verified',source,sourceSha256:sha(original),reopened,reopenedSha256:sha(reopenedBytes),version:'2.0',pages:3,
    renderers:['mokrew PDF canvas','Poppler'],edit:'Native checkbox, radio and vessel call-sign changes with undo and redo',
    rawAndSnapshotChecks:['Field and signature validation declarations','Unicode export labels for distinct checkbox and radio appearance states',
      'Choice right justification and first visible option','Merged-widget Border and form mapping names','Normal, rollover and pressed captions'],rasters,
  },{
    status:'verified',source:historicalSource,sourceSha256:sha(historical),reopened:historicalReopened,
    reopenedSha256:sha(historicalReopenedBytes),version:'1.3',pages:1,renderers:['mokrew PDF canvas','Poppler'],
    edit:'Native watch-desk field update',rawAndSnapshotChecks:['Unsigned signature field retains its preloaded default signature dictionary'],
    authority:manifest.historical.authority,authorityUrl:manifest.historical.source,rasters:historicalRasters,
  }] },null,2)+'\n');
}

await verify();

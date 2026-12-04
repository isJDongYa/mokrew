import { mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const output = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const runtime = resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const { createPdfFile } = await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const N = value => ({ kind:'name', value });
const D = entries => ({ kind:'dict', entries });
const S = (body,entries={}) => ({ kind:'stream', dict:D(entries), data:Buffer.from(body) });
const literal = value => '(' + value.replace(/[()\\]/gu,'\\$&') + ')';

function fixture(isDestination) {
  const objects = [];
  const reserve = () => {
    const ref = { kind:'ref', objectNumber:objects.length+1, generationNumber:0 };
    objects.push({ref,value:null});
    return ref;
  };
  const set = (ref,value) => { objects[ref.objectNumber-1].value=value; return ref };
  const add = value => set(reserve(),value);
  const catalog = reserve(), pages = reserve(), page = reserve(), acro = reserve();
  const font = add(D({ Type:N('Font'), Subtype:N('Type1'), BaseFont:N(isDestination ? 'Helvetica' : 'Courier'), Encoding:N('WinAnsiEncoding') }));
  const resources = D({ Font:D({F1:font}) });
  const theme = isDestination ? '0.15 0.30 0.49' : '0.20 0.48 0.24';
  const background = isDestination ? '0.86 0.94 0.99' : '0.89 0.97 0.86';
  const prefix = isDestination ? 'ORIGINAL' : 'IMPORT';
  const fields = [], widgets = [], calculationOrder = [];
  const appearance = (value, width, height) => add(S(
    `q ${background} rg 0 0 ${width} ${height} re f ${theme} RG 1 w .5 .5 ${width-1} ${height-1} re S ${theme} rg BT /F1 14 Tf 8 9 Td ${literal(value)} Tj ET Q`,
    { Type:N('XObject'), Subtype:N('Form'), BBox:[0,0,width,height], Resources:resources }));
  const build = (name,y,value,initial) => {
    const root = reserve(), field = reserve();
    const widget = add(D({ Type:N('Annot'), Subtype:N('Widget'), Parent:field, P:page, F:4, Rect:[44,y,308,y+33],
      AP:D({N:appearance(value,264,33)}) }));
    set(field,D({ FT:N('Tx'), T:'Code', Parent:root, Kids:[widget], V:value, DV:initial }));
    set(root,D({ T:name, Kids:[field] }));
    fields.push(root);
    widgets.push(widget);
    calculationOrder.push(field);
  };
  build('Intake', 472, prefix+'-CODE', prefix+'-DEFAULT');
  if (isDestination) build('Intake (2)', 392, 'RESERVED-CODE', 'RESERVED-DEFAULT');
  const reset = add(D({ S:N('ResetForm'), Fields:['Intake.Code'], Flags:0 }));
  const resetWidget = add(D({ FT:N('Btn'), Ff:65536, T:'ClearCode', Type:N('Annot'), Subtype:N('Widget'), Rect:[44,315,217,346],
    P:page, A:reset, F:4, AP:D({N:appearance('Reset intake code',173,31)}) }));
  fields.push(resetWidget);
  widgets.push(resetWidget);
  const painted = add(S(`${theme} rg 0 575 480 89 re f 1 1 1 rg BT /F1 24 Tf 44 618 Td ${literal(prefix+' INTAKE FORM')} Tj ET`,{}));
  set(page,D({ Type:N('Page'), Parent:pages, MediaBox:[0,0,480,664], Resources:resources, Contents:painted, Annots:widgets }));
  set(pages,D({Type:N('Pages'),Kids:[page],Count:1}));
  set(acro,D({ Fields:fields, CO:calculationOrder, DR:resources, DA:`/F1 ${isDestination ? 12 : 14} Tf ${theme} rg`, Q:isDestination ? 0 : 1 }));
  set(catalog,D({ Type:N('Catalog'), Pages:pages, AcroForm:acro }));
  return createPdfFile(objects,catalog,undefined,'1.7');
}

mkdirSync(output,{recursive:true});
writeFileSync(join(output,'pdf-89-native-form-destination.pdf'),fixture(true));
writeFileSync(join(output,'comparison-89-native-form-source.pdf'),fixture(false));

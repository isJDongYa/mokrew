import { createHash } from 'node:crypto';
import { resolve, join } from 'node:path';
import { mkdirSync, writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

const out = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored');
const runtime = resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const { createPdfFile } = await import(pathToFileURL(join(runtime, 'document/pdfIncrementalUpdate.js')).href);
const { encodePdfTextStringHex } = await import(pathToFileURL(join(runtime, 'syntax/pdfTextString.js')).href);
const N = value => ({kind:'name', value});
const D = entries => ({kind:'dict',entries});
const S = (data, entries = {}) => ({kind:'stream',data:Buffer.from(data),dict:D(entries)});
const date = 'D:20261127103000Z';
const scanOriginal = 'Tide observations\n2026-11-27: midday reading 3.4 m.\n';
const sha256 = data => createHash('sha256').update(data).digest('hex');
const unicodeKey = value => ({kind:'hex-bytes',data:Buffer.from(encodePdfTextStringHex(value),'hex')});
const make = (title, secondary, installCatalog) => {
  const objects = [];
  const add = value => {
    const ref = {kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({value,ref});
    return ref;
  };
  const set = (ref,value) => { objects[ref.objectNumber-1].value = value; };
  const catalog = add(null);
  const pages = add(null);
  const font = add(D({Type:N('Font'),Subtype:N('Type1'),BaseFont:N('Helvetica'),Encoding:N('WinAnsiEncoding')}));
  const paint = add(S(`q .07 .18 .29 rg 0 242 456 115 re f 1 1 1 rg BT /F1 30 Tf 34 277 Td (${title}) Tj ET .86 .95 .96 rg 29 112 398 90 re f .07 .18 .29 rg BT /F1 14 Tf 42 156 Td (${secondary}) Tj ET .08 .48 .52 rg 29 53 398 29 re f Q`));
  const page = add(D({Type:N('Page'),Parent:pages,MediaBox:[0,0,456,357],Resources:D({Font:D({F1:font})}),Contents:paint}));
  const info = add(D({Title:title,Producer:'mokrew synthetic Arlington witness',CreationDate:date}));
  set(pages,D({Type:N('Pages'),Kids:[page],Count:1}));
  set(catalog,D({Type:N('Catalog'),Pages:pages,...installCatalog?.({add,set})}));
  return createPdfFile(objects,catalog,info,'2.0');
};
const attachments = [
  { key:'<1>Survey.pdf', file:'Survey.pdf', body:make('Survey map','Station survey and tide observations.'), type:'application/pdf', label:'Bathymetry', prefix:'Chart: ', role:'Harbor bathymetry chart', sequence:1 },
  { key:'<2>Notes.txt', file:'Notes.txt', body:Buffer.from(scanOriginal), type:'text/plain', label:'Readings', prefix:'Log: ', role:'Hand-checked tide observations', sequence:2 },
];
const name = 'portfolio-collection-views.pdf';
const bytes = make('Harbor field portfolio','Open Survey.pdf and Notes.txt from the attachments.',({add,set})=>{
  const tree = attachments.flatMap(({key,file,body,type,label,prefix,role,sequence})=>{
    const stream = add(S(body,{Type:N('EmbeddedFile'),Subtype:N(type),Params:D({Size:body.length,ModDate:date})}));
    const item = add(D({Type:N('CollectionItem'),Subject:D({Type:N('CollectionSubitem'),D:label,P:prefix}),Series:sequence}));
    const fileSpec = add(D({Type:N('Filespec'),F:file,UF:file,Desc:role,EF:D({F:stream,UF:stream}),CI:item}));
    return [unicodeKey(key),fileSpec];
  });
  const root = add(null), approved = add(null), archived = add(null);
  set(root,D({Type:N('Folder'),ID:0,Name:'Harbor station',Child:approved,Free:[3,2147483647],Desc:'Harbor field survey and readings',CreationDate:date,ModDate:date}));
  set(approved,D({Type:N('Folder'),ID:1,Name:'Survey',Parent:root,Next:archived,Desc:'Survey charts',CreationDate:date,ModDate:date}));
  set(archived,D({Type:N('Folder'),ID:2,Name:'Readings',Parent:root,Desc:'Collected field notes',CreationDate:date,ModDate:date}));
  const collection = add(D({Type:N('Collection'),D:unicodeKey(attachments[0].key),View:N('D'),Folders:root,
    Colors:D({Type:N('CollectionColors'),Background:[.92,.95,.96],CardBackground:[1,1,1],CardBorder:[.18,.39,.5],PrimaryText:[.07,.18,.29],SecondaryText:[.16,.35,.48]}),
    Split:D({Type:N('CollectionSplit'),Direction:N('V'),Position:39}),
    Sort:D({Type:N('CollectionSort'),S:[N('Series'),N('Subject')],A:[true,true]}),
    Schema:D({Type:N('CollectionSchema'),Name:D({Type:N('CollectionField'),Subtype:N('F'),N:'File',O:0}),
      Subject:D({Type:N('CollectionField'),Subtype:N('S'),N:'Subject',O:1,E:true}),
      Series:D({Type:N('CollectionField'),Subtype:N('N'),N:'Sequence',O:2})}),
  }));
  return {Names:D({EmbeddedFiles:add(D({Names:tree}))}),Collection:collection,PageMode:N('UseAttachments')};
});
mkdirSync(out,{recursive:true});
writeFileSync(join(out,name),bytes);
writeFileSync(join(out,'portfolio-expected.json'),JSON.stringify(attachments.map(({body,...fields})=>({...fields,sha256:sha256(body)})),null,2)+'\n');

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
import { original } from './arlington-fixtures.mjs';
import { sha as hash } from './runtime.mjs';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../../document-check.mjs';
import { name, dict } from './standard-session.mjs';
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');

export function build(output) {
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const date='D:20261203175500Z';
const filename='pdf15-embedded-media-criteria-choices.pdf';
const version='1.5';
const objects=[];
const add=value=>{const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};objects.push({ref,value});return ref;};
const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
const root=add(null), pages=add(null);
const media=['preferred','fallback'];
const clips=Object.fromEntries(media.map(role=>{
  const filename=`${role}.mp4`;
  const bytes=original('arlington-media-criteria-choices',filename);
  const payload=add(stream(bytes,{Type:name('EmbeddedFile'),Subtype:name('video/mp4'),Params:dict({Size:bytes.length,ModDate:date})}));
  const spec=add(dict({Type:name('Filespec'),F:filename,EF:dict({F:payload})}));
  const clip=add(dict({Type:name('MediaClip'),S:name('MCD'),D:spec,CT:'video/mp4'}));
  return [role,{filename,sha256:hash(bytes),payload,spec,clip}];
}));
function candidate(role,must,best) {
  const criteria=fields=>dict({C:dict({Type:name('MediaCriteria'),...fields})});
  return add(dict({Type:name('Rendition'),S:name('MR'),C:clips[role].clip,
    ...(must?{MH:criteria(must)}:{}),...(best?{BE:criteria(best)}:{})}));
}
const options={
  A:[candidate('preferred',{A:true},{A:false}),candidate('fallback',{A:false})],
  C:[candidate('preferred',undefined,{C:true}),candidate('fallback',undefined,{C:false})],
  O:[candidate('preferred',{O:true}),candidate('fallback',{O:false})],
  S:[candidate('preferred',{S:true}),candidate('fallback',{S:false})],
  R:[candidate('preferred',{R:2_000_000}),candidate('fallback')],
  V:[candidate('preferred',{V:[add(dict({Type:name('SoftwareIdentifier'),U:'vnd.adobe.swname:ADBE_Acrobat',L:[6],H:[99]}))]}),
    candidate('fallback',{V:[]})],
  P:[candidate('preferred',{P:[name('1.5'),name('1.7')]}),candidate('fallback',{P:[]})],
};
const caption={A:'Audio descriptions',C:'Captions',O:'Dubbed audio',S:'Subtitles',R:'Bandwidth',V:'Viewer identity',P:'PDF media version'};
const panel=add(stream('.14 .43 .61 rg 0 0 120 72 re f\n1 g 48 18 m 48 54 l 78 36 l h f\n',{
  Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,120,72],Resources:dict({}),
}));
const backdrop=add(stream('.93 .96 .97 rg 0 0 275 155 re f\n'));
const cases=Object.entries(options).map(([key,choices])=>{
  const page=add(null), screen=add(null);
  const selector=add(dict({Type:name('Rendition'),S:name('SR'),R:choices}));
  const action=add(dict({Type:name('Action'),S:name('Rendition'),OP:0,AN:screen,R:selector}));
  set(screen,dict({Type:name('Annot'),Subtype:name('Screen'),P:page,Rect:[36,42,156,114],F:4,
    T:caption[key],Contents:caption[key]+' candidate selection',NM:`media-criteria-${key}`,
    AP:dict({N:panel}),A:action}));
  set(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,275,155],Resources:dict({}),Contents:backdrop,Annots:[screen]}));
  return {key,screen,page,choices,caption:caption[key]};
});
// A static comparison sheet keeps the same authored appearance geometry available to PDF viewers without a rendition selector.
const proof=add(dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,275,310],Resources:dict({XObject:dict({Poster:panel})}),
  Contents:add(stream('.93 .96 .97 rg 0 0 275 310 re f\nq 1 0 0 1 36 42 cm /Poster Do Q\nq 1 0 0 1 54 207 cm /Poster Do Q\n'))}));
set(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US'}));
set(pages,dict({Type:name('Pages'),Kids:[...cases.map(item=>item.page),proof],Count:cases.length+1}));
const bytes=Buffer.from(createPdfFile(objects,root,add(dict({Title:'Embedded media choice criteria'})),version));
writeFileSync(join(output,filename),bytes);
writeFileSync(join(output,'media-criteria-source.json'),JSON.stringify({filename,version,sha256:hash(bytes),cases,clips,proofPage:cases.length+1,
  standards:['ISO 32000-2 Table 279','Adobe PDF Reference 1.7 Table 9.3, Table 9.27 and §9.1.1']},null,2)+'\n');
}

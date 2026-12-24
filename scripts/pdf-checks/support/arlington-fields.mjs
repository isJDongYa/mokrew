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
import { evaluateArlington, evaluateArlingtonOptions, inactive, unknown, validArlingtonDate } from './arlington-predicates.mjs';
const { isPdfRef, isPdfDict, isPdfStream, isPdfName } = await installed('document/dist/pdf/syntax/pdfValues.js');

const validTypes=new Set(['array','boolean','bitmask','date','dictionary','integer','matrix','name','name-tree','null','number','number-tree',
  'rectangle','stream','string','string-ascii','string-byte','string-text']);
const identityKeys=new Set(['Type','Subtype','S','FT','Filter','SubFilter','CFM','FunctionType','ShadingType','PatternType',
  'HalftoneType','PaintType','FontType','FormType','CMapType','TransformMethod']);
const filterAbbreviations=new Map([['CCF','CCITTFaxDecode'],['Fl','FlateDecode'],['DCT','DCTDecode'],['LZW','LZWDecode']]);

function variants(expression='') {
  return expression.split(';');
}

function typeMatches(expected,value) {
  if (expected==='dictionary' || expected==='name-tree' || expected==='number-tree') return isPdfDict(value);
  if (expected==='stream') return isPdfStream(value);
  if (expected==='name') return isPdfName(value);
  if (expected==='boolean') return typeof value==='boolean';
  if (expected==='integer' || expected==='bitmask') return Number.isSafeInteger(value);
  if (expected==='number') return Number.isFinite(value);
  if (expected==='array') return Array.isArray(value);
  if (expected==='matrix' || expected==='rectangle') return Array.isArray(value)
    && value.length===(expected==='matrix' ? 6 : 4) && value.every(Number.isFinite);
  if (expected==='null') return value===null;
  if (expected==='string-ascii') return typeof value==='string' && /^[\x00-\x7f]*$/u.test(value);
  return (expected==='date' || expected.startsWith('string')) && typeof value==='string';
}

export function chosenTypes(row,value) {
  return variants(row.type).map((branch,index)=>({branch,index,kinds:[...(branch.match(/[a-z-]+/gu) ?? [])].filter(word=>validTypes.has(word))}))
    .flatMap(({branch,index,kinds})=>kinds.filter(kind=>typeMatches(kind,value)).map(kind=>({branch,index,kind})));
}

export function allowedLiterals(valueSet) {
  if (!valueSet || !/^\[[A-Za-z0-9_.+*,-]+\]$/u.test(valueSet)) return;
  const values=valueSet.slice(1,-1).split(',');
  if (!values.includes('*')) return values;
}

export function literal(value) {
  if (isPdfName(value)) return value.value;
  if (typeof value==='number' || typeof value==='boolean' || value===null) return String(value);
}

export function branchRule(text,index) {
  const branches=variants(text);
  return (branches[index] ?? (branches.length===1 ? branches[0] : '')).trim();
}

export function requiresReference(expression,context) {
  if (expression==='TRUE' || expression==='[TRUE]') return 'indirect';
  if (!expression || expression==='FALSE' || expression==='[FALSE]' || expression==='[]') return 'either';
  const predicate=/(?:^|\[)fn:MustBe(Direct|Indirect)\(/u.exec(expression);
  if (!predicate) return unknown;
  const result=evaluateArlington(expression.startsWith('[') ? expression.slice(1,-1) : expression,context);
  if (result===true) return predicate[1].toLowerCase();
  return result===false || result===inactive ? 'either' : unknown;
}

export function choose(candidates,value,document) {
  const array=Array.isArray(value);
  let kinds=candidates.filter(candidate=>candidate.array===array);
  if (!kinds.length) return;
  const destinationPattern=/^Dest(?:\d+|XYZ)(?:Struct)?Array$/u;
  if (array && kinds.length>1 && kinds.every(candidate=>destinationPattern.test(candidate.name))) {
    const target=document.resolve(value[0]);
    const targetType=isPdfDict(target) ? literal(document.resolve(target.entries.Type)) : undefined;
    const structureTarget=targetType==='StructElem' || isPdfDict(target) && !targetType && isPdfName(document.resolve(target.entries.S))
      || typeof target==='string' || isPdfName(target);
    if (structureTarget || targetType==='Page' || Number.isSafeInteger(target)) {
      kinds=kinds.filter(candidate=>candidate.name.endsWith('StructArray')===structureTarget);
    }
  }
  if (kinds.some(candidate=>candidate.name==='CryptFilterMap') && kinds.some(candidate=>candidate.name==='CryptFilterPublicKeyMap')) {
    return kinds.find(candidate=>candidate.name===(document.security.publicKeyHandler ? 'CryptFilterPublicKeyMap' : 'CryptFilterMap'));
  }
  if (isPdfDict(value) && kinds.length===2 && kinds.every(item=>['Bead','BeadFirst'].includes(item.name))) {
    const thread=document.resolve(value.entries.T);
    const first=isPdfDict(thread) && document.resolve(thread.entries.F)===value;
    return kinds.find(item=>item.name===(first?'BeadFirst':'Bead'));
  }
  if (isPdfDict(value) && kinds.some(candidate=>candidate.name==='OPIVersion13')
    && kinds.some(candidate=>candidate.name==='OPIVersion20')) {
    // ISO 32000-1 Table 368 uses the sole entry's name to select the OPI version.
    const keys=Object.keys(value.entries);
    if (keys.length!==1) return;
    const version=keys[0]==='1.3' ? 'OPIVersion13' : keys[0]==='2.0' ? 'OPIVersion20' : undefined;
    return kinds.find(candidate=>candidate.name===version);
  }
  if (isPdfStream(value) && literal(document.resolve(value.dict.entries.Subtype))==='Image'
    && document.resolve(value.dict.entries.ImageMask)===true) {
    const stencil=kinds.find(candidate=>candidate.name==='XObjectImageMask');
    if (stencil) return stencil;
  }
  if (isPdfStream(value) && literal(document.resolve(value.dict.entries.Subtype))==='Form'
    && literal(document.resolve(value.dict.entries.Subtype2))==='PS' && isPdfRef(value.dict.entries.PS)
    && isPdfStream(document.resolve(value.dict.entries.PS))) {
    const passthrough=kinds.find(candidate=>candidate.name==='XObjectFormPSpassthrough');
    if (passthrough) return passthrough;
  }
  const entries=array ? value : isPdfStream(value) ? value.dict.entries : isPdfDict(value) ? value.entries : undefined;
  if (!entries) return kinds.length===1 ? kinds[0] : undefined;
  const matches=[];
  for (const candidate of kinds) {
    let discriminator=0;
    let wrong=false;
    let keys=0;
    let missing=0;
    for (const row of candidate.rows) {
      if (!Object.hasOwn(entries,row.key)) { if (row.required==='TRUE' && (!array || /^\d+$/u.test(row.key))) missing++; continue }
      keys++;
      if (!identityKeys.has(row.key) && !array) continue;
      const list=allowedLiterals(row.values);
      if (!list) continue;
      const marker=literal(document.resolve(entries[row.key]));
      if (marker===undefined || !list.includes(marker)) { wrong=true; break }
      discriminator+=list.length===1 ? 3 : 1;
    }
    if (!wrong) matches.push({candidate,discriminator,keys,missing});
  }
  matches.sort((a,b)=>b.discriminator-a.discriminator || a.missing-b.missing || b.keys-a.keys);
  if (matches.length===1) return matches[0].candidate;
  const [first,next]=matches;
  if (first && (first.discriminator>next.discriminator || first.missing<next.missing || first.keys>next.keys && first.keys>=2)) return first.candidate;
}

export function record(witnesses,key,evidence) {
  const existing=witnesses.get(key);
  if (existing) existing.count++;
  else witnesses.set(key,{...evidence,count:1});
}

export function fieldResult(row,raw,value,context,linkedType) {
  const checks=[];
  const note=(column,expression,result)=>checks.push({column,expression,result});
  const nameResult=value=>value===true ? 'pass' : value===inactive ? 'not-applicable' : value===false ? 'fail' : 'unresolved';
  if (value===undefined || value===null && raw!==null) return {result:'unresolvable-reference',checks};
  const types=chosenTypes(row,value);
  if (!types.length) return {result:'type-mismatch',checks};
  const version=evaluateArlington(row.since,{...context,mode:'since'});
  note('since',row.since,nameResult(version));
  if (row.deprecated && Number(row.deprecated)<=context.version) note('deprecated',row.deprecated,'permitted-deprecated');
  if (version===false || version===inactive) return {result:'key-beyond-file-version',checks};
  const required=evaluateArlington(row.required,context);
  if (row.required.includes('fn:')) note('required',row.required,nameResult(required===false ? inactive : required));
  if (context.locked && !context.knownUnencrypted && typeof value==='string') return {result:'locked-string-type-only',checks};

  const branches=types.map(({branch,index,kind})=>{
    const inspected=[];
    const track=(column,expression,result,error)=>inspected.push({column,expression,result,error});
    const applicable=evaluateArlington(branch,context);
    track('type',branch,applicable===unknown ? unknown : applicable===inactive ? false : true,'type-beyond-file-version');
    if (applicable!==inactive) {
      if (kind==='date') track('date-format',branch,validArlingtonDate(value),'date-format-mismatch');
      if (kind==='string-text' && typeof value==='string' && value.startsWith('\u00ef\u00bb\u00bf')) {
        track('UTF-8 byte order mark','PDF 2.0 text strings',context.version>=2,'type-beyond-file-version');
      }
      const indirect=branchRule(row.indirect,index);
      const reference=requiresReference(indirect,context);
      track('indirect',indirect,reference===unknown ? unknown : reference==='indirect' ? isPdfRef(raw) : reference==='direct' ? !isPdfRef(raw) : true,
        reference==='indirect' ? 'expected-indirect-reference' : 'expected-direct-object');
      const possible=branchRule(row.values,index);
      if (possible && possible!=='[]') track('values',possible,evaluateArlingtonOptions(possible,context),'value-predicate-mismatch');
      const special=branchRule(row.special,index);
      if (special && special!=='[]') {
        const evaluated=evaluateArlington(special.startsWith('[') ? special.slice(1,-1) : special,context);
        track('special',special,typeof evaluated==='boolean' || evaluated===inactive ? evaluated : unknown,'predicate-mismatch');
      }
      const link=branchRule(row.link,index);
      if (link.includes('fn:') || row.key==='Next' && link==='[ArrayOfActions]' && context.frame.definition.name.startsWith('Action')) {
        track('link',link,linkedType(index,kind,link),'link-beyond-file-version');
      }
      if (kind==='array' && context.vriMaterialMatch!==undefined) {
        track('relationship','ETSI EN 319 142-1 §5.4.2.3 requires VRI material to reference DSS entries',
          context.vriMaterialMatch,'unlisted-validation-evidence');
      }
    }
    const invalid=inspected.find(item=>item.result===false);
    return {inspected,invalid};
  });
  const possible=branches.filter(branch=>!branch.invalid);
  const selection=possible.length ? possible : branches;
  for (const branch of selection) for (const item of branch.inspected) note(item.column,item.expression,nameResult(item.result));
  if (!possible.length) return {result:branches[0].invalid.error,checks};
  if (context.danglingPageStructureParent) {
    note('relationship','ISO 32000-2 §14.7.5.4: page-owned marked content must match its parent-tree registration','fail');
    return {result:'dangling-page-structure-parent',checks};
  }
  const deferred=version===unknown || required===unknown || !possible.some(branch=>branch.inspected.every(item=>item.result!==unknown));
  return {result:deferred ? 'basic-checks-pass-with-unevaluated-rules' : 'basic-checks-pass',checks};
}

export function links(definitions,row,typeIndex) {
  return [...new Set(branchRule(row.link,typeIndex).match(/[A-Za-z0-9_]+/gu) ?? [])]
    .flatMap(name=>definitions.has(name) ? [definitions.get(name)] : []);
}

export function matchDecodeFilter(candidates, name, version) {
  const filter = name === 'BrotliDecode' && version >= 2 ? 'FlateDecode' : name && (filterAbbreviations.get(name) ?? name);
  const matching = candidates.find(candidate=>candidate.name==='Filter'+filter);
  return matching ? [matching] : candidates;
}

export function fieldDefinition(field) {
  if (field.type==='Btn') {
    const flags=field.flags ?? 0;
    if (flags & (1<<16)) return 'FieldBtnPush';
    if (flags & (1<<15)) return 'FieldBtnRadio';
    return 'FieldBtnCheckbox';
  }
  return {Tx:'FieldTx', Ch:'FieldChoice', Sig:'FieldSig'}[field.type] ?? 'Field';
}

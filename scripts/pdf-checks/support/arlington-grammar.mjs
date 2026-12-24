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
import { createHash } from 'node:crypto';
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

export const arlingtonRevision = 'cdc485e4238c55bbd6204f6fda31997245d54b71';
export const arlingtonSchemaSha256 = '60d1828f81037e962509ce85e03cc27049515c153c0153c80992e74cf4c0164a';
export const checkedKeys = ['type','since','deprecated','required','indirect','inherited','defaultValue','values','special','link','note'];

// Hash every name and original TSV byte before applying the documented errata.
// Each pass owns its evidence maps so the previous pass cannot satisfy a new assertion.
export function readGrammar(root = process.env.MOKREW_ARLINGTON_MODEL) {
  if (!root) throw new Error('Set MOKREW_ARLINGTON_MODEL to pdf-association/arlington-pdf-model at ' + arlingtonRevision);
  const folder = join(root, 'tsv/latest');
  const digest = createHash('sha256'), definitions = new Map();
  for (const file of readdirSync(folder).filter(name => name.endsWith('.tsv')).sort()) {
    const name = file.slice(0, -4), bytes = readFileSync(join(folder, file));
    digest.update(name).update(bytes);
    const lines = bytes.toString('utf8').replace(/^\ufeff/u, '').trimEnd().split(/\r?\n/u);
    const rows = lines.slice(1).filter(Boolean).map(line => {
      const [key, ...fields] = line.split('\t');
      const entries = Object.fromEntries(checkedKeys.map((column, i) => [column, fields[i] ?? '']));
      return { key, ...entries, witnesses: new Map(), ruleResults: new Map() };
    });
    const array = rows.some(row => /^\d+\*?$/u.test(row.key)) ||
      rows[0]?.key === '*' && (name.startsWith('ArrayOf') || name.endsWith('Array'));
    definitions.set(name, { name, rows, array, witnesses: new Map() });
  }
  assert.equal(digest.digest('hex'), arlingtonSchemaSha256, 'The supplied TSV files differ from Arlington ' + arlingtonRevision);
  return { definitions, ...applyErrata(definitions) };
}

function applyErrata(definitions) {
  const standardsCorrections=[];
  const associatedFileStream=definitions.get('AFFileSpecification')?.rows.find(row=>row.key==='EF');
  if (associatedFileStream?.required==='TRUE') {
    associatedFileStream.required='fn:IsRequired(fn:BeforeVersion(2.0))';
    standardsCorrections.push({schema:'AFFileSpecification',key:'EF',clause:'ISO 32000-2 §14.13.2 and ISO 19005-3 §6.8',
      reason:'PDF 2.0 supports an associated external file referenced with F or UF. PDF/A-3 associated files must be embedded.'});
  }
  const xrefEncrypt=definitions.get('XRefStream')?.rows.find(row=>row.key==='Encrypt');
  if (xrefEncrypt?.indirect==='fn:MustBeDirect(fn:SinceVersion(2.0))') {
    xrefEncrypt.indirect='FALSE';
    standardsCorrections.push({schema:'XRefStream',key:'Encrypt',clause:'ISO 32000-2 §7.5.8.2, approved erratum 246',
      reason:'The direct-object requirement applies to Tables 5 and 17. Encrypt is a Table 15 trailer entry and may be indirect.'});
  }
  const policyDigest=definitions.get('CertSeedValue')?.rows.find(row=>row.key==='SignaturePolicyHashAlgorithm');
  if (policyDigest?.values.includes('ETSI.CAdES.detached')) {
    policyDigest.values='[fn:Deprecated(2.0,SHA1),SHA256,SHA384,SHA512,RIPEMD160]';
    standardsCorrections.push({schema:'CertSeedValue',key:'SignaturePolicyHashAlgorithm',
      clause:'ISO 32000-2 Tables 238 and 260',
      reason:'The certificate seed names a message digest algorithm from Table 260, which is distinct from a signature container encoding.'});
  }
  const signatureQuality=definitions.get('SignatureBuildPropDict')?.rows.find(row=>row.key==='SigQ');
  if (signatureQuality?.since==='1.5') {
    signatureQuality.since='1.7';
    standardsCorrections.push({schema:'SignatureBuildPropDict',key:'SigQ',
      clause:'Adobe Digital Signature Build Properties Dictionary Specification, Table 1',
      reason:'The PDF/SigQ checker entry first applies to PDF 1.7.'});
  }
  const namedDestinations=definitions.get('Name')?.rows.find(row=>row.key==='Dests');
  if (namedDestinations && !namedDestinations.link.includes('DestXYZStructArray')) {
    const structures=['DestXYZStructArray','Dest0StructArray','Dest1StructArray','Dest4StructArray'];
    namedDestinations.link=namedDestinations.link.replace(/\]$/u,`,${structures.map(schema=>`fn:SinceVersion(2.0,${schema})`).join(',')}]`);
    standardsCorrections.push({schema:'Name',key:'Dests',clause:'ISO 32000-2 §7.7.4 and §12.3.2.3–4',
      reason:'PDF 2.0 destination name-tree entries may resolve directly to a structure destination array.'});
  }
  const embeddedFileFilter=definitions.get('EncryptionStandard')?.rows.find(row=>row.key==='EFF');
  if (embeddedFileFilter?.since==='1.1') {
    embeddedFileFilter.since='1.6';
    embeddedFileFilter.special=embeddedFileFilter.special.replace('fn:SinceVersion(1.5)','fn:SinceVersion(1.6)');
    standardsCorrections.push({schema:'EncryptionStandard',key:'EFF',clause:'ISO 32000-1 Table 20',
      reason:'The default embedded-file crypt filter was introduced in PDF 1.6.'});
  }
  standardsCorrections.push({schema:'Stream',key:'DecodeParms',clause:'PDF Association EXTN-BROTLI-1 v1.3 §5.2',
    reason:'In PDF 2.0, BrotliDecode accepts the predictor parameters shared by LZWDecode and FlateDecode.'});
  const imageBits=definitions.get('XObjectImage')?.rows.find(row=>row.key==='BitsPerComponent');
  if (imageBits?.values.includes('@Filter==CCITTFaxDecode')) {
    imageBits.values='[fn:Eval(fn:ImageBitDepth())]';
    standardsCorrections.push({schema:'XObjectImage',key:'BitsPerComponent',clause:'ISO 32000-2 §8.9.5.1 Table 87',
      reason:'Evaluate each active inline or external filter and the PDF version. JPX provides its own component depth.'});
  }
  const formName=definitions.get('XObjectFormType1')?.rows.find(row=>row.key==='Name');
  if (formName?.required.includes('1.3')) {
    formName.required='fn:IsRequired(fn:IsPDFVersion(1.0))';
    standardsCorrections.push({schema:'XObjectFormType1',key:'Name',clause:'Adobe PDF Reference 1.2 Table 7.26',
      reason:'A Form XObject Name is required for compatibility with PDF 1.0 only.'});
  }
  const standardsApplicability=[
    {scope:'unpublished-extension',schema:'AnnotLink',keys:['Path'],clause:'ISO/TS 24654',
      source:'https://pdfa.org/introducing-non-rectangular-links-to-pdf/',
      reason:'The proposed non-rectangular Link extension was withheld for technical revision. No published syntax or conformance witness exists.'},
    {scope:'no-defined-behavior',schema:'ActionLaunch',keys:['Mac','Unix'],clause:'Adobe PDF Reference 1.7 Table 8.53 and ISO 32000-2 Table 207',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.7old.pdf#page=660',
      reason:'The optional placeholders have no defined values or launch parameters. PDF 2.0 deprecates both placeholders.'},
    {scope:'no-defined-behavior',schema:'AnnotPolyLine',keys:['BE'],clause:'Adobe PDF Reference 1.5 Table 8.25 and ISO 32000-2 Table 181',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.5_v6.pdf#page=603',
      reason:'Border effect is meaningful for Polygon, so a PolyLine entry can witness preservation only.'},
    {scope:'no-defined-behavior',schema:'AnnotPolygon',keys:['LE'],clause:'Adobe PDF Reference 1.5 Table 8.25 and ISO 32000-2 Table 181',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.5_v6.pdf#page=603',
      reason:'Line endings are meaningful for PolyLine, so a Polygon entry can witness preservation only.'},
    {scope:'no-defined-behavior',schema:'SignatureBuildDataSigQDict',keys:['V'],clause:'Adobe Digital Signature Build Properties Dictionary Specification §M.1 and Tables 1, 2, and 5',
      source:'https://pdfa.org/norm-refs/SigBuildDict.pdf',
      reason:'The legacy build-version check was removed in the same edition that introduced the SigQ role. The SigQ V entry has no specified active quality-check behavior.'},
    {scope:'no-defined-behavior',schema:'StructureAttributesDict',keys:['Contents'],clause:'Adobe PDF 1.7 ExtensionLevel 3 §10.7.1 Table 10.17',
      source:'https://pdfa.org/resource/pdf-specification-archive/',
      reason:'The Bates number Contents entry belongs to the marked-content Artifact property list when its type is Pagination and subtype is BatesN. This entry has no defined role in a structure element attribute dictionary.'},
    {scope:'no-defined-behavior',schema:'EncryptionStandard',keys:['SubFilter'],clause:'ISO 32000-1 §§7.6.1 and 7.6.5 Tables 20 and 24',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=73',
      reason:'The registered cryptographic envelope subfilters are defined for the public-key handler. No interoperable SubFilter value is defined for the standard password handler.'},
    {scope:'no-defined-behavior',schema:'XRefStream',keys:['AdditionalStreams','DocChecksum'],clause:'Apache OpenOffice and LibreOffice PDF writer private trailer extensions',
      source:'https://cgit.freedesktop.org/libreoffice/core/tree/vcl/source/gdi/pdfwriter_impl.cxx?id=d09888b835825085319d7b6855c3d5509539f42f',
      reason:'The originating writers use these keys in a classic trailer. Their producer definitions do not specify checksum boundaries or hybrid attachment behavior for an xref-stream dictionary.'},
    ...['FieldBtnCheckbox','FieldBtnPush','FieldBtnRadio','FieldSig'].map(schema=>({
      scope:'no-defined-behavior',schema,keys:['DS','RV',...(schema==='FieldBtnRadio' ? [] : ['Q'])],
      clause:'Adobe PDF Reference 1.2 §6.15.6 and ISO 32000-2 §§12.7.4.3, 12.7.5.2 and 12.7.5.5',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.2.pdf#page=121',
      reason:'Variable-text formatting applies to text and choice fields. A checkbox or radio state, push-button caption, and signature appearance are defined by their own dictionaries. These keys cannot be positive variable-text witnesses on these field types.',
    })),
    {scope:'no-defined-behavior',schema:'CIDFontDescriptorMetrics',keys:['CharSet'],
      clause:'ISO 32000-2 Tables 120 and 122, §9.8.3.3 and approved erratum 5',
      source:'https://pdf-issues.pdfa.org/32000-2-2020/clause09.html#9833-fd',
      reason:'CharSet lists character names for a Type 1 font subset only. The FD entry provides metrics for CID glyph classes and does not use character names as subsets.'},
    ...['FontCIDType0','FontCIDType2'].map(schema=>({
      scope:'no-defined-behavior',schema,keys:schema==='FontCIDType0'?['CIDToGIDMap','ToUnicode']:['ToUnicode'],
      clause:'ISO 32000-1 Table 117 and ISO 32000-2 Tables 115 and 119, §§9.7.4 and 9.10.3',
      source:'https://pdf-issues.pdfa.org/32000-2-2020/clause09.html#976-type-0-font-dictionaries',
      reason:'ToUnicode maps character codes at the containing Type 0 font. CIDToGIDMap addresses glyph indices only in a Type 2 CIDFont.',
    })),
    ...[
      ['FontDescriptorTrueType',['FontFile'],'FontFile is a PostScript Type 1 program. A TrueType glyph program uses FontFile2 or an OpenType FontFile3 with glyf outlines.'],
      ['FontFile2',['Length2','Length3','Subtype'],'A TrueType font program has no Type 1 encrypted and fixed-content segments. The embedding subtype is specified only for FontFile3.'],
      ['FontFile3OpenType',['Length2','Length3'],'An OpenType sfnt program has no Type 1 encrypted or fixed-content segment, including when it embeds CFF outlines.'],
      ['FontFileType1',['Subtype'],'The plain Type 1 program uses FontFile with no embedding subtype. The Type1C embedding subtype belongs to FontFile3.'],
    ].map(([schema,keys,reason])=>({
      scope:'no-defined-behavior',schema,keys,clause:'Adobe PDF Reference 1.2 §7.9 and ISO 32000-2 §9.9.1 Tables 124 and 125',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.2.pdf#page=167',reason,
    })),
    ...['FontFile3CIDType0','FontFile3Type1'].map(schema=>({
      scope:'no-defined-behavior',schema,keys:['Length1','Length2','Length3'],
      clause:'ISO 32000-1 and ISO 32000-2 §9.9.1',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=299',
      reason:'The three Type 1 program section lengths have no defined meaning for compact CFF font streams. Adobe historical references described them as unnecessary, and ISO 32000-1 and -2 explicitly disallow them.',
    })),
    {scope:'outside-page-pdf-corpus',schema:'SignatureReferenceIdentity',
      clause:'Adobe PDF Reference 1.7 §8.7.1 p. 737',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.7old.pdf#page=737',
      reason:'The documented signing target for Identity is the FDF catalog. A rendered page PDF cannot witness this signing path.'},
    {scope:'forbidden-from-2.0',schema:'XRefStream',keys:['F','FFilter','FDecodeParms'],clause:'ISO 32000-2 §7.5.8.2 and Table 5',
      source:'https://pdf-issues.pdfa.org/32000-2-2020/clause07.html#7582-cross-reference-stream-dictionary',
      reason:'PDF 2.0 forbids F for an xref stream, so the two external filter keys also have no applicable input. Keep historical rows open.'},
    {scope:'unreachable-in-conforming-pdf',schema:'AnnotPopup',keys:['AP','AS'],
      clause:'Adobe PDF 1.3 §7.4.5 Table 7.22, PDF 1.4 §8.4.5 Table 8.24, PDF 1.5–1.6 §8.4.5 Table 8.30, ISO 32000-1 §12.5.6.14 Table 182, ISO 32000-2 §12.5.6.14 Table 186',
      source:'https://pdfa.org/resource/pdf-specification-archive/',
      reason:'A Popup has no appearance stream of its own throughout its standard history. AS only selects a member of an AP appearance subdictionary, so a Popup has no conforming appearance state to witness.'},
    {scope:'unreachable-in-conforming-pdf',schema:'DocTimeStamp',keys:['Cert','Reference','Changes','R','Prop_AuthTime','Prop_AuthType'],
      clause:'ISO 32000-2 §12.8.5.2 and Table 255 and ETSI TS 102 778-4 Annex A.2 and ETSI EN 319 142-1 §5.4.3',
      source:'https://www.etsi.org/deliver/etsi_en/319100_319199/31914201/01.03.01_60/en_31914201v010301p.pdf#page=16',
      reason:'The published PDF 1.7 and PDF 2.0 time-stamp profiles prohibit these keys. Under ISO PDF 2.0, the five authentication or signature entries are forbidden with the standard ETSI.RFC3161 subfilter. Top-level R is forbidden since PDF 1.5.'},
    {scope:'ignore-only-compatibility',schema:'DocTimeStamp',keys:['Name','M','Location','Reason','ContactInfo'],
      clause:'ISO 32000-2 §12.8.5.2 and Table 255 and ETSI TS 102 778-4 Annex A.2 and ETSI EN 319 142-1 §5.4.3',
      source:'https://www.etsi.org/deliver/etsi_ts/102700_102799/10277804/01.01.02_60/ts_10277804v010102p.pdf#page=15',
      reason:'Writers should omit these entries and readers should ignore them in a document time-stamp. A compatibility witness may establish only that the values are ignored.'},
  ];
  for (const [schema,key,clause,source,reason] of [
    ['FilterCCITTFaxDecode','Blackls1','Adobe PDF Reference 1.0 Table 4.5 and ISO 32000-2 Table 11',
      'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.0.pdf#page=50',
      'The standard fax option is BlackIs1 with an uppercase I. The alias belongs to the Arlington Malforms compatibility set.'],
    ['OptContentCreatorInfo','SubType','Adobe PDF Reference 1.5 Table 4.49 and ISO 32000-1 Table 98',
      'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.5_v6.pdf#page=364',
      'The CreatorInfo key is Subtype. The capitalization variant belongs to the Arlington Malforms compatibility set.'],
  ]) {
    const row=definitions.get(schema)?.rows.find(entry=>entry.key===key);
    if (row?.since.startsWith('fn:Extension(Malforms')) {
      standardsApplicability.push({scope:'unreachable-in-conforming-pdf',schema,keys:[key],clause,source,reason});
    }
  }
  const cidFontParents=[...definitions.values()].flatMap(schema=>schema.rows.filter(row=>/\bFontFile\b/u.test(row.link))
    .map(row=>schema.name+'.'+row.key)).sort();
  if (cidFontParents.join(',')==='FontDescriptorCIDType0.FontFile,FontDescriptorCIDType2.FontFile') {
    standardsApplicability.push({scope:'unreachable-in-conforming-pdf',schema:'FontFile',parentRows:cidFontParents,
      clause:'Adobe PDF Reference 1.2 §7.9.1, §7.9.3 and ISO 32000-2 Table 124',
      source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.2.pdf#page=167',
      reason:'Both pinned inbound edges attach a plain FontFile to a CIDFont descriptor. Adobe PDF 1.2 and the ISO embedding tables use separate CIDFont representations. The legal Type 1 FontFile uses the FontFileType1 row.'});
  }
  const resourceXobjects=definitions.get('XObjectMap')?.rows.find(row=>row.key==='*');
  if (resourceXobjects && !resourceXobjects.link.includes('XObjectImageMask')) {
    resourceXobjects.link=resourceXobjects.link.replace('XObjectImage,','XObjectImage,XObjectImageMask,');
    standardsCorrections.push({schema:'XObjectMap',key:'*',clause:'ISO 32000-2 §8.9.6.2 and Table 87',
      reason:'A stencil image painted by Do is a valid named XObject resource.'});
  }
  const soundRate=definitions.get('SoundObject')?.rows.find(row=>row.key==='R');
  if (soundRate?.required==='TRUE') {
    soundRate.required='fn:IsRequired(fn:Not(fn:IsPresent(F)))';
    standardsCorrections.push({schema:'SoundObject',key:'R',clause:'ISO 32000-1 §13.3 and Adobe PDF Reference 1.7 §9.2',
      reason:'A self-describing sound file under F supplies its sample rate.'});
  }
  const material=definitions.get('RichMediaParams')?.rows.find(row=>row.key==='BindingMaterial');
  if (material) {
    material.key='BindingMaterialName';
    standardsCorrections.push({schema:'RichMediaParams',key:'BindingMaterialName',clause:'Adobe Extension Level 3 Table 9.51c',
      reason:'Use the material name key as published.'});
  }
  const viewInstance=definitions.get('ViewParams')?.rows.find(row=>row.key==='Instance');
  if (viewInstance?.indirect==='FALSE') {
    viewInstance.indirect='TRUE';
    standardsCorrections.push({schema:'ViewParams',key:'Instance',clause:'Adobe Extension Level 3 Table 9.51g and ISO 32000-2 Table 345',
      reason:'Instance is an indirect reference to a rich media instance in the annotation.'});
  }
  for (const key of ['Cert','CRL','OCSP','TU','TS']) {
    const row=definitions.get('VRI')?.rows.find(item=>item.key===key);
    if (!row?.special.includes('fn:Extension(ETSI_PAdES,')) continue;
    if (['Cert','CRL','OCSP'].includes(key)) {
      row.required='FALSE';
      row.special='[fn:Eval(fn:ArrayLength('+key+')>0)]';
    } else {
      row.special='[fn:Not(fn:IsPresent('+(key==='TU'?'TS':'TU')+'))]';
    }
    standardsCorrections.push({schema:'VRI',key,clause:'ETSI EN 319 142-1 V1.3.1 §5.4.2.3 and ISO 32000-2 Table 262',
      reason:'These value constraints also apply to native PDF 2.0. DSS evidence for other signatures leaves this VRI entry optional.'});
  }
  standardsCorrections.push({schema:'GraphicsStateParameter',key:'AAPL:ST',clause:'Apple Quartz 2D Programming Guide, Shadows',
    reason:'This legacy PDF 1.2 extension is witnessed by its own prefixed graphics-state key, before Catalog Extensions existed.'});
  const halftoneLength=definitions.get('HalftoneType16')?.rows.find(row=>row.key==='DL');
  if (halftoneLength?.special==='[fn:Eval(@DL==(2 * (@Width * @Height)+(@Width2 * @Height2)))]') {
    halftoneLength.special='[fn:Eval(((fn:IsPresent(Width2) || fn:IsPresent(Height2)) && (@DL==2*(@Width*@Height+@Width2*@Height2))) || (fn:Not(fn:IsPresent(Width2) || fn:IsPresent(Height2)) && (@DL==2*@Width*@Height)))]';
    standardsCorrections.push({schema:'HalftoneType16',key:'DL',clause:'Adobe PDF Reference 1.7 §6.4.4 pp. 503–504',
      reason:'An optional second rectangle adds two bytes for each threshold, just as the first rectangle does.'});
  }
  const historicalPostScriptSubtype=definitions.get('XObjectFormPSpassthrough')?.rows.find(row=>row.key==='Subtype');
  if (historicalPostScriptSubtype?.values==='[PS]') {
    historicalPostScriptSubtype.values='[Form]';
    standardsCorrections.push({schema:'XObjectFormPSpassthrough',key:'Subtype',clause:'Adobe PDF Reference 1.2 §7.11.5, p. 182',
      reason:'Pure PostScript passthrough uses a Form wrapper with Subtype2 PS and an indirect PS stream.'});
  }
  for (const schema of ['XObjectFormPS','XObjectFormPSpassthrough']) {
    const file=definitions.get(schema)?.rows.find(row=>row.key==='F');
    if (file?.since!=='1.1') continue;
    file.since='1.2';
    standardsCorrections.push({schema,key:'F',clause:'Adobe PDF Reference 1.2 §4.2 Table 4.2, p. 48',
      reason:'The external file specification on an ordinary stream was added in PDF 1.2.'});
  }
  for (const schema of ['Target','TargetEmbedded']) {
    const table=definitions.get(schema);
    const name=table?.rows.find(row=>row.key==='N');
    if (!name) continue;
    name.required='fn:IsRequired((@R==C) && fn:Not(fn:IsPresent(P) || fn:IsPresent(A)))';
    if (schema==='Target') name.special='[fn:Eval((@R==C) && fn:InNameTree(trailer::Catalog::Names::EmbeddedFiles))]';
    else table.rows.find(row=>row.key==='T').link='[TargetEmbedded]';
    standardsCorrections.push({schema,key:'N',clause:'ISO 32000-2 Table 205',
      reason:'A parent step has no file selector. A child step without a page and annotation selects an embedded-file name.'});
  }
  const targetAnnotation=definitions.get('Target')?.rows.find(row=>row.key==='A');
  if (targetAnnotation?.values.includes('fn:PageProperty')) {
    targetAnnotation.values='[fn:Eval(fn:LocalTargetAnnotation())];[fn:Eval(fn:LocalTargetAnnotation())]';
    standardsCorrections.push({schema:'Target',key:'A',clause:'ISO 32000-2 Table 205',
      reason:'Resolve the selected page, then require a FileAttachment by index or by matching its annotation name.'});
  }
  const popupParent=definitions.get('AnnotPopup')?.rows.find(row=>row.key==='Parent');
  if (popupParent?.link && !popupParent.link.includes('AnnotPolyLine')) {
    // Table 186 refers to the associated annotation. PolyLine is a markup annotation under 12.5.6.2 and 12.5.6.9.
    popupParent.link=popupParent.link.replace('AnnotPolygon)','AnnotPolygon),fn:SinceVersion(1.5,AnnotPolyLine)');
    standardsCorrections.push({schema:'AnnotPopup',key:'Parent',clause:'ISO 32000-2 12.5.6.2, 12.5.6.9 and Table 186',
      reason:'Include the PolyLine markup subtype as a valid parent of its popup.'});
  }
  for (const schema of ['AnnotPolygon','AnnotPolyLine']) {
    const path=definitions.get(schema)?.rows.find(row=>row.key==='Path');
    if (path?.special==='[fn:Not(fn:IsPresent(Vertices))]') {
      path.special='';
      standardsCorrections.push({schema,key:'Path',clause:'ISO 32000-2 Table 181, approved errata 444',
        reason:'An existing Vertices entry is ignored when Path is present.'});
    }
  }
  const processingColorant=definitions.get('GTS_ProcStepsGroup')?.rows.find(row=>row.key==='GTS_ProcStepsColorants');
  if (processingColorant) {
    processingColorant.key='GTS_ProcStepsColorant';
    processingColorant.required='fn:IsRequired((@GTS_ProcStepsGroup==PlateMaking) && ((@GTS_ProcStepsType==Cutting) || (@GTS_ProcStepsType==Bleed) || (@GTS_ProcStepsType==NoMark)))';
    processingColorant.special=processingColorant.special.replaceAll('GTS_ProcStepsColorants','GTS_ProcStepsColorant');
    standardsCorrections.push({schema:'GTS_ProcStepsGroup',key:'GTS_ProcStepsColorant',clause:'ISO 19593-1:2026 Table 2 and 7.3.3',
      reason:'Use the singular key and apply the required colorant to the specified PlateMaking types.'});
  }

  return { standardsCorrections, standardsApplicability };
}

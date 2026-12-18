import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, relative, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { evaluateArlington, evaluateArlingtonOptions, inactive, unknown, validArlingtonDate } from './pdf-arlington-predicates.mjs';

// Inventory native PDF objects using Arlington's linked definitions. Conditional grammar rules are recorded with each witness.
const [arlington, report, ...inputs] = process.argv.slice(2).map(value => resolve(value));
if (!inputs.length) throw new Error('Usage: node check-pdf-arlington-coverage.mjs ARLINGTON_CHECKOUT OUTPUT_DIRECTORY PDF_OR_DIRECTORY ...');
const grammar = join(arlington, 'tsv/latest');
const repository = spawnSync('git', ['-C',arlington,'rev-parse','--show-toplevel'], { encoding:'utf8' });
const checkout = repository.status===0 && resolve(repository.stdout.trim())===arlington
  ? spawnSync('git', ['-C',arlington,'rev-parse','--verify','HEAD'], { encoding:'utf8' }) : undefined;
const revision = checkout?.status===0 ? checkout.stdout.trim() : process.env.MOKREW_ARLINGTON_REVISION;
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=path=>import(pathToFileURL(join(runtime,path)).href);
const { parsePdfDocumentModel }=await load('document/pdfDocumentModel.js');
const requireAst=process.env.MOKREW_ARLINGTON_REQUIRE_AST==='1';
const documentAst=requireAst ? await load('document/pdfDocumentAst.js') : undefined;
const { loadCertificateProtectedPdf, loadProtectedPdfForReading }=await load('document/pdfDocumentAccess.js');
const { isPdfRef, isPdfDict, isPdfStream, isPdfName }=await load('syntax/pdfValues.js');
const { extractPdfAcroFormFields }=await load('document/pdfAcroformStructure.js');
const { extractPdfLogicalStructure }=await load('document/pdfLogicalStructure.js');
const { extractPdfDestinationSnapshot }=await load('document/pdfDestinationStructure.js');
const { inspectPdfLinearization }=await load('document/pdfLinearization.js');
const { effectivePdfVersion, extractPdfSyntax }=await load('document/pdfDocumentHeader.js');
const { extractPdfMetadata }=await load('document/pdfMetadataStructure.js');
const { collectPdfNameTree }=await load('document/pdfDocumentStructureHelpers.js');
const { collectPdfNumberTree }=await load('document/pdfCatalogResources.js');
const { decodePdfStream }=await load('content/pdfStreamContexts.js');
const { parsePdfContentStreamAst }=await load('content/pdfContentStream.js');
const { cffFontForDefinition,cidToGidMapForDefinition,trueTypeFontForDefinition,type1FontForDefinition }=await load('font/pdfEmbeddedFonts.js');
const { parsePdfToUnicodeCMap }=await load('font/pdfToUnicodeCmap.js');
const { decodePdfTextString }=await load('syntax/pdfTextString.js');

function initials(source) {
  return readFileSync(source,'utf8').replace(/^\ufeff/u,'').trimEnd().split(/\r?\n/u)
    .slice(1).filter(Boolean).map(line=>line.split('\t'));
}

const definitions=new Map(readdirSync(grammar).filter(file=>file.endsWith('.tsv')).sort().map(file=>{
  const name=file.slice(0,-4);
  const rows=initials(join(grammar,file)).map(([key,type,since,deprecated,required,indirect,inherited,defaultValue,values,special,link,note])=>({
    key,type,since,deprecated,required,indirect,inherited,defaultValue,values,special,link,note,witnesses:new Map(),ruleResults:new Map(),
  }));
  const array=rows.some(row=>/^\d+\*?$/u.test(row.key)) || rows[0]?.key==='*' && (name.startsWith('ArrayOf') || name.endsWith('Array'));
  return [name,{name,rows,array,witnesses:new Map()}];
}));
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
    reason:'ToUnicode maps character codes at the containing Type 0 font, not at its descendant. CIDToGIDMap addresses glyph indices only in a Type 2 CIDFont.',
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
    clause:'ISO 32000-2 §12.8.5.2 and Table 255; ETSI TS 102 778-4 Annex A.2; ETSI EN 319 142-1 §5.4.3',
    source:'https://www.etsi.org/deliver/etsi_en/319100_319199/31914201/01.03.01_60/en_31914201v010301p.pdf#page=16',
    reason:'The published PDF 1.7 and PDF 2.0 time-stamp profiles prohibit these keys. Under ISO PDF 2.0, the five authentication or signature entries are forbidden with the standard ETSI.RFC3161 subfilter. Top-level R is forbidden since PDF 1.5.'},
  {scope:'ignore-only-compatibility',schema:'DocTimeStamp',keys:['Name','M','Location','Reason','ContactInfo'],
    clause:'ISO 32000-2 §12.8.5.2 and Table 255; ETSI TS 102 778-4 Annex A.2; ETSI EN 319 142-1 §5.4.3',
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
const validTypes=new Set(['array','boolean','bitmask','date','dictionary','integer','matrix','name','name-tree','null','number','number-tree',
  'rectangle','stream','string','string-ascii','string-byte','string-text']);
const identityKeys=new Set(['Type','Subtype','S','FT','Filter','SubFilter','CFM','FunctionType','ShadingType','PatternType',
  'HalftoneType','PaintType','FontType','FormType','CMapType','TransformMethod']);
const filterAbbreviations=new Map([['CCF','CCITTFaxDecode'],['Fl','FlateDecode'],['DCT','DCTDecode'],['LZW','LZWDecode']]);
const filtersWithDefaults=new Set(['ASCIIHexDecode','ASCII85Decode','LZWDecode','FlateDecode','RunLengthDecode',
  'CCITTFaxDecode','JBIG2Decode','DCTDecode','JPXDecode','Crypt','BrotliDecode']);
const checkedKeys=['type','since','deprecated','required','indirect','inherited','defaultValue','values','special','link','note'];
const unmatched=new Map();
const requiredAbsences=new Map();
const samples=[];
const credentialFile=process.env.MOKREW_ARLINGTON_CREDENTIALS;
const credentials=credentialFile ? JSON.parse(readFileSync(credentialFile,'utf8')) : {};

function grantedXrefFiles(entries) {
  if (!Array.isArray(entries) || !entries.length) throw new Error('Missing explicit cross-reference sidecar manifest');
  const files=new Map();
  for (const {name,path,sha256} of entries) {
    if (name!==basename(path) || files.has(name)) throw new Error('Invalid cross-reference sidecar manifest entry');
    const bytes=readFileSync(resolve(dirname(resolve(credentialFile)),path));
    if (createHash('sha256').update(bytes).digest('hex')!==sha256) throw new Error('Cross-reference sidecar digest mismatch');
    files.set(name,bytes);
  }
  return files;
}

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

function chosenTypes(row,value) {
  return variants(row.type).map((branch,index)=>({branch,index,kinds:[...(branch.match(/[a-z-]+/gu) ?? [])].filter(word=>validTypes.has(word))}))
    .flatMap(({branch,index,kinds})=>kinds.filter(kind=>typeMatches(kind,value)).map(kind=>({branch,index,kind})));
}

function allowedLiterals(valueSet) {
  if (!valueSet || !/^\[[A-Za-z0-9_.+*,-]+\]$/u.test(valueSet)) return;
  const values=valueSet.slice(1,-1).split(',');
  if (!values.includes('*')) return values;
}

function literal(value) {
  if (isPdfName(value)) return value.value;
  if (typeof value==='number' || typeof value==='boolean' || value===null) return String(value);
}

function branchRule(text,index) {
  const branches=variants(text);
  return (branches[index] ?? (branches.length===1 ? branches[0] : '')).trim();
}

function requiresReference(expression,context) {
  if (expression==='TRUE' || expression==='[TRUE]') return 'indirect';
  if (!expression || expression==='FALSE' || expression==='[FALSE]' || expression==='[]') return 'either';
  const predicate=/(?:^|\[)fn:MustBe(Direct|Indirect)\(/u.exec(expression);
  if (!predicate) return unknown;
  const result=evaluateArlington(expression.startsWith('[') ? expression.slice(1,-1) : expression,context);
  if (result===true) return predicate[1].toLowerCase();
  return result===false || result===inactive ? 'either' : unknown;
}

function choose(candidates,value,document) {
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
  if (isPdfDict(value) && kinds.length===2 && kinds.every(item=>['Bead','BeadFirst'].includes(item.name))) {
    const thread=document.resolve(value.entries.T);
    const first=isPdfDict(thread) && document.resolve(thread.entries.F)===value;
    return kinds.find(item=>item.name===(first?'BeadFirst':'Bead'));
  }
  if (kinds.some(candidate=>candidate.name==='CryptFilterMap') && kinds.some(candidate=>candidate.name==='CryptFilterPublicKeyMap')) {
    return kinds.find(candidate=>candidate.name===(document.security.publicKeyHandler ? 'CryptFilterPublicKeyMap' : 'CryptFilterMap'));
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

let verifyingSave=false;
function record(witnesses,key,evidence) {
  if (verifyingSave) return;
  const existing=witnesses.get(key);
  if (existing) existing.count++;
  else witnesses.set(key,{...evidence,count:1});
}

function fieldResult(row,raw,value,context,linkedType) {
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

function links(row,typeIndex) {
  const branches=variants(row.link);
  return [...new Set((branches[typeIndex] ?? (branches.length===1 ? branches[0] : '')).match(/[A-Za-z0-9_]+/gu) ?? [])]
    .flatMap(name=>definitions.has(name) ? [definitions.get(name)] : []);
}

function matchDecodeFilter(candidates, name, version) {
  const filter = name === 'BrotliDecode' && version >= 2 ? 'FlateDecode' : name && (filterAbbreviations.get(name) ?? name);
  const matching = candidates.find(candidate=>candidate.name==='Filter'+filter);
  return matching ? [matching] : candidates;
}

function fieldDefinition(field) {
  if (field.type==='Btn') {
    const flags=field.flags ?? 0;
    if (flags & (1<<16)) return 'FieldBtnPush';
    if (flags & (1<<15)) return 'FieldBtnRadio';
    return 'FieldBtnCheckbox';
  }
  return {Tx:'FieldTx', Ch:'FieldChoice', Sig:'FieldSig'}[field.type] ?? 'Field';
}

function extensionDeclarations(document) {
  // Syntax extraction also walks the page tree. Keep catalog evidence optional for repair inputs.
  let declarations=[];
  let catalogReadable=true;
  if (document.catalog.entries.Extensions!==undefined) {
    try { declarations=extractPdfSyntax(document).extensions }
    catch { catalogReadable=false }
  }
  const observed=(prefix,baseVersion,level)=>declarations.some(entry=>
    entry.prefix===prefix && entry.baseVersion===baseVersion && entry.level===level && entry.versionMatches && entry.revisionMatches);
  const metadata=extractPdfMetadata(document);
  const profile=metadata.declarations;
  const extensions=new Map();
  const add=(name,declared)=>{ if (declared) extensions.set(name,true) };
  const catalogExtension=(name,declared)=>{ if (catalogReadable) extensions.set(name,declared) };
  catalogExtension('ADBE_Extn3',[3,5,8].some(level=>observed('ADBE','1.7',level)));
  catalogExtension('ADBE_Extn5',[5,8].some(level=>observed('ADBE','1.7',level)));
  catalogExtension('ETSI_PAdES',observed('ESIC','1.7',1) || observed('ESIC','1.7',2) || observed('ADBE','1.7',8));
  add('ISO_19005_3',profile.some(item=>item.family==='PDF/A' && /^PDF\/A-3[abu]?$/iu.test(item.label)));
  add('PDF_X',profile.some(item=>item.family==='PDF/X'));
  add('WTPDF',profile.some(item=>item.family==='WTPDF' || item.family==='PDF/UA' && item.part===2));
  add('EAPDF_1',profile.some(item=>item.family==='EA-PDF' && item.part===1) &&
    profile.some(item=>item.family==='PDF/A' && /^PDF\/A-(?:3[au]|4[fe]?)$/iu.test(item.label)));
  // The pinned alias covers the ISO 16612 profiles that require a DPart node-name list.
  const pdfVt=profile.some(item=>item.family==='PDF/VT' && /^PDF\/VT-(?:1|2s?|3)$/iu.test(item.label));
  if (pdfVt || document.catalog.entries.Metadata===undefined || metadata.metadata?.declarations) extensions.set('PDF_VT2',pdfVt);
  // ISO 21812-1:2019 clause 5 identifies print product metadata by its GTSm developer extension.
  add('ISO_21812',declarations.some(entry=>entry.prefix==='GTSm' && entry.baseVersion==='1.7'
    && entry.level===1 && entry.versionMatches));
  const layers=document.resolve(document.catalog.entries.OCProperties);
  const groups=document.resolve(isPdfDict(layers) ? layers.entries.OCGs : undefined);
  const processingGroups=new Set(['Structural','Dimensions','Braille','Legend','Positions','White','Varnish','Primer','PlateMaking']);
  add('ISO_19593',Array.isArray(groups) && groups.some(raw=>{
    const group=document.resolve(raw);
    if (!isPdfDict(group) || literal(document.resolve(group.entries.Type))!=='OCG') return false;
    const metadata=document.resolve(group.entries.GTS_Metadata);
    return isPdfDict(metadata) && processingGroups.has(literal(document.resolve(metadata.entries.GTS_ProcStepsGroup)));
  }));
  for (const level of [24064,32001,32002,32003,32004,32007]) catalogExtension('ISO_TS_'+level,observed('ISO_','2.0',level));
  return extensions;
}

function hexStringAt(document,frame,key,raw) {
  function lexicalSource(ref) {
    if (!isPdfRef(ref)) return;
    try { return document.inspectObjectSyntax(ref.objectNumber+' '+ref.generationNumber); }
    catch { return undefined; }
  }
  const indirect=lexicalSource(raw);
  if (indirect) {
    const token=indirect.tokens[0];
    return token?.kind==='hex-string' ? true : token?.kind==='literal-string' ? false : unknown;
  }
  const source=lexicalSource(frame.raw);
  if (!source || source.space!=='file' || source.tokens[0]?.kind!=='dict') return unknown;
  const direct=[];
  let end=-1;
  for (const token of source.tokens.slice(1)) {
    if (token.span.startOffset<end) continue;
    direct.push(token);
    end=token.span.endOffset;
  }
  for (let index=0;index+1<direct.length;index+=2) {
    const name=direct[index];
    if (name.kind!=='name' || document.originalBytes.toString('latin1',name.span.startOffset,name.span.endOffset)!=='/'+key) continue;
    const value=direct[index+1];
    if (value.kind==='hex-string') return true;
    if (value.kind==='literal-string') return false;
  }
  return unknown;
}

function mappedLatinOutline(document,stream,codeBytes,font,glyphAtCode) {
  if (!isPdfStream(stream)) return false;
  const map=parsePdfToUnicodeCMap(stream,document.objects);
  // In this proof path, inspect one unambiguous codespace and its native character width.
  if (map?.spaces.length!==1 || map.spaces[0].bytes!==codeBytes) return false;
  const {min,max}=map.spaces[0];
  for (let code=min;code<=max;code++) {
    const text=map.get(code.toString(16).padStart(codeBytes*2,'0').toUpperCase());
    if (typeof text!=='string' || !text.length
      || ![...text].every(character=>/\p{Letter}/u.test(character) && /\p{Script=Latin}/u.test(character))) continue;
    const glyph=glyphAtCode(code);
    if (Number.isInteger(glyph) && glyph>0 && font.glyphPath(glyph)?.some(command=>
      ['lineTo','quadraticCurveTo','bezierCurveTo'].includes(command.type))) return true;
  }
  return false;
}

function fontHasLatinChars(document,frame) {
  if (literal(document.resolve(frame.entries.Type))!=='FontDescriptor') return unknown;
  const font={kind:'dict',entries:{FontDescriptor:frame.raw}};
  const latin='ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyzÀÉÑÜßāčğœƵ';
  try {
    const parent=frame.parent?.entries;
    const subtype=literal(document.resolve(parent?.Subtype));
    const baseFont=literal(document.resolve(parent?.BaseFont));
    if (subtype==='Type1' && !['FontFile','FontFile2','FontFile3'].some(key=>frame.entries[key]!==undefined)
      && /^(?:Times-(?:Roman|Bold|Italic|BoldItalic)|(?:Helvetica|Courier)(?:-Bold|-Oblique|-BoldOblique)?)$/u.test(baseFont)) return true;
    if (subtype==='Type3') {
      const characters=document.resolve(parent.CharProcs);
      const encoding=document.resolve(parent.Encoding);
      const differences=isPdfDict(encoding) ? document.resolve(encoding.entries.Differences) : undefined;
      if (isPdfDict(characters) && Array.isArray(differences) && differences.some(item=>{
        const glyph=literal(document.resolve(item));
        return typeof glyph==='string' && /^[A-Za-z]$/u.test(glyph)
          && isPdfStream(document.resolve(characters.entries[glyph]));
      })) return true;
    }
    const trueType=trueTypeFontForDefinition(document.objects,font);
    if (trueType && [...latin].some(character=>trueType.glyphIndexForCodePoint(character.codePointAt(0))>0)) return true;
    const cff=cffFontForDefinition(document.objects,font);
    const named=cff ?? type1FontForDefinition(document.objects,font);
    if (named && [...latin.slice(0,52)].some(character=>named.glyphIndexForGlyphName(character)>0)) return true;
    const composite=frame.parent?.parent?.parent?.entries;
    const encoding=literal(document.resolve(composite?.Encoding));
    const toUnicode=document.resolve(composite?.ToUnicode);
    const ownerAnchored=document.resolve(parent?.FontDescriptor)===frame.value;
    if (trueType && ownerAnchored && subtype==='TrueType') {
      const flags=literal(document.resolve(frame.entries.Flags));
      const implicitEncoding=document.resolve(parent.Encoding)===undefined || Number.isInteger(flags) && (flags & 4)!==0;
      if (implicitEncoding && mappedLatinOutline(document,document.resolve(parent.ToUnicode),1,trueType,
        code=>trueType.glyphIndexForEncodedCode(code))) return true;
    }
    const descendants=document.resolve(composite?.DescendantFonts);
    if (trueType && ownerAnchored && subtype==='CIDFontType2' && parent.CIDToGIDMap!==undefined
      && ['Identity-H','Identity-V'].includes(encoding) && Array.isArray(descendants) && descendants.length===1
      && document.resolve(descendants[0])===frame.parent.value) {
      const cidToGid=cidToGidMapForDefinition(document.objects,frame.parent.value);
      if (cidToGid && mappedLatinOutline(document,toUnicode,2,trueType,code=>cidToGid==='identity' ? code : cidToGid.get(code))) return true;
    }
    if (cff && ['Identity-H','Identity-V'].includes(encoding) && isPdfStream(toUnicode)) {
      const mappings=parsePdfToUnicodeCMap(toUnicode,document.objects);
      if (mappings) for (let code=0;code<=0xffff;code++) {
        const text=mappings.get(code.toString(16).padStart(4,'0').toUpperCase());
        if (typeof text!=='string' || !/\p{Script=Latin}/u.test(text)) continue;
        const glyph=cff.glyphIndexForCid(code);
        if (glyph>0 && cff.glyphPath(glyph)) return true;
      }
    }
  } catch { /* An unreadable font does not establish its repertoire. */ }
  return unknown;
}

function pageOwnedMarkedContent(document,page) {
  const resolve=value=>document.resolve(value);
  const raw=resolve(page.dict.entries.Contents);
  if (raw==null && page.dict.entries.Contents!=null) return;
  const streams=Array.isArray(raw) ? raw : raw==null ? [] : [page.dict.entries.Contents];
  const properties=document.resolve(page.resources?.entries.Properties);
  const marked=new Map(), markedStack=[];
  const incomplete=()=>({marked,complete:false});
  function remember({mcid,contentRef}) {
    if (mcid===undefined) return;
    const locations=marked.get(mcid) ?? [];
    locations.push(contentRef);
    marked.set(mcid,locations);
  }
  for (const streamRef of streams) {
    const source=resolve(streamRef);
    if (!isPdfStream(source)) return incomplete();
    let ast;
    try { ast=parsePdfContentStreamAst(decodePdfStream(source,document.objects)); }
    catch { return incomplete(); }
    const contentRef=isPdfRef(streamRef) ? `${streamRef.objectNumber}:${streamRef.generationNumber}` : undefined;
    for (const node of ast.nodes) {
      if (!['BDC','BMC','DP','EMC'].includes(node.operator)) continue;
      if (node.operandError) return incomplete();
      if (node.operator==='EMC') {
        const entry=markedStack.pop();
        if (!entry) return incomplete();
        remember(entry);
        continue;
      }
      const [tag,property]=node.operands;
      const artifact=literal(tag)==='Artifact' || markedStack.at(-1)?.artifact===true;
      let mcid;
      if (!artifact && node.operator!=='BMC') {
        const settings=isPdfName(property) ? resolve(properties?.entries?.[property.value]) : property;
        if (!isPdfDict(settings)) return incomplete();
        if (Object.hasOwn(settings.entries,'MCID')) {
          mcid=resolve(settings.entries.MCID);
          if (!Number.isSafeInteger(mcid) || mcid<0) return incomplete();
        }
      }
      const claim={artifact,mcid,contentRef};
      if (node.operator==='DP') remember(claim);
      else markedStack.push(claim);
    }
    if (ast.trailingOperandCount) return incomplete();
  }
  return {marked,complete:markedStack.length===0};
}

function pageStructureParent(document,page,getParentTree,getLogicalStructure) {
  const root=document.resolve(document.catalog.entries.StructTreeRoot);
  const key=document.resolve(page.dict.entries.StructParents);
  if (root===undefined && !Object.hasOwn(document.catalog.entries,'StructTreeRoot')) {
    return {required:false,...(Number.isSafeInteger(key) && key>=0 ? {dangling:{key,registeredSlots:0}} : {})};
  }
  if (!isPdfDict(root) || !isPdfRef(page.pageRef)) return {required:unknown};
  const owned=pageOwnedMarkedContent(document,page);
  if (!owned) return {required:unknown};
  const pageRef=`${page.pageRef.objectNumber}:${page.pageRef.generationNumber}`;
  const elements=getLogicalStructure()?.elements ?? [];
  const candidates=elements.flatMap(element=>!element.ref || element.mismatchedParent ? [] : element.kids.flatMap(kid=>{
    const locations=owned.marked.get(kid.mcid);
    return kid.pageRef===pageRef && locations?.length===1 && (!kid.streamRef || kid.streamRef===locations[0])
      ? [{owner:element.ref,mcid:kid.mcid}] : [];
  }));
  if (!Object.hasOwn(page.dict.entries,'StructParents')) {
    return {required:candidates.length ? true : !owned.complete || owned.marked.size ? unknown : false};
  }
  if (!Number.isSafeInteger(key) || key<0) return {required:unknown};
  const matches=getParentTree(root.entries.ParentTree).entries.filter(item=>item.key===key);
  if (matches.length!==1) return {required:unknown};
  const links=document.resolve(matches[0].value);
  if (!Array.isArray(links)) return {required:unknown};
  if (candidates.some(({owner,mcid})=>{
    const ref=links[mcid];
    return isPdfRef(ref) && `${ref.objectNumber}:${ref.generationNumber}`===owner;
  })) return {required:true};
  if (!owned.complete || owned.marked.size) return {required:unknown};
  const registeredSlots=links.filter(link=>link!==null).length;
  return {required:false,dangling:{key,registeredSlots,physicalMarkedContent:0}};
}

function audit(document,sample,sourceDocument=document,observe) {
  const versionText=effectivePdfVersion(document);
  const version=/^(?:1\.[0-7]|2\.0)$/u.test(versionText) ? Number(versionText) : undefined;
  sample.version=version;
  const resolveValue=value=>document.resolve(value);
  const eof=document.originalBytes.lastIndexOf('%%EOF');
  const headerOffset=document.header.span?.startOffset;
  const fileSize=eof>=0 && Number.isInteger(headerOffset) && eof>=headerOffset ? eof+5-headerOffset : undefined;
  const extensions=extensionDeclarations(document);
  const hybridTrailers = new Set(document.xref.sections.flatMap(section=>{
    const entries=section.trailer?.entries;
    const checksum=literal(entries?.DocChecksum);
    const sidecars=document.resolve(entries?.AdditionalStreams);
    if (typeof checksum!=='string' || !/^[\da-f]{32}$/iu.test(checksum) || !Array.isArray(sidecars) ||
        sidecars.length===0 || sidecars.length%2!==0) return [];
    const offset=document.originalBytes.indexOf(Buffer.from('\ntrailer\n'),section.startOffset)+1;
    if (offset<=section.startOffset || createHash('md5').update(document.originalBytes.subarray(0,offset)).digest('hex')!==checksum.toLowerCase()) return [];
    return [section.trailer];
  }));
  const encryptionDictionary=document.resolve(document.trailer.entries.Encrypt);
  const trailerId=document.resolve(document.trailer.entries.ID);
  const verifiedAuthCode=document.security.integrity?.status==='validated'
    ? document.resolve(document.trailer.entries.AuthCode) : undefined;
  const trailerFrame={value:document.trailer,entries:document.trailer.entries,definition:definitions.get('FileTrailer')};
  const evaluation={resolve:resolveValue,version,extensions,trailerFrame,fileSize,encrypted:document.security.encrypted,
    locked:document.security.encrypted && document.security.decryption.status!=='authenticated'};
  const visited=new WeakMap();
  const seenTrees=new WeakSet();
  const fontRepertoire=new WeakMap();
  const pageStructures=new WeakMap();
  let pageIndex;
  let parentTree;
  let logicalStructure;
  evaluation.fontHasLatinChars=frame=>{
    if (!fontRepertoire.has(frame.value)) fontRepertoire.set(frame.value,fontHasLatinChars(document,frame));
    return fontRepertoire.get(frame.value);
  };
  evaluation.localTargetAnnotation=(frame,value)=>{
    const action=frame.parent?.entries;
    if (evaluation.locked || literal(document.resolve(action?.S))!=='GoToE' || action.F!==undefined) return unknown;
    const entries=frame.entries;
    if (literal(document.resolve(entries.R))!=='C' || entries.N!==undefined) return false;
    const authoredPage=document.resolve(entries.P);
    const named=typeof authoredPage==='string' ? extractPdfDestinationSnapshot(document,authoredPage) : undefined;
    try {
      const pages=pageIndex ??= document.getPages();
      const index=Number.isSafeInteger(authoredPage) ? authoredPage : named?.pageNumber-1;
      if (!Number.isSafeInteger(index) || index<0 || index>=pages.length) return false;
      const annots=document.resolve(pages[index].dict.entries.Annots);
      if (!Array.isArray(annots)) return false;
      const candidates=Number.isSafeInteger(value) ? [annots[value]] : annots.filter(item=>{
        const annotation=document.resolve(item);
        return isPdfDict(annotation) && document.resolve(annotation.entries.NM)===value;
      });
      const attachment=candidates.length===1 ? document.resolve(candidates[0]) : undefined;
      return isPdfDict(attachment) && literal(document.resolve(attachment.entries.Subtype))==='FileAttachment'
        && attachment.entries.FS!==undefined;
    } catch { return unknown; }
  };
  function structureParent(frame) {
    if (evaluation.locked) return {required:unknown};
    if (!pageStructures.has(frame.value)) {
      let result={required:unknown};
      try {
        const page=(pageIndex ??= document.getPages()).find(candidate=>candidate.dict===frame.value);
        if (page) result=pageStructureParent(document,page,reference=>parentTree ??= collectPdfNumberTree(document,reference),
          ()=>logicalStructure ??= extractPdfLogicalStructure(document));
      } catch { /* Unreadable page contents cannot establish a structural witness. */ }
      pageStructures.set(frame.value,result);
    }
    return pageStructures.get(frame.value);
  }
  evaluation.pageContainsStructContentItems=frame=>structureParent(frame).required;
  evaluation.imageIsStructContentItem=(frame,key)=>{
    if (!isPdfStream(frame.value) || !isPdfRef(frame.raw)) return unknown;
    if (document.catalog.entries.StructTreeRoot===undefined) return false;
    logicalStructure ??= extractPdfLogicalStructure(document);
    if (!logicalStructure) return unknown;
    const image=refText(frame.raw);
    const owners=logicalStructure.elements.filter(element=>element.kids.some(kid=>kid.kind==='object' && kid.ref===image));
    if (!owners.length) return logicalStructure.unlinkedElements ? unknown : false;
    if (key===undefined) return true;
    const mapping=logicalStructure.parentTree?.entries.find(entry=>entry.key===key);
    return mapping && owners.length===1 && mapping.elementRefs.includes(owners[0].ref) ? true : unknown;
  };
  const refText=raw=>isPdfRef(raw) ? `${raw.objectNumber}:${raw.generationNumber}` : undefined;
  const evidence=(path,raw)=>({sample:sample.path,path,...(refText(raw) ? {object:refText(raw)} : {})});
  function containingRef(frame) {
    for (;frame;frame=frame.parent) {
      const ref=refText(frame.raw);
      if (ref) return ref;
    }
  }
  const formTypes=new Map();
  if (!evaluation.locked && document.catalog.entries.AcroForm!==undefined) {
    try {
      for (const field of extractPdfAcroFormFields(document)) if (field.ref) formTypes.set(field.ref,fieldDefinition(field));
    } catch (error) { sample.formIndexIssue=error instanceof Error ? error.message : String(error) }
  }

  function semanticTree(raw,candidates,treeType,path,depth,parent) {
    const value=document.resolve(raw);
    if (!isPdfDict(value) || seenTrees.has(value) || depth>120) return;
    seenTrees.add(value);
    const pairKey=treeType==='name-tree' ? 'Names' : 'Nums';
    const items=document.resolve(value.entries[pairKey]);
    const frame={value,raw,entries:value.entries,parent};
    if (Array.isArray(items)) for (let index=1;index<items.length;index+=2) walk(items[index],candidates,`${path}/${pairKey}[${index}]`,depth+1,[],frame);
    const children=document.resolve(value.entries.Kids);
    if (Array.isArray(children)) children.forEach((entry,index)=>semanticTree(entry,candidates,treeType,`${path}/Kids[${index}]`,depth+1,frame));
  }

  function walk(raw,candidates,path,depth=0,streamFilters=[],parent) {
    const value=document.resolve(raw);
    if (depth>120 || !(Array.isArray(value) || isPdfDict(value) || isPdfStream(value)) || !candidates.length) return;
    const observedForm=formTypes.get(refText(raw));
    const chosen=(observedForm && candidates.find(candidate=>candidate.name===observedForm)) || choose(candidates,value,document);
    if (!chosen) {
      const key=candidates.map(item=>item.name).sort().join('|');
      record(unmatched,key,evidence(path,raw));
      return;
    }
    const history=visited.get(value) ?? new Set();
    if (history.has(chosen.name)) return;
    history.add(chosen.name);
    visited.set(value,history);
    record(chosen.witnesses,JSON.stringify([sample.path,path]),{...evidence(path,raw),version});
    const entries=isPdfStream(value) ? value.dict.entries : isPdfDict(value) ? value.entries : value;
    const frame={value,raw,entries,parent,definition:chosen};
    const exact=new Map(chosen.rows.map(row=>[row.key,row]));
    const repeat=chosen.rows.filter(row=>/^\d+\*$/u.test(row.key));
    const repeatStart=Number(repeat[0]?.key.slice(0,-1));
    for (const row of chosen.rows) {
      const actual=document.resolve(entries[row.key]);
      const legalArrayNull=Array.isArray(value) && actual===null && chosenTypes(row,null).length>0;
      if (row.key.includes('*') || row.inherited!=='FALSE'
        || Object.hasOwn(entries,row.key) && (actual!==null || legalArrayNull)) continue;
      const absent={...evaluation,frame,value:undefined};
      if (evaluateArlington(row.since,{...absent,mode:'since'})!==true) continue;
      const required=evaluateArlington(row.required,absent);
      if (required===true) record(requiredAbsences,JSON.stringify([chosen.name,row.key,sample.path,path]),{schema:chosen.name,key:row.key,required:row.required,
        ...evidence(path,raw),version});
    }
    for (const [key,child] of Object.entries(entries)) {
      const relativeIndex=Number(key)-repeatStart;
      const repeated=Array.isArray(value) && relativeIndex>=0 ? repeat[relativeIndex%repeat.length] : undefined;
      const row=exact.get(key) ?? repeated ?? exact.get('*');
      if (!row) continue;
      const childPath=Array.isArray(value) ? `${path}[${key}]` : `${path}/${key}`;
      const resolved=document.resolve(child);
      const knownUnencrypted=value===encryptionDictionary || value===trailerId || value===verifiedAuthCode && key==='MAC';
      const context={...evaluation,frame,value:resolved,entryKey:key,repeatKey:repeated===row ? row.key : undefined,wildcardEntry:row.key==='*',knownUnencrypted,decodeText:decodePdfTextString,
        isHexString:()=>hexStringAt(document,frame,key,child)};
      if (chosen.name==='PageObject' && key==='StructParents') context.danglingPageStructureParent=structureParent(frame).dangling;
      const quartzUse=chosen.name==='GraphicsStateParameter' && ['AAPL:ST','AAPL:AA'].includes(key)
        || chosen.name==='AAPL_ST' && parent?.definition?.name==='GraphicsStateParameter'
        || chosen.name==='DocInfo' && key==='AAPL:Keywords';
      if (quartzUse) context.extensions=new Map(extensions).set('AAPL',true);
      if (chosen.name==='FileTrailer' && (hybridTrailers.has(value) ||
          value===document.trailer && hybridTrailers.has(document.xref.sections[0]?.trailer))) {
        context.extensions=new Map(extensions).set('OpenOffice',true);
      }
      const dssKey=chosen.name==='VRI' ? {Cert:'Certs',CRL:'CRLs',OCSP:'OCSPs'}[key] : undefined;
      if (dssKey && Array.isArray(resolved)) {
        const dss=document.resolve(document.catalog.entries.DSS);
        const publicEvidence=isPdfDict(dss) && document.resolve(dss.entries[dssKey]);
        const references=new Set(Array.isArray(publicEvidence) ? publicEvidence.filter(item=>isPdfRef(item)
          && isPdfStream(document.resolve(item))).map(refText) : []);
        context.vriMaterialMatch=resolved.length>0 && resolved.every(item=>isPdfRef(item) && references.has(refText(item)));
      }
      const filterParameters=key==='Filter' ? 'DecodeParms' : key==='FFilter' ? 'FDecodeParms' : undefined;
      if (filterParameters && isPdfStream(value) && Array.isArray(resolved) && resolved.length
        && document.resolve(entries[filterParameters])==null
        && resolved.every(item=>filtersWithDefaults.has(literal(document.resolve(item))))) {
        // ISO 32000, Table 5 permits omission when each filter uses its default parameters.
        context.defaultDecodeParameters={key:filterParameters,count:resolved.length};
      }
      const parameterFilter=key==='DecodeParms' ? 'Filter' : key==='FDecodeParms' ? 'FFilter' : undefined;
      const localFilters=parameterFilter ? document.resolve(entries[parameterFilter]) : undefined;
      const filters = Array.isArray(localFilters) ? localFilters.map(filter=>literal(document.resolve(filter)))
        : localFilters ? [literal(localFilters)] : [];
      function linkedDefinitions(index) {
        const namedFilter = parameterFilter && !Array.isArray(resolved) ? filters[0]
          : Array.isArray(value) ? streamFilters[Number(key)] : undefined;
        const linked=matchDecodeFilter(links(row,index),namedFilter,version);
        if (chosen.name==='ArrayOfDevExtensions' && parent?.definition?.name==='Extensions') {
          const prefix=path.split('/').at(-1);
          const schema=prefix==='ISO_' ? 'ISO_DevExtensions' : prefix==='GTSm' ? 'GTSm_DevExtensions' : 'DevExtensions';
          return linked.filter(candidate=>candidate.name===schema);
        }
        if (chosen.name==='ArrayOfDevExtensions' && parent?.definition?.name==='IndependentContainer' && parent.entries.XXPrefix) {
          const prefix=literal(parent.entries.XXPrefix);
          const schema=prefix==='ISO_'?'ISO_DevExtensions':prefix==='GTSm'?'GTSm_DevExtensions':'DevExtensions';
          return linked.filter(candidate=>candidate.name===schema);
        }
        return linked;
      }
      const {result,checks}=fieldResult(row,child,resolved,context,(index,kind,rule)=>{
        const linked=linkedDefinitions(index);
        const checkValue=value=>{
          const observedLinkedForm=formTypes.get(refText(value));
          const type=(observedLinkedForm && linked.find(candidate=>candidate.name===observedLinkedForm)
            || choose(linked,document.resolve(value),document))?.name;
          return type ? evaluateArlingtonOptions(rule,{...context,value:type}) : unknown;
        };
        if (kind!=='name-tree' && kind!=='number-tree') return checkValue(child);
        const tree=kind==='name-tree' ? collectPdfNameTree(document,child) : collectPdfNumberTree(document,child);
        const results=tree.entries.map(item=>checkValue(item.value));
        if (results.includes(false)) return false;
        if (!tree.nodes.length || results.includes(unknown)) return unknown;
        return true;
      });
      const owner=containingRef(frame);
      const at={...evidence(childPath,child),...(owner ? {container:owner} : {}),version,
        ...(context.danglingPageStructureParent ? {dangling:context.danglingPageStructureParent} : {})};
      if (observe && result==='basic-checks-pass') observe({
        schema:chosen.name,row,at,key,child,resolved,context,checks,
        choices:()=>chosenTypes(row,resolved).map(({index,kind,branch})=>{
          const linked=linkedDefinitions(index);
          const tree=(kind==='name-tree'?collectPdfNameTree(document,child,true)
            :kind==='number-tree'?collectPdfNumberTree(document,child):undefined);
          const leaves=tree?.entries.map(e=>({
            key:e.name??e.key,source:e.sourceNodeRef,ref:refText(e.value),type:choose(linked,document.resolve(e.value),document)?.name,
          }));
          const match=tree ? !tree.diagnostics?.length && leaves.length && leaves.every(e=>e.type)
            ? [...new Set(leaves.map(e=>e.type))].sort().join('|'):undefined
            : linked.length ? choose(linked,resolved,document)?.name : undefined;
          return {kind,index,branch,...(tree?{leaves}:{}),reference:requiresReference(branchRule(row.indirect,index),context),
            values:allowedLiterals(branchRule(row.values,index)),link:branchRule(row.link,index),
            linked:linked.map(item=>item.name),match};
        }),
      });
      record(row.witnesses,JSON.stringify([result,sample.path,childPath,at.object]),{result,...at});
      for (const item of checks) {
        if (item.column==='type' && !item.expression.includes('fn:') || !item.expression) continue;
        record(row.ruleResults,JSON.stringify([item.column,item.expression,item.result,sample.path,childPath,at.object]),{...item,...at});
      }
      for (const {index,kind} of chosenTypes(row,resolved)) {
        const linked=linkedDefinitions(index);
        if (kind==='name-tree' || kind==='number-tree') semanticTree(child,linked,kind,childPath,depth+1,frame);
        else walk(child,linked,childPath,depth+1,filters,frame);
      }
    }
  }

  // Keep checksum-bearing producer entries attached to their physical revision
  // on both the original and the incrementally saved document.
  for (const section of document.xref.sections) {
    if (hybridTrailers.has(section.trailer)) {
      walk(section.trailer,[definitions.get('FileTrailer')],`file/xref-history[${section.startOffset}]/trailer`);
    }
  }
  walk(document.trailer,[definitions.get('FileTrailer')],'trailer');
  // Only a locally supplied manifest can designate independent test
  // containers. An untrusted file cannot assign itself a type.
  const typed=containers?.[sample.sha256];
  if (typed) {
    const records=document.catalog.entries.XXContainers;
    if (!Array.isArray(records) || records.length!==typed.cases.length || Number(typed.version)!==version)
      throw new Error('Container inventory mismatch');
    records.forEach((raw,index)=>{
      const value=document.resolve(raw);
      const key=typed.cases[index];
      if (!isPdfRef(raw) || !isPdfDict(value) || literal(value.entries.XXSchema)!==key || !definitions.has(key))
        throw new Error('Invalid container '+key);
      const frame={raw,value,entries:value.entries,definition:{name:'IndependentContainer'}};
      const filters=key==='ArrayOfDecodeParams' && Array.isArray(value.entries.Filter)?value.entries.Filter.map(literal):[];
      walk(value.entries.XXValue,[definitions.get(key)],'trailer/Root/XXContainers['+index+']/XXValue',0,filters,frame);
    });
  }
  if (sourceDocument!==document) {
    // Opening an authenticated document consumes the Crypt filter. Check its authored parameters on the same reached stream.
    for (const [key,{value}] of sourceDocument.objects) {
      const decoded=document.objects.get(key)?.value;
      if (!isPdfStream(value) || !decoded || !visited.has(decoded)) continue;
      const filter=sourceDocument.resolve(value.dict.entries.Filter);
      const first=Array.isArray(filter) ? sourceDocument.resolve(filter[0]) : filter;
      if (literal(first)!=='Crypt') continue;
      const params=sourceDocument.resolve(value.dict.entries.DecodeParms);
      const parameter=Array.isArray(params) ? params[0] : value.dict.entries.DecodeParms;
      if (!isPdfDict(sourceDocument.resolve(parameter))) continue;
      walk(parameter,[definitions.get('FilterCrypt')],`Stream[${key.replace(' ',':')}]/DecodeParms${Array.isArray(params) ? '[0]' : ''}`);
    }
  }
  const linearization=inspectPdfLinearization(document);
  if (linearization?.parameterRef) {
    const [objectNumber,generationNumber]=linearization.parameterRef.split(':').map(Number);
    sample.linearizationStatus=linearization.status;
    walk({kind:'ref',objectNumber,generationNumber},[definitions.get('LinearizationParameterDict')],'file/linearization-parameters');
  }
  for (const {value,objectNumber,generationNumber} of document.objects.values()) {
    const type=isPdfStream(value) && value.dict.entries.Type;
    if (!isPdfName(type) || !['XRef','ObjStm'].includes(type.value)) continue;
    const className=type.value==='XRef' ? 'XRefStream' : 'ObjectStream';
    walk({kind:'ref',objectNumber,generationNumber},[definitions.get(className)],className);
  }
}

function* pdfFiles(path) {
  if (statSync(path).isDirectory()) {
    for (const file of readdirSync(path,{withFileTypes:true}).sort((a,b)=>a.name.localeCompare(b.name))) {
      if (file.isDirectory() || file.isFile() && /\.pdf$/iu.test(file.name)) yield* pdfFiles(join(path,file.name));
    }
  } else if (/\.pdf$/iu.test(path)) yield path;
}

const trialPath=process.env.MOKREW_PDF_FIELD_TRIALS;
const containers=trialPath && process.env.MOKREW_PDF_CONTAINERS ?
  JSON.parse(readFileSync(process.env.MOKREW_PDF_CONTAINERS,'utf8')) : undefined;
if (trialPath && !requireAst) throw new Error('PDF field trials require the native document AST');
const trials=trialPath && await (await import('./pdf-standard-field-trials.mjs'))
  .fieldTrials({load,report,trialPath,verify:(ast,sample,observe)=>{
    verifyingSave=true;
    try { audit(ast.model,{...sample},ast.model,observe); }
    finally { verifyingSave=false; }
  }});
for (const input of inputs) for (const file of pdfFiles(input)) {
  const path=statSync(input).isDirectory() ? join(basename(input),relative(input,file)) : basename(input);
  const bytes=readFileSync(file);
  const sample={path,source:file,sha256:createHash('sha256').update(bytes).digest('hex')};
  try {
    const credential=Object.hasOwn(credentials,sample.sha256) ? credentials[sample.sha256] : undefined;
    let document,sourceDocument,ast;
    if (typeof credential==='string') document=loadProtectedPdfForReading(bytes,credential);
    else if (credential?.certificate && typeof credential.password==='string') {
      const bundle=readFileSync(resolve(dirname(resolve(credentialFile)),credential.certificate));
      try { document=await loadCertificateProtectedPdf(bytes,{bundle,password:credential.password}) }
      finally { bundle.fill(0) }
    } else {
      const parserOptions=credential?.externalXrefFiles
        ? { externalXrefFiles:grantedXrefFiles(credential.externalXrefFiles) } : {};
      if (documentAst) {
        ast=documentAst.parsePdfDocumentAst(bytes,{...parserOptions,repairPageTree:false});
        document=ast.model;
      } else document=parsePdfDocumentModel(bytes,parserOptions);
    }
    if (documentAst) {
      ast ??= documentAst.createPdfDocumentAst(document,{repairPageTree:false});
      for (const [key,object] of document.objects) {
        if (ast.objectNodes.get(key)?.value!==object.value) throw new Error('Missing PDF AST object '+key);
      }
      document=ast.model;
      sample.ast={documentId:ast.documentId, revision:ast.revision, objects:ast.objectNodes.size, pages:ast.pages.length};
    }
    if (document.security.decryption.status==='authenticated') {
      sample.authenticated=true;
      sourceDocument=parsePdfDocumentModel(bytes);
    }
    const trial=trials && trials.open(ast,sample,bytes);
    audit(document,sample,sourceDocument,trial?.observe);
    sample.parsed=true;
    trial?.exercise();
  }
  catch (error) {
    if (sample.parsed) throw error;
    sample.parsed=false;
    sample.failure=error instanceof Error ? error.message : String(error);
  }
  samples.push(sample);
}

if (trials) trials.finish();
const tables=[...definitions.values()];
const rows=tables.flatMap(table=>table.rows.map(row=>({schema:table.name,...row,witnesses:[...row.witnesses.values()],
  ruleResults:[...row.ruleResults.values()]})));
const cases=tables.map(table=>({schema:table.name,kind:table.array ? 'array' : 'dictionary-or-stream',
  witnesses:[...table.witnesses.values()]}));
const dictionaryCases=cases.filter(item=>item.kind==='dictionary-or-stream');
const dictionaryKeys=rows.filter(row=>row.key!=='*' && !/^\d/u.test(row.key));
const hasDeferredRules=row=>row.ruleResults.some(item=>item.result==='unresolved');
const grammarHash=createHash('sha256');
for (const file of [...definitions.keys()]) grammarHash.update(file).update(readFileSync(join(grammar,file+'.tsv')));
const bundleLock=resolve(runtime,'../../../../../..','tree-lock.json');
const bundleLockSha256=existsSync(bundleLock) ? createHash('sha256').update(readFileSync(bundleLock)).digest('hex') : undefined;
const census={arlingtonRevision:revision, arlingtonSchemaSha256:grammarHash.digest('hex'), inputs:samples.length, parsedInputs:samples.filter(item=>item.parsed).length,
  bundleLockSha256,standardsCorrections,
  ...(requireAst ? { astInputs:samples.filter(item=>item.parsed && item.ast).length } : {}),
  totalDefinitions:tables.length, dictionaryOrStreamDefinitions:dictionaryCases.length,
  definitionsWithSample:cases.filter(item=>item.witnesses.length).length,
  dictionaryOrStreamDefinitionsWithSample:dictionaryCases.filter(item=>item.witnesses.length).length,
  dictionaryOrStreamDefinitionsWithoutSample:dictionaryCases.filter(item=>!item.witnesses.length).length,
  rows:rows.length,
  rowsWithSample:rows.filter(row=>row.witnesses.length).length,
  rowsWithUndischargedRules:rows.filter(hasDeferredRules).length,
  namedKeyRows:dictionaryKeys.length, namedKeyRowsWithSample:dictionaryKeys.filter(row=>row.witnesses.length).length,
  namedKeyRowsWithoutSample:dictionaryKeys.filter(row=>!row.witnesses.length).length,
  namedKeyRowsWithUndischargedRules:dictionaryKeys.filter(hasDeferredRules).length,
  requiredKeysMissingInSomeSample:new Set([...requiredAbsences.values()].map(item=>item.schema+'/'+item.key)).size,
  requiredKeyAbsenceOccurrences:requiredAbsences.size,
  unresolvedClassChoices:unmatched.size };
mkdirSync(report,{recursive:true});
const save=(file,value)=>writeFileSync(join(report,file),JSON.stringify(value,null,2)+'\n');
save('summary.json',census);
save('samples.json',samples);
save('dictionary-samples.json',cases);
save('unmatched-classes.json',[...unmatched.entries()].map(([choices,item])=>({choices,...item})));
save('required-key-absences.json',[...requiredAbsences.values()]);
save('standards-applicability.json',standardsApplicability);
const cell=value=>String(value ?? '').replace(/[\r\n\t]+/gu,' ');
const table=[['schema','key',...checkedKeys,'results','reference','witness']];
for (const row of rows) {
  const first=row.witnesses[0];
  const totals=new Map();
  for (const {result,count} of row.witnesses) totals.set(result,(totals.get(result) ?? 0)+count);
  table.push([row.schema,row.key,...checkedKeys.map(key=>row[key]),[...totals].map(([result,count])=>`${result}:${count}`).join(';') || 'no-sample',
    first?.object,first ? `${first.sample} ${first.path}` : '']);
}
writeFileSync(join(report,'dictionary-keys.tsv'),table.map(row=>row.map(cell).join('\t')).join('\n')+'\n');
save('key-witnesses.json',rows.map(({schema,key,witnesses,ruleResults})=>({schema,key,witnesses,ruleResults})));
console.log(JSON.stringify(census,null,2));

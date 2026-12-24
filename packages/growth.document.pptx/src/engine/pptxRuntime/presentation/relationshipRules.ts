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
// Exact URI matches only. Keep the observed use of legacy names separate from
// the native schema declarations (notably Strict HTML publication).
export type RelationshipRule = Readonly<{
  role:string; references:string; owners:string; targetRoot:string; media:string;
  mode:'Internal'|'External'|'Internal/External';
  count:'0..1'|'1'|'0..n'|'1..n'|'per-object';
  use:'explicit'|'implicit'|'package'|'package-or-part'|'diagram-data-reference'|'compatibility-only'|'example';
}>;
type Count = RelationshipRule['count'];
type Use = RelationshipRule['use'];
type Mode = RelationshipRule['mode'];

const strict='http://purl.oclc.org/ooxml/officeDocument/relationships/';
const transitional='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const opc='http://schemas.openxmlformats.org/package/2006/relationships/';
const ms='http://schemas.microsoft.com/office/';
const base='application/vnd.openxmlformats-officedocument.';
const pres=base+'presentationml.';
const draw=base+'drawingml.';
const pkg='application/vnd.openxmlformats-package.';
const vendor='application/vnd.ms-';
const slides='sld sldLayout sldMaster';
const content=slides+' notes notesMaster handoutMaster';
const internal='Internal', external='External', both='Internal/External';
const single='0..1', many='0..n', perObject='per-object';
const rules = new Map<string,RelationshipRule>();

function rule(role:string, owners:string, targetRoot:string, media:string, references='',
  count:Count=single, mode:Mode=internal, use:Use=owners==='/'?'package':references?'explicit':'implicit'):RelationshipRule {
  return Object.freeze({role,owners,targetRoot,media,references,count,mode,use});
}
function office(spec:RelationshipRule) {
  for (const prefix of [strict,transitional]) rules.set(prefix+spec.role,spec);
}
function extension(version:string,spec:RelationshipRule,name=spec.role) {
  rules.set(ms+version+'/relationships/'+name,spec);
}

// ECMA-376-1 §§13.3–5, ECMA-376-4 §§11.2–4.
office(rule('commentAuthors','presentation','cmAuthorLst',pres+'commentAuthors+xml'));
office(rule('comments','sld','cmLst',pres+'comments+xml'));
office(rule('handoutMaster','presentation','handoutMaster',pres+'handoutMaster+xml','handoutMasterId:id'));
office(rule('notesMaster','presentation notes','notesMaster',pres+'notesMaster+xml','notesMasterId:id'));
office(rule('notesSlide','sld','notes',pres+'notesSlide+xml'));
office(rule('officeDocument','/','presentation',pres+'*.main+xml '+vendor+'powerpoint.*.main+xml','','1'));
office(rule('presProps','presentation','presentationPr',pres+'presProps+xml','','1'));
office(rule('slide','presentation notes sld viewPr','sld',pres+'slide+xml','sldId:id hlinkClick:id hlinkHover:id sld:id',many));
office(rule('slideLayout','sldMaster sld','sldLayout',pres+'slideLayout+xml','sldLayoutId:id','1..n'));
office(rule('slideMaster','presentation sldLayout','sldMaster',pres+'slideMaster+xml','sldMasterId:id','1..n'));
office(rule('slideUpdateInfo','sld','sldSyncPr',pres+'slideUpdateInfo+xml'));
office(rule('tags','presentation sld','tagLst',pres+'tags+xml','tags:id',many));
office(rule('viewProps','presentation','viewPr',pres+'viewProps+xml'));
rules.set(strict+'htmlPubSaveAs',rule('htmlPubSaveAs','presentationPr','','','htmlPubPr:id',perObject,external,'compatibility-only'));
rules.set(transitional+'htmlPubSaveAs',rule('htmlPubSaveAs','presentationPr','','','htmlPubPr:id',perObject,external));
office(rule('slideUpdateUrl','sldSyncPr','','','','1',external));
rules.set(strict+'slideupdateUrl',rule('slideUpdateUrl','sldSyncPr','','','','1',external,'example'));

// DrawingML and shared parts, ECMA-376-1 §§14–15 and ECMA-376-4 §§8,12–13.
office(rule('chart',content+' userShapes','chartSpace',draw+'chart+xml','chart:id',perObject));
office(rule('chartUserShapes','chartSpace','userShapes',draw+'chartshapes+xml','userShapes:id'));
office(rule('diagramColors','sld','colorsDef',draw+'diagramColors+xml','relIds:cs',perObject));
office(rule('diagramData',content,'dataModel',draw+'diagramData+xml','relIds:dm',perObject));
office(rule('diagramLayout',content,'layoutDef',draw+'diagramLayout+xml','relIds:lo',perObject));
office(rule('diagramQuickStyle',content,'styleDef',draw+'diagramStyle+xml','relIds:qs',perObject));
office(rule('theme','presentation handoutMaster notesMaster sldMaster','theme',base+'theme+xml'));
office(rule('themeOverride','notes sld sldLayout','themeOverride',base+'themeOverride+xml'));
office(rule('tableStyles','presentation','tblStyleLst',pres+'tableStyles+xml'));
office(rule('customXml','presentation '+content,'','application/xml text/xml *+xml','custData:id contentPart:id',many,internal,'implicit'));
office(rule('customXmlProps','customXml','datastoreItem',base+'customXmlProperties+xml'));
office(rule('audio',content,'','audio/*','audioFile:link wavAudioFile:embed snd:embed snd:link',many,both));
office(rule('video',content,'','video/*','videoFile:link quickTimeFile:link',many,both));
office(rule('control',content,'ocx','application/vnd.ms-office.activeX+xml','control:id',many));
office(rule('oleObject',content,'',base+'oleObject application/octet-stream','oleObj:id',many,both));
office(rule('package',content+' chartSpace','','application/*','externalData:id oleObj:id',many,both));
office(rule('font','presentation','','application/x-fontdata application/vnd.openxmlformats-officedocument.obfuscatedFont',
  'regular:id bold:id italic:id boldItalic:id',many));
office(rule('image',content+' chartSpace userShapes theme themeOverride dataModel layoutDef drawing xml webextension customUI',
  '','image/*','blip:embed blip:link svgBlip:embed svgBlip:link snapshot:embed imgLayer:embed imagedata:relid imagedata:id imagedata:pict imagedata:href top:topLeft top:topRight bottom:bottomLeft bottom:bottomRight shape:blip fill:id image:id',many,both));
office(rule('printerSettings','presentation','',pres+'printerSettings'));
office(rule('hyperlink','*','','*','hlinkClick:id hlinkHover:id hlinkMouseOver:id',many,both));
rules.set(transitional+'vmlDrawing',rule('vmlDrawing','sld chartSpace','xml',base+'vmlDrawing','legacyDrawing:id legacyDrawingHF:id',single,internal,'implicit'));

for (const kind of ['custom','extended']) {
  const spec=rule(kind+'Properties','/','Properties',base+kind+'-properties+xml');
  rules.set(strict+spec.role,spec);
  rules.set(strict+kind+'-properties',spec);
  rules.set(transitional+kind+'-properties',spec);
}
const thumbnail=rule('metadata/thumbnail','*','','image/*','',single,internal,'package-or-part');
const core=rule('metadata/core-properties','/','coreProperties',pkg+'core-properties+xml');
rules.set(opc+thumbnail.role,thumbnail);
rules.set(strict+thumbnail.role,thumbnail);
rules.set(opc+core.role,core);
rules.set('http://schemas.openxmlformats.org/officedocument/2006/relationships/metadata/core-properties',core);
rules.set(opc+'digital-signature/origin',rule('origin','/','',pkg+'digital-signature-origin'));
rules.set(opc+'digital-signature/signature',rule('signature','digital-signature-origin','Signature',pkg+'digital-signature-xmlsignature+xml','','1..n'));
rules.set(opc+'digital-signature/certificate',rule('certificate','Signature','',pkg+'digital-signature-certificate','',many));

// MS-PPTX §2.1, MS-ODRAWXML §2.1; 2011 style references are SDK witnesses.
extension('2007',rule('hdphoto',content,'','image/vnd.ms-photo','imgLayer:embed',many));
extension('2007',rule('media',slides,'','audio/* video/*','media:embed media:link',many,both));
extension('2015/10',rule('revisionInfo','presentation','revInfo',vendor+'powerpoint.revisioninfo+xml'));
extension('2017/04',rule('track',slides,'','text/vtt','track:embed track:link',many,both));
extension('2016/11',rule('changesInfo','presentation','chgInfo',vendor+'powerpoint.changesinfo+xml'));
extension('2018/10',rule('modernComments','sld','cmLst',vendor+'powerpoint.comments+xml','commentRel:id'),'comments');
extension('2018/10',rule('authors','presentation','authorLst',vendor+'powerpoint.authors+xml'));
for (const year of ['2011','2012']) {
  extension(year,rule('chartColorStyle','chartSpace','colorStyle',vendor+'office.chartcolorstyle+xml'));
  extension(year,rule('chartStyle','chartSpace','chartStyle',vendor+'office.chartstyle+xml'));
}
extension('2007',rule('diagramDrawing',content+' dataModel','drawing',vendor+'office.drawingml.diagramDrawing+xml',
  'dataModelExt:relId',perObject,internal,'diagram-data-reference'));
extension('2014',rule('chartEx',content,'chartSpace',vendor+'office.chartex+xml','chart:id',perObject));
extension('2017/06',rule('model3d',content,'','model/gltf.binary model/gltf-binary','model3d:embed model3d:link',perObject,both));

// MS-OI29500 §§3.3–4, MS-OFFMACRO2 §2.3, MS-OWEXML §2.1. No payload is executed.
extension('2006',rule('vbaProject','presentation','',vendor+'office.vbaProject'));
extension('2006',rule('activeXControlBinary','ocx','',vendor+'office.activeX','ocx:id',many));
extension('2006',rule('ui/userCustomization','/','customUI','application/xml'));
extension('2006',rule('ui/extensibility','/','customUI','application/xml'));
extension('2007',rule('customUI2','/','customUI','application/xml'),'ui/extensibility');
extension('2020/02',rule('classificationlabels','/','labelList','application/xml'));
extension('2006',rule('legacyDiagramText','xml','',vendor+'office.legacyDiagramText','textdata:id',perObject));
extension('2006',rule('legacyDocTextInfo','presentation','',vendor+'office.legacyDocTextInfo'));
extension('2006',rule('smartTags','presentation','',vendor+'powerpoint.smartTags','smartTags:id'));
extension('2011',rule('webextension','sld taskpanes','webextension',vendor+'office.webextension+xml','webextensionref:id webextension:id',many));
extension('2011',rule('webextensiontaskpanes','/','taskpanes',vendor+'office.webextensiontaskpanes+xml'));

export const pptxRelationshipRules: ReadonlyMap<string,RelationshipRule> = rules;

export function ruleForPptxOwner(type:string, owner:string) {
  const spec=rules.get(type);
  if (!spec) return;
  if ((spec.role==='notesMaster'||spec.role==='slide') && owner==='notes' ||
      spec.role==='slideLayout' && owner==='sld' || spec.role==='slideMaster' && owner==='sldLayout') {
    return rule(spec.role,owner,spec.targetRoot,spec.media,'','1');
  }
  if (spec.role==='vmlDrawing' && owner==='chartSpace') return {...spec,use:'explicit' as const};
  return spec;
}

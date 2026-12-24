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
import { pdfId, pdfOperation, type PdfOperation, type PdfEdit } from './pdf-edit.js';
import { optionalField, itemAt, isList, numbers } from '@mokrew/contracts/field-values';
import type { PdfSelection } from './pdf-selection.js';
import { numeric, object, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeField, OfficeOption } from '@mokrew/document/ui/office-ribbon';
import type { OfficeFile, OfficeView } from '@mokrew/document/ui/office-workbench';
import type { PdfDrawingCalibration, PdfDrawingMode, PdfDrawing, PdfDrawingSelection, PdfShapePreview, PdfShapeStyle } from './pdf-annotation-drawing.js';
import type { PdfTextMarkup } from './pdf-text-markup.js';
import type { PdfPagePlacement, PdfPointPlacementPreview } from './pdf-page-placement.js';
import { openPdfPlacementForm } from './pdf-page-placement.js';
import { openPdfStampGallery } from './pdf-stamp-gallery.js';
import type { PdfDecorationPreview } from './pdf-page-decoration.js';
import type { PdfPageImportSource } from './pdf-page-import-preview.js';
import { element, updateIconButton } from '@mokrew/workbench/ui/elements';

export type PdfReviewTools = {
  continuous?:boolean;
  setContinuous?:(enabled:boolean)=>void;
  repeatAction?:(action:()=>void)=>()=>void;
  draw?: (mode: PdfDrawingMode, finish: (drawing: PdfDrawing) => void, selection?: PdfDrawingSelection, calibration?:PdfDrawingCalibration) => void;
  previewRedaction: (page: number, annotationId: string) => Promise<void>;
  redactionVersion?: () => string | undefined;
  applyRedaction: (page: number, annotationId: string) => Promise<void>;
  cleanCopy: () => Promise<void>;
  finalize: () => Promise<void>;
  fastWebCopy: () => Promise<void>;
  conformanceCopy?: () => Promise<void>;
  resourceCleanup: () => Promise<void>;
  inspectProfile?: () => void;
  outputProof?: () => void;
  processScreenProof?: () => void;
  readThumbnail?: (page: number, signal: AbortSignal) => Promise<Fields>;
  readAlternatePresentation?: (id: string, signal: AbortSignal) => Promise<Fields>;
  openMedia?: () => void;
  generateContents?: (anchor:HTMLElement) => void;
  tableReview?: import('./pdf-table-review.js').TableReviewService;
  batchOutput?: (purpose:'office'|'ocr'|'compress'|'watermark-add'|'watermark-remove') => void;
  previewOffice?: (format: 'pptx'|'xlsx'|'docx', anchor:HTMLElement) => void;
  open: () => void;
  selectAnnotations?:()=>void;
  openForm: () => void;
  designForm: () => void;
  fieldProperties?:()=>void;
  beforeFormData?:()=>Promise<void>;
  placeFill?:(date:boolean)=>void;
  extractPicture?:(page:number,image:Fields)=>void;
  printQueue?:(impose?:boolean)=>void;
  placeText?: () => void;
  cropPage?: () => void;
  eraseArea?: () => void;
  deletePage?: (anchor: HTMLElement, page: number) => void;
  duplicatePage?: (page:number)=>Promise<void>;
  hideReview?:boolean;
  toggleReview?:()=>Promise<void>;
  runCommand?:(tab:string,id:string)=>void;
  insertAnnotation?:(launch:()=>void)=>void;
  organizePages?:()=>void;
  selectedPages?:()=>number[];
  pageSample?:(page:number,cancel:AbortSignal)=>Promise<HTMLCanvasElement|undefined>|undefined;
  reversePages?:(anchor:HTMLElement)=>void;
  sourcePages?: (files:OfficeFile[],after:number,preview:(sources:PdfPageImportSource[])=>void,batch?:boolean)=>void;
  previewPageImport?: (sources:PdfPageImportSource[],add?:(receive:(next:PdfPageImportSource[])=>void)=>void)=>void;
  markupText?: (kind:PdfTextMarkup) => void;
  markupMode?: () => PdfTextMarkup | undefined;
  drawingMode?: () => string | undefined;
  drawingPlacement?: () => string | undefined;
  placeField?: (label:Caption,setup:(placement:PdfPagePlacement)=>void)=>void;
  pageViewRotation?: ()=>number;
  importFormData?: (file:OfficeFile,retry:()=>void)=>Promise<void>;
  flattenFormCopy?: (fieldIds:string[],pageNumber?:number,includeLinkBorder?:boolean)=>Promise<void>;
  linkTool?: () => void;
  linkToolActive?: boolean;
  textOnly?: boolean;
  selectTextOnly?: (enabled:boolean)=>void;
  filling?: boolean;
  placeLink?: (setup:(placement:PdfPagePlacement)=>void)=>void;
  placeAnnotation?: (area:boolean|'caret',label:Caption,setup:(placement:PdfPagePlacement)=>void,
    preview?:PdfPointPlacementPreview,shape?:PdfShapePreview)=>void;
  placeFreeText?: ()=>void;
  placeImage?: (file:Pick<OfficeFile,'mime'|'base64'>)=>Promise<void>;
  holdRibbonMenu?: () => () => void;
  placeSignatureAppearance?: (appearance:'draw'|'type'|Pick<OfficeFile,'mime'|'base64'>)=>Promise<void>;
  replaceImage?: (anchor:HTMLElement,page:number,image:Fields)=>void;
  cropImage?: (page:number,image:Fields)=>void;
  eraseInkPath?: (strategy:'stroke'|'path')=>void;
  pasteImage?: ()=>Promise<void>;
  addPlacedAnnotation?: (operation:Fields)=>Promise<void>;
  previewDecoration?: {
    inspect: PdfDecorationPreview;
    signal: AbortSignal;
    decorations(role:string,signal:AbortSignal):Promise<Fields>;
    commit(edit: Fields, revision: number, signal: AbortSignal): Promise<void>;
  };
  textBlockActions?: { style:(selection:PdfSelection,style:Fields)=>Promise<void>; remove:(anchor:HTMLElement,selection:PdfSelection)=>void };
  preserveTextSelection?: () => (() => void) | undefined;
  previewTextFormat?: (edit?:Fields,signal?:AbortSignal)=>Promise<void>;
  previewReplacementFont?: (edit:Fields,signal:AbortSignal)=>Promise<{width:number;available:number;fits:boolean}>;
  openObjects?: ()=>void;
  vectorEdit?:{available:boolean;active:boolean;toggle:()=>void};
  signatures: () => Promise<void>;
  protection: () => Promise<void>;
  openOcr: () => void;
  regionText?: (anchor:HTMLElement) => void;
  capturePage?: () => void;
  editOcr: (page: number, blockRef: string, text: string) => Promise<Fields>;
  openScan: () => void;
  compare: () => void;
  composeScan: () => void;
  scanCopy?: () => void;
  exportPageText: () => Promise<void>;
  extractText?: () => Promise<void>;
  translateSelection?: () => void;
  cutSelection?: () => void;
  pasteText?: () => void;
  findReplace?: () => void;
  reflowTextBlock?: (target:Fields,initial:{text:string;width:number;height:number;fontSize:number;spacing?:number}) => void;
  copyTextStyle?: (target:Fields,continuous?:boolean) => Promise<void>;
  brushSource?:string;
  cancelBrush?:()=>void;
  textBrush?: Fields;
  next: () => void;
  hasNext: boolean;
  importAnnotations?: (file:OfficeFile)=>Promise<void>;
  filteredAuthor?:string;
  export: (scope:boolean|'all'|'filtered') => Promise<void>;
};
const markups = new Set(['Highlight', 'Underline', 'StrikeOut', 'Squiggly']);
const shapes = new Set(['Line', 'Square', 'Circle', 'Polygon', 'PolyLine']);
const updates: Readonly<Record<string, string>> = { Text: 'updateTextAnnotation', FreeText: 'updateFreeTextAnnotation',
  Ink: 'updateInkAnnotation', Stamp: 'updateStampAnnotation', Caret: 'updateCaretAnnotation', FileAttachment: 'updateFileAttachmentAnnotation' };
const previousPlacement = new WeakMap<OfficeView<PdfEdit>['tools']['app'],number>();
const shapeStyles=new WeakMap<OfficeView<PdfEdit>['tools']['app'],PdfShapeStyle>();
const measurementScales=new WeakMap<OfficeView<PdfEdit>['tools']['app'],PdfDrawingCalibration>();
const defaultShapeStyle:PdfShapeStyle={color:[.85,.2,.15],width:1,opacity:1,borderStyle:'S'};
const endings: OfficeOption[] = [['None', ['无', 'None']], ['OpenArrow', ['开放箭头', 'Open arrow']], ['ClosedArrow', ['闭合箭头', 'Closed arrow']],
  ['Square', ['方形', 'Square']], ['Circle', ['圆形', 'Circle']], ['Diamond', ['菱形', 'Diamond']], ['Butt', ['端线', 'Butt']],
  ['ROpenArrow', ['反向开放箭头', 'Reverse open arrow']], ['RClosedArrow', ['反向闭合箭头', 'Reverse closed arrow']], ['Slash', ['斜线', 'Slash']]];
const fromColor = (value = '#d13c26') => (value.match(/[a-f\d]{2}/ig) ?? []).map(value => Number.parseInt(value, 16) / 255);
export function pdfAnnotationColor(value: unknown) {
  if (!numbers(value)) return undefined;
  const [gray = 0, , , black = 0] = value;
  const colors = value.length === 1 ? [gray, gray, gray] : value.length === 4
    ? value.slice(0, 3).map(item => 1 - Math.min(1, item + black)) : value;
  return colors.length === 3 ? '#' + colors.map(channel => Math.min(255, Math.max(0, Math.round(channel * 255))).toString(16).padStart(2, '0')).join('') : undefined;
}

export function pdfEditableAnnotation(annotation: Fields) {
  return typeof annotation.ref === 'string' && !(numeric(annotation.flags) & (64 | 128));
}

export function pdfAnnotationUpdateOperation(subtype: string) {
  return shapes.has(subtype) ? 'updateShapeAnnotation' : markups.has(subtype)
    ? 'updateTextMarkupAnnotation' : Object.hasOwn(updates,subtype) ? updates[subtype] : undefined;
}

export function pdfAnnotationTools(view: OfficeView<PdfEdit>, target: PdfSelection, point: { x: number; y: number }, review?: PdfReviewTools) {
  const { tools } = view;
  const form = (caption: Caption, glyph: string, fields: OfficeField[], run: Parameters<typeof tools.form>[3]) =>
    tools.form(caption, glyph, fields, run, 'position');
  const dispatch = (kind: PdfOperation['operation'], fields: Fields, pageNumber = target.page) => tools.dispatch(pdfOperation({ operation: kind, pageNumber, ...fields }));
  const field = (id: string, label: Caption, value = '', type = 'text', options?: OfficeOption[]): OfficeField => ({ id, label, value, type, ...(options && { options }) });
  const annotation = object(target.annotation);
  const subtype = stringValue(annotation.subtype);
  const selected = pdfEditableAnnotation(annotation);
  const canText = !(numeric(annotation.flags) & 512);
  const geometry = target.box ?? { ...point, width: 144, height: 38 };
  const rect = numbers(annotation.rect) ? annotation.rect : [];
  const contents = stringValue(annotation.contents);
  const update = pdfAnnotationUpdateOperation(subtype);
  const makeNote = (caption: Caption, glyph: string, kind: 'addTextAnnotation' | 'addFreeTextAnnotation', dimensions: Fields) => form(caption, glyph, [
    field('text', ['内容', 'Contents'], '', 'textarea'), ...(kind === 'addTextAnnotation' ? [field('author', ['作者', 'Author'])] : []),
  ], values => pdfOperation({ operation: kind, pageNumber: target.page, ...dimensions, text: values.text,
    ...(values.author?.trim() ? { authorName: values.author.trim() } : {}) }));
  const addNote = makeNote(['便笺', 'Sticky note'], 'sticky-note', 'addTextAnnotation', { ...point, width: 24, height: 24 });
  const addTextBox = makeNote(['文本框批注', 'Text box annotation'], 'text-cursor-input', 'addFreeTextAnnotation', geometry);
  const directAnnotations: readonly [name:Caption,glyph:string,kind:string][] = [
    [['便笺','Sticky note'],'sticky-note','Text'], [['文本框批注','Text box annotation'],'square-pen','FreeText'],
    [['矩形标注','Rectangle annotation'],'square','Square'], [['椭圆标注','Ellipse annotation'],'circle','Circle'],
  ];
  const repeatLabel=(caption:Caption):Caption=>['重复放置'+caption[0],'Place another '+caption[1].toLowerCase()];
  const once=tools.label(['放置一次后退出，Esc 取消','Places one annotation. Press Esc to cancel.']);
  const repeating=tools.label(['连续批注，Esc 退出','Repeat until Esc']);
  const continuous=tools.action(['连续批注','Keep tool active'],'repeat',()=>review?.setContinuous?.(!review.continuous),
    {...optionalField('pressed', review?.continuous),disabled:!review?.setContinuous || !review.draw});
  continuous.title=tools.label(['连续使用画笔、文字标注或形状工具，按 Esc 结束。','Keep ink, markup and shape tools active until Esc.']);
  const unavailable=tools.label(['当前 PDF 或模式不允许放置此批注','The current PDF or mode does not allow this annotation']);
  const canPlace=(kind:string)=>Boolean(review?.placeAnnotation || (kind==='FreeText' && review?.placeFreeText));
  const currentShapeStyle=()=>shapeStyles.get(tools.app) ?? defaultShapeStyle;
  const shapeStyle=tools.action(['设置新形状样式','Set new shape style'],'palette',anchor=>{
    const style=currentShapeStyle();
    tools.app.form(anchor,[
      {id:'color',label:tools.label(['线条颜色','Line color']),type:'color',value:pdfAnnotationColor(style.color) ?? '#d93326'},
      {id:'width',label:tools.label(['线宽（pt）','Line width (pt)']),type:'number',value:String(style.width),step:'any'},
      {id:'opacity',label:tools.label(['不透明度（%）','Opacity (%)']),type:'number',value:String(style.opacity*100),step:'any'},
      {id:'border',label:tools.label(['边框样式','Border style']),value:style.borderStyle,options:[
        {value:'S',label:tools.label(['实线','Solid'])},{value:'D',label:tools.label(['虚线','Dashed'])},
      ]},
      {id:'fill',label:tools.label(['填充方式','Fill mode']),value:style.fillColor ? 'color' : 'none',options:[
        {value:'none',label:tools.label(['无填充','No fill'])},{value:'color',label:tools.label(['颜色填充','Color fill'])},
      ]},
      {id:'interior',label:tools.label(['填充颜色','Fill color']),type:'color',value:pdfAnnotationColor(style.fillColor) ?? '#f5dca0'},
    ],values=>{
      const width=Number(values.width),opacity=Number(values.opacity)/100;
      if (!Number.isFinite(width) || width<=0 || !values.opacity?.trim() || !Number.isFinite(opacity) || opacity<0 || opacity>1) {
        throw new RangeError(tools.label(['线宽应大于 0，且不透明度应介于 0% 到 100%。','Use a positive line width and an opacity from 0% through 100%.']));
      }
      shapeStyles.set(tools.app,{color:fromColor(values.color),width,opacity,borderStyle:values.border==='D'?'D':'S',
        ...(values.fill==='color' ? {fillColor:fromColor(values.interior)} : {})});
    });
  },{disabled:!review?.placeAnnotation});
  const launch = (index:number) => {
    const [label,glyph,kind]=itemAt(directAnnotations, index);
    if (!canPlace(kind) || !review) return;
    previousPlacement.set(tools.app,index);
    const caption=repeatLabel(label);
    updateIconButton(repeatAnnotation,tools.label(caption),glyph);
    repeatAnnotation.title=tools.label(caption)+' · '+(review.continuous && (kind==='Square'||kind==='Circle')?repeating:once);
    repeatAnnotation.dataset.officeCommand=tools.label(caption);
    repeatAnnotation.dataset.officeCommandId=caption[1];
    if (kind==='FreeText' && review?.placeFreeText) { review.placeFreeText(); return }
    const style=currentShapeStyle();
    const shape=kind==='Square' || kind==='Circle' ? {shape:kind,...style} as const : undefined;
    review?.placeAnnotation?.(kind!=='Text',label,placement=>{
      const [x,y,right,top]=placement.box;
      const base={pageNumber:placement.page,x,y,width:right-x,height:top-y};
      const apply=(edit:Fields)=>review.addPlacedAnnotation?.(edit) ?? tools.dispatch(pdfOperation(edit));
      if (kind==='Square' || kind==='Circle') {
        tools.app.act(async()=>{
          const resume=review.repeatAction?.(()=>launch(index));
          try { await apply({operation:'addShapeAnnotation',pageNumber:placement.page,shapeType:kind,geometry:placement.box,...style}); }
          finally { placement.anchor.remove(); }
          resume?.();
        });
        return;
      }
      const fields=[{id:'text',label:tools.label(['内容','Contents']),type:'textarea'},
        ...(kind==='Text' ? [{id:'author',label:tools.label(['作者','Author'])}] : [])];
      openPdfPlacementForm(tools.app,placement,fields,values=>apply({
        ...base,operation:kind==='Text'?'addTextAnnotation':'addFreeTextAnnotation',text:values.text,
        ...(values.author?.trim()?{authorName:values.author.trim()}:{}),
      }));
    },undefined,shape);
  };
  const [lastLabel,lastGlyph,lastKind]=itemAt(directAnnotations, previousPlacement.get(tools.app) ?? 0);
  const repeatAnnotation=tools.action(repeatLabel(lastLabel),lastGlyph,()=>launch(previousPlacement.get(tools.app) ?? 0),
    {compact:true,disabled:!canPlace(lastKind),pressed:review?.drawingPlacement?.()===lastLabel[1]});
  repeatAnnotation.title=tools.label(repeatLabel(lastLabel))+' · '+(canPlace(lastKind)?
    review?.continuous && (lastKind==='Square'||lastKind==='Circle')?repeating:once :unavailable);
  repeatAnnotation.dataset.pdfRepeatAnnotation='';
  const chooseAnnotation=(anchor:HTMLElement,insert=false)=>{
    const release=review?.holdRibbonMenu?.();
    anchor.focus({preventScroll:true});
    anchor.setAttribute('aria-expanded','true');
    tools.app.popups.menu(anchor,directAnnotations.map(([label,glyph,kind],index)=>({label:tools.label(label),icon:glyph,disabled:!canPlace(kind),
      checked:(previousPlacement.get(tools.app) ?? 0)===index,run:()=>insert?review?.insertAnnotation?.(()=>launch(index)):launch(index),
    })),{onClose:()=>{ anchor.setAttribute('aria-expanded','false');release?.() }});
  };
  const moreAnnotations=tools.action(['在页上添加批注','Add annotation on page'],'chevron-down',anchor=>chooseAnnotation(anchor),
    {compact:true,disabled:!directAnnotations.some(([, ,kind])=>canPlace(kind))});
  if (moreAnnotations.disabled) moreAnnotations.title=unavailable;
  moreAnnotations.setAttribute('aria-haspopup','menu');
  moreAnnotations.setAttribute('aria-expanded','false');
  const placeAnnotation=element('div','pdf-annotation-split');
  placeAnnotation.append(repeatAnnotation,moreAnnotations);
  const scale=()=>measurementScales.get(tools.app) ?? {unit:'cm',unitPerPoint:2.54/72};
  const scaleFields=(calibration:PdfDrawingCalibration)=>[
    {id:'unit',label:tools.label(['单位','Unit']),value:calibration.unit},
    {id:'scale',label:tools.label(['每 72 个页面单位对应的长度','Length per 72 page units']),type:'number',
      value:String(Number((calibration.unitPerPoint*72).toPrecision(12))),step:'any'},
  ];
  function parseScale(values:Record<string,string>):PdfDrawingCalibration {
    const unit=values.unit?.trim() ?? '';
    const unitPerPoint=Number(values.scale)/72;
    if (!/^[a-z][a-z0-9-]{0,11}$/iu.test(unit) || !Number.isFinite(unitPerPoint) || unitPerPoint<.000001 || unitPerPoint>1_000_000) {
      throw new RangeError(tools.label(['请输入单位缩写和有效的正比例。','Enter a unit abbreviation and a valid positive scale.']));
    }
    return {unit,unitPerPoint};
  }
  const measurementSettings=tools.action(['测量比例','Measurement scale'],'ruler',anchor=>{
    tools.app.form(anchor,scaleFields(scale()),values=>{ measurementScales.set(tools.app,parseScale(values)); });
  },{disabled:!review?.draw});
  const draw = (caption: Caption, glyph: string, mode: PdfDrawingMode) => {
    const action=tools.action(caption, glyph, anchor => {
      const location = anchor.getBoundingClientRect();
      const calibration=['distance','area','perimeter'].includes(mode) ? scale() : undefined;
      const start=()=>review?.draw?.(mode, ({ page, points }) => {
        const repeat=(write:()=>Promise<void>)=>{
          const resume=review.repeatAction?.(start);
          tools.app.act(async()=>{await write();resume?.()});
        };
        const vertices = points.flatMap(({ x, y }) => [x, y]);
        if (mode === 'ink') {
          const pressure=points.some(point=>point.pressure!==undefined) ? [points.map(point=>point.pressure ?? .6)] : undefined;
          repeat(() => dispatch('addInkAnnotation', { inkList:[vertices],width:2.25,...(pressure?{pressure}:{}) }, page));
          return;
        }
        if (mode === 'arrow' || mode==='line') {
          const edit={operation:'addShapeAnnotation',pageNumber:page,shapeType:'Line',geometry:vertices,width:2,
            lineEndings:['None',mode==='arrow'?'OpenArrow':'None']};
          repeat(()=>review.addPlacedAnnotation?.(edit) ?? tools.dispatch(pdfOperation(edit)));
          return;
        }
        if (mode==='polygon' || mode==='cloud') {
          const edit={operation:'addShapeAnnotation',pageNumber:page,shapeType:'Polygon',geometry:vertices,
            ...(mode==='cloud' ? {cloudIntensity:1} : {})};
          repeat(()=>review.addPlacedAnnotation?.(edit) ?? tools.dispatch(pdfOperation(edit)));
          return;
        }
        if (calibration) tools.app.form(location,scaleFields(calibration),async values=>{
          const selected=parseScale(values);
          await dispatch('addShapeAnnotation',{
            shapeType:mode==='distance' ? 'Line' : mode==='perimeter' ? 'PolyLine' : 'Polygon',geometry:vertices,calibration:selected,
            ...(mode==='distance'?{lineEndings:['OpenArrow','OpenArrow']}:{}),color:[.08,.31,.56],width:1.5,
          },page);
          measurementScales.set(tools.app,selected);
        });
      },undefined,calibration);
      start();
    }, { disabled: !review?.draw, pressed:review?.drawingMode?.()===mode });
    action.title=tools.label(caption)+' · '+(review?.continuous && !['distance','area','perimeter'].includes(mode)?repeating:once);
    return action;
  };
  const stamp = form(['图章', 'Stamp'], 'stamp', [field('style', ['图章类型', 'Stamp type'], 'Approved', 'text', [
    ['Approved', ['已批准', 'Approved']], ['Draft', ['草案', 'Draft']], ['Final', ['定稿', 'Final']], ['Confidential', ['机密', 'Confidential']],
  ]), field('text', ['说明', 'Description'])], values => pdfOperation({ operation: 'addStampAnnotation', pageNumber: target.page,
    ...geometry, stampName: values.style, text: values.text }));
  const stampGallery = tools.action(['图章库', 'Stamp gallery'], 'stamp', anchor => {
    openPdfStampGallery(tools, anchor, choice => review?.placeAnnotation?.(false, choice.caption, placement => {
      const [x,y,right,top] = placement.box;
      const edit = { operation:'addStampAnnotation', pageNumber:placement.page, x,y,width:right-x,height:top-y,
        ...(choice.png?{mimeType:'image/png', dataBase64:choice.png.slice(choice.png.indexOf(',')+1)}:{}),
        stampName:choice.name, text:choice.description, createdAt:choice.createdAt, modifiedAt:choice.createdAt,
        ...(choice.author ? { authorName:choice.author } : {}) };
      tools.app.act(async () => {
        try { await (review.addPlacedAnnotation?.(edit) ?? tools.dispatch(pdfOperation(edit))) }
        finally { placement.anchor.remove() }
      });
    }, {width:choice.width,height:choice.height,element:choice.sample}));
  }, { disabled:!review?.placeAnnotation });
  const caretLabel:Caption=['插字符号','Caret'];
  const insertSuggestion=(text='')=>{
    if (!text?.trim()) throw new Error(tools.label(['请填写建议文字。','Enter the suggested text.']));
    return {operation:'addCaretAnnotation' as const,symbol:'None' as const,text,color:[.85,.2,.15]};
  };
  const caret=tools.action(caretLabel,'remove-formatting',()=>review?.placeAnnotation?.('caret',caretLabel,placement=>{
    const [x,y,right,top]=placement.box;
    openPdfPlacementForm(tools.app,placement,[{id:'text',label:tools.label(['插入文本','Insert text'])}],values=>
      tools.dispatch({...insertSuggestion(values.text),pageNumber:placement.page,x,y,width:right-x,height:top-y}));
  }),{disabled:!review?.placeAnnotation,pressed:review?.drawingPlacement?.()===caretLabel[1]});
  const replacementQuads=target.suggestionQuads;
  const replaceSuggestion=tools.action(['替换符','Suggest replacement'],'replace',anchor=>{
    if (!replacementQuads?.length) return;
    const [x,y]=replacementQuads.slice(-2);
    if(x===undefined||y===undefined)return;
    tools.app.form(anchor,[{id:'text',label:tools.label(['建议替换为','Replace with'])}],values=>
      tools.dispatch({...insertSuggestion(values.text),replacementQuads,pageNumber:target.page,x:x-6,y:y-6,width:12,height:10}));
  },{disabled:!replacementQuads?.length});
  if (!replacementQuads?.length) replaceSuggestion.title=tools.label(['先在同一页选中需要替换的原文','First select the original text on a single page']);
  const calloutLabel:Caption=['指示批注','Callout'];
  const callout=tools.action(calloutLabel,'message-square',()=>review?.placeAnnotation?.(false,['指定引线目标','Choose arrow target'],start=>{
    start.anchor.remove();
    const [x,y]=start.box;
    review?.placeAnnotation?.(true,['拖出说明框','Draw a callout text box'],end=>{
      if(start.page!==end.page) {
        end.anchor.remove();
        tools.app.alert(tools.label(['引线目标和说明框应在同一页。','Place the label on the same page.']));
        return;
      }
      const [left,bottom,right,top]=end.box;
      openPdfPlacementForm(tools.app,end,[{id:'text',label:tools.label(['说明文字','Callout text']),type:'textarea'}],values=>
        tools.dispatch({operation:'addFreeTextAnnotation',pageNumber:end.page,x:left,y:bottom,width:right-left,height:top-bottom,
          calloutTarget:[x,y],text:values.text ?? '',borderColor:[.1,.32,.68],fontSize:12}));
    });
  }),{disabled:!review?.placeAnnotation});
  callout.title=tools.label(['先点目标位置，再在同一页拖出说明框','Click a target, then drag a text box on the same page']);
  const attachment = tools.action(['文件附件批注', 'File attachment annotation'], 'paperclip', anchor => {
    view.file(['文件附件批注', 'File attachment annotation'], anchor, [], data => dispatch('addFileAttachmentAnnotation', {
      ...point, width: 26, height: 26, iconName: 'Paperclip', filename: data.name, contentType: data.mime || 'application/octet-stream', dataBase64: data.base64,
    }));
  });
  const color = pdfAnnotationColor(annotation.color) ?? '#d13c26';
  const opacity = typeof annotation.opacity === 'number' ? annotation.opacity : 1;
  const stroke = object(annotation.borderStyle);
  const width = typeof stroke.width==='number' && stroke.width>=0 ? stroke.width : 1;
  const border = stroke.style === 'D' ? 'D' : 'S';
  const fontSize=Number(/\b(\d+(?:\.\d+)?) Tf\b/u.exec(stringValue(annotation.defaultAppearance))?.[1] ?? 12);
  const nativeInk=/\bTf\s+([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+rg\b/u.exec(stringValue(annotation.defaultAppearance));
  const freeTextInk=pdfAnnotationColor(nativeInk?.slice(1).map(Number)) ?? color;
  const freeTextFill=pdfAnnotationColor(annotation.interiorColor) ?? '#ffffff';
  const lineEnds = isList(annotation.lineEndings) ? annotation.lineEndings : [];
  const iconName = stringValue(annotation.iconName) || 'Paperclip';
  const appearance = form(['编辑批注', 'Edit annotation'], 'paintbrush', [
    ...(canText ? [field('text', ['内容', 'Contents'], contents, 'textarea')] : []),
    ...(subtype === 'FileAttachment' ? [field('icon', ['附件图标', 'Attachment icon'], iconName, 'text', [
      ['Paperclip', ['回形针', 'Paperclip']], ['PushPin', ['图钉', 'Push pin']], ['Graph', ['图表', 'Graph']], ['Tag', ['标签', 'Tag']],
    ])] : subtype==='FreeText' ? [field('textColor',['文字颜色','Text color'],freeTextInk,'color'),
      field('borderColor',['边框颜色','Border color'],color,'color')] : [field('color', ['颜色', 'Color'], color, 'color')]),
    ...(subtype === 'FileAttachment' ? [] : [field('opacity', ['不透明度', 'Opacity'], String(opacity), 'number')]),
    ...(subtype==='FreeText' ? [field('fontSize',['字号（pt）','Font size (pt)'],String(fontSize),'number'),
      field('fill',['填充颜色','Fill color'],freeTextFill,'color')] : []),
    ...(shapes.has(subtype) || subtype === 'Ink' || subtype==='FreeText' ? [field('width', ['线宽', 'Line width'], String(width), 'number')] : []),
    ...(shapes.has(subtype) || subtype==='FreeText' ? [field('border', ['边框样式', 'Border style'], border, 'text', [['S', ['实线', 'Solid']], ['D', ['虚线', 'Dashed']]])] : []),
    ...(['Line', 'PolyLine'].includes(subtype) ? [field('start', ['起点形状', 'Start shape'], stringValue(lineEnds[0]) || 'None', 'text', endings),
      field('end', ['终点形状', 'End shape'], stringValue(lineEnds[1]) || 'None', 'text', endings)] : []),
  ], selected && update ? values => {
    const patch: Fields = {};
    if (values.text !== undefined && values.text !== contents) patch.text = values.text;
    if (values.color !== undefined && values.color !== color) patch.color = fromColor(values.color);
    if (values.textColor!==undefined && values.textColor!==freeTextInk) patch.textColor=fromColor(values.textColor);
    if (values.borderColor!==undefined && values.borderColor!==color) patch.borderColor=fromColor(values.borderColor);
    if (values.icon !== undefined && values.icon !== iconName) patch.iconName = values.icon;
    if (values.opacity !== undefined && Number(values.opacity) !== opacity) patch.opacity = Number(values.opacity);
    if (values.fontSize!==undefined && Number(values.fontSize)!==fontSize) patch.fontSize=Number(values.fontSize);
    if (values.fill!==undefined && values.fill!==freeTextFill) patch.fillColor=fromColor(values.fill);
    if (values.width !== undefined && Number(values.width) !== width) patch[subtype==='FreeText'?'borderWidth':'width'] = Number(values.width);
    if (values.border !== undefined && values.border !== border) patch.borderStyle = values.border;
    if (values.start !== undefined && values.end !== undefined && (values.start !== (lineEnds[0] ?? 'None') || values.end !== (lineEnds[1] ?? 'None'))) patch.lineEndings = [values.start, values.end];
    if (!Object.keys(patch).length) throw new Error(tools.label(['请修改一项批注属性', 'Change an annotation property']));
    return pdfOperation({ operation: update, pageNumber: target.page, annotationId: pdfId(annotation.id), ...patch });
  } : undefined);
  const move = form(['移动批注', 'Move annotation'], 'move', [field('x', ['左位置', 'Left position'], String(rect[0] ?? 0), 'number'),
    field('y', ['下位置', 'Bottom position'], String(rect[1] ?? 0), 'number')], selected && rect.length === 4 ? values => ({
    operation: 'moveAnnotation', pageNumber: target.page, annotationId: pdfId(annotation.id), x: Number(values.x), y: Number(values.y),
  }) : undefined);
  const followup = (caption: Caption, glyph: string, state?: string) => form(caption, glyph, [
    field('author', ['作者', 'Author'], 'mokrew'), ...(state ? [] : [field('text', ['回复内容', 'Reply'], '', 'textarea')]),
  ], selected && rect.length === 4 && !['Popup', 'Link', 'Widget'].includes(subtype) ? values => pdfOperation({
    operation: 'addReplyAnnotation', pageNumber: target.page, parentAnnotationId: pdfId(annotation.id), replyType: 'R',
    x: itemAt(rect, 2) + 4, y: itemAt(rect, 1), width: 22, height: 22, authorName: values.author, text: values.text ?? '', ...(state ? { stateModel: 'Review', state } : {}),
  }) : undefined);
  const deletion = tools.command(['删除当前批注', 'Delete selected annotation'], 'trash-2', selected
    ? { operation: 'deleteAnnotation', pageNumber: target.page, annotationId: pdfId(annotation.id) } : undefined);
  const eraseInk = tools.command(['擦除所选墨迹', 'Erase selected ink'], 'eraser', selected && subtype === 'Ink'
    ? { operation: 'deleteAnnotation', pageNumber: target.page, annotationId: pdfId(annotation.id) } : undefined);
  const inkEraser=tools.action(['墨迹橡皮擦','Ink eraser'],'eraser',anchor=>tools.app.popups.menu(anchor,[{
    label:tools.label(['擦除整条墨迹','Erase entire ink strokes']),run:()=>review?.eraseInkPath?.('stroke'),
  },{
    label:tools.label(['局部擦除墨迹','Erase ink along the path']),run:()=>review?.eraseInkPath?.('path'),
  },{
    label:tools.label(['涂白区域（仅遮盖）','White out area (appearance only)']),separated:true,disabled:!review?.placeAnnotation,
    run:()=>{
      const label:Caption=['涂白区域（仅遮盖）','White out area (appearance only)'];
      const style={width:1,color:[1,1,1],fillColor:[1,1,1],opacity:1,borderStyle:'S' as const};
      review?.placeAnnotation?.(true,label,placement=>tools.app.act(async()=>{
        const edit={operation:'addShapeAnnotation',pageNumber:placement.page,shapeType:'Square',geometry:placement.box,...style,
          text:tools.label(['仅遮盖，底层内容仍可读取','Appearance only. Underlying content remains readable.'])};
        try{await (review.addPlacedAnnotation?.(edit)??tools.dispatch(pdfOperation(edit)))}
        finally{placement.anchor.remove()}
      }),undefined,{shape:'Square',...style});
    },
  },{
    label:tools.label(['彻底移除内容请用「保护」中的「导出脱敏副本」','Use Protect → Export redacted copy to remove content']),disabled:true,run:()=>{},
  }]),{disabled:!review?.eraseInkPath,...optionalField('pressed', review?.drawingMode?.()?.startsWith('ink-erase'))});
  eraseInk.title=tools.label(selected&&subtype==='Ink'?['仅擦除当前墨迹批注','Erase this ink annotation only']
    :['请先选择可编辑的墨迹批注，不能擦除正文和图片。','Select an editable ink annotation. Text and images cannot be erased.']);
  inkEraser.setAttribute('aria-haspopup','menu');
  const importData = tools.action(['导入批注', 'Import annotations'], 'upload', anchor =>
    view.file(['导入 XFDF 批注', 'Import XFDF annotations'], anchor, ['xfdf'],
      async data=>review?.importAnnotations?.(data)),{disabled:!review?.importAnnotations});
  const exportData = tools.menu(['导出批注', 'Export annotations'], 'download', review ? [
    { label: tools.label(['导出所选批注', 'Export selected annotation']), disabled: !annotation.id,
      run: () => tools.app.act(() => review.export(true)) },
    { label: tools.label(['导出所选页面的批注', 'Export annotations on selected pages']), run: () => tools.app.act(() => review.export(false)) },
    { label: tools.label(['导出筛选作者的讨论','Export filtered author threads']),disabled:!review.filteredAuthor,
      run:()=>tools.app.act(()=>review.export('filtered')) },
    { label: tools.label(['导出全部批注','Export all annotations']),run:()=>tools.app.act(()=>review.export('all')) },
  ] : []);
  return { addNote, addTextBox, continuous, placeAnnotation, chooseAnnotation, moreAnnotations, shapeStyle, stamp, stampGallery, caret, replaceSuggestion, callout, attachment, appearance, move, deletion, eraseInk,inkEraser,
    importData, exportData,
    ink: draw(['墨迹批注', 'Ink annotation'], 'pen-tool', 'ink'), arrow: draw(['箭头批注', 'Arrow annotation'], 'arrow-up-right', 'arrow'),
    line:draw(['直线批注','Line annotation'],'slash','line'),
    polygon: draw(['多边形批注','Polygon annotation'],'pentagon','polygon'), cloud:draw(['云线批注','Cloud annotation'],'cloud','cloud'),
    distance: draw(['距离测量', 'Measure distance'], 'ruler', 'distance'), area: draw(['面积测量', 'Measure area'], 'square-dashed', 'area'),
    perimeter: draw(['周长测量','Measure perimeter'],'scan','perimeter'),measurementSettings,
    reply: followup(['回复批注', 'Reply to annotation'], 'message-square'),
    resolve: followup(['解决批注', 'Resolve annotation'], 'check', 'Completed'), reopen: followup(['重新打开批注', 'Reopen annotation'], 'rotate-ccw', 'None'),
    list: tools.action(['批注列表', 'Review comments'], 'list', () => review?.open(), { disabled: !review }),
    boxSelection:tools.action(['框选批注','Box-select annotations'],'scan',()=>review?.selectAnnotations?.(),{
      disabled:!review?.selectAnnotations,pressed:review?.drawingMode?.()==='annotation-batch',
    }),
    next: tools.action(['下一条批注', 'Next annotation'], 'arrow-down', () => review?.next(), { disabled: !review?.hasNext }),
  };
}

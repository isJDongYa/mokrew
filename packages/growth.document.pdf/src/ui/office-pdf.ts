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
import { pdfId, pdfOperation, projectedPdfEdit, readPdfTarget, type PdfOperation, type PdfEdit } from './pdf-edit.js';
import { isBox, isMatrix } from '@mokrew/contracts/pdf-values';
import { omitUndefined, optionalField, itemAt, numbers, isList, isObject } from '@mokrew/contracts/field-values';
import { pdfOfficeTargets } from './pdf-batch-output.js';
import {markPdfHelp} from './pdf-local-help.js';
import type { PdfSelection } from './pdf-selection.js';
import { hasDocumentEditor } from '@mokrew/workbench/ui/document-modules';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import { pdfTableEditor } from './pdf-table.js';
import { showPdfTableReview } from './pdf-table-review.js';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeField, OfficeOption, OfficeTab } from '@mokrew/document/ui/office-ribbon';
import { officeViewTools } from '@mokrew/document/ui/office-workbench';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import { pdfTransitionChoices } from './pdf-presentation.js';
import { pdfStructureControls } from './office-pdf-structure.js';
import { showPdfCatalogDetails } from './office-pdf-catalog.js';
import { pdfFieldGroupTools, pdfFieldTools } from './office-pdf-field-tools.js';
import { pdfFlattenControl } from './pdf-flatten-controls.js';
import { pdfRedactionTools } from './office-pdf-redaction.js';
import { pdfAnnotationTools } from './office-pdf-annotations.js';
import {watermarkStyles,type WatermarkImage} from './pdf-watermark-styles.js';
import { pdfDecorationCommands, showPdfDecorationForm } from './pdf-page-decoration.js';
import { pdfBookmarkTools } from './pdf-bookmark-tools.js';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import { showPdfEmbeddedFont } from './pdf-embedded-font.js';
import type { PdfDecoration } from './pdf-page-decoration.js';
import type { PdfReviewTools } from './office-pdf-annotations.js';
import type { PdfTextMarkup } from './pdf-text-markup.js';
import { openPdfPlacementForm } from './pdf-page-placement.js';
import { pdfNativeEditNotice } from './pdf-inline-text.js';
import { openPdfTextStyleMenu, parsePdfFontSize, pdfNamedSizes, describePdfSize } from './pdf-text-style-menu.js';
import { pdfGeometryPreferences, savePdfGeometryPreferences } from './pdf-alignment-guides.js';

const pageRotation: readonly OfficeOption[] = [0, 90, 180, 270].map(angle => [String(angle), ['当前页 '+angle+'°', 'Current page '+angle+'°']]);
const pageLayouts: readonly OfficeOption[] = [
  ['SinglePage', ['单页', 'Single page']], ['OneColumn', ['连续单列', 'Continuous single column']],
  ['TwoPageLeft', ['对页，奇数在左', 'Facing pages, odd on left']], ['TwoPageRight', ['对页，奇数在右', 'Facing pages, odd on right']],
  ['TwoColumnLeft', ['对页连续，奇数在左', 'Continuous facing pages, odd on left']],
  ['TwoColumnRight', ['对页连续，奇数在右', 'Continuous facing pages, odd on right']],
];
const readingDirections: readonly OfficeOption[] = [['L2R', ['从左向右', 'Left to right']], ['R2L', ['从右向左', 'Right to left']]];
const transitionAxes: readonly OfficeOption[] = [['H', ['水平', 'Horizontal']], ['V', ['垂直', 'Vertical']]];
const transitionMotions: readonly OfficeOption[] = [['I', ['向内', 'Inward']], ['O', ['向外', 'Outward']]];
const transitionDirections: readonly OfficeOption[] = [
  ['0', ['从左向右', 'Left to right']], ['90', ['从下向上', 'Bottom to top']],
  ['180', ['从右向左', 'Right to left']], ['270', ['从上向下', 'Top to bottom']],
];
const tabModes: readonly OfficeOption[] = [
  ['R', ['按行', 'By row']], ['C', ['按列', 'By column']], ['S', ['按标签结构', 'By document structure']],
  ['A', ['按批注数组', 'By annotation order']], ['W', ['表单字段优先', 'Widgets first']],
  ['default', ['文档默认', 'Document default']],
];
const rgb = (color = '') => (color.match(/[a-f\d]{2}/ig) ?? ['00', '00', '00']).map(value => Number.parseInt(value, 16) / 255);
const imageAlignment: readonly OfficeOption[] = [
  ['left', ['左对齐', 'Align left']], ['center', ['水平居中', 'Center horizontally']], ['right', ['右对齐', 'Align right']],
  ['top', ['顶端对齐', 'Align top']], ['middle', ['垂直居中', 'Center vertically']], ['bottom', ['底端对齐', 'Align bottom']],
];

function placeAlignedImage(image: Fields, placement: Fields, crop: Fields, width:number, height:number, rotation: number, alignment: string): Fields | undefined {
  const matrix = image.transform;
  if (!isMatrix(matrix)) return;
  const [a, b, c, d, e, f] = matrix;
  const determinant = a * d - b * c;
  if (!determinant) return;
  const vertical = ['top', 'middle', 'bottom'].includes(alignment);
  const angle = (rotation + (vertical ? 90 : 0) + 360) % 360;
  const nx = angle === 0 ? 1 : angle === 180 ? -1 : 0;
  const ny = angle === 90 ? 1 : angle === 270 ? -1 : 0;
  const extent = nx * width + ny * height;
  const values = [numeric(crop.left), 1 - numeric(crop.right)].flatMap(x =>
    [numeric(crop.bottom), 1 - numeric(crop.top)].map(y => nx * (a * x + c * y + e) + ny * (b * x + d * y + f)));
  const offset = alignment === 'left' || alignment === 'bottom' ? Math.min(0,extent) - Math.min(...values)
    : alignment === 'right' || alignment === 'top' ? Math.max(0,extent) - Math.max(...values)
      : (extent - Math.min(...values) - Math.max(...values)) / 2;
  const u = offset * (d * nx - c * ny) / determinant;
  const v = offset * (a * ny - b * nx) / determinant;
  const radians = numeric(placement.rotation) * Math.PI / 180;
  const x = u * numeric(placement.width) * (placement.flipX === true ? -1 : 1);
  const y = v * numeric(placement.height);
  return { x: numeric(placement.x) + Math.cos(radians) * x - Math.sin(radians) * y,
    y: numeric(placement.y) + Math.sin(radians) * x + Math.cos(radians) * y };
}

export const pdfFieldOptions = (value: Fields): OfficeOption[] => {
  if (value.type === 'Btn') {
    const widgets = records(value.widgets);
    const states = widgets.flatMap(widget => {
      const declared = records(object(widget.appearance).normal).map(entry => stringValue(entry.state)).filter(state => state && state !== 'Off');
      const current = stringValue(widget.appearanceState);
      return declared.length ? declared : current && current !== 'Off' ? [current] : [];
    });
    if (!states.length && widgets.length <= 1 && typeof value.value === 'string' && value.value !== 'Off') states.push(value.value);
    if (!states.length && !(numeric(value.flags) & (1 << 15))) states.push('Yes');
    const mayClear = !(numeric(value.flags) & (1 << 15)) || !(numeric(value.flags) & (1 << 14))
      || value.value === undefined || value.value === 'Off';
    return [...new Set([...(mayClear ? ['Off'] : []), ...states])].map(key => [key, [key === 'Off' ? '关闭' : key, key]]);
  }
  return (isList(value.options) ? value.options : []).map(choice => {
    const selected = typeof choice === 'string' ? choice : stringValue(object(choice).exportValue ?? object(choice).value ?? object(choice).display);
    const label = typeof choice === 'string' ? choice : stringValue(object(choice).displayValue ?? object(choice).label) || selected;
    return [selected, [label, label]];
  });
};
export const editablePdfField = (field: Fields) => ['Tx', 'Btn', 'Ch'].includes(stringValue(field.type))
  && field.terminal !== false && typeof field.ref === 'string'
  && !(numeric(field.flags) & 1) && !(field.type === 'Btn' && (numeric(field.flags) & (1 << 16)));

export function pdfRibbon(view: OfficeView<PdfEdit>, snapshot: Fields, target: PdfSelection, output: (kind: 'text' | 'structured' | 'page-image' | 'form-data') => Promise<void>,
  pageAnnotations?: Fields[], openView?: () => { pageNumber: number; zoom: number }, review?: PdfReviewTools): OfficeTab[] {
  const tools = view.tools;
  const geometryPreferences=tools.action(['尺寸与对齐设置','Size and alignment settings'],'ruler',anchor=>{
    const saved=pdfGeometryPreferences(tools.app);
    tools.app.form(anchor,[
      {id:'unit',label:tools.label(['尺寸单位','Size unit']),value:saved.unit,options:[{value:'pt',label:'pt'},{value:'mm',label:'mm'}]},
      {id:'tolerance',label:tools.label(['吸附距离（屏幕 px，0 关闭）','Snap distance (screen px, 0 to turn off)']),
        type:'number',step:'any',value:String(saved.tolerance)},
      {id:'release',label:tools.label(['解除吸附距离（屏幕 px）','Release distance (screen px)']),
        type:'number',step:'any',value:String(saved.release)},
    ],values=>{
      const tolerance=Number(values.tolerance),release=Number(values.release);
      if (!values.tolerance?.trim() || !values.release?.trim() || !Number.isFinite(tolerance) || !Number.isFinite(release)
        || tolerance<0 || release<tolerance || release>40) throw new RangeError(tools.label([
          '吸附距离应为 0 至 40 px，且解除距离须大于或等于吸附距离。',
          'Use a snap distance from 0 to 40 px and a release distance at least as large.',
        ]));
      savePdfGeometryPreferences(tools.app,{unit:values.unit==='mm'?'mm':'pt',tolerance,release});
    });
  });
  const total = numeric(snapshot.pageCount) || records(snapshot.pageSizes).length;
  const movePosition: OfficeField = { id: 'position', label: ['移到页码', 'Move to page'], value: String(target.page), type: 'number' };
  const movePage = tools.form(['移动页', 'Move page'], 'move', [movePosition], total > 1 ? values => ({
    operation: 'movePage', pageNumber: target.page, position: Number(values.position),
  }) : undefined);
  if (snapshot.pdfLegacyPageReorderOnly === true) {
    return [tools.tab('page', ['页面', 'Pages'],
      tools.group(['页面排序', 'Page order'], movePage),
      tools.group(['导航', 'Navigation'],
        ...officeViewTools(view, ['navigation']),
        tools.action(['查找', 'Find'], 'search', () => view.search())))];
  }
  const documentInfo = object(snapshot.documentInfo);
  const xmp = object(snapshot.documentMetadata);
  const attachments = records(snapshot.attachments);
  const attachedFiles = (caption: Caption, glyph: string, run: (attachment: Fields, anchor: HTMLElement) => void,
    entries=attachments) => tools.action(caption, glyph, anchor => tools.app.popups.menu(anchor, entries.map(attachment => ({
      label: stringValue(attachment.filename || attachment.name), run: () => run(attachment, anchor),
    }))), { disabled: !entries.length });
  const attachmentRelation = attachedFiles(['附件关系', 'Attachment relationship'], 'link', (attachment, anchor) => {
    const choices = ['Source', 'Data', 'Alternative', 'Supplement', 'EncryptedPayload', 'FormData', 'Schema', 'Unspecified'];
    const documentLevel = records(attachment.associations).some(claim => claim.scope === 'document');
    tools.app.form(anchor.getBoundingClientRect(), [{
      id: 'relationship', label: tools.label(['关系', 'Relationship']), value: stringValue(attachment.association) || 'Unspecified',
      options: [...choices.map(value => ({ value, label: value })),
        ...(documentLevel ? [{ value: 'detach', label: tools.label(['移除文档关联', 'Remove document association']) }] : [])],
    }], values => tools.dispatch({ operation: 'updateAttachment', attachmentId: pdfId(attachment.id),
      ...optionalField('association',values.relationship === 'detach' ? null : values.relationship) }));
  });
  const replaceAttachment = attachedFiles(['替换附件内容', 'Replace attachment contents'], 'file-up', (attachment, anchor) => {
    view.file(['替换附件内容', 'Replace attachment contents'], anchor, [], data => tools.dispatch({
      operation: 'updateAttachment', attachmentId: pdfId(attachment.id), contentType: data.mime, dataBase64: data.base64,
    }));
  });
  const collectionFiles = attachments.filter(attachment=>records(attachment.collectionFields).some(field=>field.editable===true));
  const thumbnailFiles = attachments.filter(attachment=>attachment.canEditThumbnail===true);
  const folders=records(object(object(snapshot.catalogResources).collection).folders);
  const collectionFolderValues=folders.filter(folder=>folder.canEditThumbnail===true
    && records(folder.collectionFields).some(field=>field.editable===true));
  const collectionFolderThumbnails=folders.filter(folder=>folder.canEditThumbnail===true);
  const fieldsEditor = (entry: Fields, anchor: HTMLElement, target: Record<string,unknown>, operation: 'setAttachmentCollectionValues'|'setCollectionFolderValues') => {
    const values = records(entry.collectionFields).filter(field=>field.editable===true);
    const specs = values.map(value => {
      const raw = String(value.value ?? '');
      const date = /^D:(\d{4})(\d{2})(\d{2})/u.exec(raw);
      return { id:stringValue(value.key), label:stringValue(value.name || value.key),
        value:value.type==='D' ? date?.slice(1,4).join('-') ?? '' : raw,
        type:value.type==='N' ? 'number' : 'text', ...(value.type==='N' ? { step: 'any' } : {}) };
    });
    tools.app.form(anchor.getBoundingClientRect(), specs, async changes => {
      const changed = specs.flatMap((spec,index) => {
        const value=changes[spec.id];
        if (value===undefined || value===spec.value) return [];
        return [{ key:spec.id, value:value==='' ? null : values[index]?.type==='N' ? Number(value) : value }];
      });
      if (changed.length) await tools.dispatch(pdfOperation({operation,...target,values:changed}));
    });
  };
  const collectionValues=attachedFiles(['集合字段','Collection fields'],'list-checks',(attachment,anchor)=>
    fieldsEditor(attachment,anchor,{attachmentId:attachment.id},'setAttachmentCollectionValues'),collectionFiles);
  const folderValues=attachedFiles(['文件夹字段','Folder fields'],'list-checks',(folder,anchor)=>
    fieldsEditor(folder,anchor,{folderId:folder.id},'setCollectionFolderValues'),collectionFolderValues);
  const thumbnailEditor=(entry: Fields,anchor: HTMLElement,target: Record<string,unknown>,operation: 'setAttachmentThumbnail'|'setCollectionFolderThumbnail')=>{
    const choose: Caption = ['选择 PNG 缩略图','Choose PNG thumbnail'];
    tools.app.popups.menu(anchor.getBoundingClientRect(), [
      { label:tools.label(choose),run:()=>view.file(choose,anchor,['png'],data=>tools.dispatch(pdfOperation({
        operation,...target,dataBase64:data.base64,
      }))) },
      ...(entry.thumbnailResourceId ? [tools.item(['移除缩略图','Remove thumbnail'],pdfOperation({
        operation,...target,dataBase64:null,
      }),'trash-2')] : []),
    ]);
  };
  const thumbnail=attachedFiles(['附件缩略图','Attachment thumbnail'],'image',(attachment,anchor)=>
    thumbnailEditor(attachment,anchor,{attachmentId:attachment.id},'setAttachmentThumbnail'),thumbnailFiles);
  const folderThumbnail=attachedFiles(['文件夹缩略图','Folder thumbnail'],'image',(folder,anchor)=>
    thumbnailEditor(folder,anchor,{folderId:folder.id},'setCollectionFolderThumbnail'),collectionFolderThumbnails);
  const structureControls = pdfStructureControls(tools, snapshot.logicalStructure);
  const documentParts = object(snapshot.documentParts);
  const partLeaves = records(documentParts.nodes).filter(node => typeof node.pageStart === 'number' && typeof node.pageEnd === 'number');
  const pageNumber = target.page;
  const size = records(snapshot.pageSizes)[pageNumber - 1] ?? {};
  const pageWidth = numeric(size.width) || 612;
  const pageHeight = numeric(size.height) || 792;
  const mediaBox: [number,number,number,number] = isBox(size.mediaBox) ? size.mediaBox : [0, 0, pageWidth, pageHeight];
  const cropBox = isBox(size.cropBox) ? size.cropBox : mediaBox;
  const defaultPoint = target.point ?? { x: cropBox[0] + 28, y: cropBox[3] - 44 };
  const box = target.box ?? { ...defaultPoint, width: 128, height: 30 };
  const field = <Id extends string>(id: Id, label: Caption, value = '', type = 'text', options?: readonly OfficeOption[]) => ({ id, label, value, type, ...(options && { options }) });
  const action = (operation: PdfOperation['operation'], details: Fields = {}) => pdfOperation({ operation, pageNumber, ...details });
  const vectorWidth = Math.min(80, cropBox[2] - cropBox[0]);
  const vectorHeight = Math.min(48, cropBox[3] - cropBox[1]);
  const vectorRegion = target.selectedArea && target.box ? target.box : {
    x: Math.max(cropBox[0], Math.min(defaultPoint.x, cropBox[2] - vectorWidth)),
    y: Math.max(cropBox[1], Math.min(defaultPoint.y - vectorHeight, cropBox[3] - vectorHeight)),
    width: vectorWidth, height: vectorHeight,
  };
  const vectorValue = (value: number) => String(Math.round(value * 100) / 100);
  const vectorFields = [
    field('shape', ['形状', 'Shape'], 'rectangle', 'text', [
      ['rectangle', ['矩形', 'Rectangle']], ['ellipse', ['椭圆', 'Ellipse']],
      ['triangle', ['三角形', 'Triangle']], ['line', ['线段', 'Line']],
    ]),
    field('x', ['左侧 X（pt）', 'Left X (pt)'], vectorValue(vectorRegion.x), 'number'),
    field('y', ['底部 Y（pt）', 'Bottom Y (pt)'], vectorValue(vectorRegion.y), 'number'),
    field('width', ['宽度（pt）', 'Width (pt)'], vectorValue(vectorRegion.width), 'number'),
    field('height', ['高度（pt）', 'Height (pt)'], vectorValue(vectorRegion.height), 'number'),
    field('paint', ['绘制方式', 'Paint'], 'both', 'text', [
      ['both', ['填充和边框', 'Fill and outline']], ['fill', ['仅填充', 'Fill only']], ['stroke', ['仅边框', 'Outline only']],
    ]),
    field('fill', ['填充色', 'Fill color'], '#5e97e6', 'color'),
    field('stroke', ['边框色', 'Outline color'], '#234476', 'color'),
    field('strokeWidth', ['边框宽度（pt）', 'Outline width (pt)'], '1', 'number'),
  ];
  const shapeDetails = (values: Record<string, string>) => ({
    shape: values.shape, x: Number(values.x), y: Number(values.y), width: Number(values.width), height: Number(values.height),
    ...(values.shape !== 'line' && values.paint !== 'stroke' ? { fillColor: rgb(values.fill) } : {}),
    ...(values.shape === 'line' || values.paint !== 'fill' ? { strokeColor: rgb(values.stroke), strokeWidth: Number(values.strokeWidth) } : {}),
  });
  const addVector = tools.form(['插入矢量形状', 'Insert vector shape'], 'shapes', vectorFields,
    values => action('addVectorShape', shapeDetails(values)));
  const addForm = tools.form(['插入可复用图形', 'Insert reusable graphic'], 'component', vectorFields,
    values => action('addReusableForm', shapeDetails(values)));
  const formTarget = target.form;
  const placeForm = tools.form(['再次放置所选图形', 'Place selected graphic again'], 'copy-plus', [
    field('x', ['左侧 X（pt）', 'Left X (pt)'], vectorValue(vectorRegion.x), 'number'),
    field('y', ['底部 Y（pt）', 'Bottom Y (pt)'], vectorValue(vectorRegion.y), 'number'),
  ], formTarget?.reusableShape ? values => action('placeReusableForm', { target:formTarget, x:Number(values.x), y:Number(values.y) }) : undefined);
  const detachForm = tools.command(['复制独立资源', 'Copy resources for this instance'], 'unlink',
    formTarget ? action('detachFormInstance', { target:formTarget }) : undefined);
  const formFill = tools.form(['修改独立图形填充', 'Change independent graphic fill'], 'paint-bucket',
    [field('fill', ['填充色', 'Fill color'], '#5e97e6', 'color')],
    formTarget?.editableFill ? values => action('setFormInstanceFill', { target:formTarget, fillColor:rgb(values.fill) }) : undefined);
  const vectorTarget = target.path;
  const shapeTransform=tools.form(['变换所选图形','Transform graphic'],'move',[
    field('x',['水平位移（pt）','Horizontal offset (pt)'],'0','number'),
    field('y',['垂直位移（pt）','Vertical offset (pt)'],'0','number'),
    field('angle',['绕中心旋转（°）','Rotate about center (°)'],'0','number'),
    field('sx',['水平缩放（%，负值镜像）','Horizontal scale (%, negative to mirror)'],'100','number'),
    field('sy',['垂直缩放（%，负值镜像）','Vertical scale (%, negative to mirror)'],'100','number'),
  ],vectorTarget||formTarget?values=>{
    const angle=Number(values.angle)*Math.PI/180;
    const x=Number(values.sx)/100,y=Number(values.sy)/100;
    const c=Math.cos(angle),s=Math.sin(angle);
    return {operation:'transformPageObjects',pageNumber,members:[{type:formTarget?'form':'path',target:readPdfTarget(formTarget??vectorTarget)}],
      aroundCenter:true,pageTransform:[x*c,x*s,-y*s,y*c,Number(values.x),Number(values.y)]};
  }:undefined);
  const removeGraphic = tools.command(['删除选中图形', 'Delete selected graphic'], 'trash-2',
    formTarget ? action('deleteFormInstance', {target:formTarget})
      : vectorTarget ? action('deleteVectorPath', {target:vectorTarget}) : undefined);
  const vectorOutline = tools.form(['设置对象边框', 'Set object outline'], 'square', [
    field('stroke', ['边框色', 'Outline color'], '#234476', 'color'),
    field('strokeWidth', ['边框宽度（pt）', 'Outline width (pt)'], '2', 'number'),
    field('lineCap',['线端','Line cap'],'keep','text',[
      ['keep',['保留原样','Keep existing']],['butt',['平头','Butt']],['round',['圆头','Round']],['square',['方头','Square']],
    ]),
    field('dash',['线型','Line pattern'],'keep','text',[
      ['keep',['保留原样','Keep existing']],['solid',['实线','Solid']],['dashed',['虚线','Dashed']],
    ]),
  ], vectorTarget ? values => action('setVectorOutline', {
    target: vectorTarget, strokeColor: rgb(values.stroke), strokeWidth: Number(values.strokeWidth),
    ...(values.lineCap==='keep'?{}:{lineCap:values.lineCap}),
    ...(values.dash==='keep'?{}:{dash:values.dash==='dashed'?[6,3]:[]}),
  }) : undefined);
  const vectorOrder = tools.menu(['对象层次', 'Object stacking'], 'layers', vectorTarget?.vectorLayer === true ? [
    tools.item(['置于顶层', 'Bring to front'], action('orderVectorShape', { target:vectorTarget, order:'front' })),
    tools.item(['置于底层', 'Send to back'], action('orderVectorShape', { target:vectorTarget, order:'back' })),
  ] : []);
  const picks=target.objects ?? [];
  const independent=picks.length>1 && picks.every(item=>item.kind==='path' && item.value.vectorLayer===true);
  const groupId=picks[0]?.value.groupId;
  const grouped=independent && !!groupId && picks.every(item=>item.value.groupId===groupId);
  const ungrouped=picks.every(item=>!item.value.groupId);
  const movable=picks.length>1 && ungrouped && picks.every(item=>
    item.kind==='image' ? item.value.editablePlacement && item.value.editTarget && item.value.name && !item.clips.length
      : item.kind==='path' && item.value.vectorLayer===true);
  const targets=picks.map(item=>item.value);
  const arrange=(alignment:string):PdfEdit|undefined=>{
    if (!movable) return;
    const distribute=alignment==='horizontal' || alignment==='vertical';
    if (distribute && picks.length<3) return;
    const vertical=['vertical','top','middle','bottom'].includes(alignment);
    const angle=(((review?.pageViewRotation?.() ?? 0)+(vertical ? 90 : 0))%360+360)%360;
    const nx=angle===0 ? 1 : angle===180 ? -1 : 0,ny=angle===90 ? 1 : angle===270 ? -1 : 0;
    const positions=picks.map(item=>{
      const [x0,y0,x1,y1]=item.bounds;
      const a=x0*nx+y0*ny,b=x1*nx+y1*ny;
      return {item,start:Math.min(a,b),end:Math.max(a,b)};
    }).sort((a,b)=>a.start-b.start);
    const min=itemAt(positions, 0).start,max=Math.max(...positions.map(position=>position.end));
    const gap=(itemAt(positions, positions.length-1).end-min-positions.reduce((sum,p)=>sum+p.end-p.start,0))/(positions.length-1);
    let cursor=min;
    const edits:PdfOperation[]=[];
    for (const {item,start,end} of positions) {
      const offset=distribute ? cursor-start : ['left','bottom'].includes(alignment) ? min-start :
        ['top','right'].includes(alignment) ? max-end : (min+max-start-end)/2;
      cursor+=end-start+gap;
      if (Math.abs(offset)<.00001) continue;
      const x=nx*offset,y=ny*offset;
      if (item.kind==='path') {
        const turn=numeric(size.rotation)*Math.PI/180,unit=numeric(size.userUnit)||1;
        edits.push(action('moveVectorShape',{target:item.value,dx:(x*Math.cos(turn)-y*Math.sin(turn))/unit,
          dy:(x*Math.sin(turn)+y*Math.cos(turn))/unit}));
      } else {
        const matrix=item.value.transform;
        if (!isMatrix(matrix)) return;
        const [a,b,c,d]=matrix,det=a*d-b*c;
        if (!det) return;
        const placement=object(item.value.editablePlacement);
        const dx=(d*x-c*y)/det*numeric(placement.width)*(placement.flipX===true ? -1:1);
        const dy=(a*y-b*x)/det*numeric(placement.height);
        const radians=numeric(placement.rotation)*Math.PI/180;
        const second=radians-numeric(placement.skewX)*Math.PI/180;
        edits.push(action('setImagePlacement',{target:item.value.editTarget,imageName:item.value.name,...placement,
          x:numeric(placement.x)+dx*Math.cos(radians)-dy*Math.sin(second),
          y:numeric(placement.y)+dx*Math.sin(radians)+dy*Math.cos(second)}));
      }
    }
    return edits.length ? {operation:'batch',edits} : undefined;
  };
  const moveGroup=tools.form(['移动组合','Move group'],'move',[
    field('dx',['水平位移（pt）','Horizontal offset (pt)'],'0','number'),
    field('dy',['垂直位移（pt）','Vertical offset (pt)'],'0','number'),
  ],grouped?values=>{
    const tx=Number(values.dx),ty=Number(values.dy);
    const angle=numeric(size.rotation)*Math.PI/180,unit=numeric(size.userUnit)||1;
    const dx=(tx*Math.cos(angle)-ty*Math.sin(angle))/unit;
    const dy=(tx*Math.sin(angle)+ty*Math.cos(angle))/unit;
    return {operation:'batch',edits:picks.map(item=>action('moveVectorShape',{target:item.value,dx,dy}))};
  }:undefined);
  const arrangeObjects=tools.menu(['排列对象','Arrange objects'],'align-center',picks.length<2 ? [] : [
    ...(movable?[{label:tools.label(['以所选对象的整体边界对齐','Align to the bounds of the selection']),disabled:true,run:()=>{}}]:[]),
    ...imageAlignment.map(([alignment,caption])=>tools.item(caption,arrange(alignment))),
    tools.item(['水平等间距','Distribute horizontally'],arrange('horizontal')),
    tools.item(['垂直等间距','Distribute vertically'],arrange('vertical')),
    ...(!independent?[{label:tools.label(['组合、排序仅适用于同页独立矢量形状','Only independent shapes on this page can be grouped or stacked']),disabled:true,run:()=>{}}]:[]),
    tools.item(['组合图形','Group shapes'],independent && ungrouped ? action('groupVectorShapes',{targets}):undefined),
    tools.item(['取消组合','Ungroup shapes'],grouped ? action('ungroupVectorShapes',{targets}):undefined),
    tools.item(['置于顶层','Bring to front'],independent && (grouped || ungrouped) ? {operation:'batch',
      edits:[...picks].sort((a,b)=>a.order-b.order).map(item=>action('orderVectorShape',{target:item.value,order:'front'}))}:undefined),
    tools.item(['置于底层','Send to back'],independent && (grouped || ungrouped) ? {operation:'batch',
      edits:[...picks].sort((a,b)=>b.order-a.order).map(item=>action('orderVectorShape',{target:item.value,order:'back'}))}:undefined),
  ]);
  if (picks.length>1 && !independent) arrangeObjects.title=tools.label([
    '独立图片和矢量形状可以对齐。组合和层次调整需要同页的独立矢量形状。',
    'Align editable images and shapes. Grouping and stacking require independent vector shapes on the same page.',
  ]);
  const vectorEdit=tools.action(['编辑路径节点','Edit path points'],'spline',()=>review?.vectorEdit?.toggle(),{
    disabled:!review?.vectorEdit?.available,...optionalField('pressed', review?.vectorEdit?.active),
  });
  if (vectorTarget && vectorEdit.disabled) vectorEdit.title=tools.label([
    '节点编辑需要无附加裁切的独立矢量路径。','Point editing requires an isolated vector path with no additional clipping.',
  ]);
  if ((target.objects?.length ?? 0)>1) vectorOrder.title=tools.label([
    '请选择单个独立矢量路径调整绘制顺序。','Select one independent vector path to change its drawing order.',
  ]);
  const pageBoundsFields = [field('first', ['起始页', 'First page'], String(pageNumber), 'number'),
    field('last', ['结束页', 'Last page'], String(pageNumber), 'number')];
  const pageBounds = (values: Record<string, string>) => ({ pageNumber: Number(values.first), lastPage: Number(values.last) });
  const decorateForm=(caption:Caption,glyph:string,fields:OfficeField[],prepare:(values:Record<string,string>)=>Fields)=>{
    const preview=review?.previewDecoration;
    return preview ? tools.action(caption,glyph,anchor=>showPdfDecorationForm(tools,anchor,fields,prepare,preview.inspect,
      {page:pageNumber,total,signal:preview.signal})) : tools.form(caption,glyph,fields,values=>projectedPdfEdit(prepare(values)));
  };
  const decoration = (kind: PdfDecoration, caption: Caption, glyph: string) => {
    const numbered = kind === 'page-number' || kind === 'bates';
    return decorateForm(caption, glyph, [
      ...(kind==='watermark'
        ? [field('preset',['水印预设','Watermark preset'],'','text',[
            ['', ['自定义','Custom']], ['保密',['保密','Confidential']], ['绝密',['绝密','Top secret']],
            ['严禁复制',['严禁复制','Do not copy']], ['内部资料',['内部资料','Internal use']],
          ]),field('first',['起始页','First page'],'1','number'),field('last',['结束页','Last page'],String(total),'number')]
        : pageBoundsFields),
      ...(kind==='watermark'?[field('face',['水印字体','Watermark typeface'],'','text',[
        ['',['自动','Automatic']],['Helvetica',['Helvetica','Helvetica']],['Times-Roman',['Times','Times']],
        ['Courier',['Courier','Courier']],['SimSun',['宋体','Songti']]]),
        field('pattern',['水印排列','Watermark pattern'],'single','text',[
          ['single',['单个','Single']],['tile',['平铺','Tile']]]),
        field('spacing',['平铺间距（pt）','Tile pitch (pt)'],'144','number')]:[]),
      field('group',['组名（同组替换）','Group (replace same group)'],kind),
      field('parity',['应用到','Apply to'],'all'),
      ...(kind==='header'||kind==='footer'?[field('alignment',['对齐方式','Alignment'],'left','text',[
        ['left',['左对齐','Left']],['center',['居中','Center']],['right',['右对齐','Right']]])]:[]),
      ...(kind==='page-number'?[field('numbering',['全册编号策略','Whole document numbering'],'sequence')]:[]),
      field('text', numbered ? ['前缀', 'Prefix'] : ['文字', 'Text']),
      ...(numbered ? [field('number', ['从此编号开始', 'Start at number'], '1', 'number')] : []),
      ...(kind === 'bates' ? [field('digits', ['最少位数', 'Minimum digits'], '6', 'number')] : []),
      field('size', ['字号（pt）', 'Font size (pt)'], kind === 'watermark' ? '30' : '11', 'number'),
      field('color', ['颜色', 'Color'], kind === 'watermark' ? '#8b8b8b' : '#222222', 'color'),
      field('offsetX',['水平偏移（pt）','Horizontal offset (pt)'],'0','number'),
      field('offsetY',['垂直偏移（pt）','Vertical offset (pt)'],'0','number'),
      field('angle',['旋转角度','Rotation (degrees)'],kind==='watermark'?'28':'0','number'),
      field('opacity',['不透明度（%）','Opacity (%)'],'100','number'),
    ], values => pdfDecorationCommands(snapshot, kind, omitUndefined({ first: Number(values.first), last: Number(values.last),
      face:values.face,pattern:values.pattern,spacing:Number(values.spacing),
      group:values.group,parity:values.parity,numbering:values.numbering,alignment:values.alignment,
      text: values.text ?? '', number: Number(values.number), digits: Number(values.digits), fontSize: Number(values.size),
      color: rgb(values.color ?? '#222222'),offsetX:Number(values.offsetX),offsetY:Number(values.offsetY),
      angle:Number(values.angle),opacity:Number(values.opacity)/100 })));
  };
  const removeDecoration=(role:PdfDecoration,caption:Caption)=>tools.action(caption,'eraser',anchor=>{
    const watermark=role==='watermark';
    const preview=review?.previewDecoration;
    if(!preview)return;
    const bounds=anchor.getBoundingClientRect();
    tools.app.popups.close();
    tools.app.act(async()=>{
      const result=await preview.decorations(role,preview.signal);
      if(preview.signal.aborted)return;
      const targets=records(result.targets);
      if(!targets.length){
        tools.app.alert(tools.label(watermark?['未找到可独立删除的水印。正文、页眉和不可区分的内容均会保留。',
          'No separate watermark was found. Text, headers and unrecognized content are preserved.']
          :['未找到该类型的独立页面装饰。','No separate decorations of this type were found.']));
        return;
      }
      const groups=new Map<string,Fields[]>();
      for(const item of targets){
        const id=stringValue(item.groupId);
        const group=groups.get(id);
        if(group)group.push(item);
        else groups.set(id,[item]);
      }
      const choices:OfficeOption[]=[...groups].map(([id,items])=>{
        const labels=[...new Set(items.map(item=>stringValue(item.text)))].join(' / ');
        return [id,[id+' · '+labels+' · '+items.length+' 页',id+' · '+labels+' · '+items.length+' pages']];
      });
      const first=targets.find(item=>item.pageNumber===pageNumber)??itemAt(targets, 0);
      showPdfDecorationForm(tools,bounds,[
        field('group',watermark?['选择水印组','Watermark group']:['选择装饰组','Decoration group'],stringValue(first.groupId),'text',choices),
        field('first',['起始页','First page'],'1','number'),field('last',['结束页','Last page'],String(total),'number'),
        field('parity',['应用到','Apply to'],'all'),
      ],values=>{
        const from=Number(values.first),to=Number(values.last);
        if(!Number.isSafeInteger(from)||!Number.isSafeInteger(to)||from<1||to<from||to>total)
          throw new RangeError(tools.label(['请选择有效的页码范围。','Choose a valid page range.']));
        const edits=(groups.get(values.group??'')??[]).flatMap(({pageNumber,groupId,nodeId})=>{
          const n=numeric(pageNumber);
          return n<from||n>to||values.parity!=='all'&&n%2!==Number(values.parity==='odd')
            ? []:[{operation:watermark?'removePageWatermark':'removePageDecoration',role,pageNumber,groupId,nodeId}];
        });
        if(!edits.length)throw new Error(tools.label(watermark?['选中的页内无可分离水印。','No separate watermark in this range.']:['所选页内没有此装饰。','No such decoration on the selected pages.']));
        return {operation:'batch',edits};
      },preview.inspect,{page:numeric(first.pageNumber),total,signal:preview.signal,automatic:true,
        note:tools.label(watermark?['只移除选中组的独立水印，正文、页眉和不可区分的内容会保留。',
          'Remove only the selected separate watermark. Text, headers and ambiguous content are preserved.']
          :['仅移除选中组的页面装饰，保留正文、逻辑页标签和其他装饰。','Remove only the selected decoration group. Body text, page labels and other decorations are preserved.']),
        commit:edit=>preview.commit(edit,numeric(result.revision),preview.signal)});
    });
  },{disabled:!review?.previewDecoration});
  const updateWatermark=tools.action(['更新文字水印','Update text watermark'],'refresh-cw',anchor=>{
    const preview=review?.previewDecoration;
    if(!preview)return;
    const bounds=anchor.getBoundingClientRect();
    tools.app.popups.close();
    tools.app.act(async()=>{
      const result=await preview.decorations('watermark',preview.signal);
      if(preview.signal.aborted)return;
      const groups=new Map<string,Fields[]>();
      for(const item of records(result.targets)){
        const id=stringValue(item.groupId);
        const group=groups.get(id);
        if(group)group.push(item);
        else groups.set(id,[item]);
      }
      if(!groups.size||isList(result.ambiguous)&&result.ambiguous.length){
        tools.app.alert(tools.label(['未找到可唯一定位的文字水印组。','Cannot identify unique text watermark groups.']));
        return;
      }
      const choices:OfficeOption[]=[...groups].map(([id,items])=>{
        const caption=id+' · '+stringValue(items[0]?.text)+' · '+items.map(item=>item.pageNumber).join(', ');
        return [id,[caption,caption]];
      });
      const initial=itemAt(choices, 0)[0],items=groups.get(initial);
      if(!items?.length)return;
      showPdfDecorationForm(tools,bounds,[
        field('group',['选择水印组','Watermark group'],initial,'text',choices),
        field('first',['起始页','First page'],String(itemAt(items, 0).pageNumber),'number'),
        field('last',['结束页','Last page'],String(itemAt(items, items.length-1).pageNumber),'number'),
        field('angle',['旋转角度','Rotation (degrees)'],String(numeric(object(itemAt(items, 0).style).rotationDegrees).toFixed(2)),'number'),
      ],values=>{
        const marks=groups.get(values.group??'');
        if(!marks?.length)throw new Error(tools.label(['请重新选择水印组。','Choose the group again.']));
        const source=itemAt(marks, 0),style=object(source.style);
        if(!numbers(style.color))throw new Error(tools.label(['无效的水印颜色。','Invalid watermark color.']));
        const first=Number(values.first),last=Number(values.last);
        const plan=pdfDecorationCommands(snapshot,'watermark',{first,last,number:0,digits:0,...optionalField('group', values.group),
          text:stringValue(source.text),angle:Number(values.angle),color:style.color,
          face:stringValue(style.face),opacity:numeric(style.opacity),fontSize:numeric(style.fontSize),
          ...(isList(style.spacing)?{pattern:'tile',spacing:numeric(style.spacing[0])}:{})});
        const removed=marks.filter(mark=>numeric(mark.pageNumber)<first||numeric(mark.pageNumber)>last)
          .map(({pageNumber,nodeId,groupId})=>({operation:'removePageWatermark',pageNumber,nodeId,groupId}));
        return {operation:'batch',edits:[...(plan.operation==='batch'?records(plan.edits):[plan]),...removed]};
      },preview.inspect,{page:numeric(itemAt(items, 0).pageNumber),total,signal:preview.signal,automatic:true,
        note:tools.label(['新范围内按该组首项样式居中更新。移除此组在范围外的水印，保留其他组和背景。',
          'Center the first style of this group on the new range. Remove it elsewhere and keep other groups and backgrounds.']),
        commit:edit=>preview.commit(edit,numeric(result.revision),preview.signal)});
    });
  },{disabled:!review?.previewDecoration});
  const removeWatermark=removeDecoration('watermark',['删除水印','Remove watermark']);
  const surfaceImage = (watermark: boolean) => {
    const caption: Caption = watermark ? ['图片水印', 'Image watermark'] : ['背景图片', 'Background image'];
    return tools.action(caption, watermark ? 'stamp' : 'image', anchor => {
      const specs=watermark ? [...pageBoundsFields,field('opacity',['不透明度（%）','Opacity (%)'],'35','number'),
        field('x',['水平位置（%）','Horizontal position (%)'],'50','number'),field('y',['垂直位置（%）','Vertical position (%)'],'50','number'),
        field('angle',['旋转角度','Rotation (degrees)'],'0','number'),
        field('layer',['图片层次','Image stacking'],'front','text',[
          ['front',['正文上方','Above page content']],['back',['正文下方','Below page content']]])]
        : [...pageBoundsFields,field('scale',['缩放（%）','Scale (%)'],'100','number'),
          field('offsetX',['水平偏移（pt）','Horizontal offset (pt)'],'0','number'),
          field('offsetY',['垂直偏移（pt）','Vertical offset (pt)'],'0','number')];
      const rows=specs.map(({id,label,value,type,options})=>({id,label:tools.label(label),value,type,step:'any',
        ...optionalField('options', options?.map(([value,caption])=>({value,label:tools.label(caption)})))}));
      const command=(values:Record<string,string>)=>{
        const range = pageBounds(values);
        if (!Number.isSafeInteger(range.pageNumber) || !Number.isSafeInteger(range.lastPage) || range.pageNumber < 1
          || range.lastPage < range.pageNumber || range.lastPage > total) throw new RangeError(tools.label(['页码范围无效', 'The page range is invalid']));
        const opacity = Number(values.opacity) / 100;
        if (watermark && (!Number.isFinite(opacity) || opacity <= 0 || opacity > 1)) throw new RangeError(tools.label(['不透明度应大于 0，且最多为 100%', 'Opacity must be greater than 0 and at most 100%']));
        const position={positionX:Number(values.x)/100,positionY:Number(values.y)/100,rotationDegrees:Number(values.angle)};
        if (watermark && (!Object.values(position).every(Number.isFinite) || position.positionX<0 || position.positionX>1
          || position.positionY<0 || position.positionY>1 || Math.abs(position.rotationDegrees)>180)) {
          throw new RangeError(tools.label(['位置须在 0 至 100%，角度须在 ±180°。','Use positions from 0 through 100% and an angle within ±180°.']));
        }
        if(watermark)return {operation:'addImageWatermark',...range,...position,opacity,layer:values.layer};
        const scale=Number(values.scale)/100,offsetX=Number(values.offsetX),offsetY=Number(values.offsetY);
        if(![scale,offsetX,offsetY].every(Number.isFinite)||scale<=0||scale>10||Math.max(Math.abs(offsetX),Math.abs(offsetY))>14400)
          throw new RangeError(tools.label(['缩放须大于 0 且不超过 1000%，偏移限于 ±14400 pt。','Use a positive scale up to 1000% and offsets within ±14400 pt.']));
        return {operation:'setPageBackground',...range,scale,offsetX,offsetY};
      };
      const saved=watermark?watermarkStyles(tools).filter(item=>item.image):[];
      const fields=saved.length?[{id:'template',label:tools.label(['图片水印样式','Image watermark style']),value:'',
        options:[{value:'',label:tools.label(['选择本地图片','Choose a local image'])},...saved.map(item=>({value:item.name,label:item.name}))]},...rows]:rows;
      tools.app.form(anchor,fields,values=>{
        const chosen=saved.find(item=>item.name===values.template);
        const settings={...values,...chosen?.values};
        const plan=command(settings);
        const location=anchor.getBoundingClientRect();
        const show=async(asset:WatermarkImage)=>{
          const preview=review?.previewDecoration;
          if (!preview) { await tools.dispatch(projectedPdfEdit({...plan,...asset})); return }
          showPdfDecorationForm(tools,location,specs.map(spec=>omitUndefined({...spec,value:settings[spec.id]})),
            next=>({...command(next),...asset}),preview.inspect,{page:plan.pageNumber,total,signal:preview.signal,automatic:true,
              ...(watermark && { watermarkImage: asset })});
        };
        if(chosen?.image)return show(chosen.image);
        view.file(caption,anchor,['png','jpeg','jpg'],data=>show({mimeType:data.mime,dataBase64:data.base64}));
        return undefined;
      });
    });
  };
  const selection = object(target.text?.editTarget);
  const editableText = stringValue(target.text?.text);
  const textRange = target.textRange;
  const hasTextTarget=Object.keys(selection).length > 0 && typeof target.text?.text === 'string' && Boolean(textRange || !target.selectedText);
  const wholeShaped=target.text?.shaped===true && target.text.nativeEditRestriction==='shaped-cluster' &&
    (!textRange || textRange.start===0 && textRange.end===editableText.length);
  const canReplaceWithFont=hasTextTarget && (!target.text?.nativeEditRestriction || wholeShaped);
  const restrictedText=pdfNativeEditNotice(target.text);
  const canReplace=hasTextTarget && (!restrictedText || target.text?.nativeEditRestriction==='type3');
  const replacement = (value: string) => action('replaceText', { target: selection, ...(textRange
    ? {replacements:[{...textRange,text:value}]} : {text:value}) });
  const ocrBlock = object(target.text?.ocrBlock);
  const ocrRef = stringValue(ocrBlock.ref);
  const image = object(target.image?.editTarget ?? target.image?.target);
  const imageName = stringValue(target.image?.name);
  const canEditImage = Object.keys(image).length > 0 && Boolean(imageName);
  const canReplaceNestedImage = Boolean(object(target.image?.replacementTarget).nodeId && imageName);
  const imageInfo = { target: image, imageName };
  const imagePlacement = object(target.image?.editablePlacement);
  const imageCrop = object(target.image?.editableCrop);
  const imageOpacity = typeof target.image?.opacity === 'number' ? target.image.opacity : 1;
  const placedImage = (overrides: Fields) => action('setImagePlacement', { ...imageInfo, ...imagePlacement, ...overrides });
  const alignedImage = (value = '') => {
    const placement = target.image && placeAlignedImage(target.image,imagePlacement,imageCrop,numeric(size.width),numeric(size.height),review?.pageViewRotation?.() ?? 0,value);
    if (!placement) throw new Error(tools.label(['无法对齐所选图片', 'The selected image cannot be aligned']));
    return placedImage(placement);
  };
  const graphicTag = canEditImage || Boolean(target.path);
  const tagTarget = canReplace ? selection : canEditImage ? image : target.path;
  const tagContent = tools.form(['给所选内容加标签', 'Tag selected content'], 'tag', [
    field('role', ['结构角色', 'Structure role'], graphicTag ? 'Figure' : 'P', 'text',
      graphicTag ? [['Figure', ['图形', 'Figure']]] : [
        ['P', ['段落', 'Paragraph']], ['H1', ['一级标题', 'Heading 1']], ['H2', ['二级标题', 'Heading 2']],
        ['H3', ['三级标题', 'Heading 3']], ['Span', ['行内文字', 'Inline text']],
      ]),
    ...(graphicTag ? [field('description', ['替代文字', 'Alternate description'], '', 'textarea')] : []),
  ], tagTarget ? values => action('tagContent', { role:values.role, target:tagTarget,
    ...(values.description ? { alternateDescription:values.description } : {}),
  }) : undefined);
  const markArtifact = tools.command(['标记为装饰', 'Mark as decorative'], 'sparkles',
    tagTarget ? action('tagContent', { role:'Artifact', target:tagTarget }) : undefined);
  const shapeGeometry = [box.x, box.y, box.x + box.width, box.y + box.height];
  const selectedLink = target.annotation?.subtype === 'Link' ? target.annotation : undefined;
  const linkFields = (link?: Fields) => {
    const destination = object(link?.destination);
    const url = stringValue(link?.url ?? object(link?.action).uri);
    return [field('type', ['链接类型', 'Link type'], link && url ? 'uri' : 'page', 'text', [
      ['page', ['文档内页码', 'Page in this document']], ['uri', ['外部网址', 'External URL']],
    ]), field('page', ['目标页码', 'Destination page'], String(numeric(destination.pageNumber) || pageNumber), 'number'),
    field('url', ['网址', 'Address'], url)];
  };
  const linkTarget = (values: Record<string, string>) => values.type === 'uri'
    ? { kind: 'uri' as const, uri: values.url?.trim() ?? '' } : { kind: 'page' as const, pageNumber: Number(values.page) };
  const annotations = (pageAnnotations ?? records(records(snapshot.pages).find(page => page.pageNumber === pageNumber)?.annotations))
    .filter(annotation => annotation.subtype !== 'Widget');
  const allFields = records(snapshot.formFields);
  const forms = allFields.filter(editablePdfField);
  const hasSignatureField=allFields.some(field=>field.type==='Sig' && field.terminal===true && records(field.widgets).length);
  const fieldTools = pdfFieldTools(view, allFields, pageNumber, defaultPoint, pdfFieldOptions, review?.placeField);
  const fieldGroupTools=target.fieldWidgets?.length && review?.placeField
    ? pdfFieldGroupTools(view,target.fieldWidgets,allFields,pageNumber,cropBox,numeric(size.rotation)+(review.pageViewRotation?.() ?? 0))
    : undefined;
  const flattenableFields=allFields.filter(field=>field.terminal && typeof field.ref==='string');
  const flattenFields=pdfFlattenControl(view,flattenableFields,'fields',pageNumber);
  const flatFormCopy=review?.flattenFormCopy ? pdfFlattenControl(view,flattenableFields,'fields',pageNumber,async ids=>review.flattenFormCopy?.(ids)) : undefined;
  const importFormCaption:Caption=['导入表单数据','Import form data'];
  function chooseFormData(anchor:HTMLElement):void {
    view.file(importFormCaption,anchor,['fdf','xfdf'],data=>review?.importFormData?.(data,()=>chooseFormData(anchor))
      ?? tools.dispatch({operation:'importFormData',dataBase64:data.base64}));
  }
  const flattenAnnotations = pdfFlattenControl(view, annotations.filter(annotation => annotation.subtype !== 'Popup'), 'annotations', pageNumber);
  const flatAnnotationCopy=review?.flattenFormCopy && object(snapshot.pdfAccess).annotate!==false ?
    pdfFlattenControl(view,annotations.filter(item=>!['Popup','Widget'].includes(String(item.subtype))),
      'annotations',pageNumber,async (ids,frame)=>review.flattenFormCopy?.(ids,pageNumber,frame)):undefined;
  const comment = pdfAnnotationTools(view, target, defaultPoint, review);
  const redaction = pdfRedactionTools(view, target, records(snapshot.pageSizes), rgb, review);
  const markup = (markupType: string) => target.quadPoints?.length ? action('addTextMarkupAnnotation', { markupType, quadPoints: target.quadPoints }) : undefined;
  const textMarkup = (kind:PdfTextMarkup, caption:Caption, glyph:string) => review?.markupText
    ? tools.action(caption,glyph,()=>review.markupText?.(kind),{pressed:review.markupMode?.()===kind})
    : tools.command(caption,glyph,target.selectedText ? markup(kind) : undefined);
  if (snapshot.pdfCertifiedFill) {
    const revision=String(object(snapshot.pdfCertifiedFill).signedRevision);
    return [tools.tab('forms',['填写表单','Fill form'],
      tools.group(['仅可勾选已核验的复选框','Verified checkboxes only'],
        tools.action(['填写字段','Fill a field'],'list-checks',()=>review?.openForm(),{pressed:true,disabled:!review})),
      tools.group(['签名覆盖修订 '+revision+' · 保存时追加修订','Signed revision '+revision+' · incremental save'],
        tools.action(['数字签名','Digital signatures'],'badge-check',()=>tools.app.act(()=>review?.signatures()),{disabled:!review})),
      tools.group(['文档','Document'],...officeViewTools(view,['properties'])))];
  }
  if (snapshot.pdfCertifiedAnnotationsOnly === true) {
    const supported = ['Text','FreeText','Line','Square','Circle','Polygon','PolyLine','Highlight','Underline',
      'Squiggly','StrikeOut','Stamp','Caret','Ink','Popup'];
    const annotation = object(target.annotation);
    const available = supported.includes(stringValue(annotation.subtype)) && !annotation.destination && !annotation.action;
    return [tools.tab('comment', ['批注', 'Comment'],
      tools.group(['批注与绘制', 'Notes and drawing'], tools.rows([comment.addNote, comment.addTextBox],
        [comment.ink, comment.line, comment.arrow, comment.stamp, comment.caret])),
      tools.group(['文字标注', 'Text markup'],
        textMarkup('Highlight',['高亮', 'Highlight'],'highlighter'),
        textMarkup('Underline',['下划线', 'Underline'],'underline'),
        textMarkup('StrikeOut',['删除线', 'Strikeout'],'strikethrough')),
      tools.group(['管理批注', 'Manage annotations'],
        tools.rows([comment.list, comment.next], available ? [comment.appearance, comment.move, comment.deletion] : [])),
      tools.group(['文档', 'Document'], ...officeViewTools(view,['properties'])))];
  }
  const tabOrder = records(snapshot.annotationTabOrders).find(order => order.pageNumber === pageNumber);
  const pageWidgets = records(tabOrder?.entries).filter(item => item.subtype === 'Widget');
  const widgetNames = new Map<string, string>();
  for (const item of records(snapshot.formFields)) for (const widget of records(item.widgets)) {
    const state = records(object(widget.appearance).normal).map(entry => stringValue(entry.state)).find(value => value && value !== 'Off');
    const title = stringValue(item.alternateName ?? item.name);
    if (title) widgetNames.set(stringValue(widget.id), state ? title + ' · ' + state : title);
  }
  const sortFields = tools.form(['字段制表顺序', 'Field tab order'], 'list-ordered', [
    field('mode', ['顺序', 'Order'], stringValue(tabOrder?.declaredMode) || 'default', 'text', tabModes),
  ], pageWidgets.length ? values => action('setPageTabOrder', { mode: values.mode === 'default' ? null : values.mode }) : undefined);
  const manualFields = tools.form(['自定义字段顺序', 'Custom field order'], 'list-start',
    pageWidgets.map((widget, index) => {
      const name = widgetNames.get(stringValue(widget.id)) ?? tools.label(['字段', 'Field']) + ' ' + (index + 1);
      return field(String(index), [name, name], String(index + 1), 'number');
    }), pageWidgets.length > 1 && pageWidgets.every(widget => typeof widget.ref === 'string') ? values => {
      const sorted = pageWidgets.map((widget, index) => ({ id: widget.id, position: Number(values[String(index)]) })).sort((a, b) => a.position - b.position);
      if (sorted.some((item, index) => item.position !== index + 1)) {
        throw new Error(tools.label(['请为每个字段填写不重复的连续顺序号', 'Give each field a unique consecutive order number']));
      }
      return action('setPageTabOrder', { mode: 'W', widgetIds: sorted.map(item => item.id) });
    } : undefined);
  const pageLabel = records(snapshot.pageLabels).find(item => item.pageNumber === pageNumber);
  const labelRange = records(snapshot.pageLabelRanges).find(item => item.pageNumber === pageNumber);
  const labelStyles: OfficeOption[] = [
    ['D', ['1, 2, 3', '1, 2, 3']], ['R', ['I, II, III', 'I, II, III']], ['r', ['i, ii, iii', 'i, ii, iii']],
    ['A', ['A, B, C', 'A, B, C']], ['a', ['a, b, c', 'a, b, c']], ['prefix', ['仅前缀', 'Prefix only']],
  ];
  const addText = tools.form(['添加文字', 'Add text'], 'type', [field('text', ['文字', 'Text']), field('size', ['字号', 'Font size'], '12', 'number'),
    field('color', ['颜色', 'Color'], '#222222', 'color')], values => action('appendText', { ...defaultPoint, text: values.text, fontSize: Number(values.size), color: rgb(values.color) }));
  const placeText = tools.action(['在页上添加文字', 'Place text on page'], 'text-cursor-input',
    () => review?.placeText?.(), { disabled: !review?.placeText, pressed:review?.drawingMode?.()==='text-area' });
  const replace = tools.form(['编辑选中文字', 'Edit selected text'], 'square-pen',
    [field('text', ['文字', 'Text'], ocrRef ? stringValue(ocrBlock.text) : textRange
      ? editableText.slice(textRange.start, textRange.end) : editableText)],
    ocrRef && review ? async values => projectedPdfEdit(await review.editOcr(pageNumber, ocrRef, values.text ?? ''))
      : canReplace ? values => replacement(values.text ?? '') : undefined);
  const editWithFont = tools.action(['用替换字体编辑', 'Edit with a replacement font'], 'case-sensitive', anchor => {
    const start = textRange?.start ?? 0, end = textRange?.end ?? editableText.length;
    view.file(['选择可嵌入的 TrueType 字体', 'Choose an embeddable TrueType font'], anchor, ['ttf'], async file => {
      const name=stringValue(object(target.text?.editorAppearance).fontName ?? target.text?.fontName);
      showPdfEmbeddedFont(tools,file,editableText.slice(start,end),{pageNumber,target:selection,start,end},name,review?.previewReplacementFont);
    });
  }, { disabled: !canReplaceWithFont || Boolean(ocrRef) || !editableText });
  const reflowText = tools.action(['原生文字块排版','Native text block layout'],'wrap-text',()=>{
    const fontSize=numeric(target.text?.fontSize) || 12;
    review?.reflowTextBlock?.({pageNumber,target:selection,start:0,end:editableText.length},
      {text:editableText,width:Math.max(1,numeric(target.text?.width)||100),height:fontSize*2.5,fontSize,spacing:numeric(object(target.text?.editorAppearance).spacing)});
  },{disabled:!canReplace || Boolean(restrictedText) || Boolean(ocrRef) || !editableText || !review?.reflowTextBlock});
  const textSelection={pageNumber,target:selection,start:textRange?.start ?? 0,end:textRange?.end ?? editableText.length};
  const canStyle=canReplace && !restrictedText && !ocrRef && Boolean(editableText);
  const styledRuns=target.textStyleRanges ?? (canStyle && target.text ? [{text:target.text,start:textSelection.start,end:textSelection.end}] : []);
  const styleTargets=styledRuns.every(({text})=>!pdfNativeEditNotice(text) && !text.ocrBlock && Object.keys(object(text.editTarget)).length>0)
    ? styledRuns.map(({text,start,end})=>({pageNumber,target:object(text.editTarget),start,end})) : [];
  const styleEdit=(operation:'setTextStyle'|'clearTextStyle',style?:Fields): PdfEdit | undefined=>{
    const edits=styleTargets.map(target=>pdfOperation({operation,...target,...(style ? {style} : {})}));
    // The ribbon also builds these commands with no editable selection.
    return edits.length>1 ? {operation:'batch',edits} : edits[0];
  };
  const styleSummary=styledRuns.length ? element('div','pdf-text-appearance-summary') : undefined;
  if (styleSummary) {
    const styles=styledRuns.map(({text})=>({text,appearance:object(text.editorAppearance)}));
    const summary=(key:string,caption:Caption,values:string[])=>{
      const unique=new Set(values.filter(Boolean));
      if (!unique.size) return;
      const value=unique.size>1 ? tools.label(['混合','Mixed']) : itemAt([...unique], 0);
      const entry=element('span','',tools.label(caption)+' · '+value);
      entry.dataset.pdfTextStyle=key;
      entry.toggleAttribute('data-pdf-mixed',unique.size>1);
      styleSummary.append(entry);
    };
    summary('family',['字体','Font'],styles.map(({text,appearance})=>stringValue(appearance.fontName ?? text.fontName)));
    summary('size',['字号','Size'],styles.map(({text})=>text.fontSize ? Number(numeric(text.fontSize).toFixed(2))+' pt' : ''));
    summary('color',['字色','Color'],styles.map(({appearance})=>{
      const color=appearance.color;
      return numbers(color) && color.length===3
        ? '#'+color.map(channel=>Math.round(Math.max(0,Math.min(1,channel))*255).toString(16).padStart(2,'0')).join('').toUpperCase() : '';
    }));
    for (const [key,caption] of [['bold',['粗体','Bold']],['italic',['斜体','Italic']]] as const) {
      summary(key,caption,styles.map(({appearance})=>typeof appearance[key]==='boolean'
        ? tools.label(appearance[key] ? ['开启','On'] : ['关闭','Off']) : ''));
    }
    styleSummary.setAttribute('role','status');
    styleSummary.tabIndex=0;
    styleSummary.setAttribute('aria-label',Array.from(styleSummary.children,item=>item.textContent).join(' · '));
  }
  const copyStyle=tools.action(['吸取文字格式','Pick up text formatting'],'pipette',()=>{
    if (review?.copyTextStyle) tools.app.act(async()=>review.copyTextStyle?.(textSelection));
  },{disabled:!canStyle || !review?.copyTextStyle,pressed:Boolean(review?.textBrush)});
  const painter=tools.action(['连续格式刷','Format painter'],'paint-roller',()=>{
    if(review?.brushSource)review.cancelBrush?.();
    else if(review?.copyTextStyle)tools.app.act(async()=>review.copyTextStyle?.(textSelection,true));
  },{pressed:!!review?.brushSource,disabled:!review?.brushSource && (!canStyle || !review?.copyTextStyle)});
  painter.title=review?.brushSource ? tools.label(['格式刷 · '+review.brushSource+' · 必要时适配字宽 · Esc 退出','Format painter · '+review.brushSource+' · Fit width as needed · Esc to exit'])
    : tools.label(['吸取格式后拖选要应用的文字，可连续使用','Pick up formatting and drag over one or more ranges']);
  const textBackground=tools.action(['正文文字底色','Text background'],'paint-bucket',()=>tools.app.alert(tools.label([
    '当前原生文字不能在改字、换行和移框时可靠保留底色。可在批注中使用高亮，标记将单独列在审阅列表中。',
    'A fill cannot yet follow edits, reflow and moves reliably. Highlight on the Comment tab creates a separate review item.',
  ])),{disabled:!styleTargets.length});
  textBackground.title=tools.label(['正文文字底色 · 暂不支持随字移动，查看说明','Text background · Anchor unavailable, show details']);
  const applyStyle=tools.command(['刷入所选文字','Apply captured text formatting'],'paint-roller',
    review?.textBrush ? styleEdit('setTextStyle',review.textBrush) : undefined);
  const clearStyle=tools.command(['清除文字直接式样','Clear direct text formatting'],'eraser',
    styleEdit('clearTextStyle'));
  const formatting=element('div','pdf-text-style-controls');
  const common=(items:string[])=>items.length && items.every(value=>value===items[0]) ? itemAt(items, 0) : '';
  const families=['Helvetica','Times','Courier'];
  const fontFamily=common(styledRuns.map(({text})=>{
    const name=stringValue(object(text.editorAppearance).fontName ?? text.fontName).replace(/^[A-Z]{6}\+/u,'');
    return families.find(family=>name.startsWith(family)) ?? name;
  }));
  const fontSize=common(styledRuns.map(({text})=>text.fontSize ? String(Number(numeric(text.fontSize).toFixed(2))) : ''));
  const sizes=['8','9','10','11','12','14','16','18','20','22','24','28','32','36','48','60','72','96'];
  if(tools.app.language.startsWith('zh'))sizes.push(...pdfNamedSizes());
  const applyFormat=async(style:Fields)=>{
    const edit=styleEdit('setTextStyle',style);
    if (edit) await tools.dispatch(projectedPdfEdit(edit));
  };
  function formatMenu(key:'family'|'size',caption:Caption,glyph:string,current:string,choices:string[]) {
    const control=tools.action(caption,glyph,anchor=>{
      const invalid=key==='family' ? (value:string)=>tools.label([
        '当前 PDF 文字工具未提供字体“'+value.trim()+'”。请保留原字体，或在字体列表中选择 '+choices.join('、')+'。',
        'The PDF text tool does not offer “'+value.trim()+'”. Keep the original font or choose '+choices.join(', ')+' in the font list.',
      ])
        : tools.label(['请输入 1 至 300 pt 的字号。','Enter a font size from 1 through 300 pt.']);
      const style=(value:string)=>({[key]:key==='size' ? Number(value) : value});
      openPdfTextStyleMenu(tools.app,anchor,{label:tools.label(caption),current,choices,invalid,size:key==='size',
        ...optionalField('preserve', review?.preserveTextSelection?.()),
        parse(value) {
          const typed=value.trim();
          if (key==='family') return choices.find(choice=>choice.toLowerCase()===typed.toLowerCase());
          return parsePdfFontSize(typed);
        },
        async preview(value,signal) { await review?.previewTextFormat?.(value ? styleEdit('setTextStyle',style(value)) : undefined,signal) },
        apply:value=>applyFormat(style(value)),
      });
    },{disabled:!styleTargets.length,compact:true});
    control.setAttribute('aria-haspopup','dialog');
    control.setAttribute('aria-expanded','false');
    if(current) control.setAttribute('aria-description',current);
    if(key==='size' && current)control.title=tools.label([describePdfSize(current),current+' pt']);
    return control;
  }
  formatting.append(formatMenu('family',['选择字体','Choose font family'],'type',fontFamily,families),
    formatMenu('size',['选择字号','Choose font size'],'baseline',fontSize,sizes));
  for(const [change,caption] of [[-1,['减小字号 1 pt','Decrease size 1 pt']],[1,['增大字号 1 pt','Increase size 1 pt']]] as const) {
    const size=Math.max(1,Math.min(300,Number(fontSize)+change));
    const step=tools.action(caption,change>0?'plus':'minus',()=>tools.app.act(()=>applyFormat({size})),
      {compact:true,disabled:!styleTargets.length || !fontSize || size===Number(fontSize)});
    step.title=tools.label(caption)+(fontSize?' · '+fontSize+' → '+size+' pt':'');
    formatting.append(step);
  }
  for (const [key,caption,glyph] of [['bold',['切换粗体','Toggle bold'],'bold'],['italic',['切换斜体','Toggle italic'],'italic'],
    ['underline',['正文下划线','Text underline'],'underline'],['strike',['正文删除线','Text strikethrough'],'strikethrough'],
    ['super',['上标','Superscript'],'superscript'],['sub',['下标','Subscript'],'subscript']] as const) {
    const states=styledRuns.map(({text})=>{
      const appearance=object(text.editorAppearance);
      return key==='super'?numeric(appearance.risePoints)>0:key==='sub'?numeric(appearance.risePoints)<0:appearance[key]===true;
    });
    const active=states.length>0 && states.every(Boolean);
    const mixed=!active && states.some(Boolean);
    const toggle=tools.action(caption,glyph,()=>tools.app.act(()=>applyFormat(
      key==='super'||key==='sub'?{rise:active?'normal':key}:{[key]:!active})),
      {disabled:!styleTargets.length,compact:true,pressed:active});
    toggle.setAttribute('aria-pressed',mixed?'mixed':String(active));
    toggle.dataset.pdfStyleToggle=key;
    if (mixed) toggle.title=tools.label(caption)+' · '+tools.label(['混合','Mixed']);
    formatting.append(toggle);
  }
  const styleChoices: readonly OfficeOption[] = [['', ['保持', 'Keep']], ['true', ['开启', 'On']], ['false', ['关闭', 'Off']]];
  const textStyle = tools.form(['所选文字格式', 'Selected text formatting'], 'baseline', [
    field('family',['字体','Font family'],'','text',[['',['保持','Keep']],['Helvetica',['Helvetica','Helvetica']],
      ['Times',['Times','Times']],['Courier',['Courier','Courier']]]),
    field('size',['字号（pt）','Font size (pt)'],'','number'),
    field('color',['字色（#RRGGBB）','Text color (#RRGGBB)']),
    field('bold',['粗体','Bold'],'','text',styleChoices), field('italic',['斜体','Italic'],'','text',styleChoices),
    field('underline',['添加下划线','Add underline'],'','text',styleChoices.slice(0,2)),
    field('strike',['添加删除线','Add strikethrough'],'','text',styleChoices.slice(0,2)),
    field('rise',['基线','Baseline'],'','text',[['',['保持','Keep']],['normal',['正常','Normal']],
      ['super',['上标','Superscript']],['sub',['下标','Subscript']]]),
    field('spacing',['字符距（pt）','Character spacing (pt)'],'','number'),
    field('opacity',['文字不透明度（%）','Text opacity (%)'],'','number'),
  ], styleTargets.length ? values=>{
    const style: Fields={};
    for (const key of ['size','spacing','opacity']) if (values[key]?.trim()) style[key]=Number(values[key])/(key==='opacity' ? 100 : 1);
    for (const key of ['bold','italic','underline','strike']) if(values[key]) style[key]=values[key]==='true';
    for (const key of ['family','rise']) if (values[key]) style[key]=values[key];
    const ink=values.color?.trim();
    if (ink) {
      if (!/^#[0-9a-f]{6}$/iu.test(ink)) throw new TypeError(tools.label(['请输入 #RRGGBB 格式的颜色','Enter a color in #RRGGBB format']));
      style.color=rgb(ink);
    }
    return styleEdit('setTextStyle',style);
  } : undefined, 'element', review?.preserveTextSelection);
  const pageLabels=new Map(records(snapshot.pageLabels).map(item=>[item.pageNumber,stringValue(item.label)]));
  const pageCaption=(page:number)=>{
    const label=pageLabels.get(page);
    return label && label!==String(page) ? page+' · '+label : String(page);
  };
  const sourcePages = (replace: boolean) => {
    const label: Caption = replace ? ['用文件页面替换', 'Replace from PDF'] : ['从 PDF 插入页面', 'Insert pages from PDF'];
    return tools.action(label, replace ? 'file-pen' : 'file-input', anchor => {
      const formAnchor=anchor.getBoundingClientRect();
      const selection=review?.selectedPages?.()??[];
      const targets=selection.length?selection:[openView?.().pageNumber??pageNumber];
      view.file(label,anchor,['pdf'],async data=>{
        const caption = replace ? tools.label(['来源页码', 'Source page']) : tools.label(['来源页码范围，留空导入全部', 'Source page range, blank for all']);
        tools.app.form(formAnchor,[{id:'range',label:caption,value:replace?'1':''},...(!replace ?
          [{id:'position',label:tools.label(['插入后起始页码','First page after insertion']),value:String(pageNumber+1),type:'number'}] : [
            {id:'target',label:tools.label(['只替换一个目标页','Replace one target page']),value:String(targets.includes(pageNumber)?pageNumber:targets[0]),
              options:targets.map(page=>({value:String(page),label:pageCaption(page)}))},
            {id:'policy',label:tools.label(['旧页交互对象','Existing page interactions']),value:'retain',options:[
              {value:'retain',label:tools.label(['保留字段和批注','Keep fields and annotations'])},
              {value:'fields',label:tools.label(['保留字段和标签批注，移除普通批注','Keep fields and tagged annotations only'])},
            ]}])],
        async values=>{
          const range=values.range?.trim();
          const pageNumbers=range ? pdfPageRange(range,100_000) : undefined;
          if (range && !pageNumbers?.length || replace && pageNumbers?.length!==1) {
            throw new RangeError(tools.label(['请输入有效的来源页码','Enter a valid source page range']));
          }
          const destination=replace ? {replacePage:Number(values.target),replacementPolicy:values.policy} : {position:Number(values.position)};
          const edit={operation:'importPages',dataBase64:data.base64,...destination,...(pageNumbers?{pageNumbers}:{})};
          if (review?.previewPageImport) review.previewPageImport([{name:data.name,edit}]);
          else await tools.dispatch(projectedPdfEdit(edit));
        });
      });
    });
  };
  const officeFormats = pdfOfficeTargets().map(([,format]) => format);
  const insertSources: Caption=['从文件插入页面','Insert pages from files'];
  const insertSourcePages=tools.action(insertSources,'file-input',anchor=>{
    if(!review?.previewPageImport)return;
    const preview=review.previewPageImport;
    view.files(insertSources,['png','jpg','jpeg','webp','txt',...officeFormats],async files=>{
      review.sourcePages?.(files,pageNumber,preview);
    },anchor);
  },{disabled:!review?.sourcePages||!review.previewPageImport});
  const toPdf:Caption=['批量转为 PDF','Batch export to PDF'];
  const batchToPdf=tools.action(toPdf,'files',anchor=>{
    if(!review?.previewPageImport)return;
    const preview=review.previewPageImport;
    view.files(toPdf,officeFormats,async files=>review.sourcePages?.(files,pageNumber,preview,true),anchor);
  },{disabled:!review?.sourcePages || !review.previewPageImport || !officeFormats.length});
  const mergePdf: Caption = ['合并 PDF 文件', 'Merge PDF files'];
  const chooseMergeFiles=(receive:(next:import('./pdf-page-import-preview.js').PdfPageImportSource[])=>void)=>
    view.files(mergePdf,['pdf'],async sources=>{
      if (sources.length) receive(sources.map(({name,path,base64})=>({
        name,path,edit:{operation:'importPages',dataBase64:base64},
      })));
    });
  const mergeFiles = tools.action(mergePdf,'combine',()=>chooseMergeFiles(imports=>
    review?.previewPageImport?.(imports,chooseMergeFiles)),{disabled:!review?.previewPageImport});
  const stitch=tools.action(['拼接页面','Stitch pages'],'columns-2',anchor=>{
    const page=openView?.().pageNumber??pageNumber;
    const start=Math.max(1,Math.min(total-1,page));
    const selected=review?.selectedPages?.()??[];
    tools.app.pdfForm(anchor,[
      {id:'range',label:tools.label(['拼接页码范围','Pages to stitch']),value:selected.length>1?selected.join('，'):start+'-'+(start+1)},
      {id:'direction',label:tools.label(['拼接方向','Direction']),value:'horizontal',options:[
        {value:'horizontal',label:tools.label(['从左到右','Left to right'])},
        {value:'vertical',label:tools.label(['从上到下','Top to bottom'])},
        {value:'grid',label:tools.label(['多列，逐行排列','Grid, row by row'])},
      ]},
      {id:'columns',label:tools.label(['拼接列数','Columns']),value:'2',type:'number',min:'1',step:'1',enabledWhen:{id:'direction',value:'grid'}},
    ],async values=>tools.dispatch(pdfOperation({operation:'stitchPages',pageNumbers:pdfPageRange(values.range??'',total,16),
      direction:values.direction,...(values.direction==='grid'?{columns:Number(values.columns)}:{})})),undefined,undefined,form=>{
      const summary=element('div','pdf-range-summary');
      const update=()=>{
        const pages=pdfPageRange(form.querySelector('input')?.value??'',total,16);
        const direction=form.querySelector('select')?.value;
        const columns=direction==='grid'?form.querySelector<HTMLInputElement>('input[type=number]')?.valueAsNumber??NaN
          :direction==='horizontal'?pages.length:1;
        const button=form.querySelector('button');
        if(!button)return;
        button.disabled=true;
        if(pages.length<2){summary.textContent=tools.label(['请选择 2 至 16 页','Choose 2 to 16 pages']);return}
        if(!Number.isSafeInteger(columns)||columns<1||columns>pages.length){
          summary.textContent=tools.label(['列数不能超过选中的页数。','Choose no more columns than pages.']);return;
        }
        const sizes=pages.map(n=>itemAt(records(snapshot.pageSizes), n-1));
        const sumMax=(key:'width'|'height',groups:number,index:(i:number)=>number)=>
          Math.round(Array.from({length:groups},(_,k)=>Math.max(...sizes.filter((_,i)=>index(i)===k).map(size=>numeric(size[key]))))
            .reduce((a,b)=>a+b,0));
        const rows=Math.ceil(pages.length/columns);
        const width=sumMax('width',columns,i=>i%columns),height=sumMax('height',rows,i=>Math.floor(i/columns));
        button.disabled=width>14400||height>14400;
        summary.textContent=pages.map(pageCaption).join('、')+' → '+tools.label(['一张新纸','One new sheet'])
          +' · '+width+' × '+height+' pt · '+rows+' × '+columns+'\n'+
          tools.label(['合并 PDF 文件会按顺序追加多页。页面尺寸只改纸张大小。','Merge appends separate pages. Page size changes only the sheet dimensions.'])
          +'\n'+tools.label(['链接目标将改到新页。无法安全转换的链接或批注会阻止拼接。','Links move to the new sheet. Unsafe link or annotation conversions prevent stitching.'])
          +(button.disabled?' '+tools.label(['超过纸张尺寸上限。','Sheet size exceeds the limit.']):'');
      };
      form.prepend(summary);form.addEventListener('input',update);form.addEventListener('change',update);update();
    });
  },{disabled:total<2});
  const splitPage = tools.action(['分割当前页面', 'Split current page'], 'split',anchor=>{
    const cancel=new AbortController();
    tools.app.pdfForm(anchor,[
      {id:'columns',label:tools.label(['列数','Columns']),value:'2',type:'number'},
      {id:'rows',label:tools.label(['行数','Rows']),value:'1',type:'number'},
    ],async values=>{
    const columns=Number(values.columns), rows=Number(values.rows);
    const count=columns*rows;
    if (!Number.isSafeInteger(columns) || !Number.isSafeInteger(rows) || columns<1 || rows<1 || count<2 || count>16) {
      throw new RangeError(tools.label(['请选择 2 至 16 个页面区域','Choose from 2 to 16 page regions']));
    }
    const [left,bottom,right,top]=cropBox;
    const rotation=numeric(size.rotation);
    const point=(x:number,y:number) => {
      const [u,v] = rotation===90 ? [y,x] : rotation===180 ? [1-x,y] : rotation===270 ? [1-y,1-x] : [x,1-y];
      return [left+u*(right-left),bottom+v*(top-bottom)] as const;
    };
    const copies=Array.from({length:count-1},(_,index)=>action('duplicatePage',{position:pageNumber+index+1,preserveSourceLabel:true}));
    const regions=Array.from({length:count},(_,index)=>{
      const column=index%columns, row=Math.floor(index/columns);
      const a=point(column/columns,row/rows),b=point((column+1)/columns,(row+1)/rows);
      return {operation:'setPageGeometry',pageNumber:pageNumber+index,
        cropBox:[Math.min(a[0],b[0]),Math.min(a[1],b[1]),Math.max(a[0],b[0]),Math.max(a[1],b[1])]};
    });
    await tools.dispatch({operation:'batch',edits:[...copies,...regions].map(pdfOperation)});
    },undefined,()=>cancel.abort(),form=>{
      const grid=element('div','pdf-split-grid'),paper=element('div','pdf-split-sheet');
      const caption=element('div','pdf-range-summary');
      const [x,y,right,top]=cropBox,rot=numeric(size.rotation);
      const ratio=rot%180 ? (top-y)/(right-x):(right-x)/(top-y);
      paper.style.aspectRatio=String(ratio);
      paper.style.inlineSize=Math.min(236,ratio*205)+'px';
      paper.append(grid);form.prepend(paper,caption);
      const update=()=>{
        const [columns=NaN,rows=NaN]=[...form.querySelectorAll('input')].map(node=>node.valueAsNumber);
        const count=columns*rows;
        const valid=Number.isInteger(columns)&&Number.isInteger(rows)&&columns>=1&&rows>=1&&count>1&&count<=16;
        const submit=form.querySelector('button');
        if(submit)submit.disabled=!valid;
        caption.textContent=pageCaption(pageNumber)+' · '+rot+'° · '+(valid
          ? tools.label(['同一文件内按顺序生成 '+count+' 页，区域外内容仍可能保留。','Create '+count+' pages in this file. Cropped content may remain.'])
          :tools.label(['请选择 2 至 16 个页面区域','Choose from 2 to 16 page regions']));
        grid.replaceChildren();
        if(valid){
          grid.style.gridTemplateColumns='repeat('+columns+', 1fr)';
          for(let i=1;i<=count;i++)grid.append(element('div','',String(i)));
        }
      };
      form.addEventListener('input',update);form.addEventListener('change',update);update();
      void review?.pageSample?.(pageNumber,cancel.signal)?.then(canvas=>{
        if(canvas && !cancel.signal.aborted)paper.prepend(canvas);
      }).catch(()=>{if(!cancel.signal.aborted)paper.prepend(element('span','muted',tools.label(['仅显示纸张范围','Sheet outline only'])))});
    });
  });
  const deletePage=tools.action(['删除页','Delete page'],'trash-2',anchor=>review?.deletePage?.(anchor,pageNumber),
    {disabled:!review?.deletePage || total<2});
  if(total<2)deletePage.setAttribute('aria-description',deletePage.title=tools.label(['请至少保留一页，再删除其余页。','Keep at least one page before deleting the others.']));
  const viewerPreferences = object(snapshot.viewerPreferences);
  const initialView = tools.form(['打开时的页面排列', 'Page layout on opening'], 'book-open', [
    field('layout', ['页面排列', 'Page layout'], stringValue(viewerPreferences.pageLayout) || 'SinglePage', 'text', pageLayouts),
    field('direction', ['阅读方向', 'Reading direction'], stringValue(viewerPreferences.direction) || 'L2R', 'text', readingDirections),
  ], values => ({ operation: 'setViewerPreferences', pageLayout: values.layout, direction: values.direction }));
  const savedPresentation = object(size.presentation);
  const pageDuration = tools.form(['设置页停留时间', 'Set page duration'], 'timer', [
    field('duration', ['停留秒数（留空时手动翻页）', 'Seconds on page (blank to advance manually)'],
      savedPresentation.duration === undefined ? '' : String(savedPresentation.duration), 'number'),
  ], values => action('setPagePresentation', { duration: values.duration?.trim() ? Number(values.duration) : null }));
  const savedTransition = object(savedPresentation.transition);
  const pageTransition = tools.action(['页面切换', 'Page transition'], 'blend', anchor => tools.app.popups.menu(anchor, [
    ...pdfTransitionChoices.map(([style, caption]) => ({ label: tools.label(caption), run: () => {
      if (style === 'R') { tools.app.act(() => tools.dispatch(action('setPagePresentation', { transition: { style } }))); return }
      const authored = style === savedTransition.style ? savedTransition : {};
      const axes = style === 'Split';
      const motions = style === 'Split' || style === 'Box';
      const directions = style === 'Wipe' ? transitionDirections : ['Push', 'Cover', 'Uncover'].includes(style)
        ? transitionDirections.filter(([value]) => value === '0' || value === '270') : [];
      tools.app.form(anchor, [
        { id: 'duration', label: tools.label(['切换秒数', 'Transition seconds']), type: 'number', step: 'any', value: String(authored.duration ?? 1) },
        ...(axes ? [{ id: 'axis', label: tools.label(['分割轴', 'Split axis']), value: String(authored.axis ?? 'H'),
          options: transitionAxes.map(([value, label]) => ({ value, label: tools.label(label) })) }] : []),
        ...(motions ? [{ id: 'motion', label: tools.label(['移动方式', 'Motion']), value: String(authored.motion ?? 'I'),
          options: transitionMotions.map(([value, label]) => ({ value, label: tools.label(label) })) }] : []),
        ...(directions.length ? [{ id: 'direction', label: tools.label(['切换方向', 'Transition direction']), value: String(authored.direction ?? 0),
          options: directions.map(([value, label]) => ({ value, label: tools.label(label) })) }] : []),
      ], values => tools.dispatch(action('setPagePresentation', { transition: { style, duration: Number(values.duration),
        axis: values.axis, motion: values.motion, ...(values.direction ? { direction: Number(values.direction) } : {}) } })));
    } })),
    { ...tools.item(['清除切换效果', 'Clear transition'], savedPresentation.transition ? action('setPagePresentation', { transition: null }) : undefined), separated: true },
  ]));
  const saveOpenView = tools.action(['保存当前缩放为打开视图', 'Save current zoom as opening view'], 'scan',
    () => { if (openView) tools.app.act(() => tools.dispatch({ operation: 'setOpenView', ...openView() })) }, { disabled: !openView });
  const imageFile = (caption: Caption, glyph: string, fields: Fields) => tools.action(caption, glyph,
    anchor => view.file(caption,anchor,['png','jpeg','jpg'],data=>tools.dispatch(action('addImage',{...fields,mimeType:data.mime,dataBase64:data.base64}))));
  const replaceImage=()=>{
    const permitted=Boolean(review?.replaceImage) && object(snapshot.pdfAccess).modify!==false;
    const control=tools.action(['替换图片','Replace image'],'image-up',anchor=>{
      if (target.image) review?.replaceImage?.(anchor,target.page,target.image);
    },{disabled:!(canEditImage || canReplaceNestedImage) || !permitted});
    if(control.disabled)control.title=tools.label(permitted ? ['请先选择一张可替换的图片','Select a replaceable picture first']
      : ['当前 PDF 权限不允许替换图片','PDF permissions prevent picture replacement']);
    return control;
  };
  const mediaFile = (caption: Caption, glyph: string, mediaKind: 'audio' | 'video', extensions: string[]) => tools.action(caption, glyph,
    anchor => view.file(caption, anchor, extensions, data => tools.dispatch(action('addEmbeddedMedia', {
      ...defaultPoint, width:mediaKind==='video' ? 160 : 72, height:mediaKind==='video' ? 90 : 42,
      mediaKind, filename:data.name, mimeType:data.mime, dataBase64:data.base64,
    }))));

  const signatureWidgets = allFields.flatMap(field => field.type === 'Sig' && field.terminal && typeof field.ref === 'string'
    && !(numeric(field.flags) & 1) && object(field.signatureLock).signed !== true
    ? records(field.widgets).filter(widget => typeof widget.ref === 'string').map(widget => ({ field, widget })) : []);
  const signatureAppearance = tools.action(['设置签名域外观', 'Set signature field appearance'], 'image-up', anchor => {
    const caption: Caption = ['选择签名外观图片', 'Choose signature appearance image'];
    tools.app.popups.menu(anchor, signatureWidgets.map(({ field, widget }) => ({
      label: [stringValue(field.alternateName ?? field.name), numeric(widget.pageNumber) || undefined].filter(Boolean).join(' · '),
      run: () => view.file(caption, anchor, ['png', 'jpeg', 'jpg'], data => tools.dispatch({ operation: 'setSignatureAppearance',
        fieldId: pdfId(field.id), widgetId: pdfId(widget.id), mimeType: data.mime, dataBase64: data.base64 })),
    })));
  }, { disabled: !signatureWidgets.length });
  signatureAppearance.setAttribute('aria-haspopup', 'menu');
  const placeSignature=tools.action(['在页上放置签名外观','Place signature appearance on page'],'signature',anchor=>{
    if (!review?.placeSignatureAppearance) return;
    const place=review.placeSignatureAppearance;
    const release=review.holdRibbonMenu?.();
    anchor.setAttribute('aria-expanded','true');
    const caption:Caption=['导入签名外观','Import signature appearance'];
    tools.app.popups.menu(anchor,[
      {label:tools.label(['手写签名外观','Draw signature appearance']),icon:'pen-tool',run:()=>tools.app.act(()=>place('draw'))},
      {label:tools.label(['输入签名外观','Type signature appearance']),icon:'text-cursor-input',run:()=>tools.app.act(()=>place('type'))},
      {label:tools.label(caption),icon:'image-up',run:()=>view.file(caption,anchor,['png','jpg','jpeg'],place)},
    ],{onClose:()=>{
      anchor.setAttribute('aria-expanded','false');
      release?.();
    }});
  },{disabled:!review?.placeSignatureAppearance});
  placeSignature.setAttribute('aria-haspopup','menu');
  const table=tools.action(['插入表格','Insert table'],'table',()=>pdfTableEditor(tools,pageNumber,cropBox,defaultPoint),
    {disabled:object(snapshot.pdfAccess).modify===false});
  const reviewTable=tools.action(['识别并编辑表格','Review and edit table'],'table-2',()=>{
    const service=review?.tableReview;
    if(service)tools.app.act(()=>showPdfTableReview(tools,pageNumber,service));
  },{disabled:!review?.tableReview||object(snapshot.pdfAccess).modify===false||object(snapshot.pdfAccess).copy===false});
  const runItem=(caption:Caption,icon:string,tab:string,id:string,disabled=false)=>({
    label:tools.label(caption),icon,disabled:disabled || !review?.runCommand,run:()=>review?.runCommand?.(tab,id),
  });
  const insert=tools.action(['插入对象','Insert object'],'plus',anchor=>{
    const release=review?.holdRibbonMenu?.();
    insert.setAttribute('aria-expanded','true');
    tools.app.popups.menu(anchor,[
    runItem(['文字 · 页面正文','Text · page content'],'type','edit','Place text on page',placeText.disabled),
    runItem(['图片 · 页面正文','Picture · page content'],'image','edit','Place image on page',!review?.placeImage),
    runItem(['表格 · 正文文字和线条','Table · page text and lines'],'table','edit','Insert table',table.disabled),
    runItem(['形状 · 页面正文','Shape · page content'],'shapes','edit','Insert vector shape'),
    runItem(['图章 · 批注','Stamp · annotation'],'stamp','comment','Stamp gallery',comment.stampGallery.disabled),
    {label:tools.label(['便笺和文本框 · 批注','Note and text box · annotations']),icon:'message-square',
      disabled:!review?.insertAnnotation || comment.moreAnnotations.disabled,run:()=>comment.chooseAnnotation(anchor,true)},
    runItem(['空白页 · 页面结构','Blank page · document structure'],'file-plus','page','Insert blank page',object(snapshot.pdfAccess).assemble===false),
    runItem(['签名外观 · 页面正文','Signature appearance · page content'],'signature','forms','Place signature appearance on page',placeSignature.disabled),
    runItem(['数字签名 · 签名字段','Digital signature · signature field'],'badge-check','forms','Digital signatures',!review),
    ],{onClose:()=>{insert.setAttribute('aria-expanded','false');release?.()}});
  });
  insert.setAttribute('aria-haspopup','menu');
  insert.setAttribute('aria-expanded','false');
  function split(main:HTMLButtonElement,caption:Caption,items:Parameters<typeof tools.menu>[2]){
    const group=element('div','pdf-command-split');
    const more=tools.action(caption,'chevron-down',anchor=>{
      const release=review?.holdRibbonMenu?.();
      more.setAttribute('aria-expanded','true');
      tools.app.popups.menu(anchor,typeof items==='function'?items():items,{onClose:()=>{more.setAttribute('aria-expanded','false');release?.()}});
    },{compact:true});
    more.setAttribute('aria-haspopup','menu');
    more.setAttribute('aria-expanded','false');
    group.append(main,more);
    return group;
  }
  const pictureCommand=split(tools.primary(imageFile(['添加图片', 'Add image'], 'image-plus', { ...defaultPoint, width: 160, height: 100 })),
    ['更多图片插入方式','More picture options'],[
      runItem(['在页上放置图片','Place image on page'],'image','edit','Place image on page'),
      runItem(['从剪贴板放置图片','Place image from clipboard'],'clipboard-paste','edit','Place image from clipboard',!review?.pasteImage),
    ]);
  const shapeCommand=split(tools.primary(addVector),['更多正文形状','More page shapes'],
    (itemAt(vectorFields, 0).options??[]).map(([name,caption])=>({label:tools.label(caption),icon:'shapes',run:()=>{
      const setup=vectorFields.map(spec=>omitUndefined({...spec,label:tools.label(spec.label),
        value:spec.id==='shape'?name:spec.value,options:spec.options?.map(([value,text])=>({value,label:tools.label(text)}))}));
      tools.app.form(shapeCommand,setup,values=>tools.dispatch(action('addVectorShape',shapeDetails(values))));
    }})));
  const areaHighlight=tools.action(['区域高亮','Highlight area'],'scan',()=>{
    const highlight=target.selectedArea && markup('Highlight');
    if(highlight) { tools.app.act(()=>tools.dispatch(pdfOperation(highlight)));return }
    review?.placeAnnotation?.(true,['区域高亮','Highlight area'],placement=>{
      const [x,y,r,t]=placement.box;
      const edit={operation:'addTextMarkupAnnotation',markupType:'Highlight',pageNumber:placement.page,quadPoints:[x,t,r,t,x,y,r,y]};
      tools.app.act(async()=>{
        try {await (review.addPlacedAnnotation?.(edit)??tools.dispatch(projectedPdfEdit(edit)))}
        finally{placement.anchor.remove()}
      });
    });
  },{disabled:!review?.placeAnnotation && !target.selectedArea,pressed:review?.drawingPlacement?.()==='Highlight area'});
  const highlight=split(textMarkup('Highlight',['高亮','Highlight'],'highlighter'),['更多高亮方式','More highlight options'],[
    runItem(['文字高亮','Text highlight'],'highlighter','comment','Highlight'),
    runItem(['区域高亮','Highlight area'],'scan','comment','Highlight area',areaHighlight.disabled),
  ]);

  const tabs = [
    tools.tab('home', ['开始', 'Home'],
      tools.group(['插入','Insert'],tools.primary(insert)),
      tools.group(['导航与缩放', 'Navigation and zoom'], view.pageTools),
      tools.group(['查找与显示', 'Find and display'], tools.primary(tools.action(['查找', 'Find'], 'search', () => view.search())),
        tools.action(['查找替换','Find and replace'],'replace',()=>review?.findReplace?.(),{disabled:!review?.findReplace}),
        ...officeViewTools(view, ['navigation', 'properties']))),
    tools.tab('edit', ['编辑', 'Edit'],
      tools.group(['文字', 'Text'], tools.primary(placeText), ...(review?.selectTextOnly ? [tools.menu(['编辑内容','Edit content'],'mouse-pointer',[
        {label:tools.label(['文字和图形','Text and graphics']),checked:!review.textOnly,run:()=>review.selectTextOnly?.(false)},
        {label:tools.label(['仅文字','Text only']),checked:!!review.textOnly,run:()=>review.selectTextOnly?.(true)},
      ],false,'position')] : []), addText, replace,editWithFont,textStyle,formatting,reflowText,
        painter,copyStyle,applyStyle,clearStyle,textBackground,styleSummary,
        tools.command(['删除选中文字', 'Delete selected text'], 'eraser', canReplace && !ocrRef ? replacement('') : undefined),
        tools.action(['翻译选中文字', 'Translate selected text'], 'languages', () => review?.translateSelection?.(),
          {disabled:!review?.translateSelection})),
      ...(review?.textBlockActions ? [tools.group(['所选文字块','Selected text blocks'],
        tools.action(['设置文字块字号','Set selected block font size'],'baseline',anchor=>{
          tools.app.form(anchor,[{id:'size',label:tools.label(['字号（pt）','Font size (pt)']),value:'12',type:'number',step:'any'}],
            values=>review.textBlockActions?.style(target,{size:Number(values.size)}));
        }),
        tools.action(['删除所选文字块','Delete selected text blocks'],'trash-2',anchor=>review.textBlockActions?.remove(anchor,target)))] : []),
      tools.group(['剪贴板','Clipboard'],
        tools.action(['剪切原生文字','Cut native text'],'scissors',()=>review?.cutSelection?.(),{disabled:!review?.cutSelection}),
        tools.action(['粘贴纯文本','Paste plain text'],'clipboard-paste',()=>review?.pasteText?.(),{disabled:!review?.pasteText})),
      tools.group(['图片', 'Images'], pictureCommand,
        tools.action(['在页上放置图片','Place image on page'],'image-plus',anchor=>
          view.file(['选择要放置的图片','Choose an image to place'],anchor,['png','jpeg','jpg'],async file=>review?.placeImage?.(file)),
        {disabled:!review?.placeImage}),
        tools.action(['从剪贴板放置图片','Place image from clipboard'],'clipboard-paste',
          ()=>tools.app.act(async()=>{ await review?.pasteImage?.() }),{disabled:!review?.pasteImage}),
        replaceImage(),
        tools.command(['删除选中图片', 'Delete selected image'], 'image-off', canEditImage ? action('deleteImage', imageInfo) : undefined)),
      ...(review?.openObjects ? [tools.group(['对象','Objects'],
        tools.action(['页面对象','Page objects'],'list-tree',()=>review.openObjects?.()),geometryPreferences,...((formTarget||vectorTarget)&&picks.length<=1?[shapeTransform]:[]),...(picks.length>1 ? [arrangeObjects,...(grouped?[moveGroup]:[])]:[]))] : []),
      tools.group(['媒体', 'Media'], mediaFile(['嵌入视频', 'Embed video'], 'video', 'video', ['mp4','webm']),
        mediaFile(['嵌入音频', 'Embed audio'], 'volume-2', 'audio', ['wav','mp3','flac','m4a'])),
      tools.group(['矢量形状', 'Vector shapes'], shapeCommand,tools.rows([table],[reviewTable,tools.action(['擦除区域','Erase area'],'eraser',
        ()=>review?.eraseArea?.(),{disabled:!review?.eraseArea})]),tools.rows([vectorOutline, vectorOrder], [removeGraphic,vectorEdit])),
      tools.group(['复用图形', 'Reusable graphics'], tools.primary(addForm), tools.rows([placeForm, detachForm], [formFill])),
      tools.group(['链接', 'Links'], split(tools.action(['链接编辑模式','Link editing mode'],'link-2',()=>review?.linkTool?.(),
        {disabled:!review?.linkTool,...optionalField('pressed', review?.linkToolActive)}),['更多链接操作','More link actions'],[
          runItem(['在页上创建链接','Create link on page'],'link','edit','Create link on page',!review?.placeLink),
          runItem(['编辑选中链接','Edit selected link'],'link-2','edit','Edit selected link',!selectedLink),
        ]),
      tools.action(['在页上创建链接','Create link on page'],'link',()=>review?.placeLink?.(placement=>{
        const [x,y,right,top]=placement.box;
        openPdfPlacementForm(tools.app,placement,linkFields().map(spec=>omitUndefined({ ...spec,label:tools.label(spec.label),
          options:spec.options?.map(([value,label])=>({value,label:tools.label(label)})) })), values=>tools.dispatch({
          operation:'addLinkAnnotation',pageNumber:placement.page,x,y,width:right-x,height:top-y,target:linkTarget(values),
        }));
      }),{disabled:!review?.placeLink}),
      tools.form(['链接', 'Link'], 'link', linkFields(),
        values => action('addLinkAnnotation', { ...box, ...(target.quadPoints?.length && target.selectedText ? { quadPoints: target.quadPoints } : {}),
          target: linkTarget(values) })),
      tools.form(['编辑选中链接', 'Edit selected link'], 'link-2', linkFields(selectedLink), selectedLink
        ? values => action('updateLinkAnnotation', { annotationId: selectedLink.id, target: linkTarget(values) }) : undefined)),
      tools.group(['书签', 'Bookmarks'], ...pdfBookmarkTools(tools, snapshot.outline, pageNumber)),
      tools.group(['文档信息', 'Document information'], tools.form(['文档属性', 'Document properties'], 'info', [
        field('Title', ['标题', 'Title'], stringValue(documentInfo.Title)), field('Author', ['作者', 'Author'], stringValue(documentInfo.Author)),
        field('Subject', ['主题', 'Subject'], stringValue(documentInfo.Subject)),
        field('destination', ['写入位置', 'Write to'], xmp.ref && xmp.invalidXml !== true ? 'both' : 'info', 'text',
          xmp.invalidXml === true ? [['info',['仅文档信息','Document information only']]] : [
            ['info',['仅文档信息','Document information only']],
            ['both',['同步改动到 XMP','Sync changes to XMP']],
          ]),
      ], ({destination,...input}) => {
        const changed=Object.entries(input).filter(([key,value])=>value!==stringValue(documentInfo[key]));
        if (!changed.length) throw new Error(tools.label(['请先修改文档属性。','Change a property first.']));
        return {operation:'setMetadata', values:Object.fromEntries(changed), syncXmp:destination==='both'};
      }),
      tools.form(['XMP 属性', 'XMP properties'], 'file-text', [
        field('title', ['标题', 'Title'], stringValue(xmp.title)), field('author', ['作者', 'Author'], stringValue(xmp.author)),
        field('description', ['说明', 'Description'], stringValue(xmp.description), 'textarea'),
        field('keywords', ['关键词', 'Keywords'], stringValue(xmp.keywords)),
      ], xmp.invalidXml !== true ? values => ({ operation: 'setCatalogMetadata', xmp: Object.fromEntries(
        Object.entries(values).map(([key, value]) => [key, value === '' ? null : value])) }) : undefined),
      tools.form(['文档语言', 'Document language'], 'languages', [
        field('language', ['语言标记', 'Language tag'], stringValue(snapshot.documentLanguage)),
      ], values => ({ operation: 'setCatalogMetadata', language: values.language?.trim() || null })),
      tools.action(['格式声明与输出意图', 'Format declarations and output intents'], 'list-checks',
        () => showPdfCatalogDetails(tools.app, snapshot,review?.readThumbnail,view.navigate,review?.readAlternatePresentation)),
      tools.action(['检查 PDF 配置', 'Inspect PDF profile'], 'badge-check',
        () => review?.inspectProfile?.(), { disabled:!review?.inspectProfile }),
      tools.action(['输出意图预览', 'Output intent preview'], 'printer',
        () => review?.outputProof?.(), { disabled:!review?.outputProof }),
      ...(review?.processScreenProof ? [tools.action(['过程色色版预览', 'Process plate preview'], 'printer',
        review.processScreenProof)] : []),
      partLeaves.length ? tools.form(['文档部分页范围', 'Document part page ranges'], 'layers', partLeaves.flatMap((part, index) => {
        const partNumber = String(index + 1);
        const title = stringValue(object(part.metadata).Batch ?? part.levelName) || partNumber;
        return [field(index + '.start', ['起始页 · ' + title, 'Start page · ' + title], stringValue(part.pageStart), 'number'),
          field(index + '.end', ['结束页 · ' + title, 'End page · ' + title], stringValue(part.pageEnd), 'number')];
      }), isList(documentParts.issues) && documentParts.issues.length === 0
        ? values => ({ operation: 'setDocumentPartRanges', ranges: partLeaves.map((part, index) => ({ id: pdfId(part.id),
          start: Number(values[index + '.start']), end: Number(values[index + '.end']),
        })) }) : undefined) : undefined),
      ...(structureControls.length || tagTarget ? [tools.group(['结构标签', 'Structure tags'], ...structureControls, tagContent, markArtifact)] : [])),
    tools.tab('page', ['页面', 'Pages'],
      tools.group(['插入与组织', 'Insert and organize'],
      tools.primary(tools.action(['多列组织页面','Organize page grid'],'layout-grid',()=>review?.organizePages?.(),{disabled:!review?.organizePages})),
      tools.action(['插入空白页','Insert blank page'],'file-plus',()=>{
        const edit={operation:'insertBlankPage',position:pageNumber+1,width:pageWidth,height:pageHeight};
        if (review?.previewPageImport) review.previewPageImport([{name:tools.label(['空白页','Blank page']),edit}]);
        else tools.app.act(()=>tools.dispatch(projectedPdfEdit(edit)));
      }),
      tools.action(['复制页','Duplicate page'],'copy-plus',()=>tools.app.act(()=>review?.duplicatePage
        ? review.duplicatePage(pageNumber) : tools.dispatch(action('duplicatePage',{position:pageNumber+1})))),
      movePage,
      deletePage,splitPage,stitch,tools.action(['整本逆序','Reverse all pages'],'list-end',anchor=>review?.reversePages?.(anchor),
        {disabled:total<2 || !review?.reversePages})),
      tools.group(['来源文件', 'Source files'], sourcePages(false),insertSourcePages,sourcePages(true),mergeFiles),
      tools.group(['纸张与方向', 'Paper and orientation'], tools.select(['当前页角度', 'Current page angle'], String(numeric(size.rotation)), pageRotation,
        angle => tools.app.act(() => tools.dispatch(action('setPageGeometry', { rotation: Number(angle) })))),
      tools.form(['页面尺寸', 'Page size'], 'scaling', [
        field('width', ['宽度（页面单位）', 'Width (page units)'], String(mediaBox[2] - mediaBox[0]), 'number'),
        field('height', ['高度（页面单位）', 'Height (page units)'], String(mediaBox[3] - mediaBox[1]), 'number'),
      ], values => action('setPageGeometry', { mediaBox: [mediaBox[0], mediaBox[1], mediaBox[0] + Number(values.width), mediaBox[1] + Number(values.height)] })),
      tools.action(['统一纸张尺寸','Uniform paper size'],'scaling',anchor=>{
        const selected=review?.selectedPages?.()??[];
        const fields=[
          {id:'pages',label:tools.label(['纸张页码范围','Paper page range']),value:(selected.length?selected:[pageNumber]).join(',')},
          {id:'width',label:tools.label(['纸张宽度（pt）','Paper width (pt)']),value:String(pageWidth),type:'number',step:'any'},
          {id:'height',label:tools.label(['纸张高度（pt）','Paper height (pt)']),value:String(pageHeight),type:'number',step:'any'},
        ];
        tools.app.pdfForm(anchor,fields,async values=>{
          const pages=pdfPageRange(values.pages??'',total);
          const w=Number(values.width),h=Number(values.height);
          if(!pages.length || ![w,h].every(v=>Number.isFinite(v)&&v>0&&v<=14400))
            throw new Error(tools.label(['请检查页码范围和纸张尺寸。','Check the page range and paper dimensions.']));
          const sizes=records(snapshot.pageSizes);
          const edits=pages.map(page=>{
            const original=itemAt(sizes, page-1);
            if(!isBox(original.mediaBox))throw new Error(tools.label(['页面尺寸不可用。','Page size unavailable.']));
            const [x,y]=original.mediaBox;
            const unit=numeric(original.userUnit)||1,sideways=numeric(original.rotation)%180;
            return {operation:'setPageGeometry',pageNumber:page,
              mediaBox:[x,y,x+(sideways?h:w)/unit,y+(sideways?w:h)/unit]};
          });
          await tools.dispatch({operation:'batch',edits:edits.map(pdfOperation)});
        },undefined,undefined,form=>{
          form.prepend(element('p','pdf-range-summary',tools.label([
            '按页面显示方向更改纸张，保留已有裁剪框。缩小纸张可能遮住内容。要调整正文比例，请用“缩放与平移内容”。',
            'Change paper in its displayed orientation and retain existing crop boxes. Smaller sheets can clip content. Use Scale and move content to resize artwork.'])));
        });
      }),
      tools.form(['缩放与平移内容', 'Scale and move content'], 'move', [
        field('percent', ['正文、批注和表单等比缩放（%）', 'Content, annotations and forms (%)'], '100', 'number'),
        field('dx', ['缩放后向右平移（页面单位）', 'Move right after scaling (page units)'], '0', 'number'),
        field('dy', ['缩放后向上平移（页面单位）', 'Move up after scaling (page units)'], '0', 'number'),
      ], values => action('transformPageContent', { scale:Number(values.percent)/100, dx:Number(values.dx), dy:Number(values.dy) })),
      tools.action(['在页上裁剪', 'Crop on page'], 'crop', ()=>review?.cropPage?.(), {disabled:!review?.cropPage}),
      tools.form(['裁剪页面', 'Crop page'], 'crop', cropBox.map((value, index) => field(String(index),
        itemAt([['左', 'Left'], ['下', 'Bottom'], ['右', 'Right'], ['上', 'Top']] as const, index), String(value), 'number')),
      values => action('setPageGeometry', { cropBox: [0, 1, 2, 3].map(key => Number(values[key])) }))),
      tools.group(['目录', 'Contents'], tools.action(['生成链接目录', 'Create linked contents'], 'list-tree',
        anchor=>review?.generateContents?.(anchor),{disabled:!review?.generateContents})),
      tools.group(['逻辑页标签', 'Page labels'], tools.action(['设置页标签', 'Set page label'], 'tag',anchor=>{
      const owner=new AbortController(),preview=review?.previewDecoration;
      if (!preview) return;
      const stale = tools.label(['PDF 已修改，请重新打开页标签设置并预览。','The PDF changed. Reopen the page label settings to preview again.']);
      let candidate: { edit: Fields; revision: number } | undefined;
      const plan=(values:Record<string,string>)=>action('setPageLabelRange', { style: values.style==='prefix'?null:values.style,
        prefix:values.prefix??'',start:Number(values.start) });
      tools.app.pdfForm(anchor.getBoundingClientRect(),[
        {id:'style',label:tools.label(['编号方式','Numbering style']),value:pageLabel?.style===null?'prefix':stringValue(pageLabel?.style)||'D',
          options:labelStyles.map(([value,caption])=>({value,label:tools.label(caption)}))},
        {id:'prefix',label:tools.label(['前缀','Prefix']),value:stringValue(pageLabel?.prefix)},
        {id:'start',label:tools.label(['此页的起始编号','Start number on this page']),value:String(numeric(pageLabel?.number)||pageNumber),type:'number'},
      ],async values=>{
        const current=plan(values);
        if (!candidate || preview.signal.aborted || JSON.stringify(current)!==JSON.stringify(candidate.edit)) throw new Error(stale);
        await preview.commit(candidate.edit,candidate.revision,owner.signal);
      },undefined,()=>owner.abort(),form=>{
        const summary=element('div','pdf-range-summary'),submit=form.querySelector('button');
        summary.setAttribute('role','status');
        form.prepend(element('strong','',tools.label(['只改导航标签，保留纸面文字','Change navigation only. Keep printed text.'])),summary);
        const [style,prefix,start]=form.querySelectorAll('select,input');
        if(!submit || !(style instanceof HTMLSelectElement) || !(prefix instanceof HTMLInputElement)
            || !(start instanceof HTMLInputElement))return;
        let pending:AbortController|undefined;
        const invalidate=()=>{
          candidate=undefined;
          pending?.abort();
          submit.disabled=true;
          summary.textContent=stale;
        };
        preview.signal.addEventListener('abort',invalidate,{once:true,signal:owner.signal});
        const update=()=>{
          if (preview.signal.aborted) { invalidate(); return }
          candidate=undefined;
          pending?.abort();
          pending=new AbortController();
          const signal=AbortSignal.any([preview.signal,pending.signal,owner.signal]);
          submit.disabled=true;summary.textContent=tools.label(['正在预览页标签','Previewing page labels']);
          const draft=plan({style:style.value,prefix:prefix.value,start:start.value});
          void preview.inspect(draft,pageNumber,signal).then(result=>{
            if(signal.aborted)return;
            const labels=records(result.labels);
            if(!labels.length)throw new Error(tools.label(['没有适用的页','No pages in range']));
            if (typeof result.revision!=='number') throw new Error(stale);
            summary.textContent=labels.map(({pageNumber,label})=>pageCaption(numeric(pageNumber))+' → '+stringValue(label)).join('\n');
            candidate={edit:draft,revision:result.revision};
            submit.disabled=false;
          }).catch((error:unknown)=>{if(!signal.aborted)summary.textContent=String(isObject(error)?error.message??error:error)});
        };
        form.addEventListener('input',update);form.addEventListener('change',update);update();
      });
    }),
      tools.command(['移除此处的标签范围', 'Remove label range here'], 'tag', labelRange ? action('deletePageLabelRange') : undefined)),
      tools.group(['页面文字', 'Page decorations'], tools.rows([
        decoration('header', ['添加页眉', 'Add header'], 'panel-top'),
        decoration('footer', ['添加页脚', 'Add footer'], 'panel-bottom'),
        decoration('page-number', ['插入页面编号', 'Insert page numbers'], 'hash'),
      ], [
        decoration('bates', ['插入 Bates 编号', 'Insert Bates numbering'], 'list-ordered'),
        decoration('watermark', ['添加文字水印', 'Add text watermark'], 'stamp'),
      ])),
      tools.group(['移除页面文字','Remove page decorations'],tools.rows([
        removeDecoration('header',['删除页眉','Remove header']),removeDecoration('footer',['删除页脚','Remove footer']),
      ],[
        removeDecoration('page-number',['删除页面编号','Remove page numbers']),removeDecoration('bates',['删除 Bates 编号','Remove Bates numbering']),
      ])),
      tools.group(['背景与水印', 'Background and watermark'], tools.rows([
        decorateForm(['背景颜色', 'Background color'], 'paint-bucket', [...pageBoundsFields, field('color', ['颜色', 'Color'], '#ffffff', 'color')],
          values => ({ operation: 'setPageBackground', ...pageBounds(values), color: rgb(values.color ?? '#ffffff') })),
        surfaceImage(false), surfaceImage(true),
      ], [decorateForm(['移除背景', 'Remove background'], 'eraser', pageBoundsFields,
        values => ({ operation: 'setPageBackground', ...pageBounds(values), color: null })),updateWatermark,removeWatermark])),
      tools.group(['批量水印','Watermark copies'],tools.rows([
        tools.action(['批量添加水印','Batch add watermark'],'files',()=>review?.batchOutput?.('watermark-add'),{disabled:!review?.batchOutput}),
      ],[
        tools.action(['批量删除水印','Batch remove watermark'],'eraser',()=>review?.batchOutput?.('watermark-remove'),{disabled:!review?.batchOutput}),
      ]))),
    tools.tab('comment', ['批注', 'Comment'],
      tools.group(['文字符号', 'Text markup'], highlight, ...([
        ['Underline', ['下划线', 'Underline'], 'underline'],
        ['StrikeOut', ['删除线', 'Strikeout'], 'strikethrough'], ['Squiggly', ['波浪线', 'Squiggly'], 'waves'],
      ] as const).map(([markupType, caption, glyph]) => textMarkup(markupType,caption,glyph))),
      tools.group(['说明', 'Notes'], comment.placeAnnotation, tools.rows([comment.addNote,comment.addTextBox,comment.shapeStyle], [comment.continuous,
        tools.command(['矩形标注', 'Rectangle annotation'], 'square', action('addShapeAnnotation', { shapeType: 'Square', geometry: shapeGeometry })),
        tools.command(['椭圆标注', 'Ellipse annotation'], 'circle', action('addShapeAnnotation', { shapeType: 'Circle', geometry: shapeGeometry }))])),
      tools.group(['绘制和测量', 'Draw and measure'], tools.rows([comment.ink,comment.inkEraser,comment.eraseInk,comment.line,comment.arrow],
        [comment.polygon, comment.cloud, comment.distance, comment.area])),
      tools.group(['插入批注', 'Insert annotations'], tools.rows([comment.stampGallery, comment.stamp, comment.caret,comment.replaceSuggestion], [comment.callout,comment.attachment,
        areaHighlight])),
      tools.group(['审阅', 'Review'], tools.rows([comment.list, comment.next, comment.reply,comment.boxSelection,
        tools.action(review?.hideReview ? ['显示批注','Show annotations'] : ['隐藏批注','Hide annotations'],
          review?.hideReview ? 'eye-off' : 'eye',()=>tools.app.act(()=>review?.toggleReview?.()),
          {pressed:!!review?.hideReview,disabled:!review?.toggleReview})], [comment.resolve, comment.reopen, comment.importData, comment.exportData]),
        review?.openMedia && records(snapshot.annotationIndex).some(annotation => annotation.specialized)
          ? tools.action(['媒体与印刷批注', 'Media and print annotations'], 'list-checks',
            review.openMedia) : undefined),
      tools.group(['管理', 'Manage'], tools.rows([comment.appearance, comment.move, comment.deletion], [tools.form(['删除批注', 'Delete annotation'], 'trash-2', [
        field('id', ['批注', 'Annotation'], stringValue(target.annotation?.id ?? annotations[0]?.id), 'text', annotations.map(annotation => {
          const name = stringValue(annotation.contents ?? annotation.text ?? annotation.subtype); return [stringValue(annotation.id), [name, name]];
        })),
      ], annotations.length ? values => action('deleteAnnotation', { annotationId: values.id }) : undefined), flattenAnnotations, ...(flatAnnotationCopy?[flatAnnotationCopy]:[]), ...officeViewTools(view, ['properties'])])),
      tools.group(['测量设置','Measurement options'],comment.perimeter,comment.measurementSettings)),
    tools.tab('tools', ['工具', 'Tools'],
      tools.group(['打印','Print'],tools.action(['批量打印','Batch print'],'printer',()=>review?.printQueue?.(),
        {disabled:!review?.printQueue||object(snapshot.pdfAccess).print===false}),
        tools.action(['页面拼版','Page imposition'],'grid-2x2',()=>review?.printQueue?.(true),
          {disabled:!review?.printQueue||object(snapshot.pdfAccess).print===false})),
      tools.group(['扫描件', 'Scanned pages'], tools.action(['扫描识别', 'Recognize scan'], 'scan-text',
        () => review?.openOcr(), { disabled: !review }),
      tools.action(['批量识别文字','Batch text recognition'],'files',()=>review?.batchOutput?.('ocr'),{disabled:!review?.batchOutput}),
      tools.action(['页面截图','Capture page region'],'scan',()=>review?.capturePage?.(),{disabled:!review?.capturePage}),
      tools.action(['区域取字','Extract region text'],'text-select',anchor=>review?.regionText?.(anchor),{disabled:!review?.regionText}),
      tools.action(['扫描校正', 'Correct scan'], 'scan', () => review?.openScan(), { disabled: !review }),
      tools.action(['导出所选页面文字', 'Export text from selected pages'], 'download',
        () => tools.app.act(() => review?.exportPageText()), { disabled: !review })),
      tools.group(['视图', 'Display'], tools.action(['查找', 'Find'], 'search', () => view.search()), ...officeViewTools(view,
        records(object(snapshot.optionalContent).groups).length ? ['navigation', 'layers', 'properties'] : ['navigation', 'properties']), initialView),
      tools.group(['放映', 'Presentation'], pageDuration, pageTransition, saveOpenView),
      tools.group(['比对', 'Comparison'], tools.action(['比对 PDF', 'Compare PDFs'], 'files', () => review?.compare(), { disabled: !review })),
      tools.group(['资源', 'Resources'], tools.action(['添加附件', 'Add attachment'], 'paperclip', anchor => view.file(['添加附件', 'Add attachment'], anchor, [],
        data => tools.dispatch({ operation: 'addAttachment', filename: data.name, contentType: data.mime, dataBase64: data.base64 }))),
      ...(attachments.length ? [attachmentRelation, replaceAttachment] : []),
      ...(collectionFiles.length ? [collectionValues] : []),
      ...(thumbnailFiles.length ? [thumbnail] : []),
      ...(collectionFolderValues.length ? [folderValues] : []),
      ...(collectionFolderThumbnails.length ? [folderThumbnail] : []))),
    tools.tab('forms', ['填写并签名', 'Fill and sign'],
      tools.group(['现有表单', 'Existing form'], tools.action(['填写字段', 'Fill a field'], 'list-checks',
        () => { if (review) review.openForm(); else if (!view.show('properties')) view.toggle('properties') },
        { disabled: !forms.length && !hasSignatureField, pressed:review?.filling===true }),
      tools.action(['重置表单', 'Reset form'], 'rotate-ccw',()=>tools.app.act(async()=>{
        await review?.beforeFormData?.();
        await tools.dispatch({operation:'resetForm'});
      }),{disabled:!forms.length}), ...officeViewTools(view, ['properties'])),
      tools.group(['定位填写','Fill by position'],
        tools.action(['按位置填写','Fill by position'],'text-cursor-input',()=>review?.placeFill?.(false),{disabled:!review?.placeFill}),
        tools.action(['填写日期','Fill date'],'calendar-days',()=>review?.placeFill?.(true),{disabled:!review?.placeFill})),
      tools.group(['导航顺序', 'Tab navigation'], sortFields, manualFields),
      tools.group(['字段设计', 'Field design'],
        tools.action(['设计字段', 'Design fields'], 'mouse-pointer-2', () => review?.designForm(), { disabled: !review,pressed:review?.filling===false }),
        tools.action(['字段属性','Field properties'],'sliders-horizontal',()=>review?.fieldProperties?.(),
          {disabled:!review?.fieldProperties || !target.field || review.filling===true}),
        tools.primary(fieldTools.addField), tools.rows([fieldTools.placeField],
        [fieldTools.rename, fieldTools.description,fieldTools.remove], [fieldTools.defaultValue, fieldTools.resize])),
      ...(fieldGroupTools ? [tools.group(['所选字段','Selected fields'],...fieldGroupTools)] : []),
      tools.group(['表单数据', 'Form data'], tools.rows([
        tools.action(importFormCaption,'upload',anchor=>tools.app.act(async()=>{
          await review?.beforeFormData?.();
          chooseFormData(anchor);
        }),{disabled:!forms.length}),
        tools.action(['导出表单数据', 'Export form data'], 'download', () => tools.app.act(() => output('form-data')), { disabled: !allFields.length }),
      ], [fieldTools.configure, flattenFields, ...(flatFormCopy ? [flatFormCopy] : [])])),
      tools.group(['签名', 'Signatures'], imageFile(['放置签名图片', 'Place a signature image'], 'signature', { ...defaultPoint, width: 110, height: 40 }),
        signatureAppearance,placeSignature,
        tools.action(['数字签名', 'Digital signatures'], 'badge-check', () => tools.app.act(() => review?.signatures()), { disabled: !review }))),
    tools.tab('protect', ['保护', 'Protect'], tools.group(['标记敏感内容', 'Mark sensitive content'], redaction.text, redaction.area, redaction.pages),
      tools.group(['遮盖标记', 'Redaction marks'], redaction.style, redaction.preview, redaction.move, redaction.withdraw),
      tools.group(['副本', 'Copy'], redaction.apply, tools.action(['生成清理副本', 'Create a clean copy'], 'file-output',
        () => tools.app.act(() => review?.cleanCopy()), { disabled: !review }),
        tools.action(['文档定稿','Finalize document'],'file-check',()=>tools.app.act(()=>review?.finalize()),{disabled:!review})),
      tools.group(['文档权限', 'Document permissions'], tools.action(['PDF 保护设置', 'PDF protection settings'], 'lock',
        () => tools.app.act(() => review?.protection()), { disabled: !review }),
        tools.action(['保护任务说明','Protection guide'],'info',anchor=>{
          const guide=element('div','pdf-delete-pages-summary pdf-protection-guide');
          for(const entry of [
            ['权限 · 设置打开凭据、修改与打印许可，另存受保护副本。','Permissions · Save a separate copy with access, editing and printing permissions.'],
            ['定稿 · 将选中字段和批注外观固化到独立副本，其他内容仍按原权限编辑。','Finalization · Flatten selected appearances in a copy. Other content keeps its editing permissions.'],
            ['脱敏 · 标记和预览仍保留原文。导出脱敏副本后重新打开核验。','Redaction · Marks and previews retain the source. Reopen the exported copy and verify removal.'],
            ['清理 · 在单独副本中移除所选元数据和附件等信息。','Cleanup · Remove selected metadata and attachments in a separate copy.'],
          ] as const)guide.append(element('p','',tools.label(entry)));
          tools.app.popups.menu(anchor,[{label:tools.app.tr('cancel'),run:()=>anchor.focus()}],{toolbar:guide});
        }))),
    tools.tab('convert', ['转换', 'Convert'], tools.group(['创建 PDF', 'Create PDF'],batchToPdf,
      tools.action(['图像转 PDF', 'Images to PDF'], 'file-image', () => review?.composeScan(), { disabled: !review }),
      tools.action(['转为扫描版 PDF','Convert to scanned PDF'],'scan',()=>review?.scanCopy?.(),{disabled:!review?.scanCopy})),
    tools.group(['输出', 'Export'],
      tools.action(['预览转 PowerPoint', 'Preview PowerPoint conversion'], 'presentation', anchor => review?.previewOffice?.('pptx',anchor),
        {disabled:!review?.previewOffice || !hasDocumentEditor('pptx')}),
      tools.action(['预览文字转 Word', 'Preview text conversion to Word'], 'file-text', anchor => review?.previewOffice?.('docx',anchor),
        {disabled:!review?.previewOffice || !hasDocumentEditor('docx')}),
      tools.action(['预览表格转 Excel', 'Preview table conversion to Excel'], 'table-2', anchor => review?.previewOffice?.('xlsx',anchor),
        {disabled:!review?.previewOffice || !hasDocumentEditor('xlsx')}),
      tools.action(['批量转换','Batch conversion'],'files',()=>review?.batchOutput?.('office'),{disabled:!review?.batchOutput || !officeFormats.length}),
      tools.action(['当前页转图片', 'Export current page as image'], 'file-image', () => tools.app.act(() => output('page-image'))),
      tools.action(['提取文字','Extract text'],'text-select',()=>tools.app.act(()=>review?.extractText?.()),{disabled:!review?.extractText}),
      tools.action(['导出全文纯文本', 'Export full text'], 'file-text', () => tools.app.act(() => output('text'))),
      tools.action(['导出结构化文字', 'Export structured text'], 'file-code', () => tools.app.act(() => output('structured'))),
      tools.action(['保存 PDF/A 副本', 'Save PDF/A copy'], 'archive', () => tools.app.act(() => review?.conformanceCopy?.()),
        {disabled:!review?.conformanceCopy}),
      tools.action(['快速 Web 查看', 'Fast Web View'], 'globe', () => tools.app.act(() => review?.fastWebCopy()), {disabled:!review}),
      tools.action(['压缩 PDF','Compress PDF'],'shrink',()=>review?.batchOutput?.('compress'),{disabled:!review?.batchOutput}),
      tools.action(['清理未使用的资源', 'Clean unused resources'], 'eraser', () => tools.app.act(() => review?.resourceCleanup()), {disabled:!review}))),
  ];
  if (canReplaceNestedImage && !canEditImage) tabs.push({ ...tools.tab('picture', ['图片格式', 'Picture format'],
    tools.group(['嵌套图片','Nested image'],replaceImage())),contextual:true });
  if (canEditImage) tabs.push({ ...tools.tab('picture', ['图片格式', 'Picture format'], tools.group(['图片', 'Image'],
    replaceImage(),
    tools.action(['提取选中原图','Extract selected original image'],'image-down',()=>{
      if(target.image)review?.extractPicture?.(target.page,target.image);
    },{disabled:!review?.extractPicture||!target.image?.resourceId}),
    tools.action(['导出当前整页图像','Export current page as image'],'file-image',()=>tools.app.act(()=>output('page-image')),
      {disabled:object(snapshot.pdfAccess).copy===false}),
    tools.command(['删除选中图片', 'Delete selected image'], 'image-off', action('deleteImage', imageInfo)),
    tools.form(['图片不透明度', 'Image opacity'], 'droplet', [
      field('opacity', ['不透明度（%）', 'Opacity (%)'], String(imageOpacity * 100), 'number'),
    ], values => action('setImageOpacity', { ...imageInfo, opacity: Number(values.opacity) / 100 }))),
    tools.group(['尺寸与裁切', 'Size and cropping'], tools.form(['图片位置与尺寸', 'Image position and size'], 'move', [
      field('x', ['X', 'X'], String(numeric(imagePlacement.x)), 'number'), field('y', ['Y', 'Y'], String(numeric(imagePlacement.y)), 'number'),
      field('width', ['宽度', 'Width'], String(numeric(imagePlacement.width)), 'number'), field('height', ['高度', 'Height'], String(numeric(imagePlacement.height)), 'number'),
    ], values => placedImage(Object.fromEntries(Object.entries(values).map(([key, value]) => [key, Number(value)])))),
    tools.form(['图片对齐', 'Align image'], 'align-center', [field('alignment', ['相对页面对齐方式', 'Alignment on the page'], 'left', 'text', imageAlignment)],
      values => alignedImage(values.alignment)),
    tools.action(['在页上裁剪图片','Crop image on page'],'crop',()=>{
      if (target.image) review?.cropImage?.(target.page,target.image);
    },{disabled:!review?.cropImage}),
    tools.form(['裁切图片', 'Crop image'], 'crop', ([['left', ['左侧 (%)', 'Left (%)']], ['top', ['上方 (%)', 'Top (%)']],
      ['right', ['右侧 (%)', 'Right (%)']], ['bottom', ['下方 (%)', 'Bottom (%)']]] as const)
      .map(([key, label]) => field(key, label, String(numeric(imageCrop[key]) * 100), 'number')),
    values => action('setImageCrop', { ...imageInfo, ...Object.fromEntries(Object.entries(values).map(([key, value]) => [key, Number(value) / 100])) }))),
    tools.group(['旋转与翻转', 'Rotate and flip'], tools.command(['逆时针旋转图片', 'Rotate image left'], 'rotate-ccw',
      placedImage({ rotation: numeric(imagePlacement.rotation) + 90 })), tools.command(['顺时针旋转图片', 'Rotate image right'], 'rotate-cw',
      placedImage({ rotation: numeric(imagePlacement.rotation) - 90 })), tools.command(['水平翻转图片', 'Flip image horizontally'], 'flip-horizontal',
      placedImage({ flipX: imagePlacement.flipX !== true })))), contextual: true });
  return markPdfHelp(tools.app,tabs);
}

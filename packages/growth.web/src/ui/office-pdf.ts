import { element } from './dom.js';
import { numeric, object, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeOption, OfficeTab } from './office-ribbon.js';
import { officeViewTools } from './office-workbench.js';
import type { OfficeView, PdfSelection } from './office-workbench.js';
import { pdfTransitionChoices } from './pdf-presentation.js';
import { pdfStructureControls } from './office-pdf-structure.js';
import { showPdfCatalogDetails } from './office-pdf-catalog.js';
import { pdfFieldTools } from './office-pdf-field-tools.js';
import { pdfFlattenControl } from './pdf-flatten-controls.js';
import { pdfRedactionTools } from './office-pdf-redaction.js';
import { pdfAnnotationTools } from './office-pdf-annotations.js';
import { pdfDecorationCommands } from './pdf-page-decoration.js';
import { pdfBookmarkTools } from './pdf-bookmark-tools.js';
import { pdfPageRange } from './pdf-ocr-panel.js';
import { showPdfEmbeddedFont } from './pdf-embedded-font.js';
import type { PdfDecoration } from './pdf-page-decoration.js';
import type { PdfReviewTools } from './office-pdf-annotations.js';

const pageRotation: readonly OfficeOption[] = [0, 90, 180, 270].map(angle => [String(angle), [angle + '°', angle + '°']]);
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
const rgb = (color: string) => (color.match(/[a-f\d]{2}/ig) ?? ['00', '00', '00']).map(value => Number.parseInt(value, 16) / 255);
const imageAlignment: readonly OfficeOption[] = [
  ['left', ['左对齐', 'Align left']], ['center', ['水平居中', 'Center horizontally']], ['right', ['右对齐', 'Align right']],
  ['top', ['顶端对齐', 'Align top']], ['middle', ['垂直居中', 'Center vertically']], ['bottom', ['底端对齐', 'Align bottom']],
];

function placeAlignedImage(image: Fields, placement: Fields, crop: Fields, page: number[], rotation: number, alignment: string): Fields | undefined {
  const matrix: unknown = image.transform;
  if (!Array.isArray(matrix) || matrix.length !== 6 || !matrix.every(Number.isFinite)) return;
  const [a, b, c, d, e, f] = matrix as [number, number, number, number, number, number];
  const determinant = a * d - b * c;
  if (!determinant) return;
  const vertical = ['top', 'middle', 'bottom'].includes(alignment);
  const angle = (rotation + (vertical ? 90 : 0)) % 360;
  const nx = angle === 0 ? 1 : angle === 180 ? -1 : 0;
  const ny = angle === 90 ? 1 : angle === 270 ? -1 : 0;
  const paper = [nx * page[0]! + ny * page[1]!, nx * page[2]! + ny * page[3]!];
  const values = [numeric(crop.left), 1 - numeric(crop.right)].flatMap(x =>
    [numeric(crop.bottom), 1 - numeric(crop.top)].map(y => nx * (a * x + c * y + e) + ny * (b * x + d * y + f)));
  const offset = alignment === 'left' || alignment === 'bottom' ? Math.min(...paper) - Math.min(...values)
    : alignment === 'right' || alignment === 'top' ? Math.max(...paper) - Math.max(...values)
      : (paper[0]! + paper[1]! - Math.min(...values) - Math.max(...values)) / 2;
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
  return (Array.isArray(value.options) ? value.options : []).map(choice => {
    const selected = typeof choice === 'string' ? choice : stringValue(object(choice).exportValue ?? object(choice).value ?? object(choice).display);
    const label = typeof choice === 'string' ? choice : stringValue(object(choice).displayValue ?? object(choice).label) || selected;
    return [selected, [label, label]];
  });
};
export const editablePdfField = (field: Fields) => ['Tx', 'Btn', 'Ch'].includes(stringValue(field.type))
  && field.terminal !== false && typeof field.ref === 'string'
  && !(numeric(field.flags) & 1) && !(field.type === 'Btn' && (numeric(field.flags) & (1 << 16)));

export function pdfRibbon(view: OfficeView, snapshot: Fields, target: PdfSelection, output: (kind: 'text' | 'page-image' | 'form-data') => Promise<void>,
  pageAnnotations?: Fields[], openView?: () => { pageNumber: number; zoom: number }, review?: PdfReviewTools): OfficeTab[] {
  const tools = view.tools;
  const total = numeric(snapshot.pageCount) || records(snapshot.pageSizes).length;
  const movePosition = { id: 'position', label: ['移到页码', 'Move to page'] as Caption, value: String(target.page), type: 'number' };
  const movePage = tools.form(['移动页', 'Move page'], 'move', [movePosition], total > 1 ? values => ({
    kind: 'pdf.movePage', pageNumber: target.page, position: Number(values.position),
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
    }], values => tools.dispatch({ kind: 'pdf.updateAttachment', attachmentId: attachment.id,
      association: values.relationship === 'detach' ? null : values.relationship }));
  });
  const replaceAttachment = attachedFiles(['替换附件内容', 'Replace attachment contents'], 'file-up', (attachment, anchor) => {
    view.file(['替换附件内容', 'Replace attachment contents'], anchor, [], data => tools.dispatch({
      kind: 'pdf.updateAttachment', attachmentId: attachment.id, contentType: data.mime, dataBase64: data.base64,
    }));
  });
  const collectionFiles = attachments.filter(attachment=>records(attachment.collectionFields).some(field=>field.editable===true));
  const thumbnailFiles = attachments.filter(attachment=>attachment.canEditThumbnail===true);
  const folders=records(object(object(snapshot.catalogResources).collection).folders);
  const collectionFolderValues=folders.filter(folder=>folder.canEditThumbnail===true
    && records(folder.collectionFields).some(field=>field.editable===true));
  const collectionFolderThumbnails=folders.filter(folder=>folder.canEditThumbnail===true);
  const fieldsEditor = (entry: Fields, anchor: HTMLElement, target: Record<string,unknown>, kind: string) => {
    const values = records(entry.collectionFields).filter(field=>field.editable===true);
    const specs = values.map(value => {
      const raw = String(value.value ?? '');
      const date = /^D:(\d{4})(\d{2})(\d{2})/u.exec(raw);
      return { id:stringValue(value.key), label:stringValue(value.name || value.key),
        value:value.type==='D' ? date?.slice(1,4).join('-') ?? '' : raw,
        type:value.type==='N' ? 'number' : 'text', step:value.type==='N' ? 'any' : undefined };
    });
    tools.app.form(anchor.getBoundingClientRect(), specs, async changes => {
      const changed = specs.flatMap((spec,index) => {
        const value=changes[spec.id];
        if (value===undefined || value===spec.value) return [];
        return [{ key:spec.id, value:value==='' ? null : values[index]?.type==='N' ? Number(value) : value }];
      });
      if (changed.length) await tools.dispatch({kind,...target,values:changed});
    });
  };
  const collectionValues=attachedFiles(['集合字段','Collection fields'],'list-checks',(attachment,anchor)=>
    fieldsEditor(attachment,anchor,{attachmentId:attachment.id},'pdf.setAttachmentCollectionValues'),collectionFiles);
  const folderValues=attachedFiles(['文件夹字段','Folder fields'],'list-checks',(folder,anchor)=>
    fieldsEditor(folder,anchor,{folderId:folder.id},'pdf.setCollectionFolderValues'),collectionFolderValues);
  const thumbnailEditor=(entry: Fields,anchor: HTMLElement,target: Record<string,unknown>,kind: string)=>{
    const choose: Caption = ['选择 PNG 缩略图','Choose PNG thumbnail'];
    tools.app.popups.menu(anchor.getBoundingClientRect(), [
      { label:tools.label(choose),run:()=>view.file(choose,anchor,['png'],data=>tools.dispatch({
        kind,...target,dataBase64:data.base64,
      })) },
      ...(entry.thumbnailResourceId ? [tools.item(['移除缩略图','Remove thumbnail'],{
        kind,...target,dataBase64:null,
      },'trash-2')] : []),
    ]);
  };
  const thumbnail=attachedFiles(['附件缩略图','Attachment thumbnail'],'image',(attachment,anchor)=>
    thumbnailEditor(attachment,anchor,{attachmentId:attachment.id},'pdf.setAttachmentThumbnail'),thumbnailFiles);
  const folderThumbnail=attachedFiles(['文件夹缩略图','Folder thumbnail'],'image',(folder,anchor)=>
    thumbnailEditor(folder,anchor,{folderId:folder.id},'pdf.setCollectionFolderThumbnail'),collectionFolderThumbnails);
  const structureControls = pdfStructureControls(tools, snapshot.logicalStructure);
  const documentParts = object(snapshot.documentParts);
  const partLeaves = records(documentParts.nodes).filter(node => typeof node.pageStart === 'number' && typeof node.pageEnd === 'number');
  const pageNumber = target.page;
  const size = records(snapshot.pageSizes)[pageNumber - 1] ?? {};
  const pageWidth = numeric(size.width) || 612;
  const pageHeight = numeric(size.height) || 792;
  const mediaBox = Array.isArray(size.mediaBox) ? size.mediaBox as number[] : [0, 0, pageWidth, pageHeight];
  const cropBox = Array.isArray(size.cropBox) ? size.cropBox as number[] : mediaBox;
  const defaultPoint = target.point ?? { x: cropBox[0]! + 28, y: cropBox[3]! - 44 };
  const box = target.box ?? { ...defaultPoint, width: 128, height: 30 };
  const field = (id: string, label: Caption, value = '', type = 'text', options?: readonly OfficeOption[]) => ({ id, label, value, type, options });
  const action = (kind: string, details: Fields = {}) => ({ kind: 'pdf.' + kind, pageNumber, ...details });
  const vectorWidth = Math.min(80, cropBox[2]! - cropBox[0]!);
  const vectorHeight = Math.min(48, cropBox[3]! - cropBox[1]!);
  const vectorRegion = target.selectedArea && target.box ? target.box : {
    x: Math.max(cropBox[0]!, Math.min(defaultPoint.x, cropBox[2]! - vectorWidth)),
    y: Math.max(cropBox[1]!, Math.min(defaultPoint.y - vectorHeight, cropBox[3]! - vectorHeight)),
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
    ...(values.shape !== 'line' && values.paint !== 'stroke' ? { fillColor: rgb(values.fill!) } : {}),
    ...(values.shape === 'line' || values.paint !== 'fill' ? { strokeColor: rgb(values.stroke!), strokeWidth: Number(values.strokeWidth) } : {}),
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
    formTarget?.editableFill ? values => action('setFormInstanceFill', { target:formTarget, fillColor:rgb(values.fill!) }) : undefined);
  const vectorTarget = target.path;
  const removeGraphic = tools.command(['删除选中图形', 'Delete selected graphic'], 'trash-2',
    formTarget ? action('deleteFormInstance', {target:formTarget})
      : vectorTarget ? action('deleteVectorPath', {target:vectorTarget}) : undefined);
  const vectorOutline = tools.form(['设置对象边框', 'Set object outline'], 'square', [
    field('stroke', ['边框色', 'Outline color'], '#234476', 'color'),
    field('strokeWidth', ['边框宽度（pt）', 'Outline width (pt)'], '2', 'number'),
  ], vectorTarget ? values => action('setVectorOutline', {
    target: vectorTarget, strokeColor: rgb(values.stroke!), strokeWidth: Number(values.strokeWidth),
  }) : undefined);
  const vectorOrder = tools.menu(['对象层次', 'Object stacking'], 'layers', vectorTarget?.vectorLayer === true ? [
    tools.item(['置于顶层', 'Bring to front'], action('orderVectorShape', { target:vectorTarget, order:'front' })),
    tools.item(['置于底层', 'Send to back'], action('orderVectorShape', { target:vectorTarget, order:'back' })),
  ] : []);
  const pageBoundsFields = [field('first', ['起始页', 'First page'], String(pageNumber), 'number'),
    field('last', ['结束页', 'Last page'], String(pageNumber), 'number')];
  const pageBounds = (values: Record<string, string>) => ({ pageNumber: Number(values.first), lastPage: Number(values.last) });
  const decoration = (kind: PdfDecoration, caption: Caption, glyph: string) => {
    const numbered = kind === 'page-number' || kind === 'bates';
    return tools.form(caption, glyph, [
      ...pageBoundsFields,
      field('text', numbered ? ['前缀', 'Prefix'] : ['文字', 'Text']),
      ...(numbered ? [field('number', ['从此编号开始', 'Start at number'], '1', 'number')] : []),
      ...(kind === 'bates' ? [field('digits', ['最少位数', 'Minimum digits'], '6', 'number')] : []),
      field('size', ['字号（pt）', 'Font size (pt)'], kind === 'watermark' ? '30' : '11', 'number'),
      field('color', ['颜色', 'Color'], kind === 'watermark' ? '#8b8b8b' : '#222222', 'color'),
    ], values => pdfDecorationCommands(snapshot, kind, { first: Number(values.first), last: Number(values.last),
      text: values.text ?? '', number: Number(values.number), digits: Number(values.digits), fontSize: Number(values.size),
      color: rgb(values.color ?? '#222222') }));
  };
  const surfaceImage = (watermark: boolean) => {
    const caption: Caption = watermark ? ['图片水印', 'Image watermark'] : ['背景图片', 'Background image'];
    return tools.action(caption, watermark ? 'stamp' : 'image', anchor => {
      const rows = pageBoundsFields.map(({ id, label, value }) => ({ id, label: tools.label(label), value, type: 'number' as const }));
      tools.app.form(anchor, [...rows, ...(watermark ? [{ id: 'opacity', label: tools.label(['不透明度（%）', 'Opacity (%)']),
        value: '35', type: 'number' as const }] : [])], values => {
        const range = pageBounds(values);
        if (!Number.isSafeInteger(range.pageNumber) || !Number.isSafeInteger(range.lastPage) || range.pageNumber < 1
          || range.lastPage < range.pageNumber || range.lastPage > total) throw new RangeError(tools.label(['页码范围无效', 'The page range is invalid']));
        const opacity = Number(values.opacity) / 100;
        if (watermark && (!Number.isFinite(opacity) || opacity <= 0 || opacity > 1)) throw new RangeError(tools.label(['不透明度应大于 0，且最多为 100%', 'Opacity must be greater than 0 and at most 100%']));
        view.file(caption, anchor, ['png', 'jpeg', 'jpg'], data => tools.dispatch({
          kind: watermark ? 'pdf.addImageWatermark' : 'pdf.setPageBackground', ...range,
          mimeType: data.mime, dataBase64: data.base64, ...(watermark ? { opacity } : {}),
        }));
      });
    });
  };
  const selection = object(target.text?.editTarget);
  const editableText = stringValue(target.text?.text);
  const textRange = target.textRange;
  const canReplace = Object.keys(selection).length > 0 && typeof target.text?.text === 'string' && Boolean(textRange || !target.selectedText);
  const replacement = (value: string) => action('replaceText', { target: selection, text: textRange
    ? editableText.slice(0, textRange.start) + value + editableText.slice(textRange.end) : value });
  const ocrBlock = object(target.text?.ocrBlock);
  const ocrRef = stringValue(ocrBlock.ref);
  const image = object(target.image?.editTarget ?? target.image?.target);
  const imageName = stringValue(target.image?.name);
  const canEditImage = Object.keys(image).length > 0 && Boolean(imageName);
  const imageInfo = { target: image, imageName };
  const imagePlacement = object(target.image?.editablePlacement);
  const imageCrop = object(target.image?.editableCrop);
  const imageOpacity = typeof target.image?.opacity === 'number' ? target.image.opacity : 1;
  const placedImage = (overrides: Fields) => action('setImagePlacement', { ...imageInfo, ...imagePlacement, ...overrides });
  const alignedImage = (value: string) => {
    const placement = placeAlignedImage(target.image!, imagePlacement, imageCrop, cropBox, numeric(size.rotation), value);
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
    ? { kind: 'uri', uri: values.url?.trim() } : { kind: 'page', pageNumber: Number(values.page) };
  const annotations = (pageAnnotations ?? records(records(snapshot.pages).find(page => page.pageNumber === pageNumber)?.annotations))
    .filter(annotation => annotation.subtype !== 'Widget');
  const allFields = records(snapshot.formFields);
  const forms = allFields.filter(editablePdfField);
  const fieldTools = pdfFieldTools(view, allFields, pageNumber, defaultPoint, pdfFieldOptions);
  const flattenFields = pdfFlattenControl(view, allFields.filter(field => field.terminal && typeof field.ref === 'string'), 'fields', pageNumber);
  const flattenAnnotations = pdfFlattenControl(view, annotations.filter(annotation => annotation.subtype !== 'Popup'), 'annotations', pageNumber);
  const comment = pdfAnnotationTools(view, target, defaultPoint, review);
  const redaction = pdfRedactionTools(view, target, review);
  const markup = (markupType: string) => target.quadPoints?.length ? action('addTextMarkupAnnotation', { markupType, quadPoints: target.quadPoints }) : undefined;
  if (snapshot.pdfCertifiedAnnotationsOnly === true) {
    const supported = ['Text','FreeText','Line','Square','Circle','Polygon','PolyLine','Highlight','Underline',
      'Squiggly','StrikeOut','Stamp','Caret','Ink','Popup'];
    const annotation = object(target.annotation);
    const available = supported.includes(stringValue(annotation.subtype)) && !annotation.destination && !annotation.action;
    return [tools.tab('comment', ['批注', 'Comment'],
      tools.group(['批注与绘制', 'Notes and drawing'], tools.rows([comment.addNote, comment.addTextBox],
        [comment.ink, comment.arrow, comment.stamp, comment.caret])),
      tools.group(['文字标注', 'Text markup'],
        tools.command(['高亮', 'Highlight'], 'highlighter', markup('Highlight')),
        tools.command(['下划线', 'Underline'], 'underline', markup('Underline')),
        tools.command(['删除线', 'Strikeout'], 'strikethrough', markup('StrikeOut'))),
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
    field('color', ['颜色', 'Color'], '#222222', 'color')], values => action('appendText', { ...defaultPoint, text: values.text, fontSize: Number(values.size), color: rgb(values.color!) }));
  const replace = tools.form(['编辑选中文字', 'Edit selected text'], 'square-pen',
    [field('text', ['文字', 'Text'], ocrRef ? stringValue(ocrBlock.text) : textRange
      ? editableText.slice(textRange.start, textRange.end) : editableText)],
    ocrRef && review ? values => review.editOcr(pageNumber, ocrRef, values.text ?? '')
      : canReplace ? values => replacement(values.text ?? '') : undefined);
  const editWithFont = tools.action(['用替换字体编辑', 'Edit with a replacement font'], 'case-sensitive', anchor => {
    const start = textRange?.start ?? 0, end = textRange?.end ?? editableText.length;
    view.file(['选择可嵌入的 TrueType 字体', 'Choose an embeddable TrueType font'], anchor, ['ttf'], async file => {
      showPdfEmbeddedFont(tools, file, editableText.slice(start, end), { pageNumber, target: selection, start, end });
    });
  }, { disabled: !canReplace || Boolean(ocrRef) || !editableText });
  const reflowText = tools.action(['原生文字块排版','Native text block layout'],'wrap-text',()=>{
    const fontSize=numeric(target.text?.fontSize) || 12;
    review?.reflowTextBlock?.({pageNumber,target:selection,start:0,end:editableText.length},
      {text:editableText,width:Math.max(1,numeric(target.text?.width)||100),height:fontSize*2.5,fontSize});
  },{disabled:!canReplace || Boolean(ocrRef) || !editableText || !review?.reflowTextBlock});
  const textSelection={pageNumber,target:selection,start:textRange?.start ?? 0,end:textRange?.end ?? editableText.length};
  const canStyle=canReplace && !ocrRef && Boolean(editableText);
  const copyStyle=tools.action(['吸取文字格式','Pick up text formatting'],'pipette',()=>{
    if (review?.copyTextStyle) tools.app.act(()=>review.copyTextStyle!(textSelection));
  },{disabled:!canStyle || !review?.copyTextStyle,pressed:Boolean(review?.textBrush)});
  const applyStyle=tools.command(['刷入所选文字','Apply captured text formatting'],'paint-roller',
    canStyle && review?.textBrush ? {kind:'pdf.setTextStyle',...textSelection,style:review.textBrush} : undefined);
  const clearStyle=tools.command(['清除文字直接式样','Clear direct text formatting'],'eraser',
    canStyle ? {kind:'pdf.clearTextStyle',...textSelection} : undefined);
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
  ], canReplace && !ocrRef && editableText ? values=>{
    const style: Fields={};
    for (const key of ['size','spacing','opacity']) if (values[key]?.trim()) style[key]=Number(values[key])/(key==='opacity' ? 100 : 1);
    for (const key of ['bold','italic','underline','strike']) if(values[key]) style[key]=values[key]==='true';
    for (const key of ['family','rise']) if (values[key]) style[key]=values[key];
    const ink=values.color?.trim();
    if (ink) {
      if (!/^#[0-9a-f]{6}$/iu.test(ink)) throw new TypeError(tools.label(['请输入 #RRGGBB 格式的颜色','Enter a color in #RRGGBB format']));
      style.color=rgb(ink);
    }
    return action('setTextStyle',{target:selection, start:textRange?.start ?? 0, end:textRange?.end ?? editableText.length, style});
  } : undefined);
  const sourcePages = (replace: boolean) => {
    const label: Caption = replace ? ['用文件页面替换', 'Replace from PDF'] : ['从 PDF 插入页面', 'Insert pages from PDF'];
    return tools.action(label, replace ? 'file-pen' : 'file-input', anchor => {
      const formAnchor=anchor.getBoundingClientRect();
      view.file(label,anchor,['pdf'],async data=>{
        const caption = replace ? tools.label(['来源页码', 'Source page']) : tools.label(['来源页码范围，留空导入全部', 'Source page range, blank for all']);
        tools.app.form(formAnchor,[{id:'range',label:caption,value:replace?'1':''},...(!replace ?
          [{id:'position',label:tools.label(['插入后起始页码','First page after insertion']),value:String(pageNumber+1),type:'number'}] : [])],
        async values=>{
          const range=values.range?.trim();
          const pageNumbers=range ? pdfPageRange(range,100_000) : undefined;
          if (range && !pageNumbers?.length || replace && pageNumbers?.length!==1) {
            throw new RangeError(tools.label(['请输入有效的来源页码','Enter a valid source page range']));
          }
          const destination=replace ? {replacePage:pageNumber} : {position:Number(values.position)};
          await tools.dispatch({kind:'pdf.importPages',dataBase64:data.base64,...destination,...(pageNumbers?{pageNumbers}:{})});
        });
      });
    });
  };
  const mergePdf: Caption = ['合并 PDF 文件', 'Merge PDF files'];
  const mergeFiles = tools.action(mergePdf,'combine',()=>view.files(mergePdf,['pdf'],async sources=>{
    if (!sources.length) return;
    const commands=sources.map(source=>({kind:'pdf.importPages',dataBase64:source.base64}));
    await tools.dispatch({kind:'document.batch',commands});
  }));
  const splitPage = tools.form(['分割当前页面', 'Split current page'], 'split', [
    field('columns',['列数','Columns'],'2','number'), field('rows',['行数','Rows'],'1','number'),
  ], values=>{
    const columns=Number(values.columns), rows=Number(values.rows);
    const count=columns*rows;
    if (!Number.isSafeInteger(columns) || !Number.isSafeInteger(rows) || columns<1 || rows<1 || count<2 || count>16) {
      throw new RangeError(tools.label(['请选择 2 至 16 个页面区域','Choose from 2 to 16 page regions']));
    }
    const [left,bottom,right,top]=cropBox as [number,number,number,number];
    const rotation=numeric(size.rotation);
    const point=(x:number,y:number) => {
      const [u,v] = rotation===90 ? [y,x] : rotation===180 ? [1-x,y] : rotation===270 ? [1-y,1-x] : [x,1-y];
      return [left+u!*(right-left),bottom+v!*(top-bottom)] as const;
    };
    const copies=Array.from({length:count-1},(_,index)=>action('duplicatePage',{position:pageNumber+index+1}));
    const regions=Array.from({length:count},(_,index)=>{
      const column=index%columns, row=Math.floor(index/columns);
      const a=point(column/columns,row/rows),b=point((column+1)/columns,(row+1)/rows);
      return {kind:'pdf.setPageGeometry',pageNumber:pageNumber+index,
        cropBox:[Math.min(a[0],b[0]),Math.min(a[1],b[1]),Math.max(a[0],b[0]),Math.max(a[1],b[1])]};
    });
    return {kind:'document.batch',commands:[...copies,...regions]};
  });
  const viewerPreferences = object(snapshot.viewerPreferences);
  const initialView = tools.form(['打开时的页面排列', 'Page layout on opening'], 'book-open', [
    field('layout', ['页面排列', 'Page layout'], stringValue(viewerPreferences.pageLayout) || 'SinglePage', 'text', pageLayouts),
    field('direction', ['阅读方向', 'Reading direction'], stringValue(viewerPreferences.direction) || 'L2R', 'text', readingDirections),
  ], values => ({ kind: 'pdf.setViewerPreferences', pageLayout: values.layout, direction: values.direction }));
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
    () => { if (openView) tools.app.act(() => tools.dispatch({ kind: 'pdf.setOpenView', ...openView() })) }, { disabled: !openView });
  const imageFile = (caption: Caption, glyph: string, kind: string, fields: Fields, enabled = true) => tools.action(caption, glyph,
    anchor => view.file(caption, anchor, ['png', 'jpeg', 'jpg'], data => tools.dispatch(action(kind, { ...fields, mimeType: data.mime, dataBase64: data.base64 }))), { disabled: !enabled });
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
      run: () => view.file(caption, anchor, ['png', 'jpeg', 'jpg'], data => tools.dispatch({ kind: 'pdf.setSignatureAppearance',
        fieldId: field.id, widgetId: widget.id, mimeType: data.mime, dataBase64: data.base64 })),
    })));
  }, { disabled: !signatureWidgets.length });
  signatureAppearance.setAttribute('aria-haspopup', 'menu');

  const tabs = [
    tools.tab('home', ['开始', 'Home'],
      tools.group(['导航与缩放', 'Navigation and zoom'], view.pageTools),
      tools.group(['查找与显示', 'Find and display'], tools.primary(tools.action(['查找', 'Find'], 'search', () => view.search())),
        tools.action(['查找替换','Find and replace'],'replace',()=>review?.findReplace?.(),{disabled:!review?.findReplace}),
        ...officeViewTools(view, ['navigation', 'properties']))),
    tools.tab('edit', ['编辑', 'Edit'],
      tools.group(['文字', 'Text'], tools.primary(addText), replace,editWithFont,textStyle,reflowText,
        copyStyle,applyStyle,clearStyle,
        tools.command(['删除选中文字', 'Delete selected text'], 'eraser', canReplace && !ocrRef ? replacement('') : undefined),
        tools.action(['翻译选中文字', 'Translate selected text'], 'languages', () => review?.translateSelection?.(),
          {disabled:!review?.translateSelection})),
      tools.group(['剪贴板','Clipboard'],
        tools.action(['剪切原生文字','Cut native text'],'scissors',()=>review?.cutSelection?.(),{disabled:!review?.cutSelection}),
        tools.action(['粘贴纯文本','Paste plain text'],'clipboard-paste',()=>review?.pasteText?.(),{disabled:!review?.pasteText})),
      tools.group(['图片', 'Images'], tools.primary(imageFile(['添加图片', 'Add image'], 'image-plus', 'addImage', { ...defaultPoint, width: 160, height: 100 })),
        imageFile(['替换图片', 'Replace image'], 'image-up', 'replaceImageOccurrence', imageInfo, canEditImage),
        tools.command(['删除选中图片', 'Delete selected image'], 'image-off', canEditImage ? action('deleteImage', imageInfo) : undefined)),
      tools.group(['媒体', 'Media'], mediaFile(['嵌入视频', 'Embed video'], 'video', 'video', ['mp4','webm']),
        mediaFile(['嵌入音频', 'Embed audio'], 'volume-2', 'audio', ['wav','mp3','flac','m4a'])),
      tools.group(['矢量形状', 'Vector shapes'], tools.primary(addVector), tools.rows([vectorOutline, vectorOrder], [removeGraphic])),
      tools.group(['复用图形', 'Reusable graphics'], tools.primary(addForm), tools.rows([placeForm, detachForm], [formFill])),
      tools.group(['链接', 'Links'], tools.form(['链接', 'Link'], 'link', linkFields(),
        values => action('addLinkAnnotation', { ...box, ...(target.quadPoints?.length && target.selectedText ? { quadPoints: target.quadPoints } : {}),
          target: linkTarget(values) })),
      tools.form(['编辑选中链接', 'Edit selected link'], 'link-2', linkFields(selectedLink), selectedLink
        ? values => action('updateLinkAnnotation', { annotationId: selectedLink.id, target: linkTarget(values) }) : undefined)),
      tools.group(['书签', 'Bookmarks'], ...pdfBookmarkTools(tools, snapshot.outline, pageNumber)),
      tools.group(['文档信息', 'Document information'], tools.form(['文档属性', 'Document properties'], 'info', [
        field('Title', ['标题', 'Title'], stringValue(documentInfo.Title)), field('Author', ['作者', 'Author'], stringValue(documentInfo.Author)),
        field('Subject', ['主题', 'Subject'], stringValue(documentInfo.Subject)),
      ], values => ({ kind: 'pdf.setMetadata', values })),
      tools.form(['XMP 属性', 'XMP properties'], 'file-text', [
        field('title', ['标题', 'Title'], stringValue(xmp.title)), field('author', ['作者', 'Author'], stringValue(xmp.author)),
        field('description', ['说明', 'Description'], stringValue(xmp.description), 'textarea'),
        field('keywords', ['关键词', 'Keywords'], stringValue(xmp.keywords)),
      ], xmp.invalidXml !== true ? values => ({ kind: 'pdf.setCatalogMetadata', xmp: Object.fromEntries(
        Object.entries(values).map(([key, value]) => [key, value === '' ? null : value])) }) : undefined),
      tools.form(['文档语言', 'Document language'], 'languages', [
        field('language', ['语言标记', 'Language tag'], stringValue(snapshot.documentLanguage)),
      ], values => ({ kind: 'pdf.setCatalogMetadata', language: values.language?.trim() || null })),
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
      }), Array.isArray(documentParts.issues) && documentParts.issues.length === 0
        ? values => ({ kind: 'pdf.setDocumentPartRanges', ranges: partLeaves.map((part, index) => ({ id: part.id,
          start: Number(values[index + '.start']), end: Number(values[index + '.end']),
        })) }) : undefined) : undefined),
      ...(structureControls.length || tagTarget ? [tools.group(['结构标签', 'Structure tags'], ...structureControls, tagContent, markArtifact)] : [])),
    tools.tab('page', ['页面', 'Pages'],
      tools.group(['插入与组织', 'Insert and organize'], tools.command(['插入空白页', 'Insert blank page'], 'file-plus',
        { kind: 'pdf.insertBlankPage', position: pageNumber + 1, width: pageWidth, height: pageHeight }),
      tools.command(['复制页', 'Duplicate page'], 'copy-plus', action('duplicatePage', { position: pageNumber + 1 })),
      movePage,
      tools.command(['删除页', 'Delete page'], 'trash-2', total > 1 ? action('deletePage') : undefined),splitPage),
      tools.group(['其他 PDF 文件', 'Other PDF files'], sourcePages(false),sourcePages(true),mergeFiles),
      tools.group(['纸张与方向', 'Paper and orientation'], tools.select(['旋转页面', 'Rotate page'], String(numeric(size.rotation)), pageRotation,
        angle => tools.app.act(() => tools.dispatch(action('setPageGeometry', { rotation: Number(angle) })))),
      tools.form(['页面尺寸', 'Page size'], 'scaling', [
        field('width', ['宽度（页面单位）', 'Width (page units)'], String(mediaBox[2]! - mediaBox[0]!), 'number'),
        field('height', ['高度（页面单位）', 'Height (page units)'], String(mediaBox[3]! - mediaBox[1]!), 'number'),
      ], values => action('setPageGeometry', { mediaBox: [mediaBox[0], mediaBox[1], mediaBox[0]! + Number(values.width), mediaBox[1]! + Number(values.height)] })),
      tools.form(['裁剪页面', 'Crop page'], 'crop', cropBox.map((value, index) => field(String(index),
        ([['左', 'Left'], ['下', 'Bottom'], ['右', 'Right'], ['上', 'Top']] as const)[index]!, String(value), 'number')),
      values => action('setPageGeometry', { cropBox: [0, 1, 2, 3].map(key => Number(values[key])) }))),
      tools.group(['目录', 'Contents'], tools.action(['生成链接目录', 'Create linked contents'], 'list-tree',
        anchor=>review?.generateContents?.(anchor),{disabled:!review?.generateContents})),
      tools.group(['显示页码', 'Page labels'], tools.form(['设置页标签', 'Set page label'], 'tag', [
        field('style', ['编号方式', 'Numbering style'], pageLabel?.style === null ? 'prefix' : stringValue(pageLabel?.style) || 'D', 'text', labelStyles),
        field('prefix', ['前缀', 'Prefix'], stringValue(pageLabel?.prefix)),
        field('start', ['此页的起始编号', 'Start number on this page'], String(numeric(pageLabel?.number) || pageNumber), 'number'),
      ], values => action('setPageLabelRange', { style: values.style === 'prefix' ? null : values.style, prefix: values.prefix ?? '', start: Number(values.start) })),
      tools.command(['移除此处的标签范围', 'Remove label range here'], 'tag', labelRange ? action('deletePageLabelRange') : undefined)),
      tools.group(['页面文字', 'Page decorations'], tools.rows([
        decoration('header', ['添加页眉', 'Add header'], 'panel-top'),
        decoration('footer', ['添加页脚', 'Add footer'], 'panel-bottom'),
        decoration('page-number', ['插入页面编号', 'Insert page numbers'], 'hash'),
      ], [
        decoration('bates', ['插入 Bates 编号', 'Insert Bates numbering'], 'list-ordered'),
        decoration('watermark', ['添加文字水印', 'Add text watermark'], 'stamp'),
      ])),
      tools.group(['背景与水印', 'Background and watermark'], tools.rows([
        tools.form(['背景颜色', 'Background color'], 'paint-bucket', [...pageBoundsFields, field('color', ['颜色', 'Color'], '#ffffff', 'color')],
          values => ({ kind: 'pdf.setPageBackground', ...pageBounds(values), color: rgb(values.color ?? '#ffffff') })),
        surfaceImage(false), surfaceImage(true),
      ], [tools.form(['移除背景', 'Remove background'], 'eraser', pageBoundsFields,
        values => ({ kind: 'pdf.setPageBackground', ...pageBounds(values), color: null }))]))),
    tools.tab('comment', ['批注', 'Comment'],
      tools.group(['文字符号', 'Text markup'], ...([
        ['Highlight', ['高亮', 'Highlight'], 'highlighter'], ['Underline', ['下划线', 'Underline'], 'underline'],
        ['StrikeOut', ['删除线', 'Strikeout'], 'strikethrough'], ['Squiggly', ['波浪线', 'Squiggly'], 'waves'],
      ] as const).map(([markupType, caption, glyph]) => tools.command(caption, glyph, markup(markupType)))),
      tools.group(['说明', 'Notes'], tools.rows([comment.addNote, comment.addTextBox], [
        tools.command(['矩形标注', 'Rectangle annotation'], 'square', action('addShapeAnnotation', { shapeType: 'Square', geometry: shapeGeometry })),
        tools.command(['椭圆标注', 'Ellipse annotation'], 'circle', action('addShapeAnnotation', { shapeType: 'Circle', geometry: shapeGeometry }))])),
      tools.group(['绘制和测量', 'Draw and measure'], tools.rows([comment.ink, comment.eraseInk, comment.arrow], [comment.distance, comment.area])),
      tools.group(['插入批注', 'Insert annotations'], tools.rows([comment.stamp, comment.caret], [comment.attachment,
        tools.command(['区域高亮', 'Highlight area'], 'scan', target.selectedArea ? markup('Highlight') : undefined)])),
      tools.group(['审阅', 'Review'], tools.rows([comment.list, comment.next, comment.reply], [comment.resolve, comment.reopen, comment.importData, comment.exportData]),
        review?.openMedia && records(snapshot.annotationIndex).some(annotation => annotation.specialized)
          ? tools.action(['媒体与印刷批注', 'Media and print annotations'], 'list-checks',
            review.openMedia) : undefined),
      tools.group(['管理', 'Manage'], tools.rows([comment.appearance, comment.move, comment.deletion], [tools.form(['删除批注', 'Delete annotation'], 'trash-2', [
        field('id', ['批注', 'Annotation'], stringValue(target.annotation?.id ?? annotations[0]?.id), 'text', annotations.map(annotation => {
          const name = stringValue(annotation.contents ?? annotation.text ?? annotation.subtype); return [stringValue(annotation.id), [name, name]];
        })),
      ], annotations.length ? values => action('deleteAnnotation', { annotationId: values.id }) : undefined), flattenAnnotations, ...officeViewTools(view, ['properties'])]))),
    tools.tab('tools', ['工具', 'Tools'],
      tools.group(['扫描件', 'Scanned pages'], tools.action(['扫描识别', 'Recognize scan'], 'scan-text',
        () => review?.openOcr(), { disabled: !review }),
      tools.action(['扫描校正', 'Correct scan'], 'scan', () => review?.openScan(), { disabled: !review }),
      tools.action(['导出所选页面文字', 'Export text from selected pages'], 'download',
        () => tools.app.act(() => review?.exportPageText()), { disabled: !review })),
      tools.group(['视图', 'Display'], tools.action(['查找', 'Find'], 'search', () => view.search()), ...officeViewTools(view,
        records(object(snapshot.optionalContent).groups).length ? ['navigation', 'layers', 'properties'] : ['navigation', 'properties']), initialView),
      tools.group(['放映', 'Presentation'], pageDuration, pageTransition, saveOpenView),
      tools.group(['比对', 'Comparison'], tools.action(['比对 PDF', 'Compare PDFs'], 'files', () => review?.compare(), { disabled: !review })),
      tools.group(['资源', 'Resources'], tools.action(['添加附件', 'Add attachment'], 'paperclip', anchor => view.file(['添加附件', 'Add attachment'], anchor, [],
        data => tools.dispatch({ kind: 'pdf.addAttachment', filename: data.name, contentType: data.mime, dataBase64: data.base64 }))),
      ...(attachments.length ? [attachmentRelation, replaceAttachment] : []),
      ...(collectionFiles.length ? [collectionValues] : []),
      ...(thumbnailFiles.length ? [thumbnail] : []),
      ...(collectionFolderValues.length ? [folderValues] : []),
      ...(collectionFolderThumbnails.length ? [folderThumbnail] : []))),
    tools.tab('forms', ['填写并签名', 'Fill and sign'],
      tools.group(['现有表单', 'Existing form'], tools.action(['填写字段', 'Fill a field'], 'list-checks',
        () => { if (review) review.openForm(); else if (!view.show('properties')) view.toggle('properties') }, { disabled: !forms.length }),
      tools.command(['重置表单', 'Reset form'], 'rotate-ccw', forms.length ? { kind: 'pdf.resetForm' } : undefined), ...officeViewTools(view, ['properties'])),
      tools.group(['导航顺序', 'Tab navigation'], sortFields, manualFields),
      tools.group(['字段设计', 'Field design'], tools.primary(fieldTools.addField), tools.rows(
        [fieldTools.rename, fieldTools.description], [fieldTools.defaultValue, fieldTools.resize])),
      tools.group(['表单数据', 'Form data'], tools.rows([
        tools.action(['导入表单数据', 'Import form data'], 'upload', anchor => view.file(['导入表单数据', 'Import form data'], anchor, ['fdf','xfdf'],
          data => tools.dispatch({ kind: 'pdf.importFormData', dataBase64: data.base64 })), { disabled: !forms.length }),
        tools.action(['导出表单数据', 'Export form data'], 'download', () => tools.app.act(() => output('form-data')), { disabled: !allFields.length }),
      ], [fieldTools.configure, flattenFields])),
      tools.group(['签名', 'Signatures'], imageFile(['放置签名图片', 'Place a signature image'], 'signature', 'addImage', { ...defaultPoint, width: 110, height: 40 }),
        signatureAppearance, tools.action(['数字签名', 'Digital signatures'], 'badge-check', () => tools.app.act(() => review?.signatures()), { disabled: !review }))),
    tools.tab('protect', ['保护', 'Protect'], tools.group(['标记敏感内容', 'Mark sensitive content'], redaction.text, redaction.area),
      tools.group(['遮盖标记', 'Redaction marks'], redaction.preview, redaction.move, redaction.withdraw),
      tools.group(['副本', 'Copy'], redaction.apply, tools.action(['生成清理副本', 'Create a clean copy'], 'file-output',
        () => tools.app.act(() => review?.cleanCopy()), { disabled: !review })),
      tools.group(['文档权限', 'Document permissions'], tools.action(['PDF 保护设置', 'PDF protection settings'], 'lock',
        () => tools.app.act(() => review?.protection()), { disabled: !review }))),
    tools.tab('convert', ['转换', 'Convert'], tools.group(['创建 PDF', 'Create PDF'],
      tools.action(['图像转 PDF', 'Images to PDF'], 'file-image', () => review?.composeScan(), { disabled: !review })),
    tools.group(['输出', 'Export'],
      tools.action(['预览转 PowerPoint', 'Preview PowerPoint conversion'], 'presentation', anchor => review?.previewOffice?.('pptx',anchor),
        {disabled:!review?.previewOffice}),
      tools.action(['预览文字转 Word', 'Preview text conversion to Word'], 'file-text', anchor => review?.previewOffice?.('docx',anchor),
        {disabled:!review?.previewOffice}),
      tools.action(['预览表格转 Excel', 'Preview table conversion to Excel'], 'table-2', anchor => review?.previewOffice?.('xlsx',anchor),
        {disabled:!review?.previewOffice}),
      tools.action(['当前页转图片', 'Export current page as image'], 'file-image', () => tools.app.act(() => output('page-image'))),
      tools.action(['导出全文纯文本', 'Export full text'], 'file-text', () => tools.app.act(() => output('text'))),
      tools.action(['保存 PDF/A 副本', 'Save PDF/A copy'], 'archive', () => tools.app.act(() => review?.conformanceCopy?.()),
        {disabled:!review?.conformanceCopy}),
      tools.action(['快速 Web 查看', 'Fast Web View'], 'globe', () => tools.app.act(() => review?.fastWebCopy()), {disabled:!review}),
      tools.action(['清理未使用的资源', 'Clean unused resources'], 'eraser', () => tools.app.act(() => review?.resourceCleanup()), {disabled:!review}))),
  ];
  if (canEditImage) tabs.push({ ...tools.tab('picture', ['图片格式', 'Picture format'], tools.group(['图片', 'Image'],
    imageFile(['替换图片', 'Replace image'], 'image-up', 'replaceImageOccurrence', imageInfo),
    tools.command(['删除选中图片', 'Delete selected image'], 'image-off', action('deleteImage', imageInfo)),
    tools.form(['图片不透明度', 'Image opacity'], 'droplet', [
      field('opacity', ['不透明度（%）', 'Opacity (%)'], String(imageOpacity * 100), 'number'),
    ], values => action('setImageOpacity', { ...imageInfo, opacity: Number(values.opacity) / 100 }))),
    tools.group(['尺寸与裁切', 'Size and cropping'], tools.form(['图片位置与尺寸', 'Image position and size'], 'move', [
      field('x', ['X', 'X'], String(numeric(imagePlacement.x)), 'number'), field('y', ['Y', 'Y'], String(numeric(imagePlacement.y)), 'number'),
      field('width', ['宽度', 'Width'], String(numeric(imagePlacement.width)), 'number'), field('height', ['高度', 'Height'], String(numeric(imagePlacement.height)), 'number'),
    ], values => placedImage(Object.fromEntries(Object.entries(values).map(([key, value]) => [key, Number(value)])))),
    tools.form(['图片对齐', 'Align image'], 'align-center', [field('alignment', ['相对页面对齐方式', 'Alignment on the page'], 'left', 'text', imageAlignment)],
      values => alignedImage(values.alignment!)),
    tools.form(['裁切图片', 'Crop image'], 'crop', ([['left', ['左侧 (%)', 'Left (%)']], ['top', ['上方 (%)', 'Top (%)']],
      ['right', ['右侧 (%)', 'Right (%)']], ['bottom', ['下方 (%)', 'Bottom (%)']]] as const)
      .map(([key, label]) => field(key, label, String(numeric(imageCrop[key]) * 100), 'number')),
    values => action('setImageCrop', { ...imageInfo, ...Object.fromEntries(Object.entries(values).map(([key, value]) => [key, Number(value) / 100])) }))),
    tools.group(['旋转与翻转', 'Rotate and flip'], tools.command(['逆时针旋转图片', 'Rotate image left'], 'rotate-ccw',
      placedImage({ rotation: numeric(imagePlacement.rotation) + 90 })), tools.command(['顺时针旋转图片', 'Rotate image right'], 'rotate-cw',
      placedImage({ rotation: numeric(imagePlacement.rotation) - 90 })), tools.command(['水平翻转图片', 'Flip image horizontally'], 'flip-horizontal',
      placedImage({ flipX: imagePlacement.flipX !== true })))), contextual: true });
  return tabs;
}

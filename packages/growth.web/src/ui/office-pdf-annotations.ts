import { numeric, object, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeField, OfficeOption } from './office-ribbon.js';
import type { OfficeView, PdfSelection } from './office-workbench.js';
import type { PdfDrawingMode, PdfDrawing, PdfDrawingSelection } from './pdf-annotation-drawing.js';

export type PdfReviewTools = {
  draw?: (mode: PdfDrawingMode, finish: (drawing: PdfDrawing) => void, selection?: PdfDrawingSelection) => void;
  previewRedaction: (page: number, annotationId: string) => Promise<void>;
  applyRedaction: (page: number, annotationId: string) => Promise<void>;
  cleanCopy: () => Promise<void>;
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
  previewOffice?: (format: 'pptx'|'xlsx'|'docx', anchor:HTMLElement) => void;
  open: () => void;
  openForm: () => void;
  signatures: () => Promise<void>;
  protection: () => Promise<void>;
  openOcr: () => void;
  editOcr: (page: number, blockRef: string, text: string) => Promise<Fields>;
  openScan: () => void;
  compare: () => void;
  composeScan: () => void;
  exportPageText: () => Promise<void>;
  translateSelection?: () => void;
  cutSelection?: () => void;
  pasteText?: () => void;
  findReplace?: () => void;
  reflowTextBlock?: (target:Fields,initial:{text:string;width:number;height:number;fontSize:number}) => void;
  copyTextStyle?: (target:Fields) => Promise<void>;
  textBrush?: Fields;
  next: () => void;
  hasNext: boolean;
  export: (onlySelected: boolean) => Promise<void>;
};
const markups = new Set(['Highlight', 'Underline', 'StrikeOut', 'Squiggly']);
const shapes = new Set(['Line', 'Square', 'Circle', 'Polygon', 'PolyLine']);
const updates: Readonly<Record<string, string>> = { Text: 'updateTextAnnotation', FreeText: 'updateFreeTextAnnotation',
  Ink: 'updateInkAnnotation', Stamp: 'updateStampAnnotation', Caret: 'updateCaretAnnotation', FileAttachment: 'updateFileAttachmentAnnotation' };
const endings: OfficeOption[] = [['None', ['无', 'None']], ['OpenArrow', ['开放箭头', 'Open arrow']], ['ClosedArrow', ['闭合箭头', 'Closed arrow']],
  ['Square', ['方形', 'Square']], ['Circle', ['圆形', 'Circle']], ['Diamond', ['菱形', 'Diamond']], ['Butt', ['端线', 'Butt']],
  ['ROpenArrow', ['反向开放箭头', 'Reverse open arrow']], ['RClosedArrow', ['反向闭合箭头', 'Reverse closed arrow']], ['Slash', ['斜线', 'Slash']]];
const fromColor = (value = '#d13c26') => (value.match(/[a-f\d]{2}/ig) ?? []).map(value => Number.parseInt(value, 16) / 255);
export function pdfAnnotationColor(value: unknown) {
  if (!Array.isArray(value) || value.some(item => typeof item !== 'number' || !Number.isFinite(item))) return undefined;
  const colors = value.length === 1 ? [value[0], value[0], value[0]] : value.length === 4
    ? value.slice(0, 3).map(item => 1 - Math.min(1, item + value[3])) : value;
  return colors.length === 3 ? '#' + colors.map(channel => Math.min(255, Math.max(0, Math.round(channel * 255))).toString(16).padStart(2, '0')).join('') : undefined;
}

export function pdfEditableAnnotation(annotation: Fields) {
  return typeof annotation.ref === 'string' && !(numeric(annotation.flags) & (64 | 128));
}

export function pdfAnnotationUpdateOperation(subtype: string) {
  return shapes.has(subtype) ? 'updateShapeAnnotation' : markups.has(subtype)
    ? 'updateTextMarkupAnnotation' : Object.hasOwn(updates,subtype) ? updates[subtype] : undefined;
}

export function pdfAnnotationTools(view: OfficeView, target: PdfSelection, point: { x: number; y: number }, review?: PdfReviewTools) {
  const { tools } = view;
  const form = (caption: Caption, glyph: string, fields: OfficeField[], run: Parameters<typeof tools.form>[3]) =>
    tools.form(caption, glyph, fields, run, 'position');
  const dispatch = (kind: string, fields: Fields, pageNumber = target.page) => tools.dispatch({ operation: kind, pageNumber, ...fields });
  const field = (id: string, label: Caption, value = '', type = 'text', options?: OfficeOption[]): OfficeField => ({ id, label, value, type, options });
  const annotation = object(target.annotation);
  const subtype = stringValue(annotation.subtype);
  const selected = pdfEditableAnnotation(annotation);
  const canText = !(numeric(annotation.flags) & 512);
  const geometry = target.box ?? { ...point, width: 144, height: 38 };
  const rect = Array.isArray(annotation.rect) ? annotation.rect as number[] : [];
  const contents = stringValue(annotation.contents);
  const update = pdfAnnotationUpdateOperation(subtype);
  const makeNote = (caption: Caption, glyph: string, kind: string, dimensions: Fields) => form(caption, glyph, [
    field('text', ['内容', 'Contents'], '', 'textarea'), ...(kind === 'addTextAnnotation' ? [field('author', ['作者', 'Author'])] : []),
  ], values => ({ operation: kind, pageNumber: target.page, ...dimensions, text: values.text,
    ...(values.author?.trim() ? { authorName: values.author.trim() } : {}) }));
  const addNote = makeNote(['便笺', 'Sticky note'], 'sticky-note', 'addTextAnnotation', { ...point, width: 24, height: 24 });
  const addTextBox = makeNote(['文本框批注', 'Text box annotation'], 'text-cursor-input', 'addFreeTextAnnotation', geometry);
  const draw = (caption: Caption, glyph: string, mode: PdfDrawingMode) => tools.action(caption, glyph, anchor => {
    const location = anchor.getBoundingClientRect();
    review?.draw?.(mode, ({ page, points }) => {
      const vertices = points.flatMap(({ x, y }) => [x, y]);
      if (mode === 'ink') { tools.app.act(() => dispatch('addInkAnnotation', { inkList: [vertices], width: 2.25 }, page)); return }
      if (mode === 'arrow') {
        tools.app.act(() => dispatch('addShapeAnnotation', { shapeType: 'Line', geometry: vertices, lineEndings: ['None', 'OpenArrow'], width: 2 }, page)); return;
      }
      tools.app.form(location, [
        { id: 'unit', label: tools.label(['单位', 'Unit']), value: 'cm' },
        { id: 'scale', label: tools.label(['每 72 个页面单位对应的长度', 'Length per 72 page units']), type: 'number', value: '2.54', step: 'any' },
      ], values => dispatch('addShapeAnnotation', {
        shapeType: mode === 'distance' ? 'Line' : 'Polygon', geometry: vertices,
        calibration: { unit: values.unit?.trim(), unitPerPoint: Number(values.scale) / 72 },
        ...(mode === 'distance' ? { lineEndings: ['OpenArrow', 'OpenArrow'] } : {}), color: [.08, .31, .56], width: 1.5,
      }, page));
    });
  }, { disabled: !review?.draw });
  const stamp = form(['图章', 'Stamp'], 'stamp', [field('style', ['图章类型', 'Stamp type'], 'Approved', 'text', [
    ['Approved', ['已批准', 'Approved']], ['Draft', ['草案', 'Draft']], ['Final', ['定稿', 'Final']], ['Confidential', ['机密', 'Confidential']],
  ]), field('text', ['说明', 'Description'])], values => ({ operation: 'addStampAnnotation', pageNumber: target.page,
    ...geometry, stampName: values.style, text: values.text }));
  const caret = form(['插字符号', 'Caret'], 'remove-formatting', [field('text', ['插入文本', 'Insert text'])], values => ({
    operation: 'addCaretAnnotation', pageNumber: target.page, ...point, width: 26, height: 18, symbol: 'None', text: values.text,
  }));
  const attachment = tools.action(['文件附件批注', 'File attachment annotation'], 'paperclip', anchor => {
    view.file(['文件附件批注', 'File attachment annotation'], anchor, [], data => dispatch('addFileAttachmentAnnotation', {
      ...point, width: 26, height: 26, iconName: 'Paperclip', filename: data.name, contentType: data.mime || 'application/octet-stream', dataBase64: data.base64,
    }));
  });
  const color = pdfAnnotationColor(annotation.color) ?? '#d13c26';
  const opacity = typeof annotation.opacity === 'number' ? annotation.opacity : 1;
  const stroke = object(annotation.borderStyle);
  const width = numeric(stroke.width) || 1;
  const border = stroke.style === 'D' ? 'D' : 'S';
  const lineEnds = Array.isArray(annotation.lineEndings) ? annotation.lineEndings : [];
  const iconName = stringValue(annotation.iconName) || 'Paperclip';
  const appearance = form(['编辑批注', 'Edit annotation'], 'paintbrush', [
    ...(canText ? [field('text', ['内容', 'Contents'], contents, 'textarea')] : []),
    ...(subtype === 'FileAttachment' ? [field('icon', ['附件图标', 'Attachment icon'], iconName, 'text', [
      ['Paperclip', ['回形针', 'Paperclip']], ['PushPin', ['图钉', 'Push pin']], ['Graph', ['图表', 'Graph']], ['Tag', ['标签', 'Tag']],
    ])] : [field('color', ['颜色', 'Color'], color, 'color')]),
    ...(subtype === 'FileAttachment' ? [] : [field('opacity', ['不透明度', 'Opacity'], String(opacity), 'number')]),
    ...(shapes.has(subtype) || subtype === 'Ink' ? [field('width', ['线宽', 'Line width'], String(width), 'number')] : []),
    ...(shapes.has(subtype) ? [field('border', ['边框样式', 'Border style'], border, 'text', [['S', ['实线', 'Solid']], ['D', ['虚线', 'Dashed']]])] : []),
    ...(['Line', 'PolyLine'].includes(subtype) ? [field('start', ['起点形状', 'Start shape'], stringValue(lineEnds[0]) || 'None', 'text', endings),
      field('end', ['终点形状', 'End shape'], stringValue(lineEnds[1]) || 'None', 'text', endings)] : []),
  ], selected && update ? values => {
    const patch: Fields = {};
    if (values.text !== undefined && values.text !== contents) patch.text = values.text;
    if (values.color !== undefined && values.color !== color) patch.color = fromColor(values.color);
    if (values.icon !== undefined && values.icon !== iconName) patch.iconName = values.icon;
    if (values.opacity !== undefined && Number(values.opacity) !== opacity) patch.opacity = Number(values.opacity);
    if (values.width !== undefined && Number(values.width) !== width) patch.width = Number(values.width);
    if (values.border !== undefined && values.border !== border) patch.borderStyle = values.border;
    if (values.start !== undefined && values.end !== undefined && (values.start !== (lineEnds[0] ?? 'None') || values.end !== (lineEnds[1] ?? 'None'))) patch.lineEndings = [values.start, values.end];
    if (!Object.keys(patch).length) throw new Error(tools.label(['请修改一项批注属性', 'Change an annotation property']));
    return { operation: update, pageNumber: target.page, annotationId: annotation.id, ...patch };
  } : undefined);
  const move = form(['移动批注', 'Move annotation'], 'move', [field('x', ['左位置', 'Left position'], String(rect[0] ?? 0), 'number'),
    field('y', ['下位置', 'Bottom position'], String(rect[1] ?? 0), 'number')], selected && rect.length === 4 ? values => ({
    operation: 'moveAnnotation', pageNumber: target.page, annotationId: annotation.id, x: Number(values.x), y: Number(values.y),
  }) : undefined);
  const followup = (caption: Caption, glyph: string, state?: string) => form(caption, glyph, [
    field('author', ['作者', 'Author'], 'mokrew'), ...(state ? [] : [field('text', ['回复内容', 'Reply'], '', 'textarea')]),
  ], selected && rect.length === 4 && !['Popup', 'Link', 'Widget'].includes(subtype) ? values => ({
    operation: 'addReplyAnnotation', pageNumber: target.page, parentAnnotationId: annotation.id, replyType: 'R',
    x: rect[2]! + 4, y: rect[1]!, width: 22, height: 22, authorName: values.author, text: values.text ?? '', ...(state ? { stateModel: 'Review', state } : {}),
  }) : undefined);
  const deletion = tools.command(['删除当前批注', 'Delete selected annotation'], 'trash-2', selected
    ? { operation: 'deleteAnnotation', pageNumber: target.page, annotationId: annotation.id } : undefined);
  const eraseInk = tools.command(['擦除所选墨迹', 'Erase selected ink'], 'eraser', selected && subtype === 'Ink'
    ? { operation: 'deleteAnnotation', pageNumber: target.page, annotationId: annotation.id } : undefined);
  const importData = tools.action(['导入批注', 'Import annotations'], 'upload', anchor =>
    view.file(['导入 XFDF 批注', 'Import XFDF annotations'], anchor, ['xfdf'],
      data => tools.dispatch({ operation: 'importAnnotations', dataBase64: data.base64 })));
  const exportData = tools.menu(['导出批注', 'Export annotations'], 'download', review ? [
    { label: tools.label(['导出所选批注', 'Export selected annotation']), disabled: !annotation.id,
      run: () => tools.app.act(() => review.export(true)) },
    { label: tools.label(['导出所选页面的批注', 'Export annotations on selected pages']), run: () => tools.app.act(() => review.export(false)) },
  ] : []);
  return { addNote, addTextBox, stamp, caret, attachment, appearance, move, deletion, eraseInk,
    importData, exportData,
    ink: draw(['墨迹批注', 'Ink annotation'], 'pen-tool', 'ink'), arrow: draw(['箭头批注', 'Arrow annotation'], 'arrow-up-right', 'arrow'),
    distance: draw(['距离测量', 'Measure distance'], 'ruler', 'distance'), area: draw(['面积测量', 'Measure area'], 'square-dashed', 'area'),
    reply: followup(['回复批注', 'Reply to annotation'], 'message-square'),
    resolve: followup(['解决批注', 'Resolve annotation'], 'check', 'Completed'), reopen: followup(['重新打开批注', 'Reopen annotation'], 'rotate-ccw', 'None'),
    list: tools.action(['批注列表', 'Review comments'], 'list', () => review?.open(), { disabled: !review }),
    next: tools.action(['下一条批注', 'Next annotation'], 'arrow-down', () => review?.next(), { disabled: !review?.hasNext }),
  };
}

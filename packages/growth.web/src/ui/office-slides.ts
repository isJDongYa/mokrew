import { attachmentThumbnail } from './office-attachment-thumbnail.js';
import type { SlideSvgPaint } from './slide-svg-paint.js';
import { canExportPictures, canProcessPictures } from './pptx-picture-batch.js';
import type { PictureBatchSettings, PictureExportSettings } from './pptx-picture-batch.js';
import { pptxDrawing3dRibbon } from './pptx-drawing-3d-ribbon.js';
import { slidePictureResources, slideSvgFile } from './slide-picture-resources.js';
import { button, element } from './dom.js';
import type { Anchor, MenuAction } from './dom.js';
import { openSlideLayoutPicker, openSlideTablePicker } from './slide-insert-pickers.js';
import { openSlideChartData } from './slide-chart-data.js';
import { numeric, object, records, solidColor, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeOption, OfficeTab } from './office-ribbon.js';
import { alignments, fontSizes, officeViewTools, typefaces } from './office-workbench.js';
import type { OfficeView, SlideSelection } from './office-workbench.js';
import { slideSelectionRoots, slideShapeBounds, slideTargets } from './slide-canvas-controls.js';
import type { SlideDrawingTool, SlideInspector } from './slide-canvas-controls.js';
import type { SlideMasterKind } from './slide-master-view.js';
import { animationPresets, animationStarts } from './slide-animation-pane.js';
import { slideTextWarps } from './slide-word-art.js';

const transitions: readonly OfficeOption[] = [
  ['none', ['无', 'None']], ['fade', ['淡化', 'Fade']], ['push', ['推进', 'Push']], ['wipe', ['擦除', 'Wipe']],
  ['cut', ['切出', 'Cut']], ['split', ['分割', 'Split']], ['cover', ['覆盖', 'Cover']], ['pull', ['揭开', 'Uncover']],
  ['morph', ['平滑切换', 'Morph']],
];
const morphMatching: readonly OfficeOption[] = [
  ['byObject', ['对象', 'Objects']], ['byWord', ['单词', 'Words']], ['byChar', ['字符', 'Characters']],
];
const transitionSides: readonly OfficeOption[] = [
  ['l', ['向左', 'Left']], ['r', ['向右', 'Right']], ['u', ['向上', 'Up']], ['d', ['向下', 'Down']],
];
const transitionCorners: readonly OfficeOption[] = [
  ['lu', ['左上', 'Upper left']], ['ru', ['右上', 'Upper right']], ['ld', ['左下', 'Lower left']], ['rd', ['右下', 'Lower right']],
];
const presets: readonly OfficeOption[] = [
  ['rect', ['矩形', 'Rectangle']], ['roundRect', ['圆角矩形', 'Rounded rectangle']], ['ellipse', ['椭圆', 'Ellipse']],
  ['triangle', ['三角形', 'Triangle']], ['diamond', ['菱形', 'Diamond']], ['hexagon', ['六边形', 'Hexagon']],
  ['rightArrow', ['右箭头', 'Right arrow']], ['star5', ['星形', 'Star']],
];
const speeds: readonly OfficeOption[] = [['fast', ['快', 'Fast']], ['med', ['中', 'Medium']], ['slow', ['慢', 'Slow']]];
const backgroundPatterns: readonly OfficeOption[] = [
  ['pct10', ['10% 网点', '10% dots']], ['pct20', ['20% 网点', '20% dots']], ['pct50', ['50% 网点', '50% dots']],
  ['ltHorz', ['细横线', 'Thin horizontal']], ['dkHorz', ['粗横线', 'Heavy horizontal']],
  ['ltVert', ['细竖线', 'Thin vertical']], ['dkVert', ['粗竖线', 'Heavy vertical']],
  ['ltUpDiag', ['上斜线', 'Upward diagonal']], ['ltDnDiag', ['下斜线', 'Downward diagonal']],
  ['cross', ['十字格', 'Crosshatch']], ['diagCross', ['斜交格', 'Diagonal crosshatch']],
];
const tileAnchorOptions: readonly OfficeOption[] = [
  ['tl', ['左上', 'Top left']], ['t', ['上中', 'Top center']], ['tr', ['右上', 'Top right']],
  ['l', ['中左', 'Middle left']], ['ctr', ['居中', 'Center']], ['r', ['中右', 'Middle right']],
  ['bl', ['左下', 'Bottom left']], ['b', ['下中', 'Bottom center']], ['br', ['右下', 'Bottom right']],
];
const tileFlipOptions: readonly OfficeOption[] = [
  ['none', ['无', 'None']], ['x', ['水平', 'Horizontal']], ['y', ['垂直', 'Vertical']], ['xy', ['水平和垂直', 'Horizontal and vertical']],
];
const binary: readonly OfficeOption[] = [['yes', ['是', 'Yes']], ['no', ['否', 'No']]];
const cropSideLabels = { left: ['左', 'Left'], top: ['上', 'Top'], right: ['右', 'Right'], bottom: ['下', 'Bottom'] } as const;
const textAnchors: readonly OfficeOption[] = [
  ['top', ['顶端对齐', 'Top']], ['middle', ['垂直居中', 'Middle']], ['bottom', ['底端对齐', 'Bottom']],
  ['justified', ['两端对齐', 'Justified']], ['distributed', ['分散对齐', 'Distributed']],
];
const textDirections: readonly OfficeOption[] = [
  ['horizontal', ['横排', 'Horizontal']], ['vertical', ['顺时针旋转', 'Rotate clockwise']],
  ['vertical-270', ['逆时针旋转', 'Rotate counterclockwise']], ['east-asian-vertical', ['东亚竖排', 'East Asian vertical']],
  ['mongolian-vertical', ['蒙古文竖排', 'Mongolian vertical']], ['word-art-vertical', ['堆叠', 'Stacked']],
  ['word-art-vertical-rtl', ['从右向左堆叠', 'Stacked right to left']],
];
const textAutofits: readonly OfficeOption[] = [
  ['none', ['不自动适应', 'Do not autofit']], ['text-autofit', ['缩小文字以适应', 'Shrink text to fit']],
  ['shape-autofit', ['调整形状大小以适应', 'Resize shape to fit text']],
];
const numberingStyles: readonly OfficeOption[] = [
  ['arabicPeriod', ['1. 2. 3.', '1. 2. 3.']], ['arabicParenR', ['1) 2) 3)', '1) 2) 3)']],
  ['arabicParenBoth', ['(1) (2) (3)', '(1) (2) (3)']], ['alphaLcPeriod', ['a. b. c.', 'a. b. c.']],
  ['alphaUcPeriod', ['A. B. C.', 'A. B. C.']], ['romanLcPeriod', ['i. ii. iii.', 'i. ii. iii.']],
  ['romanUcPeriod', ['I. II. III.', 'I. II. III.']], ['circleNumDbPlain', ['① ② ③', '① ② ③']],
  ['ea1ChsPeriod', ['一、二、三、', '一、二、三、']],
];

export function slideNotes(slide: Fields): string {
  const notes = object(slide.notes);
  if (typeof notes.text === 'string') return notes.text;
  return records(notes.paragraphs).map(paragraph => stringValue(paragraph.text) || records(paragraph.runs).map(run => stringValue(run.text)).join('')).join('\n');
}

export type SlideContextControls = {
  toolbar: () => HTMLElement | undefined;
  menu: (anchor: Anchor, textOnly?: boolean) => MenuAction[];
};

export function slidesRibbon(view: OfficeView, presentation: Fields, target: SlideSelection,
  present: (show: 'beginning' | 'current' | string[]) => void, enterMaster: (kind: SlideMasterKind) => void,
  inspect: (kind: SlideInspector) => void,
  clipboard: { copy: () => Promise<void>; cut: () => Promise<void>; paste: () => Promise<void>; canPaste: boolean },
  canvas: { draw: (tool: SlideDrawingTool) => void; drawing?: SlideDrawingTool;
    currentSlide: () => Fields;
    crop: () => void;
    editText: () => void;
    formatObject: () => void;
    context: (controls: SlideContextControls) => void;
    editPath: () => void; editingPath?: boolean;
    brush: (kind: 'format' | 'animation') => void; activeBrush?: 'format' | 'animation';
    previewTransition: () => void;
    inspectTiming: () => void;
    openCompanion: () => void; openSorter: () => void;
    presentOnDisplay: (anchor: HTMLElement) => void;
    rehearse: () => void;
    keepInk: boolean;
    toggleKeepInk: () => void;
    capture: () => Promise<void>;
    insertQr: (anchor: HTMLElement) => void;
    recognizePicture: (shape: Fields) => Promise<void>;
    copyReadingOrder: () => void;
    spellPage: () => void;
    translateSelection: () => void;
    exportObject: (shape: Fields) => Promise<void>; exportSource: (shape: Fields) => Promise<void>; exportBackground: () => Promise<void>;
    exportModel: (model: Fields) => Promise<void>;
    editNotesPage: () => void; exportSlide: () => Promise<void>; exportNotes: () => void;
    exportVideo: (anchor: HTMLElement) => void;
    prepareSvgPaint: (slideId: string, shape: Fields, paint: SlideSvgPaint) => Promise<Fields>;
    removePictureBackground: (slideId: string, shape: Fields) => Promise<void>;
    exportPictureSelection: (slideId: string, shapes: Fields[], settings: PictureExportSettings) => Promise<void> }): OfficeTab[] {
  const tools = view.tools;
  const slides = records(presentation.slides);
  const slide = target.slide;
  const slideId = stringValue(slide?.id);
  const footer = records(slide?.elements).find(shape => object(shape.placeholder).type === 'ftr');
  const pageNumber = records(slide?.elements).some(shape => object(shape.placeholder).type === 'sldNum');
  const field = (id: string, label: Caption, value = '', type = 'text', options?: readonly OfficeOption[]) => ({ id, label, value, type, options });
  const masterPartPath = stringValue(object(slide?.master).partPath);
  const masterTheme = object(records(presentation.masters).find(master => master.partPath === masterPartPath)?.theme);
  const palette = object(masterTheme.colors);
  const themes = records(presentation.themes);
  const themeOptions: readonly OfficeOption[] = themes.map(theme => {
    const part = stringValue(theme.partPath);
    const name = stringValue(theme.name) || part;
    const listed = themes.filter(candidate => candidate.name === theme.name).length === 1 ? name : name + ' · ' + part.split('/').at(-1);
    return [part, [listed, listed]];
  });
  const paletteFields = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
    .flatMap(role => {
      const alive = solidColor(palette[role]);
      if (!alive) return [];
      const captions: Record<string, Caption> = {
        dk1: ['深色 1', 'Dark 1'], lt1: ['浅色 1', 'Light 1'], dk2: ['深色 2', 'Dark 2'], lt2: ['浅色 2', 'Light 2'],
        hlink: ['超链接', 'Hyperlink'], folHlink: ['已访问链接', 'Followed hyperlink'],
      };
      const index = role.slice(-1);
      return [field(role, captions[role] ?? [`强调色 ${index}`, `Accent ${index}`], alive, 'color')];
    });
  const backgroundFill = object(object(slide?.background).fill);
  const ownBackground = object(object(slide?.directBackground).fill);
  const backgroundTile = object(ownBackground.tile);
  const pattern = stringValue(backgroundFill.preset) || 'pct20';
  const patternOptions: readonly OfficeOption[] = backgroundPatterns.some(([kind]) => kind === pattern)
    ? backgroundPatterns : [[pattern, [pattern, pattern]], ...backgroundPatterns];
  const gradientStops = records(backgroundFill.stops);
  const gradientStart = solidColor(gradientStops[0]) || solidColor(backgroundFill) || '#DCEAF0';
  const gradientEnd = solidColor(gradientStops.at(-1)) || '#F3F6FA';
  const index = slides.findIndex(item => item.id === slideId);
  const customShows = records(presentation.customShows);
  const showSettings = object(presentation.showProperties);
  const showSelection = object(showSettings.selection);
  const shape = target.shapes[0];
  const shapeId = stringValue(shape?.id);
  const model = records(slide?.models3d).find(item => item.drawingId === shapeId && item.resourceId);
  const keys = target.shapes.map(item => item.id);
  const textBody = object(shape?.textBody);
  const paragraphs = records(textBody.paragraphs ?? shape?.paragraphs);
  const range = target.textRange;
  let selectedParagraph = paragraphs[0];
  let runOffset = 0;
  const runs = paragraphs.flatMap((paragraph, index) => {
    const paragraphStart = runOffset;
    const output = records(paragraph.runs).map(part => {
      const start = runOffset;
      runOffset += stringValue(part.text).length;
      return { part, start, end: runOffset };
    });
    if (range && range.start >= paragraphStart && range.start <= runOffset) selectedParagraph = paragraphs[index];
    runOffset++;
    return output;
  });
  const run = (range && runs.find(item => item.start < range.end && item.end > range.start)?.part)
    || records(selectedParagraph?.runs)[0] || {};
  const firstFormat = { ...object(selectedParagraph?.defaultRunProperties), ...run, ...object(run.format) };
  const hasTextBody = keys.length === 1 && shapeId && paragraphs.length && !object(shape?.locks).noTextEdit;
  const hasMath = runs.some(({ part }) => Boolean(part.math));
  const canFormat = hasTextBody && !hasMath && runs.some(item => item.end > item.start && !item.part.break);
  const canText = hasTextBody && !hasMath && runs.every(({ part }) => !part.field && !part.fieldType && !part.fieldId && !part.href && !part.hyperlink && !part.break);
  const slideCommand = (kind: string, extra: Fields = {}) => ({ kind: 'presentation.' + kind, slideId, ...extra });
  const shapeCommand = (kind: string, extra: Fields = {}) => shapeId ? slideCommand(kind, { shapeId, ...extra }) : undefined;
  const selected = slideTargets(records(slide?.elements)).filter(({ shape }) => keys.includes(shape.id));
  const sharedParent = selected.every(({ parent }) => parent?.id === selected[0]?.parent?.id);
  const topLevel = selected.every(({ parent }) => !parent);
  const movable = target.shapes.every(item => !object(item.locks).noMove);
  const siblings = records(selected[0]?.parent?.children ?? slide?.elements);
  const objectIndex = siblings.findIndex(item => item.id === shapeId);
  const orderItems: [Caption, number][] = [
    [['上移一层', 'Bring forward'], objectIndex + 1], [['下移一层', 'Send backward'], objectIndex - 1],
    [['置于顶层', 'Bring to front'], siblings.length - 1], [['置于底层', 'Send to back'], 0],
  ];
  const alignItems: [string, Caption][] = [
    ['left', ['左对齐', 'Align left']], ['center', ['水平居中', 'Align center']], ['right', ['右对齐', 'Align right']],
    ['top', ['顶端对齐', 'Align top']], ['middle', ['垂直居中', 'Align middle']], ['bottom', ['底端对齐', 'Align bottom']],
  ];
  const propertiesPane = () => tools.action(['属性窗格', 'Properties pane'], 'panel-right', () => inspect('properties'));
  const selectionPane = () => tools.action(['选择窗格', 'Selection pane'], 'list-tree', () => inspect('objects'));
  const alignment = () => [
    ...alignItems.map(([alignment, caption]) => tools.item(caption, keys.length >= 2 && movable && topLevel
      ? slideCommand('alignShapes', { shapeIds: keys, alignment }) : undefined)),
    ...([['center', ['相对页面水平居中', 'Center horizontally on slide']], ['middle', ['相对页面垂直居中', 'Center vertically on slide']]] as const)
      .map(([alignment, caption]) => tools.item(caption, keys.length && movable && topLevel
        ? slideCommand('alignShapes', { shapeIds: keys, alignment, relativeTo: 'slide' }) : undefined)),
    tools.item(['水平分布', 'Distribute horizontally'], keys.length >= 3 && movable && topLevel
      ? slideCommand('distributeShapes', { shapeIds: keys, direction: 'horizontal' }) : undefined),
    tools.item(['垂直分布', 'Distribute vertically'], keys.length >= 3 && movable && topLevel
      ? slideCommand('distributeShapes', { shapeIds: keys, direction: 'vertical' }) : undefined),
  ];
  const layerOrder = () => orderItems.map(([caption, position]) => tools.item(caption,
    keys.length === 1 && objectIndex >= 0 && position >= 0 && position < siblings.length && position !== objectIndex
      ? shapeCommand('reorderShape', { position }) : undefined));
  const groupShapes = keys.length >= 2 && sharedParent && target.shapes.every(item => !object(item.locks).noGrp)
    ? slideCommand('groupShapes', { shapeIds: keys }) : undefined;
  const ungroupShape = keys.length === 1 && shape?.type === 'group'
    && !object(shape.locks).noUngrp && !shape.groupCompensation ? shapeCommand('ungroupShape') : undefined;
  const arrangement = () => tools.group(['排列', 'Arrange'],
    tools.rows([
      tools.menu(['对齐对象', 'Align objects'], 'align-horizontal-space-between', alignment()),
      tools.menu(['图层顺序', 'Layer order'], 'layers', layerOrder()),
      tools.command(['组合', 'Group'], 'group', groupShapes),
      tools.command(['取消组合', 'Ungroup'], 'ungroup', ungroupShape),
    ], [selectionPane(), tools.command(['复制对象', 'Duplicate object'], 'copy-plus', shapeCommand('duplicateShape')),
      tools.command(['删除对象', 'Delete object'], 'trash-2', shapeCommand('deleteShape'))]));
  const patchText = (changes: Fields) => canText ? shapeCommand('setShapeText', {
    paragraphs: paragraphs.map(paragraph => ({ ...paragraph, runs: records(paragraph.runs).map(part => ({ ...part, ...changes })) })),
  }) : undefined;
  const formatText = (style: Fields) => canFormat ? shapeCommand('formatTextRange', {
    style, ...(range && range.end > range.start ? { range: { start: range.start, end: range.end } } : {}),
  }) : undefined;
  const insertTextToken = (kind: 'symbol' | 'date', text: string) => shapeCommand('insertTextToken', {
    token: { kind, text }, ...(range ? { range: { start: range.start, end: range.end } } : {}),
  });
  const patchShape = (extra: Fields) => shapeCommand('setShapeStyle', extra);
  const runCommand = (command: Fields | undefined) => { if (command) tools.app.act(() => tools.dispatch(command)) };
  const currentSlideAction = (caption: Caption, glyph: string, kind: string, disabled: boolean, compact = false) =>
    tools.action(caption, glyph, () => {
      const activeId = stringValue(canvas.currentSlide().id);
      if (activeId) runCommand(slideCommand(kind, { slideId: activeId }));
    }, { disabled, compact });
  const changeParagraph = (properties: Fields) => hasTextBody ? shapeCommand('setParagraphProperties', {
    properties, ...(range && !hasMath ? { range } : {}),
  }) : undefined;
  const changeTextBox = (properties: Fields) => hasTextBody ? shapeCommand('setTextBoxProperties', { properties }) : undefined;
  const listItems = paragraphs.map(item => stringValue(item.text).trim()).filter(Boolean);
  const canConvertList = target.shapes.length === 1 && shape?.type === 'shape' && !shape.placeholder
    && listItems.length >= 2 && listItems.length <= 12 && records(slide?.elements).some(item => item.id === shape.id);
  const canConvertPictures = target.shapes.length >= 2 && target.shapes.length <= 12 && target.shapes.every(item => item.type === 'image'
    && !!item.resourceId && records(slide?.elements).some(shape => shape.id === item.id));
  const characterFill = object(firstFormat.textPaint);
  const characterOutline = object(firstFormat.textOutline);
  const characterStops = records(characterFill.stops);
  const characterGradient = tools.form(['文字渐变', 'Text gradient'], 'blend', [
    field('start', ['起始颜色', 'Start color'], solidColor(characterStops[0]?.color) || '#204984', 'color'),
    field('end', ['结束颜色', 'End color'], solidColor(characterStops.at(-1)?.color) || '#76bad2', 'color'),
    field('angle', ['角度（度）', 'Angle (degrees)'], String(numeric(characterFill.angle)), 'number'),
  ], canFormat ? ({ start, end, angle }) => formatText({ textPaint: { kind: 'gradient', angle: Number(angle),
    stops: [{ color: start, position: 0 }, { color: end, position: 100 }] } })! : undefined);
  const characterPattern = tools.form(['文字图案', 'Text pattern'], 'grid-2x2', [
    field('preset', ['图案', 'Pattern'], stringValue(characterFill.preset) || 'cross', 'text', backgroundPatterns),
    field('foreground', ['前景颜色', 'Foreground color'], solidColor(object(characterFill.foreground).color) || '#296454', 'color'),
    field('background', ['底色', 'Background color'], solidColor(object(characterFill.background).color) || '#f3d98b', 'color'),
  ], canFormat ? ({ preset, foreground, background }) => formatText({ textPaint: { kind: 'pattern', preset,
    foreground: { color: foreground }, background: { color: background } } })! : undefined);
  const characterImage = tools.action(['文字图片填充', 'Text picture fill'], 'image', anchor =>
    view.file(['选择文字填充图片', 'Choose text fill picture'], anchor, ['png', 'jpg', 'jpeg', 'gif'], data =>
      tools.dispatch(formatText({ textPaint: { kind: 'image', mimeType: data.mime, dataBase64: data.base64 } })!)), { disabled: !canFormat });
  const outline = tools.form(['文字轮廓', 'Text outline'], 'pen-tool', [
    field('color', ['轮廓颜色', 'Outline color'], solidColor(characterOutline.color) || '#420d25', 'color'),
    field('width', ['轮廓粗细（pt）', 'Outline width (pt)'], String(numeric(characterOutline.width) || 1.5), 'number'),
  ], canFormat ? ({ color, width }) => formatText({ textOutline: { kind: 'solid', color, width: Number(width) } })! : undefined);
  const textBoxProperties = object(textBody.properties);
  const authoredTextEffects = records(firstFormat.textEffects);
  const textEffect = (kind: string, label: Caption, defaultColor: string) => {
    const value = authoredTextEffects.find(effect => effect.type === kind) ?? {};
    const reflection = kind === 'reflection', glow = kind === 'glow';
    return tools.form(label, 'sparkles', [
      ...(!reflection ? [field('color', ['效果颜色', 'Effect color'], solidColor(value.color) || defaultColor, 'color')] : []),
      field('radius', ['模糊（pt）', 'Blur (pt)'], String(value.radius ?? (glow ? 7 : 1)), 'number'),
      field('opacity', ['不透明度（%）', 'Opacity (%)'], String((reflection ? value.startOpacity : 100 - numeric(value.transparency)) ?? 75), 'number'),
      ...(!glow ? [field('distance', ['距离（pt）', 'Distance (pt)'], String(value.distance ?? 9), 'number')] : []),
      ...(reflection ? [field('extent', ['反射长度（%）', 'Reflection extent (%)'], String(value.endPosition ?? 72), 'number')] :
        glow ? [] : [field('direction', ['方向（度）', 'Direction (degrees)'], String(value.direction ?? 42), 'number')]),
    ], canFormat ? ({ color, radius, distance, opacity, extent, direction }) => formatText({ textEffect: {
      kind, settings: { color, radius: Number(radius), distance: Number(distance), opacity: Number(opacity),
        direction: Number(direction), extent: Number(extent) },
    } })! : undefined);
  };
  const material = object(textBoxProperties.textFormat3d);
  const rotation3d = object(textBoxProperties.textRotation3d);
  const bevel = object(material.topBevel);
  const materialOptions: readonly OfficeOption[] = [['matte',['哑光','Matte']], ['plastic',['塑料','Plastic']],
    ['metal',['金属','Metal']], ['warmMatte',['暖哑光','Warm matte']], ['flat',['平面','Flat']], ['softmetal',['柔和金属','Soft metal']]];
  const text3dFormat = tools.form(['文字三维格式', '3D text format'], 'boxes', [
    field('depth', ['深度（pt）', 'Depth (pt)'], String(material.depth ?? 26), 'number'),
    field('extrusionColor', ['深度颜色', 'Extrusion color'], solidColor(material.extrusionColor) || '#245071', 'color'),
    field('contour', ['轮廓（pt）', 'Contour (pt)'], String(material.contour ?? 1.1), 'number'),
    field('contourColor', ['轮廓颜色', 'Contour color'], solidColor(material.contourColor) || '#152c48', 'color'),
    field('material', ['材质', 'Material'], stringValue(material.material) || 'warmMatte', 'text', materialOptions),
    field('preset', ['棱角', 'Bevel'], stringValue(bevel.preset) || 'angle', 'text',
      [['none',['无','None']], ['angle',['角形','Angle']], ['circle',['圆形','Circle']], ['softRound',['柔圆','Soft round']]]),
    field('width', ['棱角宽度（pt）', 'Bevel width (pt)'], String(bevel.width ?? 2), 'number'),
    field('height', ['棱角高度（pt）', 'Bevel height (pt)'], String(bevel.height ?? 3), 'number'),
  ], hasTextBody ? values => changeTextBox({ textFormat3d: {
    depth: Number(values.depth), contour: Number(values.contour), material: values.material,
    extrusionColor: values.extrusionColor, contourColor: values.contourColor,
    topBevel: values.preset === 'none' ? undefined : { preset: values.preset, width: Number(values.width), height: Number(values.height) },
    bottomBevel: material.bottomBevel,
  } })! : undefined);
  const text3dRotation = tools.form(['文字三维旋转', '3D text rotation'], 'rotate-3d', [
    field('camera', ['投影', 'Projection'], stringValue(rotation3d.camera) || 'orthographicFront', 'text',
      [['orthographicFront',['正投影','Orthographic']], ['perspectiveFront',['透视','Perspective']]]),
    field('x', ['X 轴（度）', 'X axis (degrees)'], String(rotation3d.x ?? 15), 'number'),
    field('y', ['Y 轴（度）', 'Y axis (degrees)'], String(rotation3d.y ?? 25), 'number'),
    field('z', ['Z 轴（度）', 'Z axis (degrees)'], String(rotation3d.z ?? 0), 'number'),
    field('fieldOfView', ['透视视角（度）', 'Field of view (degrees)'], String(rotation3d.fieldOfView ?? 48), 'number'),
  ], hasTextBody ? ({ camera, x, y, z, fieldOfView }) => changeTextBox({ textRotation3d: {
    camera, x: Number(x), y: Number(y), z: Number(z), fieldOfView: Number(fieldOfView),
  } })! : undefined);
  const textWarpPreset = stringValue(object(textBoxProperties.textWarp).preset) || 'textNoShape';
  const textWarp = tools.form(['艺术字变形', 'Text transform'], 'type', [
    field('preset', ['形态', 'Transform'], textWarpPreset, 'text', slideTextWarps),
  ], hasTextBody ? ({ preset }) => changeTextBox({ textWarp: { preset } })! : undefined, 'position');
  const lineSpacing = object(selectedParagraph?.lineSpacing);
  const bullet = object(selectedParagraph?.bullet);
  const currentNumbering = stringValue(bullet.type) || 'arabicPeriod';
  const numberingOptions: readonly OfficeOption[] = numberingStyles.some(([type]) => type === currentNumbering)
    ? numberingStyles : [[currentNumbering, [currentNumbering, currentNumbering]], ...numberingStyles];
  const decimal = (value: string | undefined) => value?.trim() ? Number(value) : NaN;
  const lengths = (id: string, label: Caption, value: unknown, fallback = 0) =>
    field(id, label, String(typeof value === 'number' ? value : fallback), 'number');
  const textInsets = tools.form(['文本框边距', 'Text box margins'], 'box', [
    lengths('topInset', ['上边距（pt）', 'Top (pt)'], textBoxProperties.topInset, 3.6),
    lengths('rightInset', ['右边距（pt）', 'Right (pt)'], textBoxProperties.rightInset, 7.2),
    lengths('bottomInset', ['下边距（pt）', 'Bottom (pt)'], textBoxProperties.bottomInset, 3.6),
    lengths('leftInset', ['左边距（pt）', 'Left (pt)'], textBoxProperties.leftInset, 7.2),
  ], hasTextBody ? values => changeTextBox(Object.fromEntries(Object.entries(values).map(([name, value]) => [name, decimal(value)])))! : undefined, 'position');
  const textIndent = tools.form(['段落缩进', 'Paragraph indent'], 'indent-increase', [
    lengths('marginLeft', ['左缩进（pt）', 'Left indent (pt)'], selectedParagraph?.marginLeft),
    lengths('indent', ['首行缩进（pt）', 'First-line indent (pt)'], selectedParagraph?.indent),
  ], hasTextBody ? values => changeParagraph({ marginLeft: decimal(values.marginLeft), indent: decimal(values.indent) })! : undefined, 'position');
  const paragraphSpacing = tools.form(['行距', 'Line spacing'], 'move-vertical', [
    field('kind', ['单位', 'Unit'], stringValue(lineSpacing.kind) || 'percent', 'text',
      [['percent', ['百分比', 'Percent']], ['points', ['磅', 'Points']]]),
    lengths('spacing', ['行距数值', 'Line spacing value'], lineSpacing.value, 100),
  ], hasTextBody ? values => changeParagraph({ lineSpacing: { kind: values.kind, value: decimal(values.spacing) } })! : undefined, 'position');
  const paragraphNumbering = tools.form(['编号', 'Numbering'], 'list-ordered', [
    field('style', ['编号样式', 'Numbering style'], currentNumbering, 'text', numberingOptions),
    field('startAt', ['起始编号（留空续编）', 'Start at (blank to continue)'],
      bullet.explicitStart === undefined ? '' : String(bullet.explicitStart), 'number'),
  ], hasTextBody ? values => changeParagraph({ bullet: { kind: 'number', type: values.style,
    ...(values.startAt?.trim() ? { startAt: decimal(values.startAt) } : {}) } })! : undefined, 'position');
  const paragraphBullets = tools.form(['项目符号', 'Bullets'], 'list', [
    field('glyph', ['符号字符', 'Bullet character'], bullet.kind === 'character' ? stringValue(bullet.character) : '•'),
  ], hasTextBody ? values => changeParagraph({ bullet: { kind: 'character', character: values.glyph } })! : undefined, 'position');
  const removeBullet = tools.command(['删除列表符号', 'Remove list markers'], 'list-x', changeParagraph({ bullet: { kind: 'none' } }), { compact: true });
  const verticalAlign = tools.select(['文字垂直对齐', 'Vertical text alignment'], stringValue(textBoxProperties.anchor) || 'top', textAnchors,
    hasTextBody ? anchor => runCommand(changeTextBox({ anchor })) : undefined);
  const textColumns = tools.form(['文本分栏', 'Text columns'], 'columns-2', [
    lengths('columns', ['栏数', 'Number of columns'], textBoxProperties.columns, 1),
    lengths('columnSpacing', ['栏距（pt）', 'Column spacing (pt)'], textBoxProperties.columnSpacing),
    field('order', ['栏顺序', 'Column order'], textBoxProperties.rightToLeftColumns === true ? 'rtl' : 'ltr', 'text',
      [['ltr', ['从左向右', 'Left to right']], ['rtl', ['从右向左', 'Right to left']]]),
  ], hasTextBody ? values => changeTextBox({ columns: decimal(values.columns), columnSpacing: decimal(values.columnSpacing),
    rightToLeftColumns: values.order === 'rtl' })! : undefined, 'position');
  const textDirection = tools.select(['文字方向', 'Text direction'], stringValue(textBoxProperties.vertical) || 'horizontal', textDirections,
    hasTextBody ? vertical => runCommand(changeTextBox({ vertical })) : undefined);
  const textAutofit = tools.select(['文字自适应', 'Text autofit'], stringValue(textBoxProperties.overflow) || 'none', textAutofits,
    hasTextBody ? overflow => runCommand(changeTextBox({ overflow })) : undefined);
  for (const control of [textInsets, textIndent, paragraphSpacing, paragraphNumbering, paragraphBullets, textColumns]) {
    control.classList.add('office-compact');
  }
  const shapeMenu = tools.menu(['形状', 'Shapes'], 'shapes', presets.map(([preset, caption]) => ({ label: tools.label(caption),
    run: () => canvas.draw({ kind: 'preset', preset }) })));
  shapeMenu.disabled = !slideId;
  shapeMenu.setAttribute('aria-pressed', String(canvas.drawing?.kind === 'preset'));
  const viewProperties = object(presentation.viewProperties);
  const guides = records(viewProperties.guides);
  const guideAxes: readonly OfficeOption[] = [['vertical', ['垂直','Vertical']], ['horizontal', ['水平','Horizontal']]];
  const editView = (next: Fields) => ({ kind: 'presentation.setViewProperties', showGuides: viewProperties.showGuides === true,
    snapToGrid: viewProperties.snapToGrid !== false, snapToObjects: viewProperties.snapToObjects === true,
    gridSpacing: viewProperties.gridSpacing ?? { width: 76200, height: 76200 }, guides, ...next });
  const guideLabel = (guide: Fields) => tools.label(guide.orientation === 'horizontal' ? ['水平','Horizontal'] : ['垂直','Vertical'])
    + ' · ' + String(numeric(guide.position) / 12700) + ' pt';
  const guideField = (position: unknown) => field('position', ['位置（pt）','Position (pt)'], String(numeric(position) / 12700), 'number');
  const guideAt = (orientation: unknown, value: string | undefined) => {
    if (!value?.trim() || !Number.isFinite(Number(value))) throw new Error(tools.label(['请输入参考线位置','Enter the guide position']));
    return { orientation, position: Math.round(Number(value) * 12700) };
  };
  const showChoice = showSelection.kind === 'customShow' ? 'show:' + stringValue(showSelection.id) : stringValue(showSelection.kind) || 'all';
  const showOptions: OfficeOption[] = [
    ['all', ['全部幻灯片', 'All slides']], ['range', ['指定页范围', 'Slide range']],
    ...customShows.map<OfficeOption>(item => ['show:' + stringValue(item.id), [stringValue(item.name), stringValue(item.name)]]),
  ];
  const showModes: OfficeOption[] = [
    ['present', ['演讲者放映', 'Presented by a speaker']], ['browse', ['窗口浏览', 'Browsed by an individual']], ['kiosk', ['展台放映', 'Browsed at a kiosk']],
  ];
  const onOff = (value: unknown) => value === false ? 'no' : 'yes';
  const showSlides = (source: string | undefined) => (source ?? '').split(/[,，]/u).map(value => {
    const page = value.trim();
    const target = /^[1-9]\d*$/u.test(page) ? slides[Number(page) - 1] : undefined;
    if (!target) throw new Error(tools.label(['页号超出幻灯片范围', 'Slide number is outside the presentation']) + ' · ' + page);
    return stringValue(target.id);
  });
  const slideLinkOptions = slides.map<OfficeOption>((item, position) => {
    const name = String(position + 1) + ' ' + stringValue(item.name ?? item.title);
    return [stringValue(item.id), [name, name]];
  });
  const clickAction = object(shape?.clickAction);
  const hoverAction = object(shape?.hoverAction);
  const size = object(presentation.slideSize);
  const width = numeric(size.width ?? presentation.width) || 12_192_000;
  const height = numeric(size.height ?? presentation.height) || 6_858_000;
  const bounds = { x: Math.round(width * .15), y: Math.round(height * .18), width: Math.round(width * .62), height: Math.round(height * .38) };
  const insert = (kind: string, extra: Fields = {}) => slideCommand(kind, { bounds, ...extra });
  const availableObjectBounds = () => {
    const margin = Math.round(height * .025);
    const occupied = records(slide?.elements).filter(shape => shape.hidden !== true).map(slideShapeBounds)
      .filter(box => box.width > 0 && box.height > 0 && box.y < height && box.y + box.height > 0)
      .sort((a,b) => a.y - b.y);
    let end = margin;
    let band = { y:end,height:0 };
    for (const box of [...occupied,{ y:height, height:0 }]) {
      const gap = box.y - end - margin;
      if (gap > band.height) band = { y:end,height:gap };
      end = Math.max(end,box.y + box.height + margin);
    }
    return band.height >= height * .08 ? { ...bounds,y:band.y,height:Math.min(bounds.height,band.height) } : bounds;
  };
  const availableLayouts = records(presentation.layouts);
  const masterPath = object(slide?.master).partPath;
  const blankLayout = availableLayouts.find(layout => layout.type === 'blank' && object(layout.master).partPath === masterPath)
    ?? availableLayouts.find(layout => layout.type === 'blank');
  const activeLayout = stringValue(object(slide?.layout).partPath);
  const selectLayout = (anchor: Anchor) => openSlideLayoutPicker(tools, anchor, presentation, availableLayouts,
    layoutPartPath => runCommand(slideCommand('setSlideLayout', { layoutPartPath })), { current: activeLayout });
  const changeLayout = tools.action(['版式', 'Layout'], 'layout-template', selectLayout, { disabled: !slideId || !availableLayouts.length });
  changeLayout.dataset.layoutPart = activeLayout;
  changeLayout.setAttribute('aria-haspopup', 'menu');
  const addSlide = tools.action(['新建幻灯片', 'New slide'], 'plus', anchor => openSlideLayoutPicker(tools, anchor, presentation,
    availableLayouts.filter(layout => layout.partPath !== blankLayout?.partPath),
    layoutPartPath => runCommand({ kind: 'presentation.addSlide', position: index + 1, ...(layoutPartPath ? { layoutPartPath } : {}) }),
    { blank: blankLayout ?? {}, fromFile: () => {
      const caption = ['选择源演示文稿', 'Choose source presentation'] as const;
      tools.app.form(anchor.getBoundingClientRect(), [
        { id: 'theme', label: tools.label(['主题', 'Theme']), options: [
          { value: 'destination', label: tools.label(['采用目标主题', 'Use destination theme']) },
          { value: 'source', label: tools.label(['保留源主题', 'Keep source theme']) },
        ] },
        { id: 'pages', label: tools.label(['页码（逗号分隔，留空为全部）', 'Slide numbers (comma separated, blank for all)']) },
      ], ({ theme, pages }) => {
        const numbers = pages?.trim().split(/\s*[,，]\s*/u) ?? [];
        const slideNumbers = pages?.trim() ? numbers.map(Number) : undefined;
        if (slideNumbers?.some(number => !Number.isSafeInteger(number) || number < 1)
          || new Set(slideNumbers).size !== (slideNumbers?.length ?? 0)) {
          throw new Error(tools.label(['请输入互不重复的正整数页码', 'Enter unique positive slide numbers']));
        }
        view.file(caption, anchor, ['pptx'], async ({ base64 }) => {
          await tools.dispatch({ kind: 'presentation.importSlides', position: index + 1, theme, slideNumbers, dataBase64: base64 });
          view.navigate(index + 2);
        });
      }, tools.label(['选择文稿', 'Choose presentation']));
    } }));
  addSlide.setAttribute('aria-haspopup', 'menu');
  const fontControls = () => [
    tools.select(['字体', 'Font family'], stringValue(firstFormat.resolvedFontFamily ?? firstFormat.fontFamily ?? firstFormat.typeface), typefaces, canFormat
      ? value => runCommand(formatText({ fontFamily: value })) : undefined),
    tools.select(['字号', 'Font size'], firstFormat.fontSize == null ? '' : String(firstFormat.fontSize), fontSizes, canFormat ? value => runCommand(formatText({ fontSize: Number(value) })) : undefined),
    tools.command(['加粗', 'Bold'], 'bold', formatText({ bold: !firstFormat.bold }), { pressed: Boolean(firstFormat.bold), compact: true }),
    tools.command(['斜体', 'Italic'], 'italic', formatText({ italic: !firstFormat.italic }), { pressed: Boolean(firstFormat.italic), compact: true }),
    tools.command(['下划线', 'Underline'], 'underline', formatText({ underline: firstFormat.underline && firstFormat.underline !== 'none' ? 'none' : 'single' }),
      { pressed: Boolean(firstFormat.underline && firstFormat.underline !== 'none'), compact: true }),
    tools.command(['删除线', 'Strikethrough'], 'strikethrough', formatText({ strike: firstFormat.strike && firstFormat.strike !== 'noStrike' ? 'noStrike' : 'sngStrike' }),
      { pressed: Boolean(firstFormat.strike && firstFormat.strike !== 'noStrike'), compact: true }),
    tools.command(['上标', 'Superscript'], 'superscript', formatText({ baseline: numeric(firstFormat.baseline) > 0 ? 0 : 30 }),
      { pressed: numeric(firstFormat.baseline) > 0, compact: true }),
    tools.command(['下标', 'Subscript'], 'subscript', formatText({ baseline: numeric(firstFormat.baseline) < 0 ? 0 : -25 }),
      { pressed: numeric(firstFormat.baseline) < 0, compact: true }),
    tools.color(['文字颜色', 'Font color'], solidColor(firstFormat.color), canFormat ? value => runCommand(formatText({ color: value })) : undefined, 'type'),
    tools.color(['文字高亮', 'Text highlight'], solidColor(firstFormat.highlight) || '#fff087',
      canFormat ? value => runCommand(formatText({ highlight: value })) : undefined, 'highlighter'),
  ] as const;
  const fonts = tools.font(...fontControls());
  const characterSpacing = tools.form(['字距', 'Character spacing'], 'move-horizontal',
    [field('spacing', ['字距（pt）', 'Character spacing (pt)'], String(numeric(firstFormat.spacing)), 'number')],
    canFormat ? values => formatText({ spacing: Number(values.spacing) })! : undefined, 'position');
  characterSpacing.classList.add('office-compact');
  fonts.firstElementChild?.append(characterSpacing);
  fonts.firstElementChild?.append(tools.command(['清除文字格式', 'Clear text formatting'], 'eraser',
    canFormat && range && range.end > range.start ? shapeCommand('clearTextFormatting', { range }) : undefined, { compact: true }));
  const currentTransition = object(slide?.transition);
  const transitionType = stringValue(currentTransition.type) || 'none';
  const optionsForTransition = transitions.some(([type]) => type === transitionType) ? transitions
    : [...transitions, [transitionType, [transitionType, transitionType]] as const];
  const transitionDirections = ['cover', 'pull'].includes(transitionType) ? [...transitionSides, ...transitionCorners]
    : ['push', 'wipe'].includes(transitionType) ? transitionSides
      : ['split', 'zoom'].includes(transitionType) ? [['in', ['向内', 'In']], ['out', ['向外', 'Out']]] as const
        : transitionType === 'strips' ? transitionCorners
          : ['blinds', 'checker', 'comb', 'randomBar'].includes(transitionType)
            ? [['horz', ['水平', 'Horizontal']], ['vert', ['垂直', 'Vertical']]] as const : [];
  const transitionCommand = (changes: Fields) => slideCommand('setSlideTransition', {
    patch: true, transition: changes,
  });
  const transitionSound = object(currentTransition.sound);
  const pickTransitionSound = (anchor: HTMLElement, loop: boolean) => view.file(
    ['选择切换声音', 'Choose transition sound'], anchor, ['wav'], data => tools.dispatch(
      slideCommand('setSlideTransitionSound', {
        action: { kind: 'start', name: data.name, mimeType: 'audio/wav', dataBase64: data.base64, loop },
      }),
    ),
  );
  const transitionSoundMenu: HTMLButtonElement = tools.menu(['切换声音', 'Transition sound'], 'volume-2', slideId ? [
    { label: tools.label(['选择 WAV 声音', 'Choose WAV sound']), run: () => pickTransitionSound(transitionSoundMenu, false) },
    { label: tools.label(['选择循环 WAV 声音', 'Choose looping WAV sound']), run: () => pickTransitionSound(transitionSoundMenu, true) },
    tools.item(['停止上一段声音', 'Stop the previous sound'], slideCommand('setSlideTransitionSound', { action: { kind: 'stop' } })),
    tools.item(['清除本页声音操作', 'Clear this slide’s sound action'], transitionSound.relationshipId || currentTransition.stopSound
      ? slideCommand('setSlideTransitionSound', { action: null }) : undefined),
  ] : []);
  const otherSlides = slides.filter(item => item.id !== slideId);
  const fileAction = (caption: Caption, glyph: string, extensions: string[], kind: string, extra: Fields = {}, available = Boolean(slideId)) => tools.action(caption, glyph,
    anchor => view.file(caption, anchor, extensions, data => tools.dispatch(insert(kind, { name: data.name, mimeType: data.mime, dataBase64: data.base64, ...extra }))), { disabled: !available });
  const pictureSlideImport = () => {
    const caption: Caption = ['图片逐页导入','Import pictures to separate slides'];
    return tools.action(caption,'images',() => view.files(caption,['png','jpg','jpeg','gif'],async images => {
      await tools.dispatch(slideCommand('importPictureSlides',{
        images:images.map(({ name,mime,base64 }) => ({ name,mimeType:mime,dataBase64:base64 })),
      }));
      view.navigate(index+2);
    }),{ disabled:!slideId });
  };
  const backgroundPicture = (mode: 'stretch' | 'tile') => {
    const caption: Caption = mode === 'stretch' ? ['图片填充', 'Picture fill'] : ['纹理填充', 'Texture fill'];
    return tools.action(caption, mode === 'tile' ? 'grid-3x3' : 'image-plus', anchor => view.file(caption, anchor, ['png', 'jpg', 'jpeg', 'gif'],
      data => tools.dispatch(slideCommand('setSlideBackgroundImage', { background: { mode, mimeType: data.mime, dataBase64: data.base64 } })!)),
    { disabled: !slideId });
  };
  const svgAction = (replace: boolean) => {
    const caption: Caption = replace ? ['替换矢量图形', 'Replace SVG graphic'] : ['矢量图形', 'SVG graphic'];
    return tools.action(caption, replace ? 'image-up' : 'shapes', anchor => view.file(caption, anchor, ['svg'], async ({ name, base64 }) => {
      const picture = await slideSvgFile(base64);
      await tools.dispatch(insert(replace ? 'replaceImage' : 'addImage', { name, ...picture, ...(replace ? { shapeId } : { fitImage: true }) }));
    }), { disabled: !slideId || (replace && !shapeId) });
  };
  const canFillShape = keys.length === 1 && Boolean(shapeId) && (shape?.type === 'shape' || shape?.type === 'group');
  const canOutlineShape = keys.length === 1 && Boolean(shapeId) && (shape?.type === 'shape' || shape?.type === 'connector');
  const authoredFill = object(shape?.fill);
  const shapeGradientStops = records(authoredFill.stops);
  const fillPattern: readonly OfficeOption[] = [
    ['ltHorz', ['水平细线', 'Light horizontal']], ['ltVert', ['垂直细线', 'Light vertical']],
    ['ltDnDiag', ['向下斜线', 'Downward diagonal']], ['ltUpDiag', ['向上斜线', 'Upward diagonal']],
    ['cross', ['交叉线', 'Cross']], ['diagCross', ['交叉斜线', 'Diagonal cross']],
    ['pct25', ['25% 网点', '25% halftone']], ['pct50', ['50% 网点', '50% halftone']],
    ['pct75', ['75% 网点', '75% halftone']],
  ];
  const objectEffects = records(shape?.effects);
  const objectEffect = (kind: 'setPictureEffect' | 'setShapeEffect', type: 'outerShdw' | 'softEdge' | 'glow' | 'reflection', caption: Caption, glyph: string) => {
    const before = objectEffects.find(item => item.type === type) ?? {};
    const fields = [field('mode',['效果状态','Effect state'],'apply','text',[
      ['apply',['应用','Apply']],['remove',['移除','Remove']],
    ]), lengths('radius',['半径（pt）','Radius (pt)'],before.radius,type === 'softEdge' ? 6 : type === 'reflection' ? 2 : 8)];
    if (type === 'outerShdw' || type === 'glow') {
      fields.push(field('color',['效果颜色','Effect color'],solidColor(before.color) || (type === 'glow' ? '#1BAA8C' : '#253A56'),'color'));
    }
    if (type !== 'softEdge') fields.push(lengths('opacity',['不透明度 (%)','Opacity (%)'],
      type === 'reflection' ? before.startOpacity : typeof before.transparency === 'number' ? 100-before.transparency : undefined,
      type === 'reflection' ? 45 : 70));
    if (type === 'outerShdw' || type === 'reflection') fields.push(lengths('distance',['距离（pt）','Distance (pt)'],before.distance,6));
    if (type === 'outerShdw') fields.push(lengths('direction',['方向（°）','Direction (°)'],before.direction,45));
    if (type === 'reflection') fields.push(lengths('extent',['倒影范围 (%)','Reflection reach (%)'],before.endPosition,55));
    const editable = keys.length === 1 && !object(shape?.locks).noSelect
      && (kind === 'setPictureEffect' ? shape?.canEditPictureEffects === true : shape?.canEditShapeEffects === true);
    return tools.form(caption,glyph,fields,editable ? values =>
      shapeCommand(kind,{ effect:type,settings:values.mode === 'remove' ? null :
        Object.fromEntries(Object.entries(values).filter(([name]) => name !== 'mode')
          .map(([name,value]) => [name,name === 'color' ? value : decimal(value)])) })! : undefined,'position');
  };
  const shapePictureFill = () => {
    const allowed = canFillShape && shape?.type === 'shape' && !object(shape?.locks).noSelect;
    const control = tools.action(['形状图片填充','Shape picture fill'],'image-plus',anchor => tools.app.popups.menu(anchor,
      (['stretch','tile'] as const).map(mode => {
        const caption: Caption = mode === 'stretch' ? ['选择图片并拉伸','Choose and stretch picture'] : ['选择图片并平铺','Choose and tile picture'];
        return { label:tools.label(caption),icon:mode === 'stretch' ? 'image-plus' : 'grid-3x3',
          run:() => view.file(caption,anchor,['png','jpg','jpeg','gif'],data => tools.dispatch(shapeCommand('setShapePictureFill',
            { fill:{ mode,mimeType:data.mime,dataBase64:data.base64 } })!)),
        };
      })),{ disabled:!allowed });
    control.setAttribute('aria-haspopup','menu');
    return control;
  };
  const shapeColors = () => [
    tools.color(['形状填充', 'Shape fill'], solidColor(shape?.fill), canFillShape ? value => runCommand(patchShape({ fill: { color: value } })) : undefined),
    tools.color(['形状轮廓', 'Shape outline'], solidColor(object(shape?.line).color), canOutlineShape ? value => runCommand(patchShape({ line: { color: value } })) : undefined, 'pen-line'),
  ];
  const objectStyle = () => tools.group(['形状样式', 'Shape styles'], tools.rows(shapeColors(), [
    tools.form(['渐变填充', 'Gradient fill'], 'palette', [
      field('startColor', ['起始颜色', 'Start color'], solidColor(shapeGradientStops[0] ?? authoredFill), 'color'),
      field('endColor', ['结束颜色', 'End color'], solidColor(shapeGradientStops.at(-1) ?? '#ffffff'), 'color'),
      ...(authoredFill.path ? [] : [lengths('angle', ['渐变角度', 'Gradient angle'], authoredFill.angle)]),
    ], canFillShape ? values => patchShape({ fill: {
      ...(authoredFill.kind === 'gradient' ? authoredFill : {}),
      kind: 'gradient', ...(authoredFill.path ? {} : { angle: decimal(values.angle) }),
      rotateWithShape: authoredFill.rotateWithShape !== false,
      stops: [
        { position: 0, ...shapeGradientStops[0], color: values.startColor },
        ...shapeGradientStops.slice(1, -1),
        { position: 100, ...shapeGradientStops.at(-1), color: values.endColor },
      ],
    } })! : undefined, 'position'),
    tools.form(['图案填充', 'Pattern fill'], 'grid', [
      field('preset', ['图案', 'Pattern'], fillPattern.find(([preset]) => preset === authoredFill.preset)?.[0] ?? 'ltDnDiag', 'text', fillPattern),
      field('foreground', ['前景色', 'Foreground'], solidColor(authoredFill.foreground ?? authoredFill), 'color'),
      field('background', ['背景色', 'Background'], solidColor(authoredFill.background ?? '#ffffff'), 'color'),
    ], canFillShape ? values => patchShape({ fill: { kind: 'pattern', preset: values.preset,
      foreground: { ...object(authoredFill.foreground), color: values.foreground },
      background: { ...object(authoredFill.background), color: values.background },
    } })! : undefined, 'position'),
    shapePictureFill(),
    tools.command(['无填充', 'No fill'], 'ban', canFillShape ? patchShape({ fill: null }) : undefined),
  ]));

  const sections = records(presentation.sections);
  const explicitSection = sections.findIndex(section => section.id === target.sectionId);
  const sectionIndex = explicitSection >= 0 ? explicitSection
    : sections.findIndex(section => Array.isArray(section.slideIds) && section.slideIds.includes(slideId));
  const selectedSection = sections[sectionIndex];
  const sectionId = stringValue(selectedSection?.id);
  const previousSectionId = stringValue(sections[sectionIndex - 1]?.id);
  const nextSectionId = sectionIndex >= 0 ? stringValue(sections[sectionIndex + 1]?.id) : '';
  const sectionSettings = tools.action(['管理分节', 'Manage section'], 'panels-top-left', anchor => tools.app.popups.menu(anchor, [
    { label: tools.label(['重命名分节', 'Rename section']), disabled: !sectionId, icon: 'pencil',
      run: () => tools.app.form(anchor, [{ id: 'name', label: tools.label(['节名称', 'Section name']), value: stringValue(selectedSection?.name) }],
        values => tools.dispatch({ kind: 'presentation.updateSection', sectionId, name: values.name?.trim() })) },
    tools.item(['分节上移', 'Move section earlier'], previousSectionId ? { kind: 'presentation.moveSection', sectionId, position: sectionIndex - 1 } : undefined),
    tools.item(['分节下移', 'Move section later'], nextSectionId ? { kind: 'presentation.moveSection', sectionId, position: sectionIndex + 1 } : undefined),
    tools.item(['合并到上一节', 'Merge into the previous section'], previousSectionId
      ? { kind: 'presentation.mergeSections', sectionId, targetSectionId: previousSectionId } : undefined),
    tools.item(['合并到下一节', 'Merge into the next section'], nextSectionId
      ? { kind: 'presentation.mergeSections', sectionId, targetSectionId: nextSectionId } : undefined),
    tools.item(['删除空分节', 'Delete empty section'], sectionId && Array.isArray(selectedSection?.slideIds) && !selectedSection.slideIds.length
      ? { kind: 'presentation.deleteSection', sectionId } : undefined),
  ]), { disabled: !sectionId });
  sectionSettings.setAttribute('aria-haspopup', 'menu');

  const canVisualCrop = keys.length === 1 && shape?.type === 'image' && !object(shape.locks).noCrop
    && Boolean(slidePictureResources(shape).resource);
  const visualCrop = () => tools.action(['在画布上裁剪', 'Crop on canvas'], 'crop', canvas.crop, { disabled: !canVisualCrop, compact: true });
  const textSelected = !!range && range.end > range.start && Boolean(canFormat);
  const groupItem = () => tools.item(['组合', 'Group'], groupShapes, 'group');
  const ungroupItem = () => tools.item(['取消组合', 'Ungroup'], ungroupShape, 'ungroup');
  const canDelete = keys.length && !target.shapes.some(item => object(item.locks).noSelect);
  const deletion = slideSelectionRoots(records(slide?.elements), keys.map(String)).map(shapeId => slideCommand('deleteShape', { shapeId }));
  const deleteSelection = canDelete ? deletion.length > 1 ? { kind: 'document.batch', commands: deletion } : deletion[0] : undefined;
  const textMenu: MenuAction[] = [
    { ...tools.item(['加粗', 'Bold'], formatText({ bold: !firstFormat.bold }), 'bold'), checked: Boolean(firstFormat.bold) },
    { ...tools.item(['斜体', 'Italic'], formatText({ italic: !firstFormat.italic }), 'italic'), checked: Boolean(firstFormat.italic) },
    tools.item(['清除文字格式', 'Clear text formatting'], textSelected ? shapeCommand('clearTextFormatting', { range }) : undefined, 'eraser'),
  ];
  let tableContext: MenuAction[] = [];
  canvas.context({
    toolbar: () => {
      if (!keys.length) return;
      const panel = element('div', 'office-slide-quick-tools');
      panel.setAttribute('role', 'toolbar');
      panel.setAttribute('aria-label', tools.label(textSelected
        ? ['幻灯片选区格式栏', 'Slide text formatting'] : ['幻灯片对象快捷工具', 'Slide object tools']));
      if (textSelected) {
        const [, , bold, italic, underline] = fontControls();
        panel.append(
          tools.menu(['字体', 'Font family'], 'type', typefaces.map(([font, caption]) => ({
            ...tools.item(caption, formatText({ fontFamily: font })),
            checked: font === (firstFormat.fontFamily ?? firstFormat.typeface ?? firstFormat.resolvedFontFamily),
          })), true, 'position'),
          tools.menu(['字号', 'Font size'], 'a-large-small', fontSizes.map(([size, caption]) => ({
            ...tools.item(caption, formatText({ fontSize: Number(size) })), checked: Number(size) === firstFormat.fontSize,
          })), true, 'position'), bold, italic, underline,
          tools.action(['文字颜色', 'Font color'], 'palette', anchor => tools.app.form(anchor.getBoundingClientRect(),
            [{ id: 'color', label: tools.label(['颜色', 'Color']), type: 'color', value: solidColor(firstFormat.color) || '#222222' }],
            values => tools.dispatch(formatText({ color: values.color })!)), { compact: true }));

      } else {
        const colors = shapeColors();
        panel.append(...colors.filter(control => !control.querySelector('input')?.disabled));
        if (canVisualCrop) panel.append(visualCrop());
        if (keys.length > 1) panel.append(
          tools.menu(['对齐对象', 'Align objects'], 'align-horizontal-space-between', alignment(), true, 'position'),
          tools.command(['组合', 'Group'], 'group', groupShapes, { compact: true }));
        else panel.append(tools.menu(['图层顺序', 'Layer order'], 'layers', layerOrder(), true, 'position'));
        panel.append(tools.action(['设置对象格式', 'Format object'], 'sliders-horizontal', canvas.formatObject, { compact: true }));
      }
      for (const button of panel.querySelectorAll('button')) button.title = button.getAttribute('aria-label') ?? '';
      panel.addEventListener('mousedown', event => {
        if (event.target instanceof Element && event.target.closest('button')) event.preventDefault();
      });
      return panel;
    },
    menu: (anchor, textOnly = false) => {
      if (textOnly) return textSelected ? textMenu : [];
      if (!keys.length) return [
        { label: tools.label(['粘贴', 'Paste']), icon: 'clipboard-paste', disabled: !clipboard.canPaste, run: () => tools.app.act(clipboard.paste) },
        tools.item(['新建幻灯片', 'New slide'], { kind: 'presentation.addSlide', position: index + 1 }, 'plus'),
        { label: tools.label(['版式', 'Layout']), icon: 'layout-template', disabled: !availableLayouts.length, run: () => selectLayout(anchor) },
        { label: tools.label(['设置背景格式', 'Format background']), icon: 'palette', run: () => tools.app.form(anchor,
          [{ id: 'color', label: tools.label(['背景颜色', 'Background color']), type: 'color', value: solidColor(backgroundFill) || '#ffffff' }],
          values => tools.dispatch(slideCommand('setSlideBackground', { background: { color: values.color } }))) },
      ];
      const submenu = (caption: Caption, icon: string, children: MenuAction[]): MenuAction => ({
        label: tools.label(caption), icon, children, disabled: children.every(item => item.disabled), run: () => {},
      });
      return [
        { label: tools.label(['剪切', 'Cut']), icon: 'scissors', disabled: !canDelete, run: () => tools.app.act(clipboard.cut) },
        { label: tools.label(['复制', 'Copy']), icon: 'copy', run: () => tools.app.act(clipboard.copy) },
        { label: tools.label(['粘贴', 'Paste']), icon: 'clipboard-paste', disabled: !clipboard.canPaste, run: () => tools.app.act(clipboard.paste) },
        ...(hasTextBody ? [{ label: tools.label(['编辑文字', 'Edit text']), icon: 'type', separated: true, run: canvas.editText }] : []),
        ...(canVisualCrop ? [{ label: tools.label(['在画布上裁剪', 'Crop on canvas']), icon: 'crop', separated: true, run: canvas.crop }] : []),
        ...(shape?.type === 'chart' && keys.length === 1 && shape.editableData ? [{
          label: tools.label(['编辑图表数据', 'Edit chart data']), icon: 'chart-column-increasing',
          run: () => openSlideChartData(tools, anchor, shape, values => tools.dispatch(shapeCommand('setChartData', values)!)),
        }] : []),
        ...tableContext,
        submenu(['图层顺序', 'Layer order'], 'layers', layerOrder()),
        ...(keys.length > 1 ? [submenu(['对齐对象', 'Align objects'], 'align-horizontal-space-between', alignment()), groupItem()] : []),
        ...(ungroupShape ? [ungroupItem()] : []),
        { label: tools.label(['设置对象格式', 'Format object']), icon: 'sliders-horizontal', run: canvas.formatObject },
        { ...tools.item(['删除对象', 'Delete object'], deleteSelection, 'trash-2'), danger: true },
      ];
    },
  });
  const tabs = [
    tools.tab('home', ['开始', 'Home'],
      tools.group(['剪贴板', 'Clipboard'],
        tools.primary(tools.action(['粘贴', 'Paste'], 'clipboard-paste', () => tools.app.act(clipboard.paste), { disabled: !slideId || !clipboard.canPaste })),
        tools.rows([tools.action(['复制', 'Copy'], 'copy', () => tools.app.act(clipboard.copy), { disabled: !keys.length })], [
          tools.action(['格式刷', 'Format Painter'], 'paintbrush', () => canvas.brush('format'), {
            disabled: canvas.activeBrush !== 'format' && (keys.length !== 1 || ['chart', 'table'].includes(stringValue(shape?.type))),
            pressed: canvas.activeBrush === 'format',
          }),
        ])),
      tools.group(['幻灯片', 'Slides'], tools.primary(addSlide), tools.rows([
        changeLayout,
        currentSlideAction(['复制幻灯片', 'Duplicate slide'], 'copy', 'duplicateSlide', !slideId, true),
        currentSlideAction(['删除幻灯片', 'Delete slide'], 'trash-2', 'deleteSlide', !slideId || slides.length <= 1, true),
      ], [
        tools.command(['上移', 'Move earlier'], 'arrow-up', index > 0 ? slideCommand('moveSlide', { position: index - 1 }) : undefined, { compact: true }),
        tools.command(['下移', 'Move later'], 'arrow-down', index >= 0 && index < slides.length - 1 ? slideCommand('moveSlide', { position: index + 1 }) : undefined, { compact: true }),
        tools.command(slide?.hidden ? ['取消隐藏幻灯片', 'Unhide slide'] : ['隐藏幻灯片', 'Hide slide'],
          slide?.hidden ? 'eye' : 'eye-off', slideId ? slideCommand('setSlideHidden', { hidden: !slide?.hidden }) : undefined, { compact: true }),
        tools.command(['重置占位符位置', 'Reset placeholder positions'], 'rotate-ccw', slideId && object(slide?.layout).partPath
          ? slideCommand('resetSlidePlaceholders') : undefined, { compact: true }),
      ])),
      tools.group(['分节', 'Sections'], tools.rows([
        tools.form(['新建分节', 'Add section'], 'panels-top-left', [field('name', ['节名称', 'Section name'])], slideId
          ? values => ({ kind: 'presentation.addSection', name: values.name?.trim(), startSlideId: slideId }) : undefined),
      ], [sectionSettings])),
      tools.group(['字体', 'Font'], fonts),
      tools.group(['段落', 'Paragraph'], tools.rows([
        ...alignments.map(([id, caption, icon]) => tools.command(caption, icon,
          changeParagraph({ alignment: id }), { compact: true, pressed: selectedParagraph?.alignment === id })),
        textIndent, paragraphSpacing,
      ], [paragraphNumbering, paragraphBullets, removeBullet])),
      tools.group(['文本框', 'Text box'], tools.rows([textInsets, textColumns, verticalAlign], [textDirection, textAutofit])),
      objectStyle(),
      arrangement(),
      tools.group(['编辑', 'Editing'], tools.action(['查找', 'Find'], 'search', () => view.search()),
        tools.form(['替换文字', 'Replace text'], 'replace', [field('search', ['查找', 'Find']), field('replacement', ['替换为', 'Replace with'])], values => ({ kind: 'presentation.replaceText', ...values })))),
    tools.tab('insert', ['插入', 'Insert'],
      tools.group(['二维码', 'QR code'], tools.action(['插入二维码', 'Insert QR code'], 'qr-code', canvas.insertQr, { disabled: !slideId })),
      tools.group(['图示', 'SmartArt'],
        tools.command(['将列表转换为图示', 'Convert list to SmartArt'], 'chart-no-axes-combined',
          canConvertList ? slideCommand('convertListToDiagram', { shapeId: stringValue(shape?.id) }) : undefined),
        tools.command(['将带说明的图片转换为图示', 'Convert captioned pictures to SmartArt'], 'images',
          canConvertPictures ? slideCommand('convertPicturesToDiagram', { shapeIds: target.shapes.map(item => stringValue(item.id)) }) : undefined)),
      tools.group(['页脚', 'Footer'],
        tools.command(['幻灯片页码', 'Slide number'], 'hash', slideId ? slideCommand('setSlideFooter', { showNumber: !pageNumber }) : undefined,
          { pressed: pageNumber }),
        tools.form(['设置页脚', 'Set footer'], 'panel-bottom', [field('footer', ['页脚文字', 'Footer text'], stringValue(footer?.text))],
          slideId ? values => slideCommand('setSlideFooter', { footer: values.footer?.trim() || null })! : undefined)),
      tools.group(['幻灯片', 'Slides'],
        tools.command(['新建幻灯片', 'New slide'], 'plus', { kind: 'presentation.addSlide', position: index + 1 }),
        currentSlideAction(['复制幻灯片', 'Duplicate slide'], 'copy', 'duplicateSlide', !slideId)),
      tools.group(['文字与形状', 'Text and shapes'], tools.action(['文本框', 'Text box'], 'type', () => canvas.draw({ kind: 'textBox' }),
        { disabled: !slideId, pressed: canvas.drawing?.kind === 'textBox' }),
      shapeMenu,
      tools.form(['插入艺术字', 'Insert WordArt'], 'type', [
        field('text', ['艺术字正文', 'WordArt text']),
        field('preset', ['形态', 'Transform'], 'textArchUp', 'text', slideTextWarps),
        field('color', ['文字颜色', 'Text color'], '#25729a', 'color'),
      ], slideId ? values => insert('addTextShape', {
        name: tools.label(['艺术字', 'WordArt']), bounds: availableObjectBounds(), textWarp: { preset: values.preset },
        paragraphs: [{ runs: [{ text: values.text, fontSize: 42, fontFamily: 'Arial', bold: true, color: values.color }] }],
      }) : undefined),
      tools.action(['连接线', 'Connector'], 'minus', () => canvas.draw({ kind: 'connector' }),
        { disabled: !slideId, pressed: canvas.drawing?.kind === 'connector' }),
      tools.form(['插入公式', 'Insert equation'], 'sigma', [field('formula', ['公式（UnicodeMath）', 'Equation (UnicodeMath)'], 'x^2/2')],
        slideId ? values => slideCommand('insertMath', { text: values.formula, bounds: availableObjectBounds() }) : undefined),
      tools.form(['符号', 'Symbol'], 'omega', [field('symbol', ['符号字符', 'Symbol character'], 'Ω')],
        hasTextBody && !hasMath ? values => insertTextToken('symbol', values.symbol ?? '')! : undefined, 'position'),
      tools.action(['日期字段', 'Date field'], 'calendar-days', () => {
        const today = new Intl.DateTimeFormat('en-US', { year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
        runCommand(insertTextToken('date', today));
      }, { disabled: !hasTextBody || hasMath }),
      tools.form(['文字超链接', 'Text hyperlink'], 'link', [field('href', ['网址', 'Address'], 'https://')], canText
        ? values => patchText({ href: values.href })! : undefined)),
      tools.group(['表格与图表', 'Tables and charts'], tools.action(['表格', 'Table'], 'table-2',
        anchor => openSlideTablePicker(tools, anchor, (rows, columns) => tools.dispatch(insert('addTable', { rows, columns }))),
        { disabled: !slideId }),
      tools.form(['图表', 'Chart'], 'chart-column', [field('kind', ['类型', 'Type'], 'bar', 'text', [['bar', ['柱状图', 'Column']], ['line', ['折线图', 'Line']], ['pie', ['饼图', 'Pie']]]),
        field('title', ['标题', 'Title']), field('seriesName', ['系列名称', 'Series name']),
        field('categories', ['类目（逗号分隔）', 'Categories (comma-separated)'], 'A,B,C'), field('values', ['数值（逗号分隔）', 'Values (comma-separated)'], '1,2,3')],
      slideId ? values => insert('addChart', { chartType: values.kind, title: values.title,
        series: [{ name: values.seriesName || values.title || 'Series 1', categories: values.categories?.split(','), values: values.values?.split(',').map(Number) }] }) : undefined)),
      tools.group(['媒体', 'Media'], fileAction(['图片', 'Picture'], 'image-plus', ['png', 'jpg', 'jpeg', 'gif'], 'addImage', { fitImage: true }), pictureSlideImport(), svgAction(false),
        tools.action(['幻灯片截图', 'Slide screenshot'], 'scan', () => tools.app.act(canvas.capture), { disabled: !slideId }),
        fileAction(['视频', 'Video'], 'video', ['mp4', 'webm'], 'addVideo'), fileAction(['音频', 'Audio'], 'audio-lines', ['mp3', 'wav', 'm4a'], 'addAudio')),
      tools.group(['对象', 'Objects'], tools.action(['插入附件', 'Insert attachment'], 'paperclip', anchor =>
        view.file(['插入附件', 'Insert attachment'], anchor, [], data => tools.dispatch(slideCommand('addAttachment', {
          bounds: availableObjectBounds(), fileName: data.name, base64: data.base64, previewBase64: attachmentThumbnail(data.name),
        }))), { disabled: !slideId }))),
    tools.tab('design', ['设计', 'Design'],
      tools.group(['主题', 'Theme'], tools.form(['切换演示文稿主题', 'Change presentation theme'], 'palette', [
        field('theme', ['主题', 'Theme'], stringValue(masterTheme.partPath) || themeOptions[0]?.[0], 'text', themeOptions),
      ], themeOptions.length ? ({ theme }) => ({ kind: 'presentation.setPresentationTheme', themePartPath: theme }) : undefined),
      tools.form(['更换母版配色', 'Change master palette'], 'swatch-book', paletteFields,
        masterPartPath && paletteFields.length ? values => ({
          kind: 'presentation.setSlideMasterPalette', masterPartPath,
          colors: Object.fromEntries(Object.entries(values).filter(([role, color]) => color.toUpperCase() !== stringValue(palette[role]).toUpperCase())),
        }) : undefined),
      tools.form(['替换全稿字体', 'Replace presentation fonts'], 'type', [
        field('from', ['原字体', 'Find font'], stringValue(object(masterTheme.fonts).minorLatin)),
        field('to', ['新字体', 'Replace with font']),
      ], slides.length ? ({ from, to }) => ({ kind: 'presentation.replacePresentationFonts', from, to }) : undefined)),
      tools.group(['幻灯片大小', 'Slide size'], tools.menu(['宽高比', 'Aspect ratio'], 'ratio', [
        tools.item(['宽屏 16:9', 'Widescreen 16:9'], { kind: 'presentation.setSlideSize', width: 12_192_000, height: 6_858_000, type: 'screen16x9' }),
        tools.item(['标准 4:3', 'Standard 4:3'], { kind: 'presentation.setSlideSize', width: 9_144_000, height: 6_858_000, type: 'screen4x3' }),
      ]), tools.form(['自定义尺寸', 'Custom size'], 'ruler', [field('width', ['宽（英寸）', 'Width (in)'], String(width / 914400), 'number'),
        field('height', ['高（英寸）', 'Height (in)'], String(height / 914400), 'number')], values => ({ kind: 'presentation.setSlideSize', width: Math.round(Number(values.width) * 914400), height: Math.round(Number(values.height) * 914400) }))),
      tools.group(['背景', 'Background'], tools.color(['背景颜色', 'Background color'], solidColor(backgroundFill), slideId ? value => runCommand(slideCommand('setSlideBackground', { background: { color: value } })) : undefined),
        tools.form(['渐变背景', 'Gradient background'], 'palette', [
          field('start', ['起始颜色', 'Start color'], gradientStart, 'color'),
          field('end', ['结束颜色', 'End color'], gradientEnd, 'color'),
          field('angle', ['角度（度）', 'Angle (degrees)'], String(backgroundFill.angle ?? 0), 'number'),
        ], slideId ? values => slideCommand('setSlideBackground', { background: {
          kind: 'gradient', angle: Number(values.angle),
          stops: [
            { position: gradientStops[0]?.position ?? 0, transparency: gradientStops[0]?.transparency, color: values.start },
            ...gradientStops.slice(1, -1).map(({ position, transparency, color }) => ({ position, transparency, color })),
            { position: gradientStops.at(-1)?.position ?? 100, transparency: gradientStops.at(-1)?.transparency, color: values.end },
          ],
        } }) : undefined),
        tools.form(['图案填充', 'Pattern fill'], 'grid-2x2', [
          field('preset', ['图案', 'Pattern'], pattern, 'text', patternOptions),
          field('foreground', ['前景色', 'Foreground'], solidColor(backgroundFill.foreground) || '#244B5C', 'color'),
          field('background', ['背景色', 'Background'], solidColor(backgroundFill.background) || '#EEF5F1', 'color'),
        ], slideId ? values => slideCommand('setSlideBackground', { background: {
          kind: 'pattern', preset: values.preset, foreground: { color: values.foreground }, background: { color: values.background },
        } })! : undefined),
        tools.command(['恢复版式背景', 'Use layout background'], 'rotate-ccw', slideId ? slideCommand('setSlideBackground', { background: null }) : undefined)),
      tools.group(['背景图片', 'Background picture'], backgroundPicture('stretch'), backgroundPicture('tile'),
        tools.form(['调整纹理平铺', 'Adjust texture tiling'], 'grid-3x3', [
          field('scaleX', ['水平比例（%）', 'Horizontal scale (%)'], String(backgroundTile.scaleX ?? 100), 'number'),
          field('scaleY', ['垂直比例（%）', 'Vertical scale (%)'], String(backgroundTile.scaleY ?? 100), 'number'),
          field('offsetX', ['水平偏移（pt）', 'Horizontal offset (pt)'], String(numeric(backgroundTile.offsetX) / 12700), 'number'),
          field('offsetY', ['垂直偏移（pt）', 'Vertical offset (pt)'], String(numeric(backgroundTile.offsetY) / 12700), 'number'),
          field('alignment', ['对齐方式', 'Alignment'], stringValue(backgroundTile.alignment) || 'tl', 'text', tileAnchorOptions),
          field('flip', ['交替翻转', 'Alternate flipping'], stringValue(backgroundTile.flip) || 'none', 'text', tileFlipOptions),
        ], slideId && ownBackground.kind === 'image' ? values => slideCommand('setSlideBackgroundImage', { background: {
          mode: 'tile', tile: { scaleX: Number(values.scaleX), scaleY: Number(values.scaleY),
            offsetX: Math.round(Number(values.offsetX) * 12700), offsetY: Math.round(Number(values.offsetY) * 12700),
            alignment: values.alignment, flip: values.flip },
        } })! : undefined),
        tools.command(['移除背景图片', 'Remove background picture'], 'image-off',
          slideId && ownBackground.kind === 'image' ? slideCommand('setSlideBackgroundImage', { background: null }) : undefined),
        tools.action(['保存背景为图像', 'Save background as image'], 'download', () => tools.app.act(canvas.exportBackground),
          { disabled: !slideId || (backgroundFill.kind === 'image' && !backgroundFill.resourceId) }))),
    tools.tab('transition', ['切换', 'Transitions'],
      tools.group(['切换效果', 'Effects'],
        tools.select(['切换效果', 'Transition effect'], transitionType, optionsForTransition, slideId
          ? type => runCommand(transitionCommand({ type, direction: null, orientation: null,
            throughBlack: null, spokes: null, morphOption: null })) : undefined),
        transitionDirections.length ? tools.select(['切换方向', 'Transition direction'], stringValue(currentTransition.direction),
          [['', ['默认方向', 'Default direction']], ...transitionDirections],
          slideId ? direction => runCommand(transitionCommand({ direction: direction || null })) : undefined) : undefined,
        transitionType === 'morph' ? tools.select(['平滑匹配方式', 'Morph matching'],
          stringValue(currentTransition.morphOption) || 'byObject', morphMatching,
          slideId ? morphOption => runCommand(transitionCommand({ morphOption })) : undefined) : undefined,
        tools.action(['预览切换', 'Preview transition'], 'play', canvas.previewTransition,
          { disabled: !slideId || transitionType === 'none' }),
        transitionSoundMenu),
      tools.group(['计时', 'Timing'], tools.form(['效果和计时', 'Effect and timing'], 'timer', [
        field('speed', ['速度', 'Speed'], stringValue(currentTransition.speed) || 'fast', 'text', speeds),
        field('duration', ['持续（毫秒）', 'Duration (ms)'], stringValue(currentTransition.durationMs), 'number'),
        field('click', ['单击换页', 'Advance on click'], onOff(currentTransition.advanceOnClick), 'text', binary),
        field('after', ['自动换页（毫秒）', 'Advance after (ms)'], stringValue(currentTransition.advanceAfterMs), 'number'),
      ], slideId ? values => transitionCommand({
        speed: values.speed, advanceOnClick: values.click === 'yes',
        durationMs: values.duration === '' ? null : Number(values.duration),
        advanceAfterMs: values.after === '' ? null : Number(values.after),
      }) : undefined),
      tools.form(['应用到指定页', 'Apply to selected slides'], 'layers', [
        field('target', ['目标幻灯片', 'Target slides'], '*', 'text', [
          ['*', ['所有其他幻灯片', 'All other slides']],
          ...otherSlides.map(item => [stringValue(item.id),
            [`第 ${slides.indexOf(item) + 1} 页`, `Slide ${slides.indexOf(item) + 1}`]] as const),
        ]),
      ], slideId && otherSlides.length ? values => ({
        kind: 'presentation.applySlideTransition', sourceSlideId: slideId,
        targetSlideIds: values.target === '*' ? otherSlides.map(item => item.id) : [values.target],
      }) : undefined))),
    tools.tab('draw', ['绘图', 'Draw'], tools.group(['墨迹', 'Ink'],
      tools.action(['墨迹笔', 'Ink pen'], 'pen-line', () => canvas.draw({ kind: 'ink' }), { disabled: !slideId, pressed: canvas.drawing?.kind === 'ink' }),
      tools.action(['墨迹橡皮擦', 'Ink eraser'], 'eraser', () => canvas.draw({ kind: 'inkEraser' }), { disabled: !slideId, pressed: canvas.drawing?.kind === 'inkEraser' }))),
    tools.tab('animation', ['动画', 'Animations'],
      tools.group(['对象动画', 'Object animation'], tools.form(['添加动画', 'Add animation'], 'sparkles', [
        field('preset', ['效果', 'Effect'], 'appear', 'text', animationPresets),
        field('trigger', ['开始', 'Start'], 'onClick', 'text', animationStarts), field('delay', ['延迟（毫秒）', 'Delay (ms)'], '0', 'number'),
        field('duration', ['持续（毫秒）', 'Duration (ms)'], '500', 'number'),
      ], shapeId ? values => shapeCommand('addAnimation', { preset: values.preset, trigger: values.trigger, delayMs: Number(values.delay), durationMs: Number(values.duration) })! : undefined),
      tools.action(['动画刷', 'Animation Painter'], 'paintbrush', () => canvas.brush('animation'), {
        disabled: canvas.activeBrush !== 'animation' && (keys.length !== 1 || !records(slide?.animations).some(effect => effect.targetShapeId === shapeId
          && !effect.mediaBookmarkTrigger && (!effect.triggerShapeId || effect.triggerShapeId === shapeId))),
        pressed: canvas.activeBrush === 'animation',
      }),
      tools.form(['删除动画', 'Remove animation'], 'trash-2', [field('id', ['动画', 'Animation'], '', 'text', records(slide?.animations).map(animation => {
        const id = stringValue(animation.id); const name = stringValue(animation.effect ?? animation.preset ?? id); return [id, [name, name]];
      }))], records(slide?.animations).length ? values => slideCommand('removeAnimation', { animationId: values.id }) : undefined),
      tools.action(['动画窗格', 'Animation pane'], 'list-ordered', () => inspect('animation'), { disabled: !slideId }),
      tools.action(['查看时间轴', 'Inspect timeline'], 'list-tree', canvas.inspectTiming, { disabled: !slideId }),
      ...officeViewTools(view, ['properties']))),
    tools.tab('show', ['放映', 'Slide show'], tools.group(['开始放映', 'Start show'],
      tools.action(['从头放映', 'From beginning'], 'play', () => present('beginning'), { disabled: !slides.length }),
      tools.action(['从当前页放映', 'From current slide'], 'presentation', () => present('current'), { disabled: !slideId }),
      tools.action(['演讲者视图', 'Presenter view'], 'monitor', canvas.presentOnDisplay, { disabled: !slides.length || !window.mokrew?.presentationDisplays }),
      tools.action(['保留放映墨迹', 'Keep slideshow ink'], 'pen-line', canvas.toggleKeepInk, { disabled: !slideId, pressed: canvas.keepInk }),
      tools.menu(['放映指定方案', 'Play custom show'], 'list-video', customShows.map(show => ({
        label: stringValue(show.name), run: () => present(Array.isArray(show.slideIds) ? show.slideIds.map(stringValue) : []),
      })))),
      tools.group(['设置', 'Set up'], tools.action(['排练计时', 'Rehearse timings'], 'timer', canvas.rehearse, { disabled: !slides.length }),
      tools.form(['设置放映', 'Set up show'], 'settings-2', [
        field('selection', ['放映范围', 'Show slides'], showChoice, 'text', showOptions),
        field('start', ['起始页', 'From slide'], String(numeric(showSelection.start) || 1), 'number'),
        field('end', ['结束页', 'To slide'], String(numeric(showSelection.end) || slides.length), 'number'),
        field('mode', ['放映类型', 'Show mode'], stringValue(showSettings.mode) || 'present', 'text', showModes),
        field('loop', ['循环播放', 'Loop continuously'], showSettings.loop === true ? 'yes' : 'no', 'text', binary),
        field('timings', ['使用换页计时', 'Use slide timings'], onOff(showSettings.useTimings), 'text', binary),
        field('animations', ['显示对象动画', 'Show object animations'], onOff(showSettings.showAnimation), 'text', binary),
        field('narration', ['播放旁白', 'Play narration'], showSettings.showNarration === true ? 'yes' : 'no', 'text', binary),
      ], slides.length ? values => ({
        kind: 'presentation.setShowProperties', mode: values.mode, loop: values.loop === 'yes', useTimings: values.timings === 'yes',
        showAnimation: values.animations === 'yes', showNarration: values.narration === 'yes',
        selection: values.selection === 'range' ? { kind: 'range', start: Number(values.start), end: Number(values.end) }
          : values.selection?.startsWith('show:') ? { kind: 'customShow', id: values.selection.slice(5) } : { kind: 'all' },
      }) : undefined),
      tools.command(['循环播放', 'Loop continuously'], 'repeat', slides.length
        ? { kind: 'presentation.setShowProperties', loop: showSettings.loop !== true } : undefined, { pressed: showSettings.loop === true }),
      tools.command(slide?.hidden ? ['取消隐藏幻灯片', 'Unhide slide'] : ['隐藏幻灯片', 'Hide slide'], 'eye-off',
        slideId ? slideCommand('setSlideHidden', { hidden: !slide?.hidden }) : undefined, { pressed: Boolean(slide?.hidden) })),
      tools.group(['放映方案', 'Custom shows'],
        tools.form(['新建放映方案', 'New custom show'], 'list-video', [field('name', ['名称', 'Name']), field('pages', ['页号（逗号分隔）', 'Slides (comma-separated)'], String(index + 1))],
          slideId ? values => ({ kind: 'presentation.addCustomShow', name: values.name?.trim(), slideIds: showSlides(values.pages) }) : undefined),
        tools.action(['编辑放映方案', 'Edit custom show'], 'list-ordered', anchor => {
          tools.app.popups.menu(anchor, customShows.map(item => ({
            label: stringValue(item.name), run: () => tools.app.form(anchor, [
              { id: 'name', label: tools.label(['名称', 'Name']), value: stringValue(item.name) },
              { id: 'pages', label: tools.label(['页号（逗号分隔）', 'Slides (comma-separated)']), value: Array.isArray(item.slideIds)
                ? item.slideIds.map(id => slides.findIndex(page => page.id === id) + 1).filter(Boolean).join(', ') : '' },
            ], values => tools.dispatch({ kind: 'presentation.updateCustomShow', customShowId: item.id,
              name: values.name?.trim(), slideIds: showSlides(values.pages) })),
          })));
        }, { disabled: !customShows.length }))),
    tools.tab('review', ['审阅', 'Review'],
      tools.group(['批注', 'Comments'],
        tools.action(['批注窗格', 'Comments pane'], 'message-square', () => inspect('comments'), { disabled: !slideId })),
      tools.group(['辅助功能', 'Accessibility'],
        tools.action(['阅读顺序', 'Reading order'], 'list-ordered', () => inspect('reading-order'), { disabled: !slideId }),
        tools.action(['按阅读顺序复制', 'Copy in reading order'], 'copy', canvas.copyReadingOrder, { disabled: !slideId })),
      tools.group(['文字审阅', 'Text review'],
        tools.action(['当前页拼写检查', 'Spell-check current slide'], 'spell-check', canvas.spellPage, { disabled: !slideId || !window.mokrew?.checkSpelling }),
        tools.action(['所选文字的翻译建议', 'Translate selected text'], 'languages', canvas.translateSelection,
          { disabled: !target.textRange || target.textRange.start === target.textRange.end }))),
    tools.tab('view', ['视图', 'View'], tools.group(['幻灯片导航', 'Slide navigation'], view.pageTools),
      tools.group(['演示文稿视图', 'Presentation views'],
        tools.action(['打开第二视图', 'Open second view'], 'columns-2', canvas.openCompanion),
        tools.action(['幻灯片浏览', 'Slide sorter'], 'layout-grid', canvas.openSorter)),
      tools.group(['母版视图', 'Master views'],
        tools.action(['幻灯片母版', 'Slide Master'], 'panels-top-left', () => enterMaster('slide')),
        tools.action(['备注母版', 'Notes Master'], 'notebook-pen', () => enterMaster('notes'),
          { disabled: !records(presentation.notesMasters).length }),
        tools.action(['讲义母版', 'Handout Master'], 'layout-grid', () => enterMaster('handout'),
          { disabled: !records(presentation.handoutMasters).length })),
      tools.group(['显示', 'Show'], ...officeViewTools(view, ['navigation', 'ruler', 'grid']), propertiesPane(), selectionPane()),
      tools.group(['参考线','Guides'],
        tools.command(['显示参考线','Show guides'], 'grid-2x2', editView({ showGuides: viewProperties.showGuides !== true,
          guides: guides.length ? guides : [{ orientation: 'vertical', position: Math.round(width / 2) }, { orientation: 'horizontal', position: Math.round(height / 2) }] }),
        { pressed: viewProperties.showGuides === true }),
        tools.form(['添加参考线','Add guide'], 'plus', [field('axis', ['方向','Orientation'], 'vertical', 'text', guideAxes), guideField(width / 2)],
          values => editView({ guides: [...guides, guideAt(values.axis, values.position)], showGuides: true })),
        tools.action(['设置参考线位置','Set guide position'], 'move', anchor => tools.app.popups.menu(anchor, guides.map((guide, at) => ({
          label: guideLabel(guide), run: () => tools.app.form(anchor, [{ id: 'position', type: 'number', step: 'any',
            label: tools.label(['位置（pt）','Position (pt)']), value: guideField(guide.position).value }],
          values => tools.dispatch(editView({ guides: guides.map((old, index) => index === at ? guideAt(old.orientation, values.position) : old) }))),
        }))), { disabled: !guides.length }),
        tools.menu(['删除参考线','Remove guide'], 'minus', guides.map((guide, at) => ({ label: guideLabel(guide),
          run: () => runCommand(editView({ guides: guides.filter((_, index) => index !== at) })) })))),
      tools.group(['备注', 'Notes'], ...officeViewTools(view, ['notes']),
        tools.action(['备注页', 'Notes page'], 'notebook-tabs', canvas.editNotesPage, { disabled: !slideId }),
        tools.form(['讲者备注', 'Speaker notes'], 'notebook-pen', [field('text', ['备注', 'Notes'], slide ? slideNotes(slide) : '', 'textarea')],
        slideId ? values => slideCommand('setNotesText', { paragraphs: (values.text ?? '').split('\n').map(text => ({ runs: [{ text }] })) }) : undefined))),
    tools.tab('tools', ['工具', 'Tools'],
      tools.group(['导出', 'Export'], tools.action(['导出当前幻灯片图像', 'Export current slide image'], 'image-down', () => tools.app.act(canvas.exportSlide),
        { disabled: !slideId }), tools.action(['导出备注和页面摘要', 'Export notes and outline'], 'file-text', canvas.exportNotes, { disabled: !slides.length }),
      tools.action(['按换页计时导出视频', 'Export video with slide timings'], 'video', canvas.exportVideo, { disabled: !slideId || typeof VideoEncoder === 'undefined' })),
      tools.group(['检查', 'Inspect'],
      tools.action(['对象清单', 'Object list'], 'layers', anchor => {
        const panel = element('div', 'menu office-resource-list');
        for (const [index, slide] of slides.entries()) {
          const count = records(slide.elements).length;
          const title = stringValue(slide.name) || String(index + 1);
          panel.append(button(`${index + 1}. ${title} · ${count} ${tools.label(['个对象', 'objects'])}`, () => {
            tools.app.popups.close(); view.navigate(index + 1);
            if (!view.show('properties')) view.toggle('properties');
          }));
        }
        tools.app.popups.open(anchor, panel);
      }, { disabled: !slides.length }), ...officeViewTools(view, ['properties']))),
  ];
  if (shapeId) {
    const rect = object(shape?.bounds ?? shape?.transform);
    const fields = (['x', 'y', 'width', 'height'] as const).map(key => field(key, [{ x: 'X', y: 'Y', width: '宽', height: '高' }[key] + '（英寸）', key + ' (in)'], String(numeric(rect[key]) / 914400), 'number'));
    const canMerge = keys.length >= 2 && sharedParent && target.shapes.every(item => {
      const locks = object(item.locks);
      return item.type === 'shape' && item.textBox !== true && records(object(item.geometry).paths).length
        && !locks.noMove && !locks.noResize && !locks.noEditPoints && !locks.noChangeShapeType;
    });
    const operations: [string, Caption][] = [['union',['联合','Union']], ['intersect',['相交','Intersect']], ['subtract',['相减','Subtract']]];
    const merge = tools.menu(['合并形状','Merge shapes'],'combine',
      operations.map(([operation,label]) => tools.item(label,canMerge ? slideCommand('mergeShapes',{ shapeIds:target.shapeOrder?.filter(id => keys.includes(id)) ?? keys,operation }) : undefined)));
    const shapeTools = tools.tab('shape', ['对象格式', 'Object format'], objectStyle(),
      ...(shape?.type === 'shape' ? [tools.group(['形状效果','Shape effects'],tools.rows([
        objectEffect('setShapeEffect','outerShdw',['形状阴影','Shape shadow'],'square-dashed'),
        objectEffect('setShapeEffect','softEdge',['形状软边','Shape soft edges'],'blend'),
      ],[
        objectEffect('setShapeEffect','glow',['形状辉光','Shape glow'],'sun'),
        objectEffect('setShapeEffect','reflection',['形状倒影','Shape reflection'],'flip-vertical'),
      ]))] : []),
      ...(shape?.type === 'shape' ? [pptxDrawing3dRibbon(tools,shape,keys.length === 1,shapeCommand)] : []),
      tools.group(['合并','Merge'],merge),
      ...(hasTextBody ? [tools.group(['艺术字', 'WordArt'], tools.rows([textWarp, characterGradient, characterPattern],
        [characterImage, outline, tools.command(['无文字轮廓', 'No text outline'], 'minus', canFormat && characterOutline.kind
          && characterOutline.kind !== 'none' ? formatText({ textOutline: { kind: 'none' } }) : undefined, { compact: true })])),
        tools.group(['文字效果', 'Text effects'], tools.rows([
          textEffect('outerShdw', ['文字阴影', 'Text shadow'], '#321f60'), textEffect('glow', ['文字辉光', 'Text glow'], '#d77820'),
          textEffect('reflection', ['文字反射', 'Text reflection'], '#000000'),
        ], [text3dFormat, text3dRotation]))] : []),
      tools.group(['几何', 'Geometry'], tools.form(['位置与尺寸', 'Position and size'], 'scaling', fields,
        values => shapeCommand('setShapeTransform', { bounds: Object.fromEntries(Object.entries(values).map(([key, value]) => [key, Math.round(Number(value) * 914400)])) })!),
      tools.form(['旋转', 'Rotate'], 'rotate-cw', [field('rotation', ['角度', 'Angle'], String(numeric(shape?.rotation)), 'number')],
        values => shapeCommand('setShapeTransform', { bounds: rect, rotation: Number(values.rotation) })!),
      tools.form(['重命名对象', 'Rename object'], 'pencil', [field('name', ['名称', 'Name'], stringValue(shape?.name))], values => shapeCommand('setShapeName', { name: values.name })!),
      tools.action(['编辑顶点', 'Edit points'], 'spline', canvas.editPath, {
        disabled: !shapeId || keys.length !== 1 || object(shape?.geometry).kind !== 'custom' || object(shape?.locks).noEditPoints === true,
        pressed: canvas.editingPath,
      })),
      tools.group(['翻转', 'Flip'], tools.rows([
        tools.command(['水平翻转', 'Flip horizontal'], 'flip-horizontal', shapeCommand('setShapeTransform', { bounds: rect, flipHorizontal: !shape?.flipHorizontal }),
          { pressed: shape?.flipHorizontal === true }),
      ], [tools.command(['垂直翻转', 'Flip vertical'], 'flip-vertical', shapeCommand('setShapeTransform', { bounds: rect, flipVertical: !shape?.flipVertical }),
        { pressed: shape?.flipVertical === true })])),
      arrangement(),
      tools.group(['导出', 'Export'], tools.action(['导出选中对象图片', 'Export object image'], 'image-down',
        () => { if (shape) tools.app.act(() => canvas.exportObject(shape)) }, { disabled: !shapeId })),
      tools.group(['链接与辅助说明', 'Links and accessibility'],
        tools.form(['替代文字', 'Alternative text'], 'text-cursor-input', [
          field('title', ['标题', 'Title'], stringValue(shape?.title)),
          field('description', ['说明', 'Description'], stringValue(shape?.description), 'textarea'),
        ], values => shapeCommand('setShapeAltText', { title: values.title || null, description: values.description || null })!),
        tools.command(['标记为装饰性', 'Mark as decorative'], 'sparkles',
          keys.length === 1 && shape?.type !== 'content-part' ? shapeCommand('setShapeDecorative', { decorative: shape?.decorative !== true }) : undefined,
          { pressed: shape?.decorative === true }),
        tools.form(['对象超链接', 'Object hyperlink'], 'link', [
          field('target', ['网址', 'Address'], clickAction.kind === 'external' ? stringValue(clickAction.target) : ''),
          field('tooltip', ['屏幕提示', 'Screen tip'], stringValue(clickAction.tooltip)),
        ], values => shapeCommand('setShapeAction', { action: values.target?.trim() ? { kind: 'external', target: values.target.trim(), tooltip: values.tooltip } : null })!),
        tools.form(['单击跳转到幻灯片', 'Click to jump to slide'], 'arrow-right-to-line', [
          field('targetSlideId', ['目标页', 'Destination'], stringValue(slides.find(item => item.partPath === clickAction.target)?.id), 'text', slideLinkOptions),
        ], values => shapeCommand('setShapeAction', { action: { kind: 'slide', targetSlideId: values.targetSlideId } })!),
        tools.form(['悬停跳转到幻灯片', 'Hover to jump to slide'], 'mouse-pointer-2', [
          field('targetSlideId', ['目标页', 'Destination'], stringValue(slides.find(item => item.partPath === hoverAction.target)?.id), 'text', [
            ['', ['无动作', 'No action']], ...slideLinkOptions,
          ]),
        ], values => shapeCommand('setShapeAction', { event: 'hover', action: values.targetSlideId ? { kind: 'slide', targetSlideId: values.targetSlideId } : null })!)));
    tabs.push({ ...shapeTools, contextual: true });
    if (target.shapes.every(item => item.type === 'image')) {
      const single = target.shapes.length === 1;
      const canCrop = target.shapes.every(item => object(item.locks).noCrop !== true);
      const defaultCrop = single ? object(shape?.crop) : {};
      const canRasterEdit = canProcessPictures(target.shapes) && canCrop && target.shapes.every(item => {
        const sources = object(item.pictureSources);
        return !sources.original && !sources.link && !sources.vectorLink;
      });
      const canBatchRotate = !single && target.shapes.every(item => object(item.locks).noRot !== true);
      const batch = (settings: PictureBatchSettings) => slideCommand('processPictures', {
        ...settings, shapeIds: keys,
        ...(settings.mode === 'stitch' ? { bounds: availableObjectBounds() } : {}),
      })!;
      const rotateSelected = tools.form(['批量旋转','Rotate selected pictures'],'rotate-cw',[
        field('degrees',['每张旋转角度（°）','Rotation per picture (°)'],'90','number'),
      ], canBatchRotate ? values => {
        const delta = Number(values.degrees);
        if (!Number.isFinite(delta) || delta % 360 === 0) throw new Error(tools.label(['请输入有效的旋转角度','Enter a valid rotation angle']));
        return batch({ mode: 'rotate', degrees: delta });
      } : undefined,'position');
      const deskew = tools.form(['批量校正倾斜','Deskew selected pictures'],'scan',[
        field('degrees',['校正角度（°，−20 到 20）','Correction angle (° from −20 to 20)'],'','number'),
      ], canRasterEdit ? values => batch({ mode:'deskew',degrees:Number(values.degrees) }) : undefined,'position');
      const watermark = tools.form(['批量添加水印','Watermark selected pictures'],'stamp',[
        field('text',['水印文字','Watermark text']),
        field('opacity',['水印不透明度 (%)','Watermark opacity (%)'],'70','number'),
      ], canRasterEdit ? values => batch({ mode:'watermark',text:values.text ?? '',opacity:Number(values.opacity) }) : undefined,'position');
      const stitch = tools.form(['拼接所选图片','Stitch selected pictures'],'columns-2',[
        field('direction',['拼接方向','Stitch direction'],'horizontal','text',[
          ['horizontal',['水平','Horizontal']],['vertical',['垂直','Vertical']],
        ]),
        field('name',['新图片名称','New picture name'],tools.label(['拼接图片','Stitched pictures'])),
      ], !single && canProcessPictures(target.shapes) ? values => batch({
        mode:'stitch',direction:values.direction === 'vertical' ? 'vertical' : 'horizontal',name:values.name ?? '',
      }) : undefined,'position');
      const exportSelected = tools.action(['导出所选图片','Export selected pictures'],'image-down',anchor => {
        const formats = [{ value:'source',label:tools.label(['原始格式','Original format']) }];
        if (canProcessPictures(target.shapes)) formats.push(...['PNG','JPEG','WebP'].map(label => ({ value:'image/' + label.toLowerCase(),label })));
        tools.app.form(anchor.getBoundingClientRect(),[
          { id:'format',label:tools.label(['输出格式','Output format']),value:'source',options:formats },
          { id:'names',label:tools.label(['文件命名','File naming']),value:'original',options:[
            { value:'original',label:tools.label(['图片名称','Picture names']) },
            { value:'numbered',label:tools.label(['前缀加序号','Prefix and sequence']) },
          ] },
          { id:'prefix',label:tools.label(['序号前缀','Sequence prefix']),value:'picture' },
        ], ({ format,names,prefix }) => canvas.exportPictureSelection(slideId,target.shapes,{ format:format ?? 'source',
          names:names ?? 'original',prefix:prefix ?? '' }));
      },{ disabled:!canExportPictures(target.shapes) });
      const border = object(shape?.line);
      const crop = tools.form(single ? ['裁剪', 'Crop'] : ['批量裁剪', 'Crop selected pictures'], 'crop',
        (['left', 'top', 'right', 'bottom'] as const).map(key => field(key,
          [`${cropSideLabels[key][0]} (%)`, `${cropSideLabels[key][1]} (%)`], String(numeric(defaultCrop[key])), 'number')),
        canCrop ? values => {
          const crop = Object.fromEntries(Object.entries(values).map(([key, value]) => [key, decimal(value)]));
          const commands = target.shapes.map(item => slideCommand('setImageCrop', { shapeId: item.id, crop }));
          return single ? commands[0]! : { kind: 'document.batch', commands };
        } : undefined, 'position');
      const outline = tools.form(['图片边框', 'Picture border'], 'square', [
        field('color', ['边框颜色', 'Border color'], solidColor(border.color) || '#243f54', 'color'),
        lengths('width', ['边框宽度（pt）', 'Border width (pt)'], numeric(border.width) > 0 ? border.width : 1),
        field('dash', ['线型', 'Line style'], stringValue(border.dash) || 'solid', 'text', [
          ['solid', ['实线', 'Solid']], ['dash', ['虚线', 'Dashed']], ['sysDot', ['点线', 'Dotted']],
        ]),
      ], single ? values => shapeCommand('setShapeStyle', { line: { color: values.color, width: decimal(values.width), dash: values.dash } })! : undefined, 'position');
      const transparency = tools.form(['图片透明度', 'Picture transparency'], 'blend', [
        lengths('transparency', ['透明度 (%)', 'Transparency (%)'], shape?.transparency),
      ], single ? values => shapeCommand('setImageTransparency', { transparency: decimal(values.transparency) })! : undefined, 'position');
      const removeBackground = tools.action(['移除图片背景','Remove picture background'],'image-off',
        () => { if (shape) tools.app.act(() => canvas.removePictureBackground(slideId,shape)) },
        { disabled:!single || !canRasterEdit });
      const compress = tools.form(['压缩选中图片','Compress selected pictures'],'shrink',[
        lengths('dimension',['最长边（像素）','Maximum side (pixels)'],undefined,1280),
        lengths('quality',['JPEG 品质 (%)','JPEG quality (%)'],undefined,82),
      ],canRasterEdit ? values => batch({ mode:'compress',maxDimension:decimal(values.dimension),quality:decimal(values.quality) }) : undefined,'position');
      const effects = records(shape?.pictureEffects);
      const luminance = effects.findLast(effect => effect.kind === 'lum');
      const colorKey = effects.findLast(effect => effect.kind === 'clrChange' && effect.useAlpha === true
        && object(effect.to).transparency === 100);
      const from = object(colorKey?.from);
      const canAdjust = single && Boolean(shape?.resourceId);
      const original = object(shape?.naturalSize);
      const transform = object(shape?.bounds);
      const locks = object(shape?.locks);
      const canResize = single && locks.noResize !== true && numeric(original.width) > 0 && numeric(original.height) > 0
        && (locks.noChangeAspect !== true || Math.abs(numeric(original.width) / numeric(original.height) - numeric(transform.width) / numeric(transform.height)) < .001);
      const transparentColor = tools.form(['设置透明色', 'Set transparent color'], 'pipette', [
        field('color', ['目标颜色', 'Target color'], solidColor(from.color) || '#ffffff', 'color'),
        lengths('opacity', ['匹配不透明度 (%)', 'Match source opacity (%)'], 100 - numeric(from.transparency), 100),
      ], canAdjust ? values => shapeCommand('setImageTransparentColor', { color: values.color, sourceOpacity: decimal(values.opacity) })! : undefined, 'position');
      const clearColor = tools.command(['移除透明色', 'Remove transparent color'], 'rotate-ccw', canAdjust && colorKey
        ? shapeCommand('setImageTransparentColor', { color: null }) : undefined, { compact: true });
      const brightness = tools.form(['图片亮度', 'Picture brightness'], 'sun', [lengths('amount', ['亮度 (%)', 'Brightness (%)'], luminance?.brightness)],
        canAdjust ? values => shapeCommand('setImageLuminance', { brightness: decimal(values.amount) })! : undefined, 'position');
      const contrast = tools.form(['图片对比度', 'Picture contrast'], 'contrast', [lengths('amount', ['对比度 (%)', 'Contrast (%)'], luminance?.contrast)],
        canAdjust ? values => shapeCommand('setImageLuminance', { contrast: decimal(values.amount) })! : undefined, 'position');
      const vector = single && Boolean(object(object(shape?.pictureSources).vector).resourceId);
      const graphicPaint = [
        tools.form(['图标填充', 'Graphic fill'], 'paint-bucket',
          [field('color', ['填充颜色', 'Fill color'], '#287864', 'color')],
          values => canvas.prepareSvgPaint(slideId, shape!, { channel: 'fill', color: values.color! }), 'position'),
        tools.form(['图标描边', 'Graphic outline'], 'pen-line',
          [field('color', ['描边颜色', 'Outline color'], '#243f54', 'color'),
            field('width', ['描边宽度（SVG 单位）', 'Outline width (SVG units)'], '1', 'number')],
          values => canvas.prepareSvgPaint(slideId, shape!, { channel: 'stroke', color: values.color!, width: decimal(values.width) }), 'position'),
      ];
      tabs.push({ ...tools.tab('picture', ['图片格式', 'Picture format'],
        tools.group(['图片', 'Picture'], fileAction(['替换图片', 'Replace image'], 'image-up', ['png', 'jpg', 'jpeg', 'gif'], 'replaceImage',
          { shapeId }, single), ...(single && object(object(shape?.pictureSources).vector).resourceId ? [svgAction(true)] : []),
          visualCrop(), crop,
          tools.command(['还原原始尺寸', 'Restore original size'], 'rotate-ccw', canResize ? shapeCommand('restoreImageSize') : undefined),
          tools.action(['下载图片源文件', 'Download picture source'], 'download', () => { if (shape) tools.app.act(() => canvas.exportSource(shape)) },
            { disabled: !canAdjust }),
          ...(single && model ? [tools.action(['下载三维模型', 'Download 3D model'], 'download', () => tools.app.act(() => canvas.exportModel(model)))] : []),
          tools.action(['识别图片文字', 'Recognize picture text'], 'scan-text', () => { if (shape) tools.app.act(() => canvas.recognizePicture(shape)) },
            { disabled: !canAdjust })), tools.group(['图片样式', 'Picture styles'], outline, transparency),
        ...(vector ? [tools.group(['矢量样式', 'Graphic styles'], ...graphicPaint)] : []),
        ...(single ? [pptxDrawing3dRibbon(tools,shape,true,shapeCommand)] : []),
        ...(single ? [tools.group(['图片效果','Picture effects'],tools.rows([
          objectEffect('setPictureEffect','outerShdw',['图片阴影','Picture shadow'],'square-dashed'),
          objectEffect('setPictureEffect','softEdge',['图片软边','Picture soft edges'],'blend'),
        ],[
          objectEffect('setPictureEffect','glow',['图片辉光','Picture glow'],'sun'),
          objectEffect('setPictureEffect','reflection',['图片倒影','Picture reflection'],'flip-vertical'),
        ]))] : []),
        tools.group(['调整', 'Adjust'], tools.rows([transparentColor, clearColor, removeBackground], [brightness, contrast, compress])),
        ...(!single ? [tools.group(['批量处理','Picture batch'],tools.rows([rotateSelected,deskew],[watermark,stitch]))] : []),
        tools.group(['导出','Export'],exportSelected)), contextual: true });
    }
    if (shape?.type === 'table') {
      const rows = records(shape.rows);
      const columns = records(shape.columns);
      const physicalCells = rows.flatMap(row => records(row.cells));
      const cells = physicalCells.filter(cell => !cell.horizontalMerge && !cell.verticalMerge);
      const activeCell = cells.find(entry => entry.id === target.cellId);
      const cell = activeCell ?? cells[0];
      const cellId = stringValue(cell?.id);
      const row = numeric(activeCell?.row);
      const col = numeric(activeCell?.column);
      const rowId = activeCell && rows[row]?.id;
      const columnId = activeCell && columns[col]?.id;
      const bottomRow = activeCell && rows[row + Math.max(1, numeric(activeCell.rowSpan)) - 1]?.id;
      const rightColumn = activeCell && columns[col + Math.max(1, numeric(activeCell.columnSpan)) - 1]?.id;
      const cellCommand = (kind: string, extra: Fields) => cellId ? shapeCommand(kind, { cellId, ...extra }) : undefined;
      const peers = cells.filter(entry => entry.id !== cellId).map<OfficeOption>(entry => {
        const label = (numeric(entry.row) + 1) + ' × ' + (numeric(entry.column) + 1);
        return [stringValue(entry.id), [label, label]];
      });
      const distribute = (axis: 'Rows' | 'Columns', members: Fields[], caption: Caption, glyph: string) => {
        const options = members.map<OfficeOption>((member, index) => [stringValue(member.id), [String(index + 1), String(index + 1)]]);
        return tools.form(caption, glyph, [
          field('first', ['起点', 'First'], options[0]?.[0], 'text', options),
          field('last', ['终点', 'Last'], options.at(-1)?.[0], 'text', options),
        ], options.length > 1 ? values => shapeCommand('distributeTable' + axis, { startId: values.first, endId: values.last })! : undefined);
      };
      const margins: [string, Caption][] = [
        ['marginLeft',['左（pt）','Left (pt)']], ['marginRight',['右（pt）','Right (pt)']],
        ['marginTop',['上（pt）','Top (pt)']], ['marginBottom',['下（pt）','Bottom (pt)']],
      ];
      const fill = object(activeCell?.fill);
      const themeColors = object(object(slide?.theme).colors);
      const schemes = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'].map<OfficeOption>((key, index) => [
        key, ['强调色 ' + (index + 1) + ' · ' + stringValue(themeColors[key]), 'Accent ' + (index + 1) + ' · ' + stringValue(themeColors[key])],
      ]);
      const fills: OfficeOption[] = [['rgb',['自定义颜色','Custom color']], ['theme',['主题颜色','Theme color']],
        ['none',['无填充','No fill']], ['inherit',['按表格样式','Use table style']]];
      const fillMode = fill.kind === 'none' ? 'none' : fill.scheme ? 'theme' : fill.kind === 'solid' ? 'rgb' : 'inherit';
      const paintFill = tools.form(['单元格填充','Cell fill'], 'paint-bucket', [
        field('mode',['填充方式','Fill mode'],fillMode,'text',fills),
        field('color',['颜色','Color'],solidColor(fill) || '#a9dce8','color'),
        field('scheme',['主题色','Theme color'],stringValue(fill.scheme) || 'accent4','text',schemes),
      ], activeCell ? values => cellCommand('setTableCellPaint', {
        fill: values.mode === 'inherit' ? null : values.mode === 'none' ? { kind: 'none' }
          : values.mode === 'theme' ? { scheme: values.scheme } : { color: values.color },
      })! : undefined);
      const sides: OfficeOption[] = [['outside',['外边框','Outside borders']], ['left',['左边框','Left border']],
        ['right',['右边框','Right border']], ['top',['上边框','Top border']], ['bottom',['下边框','Bottom border']]];
      const lineStyles: OfficeOption[] = [['solid',['实线','Solid']], ['dash',['虚线','Dash']], ['dot',['点线','Dot']],
        ['dashDot',['点划线','Dash-dot']], ['none',['无边框','No border']], ['inherit',['按表格样式','Use table style']]];
      const nativeLine = object(object(activeCell?.borders).top);
      const paintBorder = tools.form(['单元格边框','Cell borders'], 'square', [
        field('target',['边框位置','Border positions'],'outside','text',sides),
        field('dash',['线型','Line style'],nativeLine.kind === 'none' ? 'none' : stringValue(nativeLine.dash) || 'solid','text',lineStyles),
        field('width',['线宽（pt）','Width (pt)'],String(numeric(nativeLine.width) || 1),'number'),
        field('color',['边框颜色','Border color'],solidColor(nativeLine) || '#20373b','color'),
      ], activeCell ? values => cellCommand('setTableCellPaint', {
        border: { target: values.target, line: values.dash === 'inherit' ? null : values.dash === 'none' ? { kind: 'none' }
          : { width: Number(values.width), color: values.color, dash: values.dash } },
      })! : undefined);
      const tableStyles = object(presentation.tableStyles);
      const styleId = stringValue(shape.styleId ?? tableStyles.defaultId).toUpperCase();
      const tableOptions = records(tableStyles.choices).map<OfficeOption>(choice => [
        stringValue(choice.id), [stringValue(choice.name), stringValue(choice.name)],
      ]);
      if (shape.inlineTableStyle || !tableOptions.some(([id]) => id === styleId)) {
        tableOptions.unshift(['', ['原有表格样式', 'Original table style']]);
      }
      const tableTracks: [Caption, string, Fields | undefined][] = [
        [['向上插入行', 'Insert row above'], 'rows-2', rowId ? shapeCommand('insertTableRow', { referenceRowId: rowId, position: 'before' }) : undefined],
        [['向下插入行', 'Insert row below'], 'table-rows-split', bottomRow ? shapeCommand('insertTableRow', { referenceRowId: bottomRow, position: 'after' }) : undefined],
        [['向左插入列', 'Insert column left'], 'columns-2', columnId ? shapeCommand('insertTableColumn', { referenceColumnId: columnId, position: 'before' }) : undefined],
        [['向右插入列', 'Insert column right'], 'columns-3', rightColumn ? shapeCommand('insertTableColumn', { referenceColumnId: rightColumn, position: 'after' }) : undefined],
        [['删除行', 'Delete row'], 'trash-2', rowId && rows.length > 1 ? shapeCommand('deleteTableRow', { rowId }) : undefined],
        [['删除列', 'Delete column'], 'trash-2', columnId && columns.length > 1 ? shapeCommand('deleteTableColumn', { columnId }) : undefined],
      ];
      if (activeCell && keys.length === 1) tableContext = tableTracks.map(([label, icon, command], index) =>
        ({ ...tools.item(label, command, icon), separated: index === 0 }));
      tabs.push({ ...tools.tab('table', ['表格工具', 'Table tools'],
        tools.group(['行和列', 'Rows and columns'],
          ...tableTracks.map(([label, icon, command]) => tools.command(label, icon, command)),
          distribute('Rows', rows, ['分布行高', 'Distribute rows'], 'rows-3'),
          distribute('Columns', columns, ['分布列宽', 'Distribute columns'], 'columns-3')),
        tools.group(['单元格大小', 'Cell size'],
          tools.form(['行高', 'Row height'], 'rows-2', [lengths('height', ['行高（pt）', 'Row height (pt)'], numeric(rows[row]?.height) / 12700)],
            rowId ? values => shapeCommand('setTableRowHeight', { rowId, height: Math.round(decimal(values.height) * 12700) })! : undefined),
          tools.form(['列宽', 'Column width'], 'columns-2', [lengths('width', ['列宽（pt）', 'Column width (pt)'], numeric(columns[col]?.width) / 12700)],
            columnId ? values => shapeCommand('setTableColumnWidth', { columnId, width: Math.round(decimal(values.width) * 12700) })! : undefined)),
        tools.group(['单元格', 'Cells'],
          paintFill, paintBorder,
          tools.select(['垂直对齐', 'Vertical alignment'], stringValue(cell?.verticalAlignment) || 'top',
            [['top', ['顶端', 'Top']], ['middle', ['居中', 'Middle']], ['bottom', ['底端', 'Bottom']]],
            cellId ? value => runCommand(cellCommand('setTableCellStyle', { verticalAlignment: value })) : undefined),
          tools.form(['合并到单元格', 'Merge to cell'], 'combine', [field('end', ['目标行 × 列', 'Destination row × column'], peers[0]?.[0], 'text', peers)],
            activeCell && peers.length ? values => shapeCommand('mergeTableCells', { startCellId: cellId, endCellId: values.end })! : undefined),
          tools.command(['拆分合并单元格', 'Split merged cell'], 'split', numeric(cell?.rowSpan) > 1 || numeric(cell?.columnSpan) > 1
            ? activeCell && cellCommand('splitTableCell', {}) : undefined),
          tools.form(['单元格边距', 'Cell margins'], 'panel-top', margins.map(([key, label]) =>
            field(key, label, activeCell?.[key] == null ? '' : String(activeCell[key]), 'number')),
          activeCell ? values => cellCommand('setTableCellStyle', Object.fromEntries(margins.map(([key]) =>
            [key, values[key]?.trim() ? Number(values[key]) : null])))! : undefined)),
        tools.group(['表格样式', 'Table style'],
          tools.select(['预设表格样式', 'Table style preset'],
            !shape.inlineTableStyle && tableOptions.some(([id]) => id === styleId) ? styleId : '', tableOptions,
            value => { if (value) runCommand(shapeCommand('setTableStyle', { styleId: value })) }),
          tools.command(['清除直接样式', 'Clear direct style'], 'eraser',
            physicalCells.some(cell => cell.fill || cell.borders) ? shapeCommand('clearTableDirectStyle') : undefined),
          tools.command(['标题行', 'Header row'], 'rows-3', shapeCommand('setTableStyle', { firstRow: !shape.firstRow }), { pressed: Boolean(shape.firstRow) }),
          tools.command(['隔行底色', 'Banded rows'], 'table', shapeCommand('setTableStyle', { bandedRows: !shape.bandedRows }), { pressed: Boolean(shape.bandedRows) }))), contextual: true });
    }
    if (shape?.type === 'chart') {
      const series = records(shape.series);
      const appearance = object(shape.chartAppearance);
      const titles = object(appearance.axisTitles);
      const labels = object(appearance.labels);
      const layout = object(appearance.layout);
      const legend = object(appearance.legend);
      const scale = object(appearance.scale);
      const dataTable = object(appearance.dataTable);
      const supported = Boolean(appearance.plot);
      const chartEdit = (kind: string, fields: Fields) => runCommand(shapeCommand(kind,fields));
      const labelPositions: OfficeOption[] = [['ctr',['居中','Center']], ...(appearance.plot === 'column'
        ? [['outEnd',['外侧末端','Outside end']],['inEnd',['内侧末端','Inside end']],['inBase',['内侧基部','Inside base']]] as OfficeOption[]
        : [['t',['上方','Above']],['b',['下方','Below']],['l',['左侧','Left']],['r',['右侧','Right']]] as OfficeOption[])];
      const presentationSeries = records(appearance.series);
      const markerChoices: OfficeOption[] = [
        ['circle',['圆形','Circle']],['triangle',['三角形','Triangle']],['diamond',['菱形','Diamond']],
        ['square',['方形','Square']],['plus',['加号','Plus']],['x',['叉号','Cross']],['star',['星形','Star']],
        ['dot',['圆点','Dot']],['dash',['短线','Dash']],['none',['无','None']],
      ];
      const markerSeries = presentationSeries.map<OfficeOption>(item => {
        const named = series.find(series => series.index === item.index);
        const title = stringValue(named?.name) || String(numeric(item.index)+1);
        return [String(item.index),[title,title]];
      });
      const marker = object(presentationSeries[0]?.marker);
      const valueAxisId = stringValue(appearance.valueAxisId);
      const visibleMinorGridlines = Boolean(appearance.minorGridlines && object(appearance.minorGridlines).hidden !== true);
      const valueScales: OfficeOption[] = [['linear', ['线性','Linear']], ['10', ['以 10 为底的对数','Logarithmic (base 10)']]];
      if (typeof scale.logBase === 'number' && scale.logBase !== 10) {
        valueScales.push([String(scale.logBase), [`以 ${scale.logBase} 为底的对数`, `Logarithmic (base ${scale.logBase})`]]);
      }
      const dataTableFields: [string,Caption][] = [
        ['horizontal',['水平边框','Horizontal borders']],['vertical',['垂直边框','Vertical borders']],
        ['outline',['外边框','Outline']],['keys',['图例键','Legend keys']],
      ];
      const points: OfficeOption[] = series.flatMap(item => Array.isArray(item.values) ? item.values.map((_,index) => {
        const indices = presentationSeries.find(series => series.index === item.index)?.indices;
        const pointIndex = Array.isArray(indices) ? indices[index] ?? index : index;
        const name = (stringValue(item.name) || 'Series ' + (numeric(item.index)+1)) + ' · '
          + (Array.isArray(item.categories) ? stringValue(item.categories[index]) : String(index+1));
        return [String(item.index) + ':' + pointIndex,[name,name]] as OfficeOption;
      }) : []);
      const axisTitle = (axis: 'category' | 'value', caption: Caption) => tools.form(caption,'type',[
        field('text',['标题内容','Title text'],stringValue(titles[axis])),
      ], supported && object(object(appearance.axisTitleTargets)[axis]).id
        ? values => shapeCommand('setChartAxisTitle',{ axis, axisId: object(object(appearance.axisTitleTargets)[axis]).id,
          text: values.text ?? '' })! : undefined);
      const workbookSeries = object(shape.sourceWorkbook).kind === 'embedded' ? series.filter(item => Boolean(item.valueFormula)) : [];
      const seriesOptions = workbookSeries.map<OfficeOption>(item => {
        const index = stringValue(item.index);
        const label = stringValue(item.name) || String(numeric(item.index) + 1);
        return [index,[label,label]];
      });
      const title = stringValue(shape.title);
      tabs.push({ ...tools.tab('chart', ['图表工具', 'Chart tools'],
        tools.group(['图表类型与来源','Chart type and source'],
          tools.select(['图表类型','Chart type'],stringValue(shape.chartType),
            [['bar',['柱状图','Column']],['line',['折线图','Line']]],
            shape.canChangeChartType === true ? chartType => runCommand(shapeCommand('setChartType',{ chartType })) : undefined),
          tools.form(['系列源区域','Series source range'],'table-2',[
            field('seriesIndex',['系列','Series'],seriesOptions[0]?.[0],'text',seriesOptions),
            field('sourceRange',['数值区域（含工作表名）','Values range, including worksheet'],stringValue(workbookSeries[0]?.valueFormula)),
          ], seriesOptions.length ? values => shapeCommand('setChartSeriesSource',{
            seriesIndex: Number(values.seriesIndex), sourceRange: values.sourceRange,
          })! : undefined),
          tools.form(['新增数据系列','Add data series'],'plus',[
            field('nameRange',['名称单元格（含工作表名）','Name cell, including worksheet']),
            field('sourceRange',['数值区域（含工作表名）','Values range, including worksheet']),
          ], appearance.canAddSeries && seriesOptions.length ? values => shapeCommand('addChartSeries',{
            nameRange:values.nameRange, sourceRange:values.sourceRange,
          })! : undefined)),
        tools.group(['布局与样式','Layout and style'],
          tools.select(['图表布局','Chart layout'],!appearance.layout ? 'automatic' : layout.x === .20 && layout.y === .25
            && layout.width === .65 && layout.height === .48 ? 'compact' : 'manual',
          [['automatic',['自动布局','Automatic']],['compact',['紧凑绘图区','Compact plot']]],
          supported ? mode => chartEdit('setChartLayout',{mode}) : undefined),
          tools.select(['图表预设样式','Chart style preset'],stringValue(appearance.style),[
            ['10',['样式 10 · 实色','Style 10 · Solid']],['26',['样式 26 · 渐变','Style 26 · Gradient']],
          ], supported && appearance.canSetStyle === true ? value => chartEdit('setChartStyle',{style:Number(value)}) : undefined)),
        tools.group(['图表元素','Chart elements'],
          axisTitle('category',['分类轴标题','Category-axis title']),axisTitle('value',['数值轴标题','Value-axis title']),
          tools.select(['图例','Legend'],stringValue(legend.position) || 'none',[
            ['none',['无图例','No legend']],['b',['底部','Bottom']],['r',['右侧','Right']],['l',['左侧','Left']],
            ['t',['顶部','Top']],['tr',['右上','Top right']],
          ], supported ? position => chartEdit('setChartLegend',{position:position === 'none' ? null : position}) : undefined),
          tools.form(['编辑数据标签','Edit data labels'],'tag',[
            field('position',['标签位置','Label position'],stringValue(labels.position) || 'ctr','text',labelPositions),
            field('showValue',['显示数值','Show values'],labels.showValue === false ? 'no' : 'yes','text',binary),
            field('showSeries',['显示系列名称','Show series names'],labels.showSeries ? 'yes' : 'no','text',binary),
            field('showCategory',['显示类别名称','Show categories'],labels.showCategory ? 'yes' : 'no','text',binary),
            field('separator',['分隔方式','Separator'],labels.separator === '\n' ? 'newline' : String(labels.separator ?? ', '),'text',
              [['newline',['换行','New line']],[', ',['逗号','Comma']],[' / ',['斜杠','Slash']]]),
          ], supported ? values => shapeCommand('setChartDataLabels',{
            position: values.position, showValue: values.showValue === 'yes', showSeries: values.showSeries === 'yes',
            showCategory: values.showCategory === 'yes', separator: values.separator === 'newline' ? '\n' : (values.separator ?? ', '),
          })! : undefined),
          tools.form(['编辑单点标签','Edit point label'],'tag',[
            field('point',['数据点','Data point'],points[0]?.[0],'text',points),
            field('text',['标签内容','Label text']),
          ], supported && points.length ? values => {
            const [seriesIndex,pointIndex] = (values.point ?? '').split(':').map(Number);
            return shapeCommand('setChartPointLabel',{seriesIndex,pointIndex,text:values.text ?? ''})!;
          } : undefined)),
        tools.group(['坐标轴与系列','Axes and series'],
          tools.form(['系列标记','Series marker'],'shapes',[
            field('seriesIndex',['系列','Series'],markerSeries[0]?.[0],'text',markerSeries),
            field('symbol',['标记形状','Marker shape'],stringValue(marker.symbol) || 'circle','text',markerChoices),
            field('size',['标记尺寸（磅）','Marker size (points)'],String(marker.size ?? 5),'number'),
          ], appearance.plot === 'line' && markerSeries.length ? values => shapeCommand('setChartMarker',{
            seriesIndex:Number(values.seriesIndex),symbol:values.symbol,size:Number(values.size),
          })! : undefined),
          tools.select(['数值轴刻度','Value-axis scale'],scale.logBase === undefined ? 'linear' : String(scale.logBase),valueScales,
            valueAxisId && (appearance.logScaleAllowed || scale.logBase !== undefined)
              ? value => chartEdit('setChartLogScale',{axisId:valueAxisId,base:value === 'linear' ? null : Number(value)}) : undefined),
          tools.command(['辅助网格线','Minor gridlines'],'grid-2x2',
            valueAxisId ? shapeCommand('setChartMinorGridlines',{axisId:valueAxisId,visible:!visibleMinorGridlines}) : undefined,
            {pressed:visibleMinorGridlines}),
          tools.form(['图表数据表','Chart data table'],'table-2',[
            field('visible',['显示数据表','Show data table'],'yes','text',binary),
            ...dataTableFields.map(([name,label]) => field(name,label,dataTable[name] === false ? 'no' : 'yes','text',binary)),
          ], supported ? values => shapeCommand('setChartDataTable',{
            visible:values.visible === 'yes', ...Object.fromEntries(dataTableFields.map(([name]) => [name, values[name] === 'yes'])),
          })! : undefined)),
        tools.group(['数据', 'Data'], tools.action(['编辑图表数据', 'Edit chart data'], 'chart-column-increasing', anchor =>
          openSlideChartData(tools, anchor, shape, values => tools.dispatch(shapeCommand('setChartData', values)!)),
          { disabled: !shape.editableData || !series.length }))), contextual: true });
    }
    if (shape?.type === 'audio' || shape?.type === 'video') {
      const trim = object(shape.mediaTrim);
      const playback = object(shape.playback);
      const video = shape.type === 'video';
      const attach = (caption: Caption, glyph: string, extensions: readonly string[], kind: string) =>
        tools.action(caption, glyph, anchor => view.file(caption, anchor, extensions,
          data => {
            const file = { name: data.name, mimeType: data.mime, dataBase64: data.base64 };
            const parameters = kind === 'setMediaPoster' ? { poster: file }
              : kind === 'addMediaCaption' ? { label: data.name.replace(/\.vtt$/iu, ''), dataBase64: data.base64 } : file;
            return tools.dispatch(shapeCommand(kind, parameters)!);
          }));
      tabs.push({ ...tools.tab('media', ['媒体播放', 'Media playback'],
        tools.group(['源文件', 'Source'],
          video ? attach(['替换视频', 'Replace video'], 'video', ['mp4', 'webm'], 'replaceVideo')
            : attach(['替换音频', 'Replace audio'], 'audio-lines', ['wav', 'mp3', 'm4a'], 'replaceAudio'),
          video ? attach(['更换视频封面', 'Replace video poster'], 'image-up', ['png', 'jpg', 'jpeg', 'gif'], 'setMediaPoster') : undefined,
          video ? attach(['添加字幕', 'Add captions'], 'captions', ['vtt'], 'addMediaCaption') : undefined),
        tools.group(['剪裁', 'Trim'],
          tools.form(['剪裁媒体', 'Trim media'], 'scissors', [field('start', ['起点偏移（毫秒）', 'Start offset (ms)'], stringValue(trim.startMs) || '0', 'number'),
            field('end', ['尾部偏移（毫秒）', 'End offset (ms)'], stringValue(trim.endMs) || '0', 'number')], values =>
            shapeCommand('setMediaTrim', { trim: { startMs: Number(values.start), endMs: Number(values.end) } })!),
          tools.command(['清除剪裁', 'Clear trim'], 'rotate-ccw', shape.mediaTrim ? shapeCommand('setMediaTrim', { trim: null }) : undefined)),
        tools.group(['设置', 'Settings'],
          tools.form(['音量与播放', 'Volume and playback'], 'sliders-horizontal', [field('volume', ['音量（%）', 'Volume (%)'], stringValue(playback.volume) || '50', 'number'),
            field('loop', ['循环播放', 'Loop'], playback.loop ? 'yes' : 'no', 'text', binary),
            field('muted', ['静音', 'Mute'], playback.muted ? 'yes' : 'no', 'text', binary)], values =>
            shapeCommand('setMediaPlayback', { playback: { volume: Number(values.volume), muted: values.muted === 'yes', loop: values.loop === 'yes' } })!),
          tools.form(['播放开始方式', 'Media start'], 'timer', [
            field('mode', ['开始方式', 'Start when'], playback.autoplay ? 'auto' : 'click', 'text', [
              ['click', ['点按媒体时', 'Click the media']], ['auto', ['进入本页时', 'Enter this slide']],
            ]),
            field('delay', ['延迟（毫秒）', 'Delay (ms)'], stringValue(playback.startDelayMs) || '0', 'number'),
          ], values => shapeCommand('setMediaPlayback', { playback: values.mode === 'auto'
            ? { autoplay: true, startDelayMs: Number(values.delay) } : { autoplay: false } })!),
          video ? undefined : tools.command(['标记为旁白', 'Mark as narration'], 'mic',
            shapeCommand('setMediaPlayback', { playback: { narration: playback.narration !== true } }),
            { pressed: playback.narration === true }))), contextual: true });
    }
  }
  if (shape?.type === 'diagram') {
    const diagram = object(shape.diagram);
    const appearance = object(diagram.appearance);
    const palettes: readonly OfficeOption[] = Array.from({ length: 6 }, (_, index) =>
      ['accent' + (index + 1), [`强调色 ${index + 1}`, `Accent ${index + 1}`]]);
    const nodes = records(diagram.nodes).filter(node => node.editable === true);
    const labels = Array.isArray(diagram.labels) ? diagram.labels.filter(label => typeof label === 'string') : [];
    const order = Array.isArray(diagram.semanticOrder) ? diagram.semanticOrder : [];
    const hierarchy = records(diagram.hierarchy);
    const orderedNodes = order.map(id => nodes.find(node => node.id === id)).filter((node): node is Fields => Boolean(node));
    const placementNodes: readonly OfficeOption[] = orderedNodes.map((node, index) => {
      const label = stringValue(node.text) || String(index + 1);
      return [stringValue(node.id), [label, label]];
    });
    const levelEditor = (direction: 'promote' | 'demote') => {
      const up = direction === 'promote';
      const options: readonly OfficeOption[] = hierarchy.filter(item => (up ? item.canPromote : item.canDemote) === true)
        .map(item => [stringValue(item.id), [stringValue(item.title), stringValue(item.title)]]);
      return tools.form(up ? ['提升图示节点', 'Promote diagram node'] : ['降低图示节点', 'Demote diagram node'],
        up ? 'indent-decrease' : 'indent-increase', [field('node', ['节点', 'Node'], options[0]?.[0], 'text', options)],
        options.length ? values => slideCommand('changeDiagramNodeLevel', { shapeId: stringValue(shape.id), nodeId: values.node, direction })! : undefined);
    };
    const nodeOptions: readonly OfficeOption[] = nodes.map((node, index) => {
      const name = stringValue(node.text) || String(index + 1);
      return [stringValue(node.id), [name, name]];
    });
    tabs.push({ ...tools.tab('diagram', ['图示设计', 'SmartArt Design'],
      tools.group(['图示文字', 'Diagram text'], tools.form(['编辑图示文字', 'Edit diagram node text'], 'text-cursor-input', [
        field('node', ['节点', 'Node'], nodeOptions[0]?.[0], 'text', nodeOptions),
        field('text', ['文字', 'Text'], '', 'text'),
      ], slideId && nodeOptions.length ? values => slideCommand('setDiagramNodeText', {
        shapeId: stringValue(shape.id), nodeId: values.node, text: values.text,
      })! : undefined), tools.action(['提取图示文字', 'Copy diagram text'], 'copy', () =>
        tools.app.act(() => navigator.clipboard.writeText(labels.join('\n'))), { disabled: !labels.length })),
      tools.group(['节点结构', 'Node structure'],
        tools.form(['插入图示节点', 'Insert diagram node'], 'plus', [
          field('node', ['节点', 'Node'], placementNodes[0]?.[0], 'text', placementNodes),
          field('position', ['位置', 'Position'], 'after', 'text', [['before', ['之前', 'Before']], ['after', ['之后', 'After']]]),
          field('text', ['文字', 'Text']),
        ], diagram.canInsert === true && placementNodes.length ? values => slideCommand('insertDiagramNode', {
          shapeId: stringValue(shape.id), nodeId: values.node, position: values.position, text: values.text,
        })! : undefined), levelEditor('promote'), levelEditor('demote')),
      tools.group(['版式与样式', 'Layout and style'],
        tools.select(['图示版式', 'Diagram layout'], stringValue(appearance.layout), [
          ['horizontal', ['横向流程', 'Horizontal process']], ['vertical', ['纵向流程', 'Vertical process']],
        ], appearance.layout ? layout => runCommand(slideCommand('setDiagramLayout', { shapeId: stringValue(shape.id), layout })) : undefined),
        tools.select(['图示配色', 'Diagram palette'], stringValue(appearance.palette), palettes,
          appearance.palette ? palette => runCommand(slideCommand('setDiagramPalette', { shapeId: stringValue(shape.id), palette })) : undefined),
        tools.command(['重置图示样式', 'Reset diagram style'], 'rotate-ccw', appearance.reset === true
          ? slideCommand('resetDiagramStyle', { shapeId: stringValue(shape.id) }) : undefined)),
      tools.group(['转换', 'Convert'], tools.command(['拆为可编辑形状', 'Split into editable shapes'], 'ungroup',
        diagram.canSplit === true && slideId ? slideCommand('splitDiagramShapes', { shapeId: stringValue(shape.id) }) : undefined))), contextual: true });
  }
  return tabs;
}

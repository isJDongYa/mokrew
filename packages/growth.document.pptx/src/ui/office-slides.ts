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
import type { SlideCommand, SlidePatch } from './slide-command.js';
import { slideValues } from './slide-inputs.js';
import { slideNoteIssue } from './slide-notes-pane.js';
import { reviewBlocks } from './slide-review-text.js';
import { pptxDrawing3dRibbon } from './pptx-drawing-3d-ribbon.js';
import { slidePaletteCss, shapePaintShortcut, rememberSlideColor, slideColorPicker, slidePaletteColor } from './slide-color-picker.js';
import { slideDesignMenu } from './slide-design-menu.js';
import { slideDiagramGalleries } from './slide-diagram-gallery.js';
import { slideDrawingTemplate } from './slide-diagram-templates.js';
import { openDrawingActions, presentationAddress } from './slide-drawing-actions.js';
import { slideFormatCombo } from './slide-format-combo.js';
import { cropSplitButton, pictureAdjustments, pictureStyleTools } from './slide-picture-ribbon.js';
import { matchingShapeSize, shapeGridSettings } from './slide-shape-arrangement.js';
import { openSlideShapePicker } from './slide-shape-picker.js';
import { slideCustomShows } from './slide-show-controls.js';
import { openTransitionSounds } from './slide-transition-sounds.js';
import { openPictureExport, type PictureExportMode } from './pptx-picture-export.js';
import type { MotionDrawing } from './slide-motion-path.js';
import { effectGallery } from './slide-effect-gallery.js';
import { pptxTransitionPlayback } from '@mokrew/pptx-shared/pptx-transition';
import { finalCommand, finalPresentation } from './slide-local-review.js';
import { slideDiagramPicker } from './slide-diagram-picker.js';
import { slideShapeThemeStrip, slideStyleStrip, slideIconLibrary, slideWordArtPicker, slideEquationButton, slideSymbolPicker } from './slide-ribbon-gallery.js';
import { slideCommentTools, type CommentRibbon } from './slide-comments.js';
import { animationRibbon, transitionClock } from './slide-ribbon-timing.js';
import { slideChartSelector, slideNumber, slideThemeGallery, slidePaletteGallery, slideCheck } from './slide-ribbon-fields.js';
import type { ChartElement, ChartScene } from '@mokrew/document/drawing/slide-chart-scene';
import { attachmentThumbnail } from '@mokrew/document/ui/office-attachment-thumbnail';
import { type SlideSvgPaint } from './slide-svg-paint.js';
import { pictureModes, type AdjustmentMode } from './pptx-picture-adjustment.js';
import { canExportPictures, canProcessPictures } from './pptx-picture-batch.js';
import type { PictureBatchSettings, PictureExportSettings } from './pptx-picture-batch.js';
import { slidePictureResources, slideSvgFile } from './slide-picture-sources.js';
import { button, element, field as controlField, icon, input } from '@mokrew/workbench/ui/elements';
import type { Anchor, MenuAction } from '@mokrew/workbench/ui/elements';
import { openSlideContentPicker, openSlideLayoutPicker, slideContentInsertions } from './slide-insert-pickers.js';
import { slideTextOutlineWidth } from './slide-text-paint.js';
import { slideShapeOutline } from './slide-shape-outline.js';
import { type SlideColor } from './slide-color-picker.js';
import { pptxPlaceholderContent, type PptxPlaceholderContent } from '@mokrew/pptx-shared/pptx-placeholders';
import { optionalField, tableKeys, itemAt, isList, numeric, object, records, solidColor, stringValue } from '@mokrew/contracts/field-values';
import { encodeBase64, type Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeField, OfficeOption, OfficeTab } from '@mokrew/document/ui/office-ribbon';
import { alignments, fontSizes, officeViewTools, typefaces } from '@mokrew/document/ui/office-workbench';
import type { OfficeView, OfficeFile } from '@mokrew/document/ui/office-workbench';
import { slideSelectionRoots, slideShapeBounds, slideTargets } from './slide-canvas-controls.js';
import type { SlideDrawingTool, SlideInspector } from './slide-canvas-controls.js';
import { type SlideMergeOperation } from './slide-shape-merge.js';
import type { SlideWindowArrangement } from './slide-workbench-views.js';
import type { SlideMasterKind } from './slide-master-view.js';
import { animationPresets, animationStarts } from './slide-animation-pane.js';
import { playSlideTransition } from './slide-transition-player.js';
import { mountSlideStyleGallery } from './slide-style-gallery.js';
import { slideTextWarps } from './slide-word-art.js';
import { slideListIndent, slideTextFormats, slideTextNeedsNativeEdit } from './slide-inline-text.js';
import { slideNumberLabel, slideTextAutofits } from './slide-text-layout.js';
import { readSlideGuides, slideGuideActions, slideGuideLabel } from './slide-guide-controls.js';
import { tableAlignments, tableSelectionTools, tableStyleGallery, tableBorderMenu, tablePenMenu } from './slide-table-ribbon.js';
import { slideTableRange } from './slide-table-selection.js';
import type { SlideTableTool, TablePen } from './slide-table-tools.js';
import { chartTypeGallery } from './slide-chart-type-gallery.js';
import { slideChartGallery, slideChartSources, slideChartToolCaptions, type SlideChartTool } from './slide-chart-tools.js';

type SlideSelection = { slide?: Fields; shapes: Fields[]; shapeOrder?: readonly string[]; cellId?: string; cellEnd?: string; sectionId?: string;
  chartElement?: ChartElement;
  textRange?: { start: number; end: number }; textEditing?: boolean; insertionFormat?: Fields; selectedFormats?: Fields[];
  inheritedTextFormat?: Fields; placedText?: Fields; editorParagraphs?: Fields[] };

const lastNewSlideLayout = new WeakMap<OfficeView<SlideCommand>['tools'], string>();

const fontFamilyValue = (value: string) => {
  const name = value.trim();
  return name && !/[\u0000-\u001F\u007F]/u.test(name) ? name : undefined;
};
const fontSizeValue = (value: string) => {
  const size = Number(value.trim().replace(',', '.'));
  return /^(?:\d+(?:[.,]\d+)?|[.,]\d+)$/u.test(value.trim()) && size >= 1 && size <= 4000 ? String(size) : undefined;
};

function sharedValue<T extends string | boolean>(items: Fields[], read: (item: Fields) => T): T | null | undefined {
  if (!items.length) return undefined;
  const first = read(itemAt(items, 0));
  return items.every(item => read(item) === first) ? first : null;
}

const transitions: readonly OfficeOption[] = [
  ['none', ['无切换', 'None']], ['morph', ['平滑切换', 'Morph']], ['fade', ['淡出', 'Fade']], ['cut', ['切出', 'Cut']],
  ['wipe', ['擦除', 'Wipe']], ['wedge', ['形状', 'Shape']], ['dissolve', ['溶解', 'Dissolve']],
  ['newsflash', ['新闻快报', 'Newsflash']], ['wheel', ['轮辐', 'Wheel']], ['blinds', ['百叶窗', 'Blinds']],
  ['comb', ['梳理', 'Comb']], ['pull', ['抽出', 'Uncover']], ['split', ['分割', 'Split']],
  ['randomBar', ['线条', 'Random bars']], ['checker', ['棋盘', 'Checkerboard']], ['push', ['推出', 'Push']],
  ['cover', ['插入', 'Cover']], ['prism', ['立方体', 'Cube']], ['box', ['框', 'Box']], ['airplane', ['飞机', 'Airplane']],
  ['doors', ['开门', 'Doors']], ['peelOff', ['剥离', 'Peel off']], ['random', ['随机', 'Random']],
];
const transitionDurations: Record<string, number> = {
  none: 1500, morph: 2000, fade: 700, cut: 100, wipe: 1000, wedge: 1000, dissolve: 1200, newsflash: 750, wheel: 1000,
  blinds: 1600, comb: 1000, pull: 750, split: 1500, randomBar: 1000, checker: 2500, push: 1000, cover: 1000,
  prism: 1200, box: 1600, airplane: 1250, doors: 1400, peelOff: 2000, random: 1500,
};
const shapeTransitions = new Set(['wedge', 'zoom', 'circle', 'diamond', 'plus']);
function transitionPreset(effect: Fields): string {
  const type = stringValue(effect.type) || 'none';
  if (shapeTransitions.has(type)) return 'wedge';
  if (type === 'strips') return 'wipe';
  if (type === 'prism' && effect.isInverted === true) return 'box';
  if (type === 'prstTrans' && (effect.preset === 'airplane' || effect.preset === 'peelOff')) return effect.preset;
  return type;
}

type TransitionChoice = {
  type: string; durationMs: number | undefined; direction: string | null; orientation: string | null;
  throughBlack: boolean | null; spokes: number | null; morphOption: string | null;
  isInverted: boolean | null; preset: string | null; invX: boolean | null; speed: 'slow' | 'med' | null;
};
function transitionChoice(preset: string): TransitionChoice {
  const durationMs = transitionDurations[preset];
  const initial: TransitionChoice = {
    type: preset, durationMs, direction: null, orientation: null, throughBlack: null,
    spokes: null, morphOption: null, isInverted: null, preset: null, invX: null,
    speed: durationMs && durationMs >= 1000 ? 'slow' : durationMs && durationMs >= 500 ? 'med' : null,
  };
  if (preset === 'wheel') initial.spokes = 8;
  if (preset === 'push') initial.direction = 'u';
  if (preset === 'cover') initial.direction = 'd';
  if (preset === 'split') { initial.direction = 'in'; initial.orientation = 'vert' }
  if (preset === 'doors' || preset === 'randomBar') initial.direction = 'vert';
  if (preset === 'box') { initial.type = 'prism'; initial.isInverted = true }
  if (preset === 'airplane' || preset === 'peelOff') { initial.type = 'prstTrans'; initial.preset = preset }
  return initial;
}
const morphMatching: readonly OfficeOption[] = [
  ['byObject', ['对象', 'Objects']], ['byWord', ['单词', 'Words']], ['byChar', ['字符', 'Characters']],
];
const transitionSides: readonly OfficeOption[] = [
  ['l', ['向左', 'Left']], ['r', ['向右', 'Right']], ['u', ['向上', 'Up']], ['d', ['向下', 'Down']],
];
const transitionCorners: readonly OfficeOption[] = [
  ['lu', ['左上', 'Upper left']], ['ru', ['右上', 'Upper right']], ['ld', ['左下', 'Lower left']], ['rd', ['右下', 'Lower right']],
];

const transitionGlyphs: Readonly<Record<string,string>> = {
  none:'ban', morph:'blend', fade:'contrast', cut:'scissors', wipe:'move-left', wedge:'shapes',
  dissolve:'chart-scatter', newsflash:'newspaper', wheel:'aperture', blinds:'align-justify', comb:'list-filter',
  pull:'panel-left-close', split:'unfold-horizontal', randomBar:'barcode', checker:'grid-3x3', push:'arrow-big-up-dash',
  cover:'panels-top-left', prism:'box', box:'package-open', airplane:'plane', doors:'door-open', peelOff:'sticky-note', random:'shuffle',
};

function transitionCards(tools: OfficeView<SlideCommand>['tools'], effects: readonly OfficeOption[], current: Fields, fallback: Fields,
  selected: string | undefined, choose: (type: string) => void, inline = false) {
  let stopPreview: (() => void) | undefined;
  const stop = () => { stopPreview?.(); stopPreview = undefined };
  const sample = (previous = false) => element('span', 'office-slide-transition-sample' + (previous ? ' previous' : ''));
  const cards = effects.map(([type, caption]) => {
    const card = button(tools.label(caption), () => {
      if (!inline) tools.app.popups.close();
      if (type !== selected) choose(type);
    }, undefined, 'office-slide-transition-choice');
    if (inline) card.dataset.transitionPreset = type;
    else card.dataset.transitionChoice = type;
    card.setAttribute('aria-pressed', String(type === selected));
    const image = element('span', 'office-slide-transition-sample-frame');
    image.setAttribute('aria-hidden', 'true');
    const incoming = sample();
    const glyph = icon(transitionGlyphs[type] ?? 'layers');
    glyph.classList.add('office-slide-transition-symbol');
    image.append(incoming,glyph);
    card.prepend(image);
    const preview = () => {
      stop();
      const settings = type === selected ? current : { ...transitionChoice(type), durationMs: 480 };
      const compatible = type === selected && fallback.type ? fallback
        : type === 'morph' ? { type: 'fade', durationMs: 480 } : undefined;
      stopPreview = playSlideTransition(incoming, settings, compatible, { surface: sample(true) });
    };
    card.addEventListener('pointerenter', preview);
    card.addEventListener('pointerleave', stop);
    card.addEventListener('focus', preview);
    card.addEventListener('blur', stop);
    return card;
  });
  return { cards, stop };
}

function openTransitionGallery(anchor: HTMLElement, tools: OfficeView<SlideCommand>['tools'], effects: readonly OfficeOption[],
  current: Fields, fallback: Fields, mixed: boolean, choose: (type: string) => void): void {
  const panel = element('div', 'menu office-slide-transition-gallery');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', tools.label(['切换图库', 'Transition gallery']));
  const selected = mixed ? undefined : transitionPreset(current);
  const { cards, stop } = transitionCards(tools, effects, current, fallback, selected, choose);
  const grid = element('div', 'office-slide-transition-gallery-grid');
  mountSlideStyleGallery(tools.app, panel, grid, cards, mixed ? 6 : cards.length, mixed);
  grid.addEventListener('keydown', event => {
    if (!['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) return;
    event.preventDefault();
    const available = cards.filter(card => !card.hidden);
    const here = available.findIndex(node => node === document.activeElement);
    const column = getComputedStyle(grid).gridTemplateColumns.split(' ').length;
    const offset = { ArrowLeft:-1, ArrowRight:1, ArrowUp:-column, ArrowDown:column }[event.key] ?? 0;
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? available.length - 1 : Math.max(0, Math.min(available.length - 1, here + offset));
    available[next]?.focus();
  });
  tools.app.popups.open(anchor, panel, true, false, 'bottom', stop);
  (cards.find(card => card.dataset.transitionChoice === selected) ?? cards[0])?.focus({ preventScroll: true });
}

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
  background: (container: HTMLElement) => (() => void) | undefined;
  formatBackground: (anchor: HTMLElement) => void;
  toolbar: () => HTMLElement | undefined;
  menu: (anchor: Anchor, textOnly?: boolean) => MenuAction[];
  toggleFormat: (kind: 'bold' | 'italic' | 'underline', apply: boolean) => boolean;
};

export function slidesRibbon(view: OfficeView<SlideCommand>, presentation: Fields, target: SlideSelection,
  present: (show: 'beginning' | 'current' | string[]) => void, enterMaster: (kind: SlideMasterKind) => void,
  inspect: (kind: SlideInspector) => void,
  clipboard: { copy: () => Promise<void>; cut: () => Promise<void>; paste: () => Promise<void>;
    pasteOptions: (anchor: HTMLElement) => Promise<void>; canPaste: boolean;
    text: boolean; pages: boolean; canCutPages: boolean },
  canvas: { draw: (tool: SlideDrawingTool) => void; drawing?: SlideDrawingTool;
    inkSettings: (anchor: HTMLElement) => void;
    fitAfterEdit?: {selected:boolean;toggle:()=>void};
    tablePen?: TablePen;
    updateTablePen: (pen: TablePen) => void;
    tableTool?: SlideTableTool['kind']; startTableTool: (tool: SlideTableTool) => void;
    currentSlide: () => Fields;
    tablePivot?: string; selectCells: (first: string, last: string) => void;
    diagramNodeId?: string;
    selectDiagramObjects: (mode:'pointer'|'all'|'audio') => void;
    chartScene: () => ChartScene; selectChartElement: (target: ChartElement) => void;
    playMedia: () => void;
    linkVideo:(file:OfficeFile)=>string;
    trimMedia: (anchor: HTMLElement, shape: Fields, save: (trim: NonNullable<SlideCommand['trim']>) => Promise<void>) => void;
    drawMotion:(type:MotionDrawing,shapeId:string)=>void;
    focusCanvas: () => void; stopAnimation: () => void; activeAnimation?: string; previewAnimation: (effect?: Fields) => void;
    crop: () => void;
    editText: () => void;
    formatObject: () => void;
    formatting: { valid: () => boolean; focus: () => void; begin: (field?: HTMLInputElement) => void;
      preview: (style?: Fields) => void; settled: () => void; track: (dismiss: () => void) => void };
    context: (controls: SlideContextControls) => void;
    editPath: () => void; editingPath?: boolean;
    mergeShapes: (anchor: HTMLElement, label: Caption, operation: SlideMergeOperation, ids: string[]) => void;
    brush: (kind: 'format' | 'animation', continuous?: boolean, textStyle?: Fields, textOnly?: boolean) => void;
    continuousBrush?: boolean; activeBrush?: 'format' | 'animation';
    previewTransition: () => void; stopTransition: () => void;
    selectedPages: () => string[];
    previewBackground: (fill: string | Fields) => (() => void) | undefined;
    pickSlideColor: () => Promise<string | undefined>;
    previewEffect: (shape:Fields)=>void|(()=>void);
    previewObjectColor: (kind: 'fill' | 'line', color: SlideColor) => (() => void) | undefined;
    inheritanceVisible: boolean; toggleInheritance: () => void;
    inspectTiming: () => void;
    openCompanion: () => void; openSorter: () => void;
    importFromFile: (anchor: HTMLElement, template?: boolean) => void;
    foldSections: (ids: string[], hide: boolean) => void;
    displayPicker: HTMLSelectElement;
    preferPresenter:boolean;

    countdown: () => void;
    readMode: () => void;
    previewTheme: (command?: SlidePatch) => void;
    chooseDesign: (anchor:HTMLElement)=>void;
    arrangeViews: (mode: SlideWindowArrangement) => void;
    presentOnDisplay: (anchor: HTMLElement) => void;
    chartData: (anchor: Anchor, chart: Fields) => void;
    chartTool: (anchor: HTMLElement, chart: Fields, tool: SlideChartTool) => void;
    overlayFocus: (anchor: HTMLElement) => (() => void) | undefined;
    protectPresentationCopy: () => void;
    record: (mode: 'show' | 'screen') => void;
    propertiesOpen: boolean;
    comparePresentation: (anchor: HTMLElement) => void;
    rehearse: (onlyThisPage?:boolean) => void;
    keepInk: boolean;
    toggleKeepInk: () => void;
    capture: (source?: 'screen' | 'hidden') => Promise<void>;
    insertQr: (anchor: HTMLElement) => void;
    recognizePicture: (shape: Fields) => Promise<void>;
    copyReadingOrder: () => void;
    spellPage: (settings?:boolean) => void;
    translateSelection: () => void;
    exportObject: (shape: Fields) => Promise<void>; exportSource: (shape: Fields) => Promise<void>; exportBackground: () => Promise<void>;
    exportModel: (model: Fields) => Promise<void>;
    gridOptions: { grid: boolean; follow: boolean; update: (grid: boolean, follow: boolean) => void };
    zoomTools: HTMLElement; currentView: () => Fields; comments: CommentRibbon; transitionTab: () => void;
    editNotesPage: () => void; exportSlide: () => Promise<void>; exportPageImages: () => Promise<void>;
    publishPresentation: (format:'pdf'|'png'|'pictures')=>Promise<void>; exportNotes: () => void;
    replaceText: (anchor: HTMLElement) => void;
    findNext: (anchor: HTMLElement) => void;
    exportVideo: (anchor: HTMLElement) => void;
    prepareSvgPaint: (slideId: string, shape: Fields, paint: SlideSvgPaint) => Promise<SlideCommand>;
    compressPictures: (slideId: string, ids: string[], bySize?: boolean) => void;
    layoutPictures: (slideId: string, shapes: Fields[], stitchBounds?: Fields, carousel?: boolean) => Promise<void>;
    adjustPictures: (slideId: string, shapes: Fields[], mode: AdjustmentMode) => Promise<void>;
    removePictureBackground: (slideId: string, shape: Fields) => Promise<void>;
    exportPictureSelection: (slideId: string, shapes: Fields[], settings: PictureExportSettings) => Promise<void> }): OfficeTab[] {
  const tools = view.tools;
  const dispatch = async (command: SlideCommand | undefined) => { if (command) await tools.dispatch(command) };
  const slides = records(presentation.slides);
  const slide = target.slide;
  const slideId = stringValue(slide?.id);
  const comments = slideCommentTools(tools, slides, slideId, canvas.comments);
  const footer = records(slide?.elements).find(shape => object(shape.placeholder).type === 'ftr');
  const footerDate = records(slide?.elements).find(shape => object(shape.placeholder).type === 'dt');
  const dated = records(object(footerDate?.textBody).paragraphs).some(p =>
    records(p.runs).some(run => stringValue(run.fieldType).startsWith('datetime')));
  const pageNumber = records(slide?.elements).some(shape => object(shape.placeholder).type === 'sldNum');
  const field = <Id extends string>(id: Id, label: Caption, value = '', type = 'text', options?: readonly OfficeOption[]): OfficeField & { id: Id } =>
    ({ id, label, value, type, ...(options ? { options } : {}) });
  const masterPartPath = stringValue(object(slide?.master).partPath);
  const slideMaster = records(presentation.masters).find(master => master.partPath === masterPartPath);
  const masterTheme = object(slideMaster?.theme);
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
  const gradientStops = records(backgroundFill.stops).map(stop => ({
    ...stop, position: numeric(stop.position), color: stringValue(stop.color),
    ...optionalField('transparency', typeof stop.transparency === 'number' ? stop.transparency : undefined),
  }));
  const gradientStart = solidColor(gradientStops[0]) || solidColor(backgroundFill) || '#DCEAF0';
  const gradientEnd = solidColor(gradientStops.at(-1)) || '#F3F6FA';
  const index = slides.findIndex(item => item.id === slideId);
  const customShows = records(presentation.customShows);
  const showSettings = object(presentation.showProperties);
  const showSelection = object(showSettings.selection);
  const shape = target.shapes[0];
  const shapeId = stringValue(shape?.id);
  const model = records(slide?.models3d).find(item => item.drawingId === shapeId && item.resourceId);
  const cameraFov = Number(object(object(object(model?.display).camera).perspective).fov) / 60_000;
  const keys = target.shapes.map(item => stringValue(item.id));
  const textShape = target.placedText ?? shape;
  const textShapeId = stringValue(textShape?.id);
  const singleText = Boolean(target.placedText) || keys.length === 1;
  const textBody = object(textShape?.textBody);
  const tableRange = keys.length === 1 ? slideTableRange(shape, target.cellId, target.cellEnd) : undefined;
  const textCell = keys.length === 1 && shape?.type === 'table' && target.cellId && !tableRange
    ? records(shape.rows).flatMap(row => records(row.cells)).find(cell => cell.id === target.cellId && !cell.horizontalMerge && !cell.verticalMerge)
    : undefined;
  const shapeParagraphs = (item?: Fields) => records(object(item?.textBody).paragraphs ?? item?.paragraphs);
  const paragraphs = target.editorParagraphs ?? shapeParagraphs(textCell || textShape);
  const range = singleText ? target.textRange : undefined;
  let selectedParagraph = paragraphs[0];
  const selectedParagraphs: Fields[] = [];
  let runOffset = 0;
  const runs = paragraphs.flatMap(paragraph => {
    const paragraphStart = runOffset;
    const output = records(paragraph.runs).map(part => {
      runOffset += stringValue(part.text).length;
      return part;
    });
    if (range && range.start >= paragraphStart && range.start <= runOffset) selectedParagraph = paragraph;
    if (!range || (range.start === range.end ? range.start >= paragraphStart && range.start <= runOffset
      : paragraphStart < range.end && runOffset >= range.start)) selectedParagraphs.push(paragraph);
    runOffset++;
    return output;
  });
  const writable = singleText && Boolean(textShapeId) && paragraphs.length > 0 && !object(textShape?.locks).noTextEdit;
  const hasTextBody = writable && !textCell && !target.placedText;
  const writableCell = writable && textCell && !slideTextNeedsNativeEdit(paragraphs);
  const hasMath = runs.some(part => Boolean(part.math));
  const formulaGaps = hasMath && hasTextBody ? paragraphs.flatMap((p, paragraph) => {
    const parts = records(p.runs);
    return parts.flatMap((part,i) => {
      const next = parts[i+1];
      if (!part.math || !next?.math) return [];
      const equation = numeric(object(part.math).ordinal);
      const left = stringValue(part.text), right = stringValue(next.text);
      return [{ paragraph,equation,left,right }];
    });
  }) : [];
  const canFormat = target.textEditing && range?.start === range?.end ? Boolean(target.insertionFormat)
    : (hasTextBody || writableCell || target.placedText) && !hasMath && runs.some(part => !part.break && stringValue(part.text));
  const multiParagraphs = keys.length > 1 ? target.shapes.map(item => object(item.locks).noTextEdit ? [] : shapeParagraphs(item)) : [];
  const multipleText = multiParagraphs.length > 1 && multiParagraphs.every(paragraphs => {
    const parts = paragraphs.flatMap(paragraph => records(paragraph.runs));
    return !parts.some(part => part.math) && parts.some(part => !part.break && stringValue(part.text));
  });
  const formats = multipleText ? multiParagraphs.flatMap(paragraphs => slideTextFormats(paragraphs))
    : singleText ? target.insertionFormat ? [target.insertionFormat]
      : target.selectedFormats ?? slideTextFormats(paragraphs, range, target.inheritedTextFormat) : [];
  const firstFormat = formats[0] ?? {};
  const familyValue = (format: Fields) => stringValue(format.resolvedFontFamily ?? format.fontFamily ?? format.typeface);
  const sizeValue = (format: Fields) => String(format.fontSize ?? format.fontSizePt ?? '');
  const sharedFamily = sharedValue(formats, familyValue);
  const sharedSize = sharedValue(formats, sizeValue);
  const boldValue = sharedValue(formats, format => Boolean(format.bold));
  const italicValue = sharedValue(formats, format => Boolean(format.italic));
  const underlined = sharedValue(formats, format => Boolean(format.underline && format.underline !== 'none'));
  const toggleStyles = { bold: { bold: boldValue !== true }, italic: { italic: italicValue !== true },
    underline: { underline: underlined === true ? 'none' : 'single' } };
  const mixedCaption: Caption = ['混合', 'Mixed'];
  const slideCommand = (kind: string, extra: SlidePatch = {}) => ({ kind: 'presentation.' + kind, slideId, ...extra });
  const shapeCommand = (kind: string, extra: SlidePatch = {}) => shapeId ? slideCommand(kind, { shapeId, ...extra }) : undefined;
  const editableChartData = shape?.editableData === true && records(shape.series).length > 0
    || records(shape?.plots).some(p=>p.editableValues);
  const hasChartData = shape?.type === 'chart' && (editableChartData || Boolean(object(shape.sourceWorkbook).kind));
  const chartDataCaption: Caption = editableChartData ? ['编辑图表数据', 'Edit chart data'] : ['查看图表数据源', 'View chart data source'];
  const textCommand = (kind: string, extra: SlidePatch) => textShapeId
    ? slideCommand(kind, { shapeId: textShapeId, ...extra, ...(textCell ? { cellId: stringValue(textCell.id) } : {}) }) : undefined;
  const selected = slideTargets(records(slide?.elements)).filter(({ shape }) => keys.includes(stringValue(shape.id)));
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
  const propertiesPane = () => tools.action(['属性窗格', 'Properties pane'], 'panel-right', () => inspect('properties'), { pressed: canvas.propertiesOpen });
  const selectionPane = () => tools.action(['选择窗格', 'Selection pane'], 'list-tree', () => inspect('objects'));
  const objectSelectionMenu = () => tools.menu(['选择','Select'],'mouse-pointer-2',[
        { label:tools.label(['全选','Select all']),run:()=>canvas.selectDiagramObjects('all') },
        { label:tools.label(['选择音频','Select audio']),run:()=>canvas.selectDiagramObjects('audio'),
          disabled:!records(slide?.elements).some(node=>node.type==='audio' && !node.hidden && !node.inheritedFrom && !object(node.locks).noSelect) },
        { label:tools.label(['选择窗格','Selection pane']),run:()=>inspect('objects') },
        { label:tools.label(['鼠标选择模式','Mouse selection mode']),run:()=>canvas.selectDiagramObjects('pointer') },
      ]);
  function drawingBounds(value: unknown) {
    const bounds = object(value);
    return { ...bounds, x: numeric(bounds.x), y: numeric(bounds.y), width: numeric(bounds.width), height: numeric(bounds.height) };
  }
  const turn = (angle:number) => keys.length === 1 && shape?.bounds && !object(shape.locks).noRot
    ? shapeCommand('setShapeTransform',{bounds:drawingBounds(shape.bounds),rotation:(numeric(shape.rotation)+angle+360)%360}) : undefined;
  const rotationMenu = (): MenuAction => ({
    label:tools.label(['旋转','Rotate']), icon:'rotate-cw', disabled:!turn(90), run:()=>{},
    children:[tools.item(['向左旋转 90°','Rotate left 90°'],turn(-90)),tools.item(['向右旋转 90°','Rotate right 90°'],turn(90))],
  });
  const alignment = () => [
    { label:tools.label(['相对于幻灯片','Align to slide']), run:()=>{}, disabled:!keys.length || !movable || !topLevel,
      children:alignItems.map(([alignment,caption])=>tools.item(caption,keys.length && movable && topLevel
        ? slideCommand('alignShapes',{ shapeIds:keys,alignment,relativeTo:'slide' }) : undefined)) },
    ...alignItems.map(([alignment, caption]) => tools.item(caption, keys.length >= 2 && movable && topLevel
      ? slideCommand('alignShapes', { shapeIds: keys, alignment }) : undefined)),
    ...([['center', ['相对页面水平居中', 'Center horizontally on slide']], ['middle', ['相对页面垂直居中', 'Center vertically on slide']]] as const)
      .map(([alignment, caption]) => tools.item(caption, keys.length && movable && topLevel
        ? slideCommand('alignShapes', { shapeIds: keys, alignment, relativeTo: 'slide' }) : undefined)),
    tools.item(['水平分布', 'Distribute horizontally'], keys.length >= 3 && movable && topLevel
      ? slideCommand('distributeShapes', { shapeIds: keys, direction: 'horizontal' }) : undefined),
    tools.item(['垂直分布', 'Distribute vertically'], keys.length >= 3 && movable && topLevel
      ? slideCommand('distributeShapes', { shapeIds: keys, direction: 'vertical' }) : undefined),
    tools.item(['等高','Same height'], sharedParent
      ? matchingShapeSize(target.shapes,target.shapeOrder?.[0] ?? keys[0],slideId,'height') : undefined),
    tools.item(['等宽','Same width'], sharedParent
      ? matchingShapeSize(target.shapes,target.shapeOrder?.[0] ?? keys[0],slideId,'width') : undefined),
    {label:tools.label(['网格和参考线','Grid and guides']),disabled:!slideId,separated:true,
      run:()=>shapeGridSettings(tools,viewProperties,editView,canvas.gridOptions)},
  ];
  const orderCommand = (position: number) =>
    keys.length === 1 && objectIndex >= 0 && position >= 0 && position < siblings.length && position !== objectIndex
      ? shapeCommand('reorderShape', { position }) : undefined;
  const layerOrder = () => orderItems.map(([caption, position]) => tools.item(caption, orderCommand(position)));
  const directOrder = () => tools.rows(...orderItems.slice(0, 2).map(([caption, position], index) =>
    [tools.command(caption, index === 0 ? 'arrow-up' : 'arrow-down', orderCommand(position))]));
  const groupShapes = keys.length >= 2 && sharedParent && target.shapes.every(item => !object(item.locks).noGrp)
    ? slideCommand('groupShapes', { shapeIds: keys }) : undefined;
  const ungroupShape = keys.length === 1 && shape?.type === 'group'
    && !object(shape.locks).noUngrp && !shape.groupCompensation ? shapeCommand('ungroupShape') : undefined;
  const arrangement = (quick = false) => tools.group(['排列', 'Arrange'], quick ? directOrder() : undefined,
    tools.rows([
      tools.menu(['对齐对象', 'Align objects'], 'align-horizontal-space-between', alignment()),
      tools.menu(['图层顺序', 'Layer order'], 'layers', layerOrder()),
      tools.command(['组合', 'Group'], 'group', groupShapes),
      tools.command(['取消组合', 'Ungroup'], 'ungroup', ungroupShape),
    ], [selectionPane(), ...(shape?.type === 'shape' ? [objectSelectionMenu()] : []), tools.command(['复制对象', 'Duplicate object'], 'copy-plus', keys.length === 1 ? shapeCommand('duplicateShape') : undefined),
      tools.command(['删除对象', 'Delete object'], 'trash-2', deleteSelection)]));
  const formatText = (style: Fields) => canFormat ? textCommand('formatTextRange', {
    style, ...(range && (range.end > range.start || target.insertionFormat) ? { range: { start: range.start, end: range.end } } : {}),
  }) : undefined;
  const formatCharacters = (style: Fields) => multipleText
    ? { kind: 'document.batch', commands: keys.map(shapeId => slideCommand('formatTextRange', { shapeId, style })) }
    : formatText(style);
  const insertTextToken = (kind: 'symbol' | 'date' | 'slideNumber', text?: string) => shapeCommand('insertTextToken', {
    token: { kind, ...(text !== undefined ? { text } : {}) }, ...(range ? { range: { start: range.start, end: range.end } } : {}),
  });
  const patchShape = (extra: Fields) => shapeCommand('setShapeStyle', extra);
  const runCommand = (command: SlideCommand | undefined) => { if (command) tools.app.act(() => tools.dispatch(command)) };
  const applyAndCloseGroup = (command:SlideCommand|undefined) => {
    tools.app.popups.close();
    runCommand(command);
  };
  const directAction = (caption:Caption, glyph:string, command:SlideCommand|undefined) =>
    tools.action(caption,glyph,()=>applyAndCloseGroup(command),{disabled:!command});

  const currentSlideAction = (caption: Caption, glyph: string, kind: string, disabled: boolean, compact = false) =>
    tools.action(caption, glyph, () => {
      const activeId = stringValue(canvas.currentSlide().id);
      if (activeId) runCommand(slideCommand(kind, { slideId: activeId }));
    }, { disabled, compact });
  const canChangeParagraph = hasTextBody || writableCell || target.placedText;
  const changeParagraph = (properties: Fields) => canChangeParagraph ? textCommand('setParagraphProperties', {
    properties, ...(range && !hasMath ? { range } : {}),
  }) : undefined;
  const changeTextBox = (properties: Fields) => hasTextBody ? shapeCommand('setTextBoxProperties', { properties }) : undefined;
  const listItems = paragraphs.map(item => stringValue(item.text).trim()).filter(Boolean);
  const canConvertList = target.shapes.length === 1 && shape?.type === 'shape' && !shape.placeholder
    && listItems.length >= 2 && listItems.length <= 12 && records(slide?.elements).some(item => item.id === shape.id);
  const convertList = () => canConvertList ? slideCommand('convertListToDiagram', {
    shapeId:stringValue(shape?.id),...(paragraphs.some(item=>numeric(item.level)>0)?{layout:'hierarchy'}:{}),
  }) : undefined;
  const canConvertPictures = target.shapes.length >= 2 && target.shapes.length <= 12 && target.shapes.every(item => item.type === 'image'
    && !!item.resourceId && records(slide?.elements).some(shape => shape.id === item.id));
  const characterFill = object(firstFormat.textPaint);
  const characterOutline = object(firstFormat.textOutline);
  const characterStops = records(characterFill.stops);
  const characterGradient = () => tools.form(['文字渐变', 'Text gradient'], 'blend', [
    field('start', ['起始颜色', 'Start color'], solidColor(characterStops[0]?.color) || '#204984', 'color'),
    field('end', ['结束颜色', 'End color'], solidColor(characterStops.at(-1)?.color) || '#76bad2', 'color'),
    field('angle', ['角度（度）', 'Angle (degrees)'], String(numeric(characterFill.angle)), 'number'),
  ], canFormat ? ({ start, end, angle }) => formatText({ textPaint: { kind: 'gradient', angle: Number(angle),
    stops: [{ color: start, position: 0 }, { color: end, position: 100 }] } }) : undefined,'position',canvas.formatting);
  const characterPattern = tools.form(['文字图案', 'Text pattern'], 'grid-2x2', [
    field('preset', ['图案', 'Pattern'], stringValue(characterFill.preset) || 'cross', 'text', backgroundPatterns),
    field('foreground', ['前景颜色', 'Foreground color'], solidColor(object(characterFill.foreground).color) || '#296454', 'color'),
    field('background', ['底色', 'Background color'], solidColor(object(characterFill.background).color) || '#f3d98b', 'color'),
  ], canFormat ? ({ preset, foreground, background }) => formatText({ textPaint: { kind: 'pattern', preset,
    foreground: { color: foreground }, background: { color: background } } }) : undefined);
  const characterImage = tools.action(['文字图片填充', 'Text picture fill'], 'image', anchor =>
    view.file(['选择文字填充图片', 'Choose text fill picture'], anchor, ['png', 'jpg', 'jpeg', 'gif'], data =>
      dispatch(formatText({ textPaint: { kind: 'image', mimeType: data.mime, dataBase64: data.base64 } }))), { disabled: !canFormat });
  const outline = tools.form(['文字轮廓', 'Text outline'], 'pen-tool', [
    field('color', ['轮廓颜色', 'Outline color'], solidColor(characterOutline.color) || '#420d25', 'color'),
    field('width', ['轮廓粗细（pt）', 'Outline width (pt)'], String(slideTextOutlineWidth(characterOutline, 1.5)), 'number'),
  ], canFormat ? ({ color, width }) => formatText({ textOutline: { kind: 'solid', color, width: Number(width) } }) : undefined);
  const textBoxProperties = object(textBody.properties);
  const authoredTextEffects = records(firstFormat.textEffects);
  const textEffect = (kind: string, label: Caption, defaultColor: string) => {
    const value = authoredTextEffects.find(effect => effect.type === kind) ?? {};
    const reflection = kind === 'reflection', glow = kind === 'glow';
    return tools.form<OfficeField[]>(label, 'sparkles', [
      ...(!reflection ? [field('color', ['效果颜色', 'Effect color'], solidColor(value.color) || defaultColor, 'color')] : []),
      field('radius', ['模糊（pt）', 'Blur (pt)'], String(value.radius ?? (glow ? 7 : 1)), 'number'),
      field('opacity', ['不透明度（%）', 'Opacity (%)'], String((reflection ? value.startOpacity : 100 - numeric(value.transparency)) ?? 75), 'number'),
      ...(!glow ? [field('distance', ['距离（pt）', 'Distance (pt)'], String(value.distance ?? 9), 'number')] : []),
      ...(reflection ? [field('extent', ['反射长度（%）', 'Reflection extent (%)'], String(value.endPosition ?? 72), 'number')] :
        glow ? [] : [field('direction', ['方向（度）', 'Direction (degrees)'], String(value.direction ?? 42), 'number')]),
    ], canFormat ? ({ color, radius, distance, opacity, extent, direction }) => formatText({ textEffect: {
      kind, settings: { color, radius: Number(radius), distance: Number(distance), opacity: Number(opacity),
        direction: Number(direction), extent: Number(extent) },
    } }) : undefined);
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
  } }) : undefined);
  const text3dRotation = tools.form(['文字三维旋转', '3D text rotation'], 'rotate-3d', [
    field('camera', ['投影', 'Projection'], stringValue(rotation3d.camera) || 'orthographicFront', 'text',
      [['orthographicFront',['正投影','Orthographic']], ['perspectiveFront',['透视','Perspective']]]),
    field('x', ['X 轴（度）', 'X axis (degrees)'], String(rotation3d.x ?? 15), 'number'),
    field('y', ['Y 轴（度）', 'Y axis (degrees)'], String(rotation3d.y ?? 25), 'number'),
    field('z', ['Z 轴（度）', 'Z axis (degrees)'], String(rotation3d.z ?? 0), 'number'),
    field('fieldOfView', ['透视视角（度）', 'Field of view (degrees)'], String(rotation3d.fieldOfView ?? 48), 'number'),
  ], hasTextBody ? ({ camera, x, y, z, fieldOfView }) => changeTextBox({ textRotation3d: {
    camera, x: Number(x), y: Number(y), z: Number(z), fieldOfView: Number(fieldOfView),
  } }) : undefined);
  const textWarpPreset = stringValue(object(textBoxProperties.textWarp).preset) || 'textNoShape';
  const warpGuides = records(object(textBoxProperties.textWarp).adjustments);
  const arc = ['textArchUp','textArchDown'].includes(textWarpPreset) && warpGuides.length === 1 &&
    warpGuides[0]?.name === 'adj' && /^val \d+$/u.test(stringValue(warpGuides[0].formula))
    ? Number(stringValue(warpGuides[0].formula).slice(4)) : undefined;
  const textWarp = tools.form(['艺术字变形', 'Text transform'], 'type', [
    field('preset', ['形态', 'Transform'], textWarpPreset, 'text', slideTextWarps),
    ...(arc !== undefined ? [field('angle', ['弧形角度（度）', 'Arch angle (degrees)'], String(arc / 60000), 'number')] : []),
  ], hasTextBody ? ({ preset, angle }) => {
    if (preset !== textWarpPreset || arc === undefined) return changeTextBox({ textWarp: { preset } });
    const value = Math.round(Number(angle) * 60000);
    if (!angle?.trim() || !Number.isSafeInteger(value) || value < 0 || value >= 21600000) {
      throw new RangeError(tools.label(['弧形角度必须大于等于 0 度且小于 360 度', 'Enter an arch angle from 0 to less than 360 degrees']));
    }
    return changeTextBox({ textWarp: value === arc ? { preset } : { preset, adjustments: [{ name: 'adj', value }] } });
  } : undefined, 'position');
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
  ], hasTextBody ? values => changeTextBox(Object.fromEntries(Object.entries(values).map(([name, value]) => [name, decimal(value)]))) : undefined, 'position');
  const textIndent = tools.form(['段落缩进', 'Paragraph indent'], 'indent-increase', [
    lengths('marginLeft', ['左缩进（pt）', 'Left indent (pt)'], selectedParagraph?.marginLeft),
    lengths('indent', ['首行缩进（pt）', 'First-line indent (pt)'], selectedParagraph?.indent),
  ], canChangeParagraph ? values => changeParagraph({ marginLeft: decimal(values.marginLeft), indent: decimal(values.indent) }) : undefined, 'position');
  const paragraphSpacing = tools.form(['行距', 'Line spacing'], 'move-vertical', [
    field('kind', ['单位', 'Unit'], stringValue(lineSpacing.kind) || 'percent', 'text',
      [['percent', ['百分比', 'Percent']], ['points', ['磅', 'Points']]]),
    lengths('spacing', ['行距数值', 'Line spacing value'], lineSpacing.value, 100),
  ], canChangeParagraph ? values => changeParagraph({ lineSpacing: { kind: values.kind, value: decimal(values.spacing) } }) : undefined, 'position');
  const baselineAlignment = tools.select(['段落基线','Font alignment'],stringValue(selectedParagraph?.fontAlignment)||'auto',[
    ['auto',['自动','Automatic']],['t',['顶端','Top']],['ctr',['居中','Center']],['base',['罗马方式','Roman baseline']],['b',['底端','Bottom']],
  ],canChangeParagraph?fontAlignment=>runCommand(changeParagraph({fontAlignment})):undefined);
  const paragraphLevel = tools.select(['段落级别', 'Paragraph level'], String(numeric(selectedParagraph?.level)),
    Array.from({ length: 9 }, (_, i): OfficeOption => [String(i), ['第 ' + (i + 1) + ' 级', 'Level ' + (i + 1)]]),
    canChangeParagraph && !(range && hasMath) ? level => runCommand(changeParagraph({ level: Number(level) })) : undefined);
  const paragraphGaps = tools.form(['段前与段后', 'Paragraph spacing'], 'move-vertical', [
    lengths('before',['段前（pt）','Before (pt)'], object(selectedParagraph?.spaceBefore).value),
    lengths('after',['段后（pt）','After (pt)'], object(selectedParagraph?.spaceAfter).value),
  ],canChangeParagraph?values=>changeParagraph({spaceBefore:{kind:'points',value:decimal(values.before)},
    spaceAfter:{kind:'points',value:decimal(values.after)}}):undefined,'position');
  const paragraphNumbering = tools.form(['编号', 'Numbering'], 'list-ordered', [
    field('style', ['编号样式', 'Numbering style'], currentNumbering, 'text', numberingOptions),
    field('startAt', ['起始编号（留空续编）', 'Start at (blank to continue)'],
      bullet.explicitStart === undefined ? '' : String(bullet.explicitStart), 'number'),
  ], canChangeParagraph ? values => changeParagraph({ bullet: { kind: 'number', type: values.style,
    ...(values.startAt?.trim() ? { startAt: decimal(values.startAt) } : {}) } }) : undefined, 'position');
  const paragraphBullets = tools.form(['项目符号', 'Bullets'], 'list', [
    field('glyph', ['符号字符', 'Bullet character'], bullet.kind === 'character' ? stringValue(bullet.character) : '•'),
  ], canChangeParagraph ? values => changeParagraph({ bullet: { kind: 'character', character: values.glyph } }) : undefined, 'position');
  const removeBullet = tools.command(['删除列表符号', 'Remove list markers'], 'list-x', changeParagraph({ bullet: { kind: 'none' } }), { compact: true });
  const verticalAlign = tools.select(['文字垂直对齐', 'Vertical text alignment'], stringValue(textBoxProperties.anchor) || 'top', textAnchors,
    hasTextBody ? anchor => runCommand(changeTextBox({ anchor })) : undefined);
  const textColumns = tools.form(['文本分栏', 'Text columns'], 'columns-2', [
    lengths('columns', ['栏数', 'Number of columns'], textBoxProperties.columns, 1),
    lengths('columnSpacing', ['栏距（pt）', 'Column spacing (pt)'], textBoxProperties.columnSpacing),
    field('order', ['栏顺序', 'Column order'], textBoxProperties.rightToLeftColumns === true ? 'rtl' : 'ltr', 'text',
      [['ltr', ['从左向右', 'Left to right']], ['rtl', ['从右向左', 'Right to left']]]),
  ], hasTextBody ? values => changeTextBox({ columns: decimal(values.columns), columnSpacing: decimal(values.columnSpacing),
    rightToLeftColumns: values.order === 'rtl' }) : undefined, 'position');
  const textDirection = tools.select(['文字方向', 'Text direction'], stringValue(textBoxProperties.vertical) || 'horizontal', textDirections,
    hasTextBody ? vertical => runCommand(changeTextBox({ vertical })) : undefined);
  const fitAfterEdit=hasTextBody && (textBoxProperties.overflow==='shape-autofit' || textBoxProperties.overflow==='text-autofit') && canvas.fitAfterEdit
    ? tools.action(['编辑后核对框尺寸','Review frame size after editing'],'scaling',canvas.fitAfterEdit.toggle,
      {pressed:canvas.fitAfterEdit.selected}) : undefined;
  const textAutofit = tools.select(['文字自适应', 'Text autofit'], stringValue(textBoxProperties.overflow) || 'none', slideTextAutofits,
    hasTextBody ? overflow => runCommand(changeTextBox({ overflow })) : undefined);
  for (const control of [textInsets, textIndent, paragraphSpacing, paragraphNumbering, paragraphBullets, textColumns]) {
    control.classList.add('office-compact');
  }
  const shapeMenu = tools.action(['形状', 'Shapes'], 'shapes', anchor => {
    if (shapeMenu.getAttribute('aria-expanded') === 'true') return;
    shapeMenu.setAttribute('aria-expanded', 'true');
    tools.app.act(() => openSlideShapePicker(tools, anchor, canvas.draw, () => shapeMenu.setAttribute('aria-expanded', 'false')));
  }, { disabled: !slideId, pressed: ['preset', 'freeform', 'curve'].includes(canvas.drawing?.kind ?? '') });
  shapeMenu.setAttribute('aria-haspopup', 'menu');
  shapeMenu.setAttribute('aria-expanded', 'false');
  const shapeMenuArrow = icon('chevron-down');
  shapeMenuArrow.classList.add('office-menu-arrow');
  shapeMenu.append(shapeMenuArrow);
  const altLabel = navigator.platform.startsWith('Mac') ? 'Option' : 'Alt';
  shapeMenu.dataset.hint = tools.label(['形状', 'Shapes']) + ' · ' + tools.label([
    `按住 Shift 绘制等宽高形状。按住 ${altLabel} 从中心绘制。`,
    `Hold Shift to draw with equal width and height. Hold ${altLabel} to draw from the center.`,
  ]);
  const drawConnector = tools.action(['连接线', 'Connector'], 'minus', () => canvas.draw({ kind: 'connector' }),
    { disabled: !slideId, pressed: canvas.drawing?.kind === 'connector' });
  drawConnector.dataset.hint = tools.label(['连接线', 'Connector']) + ' · ' + tools.label([
    `按住 Shift 以 15° 为步长绘制。按住 ${altLabel} 从中心绘制。`,
    `Hold Shift to draw in 15° steps. Hold ${altLabel} to draw from the center.`,
  ]);
  const viewProperties = object(presentation.viewProperties);
  const guides = readSlideGuides(viewProperties.guides ?? []);
  const gridSpacing = object(viewProperties.gridSpacing);
  const spacing = {
    width: typeof gridSpacing.width === 'number' ? gridSpacing.width : 76200,
    height: typeof gridSpacing.height === 'number' ? gridSpacing.height : 76200,
  };
  const guideAxes: readonly OfficeOption[] = [['vertical', ['垂直','Vertical']], ['horizontal', ['水平','Horizontal']]];
  const editView = (next: Pick<SlidePatch, 'guides'|'gridSpacing'|'showGuides'|'snapToGrid'|'snapToObjects'>) => ({ kind: 'presentation.setViewProperties', showGuides: viewProperties.showGuides === true,
    snapToGrid: viewProperties.snapToGrid === true, snapToObjects: viewProperties.snapToObjects === true,
    gridSpacing: spacing, guides, ...next });
  const setGridSpacing = (anchor: HTMLElement) => tools.app.form(anchor, [
    { id: 'width', label: tools.label(['水平间距（pt）', 'Horizontal spacing (pt)']), type: 'number',
      value: String((numeric(gridSpacing.width) || 76_200) / 12_700), step: 'any' },
    { id: 'height', label: tools.label(['垂直间距（pt）', 'Vertical spacing (pt)']), type: 'number',
      value: String((numeric(gridSpacing.height) || 76_200) / 12_700), step: 'any' },
  ], values => {
    const width = Math.round(Number(values.width) * 12_700);
    const height = Math.round(Number(values.height) * 12_700);
    if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width <= 0 || height <= 0) {
      throw new RangeError(tools.label(['网格间距必须大于零', 'Grid spacing must be greater than zero']));
    }
    return tools.dispatch(editView({ gridSpacing: { width, height } }));
  });
  const snapSettings = tools.action(['网格与吸附', 'Grid and snapping'], 'grid-3x3', anchor => tools.app.popups.menu(anchor, [
    { label: tools.label(['吸附到网格', 'Snap to grid']), checked: viewProperties.snapToGrid === true, checkedRole: 'menuitemcheckbox',
      run: () => runCommand(editView({ snapToGrid: viewProperties.snapToGrid !== true })) },
    { label: tools.label(['智能对齐线', 'Smart guides']), checked: viewProperties.snapToObjects === true, checkedRole: 'menuitemcheckbox',
      run: () => runCommand(editView({ snapToObjects: viewProperties.snapToObjects !== true })) },
    { label: tools.label(['网格间距', 'Grid spacing']), icon: 'ruler', run: () => { setGridSpacing(anchor) } },
    { label: tools.label(['网格和参考线', 'Grid and guides']), icon: 'grid-2x2',
      run: () => shapeGridSettings(tools, viewProperties, editView, canvas.gridOptions) },
  ]));
  snapSettings.setAttribute('aria-haspopup', 'menu');
  snapSettings.dataset.hint = tools.label([
    '优先吸附到参考线，其次是智能对齐线和网格。拖动时按住 ' + altLabel + ' 暂停吸附。',
    'Snap to guides first, then smart guides and the grid. Hold ' + altLabel + ' while dragging to suspend snapping.',
  ]);
  const guideLabel = (guide: Fields) => slideGuideLabel(tools.app, guide);
  const guideField = (position: unknown) => field('position', ['位置（pt）','Position (pt)'], String(numeric(position) / 12700), 'number');
  const guideAt = (orientation: unknown, value: string | undefined) => {
    if (!value?.trim() || !Number.isFinite(Number(value))) throw new Error(tools.label(['请输入参考线位置','Enter the guide position']));
    if (orientation !== 'vertical' && orientation !== 'horizontal') throw new Error('Invalid guide orientation');
    return { orientation, position: Math.round(Number(value) * 12700) } as const;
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
  const linkRange = range && range.end > range.start ? { start: range.start, end: range.end } : undefined;
  let offset = 0;
  const linkedRuns = paragraphs.flatMap(paragraph => {
    const selected = records(paragraph.runs).filter(run => {
      const start = offset;
      offset += stringValue(run.text).length;
      return linkRange && start < linkRange.end && offset > linkRange.start;
    });
    offset++;
    return selected;
  });
  const textLink = sharedValue(linkedRuns, run => stringValue(object(run.hyperlink).target));
  const selectedContent=linkRange ? paragraphs.map(p=>records(p.runs).map(r=>stringValue(r.text)).join(''))
    .join('\n').slice(linkRange.start,linkRange.end) : '';
  const replaceSelection = linkRange && hasTextBody && !hasMath && selectedParagraphs.length===1
    && linkedRuns.length && linkedRuns.every(r=>!r.hoverAction && !r.field && !r.fieldId && !r.fieldType && !r.break)
    ? tools.form(['替换所选文字','Replace selected text'],'replace',[
        field('replacement',['替换为（留空删除）','Replace with (blank deletes)'],selectedContent),
      ], values=>shapeCommand('replaceTextRange',{range:linkRange,expected:selectedContent,
        expectedLinks:linkedRuns.map(r=>stringValue(object(r.hyperlink).relationshipId) || null),text:values.replacement??''}),
      'position',canvas.formatting) : undefined;
  const objectLink = () => tools.form(['对象超链接', 'Object hyperlink'], 'link', [
    field('target',['对象的网址或本机文件','Web address or local file'],clickAction.kind==='external'?stringValue(clickAction.target)
      : object(clickAction.actionSetting).kind==='file'?stringValue(clickAction.relationshipTarget):''),
    field('tooltip',['屏幕提示','Screen tip'],stringValue(clickAction.tooltip)),
    field('page',['本文档中的位置','Place in this presentation'],
      stringValue(slides.find(page=>page.partPath===clickAction.target)?.id),'text',[
        ['',['使用地址','Use address']], ...slideLinkOptions,
      ]),
  ],shapeId && keys.length===1?values=>{
    const link=values.page?{kind:'slide',targetSlideId:values.page}:presentationAddress(values.target??'');
    return shapeCommand('setShapeAction',{action:link?{...link,tooltip:values.tooltip?.trim()||null}:null});
  }:undefined);
  const link = linkRange ? tools.form(['文字超链接', 'Text hyperlink'], 'link', [
    field('target', ['所选文字的网址', 'Address for selected text'], textLink || ''),
  ], hasTextBody && !hasMath && runs.every(run => !run.field && !run.fieldType && !run.fieldId)
    ? values => shapeCommand('setTextHyperlink', { range: linkRange,
      hyperlink: values.target?.trim() ? { kind: 'external', target: values.target.trim() } : null }) : undefined,
  'position', canvas.formatting) : objectLink();
  const actionSettings = tools.action(['动作设置','Action settings'],'mouse-pointer-2',anchor=>{
    if(shape&&slide&&shapeId)openDrawingActions(tools,anchor,shape,slide,slides,slideLinkOptions,
      (event,action)=>slideCommand('setShapeAction',{shapeId,event,action}));
  },{disabled:keys.length!==1||!shapeId});
  const size = object(presentation.slideSize);
  const width = numeric(size.width ?? presentation.width) || 12_192_000;
  const height = numeric(size.height ?? presentation.height) || 6_858_000;
  const emuPerInch = 914_400;
  const slideSizeFormat = new Intl.NumberFormat(tools.app.language, { maximumFractionDigits: 3 });
  const slideSizeLabel = `${slideSizeFormat.format(width / emuPerInch)} × ${slideSizeFormat.format(height / emuPerInch)}`;
  const sizeSummary = element('span', 'office-slide-size-summary', tools.label([
    `${slideSizeLabel} 英寸 · 全部 ${slides.length} 页`, `${slideSizeLabel} in · All ${slides.length} slides`,
  ]));
  sizeSummary.title = tools.label([
    '尺寸应用于整份文稿，默认保留对象原坐标。自定义尺寸可选等比适配或覆盖裁切。', 'Changes all slides. Choose how to fit drawing frames under Custom size.',
  ]);
  const customSizeCaption = ['自定义尺寸', 'Custom size'] as const;
  const customSlideSize = tools.form(customSizeCaption, 'ruler', [
    field('width', ['宽（英寸）', 'Width (in)'], String(width / emuPerInch), 'number'),
    field('height', ['高（英寸）', 'Height (in)'], String(height / emuPerInch), 'number'),
    field('mode', ['对象位置与大小', 'Drawing frames'], 'paper', 'text', [
      ['paper', ['保留原坐标', 'Keep coordinates']], ['fit', ['等比适配', 'Fit to page']], ['cover', ['覆盖裁切', 'Fill and crop']],
    ]),
  ], values => {
    const inches = [Number(values.width), Number(values.height)];
    if (!inches.every(value => value >= 1 && value <= 56)) {
      throw new RangeError(tools.label(['宽和高均须在 1 至 56 英寸之间。', 'Width and height must each be between 1 and 56 inches.']));
    }
    const width = Math.round(Number(values.width) * emuPerInch), height = Math.round(Number(values.height) * emuPerInch);
    return { kind: 'presentation.setSlideSize', width, height, type: 'custom', mode: values.mode };
  }, 'element', undefined, () => undefined);
  const bounds = { x: Math.round(width * .15), y: Math.round(height * .18), width: Math.round(width * .62), height: Math.round(height * .38) };
  const insert = (kind: string, extra: Fields = {}) => slideCommand(kind, { bounds, ...extra });
  const insertContent = (kind: PptxPlaceholderContent) => {
    const { caption, icon } = slideContentInsertions[kind];
    const placeholderId = shape && target.shapes.length === 1 && records(slide?.elements).includes(shape)
      && pptxPlaceholderContent(shape).includes(kind) ? shapeId : undefined;
    if (kind === 'picture' && !placeholderId) {
      return tools.action(caption,icon,anchor => view.files(caption,['png','jpg','jpeg','gif'],async images => {
        if (!images.length || canvas.currentSlide().id !== slideId) return;
        const columns = Math.ceil(Math.sqrt(images.length));
        const rows = Math.ceil(images.length / columns);
        const commands = images.map(({name,mime,base64},index) => {
          const frame = images.length === 1 ? bounds : {
            x: Math.round(width * (.05 + .9 * (index % columns) / columns)),
            y: Math.round(height * (.05 + .9 * Math.floor(index / columns) / rows)),
            width: Math.round(width * .87 / columns), height: Math.round(height * .87 / rows),
          };
          return slideCommand('addImage',{ bounds:frame,name,mimeType:mime,dataBase64:base64,fitImage:true });
        });
        await tools.dispatch(commands.length === 1 ? itemAt(commands, 0) : {kind:'document.batch',commands});
      },anchor),{disabled:!slideId});
    }
    return tools.action(caption, icon, anchor => openSlideContentPicker(view, anchor, kind, command => {
      return tools.dispatch({ ...command, slideId, ...(placeholderId ? { placeholderId } : { bounds }) });
    },object(object(slide?.theme).colors),kind === 'table' && !placeholderId
      ? (rows,columns,headerScheme)=>canvas.draw({ kind: 'table', rows, columns, ...optionalField('headerScheme', headerScheme) }) : undefined), { disabled: !slideId, ...(kind === 'table' ? { pressed: canvas.drawing?.kind === 'table' } : {}) });
  };
  const nextShapeId = () => {
    const ids = slideTargets(records(slide?.elements)).map(({ shape }) => Number(shape.id)).filter(Number.isSafeInteger);
    return String(Math.max(1, ...ids) + 1);
  };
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
  const layoutAction = () => {
    const changeLayout = tools.action(['版式', 'Layout'], 'layout-template', selectLayout, { disabled: !slideId || !availableLayouts.length });
    changeLayout.dataset.layoutPart = activeLayout;
    changeLayout.setAttribute('aria-haspopup', 'menu');
    return changeLayout;
  };
  const previousLayout = lastNewSlideLayout.get(tools) ?? activeLayout;
  const repeatLayout = previousLayout ? availableLayouts.find(layout => layout.partPath === previousLayout) : blankLayout;
  const addWithLayout = (choice?: string) => tools.app.act(async () => {
    const current = canvas.currentSlide();
    const activeIndex = slides.findIndex(s => s.id === current.id);
    if (activeIndex < 0 && slides.length) return;
    const previous = lastNewSlideLayout.get(tools);
    const layoutPartPath = choice ?? previous ?? stringValue(object(current.layout).partPath);
    lastNewSlideLayout.set(tools, layoutPartPath);
    try {
      const owner = sections.find(s => isList(s.slideIds) && s.slideIds.includes(current.id));
      await tools.dispatch({ kind: 'presentation.addSlide', position: activeIndex + 1, sectionId: owner ? stringValue(owner.id) : null,
        ...(layoutPartPath ? { layoutPartPath } : {}) });
    } catch (error) {
      if (previous === undefined) lastNewSlideLayout.delete(tools);
      else lastNewSlideLayout.set(tools, previous);
      throw error;
    }
  });
  const newSlideControl = () => {
    const addSlide = tools.primary(tools.action(['新建幻灯片', 'New slide'], 'plus', () => addWithLayout(),
      { disabled: !availableLayouts.length || Boolean(previousLayout && !repeatLayout) }));
    const repeatDescription = previousLayout && !repeatLayout
      ? tools.label(['上次使用的版式已不可用，请重新选择。', 'The last used layout is unavailable. Choose a layout.'])
      : stringValue(repeatLayout?.name);
    if (repeatDescription) addSlide.setAttribute('aria-description', repeatDescription);
    const layoutChoices = tools.action(['新建幻灯片选项', 'New slide options'], 'chevron-down', anchor => {
      layoutChoices.focus({ preventScroll: true });
      layoutChoices.setAttribute('aria-expanded', 'true');
      openSlideLayoutPicker(tools, layoutChoices, presentation,
        availableLayouts.filter(layout => layout.partPath !== blankLayout?.partPath), addWithLayout,
        { current: previousLayout === blankLayout?.partPath ? '' : previousLayout,
          ...optionalField('blank', availableLayouts.length ? blankLayout ?? {} : undefined),
          nested: Boolean(layoutChoices.closest('.office-group-popup')),
          onClose: () => layoutChoices.setAttribute('aria-expanded', 'false'), fromFile: () => canvas.importFromFile(anchor),
          fromTemplate: () => canvas.importFromFile(anchor, true) });
    }, { compact: true });
    layoutChoices.setAttribute('aria-haspopup', 'menu');
    layoutChoices.setAttribute('aria-expanded', 'false');
    const slideInsert = element('div', 'office-slide-insert-split');
    slideInsert.append(addSlide, layoutChoices);
    return slideInsert;
  };
  const deleteSlide = currentSlideAction(['删除幻灯片', 'Delete slide'], 'trash-2', 'deleteSlide', !slideId || slides.length <= 1, true);
  if (slides.length === 1) {
    const reason = tools.label(['演示文稿至少保留一页', 'A presentation must keep at least one slide']);
    deleteSlide.title = reason;
    deleteSlide.setAttribute('aria-description', reason);
  }
  const colorControl = (caption: Caption, value: string | null | undefined, change: ((value: string) => void) | undefined, glyph: string,
    palette?: { shortcut?: 'fill'|'line'|'font'|'highlight'; clearHighlight?:boolean; current?: SlideColor; automatic?: boolean; noFill?: boolean; transparency?: boolean; text?: boolean;
      apply: (paint: SlideColor) => void; preview: (paint: SlideColor) => (() => void) | undefined }) => {
    const control = tools.color(caption, value ?? '', change && (value => {
      if (palette) rememberSlideColor(tools.app, { kind: 'solid', color: value });
      if (palette?.shortcut) shapePaintShortcut(tools.app,palette.shortcut,{kind:'solid',color:value});
      change(value);
    }), glyph);
    if (value === null) {
      control.dataset.slideMixedColor = '';
      control.querySelector('input')?.setAttribute('aria-description', tools.label(mixedCaption));
    }
    if (!palette) return control;
    if (palette.shortcut && change) {
      const channel = palette.shortcut;
      const fallback:SlideColor|undefined=channel==='font'?{kind:'solid',color:'#FF0000'}:
        channel==='highlight'?{kind:'solid',color:'#FFFF00'}:undefined;
      const saved = shapePaintShortcut(tools.app,channel)??fallback;
      const resolve = (paint:SlideColor) => {
        if (paint.kind!=='solid' || !paint.scheme) return paint;
        const theme = object(canvas.currentSlide().theme);
        return {...paint,color:solidColor(object(theme.colors)[stringValue(object(theme.colorMap)[paint.scheme]) || paint.scheme]) || paint.color};
      };
      if (saved) control.style.setProperty('--office-swatch',slidePaletteCss(resolve(saved)));
      control.addEventListener('click',event=>{
        const paint = shapePaintShortcut(tools.app,channel)??fallback;
        if (!paint) return;
        event.preventDefault();
        palette.apply(resolve(paint));
      });
    }
    const wrap = element('div', 'office-slide-color-control');
    const label: Caption = [caption[0] + '选项', caption[1] + ' options'];
    const arrow = tools.action(label, 'chevron-down', anchor => {
      if (palette.text) canvas.formatting.begin();
      const panel = element('div', 'menu office-slide-color-popover');
      panel.setAttribute('role', 'dialog');
      panel.setAttribute('aria-label', tools.label(label));
      const restoreFocus = canvas.overlayFocus(anchor);
      let reset: (() => void) | undefined;
      const clear = () => { reset?.(); reset = undefined };
      const picker = slideColorPicker(tools.app, {
        ...palette, theme: object(canvas.currentSlide().theme), ...optionalField('sample', palette.shortcut!=='highlight'&&(palette.shortcut || palette.text) ? canvas.pickSlideColor : undefined),
        choose: paint => {
          tools.app.popups.close();
          rememberSlideColor(tools.app, paint);
          if (palette.shortcut) shapePaintShortcut(tools.app,palette.shortcut,paint);
          palette.apply(paint);
        },
        preview: paint => {
          clear();
          if (paint && canvas.currentSlide().id === slideId) reset = palette.preview(paint);
        },
      });
      panel.append(picker.root);
      if (palette.shortcut==='font') {
        panel.append(characterGradient());
      }
      if (palette.shortcut==='fill'||palette.shortcut==='line') {
        const commands=element('div','pptx-shape-paint-options');
        if (palette.shortcut==='fill') commands.append(...shapeFills(anchor).slice(0,3));
        else if (outlineShapes) commands.append(shapeOutlineOptions());
        panel.append(commands);
      }
      arrow.setAttribute('aria-expanded', 'true');
      const dismiss = tools.app.popups.open(anchor.getBoundingClientRect(), panel, true, false, 'bottom', () => {
        clear();
        arrow.setAttribute('aria-expanded', 'false');
        restoreFocus?.();
      });
      if (palette.text) canvas.formatting.track(dismiss);
    }, { disabled: !change, compact: true });
    arrow.setAttribute('aria-haspopup', 'dialog');
    arrow.setAttribute('aria-expanded', 'false');
    if (palette.text) arrow.addEventListener('pointerdown', event => {
      if (event.button === 0 && arrow.ownerDocument.activeElement?.closest('[data-slide-inline-editor]')) event.preventDefault();
    });
    wrap.append(control, arrow);
    return wrap;
  };
  const retainEditorFocus = (control: HTMLElement) => {
    control.dataset.slideCharacterControl = '';
    if (control instanceof HTMLButtonElement) control.addEventListener('pointerdown', event => {
      // The ribbon can still be from the frame before F2 or a formatting transaction.
      if (event.button === 0 && control.ownerDocument.activeElement?.closest('[data-slide-inline-editor]')) event.preventDefault();
    });
  };
  const applyFormat = (style: Fields) => {
    if (!canvas.formatting.valid()) return;
    canvas.formatting.focus();
    runCommand(formatCharacters(style));
  };
  const fontControls = () => {
    const enabled = canFormat || multipleText;
    const scheme = object(object(slide?.theme).fonts ?? masterTheme.fonts);
    const themeFamilies = [...new Set(['majorLatin','majorEastAsian','minorLatin','minorEastAsian']
      .map(role=>stringValue(scheme[role])).filter(Boolean))];
    const combo = (caption: Caption, value: string | null | undefined, options: readonly OfficeOption[],
      parse: (value: string) => string | undefined, invalid: Caption, style: (value: string) => Fields | undefined) => slideFormatCombo({
      popups: tools.app.popups, label: tools.label(caption), value: value ?? '',
      ...optionalField('placeholder', value === null ? tools.label(mixedCaption) : undefined),
      items: [...(options === typefaces ? themeFamilies : []),...options.map(([name]) => name)], parse, invalid: tools.label(invalid),
      ...(options === typefaces ? { fontHint: (family: string) => [
        ...(family===value ? [tools.label(['当前','Current'])] : []),
        ...(themeFamilies.includes(family) ? [tools.label(['主题字体','Theme'])] : []),
      ].join(' · ') } : {}),
      preview: picked => canvas.formatting.preview(picked ? style(picked) : undefined),
      ...(enabled ? { apply(picked: string) { const change = style(picked); if (change) return applyFormat(change) } } : {}),
      focus: canvas.formatting.begin, cancel: canvas.formatting.focus, settled: canvas.formatting.settled,
    });
    const toggle = (caption: Caption, glyph: string, value: boolean | null | undefined, style: Fields, key?: string) => {
      const control = tools.command(caption, glyph, formatCharacters(style), { pressed: value === true, compact: true });
      if (value === null) control.setAttribute('aria-pressed', 'mixed');
      if (key) {
        const mac = navigator.platform.startsWith('Mac');
        control.setAttribute('aria-keyshortcuts', (mac ? 'Meta+' : 'Control+') + key);
        control.dataset.hint = tools.label(caption) + ' · ' + (mac ? '⌘' : 'Ctrl+') + key;
      }
      return control;
    };
    const struck = sharedValue(formats, format => Boolean(format.strike && format.strike !== 'noStrike'));
    const raised = sharedValue(formats, format => numeric(format.baseline) > 0);
    const lowered = sharedValue(formats, format => numeric(format.baseline) < 0);
    const highlight = sharedValue(formats, format => solidColor(format.highlight).toUpperCase());
    const textColor = sharedValue(formats, format => solidColor(format.color).toUpperCase());
    const textScheme = sharedValue(formats, format => stringValue(object(format.textPaint).scheme));
    const activeColor = textColor === null ? undefined : slidePaletteColor({
      ...object(firstFormat.textPaint), ...(textScheme === null ? { scheme: '' } : {}),
    }, textColor);
    const styles = [
      { name: tools.label(['常规', 'Regular']), bold: false, italic: false },
      { name: tools.label(['粗体', 'Bold']), bold: true, italic: false },
      { name: tools.label(['斜体', 'Italic']), bold: false, italic: true },
      { name: tools.label(['粗斜体', 'Bold italic']), bold: true, italic: true },
    ];
    const styleFor = (value: string) => styles.find(item => item.name.toLocaleLowerCase() === value.trim().toLocaleLowerCase());
    const activeStyle = boldValue === null || italicValue === null ? null
      : styles.find(style => style.bold === Boolean(boldValue) && style.italic === Boolean(italicValue))?.name;
    const controls = [
      combo(['字体', 'Font family'], sharedFamily, typefaces, fontFamilyValue,
        ['请输入字体名称', 'Enter a font name'], fontFamily => ({ fontFamily })),
      combo(['字号', 'Font size'], sharedSize, fontSizes, fontSizeValue,
        ['请输入 1 至 4000 磅的字号', 'Enter a font size from 1 to 4000 points'], value => ({ fontSize: Number(value) })),
      toggle(['加粗', 'Bold'], 'bold', boldValue, toggleStyles.bold, 'B'),
      toggle(['斜体', 'Italic'], 'italic', italicValue, toggleStyles.italic, 'I'),
      toggle(['下划线', 'Underline'], 'underline', underlined, toggleStyles.underline, 'U'),
      toggle(['删除线', 'Strikethrough'], 'strikethrough', struck, { strike: struck === true ? 'noStrike' : 'sngStrike' }),
      toggle(['上标', 'Superscript'], 'superscript', raised, { baseline: raised === true ? 0 : 30 }),
      toggle(['下标', 'Subscript'], 'subscript', lowered, { baseline: lowered === true ? 0 : -25 }),
      colorControl(['文字颜色', 'Font color'], textColor,
        enabled ? value => applyFormat({ color: value.toUpperCase() }) : undefined, 'type', {
          shortcut:'font', ...optionalField('current', activeColor), automatic: true, noFill:true, transparency: true, text: true,
          apply: paint => applyFormat({textPaint:paint.kind==='automatic'?{kind:'inherit'}:paint}),
          preview: paint => {
            if (paint.kind !== 'solid') return;
            canvas.formatting.preview({ color: paint.color, textPaint: paint });
            return () => canvas.formatting.preview(undefined);
          },
        }),
      colorControl(['文字高亮', 'Text highlight'], highlight === null ? null : highlight || '#fff087',
        enabled ? value => applyFormat({ highlight: value }) : undefined, 'highlighter',{
          shortcut:'highlight', text:true, clearHighlight:true,
          ...optionalField('current', highlight?{kind:'solid',color:highlight}:undefined),
          apply:paint=>applyFormat({highlight:paint.kind==='solid'?paint.color:null}),
          preview:paint=>{
            if(paint.kind!=='solid')return;
            canvas.formatting.preview({highlight:paint.color});
            return ()=>canvas.formatting.preview(undefined);
          },
        }),
      combo(['字体样式', 'Font style'], activeStyle, styles.map(({ name }) => [name, [name, name]]),
        value => styleFor(value)?.name, ['请选择一个字体样式', 'Choose a font style'],
        value => { const style = styleFor(value); return style && { bold: style.bold, italic: style.italic } }),
    ] as const;
    for (const control of controls) retainEditorFocus(control);
    return controls;
  };
  const textStrokeColor = () => {
    const width = characterOutline.kind === 'solid' ? characterOutline.width : numeric(characterOutline.width) || 1;
    const control = colorControl(['文字轮廓颜色','Text outline color'],solidColor(characterOutline.color),
      canFormat ? color=>applyFormat({textOutline:{kind:'solid',color,width}}) : undefined,'pen-tool',{
        ...optionalField('current', slidePaletteColor(characterOutline)), text:true, transparency:true,
        apply:paint=>{ if (paint.kind==='solid') applyFormat({textOutline:{...paint,width}}) },
        preview:paint=>{
          if (paint.kind!=='solid') return;
          canvas.formatting.preview({textOutline:{...paint,width}});
          return ()=>canvas.formatting.preview(undefined);
        },
      });
    retainEditorFocus(control);
    return control;
  };
  const [fontFamily, fontSize, bold, italic, underline, strike, superscript, subscript, fontColor, highlight, fontStyle] = fontControls();
  fontStyle.classList.add('office-font-family');
  const fontStep = (increase: boolean) => {
    const size = Number(sharedSize);
    const sizes = fontSizes.map(([key]) => Number(key));
    const next = increase ? sizes.find(value => value > size) : sizes.findLast(value => value < size);
    const command = tools.action(increase ? ['增大字号', 'Increase font size'] : ['减小字号', 'Decrease font size'],
      increase ? 'a-arrow-up' : 'a-arrow-down', () => applyFormat({ fontSize: next }),
      { disabled: !(multipleText || canFormat) || !size || !next, compact: true });
    retainEditorFocus(command);
    return command;
  };
  const clearText = tools.command(['清除文字格式', 'Clear text formatting'], 'eraser',
    canFormat && range && range.end > range.start ? textCommand('clearTextFormatting', { range }) : undefined, { compact: true });
  const fonts = tools.rows([fontFamily, fontSize, fontStep(true), fontStep(false), clearText],
    [bold, italic, underline, strike, superscript, subscript, fontColor, highlight]);
  fontFamily.classList.add('office-font-family');
  fontSize.classList.add('office-font-size');
  const indentStep = (increase: boolean) => {
    const list = Boolean(bullet.kind && bullet.kind !== 'none');
    const margin = numeric(selectedParagraph?.marginLeft);
    const properties = list ? slideListIndent(selectedParagraph ?? {},increase)
      : increase || margin > 0 ? { marginLeft: Math.max(0, margin + (increase ? 18 : -18)) } : undefined;
    const control = tools.command(increase ? ['增加缩进', 'Increase indent'] : ['减少缩进', 'Decrease indent'],
      increase ? 'indent-increase' : 'indent-decrease', properties ? changeParagraph(properties) : undefined, { compact: true });
    retainEditorFocus(control);
    return control;
  };
  const listSplit = (ordered: boolean) => {
    const group = element('div', 'office-slide-list-split');
    const settings = ordered ? paragraphNumbering : paragraphBullets;
    const active = ordered ? bullet.kind === 'number' : bullet.kind === 'character' || bullet.kind === 'picture';
    const value = active ? { kind: 'none' } : ordered ? { kind: 'number', type: currentNumbering } : { kind: 'character', character: '•' };
    const toggle = tools.command(ordered ? ['切换编号', 'Toggle numbering'] : ['切换项目符号', 'Toggle bullets'],
      ordered ? 'list-ordered' : 'list', changeParagraph({ bullet: value }), { compact: true, pressed: active });
    retainEditorFocus(toggle);
    const choices = ordered ? numberingOptions.slice(0, 5).map(([type, name]) => tools.item(name,
      changeParagraph({ bullet: { kind: 'number', type } }))) : ['•', '◦', '▪', '◆', '✓'].map(character =>
        tools.item([character, character], changeParagraph({ bullet: { kind: 'character', character } })));
    const menu = tools.action(ordered ? ['编号样式', 'Numbering styles'] : ['项目符号样式', 'Bullet styles'],
      'chevron-down', anchor => {
        const preview = element('div','menu slide-bullet-preview');
        preview.setAttribute('aria-hidden','true');
        const show = (index:number) => {
          preview.replaceChildren(...[1,2,3].map(n=>{
            const glyph = ordered ? slideNumberLabel(itemAt(numberingOptions, index)[0],n) : itemAt(choices, index).label;
            return element('span','',glyph);
          }));
        };
        show(0);
        tools.app.popups.menu(anchor, [...choices,
        ...(!ordered && hasTextBody && !target.placedText ? [{
          label:tools.label(['图片项目符号','Picture bullet']),
          run:()=>view.file(['选择项目符号图片','Choose picture bullet'],anchor,['png','jpg','jpeg'],data =>
            dispatch(changeParagraph({bullet:{kind:'picture',mimeType:data.mime,dataBase64:data.base64}}))),
        }] : []),
        { separated: true, label: tools.label(ordered ? ['设置起始编号', 'Set starting number'] : ['自定义项目符号', 'Custom bullet']),
          run: () => settings.click() }],{toolbar:preview});
        const buttons=preview.nextElementSibling?.querySelectorAll('button');
        choices.forEach((_,i)=>{
          for (const event of ['pointerenter','focus']) buttons?.[i]?.addEventListener(event,()=>show(i));
        });
      }, { compact: true, disabled: !canChangeParagraph });
    menu.setAttribute('aria-haspopup', 'menu');
    group.append(toggle, menu);
    return group;
  };
  const quickSpacing = tools.menu(['常用行距', 'Line spacing presets'], 'move-vertical', [...[1, 1.15, 1.5, 2, 2.5, 3].map(value =>
    tools.item([value + ' 倍', value + ' lines'], changeParagraph({ lineSpacing: { kind: 'percent', value: Math.round(value * 100) } }),
      lineSpacing.kind === 'percent' && lineSpacing.value === Math.round(value * 100) ? 'check' : undefined)),
    { separated:true, label:tools.label(['其他行距…','Line spacing options…']), run:()=>paragraphSpacing.click() }], true);
  quickSpacing.disabled = !canChangeParagraph;
  const characterSpacing = tools.form(['字距', 'Character spacing'], 'move-horizontal',
    [field('spacing', ['字距（pt）', 'Character spacing (pt)'], String(numeric(firstFormat.spacing)), 'number')],
    canFormat ? values => formatText({ spacing: Number(values.spacing) }) : undefined, 'position', canvas.formatting);
  characterSpacing.classList.add('office-compact');
  const alignmentControls = ([...alignments,['distributed',['分散对齐','Distributed'],'align-justify']] as const).map(([id, caption, icon]) => {
    const matches = selectedParagraphs.filter(paragraph => (paragraph.alignment ?? 'left') === id).length;
    const control = tools.command(caption, icon, changeParagraph({ alignment: id }),
      { compact: true, pressed: matches > 0 && matches === selectedParagraphs.length });
    control.dataset.slideParagraphAlignment = '';
    if (matches > 0 && matches < selectedParagraphs.length) control.setAttribute('aria-pressed', 'mixed');
    return control;
  });
  const paragraphAlignment = element('div', 'office-slide-paragraph-alignment');
  paragraphAlignment.setAttribute('role', 'group');
  paragraphAlignment.setAttribute('aria-label', tools.label(['段落对齐', 'Paragraph alignment']));
  paragraphAlignment.append(...alignmentControls);
  alignmentControls.forEach(retainEditorFocus);
  if (target.placedText) {
    for (const control of [textIndent, paragraphSpacing, paragraphGaps, paragraphNumbering, paragraphBullets, removeBullet,
      characterSpacing, clearText]) retainEditorFocus(control);
  }
  const currentTransition = object(slide?.transition);
  const transitionType = transitionPreset(currentTransition);
  const optionsForTransition = transitions.some(([type]) => type === transitionType) ? transitions
    : [...transitions, [transitionType, [transitionType, transitionType]] as const];
  const transitionDirections = ['cover', 'pull', 'wipe'].includes(transitionType) ? [...transitionSides, ...transitionCorners]
    : ['push', 'prism', 'box'].includes(transitionType) ? transitionSides
      : ['split', 'zoom'].includes(transitionType) ? [['in', ['向内', 'In']], ['out', ['向外', 'Out']]] as const
        : transitionType === 'strips' ? transitionCorners
          : ['blinds', 'checker', 'comb', 'randomBar', 'doors'].includes(transitionType)
            ? [['horz', ['水平', 'Horizontal']], ['vert', ['垂直', 'Vertical']]] as const : [];
  const transitionCommand = (changes: Fields) => slideCommand('setSlideTransition', {
    patch: true, transition: changes,
  });
  const selectedPages = canvas.selectedPages();
  const pages = selectedPages.includes(slideId) ? slides.filter(page => selectedPages.includes(stringValue(page.id))) : [];
  const mixedTransition = pages.some(page => transitionPreset(object(page.transition)) !== transitionType);
  const chooseTransition = (type: string) => {
    if (!mixedTransition && type === transitionType) return;
    runCommand(pages.length < 2 ? transitionCommand(transitionChoice(type)) : {
      kind: 'document.batch',
      commands: pages.map(page => {
        // Applying one style across a range keeps each page's timing.
        const { durationMs, speed, ...choice } = transitionChoice(type);
        return { ...transitionCommand(choice), slideId: stringValue(page.id) };
      }),
    });
  };
  const changeEffect = (patch: Fields) => runCommand(pages.length < 2 ? transitionCommand(patch) : {
    kind: 'document.batch', commands: pages.map(page => ({ ...transitionCommand(patch), slideId: stringValue(page.id) })),
  });
  const shapeTransition = currentTransition.type === 'zoom'
    ? currentTransition.direction === 'in' ? 'zoom-in' : 'zoom-out' : stringValue(currentTransition.type);
  const transitionOptions = () => {
    const disabled = () => tools.command(['效果选项', 'Effect options'], 'sliders-horizontal', undefined);
    if (!slideId || mixedTransition) return disabled();
    if (transitionType === 'wedge') {
      return tools.select(['形状效果', 'Shape effect'], shapeTransition, [
        ['wedge', ['扇形展开', 'Wedge']], ['zoom-out', ['盒状展开', 'Box out']], ['zoom-in', ['盒状收缩', 'Box in']],
        ['circle', ['圆形', 'Circle']], ['diamond', ['菱形', 'Diamond']], ['plus', ['加号', 'Plus']],
      ], option => {
        const zoom = option.startsWith('zoom-');
        const standard = currentTransition.type === 'zoom' ? 1200 : 1000;
        const durationMs = zoom ? 1200 : 1000;
        const patch = zoom ? { type:'zoom', direction:option.slice(5) } : { type:option, direction:null };
        changeEffect(pages.length < 2 && currentTransition.durationMs === standard ? { ...patch,durationMs } : patch);
      });
    }
    if (transitionType === 'fade' || transitionType === 'cut') {
      return tools.select(['黑场切换', 'Black transition'], currentTransition.throughBlack ? 'black' : 'normal', [
        ['normal', transitionType === 'fade' ? ['平滑', 'Smooth'] : ['无', 'None']], ['black', ['全黑', 'Through black']],
      ], value => changeEffect({ throughBlack: value === 'black' }));
    }
    if (transitionType === 'airplane' || transitionType === 'peelOff') {
      const plane = transitionType === 'airplane';
      return tools.select(['切换方向', 'Transition direction'], currentTransition.invX ? 'reverse' : 'normal', [
        ['normal', plane ? ['向右飞', 'Fly right'] : ['向左', 'Left']],
        ['reverse', plane ? ['向左飞', 'Fly left'] : ['向右', 'Right']],
      ], value => changeEffect({ invX: value === 'reverse' || null }));
    }
    if (transitionType === 'wheel') return tools.select(['辐条数', 'Spokes'], stringValue(currentTransition.spokes) || '4',
      [8, 4, 3, 2, 1].map(count => [String(count), [count + ' 根', count + ' spokes']]),
      value => changeEffect({ spokes: Number(value) }));
    if (transitionType === 'morph') return tools.select(['平滑匹配方式', 'Morph matching'],
      stringValue(currentTransition.morphOption) || 'byObject', morphMatching,
      morphOption => changeEffect({ morphOption }));
    if (!transitionDirections.length) return disabled();
    return tools.select(['切换方向', 'Transition direction'], stringValue(currentTransition.direction),
      [['', ['默认方向', 'Default direction']], ...transitionDirections],
      direction => changeEffect({
        ...(transitionType === 'wipe' ? { type: direction.length === 2 ? 'strips' : 'wipe' } : {}),
        direction: direction || null,
      }));
  };
  const transitionStrip = element('div', 'office-slide-effects slide-transition-strip');
  const { cards } = transitionCards(tools, optionsForTransition, currentTransition, object(slide?.transitionFallback),
    mixedTransition ? undefined : transitionType, chooseTransition, true);
  for (const card of cards) card.disabled = !slideId;
  transitionStrip.append(...cards);
  const activeCard = cards.find(card => card.getAttribute('aria-pressed') === 'true');
  if (activeCard) requestAnimationFrame(() => {
    if (activeCard.isConnected) transitionStrip.scrollLeft = Math.max(0, activeCard.offsetLeft - 2 * activeCard.offsetWidth);
  });
  const transitionGallery = tools.action(['切换图库', 'Transition gallery'], 'panels-top-left', anchor =>
    openTransitionGallery(anchor, tools, optionsForTransition, currentTransition, object(slide?.transitionFallback), mixedTransition, chooseTransition),
  { disabled: !slideId });
  transitionGallery.setAttribute('aria-haspopup', 'dialog');
  const stopTransition = tools.action(['停止切换预览', 'Stop transition preview'], 'square', canvas.stopTransition,
    { disabled: true, compact: true });
  stopTransition.dataset.slidePreviewStop = 'transition';
  const transitionSound = object(currentTransition.sound);
  const previewTransition = tools.action(['预览切换', 'Preview transition'], 'play', canvas.previewTransition,
    { disabled: !slideId || transitionType === 'none' && !transitionSound.resourceId, pressed: false });
  previewTransition.dataset.slideTransitionPreview = '';
  if (slide && !mixedTransition) {
    const previous = slides[slides.findIndex(item => item.id === slide.id) - 1];
    const plan = pptxTransitionPlayback(currentTransition, object(slide.transitionFallback), records(slide.elements), records(previous?.elements));
    if (plan.mode !== 'direct') {
      const label = optionsForTransition.find(([type]) => type === plan.type)?.[1];
      const effect = label ? tools.label(label) : plan.type;
      const pairs = plan.matches.length;
      previewTransition.title = tools.label(plan.mode === 'word' || plan.mode === 'character'
        ? [`平滑切换匹配 ${pairs} 个${plan.mode === 'word' ? '词' : '字符'}，其余淡入`,
          `Morph matches ${pairs} ${plan.mode === 'word' ? 'words' : 'characters'}. Others fade in.`]
        : plan.mode === 'object'
        ? [`平滑切换匹配 ${pairs} 个对象，其余淡入`, `Morph matches ${pairs} objects. Others fade in.`]
        : [`本机预览和放映使用“${effect}”，保留原始切换设置`, `Local preview and playback use ${effect}. Original settings are preserved.`]);
      previewTransition.setAttribute('aria-description', previewTransition.title);
    }
  }
  const pickTransitionSound = (anchor: HTMLElement, loop: boolean) => view.file(
    ['选择切换声音', 'Choose transition sound'], anchor, ['wav'], data => tools.dispatch(
      slideCommand('setSlideTransitionSound', {
        action: { kind: 'start', name: data.name, mimeType: 'audio/wav', dataBase64: data.base64, loop },
      }),
    ),
  );
  const transitionSoundMenu: HTMLButtonElement = tools.menu(['切换声音', 'Transition sound'], 'volume-2', slideId ? [
    tools.item(['清除本页声音操作', 'Clear this slide’s sound action'], currentTransition.sound || currentTransition.stopSound
      ? slideCommand('setSlideTransitionSound', { action: null }) : undefined),
    tools.item(['停止上一段声音', 'Stop the previous sound'], slideCommand('setSlideTransitionSound', { action: { kind: 'stop' } })),
    { label: tools.label(['预设声音', 'Sound presets']), run: () => openTransitionSounds(tools,transitionSoundMenu,transitionSound,
      action => tools.dispatch(slideCommand('setSlideTransitionSound', { action }))) },
    { label: tools.label(['选择 WAV 声音', 'Choose WAV sound']), run: () => pickTransitionSound(transitionSoundMenu, false) },
    { label: tools.label(['选择循环 WAV 声音', 'Choose looping WAV sound']), run: () => pickTransitionSound(transitionSoundMenu, true) },
  ] : []);
  const currentSoundName = stringValue(transitionSound.name) || stringValue(transitionSound.resourceId).split('/').at(-1)
    || tools.label(currentTransition.stopSound ? ['停止上一段声音', 'Stop previous sound'] : ['[无声音]', '[No sound]']);
  const soundLabel = transitionSoundMenu.querySelector('.office-action-label');
  const soundPrefix = transitionSound.unavailable === 'external' ? tools.label(['未加载外部声音 · ', 'External audio not loaded · '])
    : transitionSound.unavailable ? tools.label(['缺少声音引用 · ', 'Missing audio reference · '])
      : transitionSound.loop ? tools.label(['循环 · ', 'Loop · ']) : '';
  const soundSummary = soundPrefix + currentSoundName;
  if (soundLabel) soundLabel.textContent = soundSummary;
  transitionSoundMenu.title = soundSummary;
  transitionSoundMenu.setAttribute('aria-description', soundSummary);
  transitionSoundMenu.classList.add('office-slide-transition-sound');
  const otherSlides = slides.filter(item => item.id !== slideId);
  const openBackground = (anchor: Anchor, dock?: HTMLElement) => {
    const current = canvas.currentSlide();
    const pageId = stringValue(current.id);
    if (!pageId) return;
    const selected = canvas.selectedPages().filter(id => slides.some(item => item.id === id));
    const plan = new Map<string, readonly string[]>([['current', [pageId]]]);
    const panel = element('div', (dock ? 'office-docked-background ' : 'menu ') + 'office-slide-background-picker');
    const title = tools.label(['设置背景格式', 'Format background']);
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', title);
    const form = element('form');
    const scope = element('select');
    const scopeLabel = tools.label(['应用范围', 'Apply to']);
    scope.setAttribute('aria-label', scopeLabel);
    const page = slides.findIndex(item => item.id === pageId) + 1;
    scope.append(new Option(tools.label([`当前第 ${page} 页`, `Current slide (${page})`]), 'current'));
    if (selected.length > 1 || selected.length === 1 && !selected.includes(pageId)) {
      plan.set('selected', selected);
      scope.append(new Option(tools.label([`选中幻灯片（${selected.length} 页）`, `Selected slides (${selected.length})`]), 'selected'));
    }
    if (slides.length > 1) {
      plan.set('all', slides.map(item => stringValue(item.id)));
      scope.append(new Option(tools.label([`整份文稿（${slides.length} 页）`, `Whole presentation (${slides.length})`]), 'all'));
    }
    const fill = object(object(current.background).fill);
    const type = element('select');
    const fillType = tools.label(['填充类型', 'Fill type']);
    type.setAttribute('aria-label', fillType);
    for (const [key, caption] of [
      ['solid', ['纯色填充', 'Solid fill']], ['gradient', ['渐变填充', 'Gradient fill']],
      ['pattern', ['图案填充', 'Pattern fill']], ['image', ['图片填充', 'Picture fill']],
    ] as const) type.append(new Option(tools.label(caption), key));
    type.value = ['gradient', 'pattern', 'image'].includes(stringValue(fill.kind)) ? stringValue(fill.kind) : 'solid';
    const angleLabel = tools.label(['渐变角度', 'Gradient angle']);
    const endLabel = tools.label(['结束颜色', 'End color']);
    const angle = input(angleLabel, stringValue(fill.angle ?? 0), 'number');
    angle.step = 'any';
    const end = input(endLabel, gradientEnd, 'color');
    const patternLabel = tools.label(['图案', 'Pattern']);
    const patternType = element('select');
    patternType.setAttribute('aria-label', patternLabel);
    for (const [key, name] of patternOptions) patternType.append(new Option(tools.label(name), key));
    patternType.value = pattern;
    const colorLabel = tools.label(['背景颜色', 'Background color']);
    const color = input(colorLabel, solidColor(fill.foreground) || solidColor(fill) || gradientStart, 'color');
    if (solidColor(fill.background)) end.value = solidColor(fill.background);
    let paint: SlideColor = slidePaletteColor(object(object(current.background).fill), color.value) ?? { kind: 'solid', color: color.value };
    let endPreview: (() => void) | undefined;
    const stop = () => { endPreview?.(); endPreview = undefined };
    const backgroundValue = (current: SlideColor) => {
      const solid = current.kind === 'solid' ? current : { color: color.value };
      if (type.value === 'gradient') return { kind: 'gradient' as const, angle: Number(angle.value),
        stops: [{ position: 0, ...solid }, ...records(fill.stops).slice(1, -1), { position: 100, color: end.value }] };
      if (type.value === 'pattern') return { kind: 'pattern' as const, preset: patternType.value,
        foreground: { color: solid.color }, background: { color: end.value } };
      return current.kind === 'solid' ? current : null;
    };
    const preview = (current: SlideColor = paint) => {
      stop();
      if (canvas.currentSlide().id !== pageId || type.value === 'image') return;
      const value = backgroundValue(current);
      if (value) endPreview = canvas.previewBackground(value.kind === 'solid' ? slidePaletteCss(value) : value);
    };
    const palette = slideColorPicker(tools.app, {
      theme: object(current.theme), current: paint, automatic: true, transparency: true, custom: false,
      choose: selected => {
        paint = selected;
        if (paint.kind === 'solid') color.value = paint.color;
        preview();
      },
      preview,
    });
    const custom = () => {
      paint = { kind: 'solid', color: color.value.toUpperCase() };
      palette.set(paint);
      preview();
    };
    color.addEventListener('input', custom);
    color.addEventListener('change', custom);
    const actions = element('div', 'office-slide-background-actions');
    const submit = button(tools.label(['应用背景', 'Apply background']), () => {}, undefined, 'primary-button');
    submit.type = 'submit';
    const close = () => { stop(); if (dock) inspect('background'); else tools.app.popups.close() };
    const all = button(tools.label(['全部应用', 'Apply to all']), () => {
      scope.value = 'all';
      form.requestSubmit();
    });
    all.disabled = slides.length < 2;
    const reset = button(tools.label(['重置本页背景', 'Reset current slide background']), () => {
      if (canvas.currentSlide().id !== pageId) return;
      stop();
      if (!dock) tools.app.popups.close();
      runCommand({ kind: 'presentation.setSlideBackground', slideId: pageId, background: null });
    });
    reset.disabled = !current.directBackground;
    const pin = button(tools.label(['固定到右侧', 'Dock on right']), () => {
      tools.app.popups.close();
      inspect('background');
    }, 'panel-right');
    const fillFields = element('div', 'slide-background-fields');
    const pictureFields = element('div', 'office-row');
    const targets = () => plan.get(scope.value) ?? [];
    pictureFields.append(backgroundPicture('stretch', targets), backgroundPicture('tile', targets));
    const startField = controlField(colorLabel, color);
    const endField = controlField(endLabel, end);
    const angleField = controlField(angleLabel, angle);
    const patternField = controlField(patternLabel, patternType);
    const options = element('div', 'office-slide-background-actions');
    options.append(reset, all);
    actions.append(button(tools.app.tr('cancel'), close), submit);
    fillFields.append(palette.root, startField, endField, angleField, patternField);
    const refresh = () => {
      const picture = type.value === 'image';
      pictureFields.hidden = !picture;
      fillFields.hidden = picture;
      angleField.hidden = type.value !== 'gradient';
      endField.hidden = type.value === 'solid';
      patternField.hidden = type.value !== 'pattern';
      submit.disabled = picture;
      scope.disabled = scope.options.length === 1;
      all.disabled = picture || slides.length < 2;
      stop();
    };
    type.addEventListener('change', () => { refresh(); preview() });
    for (const field of [patternType, end, angle]) {
      field.addEventListener('input', () => preview());
      field.addEventListener('change', () => preview());
    }
    refresh();
    if (!dock) form.append(pin);
    form.append(controlField(scopeLabel, scope), controlField(fillType, type), fillFields, pictureFields, options, actions);
    form.addEventListener('submit', event => {
      event.preventDefault();
      const pages = plan.get(scope.value);
      if (!pages?.length || canvas.currentSlide().id !== pageId || type.value === 'image') return;
      const background = backgroundValue(paint);
      const commands = pages.map(slideId => ({ kind: 'presentation.setSlideBackground', slideId, background }));
      rememberSlideColor(tools.app, paint);
      stop();
      if (!dock) tools.app.popups.close();
      tools.app.act(() => tools.dispatch(commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands }));
    });
    panel.append(form);
    if (dock) {
      dock.append(panel);
      return stop;
    }
    const location = anchor instanceof HTMLElement ? anchor.getBoundingClientRect() : anchor;
    tools.app.popups.open(location, panel, true, false, 'bottom', stop);
    scope.focus({ preventScroll: true });
    return undefined;
  };
  const backgroundPicker = tools.action(['设置背景格式', 'Format background'], 'palette', anchor => openBackground(anchor), { disabled: !slideId });
  backgroundPicker.setAttribute('aria-haspopup', 'dialog');
  const scopedTheme = (control: HTMLButtonElement, description: Caption) => {
    const label = tools.label(description);
    control.setAttribute('aria-description', label);
    control.dataset.hint = (control.getAttribute('aria-label') ?? '') + ' · ' + label;
    return control;
  };
  const fileAction = (caption: Caption, glyph: string, extensions: string[], kind: string, extra: Fields = {}, available = Boolean(slideId)) => tools.action(caption, glyph,
    anchor => view.file(caption, anchor, extensions, data => tools.dispatch(insert(kind, { name: data.name, mimeType: data.mime, dataBase64: data.base64, ...extra }))), { disabled: !available });
  const pictureSlideImport = () => {
    const caption: Caption = ['图片逐页导入','Import pictures to separate slides'];
    return tools.action(caption,'images',anchor => view.files(caption,['png','jpg','jpeg','gif'],async images => {
      // The selection may have moved since the ribbon was built. Use the
      // page captured by the file picker, which invalidates on navigation.
      const active = stringValue(canvas.currentSlide().id);
      const position = slides.findIndex(page => page.id === active);
      if (position < 0) throw new Error(tools.label(['当前页已更改，请重新选择图片', 'Slide changed. Select the pictures again.']));
      await tools.dispatch(slideCommand('importPictureSlides', {
        slideId: active, images: images.map(({name,mime,base64}) => ({name,mimeType:mime,dataBase64:base64})),
      }));
      view.navigate(position + 2);
    }, anchor),{ disabled:!slideId });
  };
  const backgroundPicture = (mode: 'stretch' | 'tile', targets?: () => readonly string[]) => {
    const caption: Caption = mode === 'stretch' ? ['图片填充', 'Picture fill'] : ['纹理填充', 'Texture fill'];
    return tools.action(caption, mode === 'tile' ? 'grid-3x3' : 'image-plus', anchor => view.file(caption, anchor, ['png', 'jpg', 'jpeg', 'gif'],
      async data => {
        const pages = targets ? targets() : [slideId];
        if (!pages.length || canvas.currentSlide().id !== slideId) return;
        const background = { mode, mimeType: data.mime, dataBase64: data.base64 };
        const commands = pages.map(slideId => ({ kind: 'presentation.setSlideBackgroundImage', slideId, background }));
        await tools.dispatch(commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands });
      }),
    { disabled: !slideId });
  };
  const attachFile = (anchor: HTMLElement) => view.file(['插入附件', 'Insert attachment'], anchor, [], data =>
    tools.dispatch(slideCommand('addAttachment', { bounds: availableObjectBounds(), fileName: data.name,
      base64: data.base64, previewBase64: attachmentThumbnail(data.name) })));
  const createNote = (anchor:HTMLElement) => {
    const title=tools.label(['新建文本附件','Create text attachment']);
    tools.app.form(anchor.getBoundingClientRect(),[
      {id:'filename',label:tools.label(['文件名','File name']),value:tools.label(['说明.txt','Notes.txt'])},
      {id:'body',label:tools.label(['文本内容','Text']),type:'textarea'},
      {id:'icon',label:tools.label(['图标','Icon']),value:'note',options:[
        {label:tools.label(['笔记','Note']),value:'note'},{label:tools.label(['文档','Document']),value:'document'},
      ]},
    ],values=>{
      const name=values.filename?.trim();
      if(!name||/[\\/]/u.test(name))throw new Error(tools.label(['请填写有效文件名','Enter a valid file name']));
      const fileName=/\.txt$/iu.test(name)?name:name+'.txt';
      const content=new TextEncoder().encode(values.body??'');
      return tools.dispatch(slideCommand('addAttachment',{bounds:availableObjectBounds(),fileName,base64:encodeBase64(content),
        previewBase64:attachmentThumbnail(fileName,values.icon==='note'?'note':'document')}));
    },undefined,undefined,{label:title});
  };
  const symbolControl = slideSymbolPicker(tools,hasTextBody&&!hasMath
    ? glyph=>insertTextToken('symbol',glyph)
    : !keys.length&&slideId?glyph=>slideCommand('addTextShape',{bounds:availableObjectBounds(),
      paragraphs:[{runs:[{text:glyph,fontSize:24}]}]}):undefined,range?canvas.formatting:undefined);
  retainEditorFocus(symbolControl);
  const svgAction = (replace: boolean) => {
    const caption: Caption = replace ? ['替换矢量图形', 'Replace SVG graphic'] : ['矢量图形', 'SVG graphic'];
    return tools.action(caption, replace ? 'image-up' : 'shapes', anchor => view.file(caption, anchor, ['svg'], async ({ name, base64 }) => {
      const picture = await slideSvgFile(base64);
      await tools.dispatch(insert(replace ? 'replaceImage' : 'addImage', { name, ...picture, ...(replace ? { shapeId } : { fitImage: true }) }));
    }), { disabled: !slideId || (replace && !shapeId) });
  };
  const canPaintShapes = Boolean(keys.length) && target.shapes.every(item => !object(item.locks).noSelect);
  const fillShapes = canPaintShapes && target.shapes.every(item => item.type === 'shape' || item.type === 'group');
  const outlineShapes = canPaintShapes && target.shapes.every(item => item.type === 'shape' || item.type === 'connector');
  const canFillShape = keys.length === 1 && fillShapes;
  const canOutlineShape = keys.length === 1 && outlineShapes;
  const authoredFill = object(shape?.fill);
  const shapeGradientStops = records(authoredFill.stops);
  const fillPattern: readonly OfficeOption[] = [
    ['ltHorz', ['水平细线', 'Light horizontal']], ['ltVert', ['垂直细线', 'Light vertical']],
    ['ltDnDiag', ['向下斜线', 'Downward diagonal']], ['ltUpDiag', ['向上斜线', 'Upward diagonal']],
    ['cross', ['交叉线', 'Cross']], ['diagCross', ['交叉斜线', 'Diagonal cross']],
    ['pct25', ['25% 网点', '25% halftone']], ['pct50', ['50% 网点', '50% halftone']],
    ['pct75', ['75% 网点', '75% halftone']],
  ];
  const objectEffects = records(shape?.type === 'table' ? shape.tableEffects : shape?.effects);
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
      && (kind === 'setPictureEffect' ? shape?.canEditPictureEffects === true
        : shape?.type === 'table' ? !shape.tableEffectGraph : shape?.canEditShapeEffects === true);
    return tools.form(caption,glyph,fields,editable ? values =>
      shapeCommand(kind,{ effect:type,settings:values.mode === 'remove' ? null :
        Object.fromEntries(Object.entries(values).filter(([name]) => name !== 'mode')
          .map(([name,value]) => [name,name === 'color' ? value : decimal(value)])) }) : undefined,'position');
  };
  const shapePictureFill = (owner?:HTMLElement) => {
    const allowed = canFillShape && shape?.type === 'shape' && !object(shape?.locks).noSelect;
    const control = tools.action(['形状图片填充','Shape picture fill'],'image-plus',anchor => tools.app.popups.menu(anchor.getBoundingClientRect(),
      (['stretch','tile'] as const).map(mode => {
        const caption: Caption = mode === 'stretch' ? ['选择图片并拉伸','Choose and stretch picture'] : ['选择图片并平铺','Choose and tile picture'];
        return { label:tools.label(caption),icon:mode === 'stretch' ? 'image-plus' : 'grid-3x3',
          run:() => view.file(caption,owner??anchor,['png','jpg','jpeg','gif'],data => dispatch(shapeCommand('setShapePictureFill',
            { fill:{ mode,mimeType:data.mime,dataBase64:data.base64 } }))),
        };
      })),{ disabled:!allowed });
    control.setAttribute('aria-haspopup','menu');
    return control;
  };
  const paintShapes = (change: Fields) => keys.length === 1 ? patchShape(change) : {
    kind: 'document.batch', commands: keys.map(shapeId => slideCommand('setShapeStyle', { shapeId, ...change })),
  };
  const paintShapeOutline = (line:Fields) => paintShapes({line:{
    ...(keys.length===1 && !numeric(object(shape?.line).width) ? {width:1} : {}),...line,
  }});
  const shapeColors = () => [
    colorControl(['形状填充', 'Shape fill'], fillShapes ? sharedValue(target.shapes, item => solidColor(item.fill).toUpperCase()) : undefined,
      fillShapes ? value => runCommand(paintShapes({ fill: { color: value } })) : undefined, 'paint-bucket', {
        shortcut:'fill', ...optionalField('current', keys.length === 1 ? slidePaletteColor(object(shape?.fill)) : undefined), noFill: true, transparency: true,
        apply: paint => runCommand(paintShapes({ fill: paint.kind === 'solid' ? paint : null })),
        preview: paint => canvas.previewObjectColor('fill', paint),
      }),
    colorControl(['形状轮廓', 'Shape outline'], outlineShapes ? sharedValue(target.shapes, item => solidColor(object(item.line).color).toUpperCase()) : undefined,
      outlineShapes ? value => runCommand(paintShapeOutline({color:value})) : undefined, 'pen-line', {
        shortcut:'line', ...optionalField('current', keys.length === 1 ? slidePaletteColor(object(shape?.line)) : undefined), transparency: true,
        apply: paint => { if (paint.kind === 'solid') runCommand(paintShapeOutline(paint)) },
        preview: paint => canvas.previewObjectColor('line', paint),
      }),
  ];
  const shapeOutlineOptions = () => slideShapeOutline(tools,target.shapes,line=>paintShapes({line}));
  const shapeFills = (owner?:HTMLElement) => [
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
    } }) : undefined, 'position'),
    tools.form(['图案填充', 'Pattern fill'], 'grid', [
      field('preset', ['图案', 'Pattern'], fillPattern.find(([preset]) => preset === authoredFill.preset)?.[0] ?? 'ltDnDiag', 'text', fillPattern),
      field('foreground', ['前景色', 'Foreground'], solidColor(authoredFill.foreground ?? authoredFill), 'color'),
      field('background', ['背景色', 'Background'], solidColor(authoredFill.background ?? '#ffffff'), 'color'),
    ], canFillShape ? values => patchShape({ fill: { kind: 'pattern', preset: values.preset,
      foreground: { ...object(authoredFill.foreground), color: values.foreground },
      background: { ...object(authoredFill.background), color: values.background },
    } }) : undefined, 'position'),
    shapePictureFill(owner),
    ...(canFillShape && authoredFill.kind === 'gradient' && shapeGradientStops.length ? [
      tools.action(['编辑渐变色标','Edit gradient stop'],'sliders-horizontal',anchor =>
        tools.app.popups.menu(anchor,shapeGradientStops.map((stop,index)=>{
          const position=numeric(stop.position),transparency=numeric(stop.transparency);
          const color=solidColor(stop).toUpperCase();
          return {
            label:tools.label(['色标 '+(index+1),'Stop '+(index+1)])+' · '+position+'% · '+color,
            run:()=>tools.app.form(anchor.getBoundingClientRect(),[
              {id:'position',type:'number',step:'any',value:String(position),label:tools.label(['位置 (%)','Position (%)'])},
              {id:'transparency',type:'number',step:'any',value:String(transparency),label:tools.label(['透明度 (%)','Transparency (%)'])},
              {id:'color',type:'color',value:color,label:tools.label(['色标颜色','Stop color'])},
            ],async values=>{
              const patch: { index: number; position?: number; transparency?: number; color?: string } = { index };
              const offset=decimal(values.position),alpha=decimal(values.transparency);
              const low=index ? numeric(itemAt(shapeGradientStops, index-1).position) : 0;
              const high=index+1<shapeGradientStops.length ? numeric(itemAt(shapeGradientStops, index+1).position) : 100;
              if (!(low<=offset && offset<=high)) throw new Error(tools.label([
                '色标位置范围为 '+low+'% 至 '+high+'%','Stop position must be between '+low+'% and '+high+'%']));
              if (!(0<=alpha && alpha<=100)) throw new Error(tools.label(['透明度范围为 0% 至 100%','Transparency must be 0% to 100%']));
              if(offset!==position)patch.position=offset;
              if(alpha!==transparency)patch.transparency=alpha;
              if(values.color !== undefined && values.color.toUpperCase()!==color)patch.color=values.color;
              if(Object.keys(patch).length>1)await dispatch(patchShape({gradientStop:patch}));
            }),
          };
        }))),
    ] : []),
    ...(authoredFill.kind === 'image' ? [tools.form(['调整图片填充', 'Adjust picture fill'], 'crop', [
      lengths('left',['左侧裁切 (%)','Crop left (%)'],object(authoredFill.sourceBounds).l),
      lengths('top',['顶部裁切 (%)','Crop top (%)'],object(authoredFill.sourceBounds).t),
      lengths('right',['右侧裁切 (%)','Crop right (%)'],object(authoredFill.sourceBounds).r),
      lengths('bottom',['底部裁切 (%)','Crop bottom (%)'],object(authoredFill.sourceBounds).b),
      lengths('transparency',['填充透明度 (%)','Fill transparency (%)'],authoredFill.transparency),
    ], canFillShape && !authoredFill.layeredOpacity ? values => shapeCommand('setShapePictureFill',{fill:{
      crop:{left:decimal(values.left),top:decimal(values.top),right:decimal(values.right),bottom:decimal(values.bottom)},
      transparency:decimal(values.transparency),
    }}) : undefined,'position')] : []),
    tools.command(['无填充', 'No fill'], 'ban', canFillShape ? patchShape({ fill: null }) : undefined),
    tools.action(['重置样式','Reset style'],'rotate-ccw',anchor=>tools.app.popups.menu(anchor,[
      {label:tools.label(['恢复继承填充','Inherit fill']),disabled:!canFillShape,run:()=>runCommand(patchShape({reset:'fill'}))},
      {label:tools.label(['恢复继承轮廓','Inherit outline']),disabled:!canOutlineShape,run:()=>runCommand(patchShape({reset:'line'}))},
      {label:tools.label(['移除主题样式引用','Remove theme style']),disabled:!shape?.styleInheritance,run:()=>runCommand(patchShape({reset:'theme'}))},
    ]),{disabled:!canFillShape&&!canOutlineShape}),
  ];
  const objectStyle = () => keys.length > 1 ? tools.group(['形状样式','Shape styles'],...shapeColors())
    : tools.group(['形状样式','Shape styles'],tools.rows([...shapeColors(),...(canOutlineShape ? [shapeOutlineOptions()] : [])],shapeFills()));

  const sections = records(presentation.sections);
  const explicitSection = sections.findIndex(section => section.id === target.sectionId);
  const sectionIndex = explicitSection >= 0 ? explicitSection
    : sections.findIndex(section => isList(section.slideIds) && section.slideIds.includes(slideId));
  const selectedSection = sections[sectionIndex];
  const sectionId = stringValue(selectedSection?.id);
  const previousSectionId = stringValue(sections[sectionIndex - 1]?.id);
  const nextSectionId = sectionIndex >= 0 ? stringValue(sections[sectionIndex + 1]?.id) : '';
  const allSectionIds = sections.map(section => stringValue(section.id)).filter(Boolean);
  const sectionSettings = tools.action(['管理分节', 'Manage section'], 'panels-top-left', anchor => tools.app.popups.menu(anchor, [
    { label: tools.label(['新增节', 'Add section']), disabled: !slideId, icon: 'plus',
      run: () => tools.app.form(anchor, [{ id: 'name', label: tools.label(['节名称', 'Section name']) }],
        values => tools.dispatch({ kind: 'presentation.addSection', startSlideId: slideId, name: values.name?.trim() ?? '' })) },
    { label: tools.label(['重命名分节', 'Rename section']), disabled: !sectionId, icon: 'pencil',
      run: () => tools.app.form(anchor, [{ id: 'name', label: tools.label(['节名称', 'Section name']), value: stringValue(selectedSection?.name) }],
        values => tools.dispatch({ kind: 'presentation.updateSection', sectionId, name: values.name?.trim() ?? '' })) },
    tools.item(['分节上移', 'Move section earlier'], previousSectionId ? { kind: 'presentation.moveSection', sectionId, position: sectionIndex - 1 } : undefined),
    tools.item(['分节下移', 'Move section later'], nextSectionId ? { kind: 'presentation.moveSection', sectionId, position: sectionIndex + 1 } : undefined),
    tools.item(['合并到上一节', 'Merge into the previous section'], previousSectionId
      ? { kind: 'presentation.mergeSections', sectionId, targetSectionId: previousSectionId } : undefined),
    tools.item(['合并到下一节', 'Merge into the next section'], nextSectionId
      ? { kind: 'presentation.mergeSections', sectionId, targetSectionId: nextSectionId } : undefined),
    tools.item(['删除空分节', 'Delete empty section'], sectionId && isList(selectedSection?.slideIds) && !selectedSection.slideIds.length
      ? { kind: 'presentation.deleteSection', sectionId } : undefined),
    tools.item(['删除分节', 'Remove section'], previousSectionId
      ? { kind: 'presentation.mergeSections', sectionId, targetSectionId: previousSectionId } : undefined),
    tools.item(['删除所有分节', 'Remove all sections'], allSectionIds.length
      ? { kind: 'document.batch', commands: allSectionIds.map(sectionId => ({ kind: 'presentation.deleteSection', sectionId })) } : undefined),
    { label: tools.label(['全部折叠', 'Collapse all']), disabled: !allSectionIds.length, separated: true,
      run: () => canvas.foldSections(allSectionIds, true) },
    { label: tools.label(['全部展开', 'Expand all']), disabled: !allSectionIds.length,
      run: () => canvas.foldSections(allSectionIds, false) },
  ]), { disabled: !slideId });
  sectionSettings.setAttribute('aria-haspopup', 'menu');
  sectionSettings.dataset.slideSectionId = sectionId;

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
    { ...tools.item(['加粗', 'Bold'], formatText({ bold: boldValue !== true }), 'bold'), checked: boldValue === true },
    { ...tools.item(['斜体', 'Italic'], formatText({ italic: italicValue !== true }), 'italic'), checked: italicValue === true },
    tools.item(['清除文字格式', 'Clear text formatting'], textSelected ? textCommand('clearTextFormatting', { range }) : undefined, 'eraser'),
  ];
  const macShortcuts = navigator.platform.startsWith('Mac');
  const shortcut = macShortcuts ? '⌘' : 'Ctrl+';
  const unavailablePaste = tools.label(['剪贴板中没有可粘贴的内容', 'The clipboard has no content that can be pasted here']);
  const unavailableDelete = tools.label(['此选区中的对象无法删除', 'The objects in this selection cannot be deleted']);
  let tableContext: MenuAction[] = [];
  canvas.context({
    background: container => openBackground(container, container),
    formatBackground: anchor => openBackground(anchor),
    toggleFormat: (kind, apply) => {
      if (!canFormat && !multipleText) return false;
      canvas.formatting.begin();
      if (!canvas.formatting.valid()) return false;
      if (apply) applyFormat(toggleStyles[kind]);
      return true;
    },
    toolbar: () => {
      if (!keys.length && !textSelected) return;
      const panel = element('div', 'office-slide-quick-tools');
      panel.setAttribute('role', 'toolbar');
      panel.setAttribute('aria-label', tools.label(textSelected
        ? ['幻灯片选区格式栏', 'Slide text formatting'] : ['幻灯片对象快捷工具', 'Slide object tools']));
      if (textSelected) {
        const [family, size, bold, italic, underline] = fontControls();
        family.classList.add('office-font-family');
        size.classList.add('office-font-size');
        const color = tools.form(['文字颜色', 'Font color'], 'palette',
          [field('color', ['颜色', 'Color'], solidColor(firstFormat.color) || '#222222', 'color')],
          values => formatText({ color: values.color }), 'position', canvas.formatting);
        color.classList.add('office-compact');
        panel.append(family, size, bold, italic, underline, color);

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
      const paste: MenuAction = { label: tools.label(['粘贴', 'Paste']), icon: 'clipboard-paste', disabled: !clipboard.canPaste,
        disabledReason: unavailablePaste, shortcut: shortcut + 'V', run: () => tools.app.act(clipboard.paste) };
      if (!keys.length) return [
        paste,
        tools.item(['新建幻灯片', 'New slide'], { kind: 'presentation.addSlide', position: index + 1 }, 'plus'),
        { label: tools.label(['版式', 'Layout']), icon: 'layout-template', disabled: !availableLayouts.length, run: () => selectLayout(anchor) },
        tools.item(['重置占位符位置', 'Reset placeholder positions'],
          slideId && object(slide?.layout).partPath ? slideCommand('resetSlidePlaceholders') : undefined, 'rotate-ccw'),
        { label: tools.label(['设置背景格式', 'Format background']), icon: 'palette', run: () => openBackground(anchor) },
        { label: tools.label(['背景另存为图片','Save background as picture']),icon:'image-down',run:()=>tools.app.act(canvas.exportBackground) },
        { label: tools.label(['网格和参考线', 'Grid and guides']), icon: 'grid-2x2', separated: true,
          run: () => shapeGridSettings(tools, viewProperties, editView, canvas.gridOptions) },
        { label: tools.label(['标尺', 'Ruler']), checked: view.show('ruler'), checkedRole: 'menuitemcheckbox',
          run: () => view.toggle('ruler') },
        { label: tools.label(['新建批注', 'New comment']), icon: 'message-square-plus', separated: true,
          run: () => canvas.comments.create(anchor) },
      ];
      const submenu = (caption: Caption, icon: string, children: MenuAction[], reason: Caption): MenuAction => ({
        label: tools.label(caption), icon, children, disabled: children.every(item => item.disabled),
        disabledReason: tools.label(reason), run: () => {},
      });
      return [
        { label: tools.label(['剪切', 'Cut']), icon: 'scissors', disabled: !canDelete, disabledReason: unavailableDelete,
          shortcut: shortcut + 'X', run: () => tools.app.act(clipboard.cut) },
        { label: tools.label(['复制', 'Copy']), icon: 'copy', shortcut: shortcut + 'C', run: () => tools.app.act(clipboard.copy) },
        paste,
        ...(hasTextBody ? [{ label: tools.label(['编辑文字', 'Edit text']), icon: 'type', shortcut: 'F2', separated: true, run: canvas.editText }] : []),
        ...(canVisualCrop ? [{ label: tools.label(['在画布上裁剪', 'Crop on canvas']), icon: 'crop', separated: true, run: canvas.crop }] : []),
        ...(shape && hasChartData && keys.length === 1 ? [{
          label: tools.label(chartDataCaption), icon: 'chart-column-increasing',
          run: () => canvas.chartData(anchor, shape),
        }] : []),
        ...tableContext,
        submenu(['图层顺序', 'Layer order'], 'layers', layerOrder(), keys.length > 1
          ? ['选择单个对象后可调整图层顺序', 'Select one object to change its layer order']
          : ['这一层只有一个对象', 'This is the only object in its layer']),
        ...(keys.length > 1 ? [
          submenu(['对齐对象', 'Align objects'], 'align-horizontal-space-between', alignment(),
            ['选择可移动的页级对象后可对齐', 'Select movable slide objects to align them']),
          { ...groupItem(), disabledReason: tools.label(['组合要求对象位于同一层且允许组合',
            'Grouping requires objects at the same level that allow grouping']) },
        ] : []),
        ...(ungroupShape ? [ungroupItem()] : []),
        ...(shape?.type === 'shape' ? [rotationMenu()] : []),
        { label: tools.label(['设置对象格式', 'Format object']), icon: 'sliders-horizontal', run: canvas.formatObject },
        { ...tools.item(['删除对象', 'Delete object'], deleteSelection, 'trash-2'),
          disabledReason: unavailableDelete, shortcut: macShortcuts ? '⌫' : 'Delete', danger: true },
      ];
    },
  });
  const clipboardButton = (caption: Caption, glyph: string, key: string, run: () => Promise<void>, disabled: boolean, compact = false) => {
    const control = tools.action(caption, glyph, () => tools.app.act(run), { disabled, compact });
    control.dataset.hint = tools.label(caption) + ' · ' + shortcut + key;
    control.dataset.slideClipboardControl = '';
    control.addEventListener('pointerdown', event => { if (event.button === 0) event.preventDefault() });
    return control;
  };
  const pasteSplit = element('div', 'office-slide-insert-split');
  const pasteOptions = tools.action(['粘贴选项', 'Paste options'], 'chevron-down', anchor => {
    tools.app.act(() => clipboard.pasteOptions(anchor));
  }, { compact: true, disabled: !slideId || !clipboard.canPaste });
  pasteOptions.setAttribute('aria-haspopup', 'menu');
  pasteOptions.dataset.slideClipboardControl = '';
  pasteOptions.addEventListener('pointerdown', event => event.preventDefault());
  pasteSplit.append(tools.primary(clipboardButton(['粘贴', 'Paste'], 'clipboard-paste', 'V', clipboard.paste,
    !slideId || !clipboard.canPaste)), pasteOptions);
  const showSplit = element('div', 'office-slide-insert-split');
  const showStartOptions = tools.action(['放映起点', 'Start show from'], 'chevron-down', anchor => tools.app.popups.menu(anchor, [
    { label: tools.label(['从头放映', 'From beginning']), run: () => present('beginning') },
    { label: tools.label(['从当前页放映', 'From current slide']), run: () => present('current') },
  ]), { compact: true, disabled: !slides.length });
  showStartOptions.setAttribute('aria-haspopup', 'menu');
  showSplit.append(tools.primary(tools.action(['从当前页放映', 'From current slide'], 'presentation',
    () => present('current'), { disabled: !slideId })), showStartOptions);
  const brief = (action: HTMLButtonElement, caption: Caption) => {
    const label = action.querySelector('.office-action-label');
    if (label) label.textContent = tools.label(caption);
    return action;
  };
  const currentStart = showSplit.querySelector('button');
  if (currentStart) brief(currentStart, ['当页开始', 'From current']);
  const resetPositions = tools.command(['重置占位符位置', 'Reset placeholder positions'], 'rotate-ccw',
    slideId && object(slide?.layout).partPath ? slideCommand('resetSlidePlaceholders') : undefined);
  const section = tools.form(['新建分节', 'Add section'], 'panels-top-left', [field('name', ['节名称', 'Section name'])], slideId
    ? values => ({ kind: 'presentation.addSection', name: values.name?.trim() ?? '', startSlideId: slideId }) : undefined);
  sectionSettings.replaceChildren(icon('chevron-down'));
  sectionSettings.classList.add('office-compact');
  const homeLayout = layoutAction();
  const layoutArrow = icon('chevron-down');
  layoutArrow.classList.add('office-menu-arrow');
  homeLayout.append(layoutArrow);
  const [fillButton, lineButton] = shapeColors();
  const arrangeMenu = tools.menu(['排列', 'Arrange'], 'layers', [
    ...layerOrder(), ...alignment(), tools.item(['组合', 'Group'], groupShapes), tools.item(['取消组合', 'Ungroup'], ungroupShape),
    rotationMenu(),
  ]);
  const find = tools.primary(tools.action(['查找', 'Find'], 'search', () => view.search()));
  const replaceDeckFont = (caption:Caption=['替换全稿字体', 'Replace presentation fonts']) => tools.form(caption, 'type', [
        field('from', ['原字体', 'Find font'], stringValue(object(masterTheme.fonts).minorLatin)),
        field('to', ['新字体', 'Replace with font']),
        field('scope',['替换范围','Replace in'],'deck','text',[
          ['deck',['整份文稿（含主题）','Entire presentation including themes']],
          ['page',['当前页直接格式','Current slide direct formatting']],
          ['master',['同一母版页面的直接格式','Direct formatting on slides using this master']],
        ]),
      ], slides.length ? ({ from, to, scope }) => ({ kind:'presentation.replacePresentationFonts', from, to,
        ...(scope === 'page' ? {slideId} : scope === 'master' ? {masterPartPath} : {}) }) : undefined);
  const advanced = [
      tools.group(['幻灯片管理', 'Slide management'], tools.rows([
        currentSlideAction(['复制幻灯片', 'Duplicate slide'], 'copy', 'duplicateSlide', !slideId, true),
        deleteSlide,
      ], [
        tools.command(['上移', 'Move earlier'], 'arrow-up', index > 0 ? slideCommand('moveSlide', { position: index - 1 }) : undefined, { compact: true }),
        tools.command(['下移', 'Move later'], 'arrow-down', index >= 0 && index < slides.length - 1 ? slideCommand('moveSlide', { position: index + 1 }) : undefined, { compact: true }),
        tools.command(slide?.hidden ? ['取消隐藏幻灯片', 'Unhide slide'] : ['隐藏幻灯片', 'Hide slide'],
          slide?.hidden ? 'eye' : 'eye-off', slideId ? slideCommand('setSlideHidden', { hidden: !slide?.hidden }) : undefined, { compact: true }),
      ])),
      tools.group(['段落设置', 'Paragraph settings'], paragraphNumbering, paragraphBullets, removeBullet, baselineAlignment, paragraphLevel, paragraphGaps),
      tools.group(['字符', 'Characters'], tools.rows([fontStyle], [characterSpacing])),
      tools.group(['文本框', 'Text box'], tools.rows([textInsets, textColumns, verticalAlign], [textDirection, textAutofit]),...(fitAfterEdit?[fitAfterEdit]:[])),
      objectStyle(),
      arrangement(),
      tools.group(['编辑', 'Editing'], tools.action(['替换文字', 'Replace text'], 'replace', canvas.replaceText)),
  ].map(group => ({ ...group, overflow: true }));
  const markedFinal = finalPresentation(presentation);
  const chinese = (toTraditional: boolean) => {
    const control = tools.action(toTraditional ? ['简转繁', 'Simplified to Traditional'] : ['繁转简', 'Traditional to Simplified'],
      'languages', () => tools.app.act(async () => {
        const { slideChineseEdits } = await import('./slide-chinese-engine.js');
        if (!slide) return;
        const blocks = reviewBlocks(slide,keys.length ? target.shapes : undefined,tableRange?.cells ?? (textCell?[textCell]:undefined));
        if (blocks.length===1 && target.editorParagraphs) itemAt(blocks, 0).paragraphs=target.editorParagraphs;
        const commands = slideChineseEdits(blocks, linkRange, toTraditional);
        if (commands.length) await tools.dispatch(commands.length===1 ? itemAt(commands, 0) : {kind:'document.batch',commands});
      }), { disabled: !slideId || markedFinal || Boolean(target.placedText)
        || (keys.length>0 && !reviewBlocks(slide??{},target.shapes).length) });
    control.dataset.hint += tools.label(linkRange ? [' · 所选文字', ' · Selected text'] :
      keys.length ? [' · 所选对象', ' · Selected objects'] : [' · 当前页', ' · Current slide']);
    return control;
  };
  const shows = slideCustomShows(tools, customShows, slides, index + 1, showSlides, present);
  const painter = (continuous: boolean) => {
    const cell = shape?.type === 'table';
    const color = solidColor(firstFormat.color);
    const family = familyValue(firstFormat);
    const size = Number(sizeValue(firstFormat));
    const style = canFormat && formats.length ? {
      ...(family ? { fontFamily: family } : {}), ...(size >= 1 && size <= 4000 ? { fontSize: size } : {}),
      ...(color ? { color } : {}), bold: Boolean(firstFormat.bold), italic: Boolean(firstFormat.italic),
      underline: firstFormat.underline && firstFormat.underline !== 'none' ? 'single' : 'none',
    } : undefined;
    const caption: Caption = continuous ? ['连续格式刷', 'Repeat format painter'] : ['格式刷', 'Format painter'];
    const arm = (repeat: boolean) => canvas.brush('format', repeat, style, cell || Boolean(range && range.start !== range.end));
    const button = tools.action(caption, continuous ? 'paint-roller' : 'paintbrush', () => arm(continuous), {
      disabled: canvas.activeBrush !== 'format' && (keys.length !== 1 || shape?.type === 'chart' || cell && !style),
      pressed: canvas.activeBrush === 'format' && Boolean(canvas.continuousBrush) === continuous,
    });
    button.addEventListener('pointerdown', event => { if (!event.button) event.preventDefault() });
    if (!continuous) button.addEventListener('click', event => {
      if (event.detail !== 2) return;
      event.stopImmediatePropagation();
      arm(true);
    }, true);
    return button;
  };
  const penColor = stringValue(showSettings.penColor).toLowerCase() || '#d42d42';
  const laserColor = stringValue(showSettings.laserColor).toLowerCase() || '#f23645';
  const optionalFlag = (value:unknown)=>value===undefined?'default':value?'yes':'no';
  const showFlagChoices:OfficeOption[]=[['default',['文件默认','File default']],...binary];
  const showSetup = tools.form(['设置放映', 'Set up show'], 'settings-2', [
        field('selection', ['放映范围', 'Show slides'], showChoice, 'text', showOptions),
        {...field('start', ['起始页', 'From slide'], String(numeric(showSelection.start) || 1), 'number'),enabledWhen:{id:'selection',value:'range'}},
        {...field('end', ['结束页', 'To slide'], String(numeric(showSelection.end) || slides.length), 'number'),enabledWhen:{id:'selection',value:'range'}},
        field('mode', ['放映类型', 'Show mode'], stringValue(showSettings.mode) || 'present', 'text', showModes),
        field('loop', ['循环播放', 'Loop continuously'], showSettings.loop === true ? 'yes' : 'no', 'text', binary),
        field('timings', ['使用换页计时', 'Use slide timings'], onOff(showSettings.useTimings), 'text', binary),
        field('animations', ['显示对象动画', 'Show object animations'], onOff(showSettings.showAnimation), 'text', binary),
        field('penColor',['绘图笔颜色','Pen color'],penColor,'color'),
        { ...field('presenter',['使用演讲者视图','Use presenter view'],'no','text',binary),
          get disabled(){return canvas.displayPicker.disabled || canvas.displayPicker.options.length<2},
          get value(){return canvas.preferPresenter&&!this.disabled?'yes':'no'} },
        field('narration', ['播放旁白', 'Play narration'], showSettings.showNarration === true ? 'yes' : 'no', 'text', binary),
        field('showMediaControls',['显示媒体控件','Show media controls'],optionalFlag(showSettings.showMediaControls),'text',showFlagChoices),
        field('showBrowseStatus',['浏览模式页码','Slide counter in browse mode'],optionalFlag(showSettings.showBrowseStatus),'text',showFlagChoices),
        field('laserColor',['激光笔颜色','Laser pointer color'],laserColor,'color'),
      ], slides.length ? async values => {
        const command: SlideCommand = {
        kind: 'presentation.setShowProperties', mode: values.mode, loop: values.mode==='kiosk' || values.loop === 'yes',
        useTimings: values.mode==='kiosk' || values.timings === 'yes',
        ...(values.penColor?.toLowerCase()!==penColor ? {penColor:values.penColor} : {}),
        ...(values.laserColor?.toLowerCase()!==laserColor ? {laserColor:values.laserColor} : {}),
        showMediaControls:values.showMediaControls==='default'?null:values.showMediaControls==='yes',
        showBrowseStatus:values.showBrowseStatus==='default'?null:values.showBrowseStatus==='yes',
        showAnimation: values.animations === 'yes', showNarration: values.narration === 'yes',
        selection: values.selection === 'range' ? { kind: 'range', start: Number(values.start), end: Number(values.end) }
          : values.selection?.startsWith('show:') ? { kind: 'customShow', id: values.selection.slice(5) } : { kind: 'all' },
        };
        return { ...command, presenterPreference: values.presenter === 'yes' };
      } : undefined, 'element', undefined, canvas.overlayFocus);
  const tabs = [
    tools.tab('home', ['开始', 'Home'],
      { ...tools.group(['剪贴板', 'Clipboard'],
        tools.rows([painter(false)], [painter(true)]), pasteSplit,
        tools.rows([clipboardButton(['剪切', 'Cut'], 'scissors', 'X', clipboard.cut,
          clipboard.pages ? !clipboard.canCutPages : !canDelete && !clipboard.text, true)],
          [clipboardButton(['复制', 'Copy'], 'copy', 'C', clipboard.copy, !keys.length && !clipboard.text && !clipboard.pages, true)])), priority: 2, narrowPriority: 5 },
      { ...tools.group(['放映', 'Slide show'], showSplit), priority: 4 },
      { ...tools.group(['幻灯片', 'Slides'], newSlideControl(), tools.primary(homeLayout),
        tools.rows([brief(resetPositions, ['重置', 'Reset'])], [brief(section, ['节', 'Section']), sectionSettings])), priority: 2, narrowPriority: range || keys.length ? 5 : 7 },
      { ...tools.group(['字体', 'Font'], fonts), priority: 4, narrowPriority: 6 },
      tools.group(['段落', 'Paragraph'], tools.rows([
        listSplit(false), listSplit(true), indentStep(false), indentStep(true), quickSpacing,
      ], [paragraphAlignment, textIndent, paragraphSpacing])),
      tools.group(['绘图', 'Drawing'], shapeMenu,
        tools.action(['文本框', 'Text box'], 'type', () => canvas.draw({ kind: 'textBox' }),
          { disabled: !slideId, pressed: canvas.drawing?.kind === 'textBox' }), insertContent('picture'), arrangeMenu,
        fillButton, lineButton),
      { ...tools.group(['查找与选择', 'Find and select'], find,
        tools.rows([tools.action(['查找下一个','Find next'],'search',canvas.findNext),
          tools.action(['替换','Replace'],'replace',canvas.replaceText),replaceDeckFont(['替换字体','Replace fonts'])],
          [objectSelectionMenu(),selectionPane()])), priority: 4 },
      ...advanced),
    tools.tab('insert', ['插入', 'Insert'],
      tools.group(['幻灯片', 'Slides'], newSlideControl(),
        currentSlideAction(['复制幻灯片', 'Duplicate slide'], 'copy', 'duplicateSlide', !slideId)),
      tools.group(['批注与链接', 'Comments and links'], comments.create(), link, ...(replaceSelection?[replaceSelection]:[]), actionSettings),
      tools.group(['二维码', 'QR code'], tools.action(['插入二维码', 'Insert QR code'], 'qr-code', canvas.insertQr, { disabled: !slideId })),
      tools.group(['图示', 'SmartArt'],
        slideDiagramPicker(tools,!!slideId,canConvertPictures?target.shapes:[],object(object(slide?.theme).colors),(layout,labels)=>{
          if (layout==='picture') return slideCommand('convertPicturesToDiagram', { shapeIds: target.shapes.map(item=>stringValue(item.id)) });
          if (shape && target.shapes.length === 1 && pptxPlaceholderContent(shape).includes('diagram')) {
            return slideCommand('convertListToDiagram', { placeholderId:stringValue(shape.id), layout, labels });
          }
          const shapeId = nextShapeId();
          return { kind: 'document.batch', commands: [
            slideCommand('addTextShape', { shapeId, bounds: availableObjectBounds(),
              paragraphs: labels.map(text => ({ runs: [{ text }] })) }),
            slideCommand('convertListToDiagram', { shapeId, layout }),
          ] };
        }),
        tools.command(['将列表转换为图示', 'Convert list to SmartArt'], 'chart-no-axes-combined',
          convertList()),
        tools.command(['将带说明的图片转换为图示', 'Convert captioned pictures to SmartArt'], 'images',
          canConvertPictures ? slideCommand('convertPicturesToDiagram', { shapeIds: target.shapes.map(item => stringValue(item.id)) }) : undefined)),
      tools.group(['关系图','Diagrams'], tools.rows(
        [tools.action(['流程图','Flowchart'],'workflow',()=>applyAndCloseGroup(slideDrawingTemplate('flow',slideId,nextShapeId(),
          availableObjectBounds(),{x:0,y:0,width,height},caption=>tools.label(caption))),{disabled:!slideId})],
        [tools.action(['思维导图','Mind map'],'network',()=>applyAndCloseGroup(slideDrawingTemplate('mind',slideId,nextShapeId(),
          availableObjectBounds(),{x:0,y:0,width,height},caption=>tools.label(caption))),{disabled:!slideId})])),
      tools.group(['页脚', 'Footer'],
        tools.form(['页眉和页脚', 'Header and footer'], 'panel-bottom', [
          field('footer', ['本页页脚文字', 'Footer on this slide'], stringValue(footer?.text)),
          field('showNumber', ['本页幻灯片编号', 'Slide number on this slide'], pageNumber ? 'yes' : 'no', 'text', [
            ['yes', ['显示', 'Show']], ['no', ['隐藏', 'Hide']],
          ]),
          field('dateKind', ['日期和时间', 'Date and time'], dated ? 'auto' : footerDate ? 'fixed' : 'none', 'text', [
            ['none', ['不显示', 'Hidden']], ['fixed', ['固定日期', 'Fixed date']], ['auto', ['自动更新', 'Update automatically']],
          ]),
          field('date', ['固定日期内容', 'Fixed date text'], stringValue(footerDate?.text)),
          field('scope', ['应用范围', 'Apply to'], 'current', 'text', [
            ['current', ['当前页', 'Current slide']], ['all', ['全部幻灯片', 'All slides']],
            ['exceptFirst', ['全部幻灯片，首页不显示', 'All except the first slide']],
          ]),
        ], slideId ? values => {
          const date = values.dateKind === 'auto' ? new Date().toLocaleDateString()
            : values.dateKind === 'fixed' ? values.date?.trim() : null;
          if (values.dateKind === 'fixed' && !date) throw new Error(tools.label(['请输入固定日期', 'Enter a fixed date']));
          const fields = { showNumber: values.showNumber === 'yes', footer: values.footer?.trim() || null, date,
            ...(date ? { dateAutomatic: values.dateKind === 'auto' } : {}) };
          if (values.scope === 'current') return slideCommand('setSlideFooter',fields);
          return { kind: 'document.batch', commands: slides.map((page,i) => slideCommand('setSlideFooter', {
            slideId: stringValue(page.id), ...(i === 0 && values.scope === 'exceptFirst' ? { showNumber:false,footer:null,date:null } : fields),
          })) };
        } : undefined),
        tools.command(['幻灯片页码', 'Slide number'], 'hash', slideId ? slideCommand('setSlideFooter', { showNumber: !pageNumber }) : undefined,
          { pressed: pageNumber }),
        tools.form(['设置页脚', 'Set footer'], 'panel-bottom', [field('footer', ['页脚文字', 'Footer text'], stringValue(footer?.text))],
          slideId ? values => slideCommand('setSlideFooter', { footer: values.footer?.trim() || null }) : undefined)),
      tools.group(['文字与形状', 'Text and shapes'], tools.action(['文本框', 'Text box'], 'type', () => canvas.draw({ kind: 'textBox' }),
        { disabled: !slideId, pressed: canvas.drawing?.kind === 'textBox' }),
      shapeMenu,
      slideWordArtPicker(tools,!!slideId,(text,preset,color,style)=>{
        const shapeId=nextShapeId();
        const create=insert('addTextShape', {
          shapeId,name:tools.label(['艺术字','WordArt']),bounds:availableObjectBounds(),textWarp:{preset},
          paragraphs:[{runs:[{text,fontSize:42,fontFamily:'Arial',bold:true,color}]}],
        });
        return style ? {kind:'document.batch',commands:[create,slideCommand('formatTextRange',{shapeId,style})]} : create;
      }),
      drawConnector,
      slideEquationButton(tools, slideId ? text => slideCommand('insertMath', hasTextBody && !hasMath && range && shapeId
        ? {text,shapeId,range:{start:range.start,end:range.end}} : { text, bounds: availableObjectBounds() }) : undefined),
      formulaGaps.length ? tools.form(['公式间插入文字','Insert text between equations'], 'text', [
        { id:'pair', label:['相邻公式','Adjacent equations'], value:'0', options: formulaGaps.map((gap,i) => {
          const label = (gap.paragraph+1) + ' · ' + gap.left.slice(0,28) + ' … ' + gap.right.slice(0,28);
          return [String(i), [label,label]] as const;
        }) },
        field('text',['文字','Text'],''),
      ], values => shapeCommand('insertTextToken', { token: { kind:'betweenEquations', ...formulaGaps[Number(values.pair)], text:values.text } })) : undefined,
      symbolControl,
      tools.action(['日期字段', 'Date field'], 'calendar-days', () => {
        const today = new Intl.DateTimeFormat('en-US', { year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
        runCommand(insertTextToken('date', today));
      }, { disabled: !hasTextBody || hasMath }),
      tools.action(['页码字段','Slide number field'],'hash',()=>{
        runCommand(insertTextToken('slideNumber'));
      },{disabled:!hasTextBody||hasMath})),
      tools.group(['表格与图表', 'Tables and charts'], insertContent('table'), insertContent('chart')),
      tools.group(['媒体', 'Media'], insertContent('picture'), pictureSlideImport(), slideIconLibrary(tools, slideId, availableObjectBounds), svgAction(false),
        tools.action(['幻灯片截图', 'Slide screenshot'], 'scan', () => tools.app.act(() => canvas.capture()), { disabled: !slideId }),
        tools.menu(['屏幕截图', 'Screen capture'], 'monitor', [
          { label: tools.label(['截取屏幕区域', 'Capture screen region']), disabled: !slideId || !window.mokrew?.captureScreen,
            run: () => tools.app.act(() => canvas.capture('screen')) },
          { label: tools.label(['截屏时隐藏当前窗口', 'Hide this window while capturing']), disabled: !slideId || !window.mokrew?.captureScreen,
            run: () => tools.app.act(() => canvas.capture('hidden')) },
        ]),
        insertContent('video'), insertContent('audio'),
        tools.action(['链接到视频','Link to video'],'link',anchor=>view.file(['选择本机视频','Choose local video'],anchor,
          ['mp4','webm'],data=>tools.dispatch(insert('addVideo',{name:data.name,externalSource:canvas.linkVideo(data)}))),
          {disabled:!slideId})),
      tools.group(['对象', 'Objects'],
        tools.action(['插入对象', 'Insert object'], 'package', anchor => tools.app.popups.menu(anchor, [
          { label: tools.label(['当前支持嵌入附件，不能在幻灯片内编辑源文件', 'Embedded files open externally and cannot be edited in place']), disabled: true, run: () => {} },
          { label: tools.label(['新建文本附件…','Create text attachment…']),icon:'file-plus',run:()=>createNote(anchor) },
          { label: tools.label(['选择文件作为附件…', 'Choose a file to attach…']), icon: 'paperclip', run: () => attachFile(anchor) },
        ]), { disabled: !slideId }),
        tools.action(['插入附件', 'Insert attachment'], 'paperclip', attachFile, { disabled: !slideId }))),
    tools.tab('design', ['设计', 'Design'],
      tools.group(['主题', 'Theme'], slideThemeGallery(tools, themes, stringValue(masterTheme.partPath), slides.length, canvas.previewTheme), scopedTheme(tools.form(['切换演示文稿主题', 'Change presentation theme'], 'palette', [
        field('theme', ['主题', 'Theme'], stringValue(masterTheme.partPath) || themeOptions[0]?.[0], 'text', themeOptions),
      ], themeOptions.length ? ({ theme }) => ({ kind: 'presentation.setPresentationTheme', themePartPath: theme }) : undefined),
      [`整份文稿（${slides.length} 页）`, `Whole presentation (${slides.length})`]),
      tools.action(['从文件套用主题','Apply theme from file'],'folder-open',canvas.chooseDesign,{disabled:!slideId}),
      tools.form(['自定义主题', 'Customize theme'], 'palette', [
        field('accent', [`强调色 1 · 当前母版（${stringValue(slideMaster?.name)}）`, 'Accent 1 · current master'], solidColor(palette.accent1), 'color'),
        field('to', ['统一全稿字体（留空不修改）', 'Unify fonts in deck (blank to keep)']),
      ], masterPartPath && solidColor(palette.accent1) ? values => {
        const colors = { kind: 'presentation.setSlideMasterPalette', masterPartPath, colors: { accent1: values.accent } };
        const to = values.to?.trim();
        return !to ? colors : { kind: 'document.batch', commands: [
          ...(solidColor(palette.accent1).toUpperCase() === values.accent?.toUpperCase() ? [] : [colors]),
          { kind: 'presentation.replacePresentationFonts', all: true, to },
        ] };
      } : undefined),
      slidePaletteGallery(tools,themes,masterPartPath,masterTheme,canvas.previewTheme),
      scopedTheme(tools.form(['更换母版配色', 'Change master palette'], 'swatch-book', paletteFields,
        masterPartPath && paletteFields.length ? values => ({
          kind: 'presentation.setSlideMasterPalette', masterPartPath,
          colors: Object.fromEntries(Object.entries(values).filter(([role, color]) => color.toUpperCase() !== stringValue(palette[role]).toUpperCase())),
        }) : undefined), [`母版 ${stringValue(slideMaster?.name)}`, `Master ${stringValue(slideMaster?.name)}`]),
      tools.command(['恢复母版配色映射','Restore master colour mapping'],'rotate-ccw',
        slideId && activeLayout && slide?.localColorMap === true
          ? slideCommand('setSlideLayout',{layoutPartPath:activeLayout,resetColorMap:true}) : undefined),
      tools.form(['统一字体', 'Unify fonts'], 'case-sensitive', [
        field('to', ['整份文稿的字体（保留符号字体）', 'Font for entire presentation (except symbol fonts)'], stringValue(object(masterTheme.fonts).minorLatin)),
      ], slides.length ? ({ to }) => ({ kind: 'presentation.replacePresentationFonts', all: true, to }) : undefined),
      replaceDeckFont()),
      tools.group(['版式与母版', 'Layout and master'], layoutAction(), slideDesignMenu(view, presentation, slide),
        tools.action(['幻灯片母版', 'Slide Master'], 'panels-top-left', () => enterMaster('slide'), { disabled: !masterPartPath })),
      tools.group(['幻灯片大小', 'Slide size'], tools.menu(['宽高比', 'Aspect ratio'], 'ratio', [
        tools.item(['宽屏 16:9', 'Widescreen 16:9'], { kind: 'presentation.setSlideSize', width: 12_192_000, height: 6_858_000, type: 'screen16x9' }),
        tools.item(['标准 4:3', 'Standard 4:3'], { kind: 'presentation.setSlideSize', width: 9_144_000, height: 6_858_000, type: 'screen4x3' }),
      ]), customSlideSize, sizeSummary),
      tools.group(['本页背景', 'Current slide background'], backgroundPicker,
        tools.command(['隐藏背景图形', 'Hide background graphics'], 'eye-off', slideId
          ? slideCommand('setSlideMasterShapes', { showMasterShapes: slide?.showMasterShapes === false }) : undefined,
        { pressed: slide?.showMasterShapes === false }),
        tools.color(['背景颜色', 'Background color'], solidColor(backgroundFill), slideId ? value => runCommand(slideCommand('setSlideBackground', { background: { color: value } })) : undefined),
        tools.form(['渐变背景', 'Gradient background'], 'palette', [
          field('start', ['起始颜色', 'Start color'], gradientStart, 'color'),
          field('end', ['结束颜色', 'End color'], gradientEnd, 'color'),
          field('angle', ['角度（度）', 'Angle (degrees)'], String(backgroundFill.angle ?? 0), 'number'),
        ], slideId ? values => slideCommand('setSlideBackground', { background: {
          kind: 'gradient', angle: Number(values.angle),
          stops: [
            { position: gradientStops[0]?.position ?? 0, ...optionalField('transparency', gradientStops[0]?.transparency), color: values.start },
            ...gradientStops.slice(1, -1).map(({ position, transparency, color }) => ({ position, ...optionalField('transparency', transparency), color })),
            { position: gradientStops.at(-1)?.position ?? 100, ...optionalField('transparency', gradientStops.at(-1)?.transparency), color: values.end },
          ],
        } }) : undefined),
        tools.form(['图案填充', 'Pattern fill'], 'grid-2x2', [
          field('preset', ['图案', 'Pattern'], pattern, 'text', patternOptions),
          field('foreground', ['前景色', 'Foreground'], solidColor(backgroundFill.foreground) || '#244B5C', 'color'),
          field('background', ['背景色', 'Background'], solidColor(backgroundFill.background) || '#EEF5F1', 'color'),
        ], slideId ? values => slideCommand('setSlideBackground', { background: {
          kind: 'pattern', preset: values.preset, foreground: { color: values.foreground }, background: { color: values.background },
        } }) : undefined),
        tools.command(['恢复版式背景', 'Use layout background'], 'rotate-ccw', slideId ? slideCommand('setSlideBackground', { background: null }) : undefined),
        tools.action(['显示继承标记', 'Show inherited objects'], 'layers', canvas.toggleInheritance, { pressed: canvas.inheritanceVisible, disabled: !slideId })),
      tools.group(['本页背景图片', 'Current slide background picture'], backgroundPicture('stretch'), backgroundPicture('tile'),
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
        } }) : undefined),
        tools.command(['移除背景图片', 'Remove background picture'], 'image-off',
          slideId && ownBackground.kind === 'image' ? slideCommand('setSlideBackgroundImage', { background: null }) : undefined),
        tools.action(['保存背景为图像', 'Save background as image'], 'download', () => tools.app.act(canvas.exportBackground),
          { disabled: !slideId || (backgroundFill.kind === 'image' && !backgroundFill.resourceId) }))),
    tools.tab('transition', ['切换', 'Transitions'],
      tools.group(['切换效果', 'Effects'],
        transitionStrip, transitionGallery,
        tools.select(['切换效果', 'Transition effect'], mixedTransition ? '' : transitionType, optionsForTransition, slideId ? chooseTransition : undefined),
        transitionOptions(),
        transitionType === 'split' ? tools.select(['分割方向', 'Split axis'], stringValue(currentTransition.orientation) || 'horz',
          [['vert', ['左右', 'Left and right']], ['horz', ['上下', 'Top and bottom']]],
          orientation => changeEffect({ orientation })) : undefined,
        previewTransition,
        stopTransition),
      transitionClock(tools, slideId, currentTransition, transitionType, transitionCommand, transitionSoundMenu),
      tools.group(['计时', 'Timing'], tools.command(['应用到全部', 'Apply to all'], 'layers',
        slideId && otherSlides.length ? { kind: 'presentation.applySlideTransition', sourceSlideId: slideId,
          targetSlideIds: otherSlides.map(item => stringValue(item.id)) } : undefined), tools.form(['效果和计时', 'Effect and timing'], 'timer', [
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
          ['*', ['所有其他幻灯片（' + otherSlides.length + ' 页）', 'All other slides (' + otherSlides.length + ')']],
          ...otherSlides.map(item => [stringValue(item.id),
            [`第 ${slides.indexOf(item) + 1} 页`, `Slide ${slides.indexOf(item) + 1}`]] as const),
        ]),
      ], slideId && otherSlides.length ? values => ({
        kind: 'presentation.applySlideTransition', sourceSlideId: slideId,
        targetSlideIds: values.target === '*' ? otherSlides.map(item => stringValue(item.id)) : [values.target],
      }) : undefined))),
    tools.tab('animation', ['动画', 'Animations'],
      ...animationRibbon(tools, slide, keys.length === 1 ? shapeId : '', canvas.activeAnimation,
        canvas.currentSlide, canvas.previewAnimation, canvas.stopAnimation, slides, pages, keys.map(stringValue),width,height,canvas.drawMotion),
      tools.group(['对象动画', 'Object animation'], tools.form(['添加动画', 'Add animation'], 'sparkles', [
        field('preset', ['效果', 'Effect'], 'appear', 'text', animationPresets),
        field('trigger', ['开始', 'Start'], 'onClick', 'text', animationStarts), field('delay', ['延迟（毫秒）', 'Delay (ms)'], '0', 'number'),
        field('duration', ['持续（毫秒）', 'Duration (ms)'], '500', 'number'),
      ], shapeId ? values => shapeCommand('addAnimation', { preset: values.preset, trigger: values.trigger, delayMs: Number(values.delay), durationMs: Number(values.duration) }) : undefined,
      'position', canvas.formatting),
      tools.action(['绘制自定义路径','Draw custom path'],'route',anchor=>{
        const path=(type:MotionDrawing,caption:Caption,disabled=false)=>({label:tools.label(caption),disabled,run:()=>canvas.drawMotion(type,shapeId)});
        tools.app.popups.menu(anchor,[
          path('line',['直线','Line']),path('curve',['曲线','Curve']),path('polygon',['任意多边形','Freeform']),
          path('freehand',['自由曲线','Scribble']),path('outline',['沿自选图形轮廓','Follow shape outline'],
            shape?.type!=='shape'||!shape.geometry||object(shape.geometry).preset==='rect'&&!!shape.text),
        ]);
      },{disabled:keys.length!==1||!shapeId}),
      ...[false,true].map(continuous=>tools.action(continuous?['连续动画刷','Repeat animation painter']:['动画刷', 'Animation Painter'],
        continuous?'paint-roller':'paintbrush', () => canvas.brush('animation',continuous), {
        disabled: canvas.activeBrush !== 'animation' && (keys.length !== 1 || !records(slide?.animations).some(effect => effect.targetShapeId === shapeId
          && !effect.mediaBookmarkTrigger && (!effect.triggerShapeId || effect.triggerShapeId === shapeId))),
        pressed: canvas.activeBrush === 'animation'&&canvas.continuousBrush===continuous,
      })),
      tools.action(['动画窗格', 'Animation pane'], 'list-ordered', () => inspect('animation'), { disabled: !slideId }),
      tools.action(['查看时间轴', 'Inspect timeline'], 'list-tree', canvas.inspectTiming, { disabled: !slideId }),
      ...officeViewTools(view, ['properties']))),
    tools.tab('show', ['放映', 'Slide show'], tools.group(['开始放映', 'Start show'],
      tools.action(['从头放映', 'From beginning'], 'play', () => present('beginning'), { disabled: !slides.length }),
      tools.action(['从当前页放映', 'From current slide'], 'presentation', () => present('current'), { disabled: !slideId }),
      canvas.displayPicker,
      tools.action(['演讲者视图', 'Presenter view'], 'monitor', canvas.presentOnDisplay, { disabled: !slides.length || !window.mokrew?.presentationDisplays }),
      tools.action(['保留放映墨迹', 'Keep slideshow ink'], 'pen-line', canvas.toggleKeepInk, { disabled: !slideId, pressed: canvas.keepInk }),
      shows.menu, tools.action(['倒计时', 'Countdown'], 'timer', canvas.countdown, { disabled: !slideId })),
      tools.group(['录制', 'Recording'],
        tools.action(['演讲实录', 'Record presentation'], 'video', () => canvas.record('show'), { disabled: !slideId }),
        tools.action(['屏幕录制', 'Screen recording'], 'screen-share', () => canvas.record('screen'), { disabled: !slideId })),
      tools.group(['演讲准备', 'Prepare show'],
        tools.action(['演讲备注', 'Speaker notes'], 'notebook-pen', canvas.editNotesPage, { disabled: !slideId }),
        tools.action(['幻灯片切换', 'Slide transitions'], 'panels-top-left', canvas.transitionTab, { disabled: !slideId })),
      tools.group(['设置', 'Set up'], tools.action(['排练计时', 'Rehearse timings'], 'timer', () => canvas.rehearse(), { disabled: !slides.length }),
      showSetup, tools.menu(['放映方式','Slide advance'],'chevron-down',[
        ...([false,true] as const).map(automatic=>({
          label:tools.label(automatic?['自动放映','Use rehearsed timings']:['手动放映','Advance manually']),
          checked: (showSettings.useTimings !== false) === automatic, checkedRole:'menuitemradio' as const,
          disabled:!slides.length || showSettings.mode==='kiosk'&&!automatic,
          run:()=>runCommand({kind:'presentation.setShowProperties',useTimings:automatic}),
        })),
        {label:tools.label(['设置放映方式','Set up slide show']),disabled:!slides.length,run:()=>showSetup.click()},
      ],true),
      tools.action(['排练当前页','Rehearse current slide'],'timer',()=>canvas.rehearse(true),{disabled:!slideId,compact:true}),
      tools.command(['循环播放', 'Loop continuously'], 'repeat', slides.length
        ? { kind: 'presentation.setShowProperties', loop: showSettings.loop !== true } : undefined, { pressed: showSettings.loop === true }),
      tools.command(slide?.hidden ? ['取消隐藏幻灯片', 'Unhide slide'] : ['隐藏幻灯片', 'Hide slide'], 'eye-off',
        slideId ? slideCommand('setSlideHidden', { hidden: !slide?.hidden }) : undefined, { pressed: Boolean(slide?.hidden) })),
      shows.advanced),
    tools.tab('review', ['审阅', 'Review'],
      tools.group(['校对', 'Proofing'], tools.action(['文档比对', 'Compare presentations'], 'columns-2', canvas.comparePresentation),
        tools.rows([chinese(false)], [chinese(true)])),
      tools.group(['保护', 'Protection'], tools.action(['文档加密', 'Encrypt presentation'], 'lock', canvas.protectPresentationCopy),
        tools.command(markedFinal ? ['取消定稿', 'Unmark as final'] : ['定稿', 'Mark as final'], 'file-check', finalCommand(!markedFinal), { pressed: markedFinal })),
      tools.group(['墨迹', 'Ink'],
      tools.action(['画笔', 'Ink pen'], 'pen-line', () => canvas.draw({ kind: 'ink' }), { disabled: !slideId, pressed: canvas.drawing?.kind === 'ink' }),
      tools.action(['荧光笔', 'Highlighter'], 'highlighter', () => canvas.draw({ kind: 'inkHighlighter' }),
        { disabled: !slideId, pressed: canvas.drawing?.kind === 'inkHighlighter' }),
      tools.action(['墨迹颜色和宽度', 'Ink color and width'], 'sliders-horizontal', canvas.inkSettings, { disabled: !slideId }),
      tools.action(['墨迹橡皮擦', 'Ink eraser'], 'eraser', () => canvas.draw({ kind: 'inkEraser' }), { disabled: !slideId, pressed: canvas.drawing?.kind === 'inkEraser' })),
      tools.group(['批注', 'Comments'], comments.create(), ...comments.controls,
        tools.action(['批注窗格', 'Comments pane'], 'message-square', () => inspect('comments'), { disabled: !slideId })),
      tools.group(['辅助功能', 'Accessibility'],
        tools.action(['阅读顺序', 'Reading order'], 'list-ordered', () => inspect('reading-order'), { disabled: !slideId }),
        tools.action(['按阅读顺序复制', 'Copy in reading order'], 'copy', canvas.copyReadingOrder, { disabled: !slideId })),
      tools.group(['文字审阅', 'Text review'],
        tools.action(['当前页拼写检查', 'Spell-check current slide'], 'spell-check', () => canvas.spellPage(), { disabled: !slideId || !window.mokrew?.checkSpelling }),
        tools.action(['设置拼写检查语言','Set proofing language'],'languages',()=>canvas.spellPage(true),{disabled:!slideId || !window.mokrew?.checkSpelling}),
        tools.action(['所选文字的翻译建议', 'Translate selected text'], 'languages', canvas.translateSelection,
          { disabled: !target.textRange || target.textRange.start === target.textRange.end }))),
    tools.tab('view', ['视图', 'View'], tools.group(['幻灯片导航', 'Slide navigation'], view.pageTools),
      tools.group(['显示比例', 'Zoom'], canvas.zoomTools,
        tools.action(['保存当前视图', 'Save current view'], 'save', () => tools.app.act(() =>
          tools.dispatch({kind:'presentation.setViewProperties',...canvas.currentView()})), { disabled: !slideId })),
      tools.group(['演示文稿视图', 'Presentation views'],
        tools.action(['普通', 'Normal'], 'panels-top-left', canvas.focusCanvas, { pressed: true }),
        tools.action(['幻灯片浏览', 'Slide sorter'], 'layout-grid', canvas.openSorter),
        tools.action(['备注页', 'Notes page'], 'notebook-tabs', canvas.editNotesPage, { disabled: !slideId }),
        tools.action(['阅读视图', 'Reading view'], 'book-open', canvas.readMode, { disabled: !slideId }),
        tools.menu(['文稿打开设置', 'Presentation opening settings'], 'settings', [
          { label: tools.label(['建议只读打开', 'Recommend opening read-only']), checked: viewProperties.readOnlyRecommended === true,
            checkedRole: 'menuitemcheckbox' as const, disabled: viewProperties.conflictingRecommendation === true,
            run: () => runCommand({kind:'presentation.setViewProperties', readOnlyRecommended:viewProperties.readOnlyRecommended !== true}) },
          ...([
            ['sldView', ['普通', 'Normal']], ['sldSorterView', ['幻灯片浏览', 'Slide sorter']],
            ['notesView', ['备注页', 'Notes page']], ['outlineView', ['大纲', 'Outline']],
            ['sldThumbnailView', ['缩略图', 'Thumbnails']], ['sldMasterView', ['幻灯片母版', 'Slide master']],
            ['notesMasterView', ['备注母版', 'Notes master']], ['handoutView', ['讲义母版', 'Handout master']],
          ] satisfies [string,Caption][]).map(([lastView,label]) => ({
            label: tools.label(['文件默认视图 · '+label[0], 'File view · '+label[1]]),
            checked: viewProperties.lastView === lastView, checkedRole: 'menuitemradio' as const,
            run: () => runCommand({kind:'presentation.setViewProperties',lastView}),
          })),
        ],true)),
      tools.group(['窗口', 'Window'],
        tools.action(['打开第二视图', 'Open second view'], 'columns-2', canvas.openCompanion),
        tools.menu(['重排窗口', 'Arrange windows'], 'panels-left-bottom', [
          { label: tools.label(['水平平铺', 'Tile horizontally']), run: () => canvas.arrangeViews('horizontal') },
          { label: tools.label(['垂直平铺', 'Tile vertically']), run: () => canvas.arrangeViews('vertical') },
          { label: tools.label(['层叠', 'Cascade']), run: () => canvas.arrangeViews('cascade') },
        ])),
      tools.group(['母版视图', 'Master views'],
        tools.action(['幻灯片母版', 'Slide Master'], 'panels-top-left', () => enterMaster('slide')),
        tools.action(['备注母版', 'Notes Master'], 'notebook-pen', () => enterMaster('notes'),
          { disabled: !records(presentation.notesMasters).length }),
        tools.action(['讲义母版', 'Handout Master'], 'layout-grid', () => enterMaster('handout'),
          { disabled: !records(presentation.handoutMasters).length })),
      tools.group(['显示', 'Show'], ...officeViewTools(view, ['navigation', 'ruler', 'grid']),
        tools.action(['任务窗格', 'Task pane'], 'panel-right', () => view.toggle('properties'), { pressed: view.show('properties') }),
        propertiesPane(), selectionPane()),
      tools.group(['参考线','Guides'],
        snapSettings,
        tools.command(['显示参考线','Show guides'], 'grid-2x2', editView({ showGuides: viewProperties.showGuides !== true,
          guides: guides.length ? guides : [{ orientation: 'vertical', position: Math.round(width / 2) }, { orientation: 'horizontal', position: Math.round(height / 2) }] }),
        { pressed: viewProperties.showGuides === true }),
        tools.form(['添加参考线','Add guide'], 'plus', [field('axis', ['方向','Orientation'], 'vertical', 'text', guideAxes), guideField(width / 2)],
          values => editView({ guides: [...guides, { ...guideAt(values.axis, values.position),
            ...(viewProperties.extendedGuides ? { userDrawn: true } : {}) }], showGuides: true })),
        tools.action(['设置参考线位置','Set guide position'], 'move', anchor => tools.app.popups.menu(anchor, guides.map((guide, at) => ({
          label: guideLabel(guide), disabled: guide.locked === true,
          run: () => tools.app.form(anchor, [{ id: 'position', type: 'number', step: 'any',
            label: tools.label(['位置（pt）','Position (pt)']), ...optionalField('value', guideField(guide.position).value) }],
          values => tools.dispatch(editView({ guides: guides.map((old, index) =>
            index === at ? { ...old, ...guideAt(old.orientation, values.position) } : old) }))),
        }))), { disabled: !guides.length }),
        tools.action(['管理参考线','Manage guides'], 'settings-2', anchor => tools.app.popups.menu(anchor, guides.map((guide, at) => ({
          label: guideLabel(guide), ...(guide.locked ? { icon: 'lock' } : {}), run: () => {},
          children: slideGuideActions(tools.app, anchor, guides, at, guide.orientation === 'horizontal' ? height : width,
            next => tools.dispatch(editView({ guides: next }))),
        }))), { disabled: !guides.length }),
        tools.menu(['删除参考线','Remove guide'], 'minus', guides.map((guide, at) => ({
          label: guideLabel(guide), disabled: guide.locked === true,
          run: () => runCommand(editView({ guides: guides.filter((_, index) => index !== at) })) })))),
      tools.group(['备注', 'Notes'], ...officeViewTools(view, ['notes']),
        slide && object(slide.notes).bodyIssue
          ? tools.action(['讲者备注', 'Speaker notes'], 'notebook-pen', () => tools.app.alert(slideNoteIssue(tools.app, slide)))
          : tools.form(['讲者备注', 'Speaker notes'], 'notebook-pen', [field('text', ['备注', 'Notes'], slide ? slideNotes(slide) : '', 'textarea')],
            slideId ? values => slideCommand('setNotesText', { paragraphs: (values.text ?? '').split('\n').map(text => ({ runs: [{ text }] })) }) : undefined))),
    tools.tab('tools', ['工具', 'Tools'],
      tools.group(['导出', 'Export'], tools.action(['导出当前幻灯片图像', 'Export current slide image'], 'image-down', () => tools.app.act(canvas.exportSlide),
        { disabled: !slideId }), tools.action(['导出幻灯片图片', 'Export slide images'], 'image-down', () => tools.app.act(canvas.exportPageImages),
        { disabled: !slides.length }), tools.action(['导出备注和页面摘要', 'Export notes and outline'], 'file-text', canvas.exportNotes, { disabled: !slides.length }),
      tools.action(['输出为 PDF','Export to PDF'],'file-down',()=>tools.app.act(()=>canvas.publishPresentation('pdf')),{disabled:!slides.length}),
      tools.action(['批量输出图片','Export images in batches'],'images',()=>tools.app.act(()=>canvas.publishPresentation('png')),{disabled:!slides.length}),
      tools.action(['转图片演示文稿','Picture presentation'],'presentation',()=>tools.app.act(()=>canvas.publishPresentation('pictures')),{disabled:!slides.length}),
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
    const rect = drawingBounds(shape?.bounds ?? shape?.transform);
    const rotation = () => tools.form(['旋转', 'Rotate'], 'rotate-cw', [
      field('rotation', ['角度', 'Angle'], String(numeric(shape?.rotation)), 'number'),
    ], keys.length === 1 && !object(shape?.locks).noRot ? values =>
      shapeCommand('setShapeTransform', { bounds: rect, rotation: Number(values.rotation) }) : undefined, 'position', canvas.formatting);
    const cm: Caption = ['厘米', 'cm'];
    const dimensions = () => {
      const locks = object(shape?.locks);
      const fixed = locks.noChangeAspect === true;
      const enabled = keys.length === 1 && !locks.noResize && numeric(rect.width) > 0 && numeric(rect.height) > 0;
      const size = (key: 'width' | 'height', other: 'width' | 'height', caption: Caption) =>
        slideNumber(tools, caption, cm, numeric(rect[key]) / 360000, enabled ? value => {
          const length = Math.round(value * 360000);
          const bounds = { ...rect, [key]: length };
          if (fixed) bounds[other] = Math.round(length * numeric(rect[other]) / numeric(rect[key]));
          runCommand(shapeCommand('setShapeTransform', { bounds }));
        } : undefined, .01);
      return tools.group(['大小', 'Size'], tools.rows([size('height', 'width', ['高度', 'Height'])],
        [size('width', 'height', ['宽度', 'Width'])]),
        slideCheck(tools, ['锁定纵横比', 'Lock aspect ratio'], fixed, enabled
          ? noChangeAspect => runCommand(shapeCommand('setShapeLocks', { locks: { noChangeAspect } })) : undefined));
    };
    const fields = (['x', 'y', 'width', 'height'] as const).map(key => field(key, [{ x: 'X', y: 'Y', width: '宽', height: '高' }[key] + '（英寸）', key + ' (in)'], String(numeric(rect[key]) / 914400), 'number'));
    const mergeOrder = target.shapeOrder?.map(stringValue).filter(id => keys.includes(id)) ?? keys.map(stringValue);
    const consumed = mergeOrder.slice(1);
    const connected = slideTargets(records(slide?.elements)).some(({ shape: item }) => [item.startConnection, item.endConnection]
      .some(reference => keys.includes(stringValue(object(reference).shapeId).split(':').at(-1) ?? '')));
    const animated = records(slide?.animations).some(effect => consumed.includes(stringValue(effect.targetShapeId).split(':').at(-1) ?? ''));
    const canMerge = keys.length >= 2 && selected.length === keys.length && sharedParent && !connected && !animated && target.shapes.every(item => {
      const locks = object(item.locks);
      const bounds = object(item.bounds);
      return item.type === 'shape' && item.textBox !== true && numeric(bounds.width) > 0 && numeric(bounds.height) > 0
        && records(object(item.geometry).paths).some(path => path.fill !== 'none' && path.d)
        && !locks.noMove && !locks.noResize && !locks.noEditPoints && !locks.noChangeShapeType;
    });
    const operations: [SlideMergeOperation, Caption][] = [
      ['union',['联合','Union']], ['combine',['组合图形','Combine']], ['fragment',['拆分','Fragment']],
      ['intersect',['相交','Intersect']], ['subtract',['相减','Subtract']],
    ];
    const merge = tools.action(['合并形状','Merge shapes'], 'combine', anchor => {
      tools.app.popups.menu(anchor, operations.map(([operation,label]) => ({
        label: tools.label(label), run: () => canvas.mergeShapes(anchor, label, operation, mergeOrder),
      })));
    }, { disabled: !canMerge });
    merge.setAttribute('aria-haspopup', 'menu');
    const arrow = icon('chevron-down');
    arrow.classList.add('office-menu-arrow');
    merge.append(arrow);
    const effectOptions=(glyph:boolean)=>shape ? effectGallery(tools,shape,glyph,range,
      shapeCommand,formatText,canvas.previewEffect) : undefined;
    const shapeTools = keys.length > 1 ? tools.tab('shape', ['对象格式', 'Object format'], objectStyle(),
      tools.group(['合并','Merge'], merge), arrangement())
      : tools.tab('shape', shape?.type === 'shape' ? ['绘图工具', 'Drawing tools'] : ['对象格式', 'Object format'],
      arrangement(true), ...(shape?.type === 'shape' ? [tools.group(['插入形状', 'Insert shapes'], shapeMenu, drawConnector)] : []),
      ...(shape?.type === 'shape' ? [tools.group(['形状快速样式', 'Quick shape styles'],
        slideStyleStrip(tools, 'shape', target.shapes, style => canFillShape && canOutlineShape ? patchShape(style) : undefined),
        slideShapeThemeStrip(tools,object(slide?.theme),style=>canFillShape && canOutlineShape ? patchShape(style) : undefined))] : []),
      objectStyle(),
      ...(shape?.type === 'shape' ? [tools.group(['形状效果','Shape effects'],effectOptions(false),tools.rows([
        objectEffect('setShapeEffect','outerShdw',['形状阴影','Shape shadow'],'square-dashed'),
        objectEffect('setShapeEffect','softEdge',['形状软边','Shape soft edges'],'blend'),
      ],[
        objectEffect('setShapeEffect','glow',['形状辉光','Shape glow'],'sun'),
        objectEffect('setShapeEffect','reflection',['形状倒影','Shape reflection'],'flip-vertical'),
      ]))] : []),
      ...(shape?.type === 'shape' ? [pptxDrawing3dRibbon(tools,shape,keys.length === 1,shapeCommand)] : []),
      tools.group(['合并','Merge'],merge),
      ...(hasTextBody ? [tools.group(['艺术字', 'WordArt'],
        slideStyleStrip(tools, 'text', formats, formatCharacters),
        tools.command(['清除艺术字样式','Clear WordArt style'],'eraser',formatCharacters({
          textPaint:{kind:'inherit'},textOutline:{kind:'none'},textEffect:{kind:'outerShdw',settings:null},
        }),{compact:true}),
        tools.rows([textWarp, characterGradient(), characterPattern],
        [characterImage, outline, textStrokeColor(), tools.command(['无文字轮廓', 'No text outline'], 'minus', canFormat && characterOutline.kind
          && characterOutline.kind !== 'none' ? formatText({ textOutline: { kind: 'none' } }) : undefined, { compact: true })])),
        tools.group(['文字效果', 'Text effects'], effectOptions(true),tools.rows([
          textEffect('outerShdw', ['文字阴影', 'Text shadow'], '#321f60'), textEffect('glow', ['文字辉光', 'Text glow'], '#d77820'),
          textEffect('reflection', ['文字反射', 'Text reflection'], '#000000'),
        ], [text3dFormat, text3dRotation]))] : []),
      tools.group(['几何', 'Geometry'], tools.form(['位置与尺寸', 'Position and size'], 'scaling', fields,
        values => shapeCommand('setShapeTransform', { bounds: {
          x: Math.round(Number(values.x) * 914400), y: Math.round(Number(values.y) * 914400),
          width: Math.round(Number(values.width) * 914400), height: Math.round(Number(values.height) * 914400),
        } }),
        'position', canvas.formatting),
      rotation(),
      tools.form(['重命名对象', 'Rename object'], 'pencil', [field('name', ['名称', 'Name'], stringValue(shape?.name))], values => shapeCommand('setShapeName', { name: values.name })),
      tools.action(['更改形状', 'Change shape'], 'shapes', anchor => {
        tools.app.act(() => openSlideShapePicker(tools, anchor, tool => {
          if (tool.kind === 'preset') runCommand(shapeCommand('setShapePreset', { preset: tool.preset }));
        }, () => {}, true));
      }, { disabled: shape?.type !== 'shape' || !shape.geometry || object(shape.locks).noChangeShapeType === true
        || !numeric(rect.width) || !numeric(rect.height) }),
      tools.action(['编辑顶点', 'Edit points'], 'spline', canvas.editPath, {
        disabled: !shapeId || keys.length !== 1 || object(shape?.geometry).kind !== 'custom' || object(shape?.locks).noEditPoints === true,
        ...optionalField('pressed', canvas.editingPath),
      })),
      tools.group(['翻转', 'Flip'], tools.rows([
        tools.command(['向左旋转 90°','Rotate left 90°'],'rotate-ccw',turn(-90)),
        tools.command(['水平翻转', 'Flip horizontal'], 'flip-horizontal', shapeCommand('setShapeTransform', { bounds: rect, flipHorizontal: !shape?.flipHorizontal }),
          { pressed: shape?.flipHorizontal === true }),
      ], [tools.command(['向右旋转 90°','Rotate right 90°'],'rotate-cw',turn(90)),
        tools.command(['垂直翻转', 'Flip vertical'], 'flip-vertical', shapeCommand('setShapeTransform', { bounds: rect, flipVertical: !shape?.flipVertical }),
        { pressed: shape?.flipVertical === true })])),
      tools.group(['导出', 'Export'], tools.action(['导出选中对象图片', 'Export object image'], 'image-down',
        () => { if (shape) tools.app.act(() => canvas.exportObject(shape)) }, { disabled: !shapeId })),
      tools.group(['链接与辅助说明', 'Links and accessibility'],
        tools.form(['替代文字', 'Alternative text'], 'text-cursor-input', [
          field('title', ['标题', 'Title'], stringValue(shape?.title)),
          field('description', ['说明', 'Description'], stringValue(shape?.description), 'textarea'),
        ], values => shapeCommand('setShapeAltText', { title: values.title || null, description: values.description || null })),
        tools.command(['标记为装饰性', 'Mark as decorative'], 'sparkles',
          keys.length === 1 && shape?.type !== 'content-part' ? shapeCommand('setShapeDecorative', { decorative: shape?.decorative !== true }) : undefined,
          { pressed: shape?.decorative === true }),
        objectLink(),
        tools.form(['单击跳转到幻灯片', 'Click to jump to slide'], 'arrow-right-to-line', [
          field('targetSlideId', ['目标页', 'Destination'], stringValue(slides.find(item => item.partPath === clickAction.target)?.id), 'text', slideLinkOptions),
        ], values => shapeCommand('setShapeAction', { action: { kind: 'slide', targetSlideId: values.targetSlideId } })),
        tools.form(['悬停跳转到幻灯片', 'Hover to jump to slide'], 'mouse-pointer-2', [
          field('targetSlideId', ['目标页', 'Destination'], stringValue(slides.find(item => item.partPath === hoverAction.target)?.id), 'text', [
            ['', ['无动作', 'No action']], ...slideLinkOptions,
          ]),
        ], values => shapeCommand('setShapeAction', { event: 'hover', action: values.targetSlideId ? { kind: 'slide', targetSlideId: values.targetSlideId } : null }))));
    if (keys.length === 1 && shape?.type === 'shape') {
      shapeTools.groups.unshift(dimensions());
      if (hasTextBody) for (const group of shapeTools.groups) {
        if (![tools.label(['形状快速样式','Quick shape styles']),tools.label(['形状样式','Shape styles']),
          tools.label(['形状效果','Shape effects']),tools.label(['艺术字','WordArt']),tools.label(['文字效果','Text effects'])].includes(group.caption)) continue;
        for (const control of group.controls) {
          retainEditorFocus(control);
          for (const item of control.querySelectorAll<HTMLButtonElement>('button')) retainEditorFocus(item);
        }
      }
    }
    tabs.push({ ...shapeTools, contextual: true });
    const textGroups = itemAt(tabs, 0).groups.filter(group => [tools.label(['字体', 'Font']), tools.label(['段落', 'Paragraph']),
      tools.label(['字符', 'Characters']), tools.label(['文本框', 'Text box'])].includes(group.caption));
    if (shape?.type === 'shape' && keys.length === 1 && hasTextBody) {
      tabs.push({ ...tools.tab('text', ['文本工具', 'Text tools'], ...textGroups.slice(0, 2),
        ...shapeTools.groups.filter(group => [tools.label(['艺术字', 'WordArt']), tools.label(['文字效果', 'Text effects'])].includes(group.caption)),
        ...shapeTools.groups.filter(group => [tools.label(['形状快速样式','Quick shape styles']),tools.label(['形状样式','Shape styles']),
          tools.label(['形状效果','Shape effects'])].includes(group.caption)),
        ...textGroups.slice(2).map(group => ({ ...group, overflow: false })),
        tools.group(['图示', 'SmartArt'], tools.command(['转换为智能图形','Convert to SmartArt'],
          'chart-no-axes-combined',convertList()))), contextual: true });
    }
    if (shape && target.shapes.every(item => item.type === 'image')) {
      const single = target.shapes.length === 1;
      const replacePicture = () => {
        const standard = fileAction(['替换图片', 'Replace image'], 'image-up', ['png', 'jpg', 'jpeg', 'gif'], 'replaceImage', { shapeId }, single);
        if (!single) return standard;
        const options = tools.action(['图片替换方式','Picture replacement options'],'chevron-down',anchor => {
          const choices = [
            ['retain','保留原有裁剪和大小','Keep crop and size'],
            ['fit','等比适应原框','Fit within frame'],
            ['fill','居中填满原框','Fill frame from center'],
          ] as const;
          tools.app.popups.menu(anchor,choices.map(([replacementMode,zh,en]) => ({
            label:tools.label([zh,en]), run:() => view.file([zh,en],anchor,['png','jpg','jpeg','gif'],file =>
              tools.dispatch(slideCommand('replaceImage',{ shapeId, replacementMode, name:file.name, mimeType:file.mime, dataBase64:file.base64 }))),
          })));
        },{compact:true});
        options.setAttribute('aria-haspopup','menu');
        const group = element('div','office-slide-list-split');
        group.append(standard,options);
        return group;
      };
      const canCrop = target.shapes.every(item => object(item.locks).noCrop !== true);
      const defaultCrop = single ? object(shape?.crop) : {};
      const canRasterEdit = canProcessPictures(target.shapes) && canCrop && target.shapes.every(item => {
        const sources = object(item.pictureSources);
        return !sources.original && !sources.link && !sources.vectorLink;
      });
      const canBatchRotate = !single && target.shapes.every(item => object(item.locks).noRot !== true);
      const batch = (settings: PictureBatchSettings) => slideCommand('processPictures', {
        ...settings, shapeIds: keys,
      });
      const adjust = (mode: AdjustmentMode, glyph: string) => tools.action(pictureModes[mode], glyph,
        () => tools.app.act(() => canvas.adjustPictures(slideId, target.shapes, mode)), {
          disabled: !canRasterEdit || mode === 'turn' && target.shapes.some(item => object(item.locks).noRot === true),
        });
      const layoutPictures = tools.action(['多图排版', 'Arrange pictures'], 'layout-grid',
        () => tools.app.act(() => canvas.layoutPictures(slideId, target.shapes)), {
          disabled: single || !canProcessPictures(target.shapes) || target.shapes.some(picture =>
            object(picture.locks).noMove === true || object(picture.locks).noResize === true
            || !records(slide?.elements).some(item => item.id === picture.id)),
        });
      const carousel = tools.action(['多图轮播', 'Picture carousel'], 'gallery-horizontal',
        () => tools.app.act(() => canvas.layoutPictures(slideId, target.shapes, undefined, true)), {
          disabled: !canProcessPictures(target.shapes) || target.shapes.some(picture =>
            object(picture.locks).noMove === true || object(picture.locks).noResize === true
            || !records(slide?.elements).some(item => item.id === picture.id)),
        });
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
      const stitch = tools.action(['拼接所选图片','Stitch selected pictures'], 'columns-2',
        () => tools.app.act(() => canvas.layoutPictures(slideId, target.shapes, availableObjectBounds())),
        { disabled: single || !canProcessPictures(target.shapes) });
      if (single) stitch.dataset.hint = tools.label(['请按住 Shift 再选择一张图片进行拼接', 'Shift-click another picture to stitch']);
      const exportPictures = (anchor: HTMLElement, mode: PictureExportMode) =>
        openPictureExport(tools.app, anchor, mode, slides, slideId, target.shapes,
          (pictures, settings) => canvas.exportPictureSelection(slideId, pictures, settings));
      const exportSelected = tools.action(['导出所选图片','Export selected pictures'],'image-down',
        anchor => exportPictures(anchor, 'export'), { disabled: !canExportPictures(target.shapes) });
      const batchMenu = tools.action(['批量处理','Picture batch'], 'layers', anchor => tools.app.popups.menu(anchor, [
        { label: tools.label(['导出图片','Export pictures']), disabled: !canExportPictures(target.shapes),
          run: () => exportPictures(anchor, 'export') },
        { label: tools.label(['导出并转换格式','Export and convert']), disabled: !canProcessPictures(target.shapes),
          run: () => exportPictures(anchor, 'convert') },
        { label: tools.label(['导出并重命名','Export and rename']), disabled: !canExportPictures(target.shapes),
          run: () => exportPictures(anchor, 'rename') },
        { label: tools.label(['压缩体积','Compress to size']), disabled: !canRasterEdit,
          run: () => canvas.compressPictures(slideId, keys.map(stringValue), true) },
        ...tableKeys(pictureModes).map(mode => ({
          label: tools.label(pictureModes[mode]),
          disabled: !canRasterEdit || mode === 'turn' && target.shapes.some(item => object(item.locks).noRot === true),
          run: () => tools.app.act(() => canvas.adjustPictures(slideId, target.shapes, mode)),
        })),
      ]));
      const border = object(shape?.line);
      const crop = tools.form(single ? ['裁剪', 'Crop'] : ['批量裁剪', 'Crop selected pictures'], 'crop',
        (['left', 'top', 'right', 'bottom'] as const).map(key => field(key,
          [`${cropSideLabels[key][0]} (%)`, `${cropSideLabels[key][1]} (%)`], String(numeric(defaultCrop[key])), 'number')),
        canCrop ? values => {
          const crop = { left: decimal(values.left), top: decimal(values.top), right: decimal(values.right), bottom: decimal(values.bottom) };
          const commands = target.shapes.map(item => slideCommand('setImageCrop', { shapeId: stringValue(item.id), crop }));
          return single ? itemAt(commands, 0) : { kind: 'document.batch', commands };
        } : undefined, 'position');
      const outline = tools.form(['图片边框', 'Picture border'], 'square', [
        field('color', ['边框颜色', 'Border color'], solidColor(border.color) || '#243f54', 'color'),
        lengths('width', ['边框宽度（pt）', 'Border width (pt)'], numeric(border.width) > 0 ? border.width : 1),
        field('dash', ['线型', 'Line style'], stringValue(border.dash) || 'solid', 'text', [
          ['solid', ['实线', 'Solid']], ['dash', ['虚线', 'Dashed']], ['sysDot', ['点线', 'Dotted']],
        ]),
        lengths('transparency',['边框透明度 (%)','Border transparency (%)'],numeric(border.transparency)),
        field('join',['边框拐角','Line join'],stringValue(border.join)||'miter','text',[
          ['miter',['直角','Miter']],['round',['圆角','Round']],['bevel',['斜角','Bevel']],
        ]),
        field('paint',['边框显示','Border visibility'],'show','text',[
          ['show',['显示边框','Show border']],['none',['无边框','No border']],
        ]),
      ], single ? values => {
        // The form displays defaults for omitted DrawingML properties. Preserve
        // that distinction, including custom dashes, on a color or width edit.
        const transparency = decimal(values.transparency);
        return shapeCommand('setShapeStyle', { line: values.paint==='none'?{noFill:true}:{
          color: (values.color ?? solidColor(border.color) ?? '#243f54').toUpperCase(), width: decimal(values.width),
          ...(values.dash !== (stringValue(border.dash) || 'solid') ? { dash:values.dash } : {}),
          ...(values.join !== (stringValue(border.join) || 'miter') ? { join:values.join } : {}),
          ...(border.transparency !== undefined || transparency !== 0 ? { transparency } : {}),
        } });
      } : undefined, 'position');
      const transparency = tools.form(['图片透明度', 'Picture transparency'], 'blend', [
        lengths('transparency', ['透明度 (%)', 'Transparency (%)'], shape?.transparency),
      ], single ? values => shapeCommand('setImageTransparency', { transparency: decimal(values.transparency) }) : undefined, 'position');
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
      ], canAdjust ? values => shapeCommand('setImageTransparentColor', { color: values.color, sourceOpacity: decimal(values.opacity) }) : undefined, 'position');
      const clearColor = tools.command(['移除透明色', 'Remove transparent color'], 'rotate-ccw', canAdjust && colorKey
        ? shapeCommand('setImageTransparentColor', { color: null }) : undefined, { compact: true });
      const brightness = tools.form(['图片亮度', 'Picture brightness'], 'sun', [lengths('amount', ['亮度 (%)', 'Brightness (%)'], luminance?.brightness)],
        canAdjust ? values => shapeCommand('setImageLuminance', { brightness: decimal(values.amount) }) : undefined, 'position');
      const contrast = tools.form(['图片对比度', 'Picture contrast'], 'contrast', [lengths('amount', ['对比度 (%)', 'Contrast (%)'], luminance?.contrast)],
        canAdjust ? values => shapeCommand('setImageLuminance', { contrast: decimal(values.amount) }) : undefined, 'position');
      const customMonochrome = tools.form(['自定义单色','Custom monochrome'],'palette',[
        field('color',['单色','Color'],'#184b8f','color'),
      ], canAdjust ? values => shapeCommand('setImageLuminance',{mapping:'monochrome',color:(values.color??'#184b8f').toUpperCase()}) : undefined, 'position');
      const recolor = tools.menu(['重新着色','Recolor'],'palette',[
        tools.item(['灰阶','Grayscale'],canAdjust?shapeCommand('setImageLuminance',{mapping:'grayscale'}):undefined),
        tools.item(['蓝色单色','Monochrome blue'],canAdjust?shapeCommand('setImageLuminance',{mapping:'monochrome',color:'#184B8F'}):undefined),
        tools.item(['棕色单色','Monochrome brown'],canAdjust?shapeCommand('setImageLuminance',{mapping:'monochrome',color:'#663A20'}):undefined),
        tools.item(['恢复原色','Restore colors'],canAdjust && effects.some(effect=>['grayscl','duotone'].includes(String(effect.kind)))
          ?shapeCommand('setImageLuminance',{mapping:'none'}):undefined),
      ]);
      const masks = tools.menu(['裁剪样式','Crop to shape'],'shapes',([
        ['rect',['矩形','Rectangle']],['ellipse',['椭圆','Ellipse']],['roundRect',['圆角矩形','Rounded rectangle']],
        ['diamond',['菱形','Diamond']],['triangle',['三角形','Triangle']],['hexagon',['六边形','Hexagon']],
        ['heart',['心形','Heart']],['star5',['五角星','Star']],
      ] as const).map(([preset,caption])=>tools.item(caption,canCrop && !locks.noChangeShapeType
        ?shapeCommand('setShapePreset',{preset}):undefined)));
      const vector = single && Boolean(object(object(shape?.pictureSources).vector).resourceId);
      const graphicPaint = [
        tools.form(['图标填充', 'Graphic fill'], 'paint-bucket',
          [field('color', ['填充颜色', 'Fill color'], '#287864', 'color')],
          values => canvas.prepareSvgPaint(slideId, shape, { channel: 'fill', color: values.color ?? '#287864' }), 'position'),
        tools.form(['图标描边', 'Graphic outline'], 'pen-line',
          [field('color', ['描边颜色', 'Outline color'], '#243f54', 'color'),
            field('width', ['描边宽度（SVG 单位）', 'Outline width (SVG units)'], '1', 'number')],
          values => canvas.prepareSvgPaint(slideId, shape, { channel: 'stroke', color: values.color ?? '#243f54', width: decimal(values.width) }), 'position'),
      ];
      const sameWidth = !single && target.shapes.every(item => object(item.locks).noResize !== true
        && numeric(object(item.bounds).width) > 0 && numeric(object(item.bounds).height) > 0);
      const equalWidth = tools.form(['相同宽度', 'Same width'], 'scaling', [
        field('width',['宽度（pt）','Width (pt)'],String(numeric(object(target.shapes[0]?.bounds).width) / 12700),'number'),
      ], sameWidth ? values => {
        const width = Math.round(decimal(values.width) * 12700);
        if (!Number.isSafeInteger(width) || width <= 0) throw new Error(tools.label(['宽度必须大于零','Width must be positive']));
        return { kind: 'document.batch', commands: target.shapes.map(item => {
          const bounds = drawingBounds(item.bounds);
          const height = Math.round(numeric(bounds.height) * width / numeric(bounds.width));
          return slideCommand('setShapeTransform', { shapeId: stringValue(item.id), bounds: { ...bounds, width, height } });
        }) };
      } : undefined, 'position');
      tabs.push({ ...tools.tab('picture', ['图片工具', 'Picture tools'],
        ...(single ? [dimensions()] : [tools.group(['大小','Size'],equalWidth)]),
        tools.group(['图片', 'Picture'],
          tools.action(['图片压缩', 'Compress pictures'], 'shrink', () => canvas.compressPictures(slideId, keys.map(stringValue))),
          replacePicture(), ...(single && object(object(shape?.pictureSources).vector).resourceId ? [svgAction(true)] : []),
          ...(single ? [cropSplitButton(tools, visualCrop(), crop),masks] : [crop]), insertContent('picture'), carousel,
          rotation(),
          tools.command(['还原原始尺寸', 'Restore original size'], 'rotate-ccw', canResize ? shapeCommand('restoreImageSize') : undefined),
          tools.action(['下载图片源文件', 'Download picture source'], 'download', () => { if (shape) tools.app.act(() => canvas.exportSource(shape)) },
            { disabled: !canAdjust }),
          ...(single && model?.pairedDrawing && cameraFov > 0 && cameraFov < 180 ? [
            tools.form(['三维模型视角', 'Model field of view'], 'camera', [
              lengths('fieldOfView',['视角 (°)，保留静态预览图', 'Field of view (°), keep static preview'],cameraFov),
            ], values => shapeCommand('setObject3d',{aspect:'modelCamera',settings:{fieldOfView:decimal(values.fieldOfView)}})),
          ] : []),
          ...(single && model ? [tools.action(['下载三维模型', 'Download 3D model'], 'download', () => tools.app.act(() => canvas.exportModel(model)))] : []),
          tools.action(['识别图片文字', 'Recognize picture text'], 'scan-text', () => { if (shape) tools.app.act(() => canvas.recognizePicture(shape)) },
            { disabled: !canAdjust })),
        tools.group(['调整', 'Adjust'], pictureAdjustments(tools, canAdjust, luminance, shapeCommand, brightness, contrast),
          tools.rows([transparentColor, clearColor], [removeBackground, compress]),tools.rows([recolor],[customMonochrome])),
        tools.group(['图片样式', 'Picture styles'], single ? pictureStyleTools(tools, shape, shapeCommand) : undefined,
          tools.rows([outline], [transparency])),
        arrangement(true),
        tools.group(['批量处理','Picture batch'], batchMenu, tools.rows([rotateSelected, deskew], [watermark, stitch]), layoutPictures,
          tools.rows([adjust('deskew', 'scan'), adjust('sharpen', 'sun'), adjust('background', 'image-off')],
            [adjust('resize', 'shrink'), adjust('text', 'type'), adjust('watermark', 'stamp')]),
          tools.rows([adjust('crop', 'crop')], [adjust('turn', 'rotate-cw')])),
        ...(vector ? [tools.group(['矢量样式', 'Graphic styles'], ...graphicPaint)] : []),
        ...(single ? [pptxDrawing3dRibbon(tools,shape,true,shapeCommand)] : []),
        ...(single ? [tools.group(['图片效果','Picture effects'],tools.rows([
          objectEffect('setPictureEffect','outerShdw',['图片阴影','Picture shadow'],'square-dashed'),
          objectEffect('setPictureEffect','softEdge',['图片软边','Picture soft edges'],'blend'),
        ],[
          objectEffect('setPictureEffect','glow',['图片辉光','Picture glow'],'sun'),
          objectEffect('setPictureEffect','reflection',['图片倒影','Picture reflection'],'flip-vertical'),
        ]))] : []),
        tools.group(['导出','Export'],exportSelected)), contextual: true });
    }
    if (keys.length === 1 && shape?.type === 'table') {
      const rows = records(shape.rows);
      const columns = records(shape.columns);
      const physicalCells = rows.flatMap(row => records(row.cells));
      const cells = physicalCells.filter(cell => !cell.horizontalMerge && !cell.verticalMerge);
      const activeCell = cells.find(entry => entry.id === target.cellId);
      const cell = activeCell ?? cells[0];
      const cellId = stringValue(cell?.id);
      const row = tableRange?.firstRow ?? numeric(activeCell?.row);
      const col = tableRange?.firstColumn ?? numeric(activeCell?.column);
      const rowId = activeCell && stringValue(rows[row]?.id);
      const columnId = activeCell && stringValue(columns[col]?.id);
      const bottomRow = activeCell && stringValue(rows[tableRange?.lastRow ?? row + Math.max(1, numeric(activeCell.rowSpan)) - 1]?.id);
      const rightColumn = activeCell && stringValue(columns[tableRange?.lastColumn ?? col + Math.max(1, numeric(activeCell.columnSpan)) - 1]?.id);
      const cellCommand = (kind: string, extra: SlidePatch) => cellId ? shapeCommand(kind, { cellId, ...extra }) : undefined;
      const selectionCommand = (kind: string, extra: SlidePatch) => tableRange ? { kind: 'document.batch',
        commands: tableRange.cells.map(cell => slideCommand(kind, { shapeId, cellId: stringValue(cell.id), ...extra })) } : cellCommand(kind, extra);
      const textCells = (tableRange?.cells ?? (activeCell ? [activeCell] : cells)).filter(cell => stringValue(cell.text).length);
      const cellRuns = textCells.flatMap(cell => shapeParagraphs(cell).flatMap(paragraph => records(paragraph.runs)));
      const cellFormats = range && activeCell ? formats : cellRuns;
      const canStyleTableText = activeCell && !tableRange ? canFormat : textCells.length && !object(shape.locks).noTextEdit;
      const tableTextStyle = (style: Fields) => {
        if (activeCell && !tableRange) return formatText(style);
        if (!textCells.length || object(shape.locks).noTextEdit) return;
        return { kind: 'document.batch', commands: textCells.map(cell => slideCommand('formatTextRange', { shapeId, cellId: stringValue(cell.id), style })) };
      };
      const tableOutline = object(cellFormats[0]?.textOutline);
      const tableOutlineWidth = String(slideTextOutlineWidth(tableOutline, 1));
      const setTableText = (caption:Caption, glyph:string, fields:OfficeField[],
        style:(values:Record<string,string>) => Fields) => tools.form(caption,glyph,fields,
          canStyleTableText ? values => tableTextStyle(style(values)) : undefined, 'position',
          range && activeCell ? canvas.formatting : undefined);
      const clearWordArt = tableTextStyle({textPaint:{kind:'inherit'},textOutline:{kind:'none'},
        textEffect:{kind:'clear',settings:null}});
      const tableTextTools = tools.group(['艺术字', 'WordArt'],
        slideStyleStrip(tools,'text',cellFormats,tableTextStyle),
        tools.rows([
          tools.color(['文字填充', 'Text fill'], solidColor(cellFormats[0]?.color) || '#000000',
            canStyleTableText ? color => runCommand(tableTextStyle({color})) : undefined, 'type'),
          setTableText(['文字轮廓','Text outline'],'pen-tool',[
            field('color',['轮廓颜色','Outline color'],solidColor(tableOutline.color)||'#420d25','color'),
            field('width',['轮廓粗细（pt）','Outline width (pt)'],tableOutlineWidth,'number'),
          ], values=>({textOutline:{kind:'solid',color:values.color,width:Number(values.width)}})),
          tools.command(['清除艺术字样式','Clear WordArt style'],'eraser',clearWordArt),
        ], [
          setTableText(['文字效果','Text effects'],'sparkles',[
            field('kind',['效果','Effect'],'outerShdw','text',[
              ['outerShdw',['阴影','Shadow']], ['glow',['辉光','Glow']], ['reflection',['倒影','Reflection']],
            ]),
            field('color',['颜色','Color'],'#321f60','color'),
            field('radius',['模糊（pt）','Blur (pt)'],'2','number'),
            field('distance',['距离（pt）','Distance (pt)'],'3','number'),
            field('opacity',['不透明度（%）','Opacity (%)'],'65','number'),
          ], ({kind,color,radius,distance,opacity})=>({textEffect:{kind,settings:{
            color,radius:Number(radius),distance:Number(distance),opacity:Number(opacity),direction:45,extent:72,
          }}})),
          setTableText(['更多艺术字设置','More WordArt settings'],'sliders-horizontal',[
            field('fill',['文字填充','Text fill'],solidColor(cellFormats[0]?.color)||'#27679d','color'),
            field('edge',['文字轮廓','Text outline'],solidColor(tableOutline.color)||'#133e67','color'),
            field('width',['轮廓粗细（pt）','Outline width (pt)'],tableOutlineWidth,'number'),
          ], values=>({color:values.fill,textOutline:{kind:'solid',color:values.edge,width:Number(values.width)}})),
        ]));
      for (const control of tableTextTools.controls) {
        retainEditorFocus(control);
        for (const item of control.querySelectorAll('button')) retainEditorFocus(item);
      }
      const peers = cells.filter(entry => entry.id !== cellId).map<OfficeOption>(entry => {
        const label = (numeric(entry.row) + 1) + ' × ' + (numeric(entry.column) + 1);
        return [stringValue(entry.id), [label, label]];
      });
      const distribute = (axis: 'Rows' | 'Columns', members: Fields[], caption: Caption, glyph: string) => {
        const options = members.map<OfficeOption>((member, index) => [stringValue(member.id), [String(index + 1), String(index + 1)]]);
        return tools.form(caption, glyph, [
          field('first', ['起点', 'First'], options[0]?.[0], 'text', options),
          field('last', ['终点', 'Last'], options.at(-1)?.[0], 'text', options),
        ], options.length > 1 ? values => shapeCommand('distributeTable' + axis, { startId: values.first, endId: values.last }) : undefined);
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
      ], activeCell ? values => selectionCommand('setTableCellPaint', {
        fill: values.mode === 'inherit' ? null : values.mode === 'none' ? { kind: 'none' }
          : values.mode === 'theme' ? { scheme: values.scheme } : { color: values.color },
      }) : undefined);
      const cellFill = (fill:NonNullable<SlidePatch['fill']>) => selectionCommand('setTableCellPaint',{fill});
      const fillStops = records(fill.stops);
      const cellGradient = tools.form(['单元格渐变','Cell gradient'],'blend',[
        field('start',['起始颜色','Start color'],solidColor(fillStops[0]?.color) || '#204984','color'),
        field('end',['结束颜色','End color'],solidColor(fillStops.at(-1)?.color) || '#76bad2','color'),
        field('angle',['角度（度）','Angle (degrees)'],String(numeric(fill.angle)),'number'),
      ],activeCell ? ({start,end,angle}) => cellFill({kind:'gradient',angle:Number(angle),
        stops:[{position:0,color:start},{position:100,color:end}]}) : undefined);
      const cellPattern = tools.form(['单元格图案','Cell pattern'],'grid-2x2',[
        field('preset',['图案','Pattern'],stringValue(fill.preset) || 'cross','text',backgroundPatterns),
        field('foreground',['前景颜色','Foreground color'],solidColor(object(fill.foreground).color) || '#296454','color'),
        field('background',['底色','Background color'],solidColor(object(fill.background).color) || '#f3d98b','color'),
      ], activeCell ? ({preset,foreground,background}) => cellFill({kind:'pattern',preset,
        foreground:{color:foreground},background:{color:background}}) : undefined);
      const cellPicture = tools.action(['单元格图片填充','Cell picture fill'],'image',anchor =>
        view.file(['选择单元格图片','Choose cell picture'],anchor,['png','jpg','jpeg','gif'],data =>
          dispatch(cellFill({kind:'image',mode:'stretch',mimeType:data.mime,dataBase64:data.base64}))),{disabled:!activeCell});
      const tableEffects = tools.action(['表格效果','Table effects'],'sparkles',anchor => {
        const panel = element('div','menu');
        panel.append(objectEffect('setShapeEffect','outerShdw',['表格阴影','Table shadow'],'square-dashed'),
          objectEffect('setShapeEffect','reflection',['表格倒影','Table reflection'],'flip-vertical'));
        tools.app.popups.open(anchor.getBoundingClientRect(),panel);
      },{disabled:!!shape.tableEffectGraph || !!object(shape.locks).noSelect});
      const sides: OfficeOption[] = [['outside',['外边框','Outside borders']], ['left',['左边框','Left border']],
        ['right',['右边框','Right border']], ['top',['上边框','Top border']], ['bottom',['下边框','Bottom border']]];
      const lineStyles: OfficeOption[] = [['solid',['实线','Solid']], ['dash',['虚线','Dash']], ['dot',['点线','Dot']],
        ['dashDot',['点划线','Dash-dot']], ['none',['无边框','No border']], ['inherit',['按表格样式','Use table style']]];
      const nativeLine = object(object(activeCell?.borders).top);
      const pen = canvas.tablePen ?? { color: solidColor(nativeLine) || '#20373b', width: numeric(nativeLine.width) || 1,
        dash: stringValue(nativeLine.dash) || 'solid' };
      const penPreview = element('span', 'slide-table-pen-preview');
      penPreview.style.borderBlockStart = pen.width + 'pt ' +
        (pen.dash === 'solid' ? 'solid' : pen.dash === 'dot' ? 'dotted' : 'dashed') + ' ' + pen.color;
      const drawBorder = () => tools.action(['绘制边框', 'Draw borders'], 'pen-line',
        () => canvas.startTableTool({ kind: 'border', line: pen }), { pressed: canvas.tableTool === 'border' });
      const eraseBorder = () => tools.action(['擦除边框', 'Erase borders'], 'eraser',
        () => canvas.startTableTool({ kind: 'erase' }), { pressed: canvas.tableTool === 'erase' });
      const borders = { firstRow: row, firstColumn: col,
        lastRow: tableRange?.lastRow ?? row + Math.max(1, numeric(activeCell?.rowSpan)) - 1,
        lastColumn: tableRange?.lastColumn ?? col + Math.max(1, numeric(activeCell?.columnSpan)) - 1 };
      const changeBorders = (target: string, line: Fields | null, single = false) => activeCell ? cellCommand('setTableCellPaint', {
        border: { target, ...(!single || tableRange ? { range: borders } : {}), line },
      }) : undefined;
      const borderTools = tools.group(['边框画笔', 'Border pen'],
        tableBorderMenu(tools, row < borders.lastRow, col < borders.lastColumn, target => changeBorders(target, pen)),
        tools.rows([tablePenMenu(tools, pen, false, line => canvas.updateTablePen(line)),
          tools.color(['画笔颜色', 'Pen color'], pen.color, color => canvas.updateTablePen({ ...pen, color })), penPreview],
          [tablePenMenu(tools, pen, true, line => canvas.updateTablePen(line)),
            slideNumber(tools, ['画笔线宽', 'Pen width'], ['磅', 'pt'], pen.width,
              width => canvas.updateTablePen({ ...pen, width }), .25, .25, 12)]),
        tools.rows([drawBorder()], [eraseBorder()]));
      const paintBorder = tools.form(['单元格边框','Cell borders'], 'square', [
        field('target',['边框位置','Border positions'],'outside','text',sides),
        ...(!tableRange ? [field('scope',['应用范围','Apply to'],'shared','text',[
          ['shared',['同时更新相邻单元格','Include adjacent cells']],
          ['single',['仅所选单元格','Selected cell only']],
        ])] : []),
        field('dash',['线型','Line style'],nativeLine.kind === 'none' ? 'none' : stringValue(nativeLine.dash) || 'solid','text',lineStyles),
        field('width',['线宽（pt）','Width (pt)'],String(numeric(nativeLine.width) || 1),'number'),
        field('color',['边框颜色','Border color'],solidColor(nativeLine) || '#20373b','color'),
      ], activeCell ? values => changeBorders(values.target ?? 'outside', values.dash === 'inherit' ? null
        : values.dash === 'none' ? { kind: 'none' }
        : { width: Number(values.width), color: values.color, dash: values.dash }, values.scope === 'single') : undefined);
      const tableStyles = object(presentation.tableStyles);
      const styleId = stringValue(shape.styleId ?? tableStyles.defaultId).toUpperCase();
      const tableOptions = records(tableStyles.choices).map<OfficeOption>(choice => [
        stringValue(choice.id), [stringValue(choice.name), stringValue(choice.name)],
      ]);
      if (shape.inlineTableStyle || !tableOptions.some(([id]) => id === styleId)) {
        tableOptions.unshift(['', ['原有表格样式', 'Original table style']]);
      }
      const multipleRows = tableRange && tableRange.firstRow !== tableRange.lastRow;
      const multipleColumns = tableRange && tableRange.firstColumn !== tableRange.lastColumn;
      const tableTracks: [Caption, string, SlideCommand | undefined][] = [
        [['向上插入行', 'Insert row above'], 'rows-2', rowId ? shapeCommand('insertTableRow', { referenceRowId: rowId, position: 'before' }) : undefined],
        [['向下插入行', 'Insert row below'], 'table-rows-split', bottomRow ? shapeCommand('insertTableRow', { referenceRowId: bottomRow, position: 'after' }) : undefined],
        [['向左插入列', 'Insert column left'], 'columns-2', columnId ? shapeCommand('insertTableColumn', { referenceColumnId: columnId, position: 'before' }) : undefined],
        [['向右插入列', 'Insert column right'], 'columns-3', rightColumn ? shapeCommand('insertTableColumn', { referenceColumnId: rightColumn, position: 'after' }) : undefined],
        [['删除行', 'Delete row'], 'trash-2', rowId && rows.length > 1 && !multipleRows ? shapeCommand('deleteTableRow', { rowId }) : undefined],
        [['删除列', 'Delete column'], 'trash-2', columnId && columns.length > 1 && !multipleColumns ? shapeCommand('deleteTableColumn', { columnId }) : undefined],
      ];
      if (activeCell && keys.length === 1) tableContext = tableTracks.map(([label, icon, command], index) =>
        ({ ...tools.item(label, command, icon), separated: index === 0 }));
      tabs.push({ ...tools.tab('table', ['表格工具', 'Table tools'],
        tools.group(['行和列', 'Rows and columns'],
          ...tableTracks.slice(0, 4).map(([label, icon, command]) => tools.command(label, icon, command)),
          tools.menu(['删除', 'Delete'], 'trash-2', [...tableTracks.slice(4).map(([label, icon, command]) =>
            tools.item(label, command, icon)), tools.item(['删除表格', 'Delete table'], deleteSelection, 'trash-2')]),
          tableSelectionTools(tools, shape, canvas.tablePivot, canvas.selectCells),
          tools.action(['沿表格边界插入', 'Insert at table boundary'], 'square-plus',
            () => canvas.startTableTool({ kind: 'insert' }), { pressed: canvas.tableTool === 'insert' }),
          distribute('Rows', rows, ['分布行高', 'Distribute rows'], 'rows-3'),
          distribute('Columns', columns, ['分布列宽', 'Distribute columns'], 'columns-3')),
        tools.group(['单元格大小', 'Cell size'], tools.rows([
          slideNumber(tools, ['行高', 'Row height'], cm, rowId && !multipleRows ? numeric(rows[row]?.height) / 360000 : undefined,
            rowId && !multipleRows ? height => runCommand(shapeCommand('setTableRowHeight', { rowId, height: Math.round(height * 360000) })) : undefined, .01),
        ], [
          slideNumber(tools, ['列宽', 'Column width'], cm, columnId && !multipleColumns ? numeric(columns[col]?.width) / 360000 : undefined,
            columnId && !multipleColumns ? width => runCommand(shapeCommand('setTableColumnWidth', { columnId, width: Math.round(width * 360000) })) : undefined, .01),
        ])),
        tableAlignments(tools, tableRange?.cells ?? (activeCell ? [activeCell] : []),
          alignment => tableRange ? selectionCommand('setParagraphProperties', { properties: { alignment } })
            : activeCell ? changeParagraph({ alignment }) : undefined,
          verticalAlignment => activeCell ? selectionCommand('setTableCellStyle', { verticalAlignment }) : undefined),
        tools.group(['单元格', 'Cells'],
          drawBorder(), eraseBorder(),
          tools.select(['单元格文字方向', 'Cell text direction'],
            tableRange && tableRange.cells.some(item => (item.textDirection ?? 'horizontal') !== (cell?.textDirection ?? 'horizontal'))
              ? '' : stringValue(cell?.textDirection) || 'horizontal',
            textDirections.map<OfficeOption>(([value, label]) => [value.replace(/-([a-z0-9])/gu, (_, letter: string) => letter.toUpperCase()),label]),
            activeCell ? textDirection => runCommand(selectionCommand('setTableCellStyle', { textDirection })) : undefined),
          tools.command(['合并所选单元格', 'Merge selected cells'], 'combine',
            tableRange && cellId && target.cellEnd && tableRange.cells.length > 1 && tableRange.cells.every(cell => numeric(cell.rowSpan) <= 1 && numeric(cell.columnSpan) <= 1)
              ? shapeCommand('mergeTableCells', { startCellId: cellId, endCellId: target.cellEnd }) : undefined),
          numeric(cell?.rowSpan) > 1 || numeric(cell?.columnSpan) > 1
            ? tools.command(['拆分合并单元格', 'Split merged cell'], 'split',
              !tableRange && activeCell ? cellCommand('splitTableCell', {}) : undefined)
            : tools.form(['拆分单元格', 'Split cell'], 'split', [
              field('rows', ['行数', 'Rows'], '1', 'number'), field('columns', ['列数', 'Columns'], '2', 'number'),
            ], !tableRange && activeCell ? values => {
              const rows = Number(values.rows), columns = Number(values.columns);
              if (![rows, columns].every(n => Number.isInteger(n) && n >= 1 && n <= 100) || rows * columns < 2) {
                throw new Error(tools.label(['行数和列数应为 1 至 100 的整数，至少拆分为两个单元格。',
                  'Use 1 to 100 whole rows and columns and create at least two cells.']));
              }
              return cellCommand('splitTableCell', { rows, columns });
            } : undefined, 'position', undefined, anchor => () => anchor.focus()),
          tools.menu(['预设边距', 'Cell margin presets'], 'panel-top', ([
            [['正常', 'Normal'], 7.2, 3.6], [['无', 'None'], 0, 0],
            [['窄', 'Narrow'], 3.6, 1.8], [['宽', 'Wide'], 14.4, 7.2],
          ] as const).map(([label,x,y]) => tools.item(label, activeCell ? selectionCommand('setTableCellStyle', {
            marginLeft:x, marginRight:x, marginTop:y, marginBottom:y,
          }) : undefined)), false, 'position'),
          tools.form(['单元格边距', 'Cell margins'], 'panel-top', margins.map(([key, label]) =>
            field(key, label, activeCell?.[key] == null ? '' : String(activeCell[key]), 'number')),
          activeCell ? values => selectionCommand('setTableCellStyle', Object.fromEntries(margins.map(([key]) =>
            [key, values[key]?.trim() ? Number(values[key]) : null]))) : undefined)),
        ...textGroups.slice(0, 1),
        tools.group(['整表排列', 'Arrange table'], tools.menu(['整表对齐', 'Align table'], 'align-center', alignItems.map(
          ([alignment, caption]) => tools.item(caption, movable && topLevel
            ? slideCommand('alignShapes', { shapeIds:keys, alignment, relativeTo:'slide' }) : undefined)), false, 'position'), directOrder()),
        tools.group(['更多操作', 'More actions'],
          tools.form(['合并到单元格', 'Merge to cell'], 'combine', [field('end', ['目标行 × 列', 'Destination row × column'], peers[0]?.[0], 'text', peers)],
            activeCell && !tableRange && peers.length ? values => shapeCommand('mergeTableCells', { startCellId: cellId, endCellId: values.end }) : undefined),
          ...tableTracks.slice(4).map(([label, icon, command]) => tools.command(label, icon, command)))), contextual: true });
      const switches = [
        [['firstRow', '标题行', 'Header row'], ['lastRow', '末行', 'Last row'], ['bandedRows', '隔行底色', 'Banded rows']],
        [['firstColumn', '首列', 'First column'], ['lastColumn', '末列', 'Last column'], ['bandedColumns', '隔列底色', 'Banded columns']],
      ] as const;
      const gridStyle = '{5940675A-B579-460E-94D1-54222C63F5DA}';
      const modified = physicalCells.some(cell => cell.fill || cell.borders);
      const reset = slideCommand('setTableStyle', { shapeId,
        styleId:gridStyle, ...Object.fromEntries(switches.flat().map(([field]) => [field, false])),
      });
      const clearTable = modified ? { kind:'document.batch', commands:[slideCommand('clearTableDirectStyle', { shapeId }), reset] }
        : shape.inlineTableStyle || styleId !== gridStyle || switches.flat().some(([field]) => shape[field]) ? reset : undefined;
      tabs.push({ ...tools.tab('table-style', ['表格样式', 'Table styles'],
        tools.group(['样式选项', 'Style options'], tools.rows(...switches.map(row => row.map(([key, zh, en]) =>
          slideCheck(tools, [zh, en], Boolean(shape[key]), checked => runCommand(shapeCommand('setTableStyle', { [key]: checked }))))))),
        tools.group(['样式预览', 'Style preview'],
          tableStyleGallery(tools, presentation, slide ?? {}, shape, tableOptions, shape.inlineTableStyle ? '' : styleId,
            styleId => runCommand(shapeCommand('setTableStyle', { styleId })))),
        borderTools, tools.group(['外观', 'Appearance'],
          tools.rows([paintFill,cellGradient,cellPattern],[paintBorder,cellPicture,tableEffects])),
        tableTextTools,
        tools.group(['表格样式', 'Table style'],
          tools.select(['预设表格样式', 'Table style preset'],
            !shape.inlineTableStyle && tableOptions.some(([id]) => id === styleId) ? styleId : '', tableOptions,
            value => { if (value) runCommand(shapeCommand('setTableStyle', { styleId: value })) }),
          directAction(['清除本格填充与边框', 'Reset cell fill and borders'], 'eraser',
            activeCell && !tableRange ? cellCommand('clearTableDirectStyle', {}) : undefined),
          directAction(['清除直接样式', 'Clear direct style'], 'eraser', modified ? shapeCommand('clearTableDirectStyle') : undefined),
          directAction(['清除表格样式', 'Clear table style'], 'eraser', clearTable))), contextual: true });
    }
    if (keys.length === 1 && shape?.type === 'chart') {
      const series = records(shape.series);
      const appearance = object(shape.chartAppearance);
      const locality = target.chartElement;
      const localSeries = series.find(series => series.index === locality?.seriesIndex);
      const titles = object(appearance.axisTitles);
      const labels = object(appearance.labels);
      const layout = object(appearance.layout);
      const legend = object(appearance.legend);
      const scale = object(appearance.scale);
      const dataTable = object(appearance.dataTable ?? appearance.hiddenDataTable);
      const supported = Boolean(appearance.plot);
      const chartEdit = (kind: string, fields: Fields) => runCommand(shapeCommand(kind,fields));
      const labelPositions: OfficeOption[] = [['ctr',['居中','Center']], ...(appearance.plot === 'column'
        ? [['outEnd',['外侧末端','Outside end']],['inEnd',['内侧末端','Inside end']],['inBase',['内侧基部','Inside base']]] satisfies OfficeOption[]
        : [['t',['上方','Above']],['b',['下方','Below']],['l',['左侧','Left']],['r',['右侧','Right']]] satisfies OfficeOption[])];
      const presentationSeries = records(appearance.series);
      const markerChoices = [
        ['circle',['圆形','Circle']],['triangle',['三角形','Triangle']],['diamond',['菱形','Diamond']],
        ['square',['方形','Square']],['plus',['加号','Plus']],['x',['叉号','Cross']],['star',['星形','Star']],
        ['dot',['圆点','Dot']],['dash',['短线','Dash']],['none',['无','None']],
      ] as const satisfies readonly OfficeOption[];
      const markerSeries = presentationSeries.map<OfficeOption>(item => {
        const named = series.find(series => series.index === item.index);
        const title = stringValue(named?.name) || String(numeric(item.index)+1);
        return [String(item.index),[title,title]];
      });
      const marker = object((presentationSeries.find(series => series.index === localSeries?.index) ?? presentationSeries[0])?.marker);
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
      const points: OfficeOption[] = series.flatMap(item => isList(item.values) ? item.values.map((_,index) => {
        const indices = presentationSeries.find(series => series.index === item.index)?.indices;
        const pointIndex = slideValues(indices)?.[index] ?? index;
        const name = (stringValue(item.name) || 'Series ' + (numeric(item.index)+1)) + ' · '
          + (isList(item.categories) ? stringValue(slideValues(item.categories)?.[index]) : String(index+1));
        return [String(item.index) + ':' + pointIndex,[name,name]] satisfies OfficeOption;
      }) : []);
      const axisTitle = (axis: 'category' | 'value', caption: Caption) => tools.form(caption,'type',[
        field('text',['标题内容','Title text'],stringValue(titles[axis])),
      ], supported && object(object(appearance.axisTitleTargets)[axis]).id
        ? values => shapeCommand('setChartAxisTitle',{ axis, axisId: stringValue(object(object(appearance.axisTitleTargets)[axis]).id),
          text: values.text ?? '' }) : undefined);
      const workbookSeries = object(shape.sourceWorkbook).kind === 'embedded' ? series.filter(item => Boolean(item.valueFormula)) : [];
      const seriesOptions = workbookSeries.map<OfficeOption>(item => {
        const index = stringValue(item.index);
        const label = stringValue(item.name) || String(numeric(item.index) + 1);
        return [index,[label,label]];
      });
      const localPoint = locality?.pointIndex === undefined ? undefined : String(locality.seriesIndex) + ':' + locality.pointIndex;
      const localPointLabel = records(presentationSeries.find(series => series.index === locality?.seriesIndex)?.points)
        .find(point => point.index === locality?.pointIndex);
      const mayConvert = shape.canChangeChartType === true
        && !(isList(appearance.hiddenSeries) && appearance.hiddenSeries.length);
      const direct = presentationSeries.find(s => s.index === locality?.seriesIndex);
      const pointIndex = locality?.kind === 'point' ? locality.pointIndex : undefined;
      const area = supported && (locality?.kind==='plot' || locality?.kind==='area') ? locality.kind : undefined;
      const canFill = !!area || appearance.plot === 'column' && direct && (locality?.kind === 'series' || pointIndex !== undefined);
      const color = solidColor(area ? appearance[area+'Color'] : pointIndex===undefined ? direct?.fillColor : object(direct?.pointColors)[pointIndex]);
      const scope = area ? { area } : { seriesIndex: numeric(direct?.index), ...(pointIndex !== undefined ? { pointIndex } : {}) };
      const colorLabel: Caption = area==='plot' ? ['绘图区填充','Plot fill'] : area==='area'?['图表区填充','Chart fill']
        : pointIndex !== undefined ? ['数据点填充', 'Point fill'] : ['系列填充', 'Series fill'];
      const chartKind = tools.select(['图表类型','Chart type'], stringValue(shape.chartType),
        [['bar',['柱状图','Column']],['line',['折线图','Line']]],
        mayConvert ? chartType => { if (chartType === 'bar' || chartType === 'line') runCommand(shapeCommand('setChartType',{ chartType })) } : undefined);
      if (!mayConvert) {
        chartKind.title = tools.label(isList(appearance.hiddenSeries) && appearance.hiddenSeries.length
          ? ['请先显示全部系列', 'Show all series before conversion']
          : ['仅支持可保留坐标轴和系列属性的单组簇状柱形图和折线图', 'Requires a single clustered column or line plot with compatible axes and series']);
        chartKind.setAttribute('aria-description', chartKind.title);
      }
      tabs.push({ ...tools.tab('chart', ['图表工具', 'Chart tools'],
        tools.group(['当前所选内容', 'Current selection'],
          tools.rows([slideChartSelector(tools, series, canvas.chartScene(), locality, canvas.selectChartElement)], [
            tools.form(['设置所选内容格式', 'Format selection'], 'paint-bucket', [
              field('color', colorLabel, color || solidColor(direct?.fillColor) || '#27679D', 'color'),
            ], canFill ? values => shapeCommand('setChartElementFill', { ...scope, color: values.color }) : undefined),
            tools.command(['重置所选内容格式', 'Reset selection formatting'], 'rotate-ccw', canFill && color
              ? shapeCommand('setChartElementFill', { ...scope, color: null }) : undefined),
          ])),
        tools.group(['快速布局', 'Quick layout'], slideChartGallery(tools, shape, object(object(slide?.theme).colors), 'layout', chartEdit)),
        tools.group(['样式预览', 'Style preview'], slideChartGallery(tools, shape, object(object(slide?.theme).colors), 'style', chartEdit)),
        tools.group(['数据', 'Data'], slideChartSources(tools, shape, locality?.seriesIndex,
            (fields,append)=>dispatch(shapeCommand(append?'setEmbeddedWorkbookCells':'setChartSeriesSource',fields))),
          tools.action(chartDataCaption, 'chart-column-increasing', anchor => canvas.chartData(anchor, shape), { disabled: !hasChartData })),
        tools.group(['图表设置', 'Chart settings'],
          tools.action(slideChartToolCaptions.elements, 'square-plus', anchor => canvas.chartTool(anchor, shape, 'elements'),
            { disabled: !supported }),
          tools.action(slideChartToolCaptions.styles, 'palette', anchor => canvas.chartTool(anchor, shape, 'styles'),
            { disabled: !supported || appearance.canSetStyle !== true }),
          tools.action(slideChartToolCaptions.filters, 'list-filter', anchor => canvas.chartTool(anchor, shape, 'filters'),
            { disabled: appearance.canFilterSeries !== true && object(shape.seriesFilter).canFilterSeries !== true })),
        tools.group(['图表类型与来源','Chart type and source'],
          chartKind,
          chartTypeGallery(tools,shape,object(object(slide?.theme).colors),chartType=>dispatch(shapeCommand('setChartType',{chartType}))),
          tools.form(['系列源区域','Series source range'],'table-2',[
            field('seriesIndex',['系列','Series'],stringValue(localSeries?.index) || seriesOptions[0]?.[0],'text',seriesOptions),
            field('sourceRange',['数值区域（含工作表名）','Values range, including worksheet'],stringValue(localSeries?.valueFormula ?? workbookSeries[0]?.valueFormula)),
          ], seriesOptions.length ? values => shapeCommand('setChartSeriesSource',{
            seriesIndex: Number(values.seriesIndex), sourceRange: values.sourceRange,
          }) : undefined),
          tools.form(['新增数据系列','Add data series'],'plus',[
            field('nameRange',['名称单元格（含工作表名）','Name cell, including worksheet']),
            field('sourceRange',['数值区域（含工作表名）','Values range, including worksheet']),
          ], appearance.canAddSeries && seriesOptions.length ? values => shapeCommand('addChartSeries',{
            nameRange:values.nameRange, sourceRange:values.sourceRange,
          }) : undefined)),
        tools.group(['布局与样式','Layout and style'],
          tools.select(['图表布局','Chart layout'],!appearance.layout ? 'automatic' : layout.x === .20 && layout.y === .25
            && layout.width === .65 && layout.height === .48 ? 'compact' : 'manual',
          [['automatic',['自动布局','Automatic']],['compact',['紧凑绘图区','Compact plot']],
            ...(appearance.layout && !(layout.x === .20 && layout.y === .25 && layout.width === .65 && layout.height === .48)
              ? [['manual',['手动布局','Manual layout']] satisfies OfficeOption] : [])],
          supported ? mode => chartEdit('setChartLayout',{mode}) : undefined),
          tools.select(['图表预设样式','Chart style preset'],stringValue(appearance.style),[
            ['10',['样式 10 · 实色','Style 10 · Solid']],['26',['样式 26 · 渐变','Style 26 · Gradient']],
            ['11',['样式 11 · 单色','Style 11 · Monochrome']],['27',['样式 27 · 单色渐变','Style 27 · Monochrome gradient']],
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
          }) : undefined),
          tools.form(['编辑单点标签','Edit point label'],'tag',[
            field('point',['数据点','Data point'],localPoint ?? points[0]?.[0],'text',points),
            field('text',['标签内容','Label text'], stringValue(localPointLabel?.text)),
          ], supported && points.length ? values => {
            const [seriesIndex,pointIndex] = values.point.split(':').map(Number);
            if (seriesIndex === undefined || pointIndex === undefined) throw new Error('Invalid chart point');
            return shapeCommand('setChartPointLabel',{seriesIndex,pointIndex,text:values.text ?? ''});
          } : undefined)),
        tools.group(['坐标轴与系列','Axes and series'],
          ...records(shape.axes).filter(axis=>axis.type === 'value' && !!axis.id &&
            (axis.id === valueAxisId || records(shape.plots).some(plot=>isList(plot.axisIds) && plot.axisIds.includes(axis.id))))
            .map(axis=>tools.form(axis.position === 'right' ? ['次轴范围','Secondary axis bounds'] : ['主轴范围','Primary axis bounds'], 'sliders-horizontal', [
              field('minimum',['最小值','Minimum'],String(axis.minimum ?? ''),'number'),
              field('maximum',['最大值','Maximum'],String(axis.maximum ?? ''),'number'),
              field('majorUnit',['主要单位','Major unit'],String(axis.majorUnit ?? ''),'number'),
              field('minorUnit',['次要单位','Minor unit'],String(axis.minorUnit ?? ''),'number'),
              field('base',['对数底数（留空为线性）','Log base (blank for linear)'],String(axis.logBase ?? ''),'number'),
            ],values=>shapeCommand('setChartLogScale',{axisId:stringValue(axis.id),base:values.base ? Number(values.base) : null,
              bounds:{
                minimum:values.minimum?Number(values.minimum):null, maximum:values.maximum?Number(values.maximum):null,
                majorUnit:values.majorUnit?Number(values.majorUnit):null, minorUnit:values.minorUnit?Number(values.minorUnit):null,
              }}))),
          tools.form(['系列标记','Series marker'],'shapes',[
            field('seriesIndex',['系列','Series'],stringValue(localSeries?.index) || markerSeries[0]?.[0],'text',markerSeries),
            field('symbol',['标记形状','Marker shape'],stringValue(marker.symbol) || 'circle','text',markerChoices),
            field('size',['标记尺寸（磅）','Marker size (points)'],String(marker.size ?? 5),'number'),
          ], appearance.plot === 'line' && markerSeries.length ? values => shapeCommand('setChartMarker',{
            seriesIndex:Number(values.seriesIndex),symbol:markerChoices.find(([id]) => id === values.symbol)?.[0] ?? 'circle',size:Number(values.size),
          }) : undefined),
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
          }) : undefined))), contextual: true });
    }
    if (shape?.type === 'audio' || shape?.type === 'video') {
      const trim = object(shape.mediaTrim);
      const fade = object(shape.mediaFade);
      const tracks = records(shape.mediaCaptions);
      const playback = object(shape.playback);
      const narration = (shape.shapeNarration ?? playback.narration) === true;
      const video = shape.type === 'video';
      const attach = (caption: Caption, glyph: string, extensions: readonly string[], kind: string) =>
        tools.action(caption, glyph, anchor => view.file(caption, anchor, extensions,
          data => {
            const file = { name: data.name, mimeType: data.mime, dataBase64: data.base64 };
            const label = data.name.replace(/\.vtt$/iu,'');
            const language = label.match(/(?:^|[-_. ])([a-z]{2}(?:-[A-Z]{2})?)$/u)?.[1];
            const parameters = kind === 'setMediaPoster' ? { poster: file }
              : kind === 'addMediaCaption' ? { label, ...(language?{language}:{}), dataBase64:data.base64 } : file;
            return dispatch(shapeCommand(kind, parameters));
          }));
      if (video) tabs.push({ ...tools.tab('picture', ['图片工具', 'Picture tools'],
        dimensions(), tools.group(['视频封面', 'Video poster'],
          attach(['更换视频封面', 'Replace video poster'], 'image-up', ['png', 'jpg', 'jpeg', 'gif'], 'setMediaPoster')),
        arrangement()), contextual: true });
      const playCurrent = tools.action(['播放', 'Play'], 'play', canvas.playMedia, { disabled: !shape.resourceId });
      playCurrent.dataset.slidePlayCurrent = '';
      const changePlayback = (settings: Fields) => {
        const change = shapeCommand('setMediaPlayback', { playback: settings });
        if (settings.autoplay === false && !clickAction.kind && change) {
          const action = shapeCommand('setShapeAction', { event: 'click', action: { kind: 'media' } });
          if (action) return runCommand({ kind: 'document.batch', commands: [change, action] });
        }
        return runCommand(change);
      };
      const startPage = slides.findIndex(item=>item.id===slideId)+1;
      const remaining = Math.max(1,slides.length-startPage+1);
      const span = Math.max(1,numeric(playback.playAcrossSlides));
      const across = span>1;
      const acrossCheck = slideCheck(tools,['跨幻灯片播放','Play across slides'],across,
        checked=>changePlayback({playAcrossSlides:checked?remaining:1}));
      const acrossInput=acrossCheck.querySelector('input');
      if(remaining===1 && !across && acrossInput)acrossInput.disabled=true;
      tabs.push({ ...tools.tab('media', video ? ['视频工具', 'Video tools'] : ['音频工具', 'Audio tools'],
        tools.group(['播放', 'Playback'], tools.primary(playCurrent),
          tools.primary(tools.action(video ? ['裁剪视频', 'Trim video'] : ['裁剪音频', 'Trim audio'], 'scissors', anchor =>
            canvas.trimMedia(anchor, shape, trim => dispatch(shapeCommand('setMediaTrim', { trim }))), { disabled: !shape.resourceId })),
          tools.rows([tools.select(['开始方式', 'Start when'], playback.autoplay ? 'auto' : 'click',
            [['click', ['单击时', 'On click']], ['auto', ['进入本页时', 'On slide entry']]],
            mode => changePlayback({ autoplay: mode === 'auto' }))],
          [slideNumber(tools, ['音量', 'Volume'], ['%', '%'], numeric(playback.volume ?? 50),
            volume => changePlayback({ volume }), 0, 1, 100)])),
        tools.group(['播放选项', 'Playback options'],
          tools.rows([slideCheck(tools, ['静音', 'Mute'], playback.muted === true, muted => changePlayback({ muted }))],
          [slideCheck(tools, ['循环播放', 'Loop'], playback.loop === true, loop => changePlayback({ loop }))]),
          tools.rows([slideCheck(tools, ['播完返回开头', 'Rewind after playing'], playback.rewind === true, rewind => changePlayback({ rewind }))],
          [slideCheck(tools, ['未播放时隐藏', 'Hide while not playing'], playback.showWhenStopped === false,
            hidden => changePlayback({ showWhenStopped: !hidden }))]),
          video ? slideCheck(tools, ['全屏播放', 'Play full screen'], playback.fullScreen === true,
            fullScreen => changePlayback({ fullScreen })) : undefined),
        ...(!video ? [tools.group(['跨页','Across slides'],
          tools.rows([acrossCheck],[slideNumber(tools,['停止页','Stop after page'],['页','page'],
            Math.min(slides.length,startPage+span-1),
            across && remaining>1 ? end=>changePlayback({playAcrossSlides:end-startPage+1}) : undefined,
            startPage,1,slides.length)]),
          tools.action(['设为背景音乐','Play in background'],'music',()=>changePlayback({
            autoplay:true,startDelayMs:0,playAcrossSlides:remaining,loop:true,showWhenStopped:false,rewind:true,
          }),{disabled:!shape.resourceId}))] : []),
        tools.group(['源文件', 'Source'],
          video ? attach(['替换视频', 'Replace video'], 'video', ['mp4', 'webm'], 'replaceVideo')
            : attach(['替换音频', 'Replace audio'], 'audio-lines', ['wav', 'mp3', 'm4a'], 'replaceAudio'),
          video ? attach(['更换视频封面', 'Replace video poster'], 'image-up', ['png', 'jpg', 'jpeg', 'gif'], 'setMediaPoster') : undefined,
          video ? attach(['添加字幕', 'Add captions'], 'captions', ['vtt'], 'addMediaCaption') : undefined),
        ...(video && tracks.length ? [tools.group(['字幕','Captions'],
          tools.select(['首选字幕','Preferred caption track'],stringValue(tracks[0]?.id),
            tracks.map(track=>[stringValue(track.id),[stringValue(track.label),stringValue(track.label)]]),
            captionId=>runCommand(shapeCommand('moveMediaCaption',{captionId,position:0}))),
          tools.menu(['删除字幕','Remove captions'],'captions',tracks.map(track=>({
            label:stringValue(track.label),run:()=>runCommand(shapeCommand('deleteMediaCaption',{captionId:stringValue(track.id)})),
          }))))] : []),
        tools.group(['剪裁', 'Trim'],
          tools.form(['剪裁媒体', 'Trim media'], 'scissors', [field('start', ['起点偏移（毫秒）', 'Start offset (ms)'], stringValue(trim.startMs) || '0', 'number'),
            field('end', ['尾部偏移（毫秒）', 'End offset (ms)'], stringValue(trim.endMs) || '0', 'number')], values =>
            shapeCommand('setMediaTrim', { trim: { startMs: Number(values.start), endMs: Number(values.end) } })),
          !video ? tools.form(['淡入淡出','Fade in and out'],'audio-lines',[
            field('inMs',['淡入（毫秒）','Fade in (ms)'],stringValue(fade.inMs)||'0','number'),
            field('outMs',['淡出（毫秒）','Fade out (ms)'],stringValue(fade.outMs)||'0','number'),
          ], values=>shapeCommand('setMediaTrim',{fade:{inMs:Number(values.inMs),outMs:Number(values.outMs)}})) : undefined,
          tools.command(['清除剪裁', 'Clear trim'], 'rotate-ccw', shape.mediaTrim ? shapeCommand('setMediaTrim', { trim: null }) : undefined)),
        tools.group(['设置', 'Settings'],
          tools.form(['音量与播放', 'Volume and playback'], 'sliders-horizontal', [field('volume', ['音量（%）', 'Volume (%)'], stringValue(playback.volume) || '50', 'number'),
            field('loop', ['循环播放', 'Loop'], playback.loop ? 'yes' : 'no', 'text', binary),
            field('muted', ['静音', 'Mute'], playback.muted ? 'yes' : 'no', 'text', binary)], values =>
            shapeCommand('setMediaPlayback', { playback: { volume: Number(values.volume), muted: values.muted === 'yes', loop: values.loop === 'yes' } })),
          tools.form(['播放开始方式', 'Media start'], 'timer', [
            field('mode', ['开始方式', 'Start when'], playback.autoplay ? 'auto' : 'click', 'text', [
              ['click', ['点按媒体时', 'Click the media']], ['auto', ['进入本页时', 'Enter this slide']],
            ]),
            field('delay', ['延迟（毫秒）', 'Delay (ms)'], stringValue(playback.startDelayMs) || '0', 'number'),
          ], values => shapeCommand('setMediaPlayback', { playback: values.mode === 'auto'
            ? { autoplay: true, startDelayMs: Number(values.delay) } : { autoplay: false } })),
          video ? undefined : tools.command(['标记为旁白', 'Mark as narration'], 'mic',
            shapeCommand('setMediaPlayback', { playback: { narration: !narration } }),
            { pressed: narration }))), contextual: true });
    }
  }
  if (keys.length === 1 && shape?.type === 'diagram') {
    const diagram = object(shape.diagram);
    const appearance = object(diagram.appearance);
    const palettes: readonly OfficeOption[] = Array.from({ length: 6 }, (_, index) =>
      ['accent' + (index + 1), [`强调色 ${index + 1}`, `Accent ${index + 1}`]]);
    const nodes = records(diagram.nodes).filter(node => node.editable === true);
    const labels = isList(diagram.labels) ? diagram.labels.filter(label => typeof label === 'string') : [];
    const order = isList(diagram.semanticOrder) ? diagram.semanticOrder : [];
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
        options.length ? values => slideCommand('changeDiagramNodeLevel', { shapeId: stringValue(shape.id), nodeId: values.node, direction }) : undefined);
    };
    const selectedNode = nodes.find(node => node.id === canvas.diagramNodeId);
    const pictures = orderedNodes.filter(n=>n.picture);
    const replace:Caption=['更换图示图片','Replace diagram picture'];
    const pictureAction=tools.action(replace,'image-up',anchor=>{
      const choose=(node:Fields)=>view.file(replace,anchor,['png','jpg','jpeg','gif'],file=>
        tools.dispatch(slideCommand('replaceImage',{shapeId:stringValue(shape.id),nodeId:stringValue(node.id),
          name:file.name,mimeType:file.mime,dataBase64:file.base64})));
      if(pictures.length===1) return choose(itemAt(pictures, 0));
      tools.app.popups.menu(anchor,pictures.map((node,i)=>({
        label:(i+1)+' · '+stringValue(node.text),run:()=>choose(node),
      })));
    },{disabled:!slideId || !pictures.length || Boolean(object(shape.locks).noChangePicture)});
    const nodeOptions: readonly OfficeOption[] = nodes.map((node, index) => {
      const name = stringValue(node.text) || String(index + 1);
      return [stringValue(node.id), [name, name]];
    });
    tabs.push({ ...tools.tab('diagram', ['图示设计', 'SmartArt Design'],
      tools.group(['图示文字', 'Diagram text'],
        ...(pictures.length?[pictureAction]:[]),
        tools.action(['图示文本窗格', 'SmartArt text pane'], 'panel-right', () => inspect('diagram'), { disabled: !nodes.length }),
        tools.form(['编辑图示文字', 'Edit diagram node text'], 'text-cursor-input', [
        field('node', ['节点', 'Node'], stringValue(selectedNode?.id) || nodeOptions[0]?.[0], 'text', nodeOptions),
        field('text', ['文字', 'Text'], '', 'text'),
      ], slideId && nodeOptions.length ? values => slideCommand('setDiagramNodeText', {
        shapeId: stringValue(shape.id), nodeId: values.node, text: values.text,
      }) : undefined), tools.action(['提取图示文字', 'Copy diagram text'], 'copy', () =>
        tools.app.act(() => navigator.clipboard.writeText(labels.join('\n'))), { disabled: !labels.length })),
      tools.group(['节点结构', 'Node structure'],
        tools.form(['插入图示节点', 'Insert diagram node'], 'plus', [
          field('node', ['节点', 'Node'], placementNodes[0]?.[0], 'text', placementNodes),
          field('position', ['位置', 'Position'], 'after', 'text', [['before', ['之前', 'Before']], ['after', ['之后', 'After']]]),
          field('text', ['文字', 'Text']),
        ], diagram.canInsert === true && placementNodes.length ? values => slideCommand('insertDiagramNode', {
          shapeId: stringValue(shape.id), nodeId: values.node, position: values.position, text: values.text,
        }) : undefined), levelEditor('promote'), levelEditor('demote')),
      tools.group(['版式与样式', 'Layout and style'],
        ...slideDiagramGalleries(tools,appearance,object(slide?.theme),hierarchy.find(node=>node.id===selectedNode?.id),
          (kind,fields)=>runCommand(slideCommand(kind,{shapeId:stringValue(shape.id),...fields}))),
        tools.select(['图示版式', 'Diagram layout'], stringValue(appearance.layout), [
          ['horizontal', ['横向流程', 'Horizontal process']], ['vertical', ['纵向流程', 'Vertical process']],
        ], appearance.layout ? layout => runCommand(slideCommand('setDiagramLayout', { shapeId: stringValue(shape.id), layout })) : undefined),
        tools.command(['从右向左', 'Right to left'], 'arrow-left', appearance.direction
          ? slideCommand('setDiagramLayout', { shapeId: stringValue(shape.id), direction: appearance.direction === 'rtl' ? 'ltr' : 'rtl' })
          : undefined, { pressed: appearance.direction === 'rtl' }),
        tools.select(['图示配色', 'Diagram palette'], stringValue(appearance.palette),
          stringValue(appearance.palette).startsWith('cycle')
            ? [[stringValue(appearance.palette),['组合配色','Color combination']],...palettes] : palettes,
          appearance.palette ? palette => runCommand(slideCommand('setDiagramPalette', { shapeId: stringValue(shape.id), palette })) : undefined),
        tools.command(['重置图示样式', 'Reset diagram style'], 'rotate-ccw', appearance.reset === true
          ? slideCommand('resetDiagramStyle', { shapeId: stringValue(shape.id) }) : undefined)),
      tools.group(['选择', 'Select'], objectSelectionMenu()),
      tools.group(['转换', 'Convert'], tools.command(['拆为可编辑形状', 'Split into editable shapes'], 'ungroup',
        diagram.canSplit === true && slideId ? slideCommand('splitDiagramShapes', { shapeId: stringValue(shape.id) }) : undefined),
        tools.command(['转换为文本', 'Convert to text'], 'text', diagram.canSplit === true && !diagram.readOnlyReason && order.length && slideId
          ? slideCommand('splitDiagramShapes', { shapeId:stringValue(shape.id), target:'text' }) : undefined))), contextual: true });
    if (selectedNode) {
      const ids = isList(selectedNode.drawingIds) ? selectedNode.drawingIds : [];
      const card = records(diagram.drawing).find(item => ids.includes(item.diagramModelId));
      const paragraph = records(object(card?.textBody).paragraphs)[0];
      const run = records(paragraph?.runs)[0];
      const selected = { shapeId:stringValue(shape.id), nodeId:stringValue(selectedNode.id) };
      const command = (format:Fields) => slideCommand('setDiagramNodeText',{ ...selected, format });
      const toggle = (key:string,caption:Caption,glyph:string) => {
        const active = key === 'underline' ? !!run?.underline && run.underline !== 'none' : run?.[key] === true;
        return tools.command(caption,glyph,command({[key]:!active}),{ compact:true,pressed:active });
      };
      const colors = object(object(slide?.theme).colors);
      const remap = object(object(slide?.theme).colorMap);
      const styleButtons = palettes.map(([scheme,caption]) => {
        const sample = tools.command([caption[0]+'节点样式',caption[1]+' node style'],'square',
          command({ fill:{scheme}, line:{scheme:'lt1',width:2}, textColor:{scheme:'lt1'} }), {compact:true});
        const swatch = element('span', '', 'A');
        const color = stringValue(colors[stringValue(remap[scheme]) || scheme]);
        swatch.setAttribute('aria-hidden','true');
        Object.assign(swatch.style,{ display:'grid', placeItems:'center', width:'20px', height:'17px', borderRadius:'4px',
          border:'1px solid #fff', color:'#fff', fontSize:'12px', backgroundColor:color });
        sample.replaceChildren(swatch);
        return sample;
      });
      const color = (key:string,caption:Caption,source:Fields,glyph:string) => colorControl(caption,
        solidColor(source),value=>runCommand(command({[key]:{color:value}})),glyph,{
          ...optionalField('current', slidePaletteColor(source)),noFill:key!=='textColor',transparency:true,
          apply:paint=>runCommand(command({[key]:paint.kind==='solid' ? paint : null})), preview:()=>undefined,
        });
      const alignment = (value:string,caption:Caption,glyph:string) => tools.command(caption,glyph,
        command({alignment:value}),{compact:true,pressed:paragraph?.alignment===value});
      tabs.push({ ...tools.tab('diagram-format',['图示格式','SmartArt Format'],
        tools.group(['字体','Font'], tools.rows([
          tools.form(['节点字体','Node font'],'type',[field('fontFamily',['字体','Font'],stringValue(run?.fontFamily)),
            field('fontSize',['字号','Size'],String(numeric(run?.fontSize)||18),'number')],
            values=>command({ ...(values.fontFamily?.trim() ? {fontFamily:values.fontFamily.trim()} : {}), fontSize:Number(values.fontSize) })),
          color('textColor',['节点字色','Node text color'],object(run?.textPaint ?? object(paragraph?.defaultRunProperties).textPaint),'baseline'),
        ], [toggle('bold',['节点加粗','Bold node text'],'bold'),toggle('italic',['节点倾斜','Italic node text'],'italic'),
          toggle('underline',['节点下划线','Underline node text'],'underline')])),
        tools.group(['段落','Paragraph'],tools.rows([
          alignment('left',['节点左对齐','Align node left'],'align-left'),
          alignment('center',['节点居中','Center node text'],'align-center'),
          alignment('right',['节点右对齐','Align node right'],'align-right'),
          alignment('justify',['节点两端对齐','Justify node text'],'align-justify'),
        ],[tools.select(['对齐文本','Align text'],stringValue(selectedNode.anchor),[
          ['top',['顶端对齐','Align top']],['middle',['垂直居中','Align middle']],['bottom',['底端对齐','Align bottom']],
        ],anchor=>runCommand(slideCommand('setDiagramNodeText',{ ...selected, anchor })))])),
        tools.group(['节点样式','Node styles'],tools.rows(styleButtons.slice(0,3),styleButtons.slice(3)),
          color('fill',['节点填充','Node fill'],object(card?.fill),'paint-bucket'),
          color('line',['节点轮廓','Node outline'],object(card?.line),'pen-line'))),contextual:true });
    }
  }
  return tabs;
}

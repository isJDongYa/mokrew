import type { PdfObjectPick } from './pdf-object-picks.js';
import type { WorkbookXmlMap, WorkbookXmlValueCommand } from '@mokrew/contracts/spreadsheet-package';
import type { WordRevisionRange } from '@mokrew/document/docx/revision-selection';
import { button, element } from './dom.js';
import { OfficeTools } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { WordTypography } from './word-typography.js';
import type { WordListRange } from './word-list-marker.js';
import type { WordCellRange, WordTableMetrics } from './word-table-selection.js';

export type OfficeDisplay = 'navigation' | 'properties' | 'ruler' | 'guides' | 'grid' | 'marks' | 'fieldShading' | 'layers' | 'notes';
export type OfficeFile = { sourceSha256?: string; sourceAddress?: string; confirmSource?: () => Promise<void>; path: string; name: string; mime: string; base64: string };
export type OfficeView = {
  tools: OfficeTools;
  pageTools: HTMLElement;
  show: (area: OfficeDisplay) => boolean;
  toggle: (area: OfficeDisplay) => void;
  search: (replace?: boolean) => void;
  readWordVector?: (drawingId:string,resource:string)=>Promise<{base64:string;valid:()=>boolean}>;
  wordObjects?: {
    active: () => boolean; toggle: () => void; boxActive: () => boolean;
    toggleBox: () => void; toggleCells: () => void;
    arrangement: ReturnType<typeof import('./word-grouping.js').wordGroupSelection>['homeArrangement'];
    drawingGrid:ReturnType<typeof import('./word-drawing-grid.js').wordDrawingGrid>;
  };
  previewWordBackground?: (color?: string) => void;
  previewWordParagraphSurface?: (paragraphIds: string[], format?: Fields) => void;
  readonly wordTypography?: WordTypography;
  previewWordFont?: (format?: Fields, paragraph?: boolean) => void;
  transparentWordPicture?: (picture:Fields)=>void;
  processWordPictures?: (task:import('./word-picture-batch.js').WordPictureTask,id:string)=>void;
  wordPictureImage?: (drawingId:string)=>HTMLImageElement|null;
  previewWordWrap?: (drawingId: string, wrap?: string) => void;
  wordStyles?: ReturnType<typeof import('./word-style-pane.js').wordStylePane>;
  wordTaskPane?:(name:'properties'|'styles'|'objects')=>void;
  openWordBookmark?:(name:string)=>void;
  wordLinkLocation?:()=>{path?:string;workspace?:string};
  wordFullScreen?:()=>void;
  wordCapture?:{
    hidden:boolean;
    open:(shape:import('./office-capture.js').CaptureShape,readText:boolean)=>void;
    hide:(hidden:boolean)=>void;
  };
  wordClip?:(target:Fields)=>void;
  pickWordColor?:import('./word-color-sample.js').WordColorSampler;
  wordPen?:ReturnType<typeof import('./word-draw-tools.js').bindWordPen>;
  wordSectionNavigation?:()=>void;
  wordExportPdf?:()=>void;
  wordImportPdf?:()=>void;
  wordImageText?:(mode:import('./word-image-text.js').ImageTextMode,picture?:Fields)=>void;
  compressWordCopy?:()=>void;
  wordDocumentOutput?:(anchor:HTMLElement,mode:'split'|'merge')=>void;
  wordEditArt?:(anchor:HTMLElement)=>void;
  wordNavigationPane?:(mode:'outline'|'pages'|'sections'|'bookmarks'|'find')=>void;
  wordNavigationPosition?:()=> 'left'|'right'|'hidden';
  wordDockNavigation?:(position:'left'|'right'|'hidden')=>void;
  wordSwitchTab?: (id:'mailings'|'reference'|'draw'|'review'|'layout'|'developer'|'tools')=>void;
  wordStepNote?: (type:'footnote'|'endnote',direction:-1|1)=>void;
  wordGoTo?: (anchor:HTMLElement)=>void;
  selectWordTablePart?: (scope: 'cell' | 'row' | 'column' | 'table') => void;
  holdWordColorTarget?: () => (() => void) | undefined;
  sheetData: (kind:'protection-verifier'|'shareRange'|'surveyIntake'|'selection-sort'|'selection-region'|'table-style-preview'|'grid'|'delimitedTarget',request:Fields) => Promise<Fields>;
  localData:import('./sheet-local-data.js').DataContext;
  openSheetWindow?:()=>Promise<void>;
  sheetAttachment: (sheetId:string,drawingId:string) => Promise<void>;
  placeSheetCamera: (selection: SheetSelection, control: HTMLElement) => void;
  sheetCamera: (selection:SheetSelection,source:string,name:string) => Promise<void>;
  sheetMerge: (anchor:HTMLElement,selection:SheetSelection,variant?:'all'|'rows'|'center'|'join'|'equal') => Promise<void>;
  sheetRtd: (anchor: HTMLElement) => void;
  xmlMap: {
    sources: () => Promise<WorkbookXmlMap[]>;
    import: (mapId: string, base64: string) => Promise<{ commands: WorkbookXmlValueCommand[]; matched: number }>;
    export: (mapId: string) => Promise<{ name: string; xml: string }>;
  };
  navigate: (page: number) => void;
  file: (caption: Caption, anchor: HTMLElement, accept: readonly string[], run: (data: OfficeFile) => Promise<void>, purpose?: 'word-field') => void;
  files: (caption: Caption, accept: readonly string[], run: (data: OfficeFile[]) => Promise<void>, anchor?: HTMLElement) => void;
};

export type WordSelection = {
  webLayout?: boolean;
  paragraph?: Fields;
  picture?: Fields;
  attachment?: Fields;
  chart?: Fields;
  diagram?: Fields;
  shape?: Fields;
  textBox?: Fields;
  textBoxes?: Fields[];
  floatingPeers?: string[];
  start?: number;
  end?: number;
  typingFormat?: Fields;
  listRange?: WordListRange;
  revisionRange?: WordRevisionRange;
  nestedTextRange?: boolean;
  backward?: boolean;
  cellRange?: WordCellRange;
  tableMetrics?: WordTableMetrics;
  table?: Fields;
  row?: Fields;
  cell?: Fields;
};

export type SheetFillEdit = { mode: 'repeat' | 'linear' | 'growth' | 'date' | 'direction'; direction?:'down'|'right'|'up'|'left'; step?: number; unit?: string;
  visibleOnly?: boolean; range?: string; source?: string };

export type SheetSelectionEdit = { operation: 'to-number' | 'to-text' }
  | { operation: 'insert-text'; text: string; placement: string };

export type SheetSelection = {
  writable?:boolean;
  sheet: string;
  cell: string;
  range: string;
  row: number;
  column: number;
  endRow: number;
  endColumn: number;
  ranges?: readonly string[];
  visibleRange?: string;
  value: string;
  style?: Fields;
  mixedStyles?: readonly string[];
  hyperlink?:import('./sheet-cell.js').Cell['hyperlink'];
};

export type SlideSelection = { slide?: Fields; shapes: Fields[]; shapeOrder?: readonly string[]; cellId?: string; cellEnd?: string; sectionId?: string;
  chartElement?: import('./slide-chart-scene.js').ChartElement;
  textRange?: { start: number; end: number }; textEditing?: boolean; insertionFormat?: Fields; selectedFormats?: Fields[];
  inheritedTextFormat?: Fields; placedText?: Fields; editorParagraphs?: Fields[] };

export type PdfSelectedWidget = { field: Fields; widget: Fields };
export type PdfSelection = {
  page: number;
  point?: { x: number; y: number };
  box?: { x: number; y: number; width: number; height: number };
  quadPoints?: number[];
  selectedArea?: boolean;
  selectedText?: boolean;
  suggestionQuads?: number[];
  textRange?: { start: number; end: number };
  nativeTextRange?: { anchor:{ item: Fields; offset: number }; focus:{ item: Fields; offset: number } };
  textStyleRanges?: readonly {text:Fields;start:number;end:number}[];
  text?: Fields;
  textBlocks?: readonly Fields[];
  image?: Fields;
  path?: Fields;
  form?: Fields;
  objects?: readonly PdfObjectPick[];
  annotation?: Fields;
  field?: Fields;
  fieldWidgets?: readonly PdfSelectedWidget[];
};

export const typefaces = ['Aptos', 'Arial', 'Calibri', 'Cambria', 'Georgia', 'Helvetica', 'Times New Roman',
  'Courier New', '苹方-简', '微软雅黑', '宋体', '黑体'].map(name => [name, [name, name]] as const);

export const fontSizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 40, 48, 56, 64, 72]
  .map(size => [String(size), [String(size), String(size)]] as const);

export const alignments = [
  ['left', ['左对齐', 'Align left'], 'align-left'], ['center', ['居中', 'Center'], 'align-center'],
  ['right', ['右对齐', 'Align right'], 'align-right'], ['justify', ['两端对齐', 'Justify'], 'align-justify'],
] as const;

export function officeViewTools(view: OfficeView, areas: readonly OfficeDisplay[]): HTMLElement[] {
  const labels = {
    navigation: [['导航窗格', 'Navigation pane'], 'panel-left'],
    properties: [['属性窗格', 'Properties pane'], 'panel-right'],
    ruler: [['标尺', 'Ruler'], 'ruler'],
    guides: [['参考线', 'Guides'], 'grid-2x2'],
    grid: [['网格', 'Grid'], 'grid-3x3'],
    marks: [['显示格式标记', 'Show formatting marks'], 'pilcrow'],
    fieldShading: [['显示域底纹', 'Show field shading'], 'braces'],
    layers: [['图层', 'Layers'], 'layers'],
    notes: [['显示讲者备注', 'Show speaker notes'], 'notebook-pen'],
  } as const;
  return areas.map(area => view.tools.action(labels[area][0], labels[area][1], () => view.toggle(area), { pressed: view.show(area) }));
}

export function navigationItem(name: string, label: string, activate: (event: MouseEvent) => void, thumbnail?: HTMLElement): HTMLButtonElement {
  const item = button(name, activate, undefined, 'office-nav-item');
  const index = element('span', 'office-nav-index', label);
  if (thumbnail) item.replaceChildren(index, thumbnail);
  else item.prepend(index);
  return item;
}

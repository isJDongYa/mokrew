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
import type { Appearance3d, DrawingEffects, DrawingParts, NativeDrawingProperties } from './presentation/drawingModel.js';
import type { ResourceSnapshot } from './ast/resourceBytes.js';
import type { DrawingTransform } from '@mokrew/pptx-shared/drawing-frame';
import type { PptxPlaceholder } from './ast/placeholder.js';

export interface PresentationNamespaces {
  readonly conformance: 'strict' | 'transitional';
  readonly drawingml: string;
  readonly presentationml: string;
  readonly relationshipAttributes: string;
  readonly documentRelationships: string;
  readonly chart: string;
}

type DiagramPaint = { kind?: string; scheme?: string; color?: string; transparency?: number };

export type { PresentationBodyProperties, PresentationCharacterStyle } from './presentation/drawingModel.js';

type ThemeNames = Readonly<Record<string, string>>;

export interface PresentationTheme {
  name?: string;
  partPath?: string;
  overridePartPath?: string;
  colorSchemeName?: string;
  fontSchemeName?: string;
  formatSchemeName?: string;
  fonts?: ThemeNames;
  colors?: Readonly<Record<string, string | undefined>>;
  colorMap?: ThemeNames;
  placeholderColor?: { index?: number; color?: string; transparency?: number };
  family?: { name?: string; id?: string; variantId?: string };
  colorVariants?: readonly { name: string; colors: ThemeNames; colorMap: ThemeNames }[];
  supplementalFonts?: { major: ThemeNames; minor: ThemeNames };
  effectStyles?: readonly {
    index: number;
    effects?: DrawingEffects;
    effectDag?: boolean;
    scene3d?: boolean;
    shape3d?: boolean;
    appearance3d?: Appearance3d;
  }[];
}

type TextSpacing = {kind:string;value:number};
type TextImage = {
  resourceId?:string; dataBase64?:string; mimeType?:string; relationshipId?:string; partPath?:string;
};
export type TextBullet = TextImage & {
  kind:string;
  character?: string; type?:string; startAt?:number;
};
export type TextSettings = {
  anchor?:string; columns?:number; columnSpacing?:number; rightToLeftColumns?:boolean;
  overflow?:string | null; fontScale?:number | null; lineSpaceReduction?:number | null; vertical?:string; wrap?:string;
  verticalOverflow?:string; horizontalOverflow?:string; topInset?:number; rightInset?:number; bottomInset?:number; leftInset?:number;
  textWarp?:PresentationEdit['textWarp']; textFormat3d?:TextScene | null; textRotation3d?:TextScene | null;
  level?:number; alignment?:string; fontAlignment?:string; marginLeft?:number; marginRight?:number; indent?:number;
  defaultTabSize?:number; rightToLeft?:boolean; eastAsianLineBreak?:boolean; latinLineBreak?:boolean; hangingPunctuation?:boolean;
  lineSpacing?:TextSpacing; spaceBefore?:TextSpacing; spaceAfter?:TextSpacing;
  tabStops?: readonly {position?:number; alignment?:string}[];
  bullet?:TextBullet;
};
type TextBevel = {preset:string; width:number; height:number};
export type TextScene = {
  camera?:string; x?:number; y?:number; z?:number; fieldOfView?:number;
  material?:string; depth?:number; contour?:number; topBevel?:TextBevel; bottomBevel?:TextBevel;
  extrusionColor?:string; contourColor?:string;
};
type NativeTextRun = import('./presentation/drawingModel.js').PresentationRun;
export type TextPaint = Exclude<NativeTextRun['textPaint'], {kind:'image'}> | (TextImage & {kind:'image'}) | {kind:'inherit'};
export type TextStyle = Partial<Omit<NativeTextRun, 'fontSize' | 'textPaint' | 'textOutline' | 'hyperlink' | 'fontRoles'>> & {
  fontRoles?: Partial<NonNullable<NativeTextRun['fontRoles']>>;
  textPaint?: TextPaint;
  textOutline?: (NonNullable<NativeTextRun['textOutline']> & {kind?:string}) | {kind:'none'; width?:number} | null;
  hyperlink?:{kind:string;target?:string;relationshipId?:string;targetSlideId?:string};
  fontSize?:number | null; textEffect?: {kind:string; settings?:PresentationEdit['settings']};
};
export type EditParagraph = Partial<Omit<import('./presentation/drawingModel.js').PresentationParagraph, 'runs' | 'tabStops' | 'bullet'>> & {
  tabStops?:TextSettings['tabStops'];
  bullet?:TextBullet;
  runs: readonly (Partial<Omit<NativeTextRun, 'break' | 'textPaint' | 'hyperlink'>> & {
    text:string; break?:boolean; textPaint?:TextPaint; hyperlink?:{kind:string;target?:string;relationshipId?:string;targetSlideId?:string};
  })[];
};
export type WorkbookCellChange = {sheet:string; cell:string; value:string|number; expected?:string|number|null};
type ChartSeriesInput = {
  index:number; name?:string | number; categories?:readonly (string|number)[]; values?:readonly (string|number)[];
  xValues?:readonly (string|number)[]; yValues?:readonly (string|number)[]; bubbleSizes?:readonly (string|number)[];
};

// Internal editing helpers also accept the payload after dispatch has consumed the command kind.
export type PresentationEdit = import('./presentation/showExtensions.js').ShowExtensionValues & import('./ast/tableStructure.js').TableGridMarkup & {
  recentColors?: readonly string[];
  defaultTableStyleId?: string;
  declaredConformance?: string | null;
  images?: readonly {name:string; mimeType:string; dataBase64:string}[];
  readonly kind: string;
  slideId?: string;
  shapeId?: string;
  slideIds?: readonly string[];
  shapeIds?: readonly string[];
  parentId?: string;
  name?: string;
  text?: string;
  alt?: string;
  title?: string | number | null;
  dataBase64?: string;
  mimeType?: string;
  sameDocument?: boolean;
  clipboardToken?: string;
  offsetX?: number;
  offsetY?: number;
  svgBase64?: string;
  focalPoint?: {x: number; y: number};
  replacementMode?: string;
  // Page order, content placement and references used by slide commands.
  position?: number | string;
  sectionId?: string;
  targetSectionId?: string;
  targetSlideIds?: readonly string[];
  sourceSlideId?: string;
  allocatedSlideId?: string;
  startSlideId?: string;
  customShowId?: string;
  showMasterShapes?: boolean;
  hidden?: boolean;
  all?: boolean;
  count?: number;
  creationId?: number;
  placeholderId?: string;
  placeholderIndex?: number;
  expectedTarget?: {slideId:string; shapeId:string; groupPath: readonly string[]; nodeId:string};
  ownership?: {comments:string; authors:string; removed:boolean; pruned:boolean};
  placeholder?: PptxPlaceholder | import('./ast/chartInsertion.js').PptxChartInsertion['placeholder'];
  mastersOnly?: boolean;
  preferExistingLayout?: boolean;
  resetColorMap?: boolean;
  reset?: 'fill' | 'line' | 'theme';
  includeNotes?: boolean;
  masterPartPath?: string;
  layoutPartPath?: string;
  themePartPath?: string;
  component?: string;
  sampleLanguage?: string;
  fonts?: import('./ast/masterDesign.js').PptxDesignFonts;
  preserve?: boolean;
  vertical?: boolean | 'east-asian-vertical';
  // Shape, image and sound properties.
  bounds?: PresentationDrawing['bounds'];
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  dx?: number;
  dy?: number;
  deltaX?: number;
  deltaY?: number;
  rotation?: number;
  deltaDegrees?: number;
  flipHorizontal?: boolean;
  flipVertical?: boolean;
  description?: string | null;
  decorative?: boolean;
  designElement?: boolean;
  editable?: boolean;
  tagName?: string;
  tagValue?: string;
  locks?: PresentationDrawing['locks'];
  relativeToShapeId?: string;
  relativeTo?: string;
  placement?: string;
  alignment?: string;
  direction?: string;
  color?: string;
  transparency?: number;
  highlighter?: boolean;
  preset?: string;
  type?: string;
  styleId?: string;
  imageResourceId?: string;
  previewBase64?: string;
  base64?: string;
  fileName?: string;
  fitImage?: boolean;
  resizeFrame?: boolean;
  sourceHash?: string;
  compressionEditData?: string;
  crop?: PresentationDrawing['crop'];
  fillMode?: string;
  externalSource?: string;
  playback?: Partial<NonNullable<PresentationDrawing['playback']>> | null;
  volume?:number;
  muted?:boolean;
  playAcrossSlides?:number;
  showWhenStopped?:boolean;
  rewind?:boolean;
  captionId?: string;
  label?: string;
  language?: string;
  // Text, diagram and comment selections.
  nodeId?: string;
  emptyNode?: boolean;
  draftText?: string;
  layout?: string;
  branchLayout?: string;
  palette?: string;
  labels?: readonly string[];
  search?: string;
  replacement?: string;
  matchCase?: boolean;
  paragraph?: number;
  paragraphStart?: number;
  paragraphEnd?: number;
  offset?: number;
  length?: number;
  expected?: string;
  paragraphTexts?: readonly string[];
  expectedParagraphTexts?: readonly string[];
  paragraphOrigins?: readonly (number | null)[];
  textDirection?: string;
  verticalAlignment?: string;
  commentId?: string;
  authorId?: string;
  authorInitials?: string;
  authorName?: string;
  authorProviderId?: string;
  authorUserId?: string;
  providerId?: string | null;
  userId?: string | null;
  initials?: string;
  authorOnly?: boolean;
  createdAt?: string;
  expectedEditCount?: number;
  replyId?: string;
  status?: string;
  completionPercent?: number;
  reactionType?: string;
  assignedAuthorIds?: readonly string[];
  // Table cells, rows, columns, chart data and bindings.
  table?: PresentationTable;
  cellId?: string;
  cellPatches?: readonly import('./presentation/tablePaint.js').TableCellPatch[];
  imageAsset?: import('./ast/pictureFills.js').PictureFillAsset;
  startCellId?: string;
  endCellId?: string;
  startId?: string;
  endId?: string;
  rowId?: string;
  columnId?: string;
  referenceRowId?: string;
  referenceColumnId?: string;
  nativeTrackId?: number;
  borderSegment?: boolean;
  headerScheme?: string;
  dataScope?: string;
  sharedBinding?: {chartPart: string; workbookPart: string; publication: { changes: readonly WorkbookCellChange[] }; workbookOnly?: boolean};
  plotIndex?: number;
  workbookPart?: string;
  // Show, view and printer settings.
  showNumber?: boolean;
  footer?: string;
  date?: string;
  dateAutomatic?: boolean;
  header?: string;
  lastView?: string;
  gridSpacing?: {width:number; height:number};
  showGuides?: boolean;
  showNotesGuides?: boolean;
  snapToGrid?: boolean;
  snapToObjects?: boolean;
  readOnlyRecommended?: boolean;
  zoomPercent?: number;
  loop?: boolean;
  showAnimation?: boolean;
  showNarration?: boolean;
  useTimings?: boolean;
  showScrollbar?: boolean;
  penColor?: string;
  restartMilliseconds?: number;
  printWhat?: string;
  frameSlides?: boolean;
  printHiddenSlides?: boolean;
  scaleToFitPaper?: boolean;
  handoutOrder?: string;
  colorMode?: string;
  // Transition and animation settings.
  animationId?: string;
  behaviorTimeNodeId?: string;
  mediaShapeId?: string;
  bookmarkName?: string;
  presetSubtype?: number;
  accelerate?: number;
  decelerate?: number;
  durationMs?: number;
  delayMs?: number;
  autoReverse?: boolean;
  bounceEnd?: number;
  trigger?: string;
  triggerShapeId?: string | null;
  paragraphBuild?: string;
  motionPath?: string;
  repeatTimes?: number;
  presetBounceEnd?: number;
  textIntervalMs?: number;
  event?: string;
  // Named payloads for table and chart data, text and drawing edits.
  range?: {start: number; end: number};
  paragraphSlice?: {start:number; end:number; expectedCount:number; number?:number};
  paragraphs?: readonly EditParagraph[];
  style?: TextStyle | import('@mokrew/pptx-shared/pptx-picture-effects').PictureCarouselOptions['style'];
  replacements?: readonly {paragraphIndex: number; runIndex: number; expected: string; text: string; afterField?:string; paragraphProperties?:TextSettings}[];
  expectedLinks?: readonly string[];
  hyperlink?: {kind?:string; relationshipId?:string; target:string; tooltip?:string; targetSlideId?: string} | null;
  textWarp?: {preset:string; adjustments?:readonly {name:string; value:number}[]};
  properties?: TextSettings;
  from?: string;
  to?: string;
  effect?: string;
  startPoint?: {x:number;y:number};
  endPoint?: {x:number;y:number};
  startConnection?: NonNullable<PresentationDrawing['startConnection']> | null;
  endConnection?: NonNullable<PresentationDrawing['endConnection']> | null;
  fill?: PresentationDrawing['fill'];
  line?: Partial<NonNullable<PresentationDrawing['line']>> & {
    color?:string; scheme?:string; transparency?:number; noFill?:boolean; kind?:string;
    schemeTransforms?: readonly {type:string; amount:number}[]; colorSource?:object; stops?: readonly object[]; angle?:number; path?:string;
  } | null;
  action?: {kind:string; target?:string; targetSlideId?:string; tooltip?:string; rawAction?:string; relationshipTarget?:string;
    jump?: string; soundResourceId?: string; actionSetting?: {kind:string};
    sound?: {resourceId?:string; relationshipId?:string; name?:string; builtIn?:boolean};
    name?:string; mimeType?:string; loop?:boolean; dataBase64?:string} | null;
  path?: {closed:boolean; commands: {kind:'moveTo'|'lnTo'|'quadBezTo'|'cubicBezTo'; points:{x:number; y:number}[]}[]};
  extension?: string;
  transformProperty?: string;
  frame?: PresentationDrawing['bounds'];
  tile?: PresentationDrawing['tile'];
  fromPicture?: {shapeId:string; resourceId:string; sourceHash:string};
  poster?: {dataBase64:string; mimeType:string} | null;
  sourceResource?: string;
  originalResource?: string;
  gradientStop?: {index:number; color?:string; position?:number; transparency?:number};
  points?: readonly {x:number; y:number; pressure?:number}[];
  colors?: Readonly<Record<string,string>>;
  paint?: {channel: string};
  layoutOrder?: readonly string[];
  relations?: readonly import('./ast/masterDesign.js').PptxDesignPartRelation[];
  relationshipIds?: Readonly<Record<string,string>>;
  appendRows?: boolean;
  changes?: readonly WorkbookCellChange[];
  workbookChanges?: readonly WorkbookCellChange[];
  appendedRows?: readonly WorkbookCellChange[];
  literalEdits?: readonly {index:number; points: readonly {index:number; before:number; value:string|number}[]}[];
  series?: readonly ChartSeriesInput[];
  cells?: readonly (readonly string[])[];
  values?: readonly (readonly string[])[];
  rows?: number;
  columns?: number;
  heights?: readonly number[];
  widths?: readonly number[];
  border?: PresentationDrawing['line'];
  format?: {
    bold?: boolean; italic?: boolean; underline?: boolean; fontSize?: number; color?: string;
    fontFamily?: string; alignment?: string; fill?: DiagramPaint | null;
    textColor?: DiagramPaint; line?: (DiagramPaint & {width?: number}) | null;
  };
  quickStyle?: string;
  target?: string;
  targets?: readonly string[];
  value?: string | boolean | number | null | ParsedPresentation['customShows'][number] | ParsedPresentation['sections'][number];
  theme?: string;
  partPaths?: readonly string[];
  slideNumbers?: readonly number[];
  background?: import('./ast/pictureFills.js').PictureFillProjection | null |
    (import('./ast/pictureFills.js').PictureFillAsset & {mode:'stretch'; kind?:never}) | Readonly<{
    kind:'solid'|'gradient'|'pattern'|'none'|'group'; scheme?:string; color?:string; transparency?:number;
  }>;
  transition?: Partial<import('./ast/transitionMarkup.js').ProjectedTransition> | null;
  patch?: boolean;
  trim?: PresentationDrawing['mediaTrim'] | null;
  fade?: PresentationDrawing['mediaFade'] | null;
  bookmarks?: PresentationDrawing['mediaBookmarks'];
  autoplay?: boolean;
  fullScreen?: boolean;
  startDelayMs?: number;
  narration?: boolean;
  selection?: ParsedPresentation['showProperties']['selection'];
  extendedGuides?: boolean;
  extendedNotesGuides?: boolean;
  guides?: ParsedPresentation['viewProperties']['guides'];
  notesGuides?: ParsedPresentation['viewProperties']['notesGuides'];
  slideViewport?: ParsedPresentation['viewProperties']['slideViewport'];
  paneLayout?: {left?:number; top?:number};
  normalView?: ParsedPresentation['viewProperties']['normalView'];
  node?: Partial<ModernComment>;
  fields?: Partial<ModernComment>;
  anchor?: string | {kind:string; slideId?:string; shapeId?:string; wholeShape?:boolean; start?:number; length?:number;
    targets?: readonly {kind:string; shapeId?:string; start?:number; length?:number}[]};
  startDate?: string | null;
  dueDate?: string | null;
  marginLeft?: number | null;
  marginRight?: number | null;
  marginTop?: number | null;
  marginBottom?: number | null;
  firstRow?: boolean;
  firstColumn?: boolean;
  lastRow?: boolean;
  lastColumn?: boolean;
  bandedRows?: boolean;
  bandedColumns?: boolean;
  rightToLeft?: boolean;
  nativeIdentity?: {authorId:string; index:string};
  retiredCustomXml?: readonly {partPath:string; propertiesPart?:string; hasRelationships?:boolean}[];
  settings?: {fieldOfView?:number; radius?:number; distance?:number; direction?:number; color?:string; opacity?:number; extent?:number} | null;
  source?: ReturnType<typeof import('./presentation/drawingEffectValues.js').normalizePptxDrawingEffect> | null;
  transientMedia?: {shape:PresentationDrawing; changes:import('./ast/mediaResources.js').PptxMediaChanges;
    assets:Readonly<Record<string,import('./ast/mediaResources.js').PptxMediaAsset | undefined>>};
  ids?: readonly number[];
  removedPart?: string;
  // Command routing and change history.
  mode?: string;
  gap?: number;
  degrees?: number;
  quality?: number;
  operation?: string;
  aspect?: string;
  createOnly?: boolean;
  expectedPropertyId?: number;
  expectedValueType?: string;
  valueType?: string;
  partPath?: string;
  role?: string;
  index?: number;
  field?: string;
  host?: string;
  dirty?: readonly string[];
  commandKind?: string;
  token?: {kind:string; text?:string; paragraph?:number; equation?:number; left?:string; right?:string};
  equation?:number;
  address?:string;
  remove?: boolean;
  command?: PresentationEdit;
  commands?: readonly PresentationEdit[];
  inverse?: PresentationEdit;
  redo?: PresentationEdit;
  drawingCreationIds?: Readonly<Record<string,string>>;
  relationships?: readonly import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship[];
  pictures?: ClipboardDependencies;
  markup?: import('./presentation/diagramModel.js').DiagramMarkup;
  commentAuthors?: readonly LegacyAuthor[] | ImportRoster;
  comments?: PresentationSlide['comments'];
  commentEdits?: readonly PresentationEdit[];
  tableEdits?: readonly PresentationEdit[];
  sections?: ParsedPresentation['sections'];
  textLinks?: Readonly<Record<string, PresentationTextLink>>;
  textPictureAssets?: Readonly<Record<string, import('./ast/textPictureAssets.js').PptxTextPictureAsset>>;
};

// Shape trees are projected slide content. Identifiers stay stable across edits and groups.
type NativeCell = NonNullable<DrawingParts['rows']>[number]['cells'][number];
export type PresentationCell = Pick<NativeCell, 'id' | 'row' | 'column' | 'text' | 'rowSpan' | 'columnSpan'> &
  Partial<Omit<NativeCell, 'textBody' | 'fill' | 'borders'>> & {
    readonly textBody?: NonNullable<PresentationDrawing['textBody']>;
    readonly fill?: NonNullable<NativeCell['fill']> | NonNullable<import('./presentation/tablePaint.js').TableCellPatch['fill']>;
    readonly borders?: Readonly<Record<string,NonNullable<NativeCell['borders']>[string] |
      NonNullable<import('./presentation/tablePaint.js').TableCellPatch['borders'][string]>>>;
  };
export type PresentationRow = Omit<NonNullable<DrawingParts['rows']>[number], 'cells'> & {
  readonly cells: readonly PresentationCell[];
};
type InsertedAttachment = ReturnType<typeof import('./ast/attachmentCreation.js').createPptxAttachmentShape>;
type WorkbookObject = NonNullable<DrawingParts['embeddedObject']> | InsertedAttachment['embeddedObject'];
type PendingWorkbookObject = Omit<WorkbookObject,'fallback'> & {
  pendingWorkbook: true;
  fallback: Omit<NonNullable<WorkbookObject['fallback']>, 'pictureSources' | 'resourceId'> & {
    resourceId: string;
    pictureSources: Partial<NonNullable<DrawingParts['pictureSources']>>;
  };
};
type DiagramProjection = NonNullable<DrawingParts['diagram']>;
type DiagramAppearance = Readonly<{
  layout?: string; palette?: string; reset?: boolean; direction?: string;
}>;
export type PresentationDrawing = DrawingTransform & NativeDrawingProperties & {
  readonly chartAppearance?: NonNullable<DrawingParts['chartAppearance']> | import('./ast/chartAppearance.js').PptxChartAppearance;
  readonly line?: Partial<NonNullable<DrawingParts['line']>> | null;
  readonly drawing3dMarkup?: Partial<NonNullable<DrawingParts['drawing3dMarkup']>>;
  readonly childBounds?: DrawingTransform['bounds'];
  readonly mediaCaptions?: readonly Partial<NonNullable<DrawingParts['mediaCaptions']>[number]>[];
  readonly pictureSources?: Partial<NonNullable<DrawingParts['pictureSources']>>;
  readonly embeddedObject?: WorkbookObject | PendingWorkbookObject;
  readonly diagram?: Omit<DiagramProjection, 'appearance'> & { readOnlyReason?: string; appearance: DiagramAppearance };
  readonly diagramMarkup?: import('./presentation/diagramModel.js').DiagramMarkup;
  readonly drawingExtensionChanges?: readonly import('./ast/drawingExtensions.js').DrawingExtensionChange[];
  readonly rows?: readonly PresentationRow[];
  readonly effects?: readonly (NonNullable<DrawingParts['effects']>[number] |
    {type: 'softEdge'; radius: number})[];
  readonly id: string;
  readonly type: string;
  readonly resourceId?: string;
  readonly previewResourceId?: string;
  readonly altText?: string;
  readonly text?: string;
  readonly children?: readonly PresentationDrawing[];
  readonly placeholder?: PptxPlaceholder;
  readonly transformExplicit?: boolean;
  readonly placeholderSources?: {
    ambiguous?: readonly { layer: string; shapeIds: readonly string[] }[];
    direct?: {partPath: string; shapeId: string};
    layout?: {partPath: string; shapeId: string};
    master?: {partPath: string; shapeId: string};
    autofit?: string; transform?: string;
  };
  readonly diagramChangedSlots?: readonly import('./ast/diagramCreation.js').PptxDiagramPartSlot[];
  readonly playback?: import('./ast/mediaPlayback.js').MediaPlayback;
  readonly textBody?: { properties?: import('./presentation/drawingModel.js').PresentationBodyProperties; text?: string; paragraphs: readonly import("./presentation/drawingModel.js").PresentationParagraph[] };
  readonly meta?: ReturnType<typeof import('@mokrew/document/metadata/metadata').createNodeMeta>;

}

export type PresentationTable = PresentationDrawing & Required<Pick<PresentationDrawing, 'rows' | 'columns'>>;

export function isPresentationTable(drawing: PresentationDrawing): drawing is PresentationTable {
  return drawing.type === 'table' && !!drawing.rows && !!drawing.columns;
}

type ParsedSnapshot = ReturnType<typeof import('./parser/presentation.js').parsePptxPresentationAst>;
type ParsedPresentation = ParsedSnapshot['presentation'];
type ParsedSlide = ParsedPresentation['slides'][number];
type Notes = Extract<ParsedSlide['notes'], { partPath: string }>;
type PresentationNotes = Pick<ParsedSlide['notes'], 'partPath' | 'text' | 'elements' | 'inheritedElements'> &
  Partial<Omit<Notes, 'partPath' | 'text' | 'elements' | 'inheritedElements'>> & {
    readonly themeSource?: NonNullable<import('./presentation/presentationModel.js').DesignPart['themeSource']>;
    readonly paragraphs?: readonly (import('./presentation/drawingModel.js').PresentationParagraph | (EditParagraph & {text:string}))[];
    readonly paragraphOrigins?: readonly (number | null)[];
  };
type LegacyComment = ParsedSlide['comments'][number];
type ModernComment = ParsedSlide['modernComments'][number];
type ParsedReaction = ModernComment['reactions'][number];
type Reaction = Omit<ParsedReaction, 'authorInitials'> & Partial<Pick<ParsedReaction, 'authorInitials'>>;
type ParsedReply = ModernComment['replies'][number];
type Reply = Omit<ParsedReply, 'authorInitials' | 'text' | 'reactions'> & Partial<Pick<ParsedReply, 'authorInitials' | 'text'>> & {
  readonly reactions: readonly Reaction[];
};
type CommentThread = Reply & Partial<Omit<ModernComment, keyof Reply | 'replies' | 'assignedAuthors'>> & {
  readonly assignedAuthors?: readonly (Omit<NonNullable<ModernComment['assignedAuthors'][number]>, 'partPath'> & {partPath?: string} | undefined)[];
  readonly replies: readonly Reply[];
};
type Background = ParsedSlide['background'] | Readonly<{
  kind: 'properties';
  fill: import('./ast/pictureFills.js').ShapePictureFill |
    ReturnType<typeof import('./presentation/slideBackground.js').normalizeSlideBackground>;
}>;
type EditableSlideFields = 'notes' | 'background' | 'directBackground' | 'comments' | 'modernComments';
export type PresentationSlide = Partial<Omit<ParsedSlide, EditableSlideFields>> &
  Pick<ParsedSlide, 'id' | 'partPath' | 'meta' | 'name' | 'elements' | 'directElements' | 'inheritedElements' | 'animations' |
    'showMasterShapes' | 'showMasterPlaceholderAnimations' | 'hidden' | 'inheritedBackground' | 'inheritedBackgroundOrigin'> & {
    readonly title?: string;
    readonly background: Background;
    readonly directBackground?: Background;
    readonly notes: PresentationNotes;
    readonly comments: readonly (Partial<LegacyComment> & Pick<LegacyComment, 'id' | 'meta' | 'text'>)[];
    readonly modernComments: readonly CommentThread[];
  };

export type PresentationTextLink = {
  id: string; type: string; target: string; targetMode: 'Internal' | 'External';
  resolvedTarget?: string; targetSlideId?: string;
};

export type LegacyAuthor = Partial<ParsedPresentation['commentAuthors'][number]> &
  Pick<ParsedPresentation['commentAuthors'][number], 'meta'>;

export type ImportRoster = { partPath:string; authors:readonly import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement[] };
export type GroupFrame = DrawingTransform & { id: string; name: string; childBounds: DrawingTransform['bounds'] };
type GroupChange = {
  slideId: string; shapeId: string; parentId?: string;
  transforms: readonly (DrawingTransform & { shapeId: string })[];
} & (
  { kind: 'groupDrawing'; name: string; bounds: DrawingTransform['bounds']; memberIds: readonly string[] } |
  { kind: 'ungroupDrawing'; wrappers: readonly (GroupFrame & { memberId: string })[] }
);
export interface ClipboardDependencies {
  parts: readonly {
    partPath: string; mimeType: string; dataBase64: string;
    relationships: readonly import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship[];
  }[];
  relationships: readonly import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship[];
}
export type ShapeStructureEdit = Omit<PresentationEdit, 'placeholder' | 'source'> & {placeholder?:import('./ast/chartInsertion.js').PptxChartInsertion['placeholder']} & (
  {kind:'insertDrawing'; slideId:string; shapeId:string; syntax:import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement} |
  {kind:'insertTable'; slideId:string; shapeId:string; table:ReturnType<typeof import('./ast/tableCreation.js').createPptxTableShape>} |
  (ClipboardDependencies & {kind: 'insertClipboardShapes'; slideId: string;
    drawings: readonly import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement[]; parents?: Readonly<Record<string, string>>}) |
  (ClipboardDependencies & {kind: 'paintClipboardFormat'; slideId: string; shapeId: string;
    format: Parameters<typeof import('./ast/shapeFormatPainter.js').applyPptxShapeFormat>[1]}) |
  import('./ast/chartInsertion.js').PptxChartInsertion |
  import('./ast/attachmentCreation.js').PptxAttachmentInsertion |
  import('./ast/mergeShapes.js').PptxShapeMergeWrite |
  { kind: 'presentation.duplicateShape'; slideId: string; shapeId: string; snapshot: import('./editor/duplicateShape.js').GroupCopySnapshot;
    identities: Readonly<Record<string, string>>; drawingCreationIds: Readonly<Record<string,string>>;
    pairedModel?: boolean; append: boolean; pictures?: NonNullable<ReturnType<typeof import('./editor/duplicatePictures.js').copyPptxDrawingPictures>>['dependencies'];
    bounds?: PresentationDrawing['bounds']; name: string; availableShapeIds: readonly string[]; activeShapeIds: readonly string[] } |
  { kind: 'insertPicture' | 'replacePicture' | 'paintPicture'; preserveOriginal?: boolean; syntax?: import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement; slideId: string; shapeId: string;
    sources: readonly NonNullable<PresentationSnapshot['pictureAssets']>[string][] } |
  { kind: 'splitDiagram'; slideId: string; shapeId: string; syntax: import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
    relationships: readonly import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship[] } |
  { kind: 'insertDiagram'; slideId: string; shapeId: string; relationshipIds: import('./ast/diagramCreation.js').PptxDiagramPartPaths;
    identity: { id: string; name: string; title?: string; descr?: string };
    syntax: import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement; sourceIds: readonly string[];
    markup: Readonly<Record<import('./ast/diagramCreation.js').PptxDiagramPartSlot, import('./presentation/diagramModel.js').DiagramMarkup[string]>> } |
  { kind: 'insertInk'; slideId: string; shapeId: string; bounds: DrawingTransform['bounds'];
    source: {partPath: string; relationshipId: string; mimeType: string; syntax: import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement};
    thumbnail: {partPath: string; relationshipId: string; mimeType: string; dataBase64: string} } |
  GroupChange |
  { kind: 'presentation.deleteShape'; slideId: string; shapeId: string; removedShapeIds: readonly string[];
    pairedModel?: boolean; alternate?: string; math?: boolean; ink?: boolean } |
  { kind: 'insertMedia'; slideId: string; shapeId: string } |
  { kind: 'presentation.setConnectorConnections' | 'presentation.reorderShape'; slideId: string }
);
type SourceSnapshot = Pick<ParsedSnapshot,
  'authoredShapeIdsBySlide' | 'authoredGroupShapeIdsBySlide' | 'masterDesignIdentities' | 'drawingWrappers' |
  'textBodiesBySlide' | 'textInheritance' | 'mediaSourcesBySlide' | 'authoredTypefaces' | 'typefacesByPart' |
  'resourceMimeTypes' | 'modifyVerifier'>;
type DocumentState = Pick<import('./ast/model.js').PptxPresentationSnapshot, 'deliveryCopy' | 'signatureRemoval' | 'identityConflicts'>;

// Newly created design parts have no source markup until the package is serialized.
type EditableDesign<T> = Omit<T, 'background' | 'themeSource' | 'type'> & {
  readonly themeSource?: NonNullable<import('./presentation/presentationModel.js').DesignPart['themeSource']>;
  readonly type?: string;
  readonly background?: Background;
};
export type DrawingEffectEdit = Pick<PresentationEdit, 'slideId' | 'shapeId' | 'kind' | 'effect'> & {
  table?: boolean;
  source?: Readonly<{ attrs: Readonly<Record<string, string | number | undefined>>; color?: Readonly<{ rgb: string; opacity: number }> }> | null;
};
export type ChartDataEdit =
  | import('./ast/chartSources.js').PptxChartSourceEdit
  | import('./ast/chartAppearance.js').PptxChartAppearanceEdit
  | (PresentationEdit & { kind: 'presentation.setChartData' })
  | { kind: 'chartExtension'; slideId: string; shapeId: string; fieldId: string; action: string; formatCode?: string };

// Duplicating a slide stores only its outstanding edits, not the entire document.
export type SlideChangeSnapshot = Pick<PresentationSnapshot,
  'dirtyFields' | 'dirtyNodeIds' | 'shapeStructureEdits' | 'tableEdits' | 'commentEdits' |
  'modernCommentEdits' | 'chartDataEdits' | 'drawingEffectEdits' | 'mediaAssets' |
  'transitionSoundAssets' | 'pictureFillAssets' | 'textPictureAssets' | 'textBodiesBySlide' |
  'textLinks' | 'mediaResourceChanges' | 'embeddedWorkbookEdits'> & {
  readonly presentation: { readonly slides: readonly PresentationSlide[] };
  readonly resourcePaths?: readonly string[];
};

export interface PresentationSnapshot extends ResourceSnapshot, SourceSnapshot, DocumentState {
  readonly kind: 'pptx.presentation-ast';
  readonly retiredIdentities: import('./ast/nodeIdentity.js').PptxRetiredIdentities;
  readonly transitionSoundAssets?: Readonly<Record<string, { partPath: string; mimeType: string; dataBase64: string }>>;
  readonly attachmentAssets?: Readonly<Record<string, import('./ast/attachmentCreation.js').PptxAttachmentAsset>>;
  readonly pictureAssets?: Readonly<Record<string, {
    partPath: string; relationshipId: string; dataBase64: string; byteLength: number; mimeType: string; extension: string;
  }>>;
  readonly pictureFillAssets?: Readonly<Record<string, import('./ast/pictureFills.js').PictureFillAsset>>;
  readonly textPictureAssets?: Readonly<Record<string, import('./ast/textPictureAssets.js').PptxTextPictureAsset>>;
  readonly importedRelationships?: Readonly<Record<string, readonly import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship[]>>;
  readonly textLinks?: Readonly<Record<string, Readonly<Record<string, PresentationTextLink>>>>;
  readonly dirtyFields: Readonly<Record<string, readonly string[]>>;
  readonly dirtyNodeIds: readonly string[];
  readonly source: import('./parser/presentation.js').PptxSource;
  readonly meta: ReturnType<typeof import('@mokrew/document/metadata/metadata').createNodeMeta>;
  readonly resourcePaths: readonly string[];
  readonly presentation: Omit<ParsedPresentation, 'slides' | 'commentAuthors' | 'masters' | 'layouts' | 'modernCommentAuthors'> & {
    readonly modernCommentAuthors: readonly (Omit<ParsedPresentation['modernCommentAuthors'][number], 'partPath'> & { partPath?: string })[];
    readonly masters: readonly EditableDesign<ParsedPresentation['masters'][number]>[];
    readonly layouts: readonly EditableDesign<ParsedPresentation['layouts'][number]>[];
    readonly commentAuthors: readonly LegacyAuthor[];
    readonly slides: readonly PresentationSlide[];
  };
  readonly customPropertyIdHighWater?: number;
  readonly slideOrderDirty: boolean;
  readonly packageIdentity?: { contentType: string };
  readonly themeCopyOrigins?: Readonly<Record<string, string>>;
  readonly mediaResourceChanges?: Readonly<Record<string, Readonly<Record<string, import('./ast/mediaResources.js').PptxMediaChanges>>>>;
  readonly mediaAssets?: Readonly<Record<string, import('./ast/mediaResources.js').PptxMediaAsset>>;
  readonly customXmlEdits?: readonly import('./ast/customXml.js').CustomXmlEdit[];
  readonly auxiliaryPaperEdits: readonly import('./ast/auxiliaryPaper.js').PptxAuxiliaryPaperEdit[];
  readonly shapeStructureEdits: readonly ShapeStructureEdit[];
  readonly structuralEdits: readonly (Omit<PresentationEdit, 'placeholder'> & { kind: string;
    placeholder?: { shapeId: number; index: number }; snapshot?: SlideChangeSnapshot;
    masterSamples?: import('./editor/masterDesign.js').PptxDesignPlan['masterSamples'];
    layoutOrder?: readonly string[]; masterPaths?: readonly string[];
    parts?: readonly (string | import('./editor/importSlides.js').ImportPart)[]; modernCommentAuthors?: ImportRoster;
    masters?:readonly {id:number;relationshipId:string}[]; slides?:readonly {id:string;relationshipId:string}[];
    notesMaster?:{relationshipId:string}; relationshipAttributes?:string; presentationPart?:string; })[];
  readonly commentEdits: readonly PresentationEdit[];
  readonly modernCommentEdits: readonly import('./presentation/modernComments.js').ModernCommentEdit[];
  readonly tableEdits: readonly PresentationEdit[];
  readonly chartDataEdits: readonly ChartDataEdit[];
  readonly drawingEffectEdits?: readonly DrawingEffectEdit[];
}

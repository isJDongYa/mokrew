import type { OfficeWordInfrastructureElement, OoxmlXmlElement, Relationship } from '@mokrew/document/opc/ooxml/index';
import type { parseWordThemePalette } from './wordTheme.js';
import type { parseNumberingLevel } from './word.part01.js';
import type { parseTableSurface, parseTableRowSurface, parseTableCellSurface } from './word.part02.js';
import type { parseParagraphProperties } from './word.part03.js';
import type { parseRunProperties, parseThemeFonts } from './word.part04.js';

export type WordTheme = ReturnType<typeof parseThemeFonts> & ReturnType<typeof parseWordThemePalette>;
export type WordRelationships = ReadonlyMap<string, Relationship>;
export type AddResource = (partPath: string) => string;
export type SourceNodes = WeakMap<OoxmlXmlElement, { source: OoxmlXmlElement; span?: { start: number; end: number }; index?: number }>;
export type WordDiagnostic = { code: string; part?: string; role?: string; sectionId?: string; variant?: string;
    [field: string]: string | number | boolean | readonly string[] | undefined };
export type RunProperties = Partial<ReturnType<typeof parseRunProperties>>;
export type ParagraphProperties = Partial<ReturnType<typeof parseParagraphProperties>>;
export type TableProperties = Partial<ReturnType<typeof parseTableSurface>>;
export type RowProperties = Partial<ReturnType<typeof parseTableRowSurface>>;
export type CellProperties = Partial<ReturnType<typeof parseTableCellSurface>>;
export type TableLook = NonNullable<TableProperties['look']>;
export type TableStyle = {
    table: TableProperties;
    row: RowProperties;
    cell?: CellProperties;
    paragraph?: ParagraphProperties;
    run?: RunProperties;
    conditions: Map<string, TableStyle>;
};
export type StyleProperties = Partial<Record<'paragraph' | 'run' | 'table' | 'row' | 'cell', OfficeWordInfrastructureElement>> & {
    conditions?: { type: string; direct: StyleProperties; computed: StyleProperties }[];
};
export type WordStyle = {
    summary: {
        id: string; type: 'paragraph' | 'character' | 'table' | 'numbering'; name: string;
        basedOn?: string; next?: string; link?: string; outlineLevel?: number; default?: boolean;
        customStyle?: boolean; priority?: number; quickFormat?: boolean; inheritanceCycle?: boolean;
        duplicateId?: boolean; missingParent?: string; invalidParentType?: string; invalidNext?: string; invalidLink?: string;
    };
    paragraph: ParagraphProperties;
    run: RunProperties;
    table?: TableStyle;
    defaultSize?: boolean;
    defaultJustification?: boolean;
    directProperties: StyleProperties;
    computedProperties: StyleProperties;
};
export type ListPicture = { id: string; kind: 'picture'; resourceId: string; width?: number; height?: number };
export type ListLevel = ReturnType<typeof parseNumberingLevel>;
export type ListAbstract = {
    id: string; levels: Map<number,ListLevel>; restartNumberingAfterBreak?: boolean; name?: string;
    multiLevelType?: string; styleLink?: string; numberingStyleLink?: string;
};
export type ListInstance = {
    id: string; abstractId: string; linkedNumberingId?: string; levels: ListLevel[];
    overrides: { index:number; level?: ListLevel; startOverride?:number }[];
    durableId?: string; durableIdValue?: number; durableIdEncoding?: 'decimal' | 'hex' | 'ambiguous'; durableIdHexCandidate?: number;
};
export type ListContext = {
    numbering: Map<string,Map<number,ListLevel> | null>;
    restartAfterSection?: Set<string>;
    listCounters: Map<string,(number | undefined)[]>;
};

import type { OfficePackage, OfficeWordChartContent, OfficeWordDiagramContent } from '@mokrew/document/opc/ooxml/index';
import type { DocxXmlPart } from '../ast/xmlPart.js';
import type { Bookmark } from '../ast/bookmarkRange.js';
import type { WordCustomXmlStore } from '../wordTypes.js';
import type { PermissionRange } from './wordPermissionRanges.js';
import type { scanWordParagraphFields } from '../wordFieldNodes.js';
import type { readWordInteractiveField } from '../wordInteractiveFields.js';
import type { readWordLinkedField } from '../wordLinkedFields.js';
import type { wordMergeField } from '../wordMailMergeRules.js';
import type { readWordFieldDirective } from '../wordFieldDirectives.js';
import type { readFieldStamp } from '../fieldCache.js';
import type { readWordReferenceEntry } from '@mokrew/docx-shared/reference-entries';
import type { parseAltChunk, wordRevisionMarkers } from './word.part01.js';
import type { parseOfficeMathElement, parseWordPositionalTab, parseWordRuby } from './word.part02.js';
import type { readContentControl, parseLegacyFieldForm } from './word.part03.js';
import type { nextListMarker } from './word.part04.js';

export type WordPackage = OfficePackage<DocxXmlPart> &
  Required<Pick<OfficePackage<DocxXmlPart>, 'readXmlPart' | 'partTypes' | 'relationshipsBySource'>> & {
    restorableBodyOutlines?: Set<string>;
    pictureBytes?: (path: string) => Uint8Array | undefined;
};
export type SourceSpan = {start:number; end:number};
export type Revision = {
    id: string; type: string; author?: string; date?: string; dateUtc?: string; paragraphId?: string; text?: string;
    previousProperties?: OfficeWordInfrastructureElement; moveName?:string; pairedRevisionId?:string;
    moveMembers?: {id:string; author?:string; paragraphId?:string}[];
};
export type LegacyRevision = Partial<Revision> & {kind: 'paragraph' | 'field'; original?: string};
export type Mark = {type:string; id?:string; author?:string; date?:string};
type Hyperlink = {href?:string;linkHistory?:boolean;linkTip?:string};
export type FieldScan = ReturnType<typeof scanWordParagraphFields>;
export type ScannedField = FieldScan['fields'][number];
type FieldBoundary = {kind?:string;ordinal:number;sourceSpan?:SourceSpan;paragraphId?:string};
export type WordField = Hyperlink & {
    id: string; representation:'simple'|'complex'; type:string; instruction:string; result:string; paragraphId:string;
    ordinal:number; sourcePartPath:string; sourceOrder?:number; sourceStartOrder?:number; endParagraphId?:string;
    preserveReason?:string; rawInstruction?:string; code?:string; locked?:boolean; dirty?:boolean;
    legacyData?:{boundary?:string;value:string;ast:OfficeWordInfrastructureElement}[];
    legacyForm?: ReturnType<typeof parseLegacyFieldForm>;
    bibliographyTags?:string[]; referenceEntry?:ReturnType<typeof readWordReferenceEntry>;
    directive?: ReturnType<typeof readWordFieldDirective>;
    interactive?:ReturnType<typeof readWordInteractiveField> & {options?:{id:string;name:string;category?:string}[]};
    mergeField?: ReturnType<typeof wordMergeField> & {sourceColumn?:string;unmatched?:boolean};
    linked?:ReturnType<typeof readWordLinkedField>; cache?:ReturnType<typeof readFieldStamp>;
    boundaries?:FieldBoundary[]; indexRows?:string[][]; hiddenByParent?:boolean;
    instructionSegments?:(string|{fieldId:string})[]; nestedFieldIds?:string[];
    intrinsic?:{text:string}; documentProperty?:{source:string;name:string;available:boolean};
};
export type WordControl = ReturnType<typeof readContentControl> & {memberIds?:string[]};
type Point = {paragraphId:string;offset:number};
type CommentRange = {start?:Point;end?:Point;reference?:Point;endBeforeStart?:boolean};
export type StoryPart = {part:string; items:OoxmlXmlElement[]; links: WordRelationships};
export type PageStory = {
    type:string; partPath:string; blocks:WordBlock[]; inherited?:boolean;
    watermarks?:ReturnType<typeof import('../wordWatermarks.js').readWordWatermarks>;
    textParagraphs:string[][];editableText?:string;pageNumber?:string;
};
export type StoryReference = PageStory | {type:string;invalid:true};
export type ParseLocation = {
    tableId?:string; rowId?:string; cellId?:string; paragraphId?:string; parentContentControlId?:string;
    repeatingSectionParentId?:string; repeatingSectionItemIndex?:number; mathRoots?:Map<OoxmlXmlElement,number>;
};
export type InlineContext = {
    styles:Map<string,WordStyle>; themeFonts:WordTheme; documentPart:string;
    hiddenFieldText:WeakSet<OoxmlXmlElement>;
    fieldResultNodes:WeakMap<OoxmlXmlElement,{field:WordField;continuation:boolean}>;
    emptyFieldBoundaries:WeakMap<OoxmlXmlElement,WordField>;
    simpleFieldNodes:WeakMap<OoxmlXmlElement,WordField>;
    openTypeEnabled?:boolean;
};
export type ParseContext = InlineContext & ListContext & {
    pkg:WordPackage; storyOwner?:string; addResource:AddResource; defaultDpi?:number;
    tableStyleOverride:boolean; multirowHeaderStyle:boolean; sourceNodes:SourceNodes;
    altChunkId(element:OoxmlXmlElement):string|undefined;
    nativeParagraphIds:WeakMap<OoxmlXmlElement,string>;
    paragraphBookmarks?:WeakMap<OoxmlXmlElement,Map<OoxmlXmlElement,number>>;
    paragraphIndex:number; tableIndex:number;rowIndex:number;cellIndex:number;fieldIndex:number;mathIndex:number;drawingIndex:number;
    fieldScans: WeakMap<OoxmlXmlElement,FieldScan>;fieldSourceIds:WeakMap<ScannedField,string>;
    fieldSpans:{field:WordField;start:OoxmlXmlElement;end:OoxmlXmlElement;paragraphs:OoxmlXmlElement[]}[];
    fieldDiagnostics: (FieldScan['issues'][number] & {sourcePartPath:string;paragraphId:string})[];
    defaultParagraphStyle?:WordStyle; defaultParagraph:ParagraphProperties; defaultRun:RunProperties;
    contentControlIds:Map<string,number>; contentControls:WordControl[];
    customXmlStores:WordCustomXmlStore[];bindingPaths:WeakMap<object,string>;
    bookmarks:Bookmark[]; wordPermissions: Map<string,PermissionRange>; fields:WordField[];
    outline:{paragraphId:string;level:number;text:string}[]; partDiagnostics:WordDiagnostic[];
    commentRanges:Map<string,CommentRange>; noteReferences:Map<string,string>;schemaFamilies:Record<string,number>;
};
export type InlineState = Hyperlink & {
    paragraphRun: RunProperties; relationships: WordRelationships; hardBreaks?:Map<OoxmlXmlElement,number>; revision?: Mark;
};
export type ParagraphInput = Pick<InlineContext,'styles'|'themeFonts'|'documentPart'> & InlineState & {
    id:string; defaultRun:RunProperties; tableRun?:RunProperties; styleRun?:RunProperties; formatSources:(ParagraphProperties|undefined)[];
};
export type InlineLiteral = {
    path:readonly number[]; previous:Pick<WordParagraph,'text'|'runs'>; runIndex:number;offset:number;limit:number;
};
export type WordRun = RunProperties & Hyperlink & {
    text:string; styleId?:string; revision?:Mark; reviewContainers?:Mark[]; directFormat?:RunProperties;
    reviewMarkers?: ReturnType<typeof wordRevisionMarkers>; openTypeEnabled?:boolean;
    contentControl?:{id:string;type?:string;title?:string}; image?: WordDrawing;
    math?:{id:string;display:string;ordinal?:number;linear?:string;text:string;ast:ReturnType<typeof parseOfficeMathElement>};
    field?:string; fieldId?:string;fieldLocked?:boolean;fieldCode?:string;fieldContinuation?:boolean;
    fieldDirective?:WordField['directive'];fieldTip?:string;
    positionalTab?:ReturnType<typeof parseWordPositionalTab>;
    break?:{kind:string;source:string;clear?:string};hardBreakOrdinal?:number;lastRenderedPageBreak?:boolean;
    dynamicBlock?:{kind?:string}; hyphen?:{kind:string};
    symbol?:{codePoint?:number;character:string;fontFamily?:string};
    noteReference?:{noteType:'footnote'|'endnote';noteId:string;customMark?:string;brackets?:boolean};
    storyReferenceMark?:{kind:string;brackets?:boolean};noteSeparatorMark?:{kind:string};
    ruby?:ReturnType<typeof parseWordRuby>;
};
export type WordDrawing = {
    type:'image'|'drawing'; id?:string;
    model3d?:NonNullable<ReturnType<typeof import('../wordModel3d.js').readModel>>['info'];
    group?: ReturnType<typeof import('./wordGroupDrawing.js').readWordDrawingGroup>;
    anchor?:ReturnType<typeof import('../wordAnchor.js').readWordDrawingAnchor>;
    wrap?: string; horizontalOffset?:number;verticalOffset?:number; compatibilityMode?:string;
    attachmentName?:string;programId?:string;linkTarget?:string;relationshipId?:string;previewResourceId?:string;
    objectResourceId?:string;objectType?:string;drawAspect?:string;objectId?:string;classId?:string;drawingId?:string;anchorParagraphId?:string;partPath?:string;resourceId?:string;
    name?:string;alt?:string;text?:string;drawingKind?:string;inParagraph?:boolean;placement?:string;baseline?:number;
    width?:number;height?:number;chart?:OfficeWordChartContent;diagram?:OfficeWordDiagramContent;
    sourceSpan?:SourceSpan; reviewContainers?:Mark[];
};
export type InlineResult = {runs:WordRun[]; images:WordDrawing[]};
type BlockBase = {
    id:string; sourceSpan?:SourceSpan; parentContentControlId?:string;
    reviewContainers?:Mark[];reviewMarkers?:ReturnType<typeof wordRevisionMarkers>;
};
export type WordParagraph = BlockBase & {
    type:'paragraph'; text:string; runs:WordRun[]; styleId?:string; paraId?:string; textId?:string;
    paragraphFormat:ParagraphProperties; directParagraphFormat:ParagraphProperties;
    numberingId?:string; numberingLevel?:number; numberingDefinition?:ListLevel; listType?:string;
    listMarker?:ReturnType<typeof nextListMarker>; outlineLevel?:number;
};
export type WordCell = BlockBase & CellProperties & {
    gridColumnIndex:number; colSpan?:number; verticalMerge?:string; blocks:WordBlock[];
    directCellProperties:CellProperties; inheritedCellProperties?:CellProperties;
    styleTrace:{regions:string[];lookSource:string;shadingSource:string};
};
export type WordRow = BlockBase & RowProperties & {
    cells:WordCell[]; gridBefore?:number;gridAfter?:number;paraId?:string;textId?:string;
    directRowProperties:RowProperties; inheritedRowProperties:RowProperties; rowExceptionProperties?:TableProperties;
};
export type WordTable = BlockBase & TableProperties & {
    type:'table';rows:WordRow[];columnWidths:number[];styleId?:string;caption?:string;description?:string;
    directTableProperties:TableProperties; inheritedTableProperties:TableProperties;lookSource:string;
};
export type WordChunk = NonNullable<ReturnType<typeof parseAltChunk>> & {reviewContainers?:Mark[];sourceSpan?:SourceSpan};
export type WordBlock = WordParagraph | WordTable | WordDrawing | WordChunk;

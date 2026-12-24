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
import type { OfficePackage, OoxmlXmlElement, Relationship } from '@mokrew/document/opc/ooxml/index';
import type { parseWordThemePalette } from './wordTheme.js';
import type { parseThemeFonts } from './word.part04.js';
import type { DocxXmlPart } from '../ast/xmlPart.js';
import type { Bookmark } from '../ast/bookmarkRange.js';
import type { WordCustomXmlStore } from '../wordTypes.js';
import type { PermissionRange } from './wordPermissionRanges.js';
import type { scanWordParagraphFields } from '../wordFieldNodes.js';
import type { RunProperties, ParagraphProperties, TableProperties, RowProperties, CellProperties } from '../ast/wordFormatting.js';
export type { RunProperties, ParagraphProperties, TableProperties, RowProperties, CellProperties } from '../ast/wordFormatting.js';
import type { StyleProperties, ListLevel, WordDiagnostic, WordField, WordControl, PageStory, Mark, WordDrawing, WordRun, WordParagraph } from '../ast/wordModel.js';
export type { WordDiagnostic, StyleProperties, ListPicture, ListLevel, ListInstance, SourceSpan, Revision, LegacyRevision, Mark, WordField, WordControl, PageStory, WordRun, WordDrawing, WordParagraph, WordCell, WordRow, WordTable, WordChunk, WordBlock } from '../ast/wordModel.js';
export type WordTheme = ReturnType<typeof parseThemeFonts> & ReturnType<typeof parseWordThemePalette>;
export type WordRelationships = ReadonlyMap<string, Relationship>;
export type AddResource = (partPath: string) => string;
export type SourceLocation = { source: OoxmlXmlElement; span?: { start: number; end: number }; index?: number };
export type SourceNodes = WeakMap<OoxmlXmlElement, SourceLocation>;
export type TableLook = NonNullable<TableProperties['look']>;
export type TableStyle = {
    table: TableProperties;
    row: RowProperties;
    cell?: CellProperties;
    paragraph?: ParagraphProperties;
    run?: RunProperties;
    conditions: Map<string, TableStyle>;
};
export type WordStyle = {
    summary: {
        id: string; type: 'paragraph' | 'character' | 'table' | 'numbering'; name: string;
        basedOn?: string; next?: string; link?: string; outlineLevel?: number; default?: boolean;
        customStyle?: boolean; priority?: number; quickFormat?: boolean; locked?:boolean; inheritanceCycle?: boolean;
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
export type ListAbstract = {
    id: string; levels: Map<number,ListLevel>; restartNumberingAfterBreak?: boolean; name?: string;
    multiLevelType?: string; styleLink?: string; numberingStyleLink?: string;
};
export type ListContext = {
    numbering: Map<string,Map<number,ListLevel> | null>;
    restartAfterSection?: Set<string>;
    listCounters: Map<string,(number | undefined)[]>;
};

export type WordPackage = OfficePackage<DocxXmlPart> &
  Required<Pick<OfficePackage<DocxXmlPart>, 'readXmlPart' | 'partTypes' | 'relationshipsBySource'>> & {
    restorableBodyOutlines?: Set<string>;
    pictureBytes?: (path: string) => Uint8Array | undefined;
};
type Hyperlink = {href?:string;linkHistory?:boolean;linkTip?:string};
export type FieldScan = ReturnType<typeof scanWordParagraphFields>;
export type ScannedField = FieldScan['fields'][number];
type Point = {paragraphId:string;offset:number};
export type CommentRange = {start?:Point;end?:Point;reference?:Point;endBeforeStart?:boolean};
export type StoryPart = {part:string; items:OoxmlXmlElement[]; links: WordRelationships};
export type StoryReference = PageStory | {type?:string;invalid:true};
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
export type InlineResult = {runs:WordRun[]; images:WordDrawing[]};

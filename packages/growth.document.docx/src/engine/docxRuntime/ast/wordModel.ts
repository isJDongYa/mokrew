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
import type { OfficeWordInfrastructureElement, OfficeWordChartContent, OfficeWordDiagramContent, OfficeWordExtension,
  OfficeWordDocumentSettings, OfficeWordFontDefinition, OfficeWordWebSettings, OfficeAltChunkSourceElement
} from '@mokrew/document/opc/ooxml/index';
import type { WordAltChunkMaterializedRun, WordAltChunkSourceKind, WordCustomXmlStoreSummary } from '../wordTypes.js';
import type { Bookmark } from './bookmarkRange.js';
import type { WordBibliography } from '../wordBibliography.js';
import type { WordMailMergeSource } from './mailMerge.js';
import type { readWordInteractiveField } from '../wordInteractiveFields.js';
import type { readWordLinkedField } from '../wordLinkedFields.js';
import type { wordMergeField } from '../wordMailMergeRules.js';
import type { readWordFieldDirective } from '../wordFieldDirectives.js';
import type { readFieldStamp } from '../fieldCache.js';
import type { readWordReferenceEntry } from '@mokrew/docx-shared/reference-entries';
import type { parseOfficeMathElement } from '@mokrew/document/opc/ooxml/office-math';
import type { DrawingOption } from '../wordDrawingOptions.js';
import type { RunProperties, ParagraphProperties, TableProperties, RowProperties, CellProperties, WordPageLayout } from './wordFormatting.js';

export type WordDiagnostic = { code: string; part?: string; role?: string; sectionId?: string; variant?: string;
    [field: string]: string | number | boolean | readonly string[] | undefined };
export type StyleProperties = Partial<Record<'paragraph' | 'run' | 'table' | 'row' | 'cell', OfficeWordInfrastructureElement>> & {
    conditions?: { type: string; direct: StyleProperties; computed: StyleProperties }[];
};
export type ListPicture = { id: string; kind: 'picture'; resourceId: string; width?: number; height?: number };
export type ListLevel = {
  textStyle?: RunProperties; picture?: ListPicture; paragraphFormat: ParagraphProperties; legal?: boolean;
  paragraphStyleId?: string; alignment?: string; suffix: string; restartAfterLevel?: number | null;
  levelText: string; start: number; legacy?: {
    indentPoints?: number; indent?: string; spacePoints?: number; space?: string; enabled?: boolean;
  }; customFormat?: string; index: number; format: string;
};
export type ListInstance = {
    id: string; abstractId: string; linkedNumberingId?: string; levels: ListLevel[];
    overrides: { index:number; level?: ListLevel; startOverride?:number }[];
    durableId?: string; durableIdValue?: number; durableIdEncoding?: 'decimal' | 'hex' | 'ambiguous'; durableIdHexCandidate?: number;
};
export type ListMarker = {
  repetitions: number; id: string; kind: 'picture'; resourceId: string; width?: number; height?: number;
} | {
  textStyle?: RunProperties; customNumberFormat?: string; numberFormat: string; fieldCounters: (number | undefined)[];
  referenceNumbers?: string[]; kind: 'text'; text: string;
};
export type LegacyForm = {
  defaultValue?: string; format?: string; maxLength?: number; inputType?: string; exitMacro?: string;
  entryMacro?: string; calcOnExit?: boolean; enabled?: boolean; name?: string; type: 'text';
} | {
  checked?: boolean; defaultValue?: boolean; exitMacro?: string; entryMacro?: string; calcOnExit?: boolean;
  enabled?: boolean; name?: string; type: 'checkbox';
} | {
  options: (string | undefined)[]; selectedIndex?: number; defaultIndex?: number; exitMacro?: string;
  entryMacro?: string; calcOnExit?: boolean; enabled?: boolean; name?: string; type: 'dropdown';
};
export type AlternateContentBlock = {
  text: string; sourceAst: OfficeAltChunkSourceElement; blocks: ({
    type:'table'; rows: {
      cells: {
        blocks: {
          type:'paragraph'; text: string; runs: readonly WordAltChunkMaterializedRun[];
        }[];
      }[];
    }[];
  } | {
    listMarker?: {
      text: string;
    }; type:'paragraph'; text: string; runs: readonly WordAltChunkMaterializedRun[]; styleId?: string;
    listType?: 'bullet' | 'number';
  })[]; recovery?: {
    state: 'source-retained'; detail: string;
  }; type: 'alt-chunk'; id: string; relationshipId: string | undefined; partPath: string; sourceResourceId: string;
  contentType: string; sourceKind: WordAltChunkSourceKind; matchSource: boolean; materializable: boolean;
};
export type PositionalTab = { alignment: string; relativeTo: string; leader: string; };
export type Ruby = {
  annotationRuns: WordRun[]; baseRuns: WordRun[]; dirty?: boolean; alignment: string; fontSize: number;
  raise: number; baseFontSize: number; language: string;
};
export type DrawingAnchor = {
  polygon?: {
    points: {
      x: number; y: number;
    }[]; edited: boolean;
  }; effect?: {
    [k: string]: number;
  }; relativeHeight: number; behindText: boolean; locked: boolean; allowOverlap: boolean; layoutInCell: boolean;
  wrap: string | undefined; side: string; distances: {
    [k: string]: number;
  }; simple?: {
    x: number; y: number;
  }; horizontal?: {
    percent?: number; offset?: number; align?: string; relativeFrom: string;
  }; vertical?: {
    percent?: number; offset?: number; align?: string; relativeFrom: string;
  }; relativeHeightSize?: {
    relativeFrom: string; percent: number | undefined;
  }; relativeWidth?: {
    relativeFrom: string; percent: number | undefined;
  };
};
export type Model3d = {
  embeddedAnimation?: {
    properties: {
      name: string; length: string; offset: string; count: string | number; auto: boolean; extensions: number;
    }; status: string; clip?: {
      name?: string; channels: number;
    }; animId: number;
  }; posterFrame?: {
    frame: number; status: string; clip?: {
      name?: string; channels: number;
    }; animId: number;
  }; raster?: {
    renderer: string | undefined; version: string | undefined; relationshipId: string | undefined;
  }; source: {
    partPath?: string; mimeType?: string; linkedRelationshipId?: string; relationshipId?: string;
    status: string; animationCount: number | undefined;
  }; camera: {
    projection: string; from: number[]; up: number[]; lookAt: number[];
  } | {
    projection: string; fieldOfView: number | undefined; from: number[]; up: number[]; lookAt: number[];
  }; viewport: {
    mode: string; size: string | undefined;
  } | {
    mode: string;
  }; lights: {
    angularRadius?: string; target?: number[]; position?: number[]; amount?: (string | undefined)[];
    rgb?: string; kind: string; enabled: boolean | undefined;
  }[];
};

type Rect = {x:number;y:number;width:number;height:number};
type DrawingMember = Rect & {
    kind:'group'|'picture'|'shape'|'chart'|'ink'; modelId?:string; name?:string;
    rotation:number;flipH:boolean;flipV:boolean;items?:DrawingMember[];padding?:Rect;
    geometry?:string;fill?:string;stroke?:string;strokeWidth?:number;partPath?:string;
    resourceId?:string;relationshipId?:string;
};
type DrawingGroup = {kind:'locked-canvas'|'word-canvas'|'shape-group';fill?:string;
    viewport:Rect;items:DrawingMember[];unsupported:string[];gvml?:boolean;drawingOptions?:DrawingOption[]};
type WebExtension = {created?:boolean;linked?:boolean;state:string;bindings?:{partPath:string;id:string;type:string}[]};
export type ControlProperties = {
  repeatingSection?: {
    itemCount: number; allowInsertDelete: boolean; title?: string;
  }; checked?: boolean; appearance?: string; controlColor?: string; checkedState?: Partial<{
    code: string | undefined; font: string | undefined;
  }> | undefined; uncheckedState?: Partial<{
    code: string | undefined; font: string | undefined;
  }> | undefined; webExtension?: WebExtension; formattingAllowed?: boolean; entityPicker?: boolean;
  selectedValue?: string; listItems?: {
    value?: string; displayText?: string;
  }[] | undefined; dataBinding?: {
    value?: string; matchedNodeCount: number; targetPath?: string; customXmlPartPath?: string;
    diagnostic?: string; connected: boolean; prefixMappings?: string; xpath?: string; storeItemChecksum?: string;
    storeItemId?: string;
  }; placeholderDocumentPart?: string; valueAst?: OfficeWordInfrastructureElement; buildingBlock?: {
    unique: boolean; category?: string; gallery?: string;
  }; date?: {
    calendar?: string; mappingType?: string; language?: string; format?: string; fullDate?: string;
  }; showingPlaceholder?: boolean; multiline?: boolean; lock?: string; level: string; tableId?: string;
  rowId?: string; cellId?: string; paragraphId?: string; parentContentControlId?: string; repeatingSectionParentId?: string;
  repeatingSectionItemIndex?: number; type: string | undefined; text: string; tag?: string; title?: string;
  id?: string; contentControlId: string; sourcePartPath: string;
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
type FieldBoundary = {kind?:string;ordinal:number;sourceSpan?:SourceSpan;paragraphId?:string};
export type WordField = Hyperlink & {
    id: string; representation:'simple'|'complex'; type:string; instruction:string; result:string; paragraphId:string;
    ordinal:number; sourcePartPath:string; sourceOrder?:number; sourceStartOrder?:number; endParagraphId?:string;
    preserveReason?:string; rawInstruction?:string; code?:string; locked?:boolean; dirty?:boolean;
    legacyData?:{boundary?:string;value:string;ast:OfficeWordInfrastructureElement}[];
    legacyForm?: LegacyForm;
    bibliographyTags?:string[]; referenceEntry?:ReturnType<typeof readWordReferenceEntry>;
    directive?: ReturnType<typeof readWordFieldDirective>;
    interactive?:ReturnType<typeof readWordInteractiveField> & {options?:{id:string;name:string;category?:string}[]};
    mergeField?: ReturnType<typeof wordMergeField> & {sourceColumn?:string;unmatched?:boolean};
    linked?:ReturnType<typeof readWordLinkedField>; cache?:ReturnType<typeof readFieldStamp>;
    boundaries?:FieldBoundary[]; indexRows?:string[][]; hiddenByParent?:boolean;
    instructionSegments?:(string|{fieldId:string})[]; nestedFieldIds?:string[];
    intrinsic?:{text:string}; documentProperty?:{source:string;name:string;available:boolean};
};
export type WordControl = ControlProperties & {memberIds?:string[]};
export type PageStory = {
    type:string; partPath:string; blocks:WordBlock[]; inherited?:boolean;
    watermarks?:ReturnType<typeof import('../wordWatermarks.js').readWordWatermarks>;
    textParagraphs:string[][];editableText?:string;pageNumber?:string;
};
export type WordRun = RunProperties & Hyperlink & {
    equation?:boolean; text:string; styleId?:string; drawing?:WordDrawing; resourceId?:string; revision?:Mark; reviewContainers?:Mark[];
    directFormat?:RunProperties;
    reviewMarkers?: Revision[]; openTypeEnabled?:boolean;
    contentControl?:{id:string;type?:string;title?:string}; image?: WordDrawing;
    math?:{id:string;display:string;ordinal?:number;linear?:string;text:string;ast:ReturnType<typeof parseOfficeMathElement>};
    field?:string; fieldId?:string;fieldLocked?:boolean;fieldCode?:string;fieldContinuation?:boolean;
    fieldDirective?:WordField['directive'];fieldTip?:string;
    positionalTab?:PositionalTab;
    break?:{kind:string;source:string;clear?:string};hardBreakOrdinal?:number;lastRenderedPageBreak?:boolean;
    dynamicBlock?:{kind?:string}; hyphen?:{kind:string};
    symbol?:{extended?:boolean; codePoint?:number;character:string;fontFamily?:string};
    noteReference?:{noteType:'footnote'|'endnote';noteId:string;customMark?:string;brackets?:boolean};
    storyReferenceMark?:{kind:string;brackets?:boolean};noteSeparatorMark?:{kind:string};
    ruby?:Ruby;
};
type ChartDrawingMember = NonNullable<NonNullable<OfficeWordChartContent['userShapes']>['members']>[number];
type ChartContent = Omit<OfficeWordChartContent,'userShapes'> & {
    userShapes?:Omit<NonNullable<OfficeWordChartContent['userShapes']>,'members'> & {
      members?:(ChartDrawingMember & {
        contentParts?:{id:string;locked:boolean;ink?:ReturnType<typeof import('@mokrew/document/opc/ooxml/ink-ml').parseInkMl>}[];
      })[];
    };
};
export type WordDrawing = {
    type:'image'|'drawing'; id?:string;
    model3d?:Model3d;
    group?: DrawingGroup;
    anchor?:DrawingAnchor;
    wrap?: string; horizontalOffset?:number;verticalOffset?:number; compatibilityMode?:string;
    attachmentName?:string;programId?:string;linkTarget?:string;relationshipId?:string;previewResourceId?:string;
    objectResourceId?:string;objectType?:string;drawAspect?:string;objectId?:string;classId?:string;
    drawingId?:string;anchorParagraphId?:string;partPath?:string;resourceId?:string;
    name?:string;alt?:string;text?:string;drawingKind?:string;inParagraph?:boolean;placement?:string;baseline?:number;
    width?:number;height?:number;chart?:ChartContent;diagram?:OfficeWordDiagramContent;
    sourceSpan?:SourceSpan; reviewContainers?:Mark[];
};
export type InlineResult = {runs:WordRun[]; images:WordDrawing[]};
type BlockBase = {
    id:string; sourceSpan?:SourceSpan; parentContentControlId?:string;
    reviewContainers?:Mark[];reviewMarkers?:Revision[];
};
export type WordParagraph = BlockBase & {
    type:'paragraph'; images?:WordDrawing[]; revision?:Mark; contentControl?:WordRun['contentControl']; text:string; runs:WordRun[];
    styleId?:string; paraId?:string; textId?:string;
    paragraphFormat:ParagraphProperties; directParagraphFormat:ParagraphProperties;
    numberingId?:string; numberingLevel?:number; numberingDefinition?:ListLevel; listType?:string;
    listMarker?:ListMarker; outlineLevel?:number;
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
export type WordChunk = AlternateContentBlock & {reviewContainers?:Mark[];sourceSpan?:SourceSpan};
export type WordBlock = WordParagraph | WordTable | WordDrawing | WordChunk;

type Person = { author: string; presence?: { providerId: string; userId: string } };
type Issue = { reason:string; ordinal?:number; command?:'INDEX' };
type Format = {restart?:string; start?:number; format?:string; customFormat?:string; position?:string};
type ChoiceRequirement = { prefix: string; namespace: string | undefined };
type Boundary = {paragraphId:string;offset:number};
type PermissionRange = {id:string;group?:string;editor?:string;colFirst?:number;colLast?:number;start:Boundary;end:Boundary};
type Shadow = {blur:number;distance:number;direction:number;color:string};
type ThemeFormats = {
  name: string | undefined; lines: {
    width: number | undefined; color: string | undefined;
  }[]; shadows: (Shadow | undefined)[];
};
type WordThemePalette = {
    palette:Record<string,string>;authored:boolean;family?:{name:string;id:string;variantId:string};
    obsoleteId?:string;colorName?:string;fontName?:string;formats?:ThemeFormats;
    mappings:Record<string,string>;drawingOptions?:DrawingOption[];
};
type Conflict = {
    kind: 'customXml' | 'property' | 'inline'; action: 'insert' | 'delete'; id?: string;
    author?: string; parent?: string; boundary?: 'start' | 'end'; problem?: string; pair?: string;
};
type Extension = OfficeWordExtension & { conflict?: Conflict };
export type WordStyleSheet = {
  styles: {
    direct: StyleProperties; computed: StyleProperties; paragraphFormat: ParagraphProperties;
    runFormat: RunProperties; nextStyle?: string; linkedStyle?: {
      id: string; type: 'paragraph' | 'character'; name: string;
    }; id: string; type: 'paragraph' | 'character' | 'table' | 'numbering'; name: string; basedOn?: string;
    next?: string; link?: string; outlineLevel?: number; default?: boolean; customStyle?: boolean;
    priority?: number; quickFormat?: boolean; locked?: boolean; inheritanceCycle?: boolean; duplicateId?: boolean;
    missingParent?: string; invalidParentType?: string; invalidNext?: string; invalidLink?: string;
  }[]; inheritanceCycles?: string[][]; partPath: string; ast: OfficeWordInfrastructureElement;
  documentDefaults: StyleProperties;
};
export type Numbering = {
  partPath: string | undefined; pictures: ListPicture[]; instances: ListInstance[]; abstracts: {
    levels: ListLevel[]; id: string; restartNumberingAfterBreak?: boolean; name?: string; multiLevelType?: string;
    styleLink?: string; numberingStyleLink?: string;
  }[];
};
export type StyleCompanion = {
  id: string; type: string; owner: string; partPath: string | undefined; contentType: string | undefined;
  external: boolean;
};
export type GlossaryDefinitions = {
  styleCompanions?: StyleCompanion[]; numbering?: Numbering; styleSheet?: WordStyleSheet; webSettings?: OfficeWordWebSettings;
  settings?: (OfficeWordDocumentSettings & {
    compatibilityMode?: string;
  }) | undefined; fontTable?: {
    owner: string; partPath: string; relationshipId: string; relationshipType: string;
  }; fontTableAst?: OfficeWordInfrastructureElement; fonts?: OfficeWordFontDefinition[]; partPath: string;
};
export type CommentTask = {
  history: ({
    targetEventId?: string; priority?: number; percentComplete?: number; dueDate?: string; startDate?: string;
    title?: string; user?: {
      userId: string; userName: string; userProvider: string;
    }; commentDurableId?: string; id: string; time: string; actor: {
      userId: string; userName: string; userProvider: string;
    }; type: string;
  } | {
    undone: boolean; targetEventId?: string; priority?: number; percentComplete?: number; dueDate?: string;
    startDate?: string; title?: string; user?: {
      userId: string; userName: string; userProvider: string;
    }; commentDurableId?: string; id: string; time: string; actor: {
      userId: string; userName: string; userProvider: string;
    }; type: string;
  })[]; lastChangedAt?: string; lastChangedBy?: {
    userId: string; userName: string; userProvider: string;
  }; createdBy?: {
    userId: string; userName: string; userProvider: string;
  }; percentComplete: number; priority: number; deleted: boolean; dueDate?: string; startDate?: string;
  assignees: {
    userId: string; userName: string; userProvider: string;
  }[]; title?: string; commentDurableId?: string; commentId?: string; id: string;
};
export type WordSection = {
  blocks?:WordBlock[];
  noteNumbering?: Partial<Record<'footnote' | 'endnote', Format>>; id: string; startBlockIndex: number;
  endBlockIndex: number; pageLayout: WordPageLayout; differentFirstPage: boolean; headers: PageStory[];
  footers: PageStory[];
};
export type WordComment = {
  entities?: {
    entityType: number;
  }[] | undefined; extensiblePartPath?: string; dateUtc?: string; durableId?: string; resolved?: boolean;
  replyToCommentId?: string; commentParagraphId?: string; referenceOffset?: number; referenceParagraphId?: string;
  endOffset?: number; endParagraphId?: string; startOffset?: number; startParagraphId?: string;
  text: string; blocks: WordBlock[]; anchorKind: string; date?: string; initials?: string; id: string;
  partPath: string; author: string;
};
export type WordNote = { paragraphId?: string; id: string; text: string; blocks: WordBlock[]; };
export type WordCompatibility = {
  alternateContent: {
    choices: {
      requires: ChoiceRequirement[]; supported: boolean;
    }[]; selected: number | 'fallback' | null;
  }[]; unrecognizedMarkup: {
    kind: string; namespace: string; localName: string;
  }[]; prefixAliases: {
    part: string; namespace: string; prefix: string;
  }[];
} | {
  alternateContent: {
    choices: {
      requires: ChoiceRequirement[]; supported: boolean;
    }[]; selected: number | 'fallback' | null;
  }[]; unrecognizedMarkup: {
    kind: string; namespace: string; localName: string;
  }[];
} | {
  alternateContent: {
    choices: {
      requires: ChoiceRequirement[]; supported: boolean;
    }[]; selected: number | 'fallback' | null;
  }[]; unrecognizedMarkup: {
    kind: string; namespace: string; localName: string;
  }[]; prefixAliases: {
    part: string; namespace: string; prefix: string;
  }[];
} | {
  alternateContent: {
    choices: {
      requires: ChoiceRequirement[]; supported: boolean;
    }[]; selected: number | 'fallback' | null;
  }[]; unrecognizedMarkup: {
    kind: string; namespace: string; localName: string;
  }[];
};
export type WordDocument = {
  fontTable?: { owner:string; partPath:string; relationshipId:string; relationshipType:string };
  fontTableAst?: OfficeWordInfrastructureElement;
  compatibility: WordCompatibility;
  schemaFamilies: Record<string,number>;
  partDiagnostics?: WordDiagnostic[];
  extensions: Extension[];
  documentFamily: 'strict' | 'transitional';
  styleCompanions?: StyleCompanion[];
  glossaryDefinitions?: GlossaryDefinitions;
  glossary: {
    blocks: WordBlock[]; allTypes?: boolean; decorated?: boolean; guid?: string; description?: string;
    types: string[]; behaviors: string[]; category?: string; gallery?: string; styleId?: string;
    id: string; partPath: string; name: string;
  }[];
  fonts: OfficeWordFontDefinition[];
  webSettings?: OfficeWordWebSettings;
  mathSettings?: ReturnType<typeof parseOfficeMathElement>;
  mailMergeSource?: WordMailMergeSource;
  settings?: (OfficeWordDocumentSettings & { compatibilityMode?: string; }) | undefined;
  outline: { paragraphId: string; level: number; text: string; }[];
  bibliography?: WordBibliography;
  manualContents?: {
    manual: boolean; id: string; startParagraphId: string; paragraphIds: string[]; locked: boolean;
    page: boolean; ownerParagraphIds: string[];
  }[] | undefined;
  contentsTables?: {
    leader: string | undefined; alignRight: boolean; id: string; startParagraphId: string; paragraphIds: (string | undefined)[];
    instruction: string; locked: boolean; headingOptions?: {
      caption?: string; styles?: {
        name: string; level: number;
      }[] | undefined; hyperlinks: boolean; styleOnly?: boolean; entryId?: string; levels: [number, number];
      omit: [number, number] | undefined;
    }; page?: boolean; ownerParagraphIds?: string[];
  }[] | undefined;
  fieldDiagnostics?: (Issue & { sourcePartPath: string; paragraphId: string; })[] | undefined;
  contentControls: WordControl[];
  customXmlParts: WordCustomXmlStoreSummary[];
  bookmarks: Bookmark[];
  editableRanges: PermissionRange[];
  fields: WordField[];
  noteNumbering?: Partial<Record<'footnote' | 'endnote', Format>>;
  tasks: CommentTask[];
  footnotes: WordNote[];
  endnotes: WordNote[];
  noteSpecialStories: { noteType: 'footnote' | 'endnote'; kind: string; id: string; text: string; blocks: WordBlock[]; }[];
  people?: { partPath: string; records: Person[]; };
  sections: WordSection[];
  comments: WordComment[];
  numbering?: Numbering;
  latentStyles?: {
    defaults: {
      quickFormat?: boolean; unhideWhenUsed?: boolean; semiHidden?: boolean; locked?: boolean;
    }; exceptions: {
      quickFormat?: boolean; unhideWhenUsed?: boolean; semiHidden?: boolean; locked?: boolean;
      name: string;
    }[];
  };
  styleSheet?: WordStyleSheet;
  pageLayout: WordPageLayout;
  blocks: WordBlock[];
  styles: {
    id: string; type: 'paragraph' | 'character' | 'table' | 'numbering'; name: string; basedOn?: string;
    next?: string; link?: string; outlineLevel?: number; default?: boolean; customStyle?: boolean;
    priority?: number; quickFormat?: boolean; locked?: boolean; inheritanceCycle?: boolean; duplicateId?: boolean;
    missingParent?: string; invalidParentType?: string; invalidNext?: string; invalidLink?: string;
  }[];
  legacyNumberingRevisions?: LegacyRevision[];
  revisions: Revision[];
  characterSpacingControl?: string;
  evenAndOddHeaders: boolean;
  defaultTabStop: number;
  defaultLanguage: {
    language: string | undefined; eastAsia: string | undefined; bidi: string | undefined;
  } | {
    language: string | undefined; eastAsia: string | undefined; bidi: string | undefined;
  };
  themeFonts: {
    [k: string]: {
      readonly scripts: {
        [k: string]: string;
      }; readonly complexScript?: string; readonly eastAsia?: string; readonly latin?: string;
    };
  };
  themePalette: WordThemePalette;
  pageBackgroundImage?: { resourceId: string; tile: boolean; } | { resourceId: string; tile: boolean; };
  pageBackgroundGradient?: { endColor: string; angle: number; } | { endColor: string; angle: number; };
  pageBackground: string | undefined;
  pageBackgroundTheme: string | undefined;
  databaseFields?: {
    name?: string; source?: string; id: string; cache: {
      source: string; lastRefresh: string;
    } | {
      source: string; lastRefresh: string; sha256: string; encoding: string;
    }; ordinal: number; instruction: string; locked: boolean;
  }[] | undefined;
  trackChanges: boolean;
  documentPart: string;
};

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

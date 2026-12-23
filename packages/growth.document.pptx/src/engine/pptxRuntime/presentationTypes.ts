import type { DrawingParts, NativeDrawingProperties } from './presentation/drawingModel.js';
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
    effects?: unknown;
    effectDag?: boolean;
    scene3d?: boolean;
    shape3d?: boolean;
    appearance3d?: { scene?: unknown; format?: unknown };
  }[];
}

// Internal editing helpers also accept the payload after dispatch has consumed the command kind.
export interface PresentationEdit {
  readonly kind?: string;
  [field: string]: any;
}

// Shape trees are projected slide content. Identifiers stay stable across edits and groups.
type NativeCell = NonNullable<DrawingParts['rows']>[number]['cells'][number];
export type PresentationCell = Pick<NativeCell, 'id' | 'row' | 'column' | 'text' | 'rowSpan' | 'columnSpan'> &
  Partial<Omit<NativeCell, 'textBody'>> & { readonly textBody?: PresentationDrawing['textBody'] };
export type PresentationRow = Omit<NonNullable<DrawingParts['rows']>[number], 'cells'> & {
  readonly cells: readonly PresentationCell[];
};
type InsertedAttachment = ReturnType<typeof import('./ast/attachmentCreation.js').createPptxAttachmentShape>;
type DiagramProjection = NonNullable<DrawingParts['diagram']>;
type DiagramAppearance = Readonly<{
  layout?: string; palette?: string; reset?: boolean; direction?: string;
}>;
export type PresentationDrawing = DrawingTransform & NativeDrawingProperties & {
  readonly pictureSources?: Partial<NonNullable<DrawingParts['pictureSources']>>;
  readonly embeddedObject?: DrawingParts['embeddedObject'] | InsertedAttachment['embeddedObject'];
  readonly diagram?: Omit<DiagramProjection, 'appearance'> & { readOnlyReason?: string; appearance: DiagramAppearance };
  readonly diagramMarkup?: import('./presentation/diagramModel.js').DiagramMarkup;
  readonly drawingExtensionChanges?: readonly { summary: {kind: string; host: string}; operation: string }[];
  readonly rows?: readonly PresentationRow[];
  readonly effects?: readonly (NonNullable<DrawingParts['effects']>[number] |
    {type: 'softEdge'; radius: number})[];
  readonly id: string;
  readonly type: string;
  readonly resourceId?: string;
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
  readonly textBody?: { properties?: { anchor?: string; overflow?: string; fontScale?: number; lineSpaceReduction?: number }; text?: string; paragraphs?: readonly import("./presentation/drawingModel.js").PresentationParagraph[] };
  readonly meta?: PresentationSnapshot['meta'];

}

export type PresentationTable = PresentationDrawing & Required<Pick<PresentationDrawing, 'rows' | 'columns'>>;

export function isPresentationTable(drawing: PresentationDrawing): drawing is PresentationTable {
  return drawing.type === 'table' && !!drawing.rows && !!drawing.columns;
}

export interface PresentationSlide {
  readonly meta: PresentationSnapshot['meta'];
  readonly relationshipId?: string;
  readonly transition?: import('./ast/transitionMarkup.js').ProjectedTransition;
  readonly transitionFallback?: import('./ast/transitionMarkup.js').ProjectedTransition;
  readonly transitionMarkup?: import('./ast/transitionMarkup.js').TransitionMarkup;
  readonly elements: readonly PresentationDrawing[];
  readonly name?: string;
  readonly title?: string;
  id: string;
  partPath: string;
  [property: string]: any;
}

export type PresentationTextLink = {
  id: string; type: string; target: string; targetMode: 'Internal' | 'External';
  resolvedTarget?: string; targetSlideId?: string;
};

export interface PresentationSnapshot extends ResourceSnapshot {
  readonly kind: 'pptx.presentation-ast';
  readonly retiredIdentities: import('./ast/nodeIdentity.js').PptxRetiredIdentities;
  readonly textPictureAssets?: Readonly<Record<string, import('./ast/textPictureAssets.js').PptxTextPictureAsset>>;
  readonly importedRelationships?: Readonly<Record<string, readonly import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship[]>>;
  readonly textLinks?: Readonly<Record<string, Readonly<Record<string, PresentationTextLink>>>>;
  readonly dirtyFields: Readonly<Record<string, readonly string[]>>;
  readonly dirtyNodeIds: readonly string[];
  readonly source: import('./parser/presentation.js').PptxSource;
  readonly meta: ReturnType<typeof import('@mokrew/document/metadata/metadata').createNodeMeta>;
  readonly resourcePaths: readonly string[];
  presentation: Record<string, any> & {
    slides: readonly PresentationSlide[];
    partPath: string;
    package: any;
    meta: PresentationSnapshot['meta'];
    tableStyles: any;
    themes: readonly any[];
    masters: readonly any[];
    layouts: readonly any[];
    notesMasters: readonly any[];
    handoutMasters: readonly any[];
    slideSize: Readonly<{ width: number; height: number }>;
    notesSize: Readonly<{ width: number; height: number }>;
    conformance: 'transitional' | 'strict';
  };
  [property: string]: any;
}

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
  readonly mediaCaptions?: readonly Partial<NonNullable<DrawingParts['mediaCaptions']>[number]>[];
  readonly pictureSources?: Partial<NonNullable<DrawingParts['pictureSources']>>;
  readonly embeddedObject?: DrawingParts['embeddedObject'] | InsertedAttachment['embeddedObject'];
  readonly diagram?: Omit<DiagramProjection, 'appearance'> & { readOnlyReason?: string; appearance: DiagramAppearance };
  readonly diagramMarkup?: import('./presentation/diagramModel.js').DiagramMarkup;
  readonly drawingExtensionChanges?: readonly (import('./ast/drawingExtensions.js').DrawingExtension & {
    operation: 'show' | 'hide' | 'remove'; legacySignatureId?: boolean;
  })[];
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
  readonly textBody?: { properties?: { anchor?: string; overflow?: string; fontScale?: number; lineSpaceReduction?: number }; text?: string; paragraphs: readonly import("./presentation/drawingModel.js").PresentationParagraph[] };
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
    readonly themeSource?: import('./presentation/presentationModel.js').DesignPart['themeSource'];
    readonly paragraphs?: readonly import('./presentation/drawingModel.js').PresentationParagraph[];
    readonly paragraphOrigins?: readonly (number | null)[];
  };
type LegacyComment = ParsedSlide['comments'][number];
type ModernComment = ParsedSlide['modernComments'][number];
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
    readonly modernComments: readonly (Partial<ModernComment> & Pick<ModernComment, 'id' | 'meta' | 'replies'>)[];
  };

export type PresentationTextLink = {
  id: string; type: string; target: string; targetMode: 'Internal' | 'External';
  resolvedTarget?: string; targetSlideId?: string;
};

export type LegacyAuthor = Partial<ParsedPresentation['commentAuthors'][number]> &
  Pick<ParsedPresentation['commentAuthors'][number], 'meta'>;

type ShapeStructureKind = 'insertDrawing' | 'insertTable' |
  'insertInk' | 'splitDiagram' | 'insertMedia' |
  'groupDrawing' | 'ungroupDrawing' | 'presentation.deleteShape' |
  'presentation.setConnectorConnections' | 'presentation.reorderShape';
export interface ClipboardDependencies {
  parts: readonly {
    partPath: string; mimeType: string; dataBase64: string;
    relationships: readonly import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship[];
  }[];
  relationships: readonly import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship[];
}
export type ShapeStructureEdit = PresentationEdit & (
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
  { kind: 'insertPicture' | 'replacePicture' | 'paintPicture'; slideId: string; shapeId: string;
    sources: readonly NonNullable<PresentationSnapshot['pictureAssets']>[string][] } |
  { kind: 'insertDiagram'; slideId: string; shapeId: string } |
  { kind: ShapeStructureKind; slideId: string }
);
type SourceSnapshot = Pick<ParsedSnapshot,
  'authoredShapeIdsBySlide' | 'authoredGroupShapeIdsBySlide' | 'masterDesignIdentities' | 'drawingWrappers' |
  'textBodiesBySlide' | 'textInheritance' | 'mediaSourcesBySlide' | 'authoredTypefaces' | 'typefacesByPart' |
  'resourceMimeTypes' | 'modifyVerifier'>;
type DocumentState = Pick<import('./ast/model.js').PptxPresentationSnapshot, 'deliveryCopy' | 'signatureRemoval' | 'identityConflicts'>;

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
  readonly presentation: Omit<ParsedPresentation, 'slides' | 'commentAuthors'> & {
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
  readonly structuralEdits: readonly (PresentationEdit & { kind: string })[];
  readonly commentEdits: readonly PresentationEdit[];
  readonly modernCommentEdits: readonly PresentationEdit[];
  readonly tableEdits: readonly PresentationEdit[];
  readonly chartDataEdits: readonly PresentationEdit[];
  readonly drawingEffectEdits?: readonly PresentationEdit[];
}

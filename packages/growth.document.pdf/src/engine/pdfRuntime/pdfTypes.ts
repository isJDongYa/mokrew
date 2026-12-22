import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfSourceSpan, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
export interface PdfCcittDecodeParams {
  columns: number;
  rows: number;
  k: number;
  blackIs1: boolean;
  encodedByteAlign: boolean;
  endOfLine: boolean;
  endOfBlock?: boolean;
  damagedRowsBeforeError?: number;
  requiresEndOfBlock?: boolean;
}

export interface DecodedCcittRow {
  row: Buffer;
  changes: number[];
}

export interface CcittCode {
  bits: string;
  runLength: number;
  terminating: boolean;
}

export type Ccitt2DMode =
  | { kind: 'pass' }
  | { kind: 'horizontal' }
  | { kind: 'vertical'; offset: number };

export interface PdfJbig2DecodeOptions {
  width: number;
  height: number;
  globals?: Buffer;
  environmentBonds?: Record<string, any>;
}

export interface JpxTile {
  width: number;
  height: number;
  left: number;
  top: number;
  items: Uint8Array;
}

export interface PdfJpxImageData {
  width: number;
  height: number;
  components: number;
  bitsPerComponent: 8;
  data: Buffer;
  channelDefinition?: Record<string, any>;
  componentDepths?: number[];
}

export interface PdfColorContext extends PdfFunctionContext {
  resolveValue(value: unknown): unknown;
  decodeStream(stream: PdfColorStream): Buffer;
  evaluateFunction(value: unknown, inputs: number[]): number[] | null;
  environmentBonds?: Record<string, any>;
  renderingIntent?: string;
  proofSpace?: PdfImageColorSpace;
}

export interface PdfFunctionContext {
  resolveValue(value: unknown): unknown;
  decodeStream(stream: PdfFunctionStream): Buffer;
}

export type PdfFunctionStream = PdfStreamValue;

export type PdfColorStream = PdfFunctionStream;

export type PdfColorDict = PdfDictValue;

export type PdfImageColorSpace =
  | { kind: 'CalGray'; whitePoint: number[]; blackPoint: number[]; gamma: number }
  | { kind: 'CalRGB'; whitePoint: number[]; blackPoint: number[]; gamma: number[]; matrix: number[] }
  | { kind: 'DeviceRGB' }
  | { kind: 'DeviceGray' }
  | { kind: 'DeviceCMYK' }
  | { kind: 'Lab'; blackPoint?: [number, number, number]; whitePoint: [number, number, number]; range: [number, number, number, number] }
  | { kind: 'ICCBased'; components: number; range: number[]; alternate: PdfImageColorSpace }
  | { kind: 'Indexed'; base: Exclude<PdfImageColorSpace['kind'], 'Indexed'>; baseSpace: PdfImageColorSpace; baseComponents: number; baseRange: number[]; highValue: number; lookup: Buffer };

export type PdfDeviceColorSpaceName = 'DeviceRGB' | 'DeviceGray' | 'DeviceCMYK';

export type PdfPaintingColorSpace =
  | PdfImageColorSpace
  | { kind: 'Pattern'; base: PdfImageColorSpace | null }
  | { kind: 'Separation'; colorantName?: string; alternate: PdfImageColorSpace | null; tintTransform: unknown }
  | { kind: 'DeviceN'; attributes?: PdfValue; colorantNames: string[]; alternate: PdfImageColorSpace | null; tintTransform: unknown };

export interface PdfAdvancedGraphicsState {
  transferFunction: PdfTransferFunctionSnapshot;
  blackGeneration: PdfTransferFunctionSnapshot;
  undercolorRemoval: PdfTransferFunctionSnapshot;
  halftone: PdfHalftoneSnapshot;
  blackPointCompensation: PdfBlackPointCompensationSnapshot;
}

export type PdfTransferFunctionSnapshot =
  | PdfScalarTransferFunctionSnapshot
  | { kind: 'component'; components: PdfScalarTransferFunctionSnapshot[] };

export type PdfScalarTransferFunctionSnapshot =
  | { kind: 'identity' }
  | { kind: 'default' }
  | { kind: 'lookup'; samples: number[]; source?: string };

export type PdfHalftoneSnapshot =
  | { kind: 'default' }
  | {
    kind: 'screen';
    halftoneType: 1;
    frequency?: number;
    angle?: number;
    spotFunction?: string;
  }
  | {
    kind: 'dictionary';
    halftoneType?: number;
    keys: string[];
  };

export type PdfBlackPointCompensationSnapshot = 'ON' | 'OFF' | 'Default';

export type PdfAdvancedGraphicsStateSnapshot = PdfAdvancedGraphicsState;

export interface PdfPathState {
  pathOpen: boolean;
  currentPathPoint: [number, number] | null;
  currentSubpathStart: [number, number] | null;
  pendingClip?: 'nonzero' | 'evenodd' | null;
}

export interface PdfAnnotationAppearanceCommandContext {
  document: ParsedPdfDocument;
  page: ParsedPdfPage;
  renderOps: PdfRenderOpSnapshot[];
  graphicsState: PdfGraphicsState;
  pathState: PdfPathState;
  resourceStack: PdfDictValue[];
  currentResources(): PdfDictValue;
  processContent(content: PdfStreamValue | string, source?: PdfRefValue, ...options: any[]): void;
  hideReview?: boolean;
  comments?: boolean;
  forms?: boolean;
  usage?: string;
  optionalContent?: Record<string, any>;
  annotationAppearance?: Record<string, any>;
  environmentBonds?: Record<string, any>;
}

export interface ParsedPdfDocument {
  version: string;
  objects: Map<string, PdfIndirectObject>;
  objectSources: Map<string, PdfIndirectObjectSource>;
  objectReferences: PdfObjectReferenceIndex;
  catalog: PdfDictValue;
  pages: ParsedPdfPage[];
  capabilities: PdfCapabilityReport;
  structure: PdfDocumentStructureSnapshot;
  security: PdfSecuritySnapshot;
  agentReading?: boolean;
  inspectLayerGeometry?: boolean;
  inspectObjectPaths?: boolean;
  canonicalEditTargets?: boolean;
  querySignal?: Record<string, any>;
  readContentStreamAst?: (...args: any[]) => any;
  astRevision?: {readonly documentId: string; readonly revision: number};
  environmentBonds?: Record<string, any>;
  fontDiagnostics?: boolean;
  glyphDetails?: boolean;
  inspectGlyphs?: boolean;
  slideObjects?: boolean;
  measureInk?: boolean;
  astPages?: Record<string, any>;
  model?: Record<string, any>;
}

export type PdfIndirectObjectSource = PdfInUseObjectSource | PdfCompressedObjectSource;

export interface PdfInUseObjectSource extends PdfObjectSourceBase {
  kind: 'in-use';
  offset: number;
  objectSpan: {
    startOffset: number;
    endOffset: number;
  };
}

export interface PdfObjectSourceBase {
  readonly syntaxSpan?: PdfSourceSpan;
  readonly valueSpan?: PdfSourceSpan;
  readonly duplicateKeys?: readonly string[];
  objectNumber: number;
  generationNumber: number;
  revisionIndex: number;
  sectionIndex: number;
  sectionStartOffset: number;
  sectionKind: PdfXrefSectionKind;
  sectionSource: PdfXrefSectionSource;
}

export type PdfXrefSectionKind = 'table' | 'stream';

export type PdfXrefSectionSource =
  | { kind: 'startxref' }
  | { kind: 'linearized' }
  | { kind: 'previous'; fromOffset: number }
  | { kind: 'hybrid-reference'; tableOffset: number };

export interface PdfCompressedObjectSource extends PdfObjectSourceBase {
  kind: 'compressed';
  objectStreamNumber: number;
  objectStreamGenerationNumber: 0;
  objectStreamIndex: number;
  decodedSpan: {
    startOffset: number;
    endOffset: number;
  };
}

export interface PdfObjectReferenceIndex {
  edges: PdfObjectReference[];
  outgoing: Map<string, PdfObjectReference[]>;
  incoming: Map<string, PdfObjectReference[]>;
  unresolved: PdfObjectReference[];
}

export interface PdfObjectReference {
  source: 'object' | 'trailer';
  from: PdfRefValue | null;
  fromKey: string | null;
  to: PdfRefValue;
  toKey: string;
  path: string[];
  resolved: boolean;
}

export interface ParsedPdfPage extends PdfPageModel {
  bleedBox: number[];
  trimBox: number[];
  artBox: number[];
  userUnit: number;
}

export interface PdfPageInheritanceModel {
  ancestors: PdfRefValue[];
  attributes: Record<PdfPageInheritedAttributeName, PdfPageInheritedAttributeSource>;
}

export type PdfPageInheritedAttributeName = 'Resources' | 'MediaBox' | 'CropBox' | 'Rotate';

export interface PdfPageInheritedAttributeSource {
  objectType: 'Page' | 'Pages' | 'default';
  objectRef: PdfRefValue | null;
  inherited: boolean;
}

export interface PdfCapabilityReport {
  version: string;
  features: {
    documentModel: PdfCapabilityFeature;
    crossReference: PdfCapabilityFeature;
    objectStreams: PdfCapabilityFeature;
    streamFilters: PdfCapabilityFeature;
    imageXObjects: PdfCapabilityFeature;
    documentOutlines: PdfCapabilityFeature;
    embeddedFiles: PdfCapabilityFeature;
    encryption: PdfCapabilityFeature;
    annotations: PdfCapabilityFeature;
    interactiveForms: PdfCapabilityFeature;
    optionalContent: PdfCapabilityFeature;
    logicalStructure: PdfCapabilityFeature;
  };
  issues: PdfCapabilityIssue[];
  summary: Record<PdfCapabilityStatus, number>;
}

export interface PdfCapabilityFeature {
  status: PdfCapabilityStatus;
  detail: string;
}

export type PdfCapabilityStatus = 'supported' | 'partial' | 'unsupported';

export interface PdfCapabilityIssue {
  feature: string;
  status: Exclude<PdfCapabilityStatus, 'supported'>;
  detail: string;
  objectNumber?: number;
  pageNumber?: number;
}

export interface PdfDocumentStructureSnapshot {
  viewerSettings?: Record<string, unknown>;
  objectIndex: PdfDocumentObjectIndexSnapshot;
  streamFilters: PdfStreamFilterSnapshot[];
  outline: PdfOutlineItemSnapshot[];
  attachments: PdfEmbeddedFileSnapshot[];
  pageAnnotations: Map<number, PdfAnnotationSnapshot[]>;
  formFields: PdfFormFieldSnapshot[];
  acroForm?: PdfAcroFormSnapshot;
  fonts: PdfFontStructureSnapshot[];
  metadata?: PdfDocumentMetadataSnapshot;
  outputIntents: PdfOutputIntentSnapshot[];
  nameTrees: PdfNameTreeSnapshot[];
  optionalContent?: PdfOptionalContentSnapshot;
  logicalStructure?: PdfLogicalStructureSnapshot;
  syntax?: Record<string, any>;
  profileDeclarations?: any[];
  pageLabels?: any[];
  documentLanguage?: string;
  namedDestinations?: ReturnType<typeof import('./document/pdfDestinationStructure.js').extractPdfNamedDestinations>;
  pageLabelRanges?: ReturnType<typeof import('./document/pdfPageLabelStructure.js').extractPdfPageLabels>['pageLabelRanges'];
  annotationTabOrders?: ReturnType<typeof import('./document/pdfAnnotationTabOrder.js').extractPdfAnnotationTabOrders>;
  profileChecks?: ReturnType<typeof import('./document/pdfProfileChecks.js').pdfDeclaredProfileChecks>;
  objectMetadata?: ReturnType<typeof import('./document/pdfMetadataStructure.js').extractPdfObjectMetadata>;
  documentParts?: NonNullable<ReturnType<typeof import('./document/pdfDocumentPartStructure.js').pdfDocumentPartIndex>>['snapshot'];
  catalogResources?: ReturnType<typeof import('./document/pdfCatalogResources.js').extractPdfCatalogResources>;
  documentInfo?: ReturnType<typeof import('./document/pdfDocumentInfoStructure.js').extractPdfDocumentInfo>;
  viewerPreferences?: ReturnType<typeof import('./document/pdfViewerPreferencesStructure.js').extractPdfViewerPreferences>;
  openDestination?: ReturnType<typeof import('./document/pdfPresentationStructure.js').extractPdfOpenDestination>;
  openAction?: { destination?: Record<string, unknown>; [key: string]: unknown };
  additionalActions?: ReturnType<typeof import('./document/pdfActionStructure.js').pdfStructureAdditionalActionsSnapshot>;
}

export interface PdfDocumentObjectIndexSnapshot {
  sources: PdfObjectSourceSnapshot[];
  references: PdfObjectReferenceSnapshot[];
  unresolvedReferences: PdfObjectReferenceSnapshot[];
  referenceCycles?: Record<string, any>;
}

export interface PdfObjectSourceSnapshot {
  ref: string;
  kind: 'in-use' | 'compressed';
  objectNumber: number;
  generationNumber: number;
  revisionIndex: number;
  sectionIndex: number;
  sectionStartOffset: number;
  sectionKind: 'table' | 'stream';
  offset?: number;
  span?: {
    startOffset: number;
    endOffset: number;
  };
  objectStreamRef?: string;
  objectStreamIndex?: number;
  decodedSpan?: {
    startOffset: number;
    endOffset: number;
  };
}

export interface PdfObjectReferenceSnapshot {
  source: 'object' | 'trailer';
  fromRef?: string;
  toRef: string;
  path: string[];
  resolved: boolean;
}

export interface PdfStreamFilterSnapshot {
  ref: string;
  filters: PdfStreamFilterStepSnapshot[];
}

export interface PdfStreamFilterStepSnapshot {
  index: number;
  name: string;
  canonicalName: string;
  cryptFilterName?: string;
  cryptMethod?: string;
  authEvent?: string;
}

export interface PdfOutlineItemSnapshot {
  title: string;
  items: PdfOutlineItemSnapshot[];
  url?: string;
  count?: number;
  id?: string;
}

export interface PdfEmbeddedFileSnapshot {
  id: string;
  filename?: string;
  description?: string;
  contentType?: string;
  size?: number;
}

export interface PdfAnnotationSnapshot {
  [key: string]: unknown;
  id: string;
  ref?: string;
  pageNumber?: number;
  pageRef?: string;
  parentRef?: string;
  subtype: string;
  rect?: [number, number, number, number];
  contents?: string;
  name?: string;
  modifiedAt?: string;
  title?: string;
  subject?: string;
  flags?: number;
  flagNames?: string[];
  color?: number[];
  border?: number[];
  borderStyle?: PdfAnnotationBorderStyleSnapshot;
  borderEffect?: PdfAnnotationBorderEffectSnapshot;
  opacity?: number;
  iconName?: string;
  open?: boolean;
  appearanceState?: string;
  highlightingMode?: string;
  structParent?: number;
  optionalContentRef?: string;
  language?: string;
  quadPoints?: number[];
  destination?: PdfDestinationSnapshot;
  action?: PdfActionSnapshot;
  additionalActions?: PdfAdditionalActionSnapshot[];
  popupRef?: string;
  inReplyToRef?: string;
  replyType?: string;
  appearanceCharacteristics?: PdfAnnotationAppearanceCharacteristicsSnapshot;
  appearance?: PdfAnnotationAppearanceSnapshot;
  dictionaryKeys?: string[];
  invalidVertices?: boolean;
  invalidState?: boolean;
  popupPresentation?: Record<string, any>;
  specialized?: Record<string, any>;
  priorAction?: { type: string; [key: string]: unknown };
  externalData?: Record<string, any>;
  modelMarkup?: Record<string, unknown>;
  reviewDate?: Record<string, any>;
  createdAt?: string;
  screenVisible?: boolean;
  measurementScale?: Record<string, any>;
  borderDash?: any[];
  fillOpacity?: number;
  caretSymbol?: string;
  overlayText?: string;
  repeatOverlayText?: boolean;
  defaultAppearance?: string;
  defaultStyle?: string;
  callout?: any[];
  calloutEnding?: string;
  calloutBox?: any[];
  padding?: any[];
  intent?: string;
  richText?: string;
  justification?: number;
  inkList?: any[];
  path?: number[][];
  linePoints?: any[];
  caption?: Record<string, any>;
  vertices?: any[];
  lineEndings?: (string)[];
  measurement?: Record<string, any>;
  interiorColor?: any[];
  state?: string;
  stateModel?: string;
  fileAttachment?: Record<string, any>;
}

export interface PdfAnnotationBorderStyleSnapshot {
  width?: number;
  style?: string;
  dashPattern?: number[];
}

export interface PdfAnnotationBorderEffectSnapshot {
  style?: string;
  intensity?: number;
}

export interface PdfDestinationSnapshot {
  valueType: string;
  pageRef?: string;
  name?: string;
  fit?: string;
  pageNumber?: number;
}

export interface PdfActionSnapshot {
  type: string;
  uri?: string;
  script?: string;
  fieldsSpecified?: boolean;
  fieldNames?: any[];
  fieldRefs?: any[];
  exclude?: boolean;
  destination?: any;
}

export interface PdfAdditionalActionSnapshot {
  event: string;
  action: PdfActionSnapshot;
}

export interface PdfAnnotationAppearanceCharacteristicsSnapshot {
  rotation?: number;
  borderColor?: number[];
  backgroundColor?: number[];
  normalCaption?: string;
  rolloverCaption?: string;
  alternateCaption?: string;
  normalIconRef?: string;
  rolloverIconRef?: string;
  alternateIconRef?: string;
  iconFit?: Record<string, any>;
}

export interface PdfAnnotationAppearanceSnapshot {
  normal?: PdfAnnotationAppearanceStateSnapshot[];
  rollover?: PdfAnnotationAppearanceStateSnapshot[];
  down?: PdfAnnotationAppearanceStateSnapshot[];
}

export interface PdfAnnotationAppearanceStateSnapshot {
  state?: string;
  ref?: string;
  subtype?: string;
  bbox?: [number, number, number, number];
}

export interface PdfFormFieldSnapshot {
  [key: string]: unknown;
  id: string;
  ref?: string;
  parentRef?: string;
  childRefs: string[];
  name?: string;
  partialName?: string;
  alternateName?: string;
  mappingName?: string;
  type?: string;
  value?: string | number | boolean;
  defaultValue?: string | number | boolean;
  richTextValue?: string;
  defaultStyle?: string;
  maxLength?: number;
  selectedIndexes?: number[];
  topIndex?: number;
  flags?: number;
  flagNames?: string[];
  defaultAppearance?: string;
  quadding?: number;
  options?: PdfFormFieldOptionSnapshot[];
  additionalActions?: PdfAdditionalActionSnapshot[];
  widgets?: PdfAnnotationSnapshot[];
  terminal?: boolean;
  inheritedValue?: string | number | boolean;
  appearanceFont?: string;
  dateFormat?: any;
  numberRule?: any;
  signatureRef?: string;
  defaultSignatureRef?: string;
  signatureStatus?: string;
  signatureLock?: Record<string, any>;
  calculation?: Record<string, any>;
}

export interface PdfFormFieldOptionSnapshot {
  exportValue: string;
  displayValue?: string;
}

export interface PdfAcroFormSnapshot {
  ref?: string;
  needAppearances?: boolean;
  defaultAppearance?: string;
  quadding?: number;
  signatureFlags?: number;
  defaultResources?: PdfAcroFormDefaultResourcesSnapshot;
  fieldRefs: string[];
  calculationOrder: string[];
  fieldCount: number;
  xfa?: any;
}

export interface PdfAcroFormDefaultResourcesSnapshot {
  fontNames?: string[];
  xObjectNames?: string[];
  colorSpaceNames?: string[];
  patternNames?: string[];
}

export interface PdfFontStructureSnapshot {
  id: string;
  resourceName: string;
  objectRef?: string;
  subtype?: string;
  baseFont?: string;
  encoding?: string;
  predefinedCMap?: string;
  writingMode: 0 | 1;
  descendantRef?: string;
  descendantSubtype?: string;
  descendantBaseFont?: string;
  cidSystemInfo?: PdfCidSystemInfoSnapshot;
  defaultWidth?: number;
  cidWidthCount?: number;
  verticalDefaultWidth?: [number, number];
  verticalWidthCount?: number;
  cidToGidMap?: PdfCidToGidMapSnapshot;
  fontDescriptorRef?: string;
  cidSet?: PdfCidSetSnapshot;
  toUnicode?: PdfCMapSnapshot;
  embeddedFont?: PdfEmbeddedFontSnapshot;
  subset?: Record<string, any>;
  encodingCMap?: PdfCMapSnapshot;
  simpleEncoding?: { base?: string; differences?: { code: number; glyph: string }[] };
  descriptorMetrics?: Record<string, any>;
  cidDescriptor?: Record<string, any>;
}

export interface PdfCidSystemInfoSnapshot {
  registry?: string;
  ordering?: string;
  supplement?: number;
}

export interface PdfCidToGidMapSnapshot {
  kind: 'identity' | 'stream';
  entries?: number;
}

export interface PdfCidSetSnapshot {
  ref?: string;
  byteLength: number;
}

export interface PdfCMapSnapshot {
  kind: 'predefined' | 'stream';
  name?: string;
  writingMode: 0 | 1;
  bfCharCount?: number;
  bfRangeCount?: number;
  maxCodeBytes?: number;
}

export interface PdfEmbeddedFontSnapshot {
  kind: 'FontFile' | 'FontFile' | 'FontFile2' | 'FontFile3';
  subtype?: string;
  byteLength: number;
}

export interface PdfDocumentMetadataSnapshot {
  ref?: string;
  type?: string;
  subtype?: string;
  byteLength: number;
  title?: string;
  producer?: string;
}

export interface PdfOutputIntentSnapshot {
  id: string;
  ref?: string;
  type?: string;
  subtype?: string;
  outputCondition?: string;
  outputConditionIdentifier?: string;
  registryName?: string;
  info?: string;
  destinationOutputProfile?: PdfDestinationOutputProfileSnapshot;
}

export interface PdfDestinationOutputProfileSnapshot {
  ref?: string;
  byteLength: number;
  colorComponents?: number;
  alternate?: string;
  validHeader?: boolean;
}

export interface PdfNameTreeSnapshot {
  name: string;
  rootRef?: string;
  nodes: PdfNameTreeNodeSnapshot[];
  entries: PdfNameTreeEntrySnapshot[];
}

export interface PdfNameTreeNodeSnapshot {
  ref?: string;
  limits?: [string, string];
  depth: number;
  entryCount: number;
  kidCount: number;
}

export interface PdfNameTreeEntrySnapshot {
  key: string;
  valueType: string;
  ref?: string;
  action?: PdfActionSnapshot;
  sourceNodeRef?: string;
  sourceNodeLimits?: [string, string];
  indexInNode?: number;
  depth?: number;
}

export interface PdfOptionalContentSnapshot {
  groups: PdfOptionalContentGroupSnapshot[];
  defaultConfig?: PdfOptionalContentConfigSnapshot;
  alternateConfigs?: PdfOptionalContentConfigSnapshot[];
  memberships?: PdfOptionalContentMembershipSnapshot[];
}

export interface PdfOptionalContentGroupSnapshot {
  id: string;
  name?: string;
  intents: string[];
  usage?: PdfOptionalContentUsageSnapshot;
}

export interface PdfOptionalContentUsageSnapshot {
  creatorInfo?: {
    creator?: string;
    subtype?: string;
  };
  language?: {
    lang?: string;
    preferred?: boolean;
  };
  export?: {
    exportState?: string;
  };
  zoom?: {
    min?: number;
    max?: number;
  };
  print?: {
    subtype?: string;
    printState?: string;
  };
  view?: {
    viewState?: string;
  };
  user?: {
    type?: string;
    names?: string[];
  };
  pageElement?: {
    subtype?: string;
  };
}

export interface PdfOptionalContentConfigSnapshot {
  name?: string;
  creator?: string;
  baseState?: string;
  intents?: string[];
  on: string[];
  off: string[];
  order: string[];
  listMode?: string;
  locked?: string[];
  radioButtonGroups?: string[][];
  usageApplications?: PdfOptionalContentUsageApplicationSnapshot[];
  id?: string;
}

export interface PdfOptionalContentUsageApplicationSnapshot {
  event?: string;
  categories: string[];
  groups: string[];
}

export interface PdfOptionalContentMembershipSnapshot {
  id: string;
  ref?: string;
  groups: string[];
  policy?: string;
  visibilityExpression?: PdfOptionalContentVisibilityExpressionSnapshot;
}

export type PdfOptionalContentVisibilityExpressionSnapshot =
  | { group: string }
  | { operator: string; operands: PdfOptionalContentVisibilityExpressionSnapshot[] };

export interface PdfLogicalStructureSnapshot {
  rootType?: string;
  roleMap: Record<string, string>;
  classMapKeys: string[];
  classMap?: PdfStructureClassMapEntrySnapshot[];
  parentTreeNextKey?: number;
  topLevelTypes: string[];
  elements: PdfStructureElementSnapshot[];
  parentTree?: PdfParentTreeSnapshot;
  idTree?: PdfStructureIdTreeSnapshot;
  topLevelKids?: PdfStructureKidSnapshot[];
  namespaces?: any[];
  suspects?: boolean;
  pronunciationLexicons?: any[];
  unlinkedElements?: Record<string, any>;
}

export interface PdfStructureClassMapEntrySnapshot {
  className: string;
  valueType: string;
  attributes?: PdfStructureAttributeSnapshot[];
}

export interface PdfStructureAttributeSnapshot {
  ref?: string;
  owner?: string;
  revision?: number;
  keys: string[];
  valueTypes: Record<string, string>;
  values?: any;
}

export interface PdfStructureElementSnapshot {
  effectiveLanguage?: string;
  id: string;
  ref?: string;
  type?: string;
  structureId?: string;
  title?: string;
  language?: string;
  alternateDescription?: string;
  expandedForm?: string;
  actualText?: string;
  parentRef?: string;
  pageRef?: string;
  classes?: string[];
  attributes?: PdfStructureAttributeSnapshot[];
  namespace?: PdfStructureNamespaceSnapshot;
  kids: PdfStructureKidSnapshot[];
  effectiveRole?: Record<string, any>;
  noteType?: string;
}

export interface PdfStructureNamespaceSnapshot {
  ref?: string;
  name?: string;
}

export type PdfStructureKidSnapshot =
  | { kind: "unresolved"; ref?: string }
  | { kind: 'element'; ref?: string; type?: string }
  | { kind: 'marked-content'; mcid: number; pageRef?: string }
  | { kind: 'mcid'; mcid: number }
  | { kind: 'object'; ref?: string; pageRef?: string };

export interface PdfParentTreeSnapshot {
  entries: PdfParentTreeEntrySnapshot[];
}

export interface PdfParentTreeEntrySnapshot {
  key: number;
  valueType: string;
  elementRefs: string[];
}

export interface PdfStructureIdTreeSnapshot {
  rootRef?: string;
  nodes: PdfNameTreeNodeSnapshot[];
  entries: PdfStructureIdTreeEntrySnapshot[];
}

export interface PdfStructureIdTreeEntrySnapshot {
  key: string;
  valueType: string;
  elementRef?: string;
  sourceNodeRef?: string;
  sourceNodeLimits?: [string, string];
  indexInNode?: number;
  depth?: number;
}

export interface PdfSecuritySnapshot {
  encrypted: boolean;
  filter?: string;
  subFilter?: string;
  version?: number;
  revision?: number;
  keyLengthBits?: number;
  permissions?: number;
  encryptMetadata?: boolean;
  streamFilter?: string;
  stringFilter?: string;
  embeddedFileFilter?: string;
  standardSecurity?: {
    owner?: string;
    user?: string;
    ownerEncryption?: string;
    userEncryption?: string;
    perms?: string;
  };
  cryptFilters: PdfCryptFilterSnapshot[];
  fileIds: string[];
  decryption: {
    status: 'not-encrypted' | 'unsupported' | 'authenticated';
    reason?: string;
    authenticatedAs?: 'user' | 'owner';
    method?: Exclude<PdfStandardCryptMethod, 'Unsupported'>;
    keyLengthBits?: number;
  };
  integrity?: { status: string; [key: string]: any };
  publicKeyHandler?: Record<string, any>;
}

export interface PdfCryptFilterSnapshot {
  name: string;
  method?: string;
  lengthBytes?: number;
  authEvent?: string;
}

export type PdfRenderOpSnapshot =
  | { type: 'beginText' | 'endText' }
  | { type: 'save' }
  | { type: 'restore' }
  | { type: 'transform'; matrix: number[] }
  | { type: 'setQuartzShadow'; shadow: { offset: number[]; radius: number; color: number[]; alpha: number } | null }
  | { type: 'setLineWidth'; width: number }
  | { type: 'setLineCap'; style: 'butt' | 'round' | 'square' }
  | { type: 'setLineJoin'; style: 'miter' | 'round' | 'bevel' }
  | { type: 'setMiterLimit'; limit: number }
  | { type: 'setDash'; dashArray: number[]; phase: number }
  | { type: 'setStrokeColor'; color: [number, number, number] }
  | { type: 'setFillColor'; color: [number, number, number] }
  | { type: 'setStrokeShading'; shading: PdfShadingSnapshot }
  | { type: 'setFillShading'; shading: PdfShadingSnapshot }
  | { type: 'paintShading'; shading: PdfShadingSnapshot }
  | { type: 'setStrokeTilingPattern'; pattern: PdfTilingPatternSnapshot }
  | { type: 'setFillTilingPattern'; pattern: PdfTilingPatternSnapshot }
  | { type: 'setGraphicsAlpha'; fillAlpha: number; strokeAlpha: number }
  | { type: 'setGraphicsBlendMode'; mode: PdfBlendMode }
  | { type: 'setRenderingIntent'; intent: string }
  | { type: 'setFlatnessTolerance'; flatness: number }
  | { type: 'setSmoothnessTolerance'; smoothness: number }
  | { type: 'setStrokeAdjustment'; enabled: boolean }
  | { type: 'setOverprint'; stroke: boolean; fill: boolean; mode: number }
  | { type: 'setAlphaSource'; enabled: boolean }
  | { type: 'setTextKnockout'; enabled: boolean }
  | { type: 'setSoftMask'; softMask: PdfSoftMaskSnapshot | null }
  | { type: 'setTransferFunction'; transferFunction: PdfTransferFunctionSnapshot }
  | { type: 'setBlackGeneration'; blackGeneration: PdfTransferFunctionSnapshot }
  | { type: 'setUndercolorRemoval'; undercolorRemoval: PdfTransferFunctionSnapshot }
  | { type: 'setHalftone'; halftone: PdfHalftoneSnapshot }
  | { type: 'setBlackPointCompensation'; value: PdfBlackPointCompensationSnapshot }
  | { type: 'beginTransparencyGroup'; group: PdfTransparencyGroupSnapshot }
  | { type: 'endTransparencyGroup' }
  | {
    type: 'showGlyphRun';
    renderingMode: 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7;
    glyphs: number[];
  }
  | { type: 'beginPath' }
  | { type: 'moveTo'; x: number; y: number }
  | { type: 'lineTo'; x: number; y: number }
  | { type: 'curveTo'; start?: number[]; x1: number; y1: number; x2: number; y2: number; x3: number; y3: number }
  | { type: 'closePath' }
  | { type: 'rectangle'; x: number; y: number; width: number; height: number }
  | { type: 'fill'; rule: 'nonzero' | 'evenodd' }
  | { type: 'stroke' }
  | { type: 'fillStroke'; rule: 'nonzero' | 'evenodd' }
  | { type: 'clip'; rule: 'nonzero' | 'evenodd' }
  | { type: 'endPath' }
  | { type: 'drawImage'; resourceId: string; name: string; width: number; height: number; interpolate: boolean }
  | { type: 'drawImageMask'; width: number; height: number; interpolate: boolean; color: [number, number, number]; opaqueBit: 0 | 1; data: string }
  | { type: 'drawInlineImage'; width: number; height: number; interpolate: boolean; rgba: string };

export type PdfShadingSnapshot = {
    patternPaint?: { background?: [number, number, number]; matrix?: [number, number, number, number, number, number] };
    bbox?: [number, number, number, number];
  } & (
  | { kind: 'function'; domain: [number, number, number, number]; matrix: [number, number, number, number, number, number]; width: number; height: number; rgba: string; interpolate: boolean }
  | {
    kind: 'axial';
    coords: [number, number, number, number];
    extend: [boolean, boolean];
    stops: PdfGradientStopSnapshot[];
  }
  | {
    kind: 'radial';
    coords: [number, number, number, number, number, number];
    extend: [boolean, boolean];
    stops: PdfGradientStopSnapshot[];
  }
  | {
    kind: 'mesh';
    meshType: 'free-form-gouraud-triangle' | 'lattice-gouraud-triangle' | 'coons-patch' | 'tensor-product-patch';
    triangles: PdfMeshTriangleSnapshot[];
  });

export interface PdfGradientStopSnapshot {
  offset: number;
  color: [number, number, number];
}

export interface PdfMeshTriangleSnapshot {
  points: [[number, number], [number, number], [number, number]];
  colors: [[number, number, number], [number, number, number], [number, number, number]];
}

export interface PdfTilingPatternSnapshot {
  patternType: 1;
  paintType: 1 | 2;
  tilingType: 1 | 2 | 3;
  bbox: [number, number, number, number];
  xStep: number;
  yStep: number;
  matrix: [number, number, number, number, number, number];
  baseColor?: [number, number, number];
  commands: PdfRenderOpSnapshot[];
}

export type PdfBlendMode =
  | 'Normal'
  | 'Compatible'
  | 'Multiply'
  | 'Screen'
  | 'Overlay'
  | 'Darken'
  | 'Lighten'
  | 'ColorDodge'
  | 'ColorBurn'
  | 'HardLight'
  | 'SoftLight'
  | 'Difference'
  | 'Exclusion'
  | 'Hue'
  | 'Saturation'
  | 'Color'
  | 'Luminosity';

export interface PdfSoftMaskSnapshot {
  subtype: 'Alpha' | 'Luminosity';
  group?: PdfTransparencyGroupSnapshot;
  backdropColor?: number[];
  transferFunction?: PdfSoftMaskTransferFunctionSnapshot;
}

export interface PdfTransparencyGroupSnapshot {
  ref?: string;
  bbox?: [number, number, number, number];
  colorSpace?: string;
  isolated: boolean;
  knockout: boolean;
  commands?: PdfRenderOpSnapshot[];
}

export type PdfSoftMaskTransferFunctionSnapshot = Exclude<PdfScalarTransferFunctionSnapshot, { kind: 'default' }>;

export interface PdfGraphicsState extends PdfAdvancedGraphicsState {
  ctm: PdfMatrix;
  lineWidth: number;
  lineCap: 'butt' | 'round' | 'square';
  lineJoin: 'miter' | 'round' | 'bevel';
  miterLimit: number;
  dashArray: number[];
  dashPhase: number;
  renderingIntent: string;
  flatness: number;
  smoothness: number;
  strokeAdjustment: boolean;
  strokeOverprint: boolean;
  fillOverprint: boolean;
  overprintMode: number;
  strokeColorSpace: string;
  fillColorSpace: string;
  strokeColor: [number, number, number];
  fillColor: [number, number, number];
  strokeAlpha: number;
  fillAlpha: number;
  blendMode: PdfBlendMode;
  alphaSource: boolean;
  textKnockout: boolean;
  softMask: PdfSoftMaskSnapshot | null;
  strokeColorIssue?: any;
  fillColorIssue?: any;
  strokeManagedColor?: any;
  fillManagedColor?: any;
}

export type PdfMatrix = [number, number, number, number, number, number];

export interface PdfColorOperatorContext {
  renderOps: PdfRenderOpSnapshot[];
  state: PdfGraphicsState;
  objects: Map<string, PdfIndirectObject>;
  resources: PdfDictValue;
  appendPatternCommand?: (input: {
    activeColorSpace: string;
    isStroke: boolean;
    operands: PdfValue[];
  }) => boolean;
  environmentBonds?: Record<string, any>;
  patternBaseCtm?: PdfMatrix;
}

export interface PdfDisplayDiagnosticSnapshot {
  operatorIndex?: number;
  at?: string | number;
  stream?: number[];
  scope?: string[];
  code: string;
  severity: PdfDisplayDiagnosticSeverity;
  source?: PdfDisplayDiagnosticSource;
  message: string;
  conformanceId?: string;
  standardClauses?: string[];
  pageNumber?: number;
  objectNumber?: number;
  operator?: string;
  clause?: string;
  sourceSpan?: PdfContentSourceSpan;
  depth?: number;
}

export type PdfDisplayDiagnosticSeverity = 'warning' | 'error';

export type PdfDisplayDiagnosticSource =
  | 'pdf-core'
  | 'pdf-content'
  | 'pdf-render-ops'
  | 'pdf-editor'
  | 'pdf-font'
  | 'pdf-image'
  | 'pdf-imaging'
  | 'pdf-render-canvas';

export interface PdfContentStreamAst {
  kind: 'content-stream';
  sourceLength: number;
  nodes: PdfContentAstNode[];
  diagnostics?: PdfContentStreamDiagnostic[];
  trailingOperandCount: number;
  trailingSpan?: PdfContentSourceSpan;
  trailingOperands?: any[];
  compatibilityDepth: number;
}

export interface PdfContentAstNode {
  kind: 'operator';
  operator: string;
  operands: PdfValue[];
  inlineImage?: PdfInlineImageOperation;
  category: PdfContentOperatorCategory;
  supported: boolean;
  sourceSpan: PdfContentSourceSpan;
  operandSources?: any;
  fragments?: any;
  operandError?: string;
  ignoredInCompatibility?: boolean;
  meta?: { nodeId: string; [key: string]: unknown };
}

export interface PdfInlineImageOperation {
  dict: PdfDictValue;
  data: Buffer;
  spans: Record<string, any>;
}

export type PdfContentOperatorCategory =
  | 'graphics-state'
  | 'path'
  | 'color'
  | 'text-state'
  | 'text-showing'
  | 'xobject'
  | 'type3-glyph'
  | 'marked-content'
  | 'compatibility'
  | 'unsupported';

export interface PdfContentSourceSpan {
  start: number;
  end: number;
}

export interface PdfPageOperationSnapshot {
  operator: string;
  operands: unknown[];
  category: string;
  supported: boolean;
  sourceSpan: {
    start: number;
    end: number;
  };
  markedContent?: Record<string, any>;
  scope?: Record<string, any>;
}

export interface PdfContentStreamDiagnostic {
  code: string;
  severity: 'warning' | 'error';
  clause: string;
  operator: string;
  message: string;
  sourceSpan: PdfContentSourceSpan;
}

export interface PdfAdvancedExtGStateContext {
  renderOps: PdfRenderOpSnapshot[];
  state: PdfGraphicsState;
  textOperationState: PdfTextOperationState;
  objects: Map<string, PdfIndirectObject>;
  extGState: PdfDictValue;
}

export interface PdfTextOperationState {
  textState: PdfTextState;
  textMatrix: PdfMatrix;
  textLineMatrix: PdfMatrix;
  inTextObject?: boolean;
}

export interface PdfTextState {
  fontName: string;
  fontSize: number;
  leading: number;
  charSpacing: number;
  wordSpacing: number;
  horizontalScale: number;
  textRise: number;
  renderingMode: number;
  fontReference?: any;
}

export interface PdfExtGStateContext {
  renderOps: PdfRenderOpSnapshot[];
  state: PdfGraphicsState;
  textOperationState: PdfTextOperationState;
  objects: Map<string, PdfIndirectObject>;
  resources: PdfDictValue;
  resolveSoftMaskGroupCommands(stream: PdfStreamValue): PdfRenderOpSnapshot[];
  environmentBonds?: unknown;
}

export interface PdfOutlineGlyphPaintingParams extends PdfGlyphPaintingParams {
  outline(glyph: PdfDecodedGlyph): { path: PdfGlyphPathCommand[]; source: PdfOutlineGlyphSource; sourceKey: string; glyphIndex: number } | null;
  traceOutline?: any;
}

export interface PdfGlyphPaintingParams {
  renderOps: PdfRenderOpSnapshot[];
  font: PdfFontDefinition;
  decoded: PdfDecodedTextRun;
  textState: PdfTextState;
  textMatrix: PdfMatrix;
  addGlyphPathResource(params: {
    fontResourceId: string;
    sourceKey: string;
    glyphIndex: number;
    unitsPerEm: number;
    path: PdfGlyphPathCommand[];
  }): number;
  traceOutline?: any;
}

export interface PdfFontDefinition {
  resourceName: string;
  resourceId: string | null;
  displayName: string;
  renderFontName: string;
  firstChar: number;
  widths: number[];
  cidWidths: Map<number, number>;
  defaultWidth: number;
  toUnicode: PdfToUnicodeMap | null;
  encoding: Map<number, string>;
  encodingGlyphNames: Map<number, string>;
  predefinedCMap: string | null;
  subtype: string | null;
  cidFontSubtype: string | null;
  type3FontMatrix: PdfMatrix;
  type3Resources: PdfDictValue | null;
  type3CharProcs: Map<string, { stream: PdfStreamValue; reference?: PdfRefValue }>;
  trueTypeFont: PdfTrueTypeFont | null;
  cffFont: PdfCffFont | null;
  fallbackTrueTypeFont: PdfTrueTypeFont | null;
  fallbackCffFont: PdfCffFont | null;
  fontSource: 'embedded' | PdfSystemFontSource | null;
  fontSubstitution: { requestedName: string; substituteName: string } | null;
  cidToGid: Map<number, number> | 'identity' | null;
  embeddedFont: PdfEmbeddedFontResource | null;
  standardOutline?: any;
  type1Font?: Record<string, any> | null;
  matchedFamily?: string;
  fingerprint?: () => string;
  program?: Record<string, any>;
  ascent?: number;
  descent?: number;
  markupBounds?: any;
  writingMode?: number;
  verticalCodes?: Map<string, string>;
  shaped?: any;
  verticalDefault?: any;
  cidVerticalMetrics?: Map<string, any>;
  symbolic?: boolean;
  hasEncoding?: boolean;
  cidCollection?: any;
  cidCmap?: any;
  cidUnicode?: (...args: any[]) => any;
}

export interface PdfToUnicodeMap {
  entries: Map<string, string>;
  maxCodeBytes: number;
  spaces?: any;
  get?: (...args: any[]) => any;
  conflict?: (...args: any[]) => any;
  rangeLengths?: any;
  rangeSources?: (...args: any[]) => any;
}

export interface PdfTrueTypeFont {
  unitsPerEm: number;
  glyphIndexForCodePoint(codePoint: number): number | null;
  glyphPath(glyphIndex: number): PdfTrueTypePathCommand[] | null;
  advanceWidth?: (...args: any[]) => any;
  glyphIndexForEncodedCode?: (...args: any[]) => any;
}

export type PdfTrueTypePathCommand =
  | { type: 'moveTo'; x: number; y: number }
  | { type: 'lineTo'; x: number; y: number }
  | { type: 'curveTo'; start?: number[]; x1: number; y1: number; x2: number; y2: number; x3: number; y3: number }
  | { type: 'closePath' };

export interface PdfCffFont {
  unitsPerEm: number;
  glyphIndexForGlyphName(glyphName: string): number | null;
  glyphIndexForCid(cid: number): number | null;
  glyphPath(glyphIndex: number): PdfCffPathCommand[] | null;
  postScriptName?: string;
  glyphIndexForCodePoint?: (...args: any[]) => any;
  advanceWidth?: (...args: any[]) => any;
  lookupCollectionCid?: (...args: any[]) => any;
  collection?: any;
}

export type PdfCffPathCommand =
  | { type: 'moveTo'; x: number; y: number }
  | { type: 'lineTo'; x: number; y: number }
  | { type: 'curveTo'; start?: number[]; x1: number; y1: number; x2: number; y2: number; x3: number; y3: number }
  | { type: 'closePath' };

export type PdfSystemFontSource = 'system-font' | 'standard-font' | 'system-substitute';

export interface PdfEmbeddedFontResource {
  resourceId: string;
  displayName: string;
  fontFamily: string;
  mimeType: string;
  format: 'truetype' | 'opentype' | 'type1';
}

export interface PdfDecodedTextRun {
  text: string;
  advance: number;
  glyphs: PdfDecodedGlyph[];
  vertical?: boolean;
}

export interface PdfDecodedGlyph {
  text: string;
  code: number;
  codeBytes: number[];
  glyphName: string;
  glyphIndex: number | null;
  cffGlyphIndex: number | null;
  advance: number;
  origin?: any;
  type1Index?: number;
  missingGlyph?: boolean;
  sourceHex?: string;
  width?: number;
  cid?: number;
  unicodeMapped?: boolean;
  mapping?: string;
  conflict?: boolean;
}

export type PdfGlyphPathCommand = PdfGlyphPathCommandSnapshot;

export type PdfGlyphPathCommandSnapshot = Extract<
  PdfRenderOpSnapshot,
  { type: 'moveTo' | 'lineTo' | 'curveTo' | 'closePath' }
>;

export interface PdfOutlineGlyphSource {
  unitsPerEm: number;
  glyphPath(glyphIndex: number): PdfGlyphPathCommand[] | null;
}

export interface PdfGlyphResourceRegistry {
  readonly version: number;
  addGlyphPathResource(params: PdfGlyphPathResourceRegistration): number;
  snapshot(): PdfRenderResourcesSnapshot;
  snapshotSince(version: number): PdfRenderResourcesSnapshot;
}

export interface PdfGlyphPathResourceRegistration {
  fontResourceId: string;
  sourceKey: string;
  glyphIndex: number;
  unitsPerEm: number;
  path: PdfGlyphPathCommandSnapshot[];
}

export interface PdfRenderResourcesSnapshot {
  glyphOffset: number;
  glyphVersion: number;
  glyphPaths: number[][];
}

export interface PdfGraphicsStateSnapshot extends PdfAdvancedGraphicsStateSnapshot {
  ctm: PdfMatrix;
  lineWidth: number;
  lineCap: 'butt' | 'round' | 'square';
  lineJoin: 'miter' | 'round' | 'bevel';
  miterLimit: number;
  dashArray: number[];
  dashPhase: number;
  renderingIntent: string;
  flatness: number;
  smoothness: number;
  strokeAdjustment: boolean;
  strokeOverprint: boolean;
  fillOverprint: boolean;
  overprintMode: number;
  strokeColorSpace: string;
  fillColorSpace: string;
  strokeColor: [number, number, number];
  fillColor: [number, number, number];
  strokeAlpha: number;
  fillAlpha: number;
  blendMode: PdfBlendMode;
  alphaSource: boolean;
  textKnockout: boolean;
  softMask: PdfSoftMaskSnapshot | null;
  strokeColorIssue?: any;
  fillColorIssue?: any;
  strokeManagedColor?: any;
  fillManagedColor?: any;
}

export type PdfImageMaskResourceSnapshot =
  | { kind: 'color-key'; ranges: number[] }
  | {
    kind: 'image';
    ref?: string;
    width: number;
    height: number;
    bitsPerComponent?: number;
    colorSpace?: string;
    decode?: number[];
  };

export interface PdfImageSoftMaskResourceSnapshot {
  ref?: string;
  width: number;
  height: number;
  bitsPerComponent?: number;
  colorSpace?: string;
  decode?: number[];
}

export interface PdfImageResourceSnapshotInput {
  filePath: string;
  pageNumber: number;
  name: string;
  stream: PdfStreamValue;
  ref: PdfRefValue | null;
  objects: Map<string, PdfIndirectObject>;
  transform: number[];
  resources?: PdfDictValue;
  edit?: any;
  opacity?: number;
  occurrenceId?: any;
  environmentBonds?: Record<string, any>;
}

export interface PdfImageResourceSnapshot {
  resourceId: string;
  name: string;
  pageNumber: number;
  width: number;
  height: number;
  mimeType: string;
  byteLength: number;
  filters: string[];
  bitsPerComponent?: number;
  colorSpace?: string;
  decode?: number[];
  interpolate?: boolean;
  mask?: PdfImageMaskResourceSnapshot;
  softMask?: PdfImageSoftMaskResourceSnapshot;
  transform?: number[];
  readImage: {
    pdfFilePath: string;
    resourceId: string;
  };
  definition?: Record<string, any>;
  instanceKey?: string;
  inPageResources?: boolean;
  astSelection?: any;
  paintOrder?: number;
  hitClips?: any;
  occurrenceId?: string;
  layerSources?: any;
  editablePlacement?: Record<string, any>;
  renderingIntent?: string;
  jbig2Globals?: any;
  formPath?: string;
  replacementTarget?: any;
  editTarget?: any;
  editableCrop?: any;
  opacity?: number;
}

export interface PdfOptionalContentState {
  baseVisible: boolean;
  groupStates: Map<string, boolean>;
}

export interface PdfOptionalContentVisibilityContext {
  beginMarkedContent(operands: PdfValue[], resources: PdfDictValue): void;
  endMarkedContent(): void;
  isVisible(): boolean;
  isOptionalContentVisible(value: PdfValue | undefined, resources: PdfDictValue | undefined): boolean;
  sources?: (...args: any[]) => any;
  version?: number;
  usage?: string;
  groupVisibility?: (...args: any[]) => any;
}

export interface PdfPageFontResolver {
  currentFont(): PdfFontDefinition;
  fonts(): PdfFontSnapshot[];
}

export interface PdfFontSnapshot {
  resourceId: string;
  displayName: string;
  fontFamily: string;
  mimeType: string;
  format: 'truetype' | 'opentype' | 'type1';
}

export interface PdfPageGraphicsStateStackContext {
  renderOps: PdfRenderOpSnapshot[];
  graphicsState: PdfGraphicsState;
  textOperationState: PdfTextOperationState;
  graphicsStack: PdfPageGraphicsStateStackEntry[];
  initialCtm: PdfMatrix;
}

export interface PdfPageGraphicsStateStackEntry {
  graphicsState: PdfGraphicsStateSnapshot;
  textState: PdfTextOperationState['textState'];
  textMatrix?: PdfMatrix;
  textLineMatrix?: PdfMatrix;
  opened?: any;
}

export interface PdfPageInterpretation {
  textItems: PdfTextItemSnapshot[];
  images: PdfImageResourceSnapshot[];
  fonts: PdfFontSnapshot[];
  diagnostics: PdfDisplayDiagnosticSnapshot[];
  renderResources: PdfRenderResourcesSnapshot;
  renderOps: PdfRenderOpSnapshot[];
  operations: PdfPageOperationSnapshot[];
  unreadableContent?: boolean | string;
  pathHits?: any;
  formHits?: any;
  hiddenAnnotations?: Set<string>;
}

export interface PdfTextItemSnapshot {
  text: string;
  x: number;
  y: number;
  width: number;
  height: number;
  fontName?: string;
  fontSize?: number;
  transform?: number[];
  glyphOutlineStatus?: 'rendered' | 'missing' | 'not-painted';
  fontSource?: 'embedded' | PdfSystemFontSource;
  fontSubstitution?: {
    requestedName: string;
    substituteName: string;
  };
  vectorAlternative?: any;
  semanticTag?: Record<string, any>;
  contentSource?: Record<string, any>;
  source?: string;
  layerSources?: any[];
  paintsVisibleInk?: any;
  sourceCodes?: { hex?: string; unicode?: string; mapping?: string; conflict?: boolean; glyphName?: string; outlineSource?: string; gid?: number }[];
  glyphPositions?: any[];
  editTarget?: any;
}

export interface PdfSoftMaskGroupCommandContext {
  document: ParsedPdfDocument;
  graphicsState: PdfGraphicsState;
  pathState: PdfPathState;
  resourceStack: PdfDictValue[];
  currentResources(): PdfDictValue;
  processContent(content: PdfStreamValue, source?: PdfRefValue, ...options: any[]): void;
  withRenderOps(commands: PdfRenderOpSnapshot[], run: () => void): void;
}

export interface PdfImageEncodingContext {
  objects: Map<string, PdfIndirectObject>;
  colorContext: PdfColorContext;
  decodeStream(stream: PdfStreamValue, options?: { withoutLastFilter?: boolean }): Buffer;
  imageFilters?: (...args: any[]) => any;
  resolve?: (...args: any[]) => any;
  resolveValues?: (...args: any[]) => any;
  resources?: PdfDictValue;
}

export interface PdfTextShowingContext {
  renderOps: PdfRenderOpSnapshot[];
  textItems: PdfTextItemSnapshot[];
  graphicsState: PdfGraphicsState;
  textOperationState: PdfTextOperationState;
  currentFont(): PdfFontDefinition;
  appendType3Glyphs(font: PdfFontDefinition, decoded: PdfDecodedTextRun, options?: unknown): { handled: boolean; painted: boolean };
  addGlyphPathResource(params: PdfGlyphPathResourceRegistration): number;
  traceText?: (...args: any[]) => void;
  observeText?: (...args: any[]) => any;
  textSource: Record<string, any>;
  diagnostics?: (Partial<PdfDisplayDiagnosticSnapshot> & { textOperandIndex?: number; streamReference?: number[]; fontResource?: string | null; byteOffset?: number; sourceHex?: string; glyphName?: string })[];
  pageNumber?: number;
  currentEditTarget?: (...args: any[]) => any;
  textRestriction?: string;
  fontDiagnostics?: boolean;
  ocr?: PdfTextItemSnapshot;
  glyphDetails?: boolean;
  agentReading?: boolean;
  semanticTag?: Record<string, any>;
  editorTextStyle?: Record<string, unknown>;
  textGeometry?: boolean | string;
  inspectGlyphs?: boolean;
  collectTextClip?: (...args: any[]) => void;
  measureInk?: boolean;
  slideObjects?: boolean;
}

export interface PdfTilingPatternCommandContext {
  filePath: string;
  pageNumber: number;
  objects: Map<string, PdfIndirectObject>;
  resources: PdfDictValue;
  renderOps: PdfRenderOpSnapshot[];
  images: Map<string, PdfImageResourceSnapshot>;
  optionalContent: PdfOptionalContentVisibilityContext;
  environmentBonds?: Record<string, any>;
  renderingIntent?: string;
  readContentAst?: (...args: any[]) => any;
  observeContent?: (...args: any[]) => any;
  observeOperation?: (...args: any[]) => any;
  currentCtm?: any;
  patternBaseCtm?: PdfMatrix;
}

export interface PdfType3GlyphContext {
  objects?: Map<string, PdfIndirectObject>;
  renderOps: PdfRenderOpSnapshot[];
  graphicsState: PdfGraphicsState;
  graphicsStack: { length: number };
  resourceStack: PdfDictValue[];
  pathState: PdfPathState;
  textOperationState: PdfTextOperationState;
  processContent(content: PdfStreamValue, source?: PdfRefValue, ...options: any[]): void;
  activeType3Glyphs?: Set<PdfStreamValue>;
}

export interface PdfXObjectContext {
  filePath: string;
  pageNumber: number;
  objects: Map<string, PdfIndirectObject>;
  renderOps: PdfRenderOpSnapshot[];
  images: Map<string, PdfImageResourceSnapshot>;
  graphicsState: PdfGraphicsState;
  resourceStack: PdfDictValue[];
  pathState: PdfPathState;
  optionalContent: PdfOptionalContentVisibilityContext;
  currentResources(): PdfDictValue;
  processContent(content: PdfStreamValue, source?: PdfRefValue, ...options: any[]): void;
  environmentBonds?: Record<string, any>;
  currentImageEditContext?: (...args: any[]) => any;
  nestedImage?: (...args: any[]) => any;
  astSelection?: Record<string, any>;
  streamIndex?: number;
  currentPaintOrder?: (...args: any[]) => any;
  currentImageClips?: (...args: any[]) => any;
  formPaint?: (...args: any[]) => any;
  formInvocation?: (...args: any[]) => any;
  imagePaint?: (...args: any[]) => any;
}

export interface Pdf2ConformanceEntry {
  id: string;
  module: Pdf2ConformanceModule;
  status: Pdf2ConformanceStatus;
  clauses: string[];
  affects: Pdf2ConformanceAffect[];
  diagnostics: string[];
  featureKeys: string[];
  scope: string[];
  references: string[];
}

export type Pdf2ConformanceModule =
  | 'pdf-core'
  | 'pdf-document'
  | 'pdf-content'
  | 'pdf-security'
  | 'pdf-imaging'
  | 'pdf-font'
  | 'pdf-image'
  | 'pdf-render-ops'
  | 'pdf-editor'
  | 'pdf-diagnostics';

export type Pdf2ConformanceStatus = 'supported' | 'partial' | 'planned' | 'unsupported';

export type Pdf2ConformanceAffect = 'parse' | 'render' | 'edit' | 'security' | 'diagnostics';

export interface PdfConformancePageInput {
  pageNumber: number;
  textItems?: unknown[];
  renderOps: PdfRenderOpSnapshot[];
  diagnostics?: PdfDisplayDiagnosticSnapshot[];
}

export interface PdfConformanceInput {
  metadata: Record<string, unknown>;
  pages: PdfConformancePageInput[];
}

export interface PdfDisplayConformanceAnalysis {
  conformance: PdfPreviewConformanceSnapshot;
  pageDiagnostics: Map<number, PdfDisplayDiagnosticSnapshot[]>;
}

export interface PdfPreviewConformanceSnapshot {
  standard: 'ISO 32000-2:2020';
  errata: 'Errata Collection 3';
  mode: 'strict';
  diagnostics: PdfDisplayDiagnosticSnapshot[];
}

export interface PdfDocumentSnapshot {
  format: 'pdf';
  parser: 'native';
  filePath: string;
  version: string;
  pageCount: number;
  pageOffset: number;
  pageLimit: number;
  pageSizes: PdfPageSizeSnapshot[];
  metadata: Record<string, unknown>;
  objectIndex: PdfDocumentObjectIndexSnapshot;
  streamFilters: PdfStreamFilterSnapshot[];
  outline: PdfOutlineItem[];
  attachments: PdfAttachmentSnapshot[];
  formFields: PdfFormFieldSnapshot[];
  acroForm?: PdfAcroFormSnapshot;
  fontResources: PdfFontStructureSnapshot[];
  documentMetadata?: PdfDocumentMetadataSnapshot;
  outputIntents: PdfOutputIntentSnapshot[];
  nameTrees: PdfNameTreeSnapshot[];
  optionalContent?: PdfOptionalContentSnapshot;
  logicalStructure?: PdfLogicalStructureSnapshot;
  security: PdfSecuritySnapshot;
  pages: PdfPageSnapshot[];
  syntax?: any;
  astRevision?: {readonly documentId: string; readonly revision: number};
  pageLabels?: any;
  pageLabelRanges?: ReturnType<typeof import('./document/pdfPageLabelStructure.js').extractPdfPageLabels>['pageLabelRanges'];
  layerVisibility?: any;
  namedDestinations?: ReturnType<typeof import('./document/pdfDestinationStructure.js').extractPdfNamedDestinations>;
  pageLinks?: any;
  annotationIndex?: any;
  annotationTabOrders?: ReturnType<typeof import('./document/pdfAnnotationTabOrder.js').extractPdfAnnotationTabOrders>;
  documentInfo?: ReturnType<typeof import('./document/pdfDocumentInfoStructure.js').extractPdfDocumentInfo>;
  documentLanguage?: string;
  profileDeclarations?: any;
  profileChecks?: ReturnType<typeof import('./document/pdfProfileChecks.js').pdfDeclaredProfileChecks>;
  objectMetadata?: ReturnType<typeof import('./document/pdfMetadataStructure.js').extractPdfObjectMetadata>;
  documentParts?: NonNullable<ReturnType<typeof import('./document/pdfDocumentPartStructure.js').pdfDocumentPartIndex>>['snapshot'];
  catalogResources?: ReturnType<typeof import('./document/pdfCatalogResources.js').extractPdfCatalogResources>;
  viewerPreferences?: ReturnType<typeof import('./document/pdfViewerPreferencesStructure.js').extractPdfViewerPreferences>;
  openDestination?: ReturnType<typeof import('./document/pdfPresentationStructure.js').extractPdfOpenDestination>;
  openAction?: { destination?: Record<string, unknown>; [key: string]: unknown };
  additionalActions?: ReturnType<typeof import('./document/pdfActionStructure.js').pdfStructureAdditionalActionsSnapshot>;
}

export interface PdfPageSizeSnapshot {
  pageNumber: number;
  width: number;
  height: number;
  rotation: number;
}

export type PdfOutlineItem = PdfOutlineItemSnapshot;

export type PdfAttachmentSnapshot = PdfEmbeddedFileSnapshot;

export interface PdfPageSnapshot {
  pageNumber: number;
  width: number;
  height: number;
  rotation: number;
  inheritance: PdfPageInheritanceModel;
  text: string;
  textItems: PdfTextItemSnapshot[];
  images: PdfImageResourceSnapshot[];
  annotations: PdfAnnotationSnapshot[];
  fonts: PdfFontSnapshot[];
  imageCount: number;
  hasText: boolean;
  hasImages: boolean;
  pageKind: 'text' | 'image-heavy' | 'mixed' | 'empty';
  diagnostics: PdfDisplayDiagnosticSnapshot[];
  renderResources: PdfRenderResourcesSnapshot;
  renderOps: PdfRenderOpSnapshot[];
  operations: PdfPageOperationSnapshot[];
  mediaBox?: number[];
  cropBox?: number[];
  bleedBox?: any;
  trimBox?: any;
  artBox?: any;
  userUnit?: any;
  astSelection?: any;
  measurements?: any;
  textBlocks?: any;
  readingOrder?: any;
  colorTarget?: any;
  pathHits?: any;
  formHits?: any;
  markedContent?: any;
}

export interface PdfPreviewSnapshot {
  [field: string]: unknown;
  kind: 'pdf-preview';
  path: string;
  pageCount: number;
  pageOffset: number;
  pageLimit: number;
  pageSizes: PdfPageSizeSnapshot[];
  conformance: PdfPreviewConformanceSnapshot;
  renderResources: PdfRenderResourcesSnapshot;
  pages: PdfPreviewPageSnapshot[];
  pageLabels?: Record<string, any>;
}

export interface PdfPreviewPageSnapshot {
  pageNumber: number;
  width: number;
  height: number;
  textItems: PdfPreviewTextItemSnapshot[];
  images: PdfPreviewImageSnapshot[];
  diagnostics: PdfDisplayDiagnosticSnapshot[];
  renderOps: readonly PdfRenderOpSnapshot[];
  rotation?: number;
}

export interface PdfPreviewTextItemSnapshot extends PdfTextItemSnapshot {
  actualText?: string;
  compoundGlyphRanges?: any;
  sourceCodes?: PdfTextItemSnapshot['sourceCodes'];
  editTarget?: any;
  astSelection?: any;
  source?: string;}

export interface PdfPreviewImageSnapshot {
  resourceId: string;
  name: string;
  x: number;
  y: number;
  width: number;
  height: number;
  intrinsicWidth: number;
  intrinsicHeight: number;
  mimeType: string;
  imageUrl: string;
}

export interface PageAnnotationAppearanceAnalysis extends PdfAnnotationRenderingCapabilitySummary {
  missingAnnotationAppearance: boolean;
  missingWidgetAppearance: boolean;
}

export interface PdfAnnotationRenderingCapabilitySummary {
  hasPageAnnotations: boolean;
  hasFormWidgets: boolean;
}

export interface PdfPageModel {
  userUnit?: number;
  pageNumber: number;
  pageRef: PdfRefValue | null;
  dict: PdfDictValue;
  resources: PdfDictValue;
  mediaBox: number[];
  cropBox: number[];
  rotation: 0 | 90 | 180 | 270;
  inheritance: PdfPageInheritanceModel;
  contents: PdfStreamValue[];
  blank?: boolean;
}

export type PdfExtGStateSupportStatus = 'supported' | 'unsupported';

export interface UnsupportedExtGStateResource {
  name: string;
  objectNumber?: number;
}

export interface PdfImageResourceCapabilitySummary {
  hasImageXObjects: boolean;
}

export interface PdfFormInheritedAttributes {
  name?: string;
  type?: string;
  value?: string | number | boolean;
  defaultValue?: string | number | boolean;
  flags?: number;
  defaultAppearance?: string;
  quadding?: number;
  parentRef?: string;
  signatureValue?: PdfValue;
  signatureDefault?: PdfValue;
  maxLength?: number;
  options?: any;
  selectedIndexes?: number[];
  topIndex?: number;
}

export interface PdfPageAnnotationContext {
  pageNumber: number;
  pageRef: PdfRefValue;
}

export interface PdfAnnotationAppearanceDocumentContext {
  objects: Map<string, PdfIndirectObject>;
  catalog: PdfDictValue;
}

export interface PdfAnnotationSnapshotContext {
  fallbackIdIndex: number;
  pageNumber?: number;
  pageRef?: PdfRefValue | null;
  page?: any;
}

export interface PdfDocumentParseOptions extends PdfSecurityOptions {
  parseBudget?: any;
  strictSyntax?: boolean;
  externalXrefFiles?: any;
  parseLimits?: Record<string, number>;
}

export interface PdfSecurityOptions {
  password?: string;
  recipient?: any;
  originalBytes?: Uint8Array;
  environmentBonds?: Record<string, any>;
  attachedMacCoverage?: (...args: any[]) => any;
}

export interface PdfDocumentHeader {
  version: string;
  span?: Record<string, any>;
}

export interface PdfCrossReference {
  trailer: PdfDictValue;
  sections: PdfXrefSection[];
  revisions: PdfXrefRevision[];
  entries: Map<string, PdfXrefEntry>;
  repairs?: any[];
  ending?: Record<string, any>;
}

export interface PdfXrefSection {
  kind: PdfXrefSectionKind;
  source: PdfXrefSectionSource;
  startOffset: number;
  trailer: PdfDictValue;
  entries: Map<string, PdfRawXrefEntry>;
  duplicateKeys?: any;
  externalFile?: string;
}

export type PdfRawXrefEntry =
  | { kind: 'unknown'; objectNumber: number; generationNumber: 0; type: number; [key: string]: unknown }
  | { kind: 'free'; objectNumber: number; generationNumber: number; nextFreeObjectNumber: number }
  | { kind: 'in-use'; objectNumber: number; generationNumber: number; offset: number }
  | { kind: 'compressed'; objectNumber: number; generationNumber: 0; objectStreamNumber: number; objectStreamIndex: number };

export interface PdfXrefRevision {
  index: number;
  startOffset: number;
  previousOffset: number | null;
  trailer: PdfDictValue;
  sections: PdfXrefSection[];
  entryKeys: string[];
  linearized?: boolean;
}

export type PdfXrefEntry = PdfRawXrefEntry & { source: PdfXrefEntrySource };

export interface PdfXrefEntrySource {
  revisionIndex: number;
  sectionIndex: number;
  sectionStartOffset: number;
  sectionKind: PdfXrefSectionKind;
  sectionSource: PdfXrefSectionSource;
}

export interface PdfNameTreeTraversal {
  rootRef?: string;
  nodes: PdfNameTreeNodeSnapshot[];
  entries: PdfNameTreeTraversalEntry[];
  diagnostics?: any[];
}

export interface PdfNameTreeTraversalEntry {
  name: string;
  value: PdfValue;
  sourceNodeRef?: string;
  sourceNodeLimits?: [string, string];
  indexInNode: number;
  depth: number;
}

export interface PdfResolvedFontDict {
  dict: PdfDictValue;
  ref: PdfRefValue | null;
}

export type PdfCompressedXrefEntry = Extract<PdfXrefEntry, { kind: 'compressed' }>;

export interface PdfObjectStreamHeaderEntry { objectNumber: number; offset: number }

export type PdfPageKind = 'text' | 'image-heavy' | 'mixed' | 'empty';

export interface PdfPageTextItemLike {
  text: string;
  y: number;
  height: number;
  layoutBreak?: any;
  readingLine?: any;
  spaceBefore?: any;
}

export interface ParsedPdfFontResourceId {
  objectNumber: number;
  generationNumber: number;
}

export interface ParsedPdfImageResourceId {
  objectNumber: number;
  generationNumber: number;
  pageNumber: number;
  name: string;
}

export interface PdfStandardDecryptor {
  fileKey: Buffer;
  encryptMetadata: boolean;
  stringMethod: PdfStandardCryptMethod;
  streamMethod: PdfStandardCryptMethod;
  embeddedFileMethod: PdfStandardCryptMethod;
  resolve?: (...args: any[]) => any;
  methodForFilter?: (...args: any[]) => any;
  cryptography?: typeof import('node:crypto');
}

export type PdfStandardCryptMethod = 'Identity' | 'RC4' | 'AESV2' | 'AESV3' | 'AESV4' | 'Unsupported';

export interface PdfStandardAes256AuthenticationResult {
  fileKey: Buffer;
  authenticatedAs: 'user' | 'owner';
}

export interface PdfStandardAuthenticationResult {
  fileKey: Buffer;
  authenticatedAs: 'user' | 'owner';
}

type PdfEditorCommandKind =
  | 'pdf.addAttachment' | 'pdf.addCaretAnnotation' | 'pdf.addEmbeddedMedia'
  | 'pdf.addFileAttachmentAnnotation' | 'pdf.addFormField' | 'pdf.addFreeTextAnnotation'
  | 'pdf.addImage' | 'pdf.addImageWatermark' | 'pdf.addInkAnnotation'
  | 'pdf.addLinkAnnotation' | 'pdf.addNamedDestination' | 'pdf.addOutlineItem'
  | 'pdf.addPopupAnnotation' | 'pdf.addRedactAnnotation' | 'pdf.addReplyAnnotation'
  | 'pdf.addReusableForm' | 'pdf.addShapeAnnotation' | 'pdf.addStampAnnotation'
  | 'pdf.addTextMarkupAnnotation' | 'pdf.addVectorShape' | 'pdf.appendText'
  | 'pdf.applyOptionalContentConfiguration' | 'pdf.clearTextStyle' | 'pdf.deleteAnnotation'
  | 'pdf.deleteAttachment' | 'pdf.deleteFormInstance' | 'pdf.deleteImage'
  | 'pdf.deleteNamedDestination' | 'pdf.deleteOutlineItem' | 'pdf.deletePage'
  | 'pdf.deletePageLabelRange' | 'pdf.deleteVectorPath' | 'pdf.detachFormInstance'
  | 'pdf.duplicateFormField' | 'pdf.duplicatePage' | 'pdf.editOcrBlock'
  | 'pdf.executeFormAction' | 'pdf.groupVectorShapes' | 'pdf.importAnnotations'
  | 'pdf.importFormData' | 'pdf.importPages' | 'pdf.insertBlankPage'
  | 'pdf.keepPages' | 'pdf.moveAnnotation' | 'pdf.moveOutlineItem'
  | 'pdf.movePage' | 'pdf.moveVectorShape' | 'pdf.orderVectorShape'
  | 'pdf.placeReusableForm' | 'pdf.reflowTextBlock' | 'pdf.removePageDecoration'
  | 'pdf.removePageWatermark' | 'pdf.replaceImage' | 'pdf.replaceImageDefinition'
  | 'pdf.replaceImageOccurrence' | 'pdf.replaceText' | 'pdf.replaceTextWithFont'
  | 'pdf.resetForm' | 'pdf.restoreObjectGraph' | 'pdf.setAnnotationFlags'
  | 'pdf.setAnnotationState' | 'pdf.setAttachmentCollectionValues' | 'pdf.setAttachmentThumbnail'
  | 'pdf.setCatalogMetadata' | 'pdf.setClassic3dNodeVisibility' | 'pdf.setClassic3dPlacement'
  | 'pdf.setCollectionFolderThumbnail' | 'pdf.setCollectionFolderValues' | 'pdf.setDocumentPartRanges'
  | 'pdf.setFormAction' | 'pdf.setFormFieldValue' | 'pdf.setFormInstanceFill'
  | 'pdf.setImageCrop' | 'pdf.setImageOpacity' | 'pdf.setImagePlacement'
  | 'pdf.setLegacyProcessCurve' | 'pdf.setModelAnimationSpeed' | 'pdf.setModelMeasurementCaption'
  | 'pdf.setOpenView' | 'pdf.setOptionalContentBaseState' | 'pdf.setOptionalContentGroupLocked'
  | 'pdf.setOptionalContentGroupVisibility' | 'pdf.setOutlineItemOpen' | 'pdf.setPageBackground'
  | 'pdf.setPageGeometry' | 'pdf.setPageLabelRange' | 'pdf.setPagePresentation'
  | 'pdf.setPageTabOrder' | 'pdf.setProcessScreenOrigin' | 'pdf.setRequirementPenalty'
  | 'pdf.setRichMediaInitialView' | 'pdf.setSignatureAppearance' | 'pdf.setStructureElement'
  | 'pdf.setStructureOrder' | 'pdf.setStructureTableHeaders' | 'pdf.setTextBlockGeometry'
  | 'pdf.setTextStyle' | 'pdf.setVectorOutline' | 'pdf.setVectorVertices'
  | 'pdf.setViewerPreferences' | 'pdf.stitchPages' | 'pdf.tagContent'
  | 'pdf.transformFormInstance' | 'pdf.transformPageContent' | 'pdf.transformVectorShape'
  | 'pdf.ungroupVectorShapes' | 'pdf.updateAnnotationReviewMetadata' | 'pdf.updateAttachment'
  | 'pdf.updateCaretAnnotation' | 'pdf.updateFileAttachmentAnnotation' | 'pdf.updateFormField'
  | 'pdf.updateFreeTextAnnotation' | 'pdf.updateInkAnnotation' | 'pdf.updateLinkAnnotation'
  | 'pdf.updateNamedDestination' | 'pdf.updateOutlineItem' | 'pdf.updatePopupAnnotation'
  | 'pdf.updateRedactAnnotation' | 'pdf.updateShapeAnnotation' | 'pdf.updateStampAnnotation'
  | 'pdf.updateTextAnnotation' | 'pdf.updateTextMarkupAnnotation' | 'pdf.useDefaultProcessScreen'
  | 'pdf.writeContentsPage' | 'pdf.writeOcrEditableBlocks' | 'pdf.writeOcrTextLayer';

interface PdfEditorInputs {
  'pdf.setAttachmentCollectionValues': Parameters<typeof import('./editing/pdfAttachmentPresentationEditing.js').planPdfAttachmentCollectionValues>[1];
  'pdf.setAttachmentThumbnail': Parameters<typeof import('./editing/pdfAttachmentPresentationEditing.js').planPdfAttachmentThumbnail>[1];
  'pdf.setCollectionFolderValues': Parameters<typeof import('./editing/pdfAttachmentPresentationEditing.js').planPdfCollectionFolderValues>[1];
  'pdf.setCollectionFolderThumbnail': Parameters<typeof import('./editing/pdfAttachmentPresentationEditing.js').planPdfCollectionFolderThumbnail>[1];
  'pdf.setRequirementPenalty': Parameters<typeof import('./editing/pdfRequirementEditing.js').planPdfRequirementPenalty>[1];
  'pdf.setModelMeasurementCaption': Parameters<typeof import('./editing/pdfModelMeasurementEditing.js').planPdfModelMeasurementCaption>[1];
  'pdf.setModelAnimationSpeed': Parameters<typeof import('./editing/pdfModelAnimationEditing.js').planPdfModelAnimationSpeed>[1];
  'pdf.setRichMediaInitialView': Parameters<typeof import('./editing/pdfRichMediaViewEditing.js').planPdfRichMediaInitialView>[1];
  'pdf.setClassic3dPlacement': Parameters<typeof import('./editing/pdfRichMediaViewEditing.js').planPdfClassic3dPlacement>[1];
  'pdf.setClassic3dNodeVisibility': Parameters<typeof import('./editing/pdfRichMediaViewEditing.js').planPdfClassic3dNodeVisibility>[1];
  'pdf.importPages': Parameters<typeof import('./editing/pdfPageImport.js').planPdfPageImport>[1];
  'pdf.setTextBlockGeometry': Parameters<typeof import('./editing/pdfTextBlockGeometry.js').validatePdfTextBlockGeometry>[0];
  'pdf.setSignatureAppearance': Parameters<typeof import('./editing/pdfSignatureAppearance.js').pdfSignatureAppearancePlan>[1];
  'pdf.transformPageContent': Parameters<typeof import('./editing/pdfPageContentTransform.js').validatePdfContentTransform>[0];
  'pdf.addVectorShape': Parameters<typeof import('./editing/pdfPageVectorEditing.js').validatePdfVectorShape>[0];
  'pdf.appendText': Parameters<typeof import('./editing/pdfPageDecorations.js').validatePdfDecoration>[0];
}
type PdfEditorCommand = {
  [K in PdfEditorCommandKind]: { readonly kind: K; readonly [field: string]: any }
    & (K extends keyof PdfEditorInputs ? PdfEditorInputs[K] : {})
}[PdfEditorCommandKind];

export type Pdf2DocumentEditCommand =
  | PdfEditorCommand
  | Readonly<{
      readonly kind: 'pdf.setMetadata';
      readonly values: Readonly<Record<string, string | null>>;
    }>
  | Readonly<{
      readonly kind: 'pdf.addTextAnnotation';
      readonly pageNumber: number;
      readonly x: number;
      readonly y: number;
      readonly width: number;
      readonly height: number;
      readonly text: string;
    }>;

export interface PdfDocumentMutation {
  objects: Array<{
    ref: PdfRefValue;
    value: PdfValue;
  }>;
  trailerEntries?: Record<string, PdfValue>;
}

export interface PdfFilterDict {
  kind?: 'dict';
  entries: Record<string, unknown>;
}

export interface PdfStreamDecodeResult {
  data: Buffer;
  appliedFilters: string[];
  unsupportedFilters: string[];
}

export interface PdfPredictorDict {
  entries: Record<string, unknown>;
}

export interface PdfCffCharset {
  glyphNames: string[];
  cidToGlyph: Map<number, number>;
}

export interface ParsedPdfCffFont {
  glyphNames: string[];
  cidToGlyph: Map<number, number>;
  charStrings: Buffer[];
  globalSubrs: Buffer[];
  privateData: PdfCffPrivateData;
  fdLocalSubrs: Buffer[][];
  fdSelect: number[];
  postScriptName?: string;
  collection?: any;
}

export interface PdfCffPrivateData {
  defaultWidthX: number;
  nominalWidthX: number;
  localSubrs: Buffer[];
}

export interface PdfCffIndex {
  objects: Buffer[];
  endOffset: number;
}

export interface PdfCffDictEntry {
  operator: string;
  operands: number[];
}

export interface PdfCffInfo {
  glyphNames: string[];
  glyphCount: number;
}

export interface PdfEncodingMaps {
  unicode: Map<number, string>;
  glyphNames: Map<number, string>;
}

export interface PdfFontFileStream {
  stream: PdfStreamValue;
  mimeType: string;
  format: 'truetype' | 'opentype' | 'type1';
  sourceKind: 'FontFile' | 'FontFile2' | 'FontFile3';
}

export interface PdfPredefinedCMapCharacter {
  code: number;
  codeBytes: number[];
  consumed: number;
  text: string;
}

export interface PdfSystemFontCandidate {
  name: string;
  path: string;
  source: PdfSystemFontSource;
  packaged?: boolean;
}

export interface PdfSystemFontMatch {
  requestedName: string;
  substituteName: string;
  source: PdfSystemFontSource;
  path: string;
  trueTypeFont: PdfTrueTypeFont | null;
  cffFont: PdfCffFont | null;
  sha256?: string;
  packaged?: boolean;
}

export type PdfGlyphContours = PdfGlyphPoint[][];

export interface PdfGlyphPoint {
  x: number;
  y: number;
  onCurve: boolean;
}

export interface PdfSfntTable {
  offset: number;
  length: number;
}

export type PdfFunctionDict = PdfDictValue;

export interface PdfFunctionComponentStop {
  offset: number;
  components: number[];
}

export interface PdfPageGeometryInput {
  userUnit?: number;
  cropBox: readonly number[];
  rotation?: number;
}

export interface PdfMeshReadContext {
  bitsPerCoordinate: number;
  bitsPerComponent: number;
  componentCount: number;
  decode: number[];
  colorSpace: PdfImageColorSpace;
  colorContext: PdfColorContext;
  functionValue: PdfValue | undefined;
}

export type PdfMeshPoint = [number, number];

export type PdfMeshColor = [number, number, number];

export interface PdfMeshVertex {
  point: PdfMeshPoint;
  color: PdfMeshColor;
}

export type PdfPatchMeshType = 6 | 7;

export interface PdfPatchMeshPatch {
  points: PdfMeshPoint[];
  colors: [PdfMeshColor, PdfMeshColor, PdfMeshColor, PdfMeshColor];
}

export interface PdfPatternContext {
  resolveValue(value: unknown): unknown;
}

export type PdfPatternDict = PdfDictValue;

export interface PdfTilingPatternMetadata {
  patternType: 1;
  paintType: 1 | 2;
  tilingType: 1 | 2 | 3;
  bbox: [number, number, number, number];
  xStep: number;
  yStep: number;
  matrix: [number, number, number, number, number, number];
  resources: PdfPatternDict | null;
  stream: PdfPatternStream;
}

export type PdfPatternStream = PdfStreamValue;

export interface PdfUnsupportedPatternOrShadingResource {
  kind: 'Pattern' | 'Shading';
  name: string;
  objectNumber?: number;
}

export interface PdfResolvedImagePixels extends PdfImagePixelInfo {
  data: Buffer;
  jpx?: Record<string, any>;
  alphaChannel?: any;
  components?: number;
  channelDefinition?: Record<string, any>;
  maskMode?: any;
  componentDepths?: number[];
}

export interface PdfImagePixelInfo {
  width: number;
  height: number;
  bitsPerComponent: number;
  colorSpace: PdfImageColorSpace;
}

export interface PdfDecodedImagePixels {
  width: number;
  height: number;
  rgba: Buffer;
}

export interface PdfImageDimensions {
  width: number;
  height: number;
  bitsPerComponent: number;
}

export interface PdfImageContext {
  decodeStream(stream: PdfImageStream): Buffer;
  resolve?: (...args: any[]) => any;
  resolveValues?: (...args: any[]) => any;
}

export type PdfImageStream = PdfStreamValue;

export interface PdfImageMaskSnapshot {
  width: number;
  height: number;
  opaqueBit: 0 | 1;
  data: Buffer;
  softMask?: any;
}

export interface ReadPdfOptions {
  pageOffset?: number;
  pageLimit?: number;
  password?: string;
  printBox?: 'cropBox' | 'mediaBox' | 'bleedBox' | 'trimBox' | 'artBox';
  layers?: Record<string, any>;
  textHitGeometry?: boolean;
  textGeometry?: string | boolean;
  slideObjects?: boolean;
  environmentBonds?: Record<string, any>;
}

export interface PdfPreviewDocumentSource {
  readonly filePath: string;
  createPreviewSnapshot(
    imageUrlBuilder: (filePath: string, resourceId: string) => string,
    options?: ReadPdfOptions,
    renderResourceVersion?: number,
  ): Promise<PdfPreviewSnapshot>;
  readFontResourceBuffer(resourceId: string): Promise<PdfFontResourceBuffer>;
  readImageResourceBuffer(resourceId: string): Promise<PdfImageResourceBuffer>;
  document?: Record<string, any>;
}

export interface PdfFontResourceBuffer {
  mimeType: string;
  format: 'truetype' | 'opentype' | 'type1';
  buffer: Buffer;
  source: {
    kind: 'pdf-font-resource';
    pdfFilePath: string;
    resourceId: string;
    displayName: string;
  };
}

export interface PdfImageResourceBuffer {
  mimeType: string;
  buffer: Buffer;
  source: {
    kind: 'pdf-image-resource';
    pdfFilePath: string;
    resourceId: string;
    pageNumber: number;
    name: string;
  };
}

export interface PdfEditParameters {
  readonly [field: string]: any;
}

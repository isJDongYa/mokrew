import type { PdfAnnotationInputs } from './editing/pdfAnnotationCommands.js';
import type {
  ParsedPdfPage, PdfIndirectObjectSource, PdfObjectReferenceIndex, PdfPageInheritanceModel,
  PdfXrefEntry,
} from '@mokrew/document/pdf/syntax/pdfValues';
export type {
  ParsedPdfPage, PdfCompressedObjectSource, PdfCrossReference, PdfDocumentHeader,
  PdfDocumentMutation, PdfInUseObjectSource, PdfIndirectObjectSource, PdfObjectReference,
  PdfObjectReferenceIndex, PdfObjectSourceBase, PdfPageInheritanceModel,
  PdfPageInheritedAttributeName, PdfPageInheritedAttributeSource, PdfPageModel, PdfRawXrefEntry,
  PdfXrefEntry, PdfXrefEntrySource, PdfXrefRevision, PdfXrefSection, PdfXrefSectionKind,
  PdfXrefSectionSource,
} from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
export interface PdfFileSystem {
  existsSync(path: string): boolean;
  readFileSync(path: string): Buffer;
}

interface PdfProcess {
  environment(names: string[]): { ECHO_PDF_SYSTEM_FONT_PATHS?: string };
}

export interface PdfManagedColor { space: PdfPaintingColorSpace; components: number[] }
export interface PdfEnvironment {
  requireById(id: string): PdfFileSystem | PdfProcess | typeof import('node:crypto') | undefined;
  pdfColorHost?: PdfEnvironment | null;
  pdfColorFallback?: ReturnType<typeof import('./content/pdfColorFallbacks.js').pdfColorFallbacks>['note'];
  pdfInkProof?: ReturnType<typeof import('../../overprint-proof.js').pdfOverprintProof>['brush'];
  pdfProofSpace?: ReturnType<typeof import('./document/pdfProofProfile.js').selectPdfProofProfile>['proofSpace'];
}

export type PdfAstSelection = { continued?: boolean; nodeId: string; documentId?: string; revision?: number };

export interface PdfOperation {
  readonly operation?: string;
  readonly pageNumber?: number;
  readonly [property: string]: any;
}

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
  environmentBonds?: PdfEnvironment;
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
  channelDefinition?: { alpha: number; colors: number[] };
  componentDepths?: number[];
}

export interface PdfColorContext extends PdfFunctionContext {
  resolveValue(value: PdfValue | undefined): PdfValue | undefined;
  decodeStream(stream: PdfColorStream): Buffer;
  evaluateFunction(value: PdfValue | undefined, inputs: number[]): number[] | null;
  environmentBonds?: PdfEnvironment;
  renderingIntent?: string;
  proofSpace?: PdfImageColorSpace;
}

export interface PdfFunctionContext {
  resolveValue(value: PdfValue | undefined): PdfValue | undefined;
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
  | { kind: 'ICCBased'; components: number; range: number[]; alternate: PdfImageColorSpace;
      profile?: {version: string; colorSpace: string; connectionSpace: string; renderingIntent: number; byteLength: number};
      transform?: (values: number[], intent: string) => number[] | null;
      fallbackReason?: string }
  | { kind: 'Indexed'; base: Exclude<PdfImageColorSpace['kind'], 'Indexed'>; baseSpace: PdfImageColorSpace; baseComponents: number; baseRange: number[]; highValue: number; lookup: Buffer };

export type PdfDeviceColorSpaceName = 'DeviceRGB' | 'DeviceGray' | 'DeviceCMYK';

export type PdfPaintingColorSpace =
  | PdfImageColorSpace
  | { kind: 'Pattern'; base: PdfImageColorSpace | null }
  | { kind: 'Separation'; colorantName?: string; alternate: PdfImageColorSpace | null; tintTransform: PdfValue | undefined }
  | { kind: 'DeviceN'; attributes?: PdfValue; colorantNames: string[]; alternate: PdfImageColorSpace | null; tintTransform: PdfValue | undefined };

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
  processContent(content: PdfStreamValue | string, source?: PdfRefValue, scope?: PdfResourceScope, resourceRef?: PdfRefValue, invocation?: PdfFormInvocation, glyphWidth?: number): void;
  hideReview?: boolean;
  comments?: boolean;
  forms?: boolean;
  usage?: string;
  optionalContent?: PdfOptionalContentVisibilityContext;
  annotationAppearance?: { id:string; phase:string };
  environmentBonds?: PdfEnvironment;
}

export interface ParsedPdfDocument {
  version: string | null;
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
  querySignal?: Pick<AbortSignal, 'throwIfAborted'>;
  readContentStreamAst?: (stream:PdfStreamValue, reference:PdfRefValue | undefined, depth:number) => import('./document/pdfDocumentContentAst.js').ContentAst;
  astRevision?: {readonly documentId: string; readonly revision: number};
  environmentBonds?: PdfEnvironment;
  fontDiagnostics?: boolean;
  glyphDetails?: boolean;
  inspectGlyphs?: boolean;
  slideObjects?: boolean;
  measureInk?: boolean;
  astPages?: import('./document/pdfDocumentAst.js').PdfDocumentAst['pages'];
  model?: import('./document/pdfDocumentModel.js').PdfDocumentModel;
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
  syntax?: ReturnType<typeof import('./document/pdfDocumentHeader.js').extractPdfSyntax>;
  profileDeclarations?: { family: string; label?: string; source: string }[];
  pageLabels?: ReturnType<typeof import('./document/pdfPageLabelStructure.js').extractPdfPageLabels>['pageLabels'];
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
  referenceCycles?: ReturnType<typeof import('@mokrew/document/pdf/document/pdfObjectGraph').inspectPdfReferenceCycles>;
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
  pageRef?: string;
  structureDestination?: {pageRef?: string};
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
  popupPresentation?: { contents?: string; title?: string; color: number[] | null; modifiedAt?: string; language?: string };
  specialized?: ReturnType<typeof import('./document/pdfSpecialAnnotationStructure.js').snapshotPdfSpecialAnnotation>;
  priorAction?: { type: string; [key: string]: unknown };
  externalData?: ReturnType<typeof import('./document/pdfAnnotationSemantics.js').pdfMarkupData>;
  modelMarkup?: Record<string, unknown>;
  reviewDate?: ReturnType<typeof import('./syntax/pdfDate.js').describePdfDate>;
  createdAt?: string;
  screenVisible?: boolean;
  measurementScale?: ReturnType<typeof import('./document/pdfAnnotationMeasurement.js').readPdfMeasurementDefinition>;
  borderDash?: number[];
  fillOpacity?: number;
  caretSymbol?: string;
  overlayText?: string;
  repeatOverlayText?: boolean;
  defaultAppearance?: string;
  defaultStyle?: string;
  callout?: number[];
  calloutEnding?: string;
  calloutBox?: number[];
  padding?: number[];
  intent?: string;
  richText?: string;
  justification?: number;
  inkList?: (number[] | null)[];
  path?: number[][];
  linePoints?: number[];
  caption?: {position: string; offset: number[]};
  vertices?: number[];
  lineEndings?: (string)[];
  measurement?: ReturnType<typeof import('./document/pdfAnnotationMeasurement.js').readPdfAnnotationMeasurement>;
  interiorColor?: number[];
  state?: string;
  stateModel?: string;
  fileAttachment?: ReturnType<typeof import('./document/pdfAttachmentStructure.js').extractPdfFileAttachmentAnnotation>;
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
  next?: string[];
  linkedActions?: Array<{id: string; action?: PdfActionSnapshot; next: string[]}>;
  uri?: string;
  script?: string;
  fieldsSpecified?: boolean;
  fieldNames?: string[];
  fieldRefs?: string[];
  exclude?: boolean;
  destination?: PdfDestinationSnapshot;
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
  iconFit?: ReturnType<typeof import('./document/pdfAnnotationAppearanceDetails.js').extractPdfAnnotationIconFit>;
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

export type PdfFormScalar = string | number | boolean;
export type PdfFormValue = PdfFormScalar | PdfFormScalar[];

export interface PdfFormFieldSnapshot {
  id: string;
  ref?: string;
  parentRef?: string;
  childRefs: string[];
  name?: string;
  partialName?: string;
  alternateName?: string;
  mappingName?: string;
  type?: string;
  value?: PdfFormValue;
  defaultValue?: PdfFormValue;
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
  inheritedValue?: PdfFormValue;
  appearanceFont?: string;
  dateFormat?: import('./document/pdfStandardFormRules.js').PdfDateFormat;
  numberRule?: ReturnType<typeof import('./document/pdfStandardFormRules.js').pdfStandardNumberRule>;
  signatureRef?: string;
  defaultSignatureRef?: string;
  signatureStatus?: string;
  signatureLock?: { signed: boolean; permissions?: number; action: string | null; fieldNames: string[] };
  calculation?: import('./document/pdfStandardFormRules.js').CalculationInfo;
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
  xfa?: ReturnType<typeof import('./document/pdfLegacyXfa.js').snapshotPdfLegacyXfa>;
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
  subset?: {prefix?: string; baseName?: string};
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
  pageNumber?: number;
  externalProfile?: {
    ref?: string; checksum?: string; iccVersion?: string; colorSpace?: string; name?: string; urls: string[];
  };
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
  colorSpace?: string;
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
  namespaces?: ReturnType<typeof import('./document/pdfLogicalStructure.js').extractNamespaceDefinitions>;
  suspects?: boolean;
  pronunciationLexicons?: ({ref?: string; filename?: string} | undefined)[];
  unlinkedElements?: {orphanedRefs: (string | undefined)[]; unlinkedRefs: (string | undefined)[]};
}

export interface PdfStructureClassMapEntrySnapshot {
  className: string;
  valueType: string;
  attributes?: PdfStructureAttributeSnapshot[];
}

export type PdfStructureValue = PdfValue | undefined | {ref?:string} | PdfStructureValue[] | { [name:string]:PdfStructureValue };

export interface PdfStructureAttributeSnapshot {
  ref?: string;
  owner?: string;
  revision?: number;
  keys: string[];
  valueTypes: Record<string, string>;
  values: Record<string,PdfStructureValue>;
  resolvedValues?:Record<string,PdfStructureValue>;
  namespace?:PdfStructureNamespaceSnapshot;
}

export interface PdfStructureElementSnapshot {
  treeParentId?:string;
  mismatchedParent?: boolean;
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
  effectiveRole?:ReturnType<typeof import('./document/pdfLogicalStructure.js').effectiveRole>;
  effectiveAttributes?:import('./document/pdfEffectiveAttributes.js').Effective[];
  noteType?: string;
}

export interface PdfStructureNamespaceSnapshot {
  standard?:string;
  ref?: string;
  name?: string;
}

export type PdfStructureKidSnapshot =
  | { kind: "unresolved"; ref?: string }
  | { kind: 'element'; ref?: string; type?: string }
  | { kind: 'marked-content'; mcid: number; pageRef?: string; streamRef?:string }
  | { kind: 'mcid'; mcid: number; pageRef?:string; streamRef?:string }
  | { kind: 'object'; ref?: string; pageRef?: string };

export interface PdfParentTreeSnapshot {
  entries: PdfParentTreeEntrySnapshot[];
}

export interface PdfParentTreeEntrySnapshot {
  slots?:(string|null)[];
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
    patternPaint?: { ctm?:PdfMatrix; alpha?:number; background?: [number, number, number]; matrix?: [number, number, number, number, number, number] };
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
  strokeColorIssue?: import('./content/pdfColorFallbacks.js').ColorFallbackEvent;
  fillColorIssue?: import('./content/pdfColorFallbacks.js').ColorFallbackEvent;
  strokeManagedColor?: PdfManagedColor;
  fillManagedColor?: PdfManagedColor;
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
  environmentBonds?: PdfEnvironment;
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
  nodes: readonly PdfContentAstNode[];
  opaque?: boolean;
  diagnostics?: readonly {code: string; message: string; severity: PdfDisplayDiagnosticSeverity; operator?:string; sourceSpan?: PdfContentSourceSpan}[];
  trailingOperandCount: number;
  trailingSpan?: PdfContentSourceSpan;
  trailingOperands?: readonly PdfValue[];
  compatibilityDepth: number;
}

export interface PdfContentAstNode {
  kind: 'operator';
  operator: string;
  operands: readonly PdfValue[];
  inlineImage?: PdfInlineImageOperation;
  category: PdfContentOperatorCategory;
  supported: boolean;
  sourceSpan: PdfContentSourceSpan;
  operandSources?: readonly {streamIndex:number; ref?:PdfRefValue; sourceSpan:PdfContentSourceSpan; count:number}[];
  fragments?: readonly {streamIndex:number; ref:PdfRefValue; sourceSpan:PdfContentSourceSpan}[];
  operandError?: string;
  ignoredInCompatibility?: boolean;
  meta?: { nodeId: string };
}

export interface PdfInlineImageOperation {
  dict: PdfDictValue;
  data: Buffer;
  spans: Record<string, {start: number; end: number}>;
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
  operands: import('./content/pdfOperatorHelpers.js').PdfSerializedOperand[];
  category: string;
  supported: boolean;
  sourceSpan: {
    start: number;
    end: number;
  };
  markedContent?: NonNullable<ReturnType<typeof import('./content/pdfContentOperationSnapshot.js').snapshotMarkedContent>> & {
    initialStyle?: {fillColor?:number[]; horizontal?:number; vertical?:number};
  };
  scope?: {pageNumber:number; resources:PdfResourceScope[]; contentReference?:[number,number]};
  operandSources?:PdfContentAstNode['operandSources'];
  fragments?:PdfContentAstNode['fragments'];
  operandError?:string;
  inlineImage?:{dictionaryKeys:string[];dataLength:number;spans:PdfInlineImageOperation['spans']};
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
  fontReference?: PdfRefValue;
}

export interface PdfExtGStateContext {
  renderOps: PdfRenderOpSnapshot[];
  state: PdfGraphicsState;
  textOperationState: PdfTextOperationState;
  objects: Map<string, PdfIndirectObject>;
  resources: PdfDictValue;
  resolveSoftMaskGroupCommands(stream: PdfStreamValue): PdfRenderOpSnapshot[];
  environmentBonds?: PdfEnvironment;
}

export interface PdfOutlineGlyphPaintingParams extends PdfGlyphPaintingParams {
  outline(glyph: PdfDecodedGlyph): { path: PdfGlyphPathCommand[]; source: PdfOutlineGlyphSource; sourceKey: string; glyphIndex: number } | null;
  traceOutline?: PdfOutlineTrace;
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
  traceOutline?: PdfOutlineTrace;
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
  standardOutline?: boolean;
  type1Font?: ReturnType<typeof import('./font/pdfEmbeddedFonts.js').type1FontForDefinition>;
  matchedFamily?: string;
  fingerprint?: () => string | undefined;
  program?: {issue?: string; slot: string; sourceRef?: number[]; format?: string};
  ascent?: number;
  descent?: number;
  markupBounds?: number[];
  writingMode?: number;
  verticalCodes?: Map<string, number[] | null>;
  shaped?: boolean;
  verticalDefault: [number,number];
  cidVerticalMetrics: Map<number, [number, number, number]>;
  symbolic?: boolean;
  hasEncoding?: boolean;
  cidCollection?: {registry: PdfValue | undefined; ordering: PdfValue | undefined};
  cidCmap?: import('./font/pdfCidCmap.js').CidCmap | null;
  cidUnicode?: (cid: number) => string | undefined;
}

export interface PdfToUnicodeMap {
  entries: Map<string, string>;
  maxCodeBytes: number;
  spaces: {bytes:number; min:number; max:number}[];
  get(source: string): string | undefined;
  conflict(source: string): boolean;
  rangeLengths: number[];
  rangeSources(value: string): string[];
}

export interface PdfTrueTypeFont {
  unitsPerEm: number;
  glyphIndexForCodePoint(codePoint: number): number | null;
  glyphPath(glyphIndex: number): PdfTrueTypePathCommand[] | null;
  advanceWidth?: (glyphIndex: number) => number | null;
  glyphIndexForEncodedCode?: (code: number) => number | null;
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
  glyphIndexForCodePoint?: (code: number) => number | null;
  advanceWidth?: (glyphIndex: number) => number | null;
  lookupCollectionCid?: (cid: number) => number | null;
  collection?: {registry?: string; ordering?: string; supplement?: number} | null;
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
  origin?: [number,number];
  type1Index?: number | null;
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
  strokeColorIssue?: import('./content/pdfColorFallbacks.js').ColorFallbackEvent;
  fillColorIssue?: import('./content/pdfColorFallbacks.js').ColorFallbackEvent;
  strokeManagedColor?: PdfManagedColor;
  fillManagedColor?: PdfManagedColor;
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

export type PdfImageEdit = NonNullable<ReturnType<typeof import('./content/pdfImageCommands.js').pdfImageEditContext>>;

export interface PdfResourceScope {
  kind: 'annotation-appearance' | 'generated-annotation-appearance' | 'soft-mask' | 'tiling-pattern' | 'form' | 'type3-glyph';
  objectNumber?: number;
  generationNumber?: number;
  ownsResources?: boolean;
  name?: string;
}
export type PdfContentOwner = Pick<PdfRefValue, 'objectNumber' | 'generationNumber'>;
export interface PdfStreamLocation {
  streamObjectNumber: number;
  streamGenerationNumber: number;
  operatorIndex: number;
}
export interface PdfFormEdge extends PdfStreamLocation, PdfAstSelection {
  streamIndex: number;
  start: number;
  end: number;
  formName: string;
  formObjectNumber: number;
  formGenerationNumber: number;
  bbox: number[];
  matrix: number[];
}
export interface PdfFormInvocation {
  edge: PdfFormEdge;
  clip: PdfHitClip;
  safe: boolean;
  unsafeClip?: boolean;
  localText?: boolean;
}
export interface PdfNestedImagePath {
  calls: PdfFormEdge[];
  leaf: PdfStreamLocation & {nodeId: string; imageObjectNumber: number; imageGenerationNumber: number; imageName: string};
}
export interface PdfNestedImage {
  formPath: PdfNestedImagePath;
  replacementTarget?: PdfFormEdge & {nested: PdfNestedImagePath};
}
export interface PdfHitSource extends PdfStreamLocation, Partial<PdfAstSelection> {
  start: number;
  end: number;
  startOperatorIndex?: number;
  startNodeId?: string;
  streamIndex?: number;
  formPath?: {calls: PdfFormEdge[]};
  paintOrder?: number;
  vectorLayer?: boolean;
  groupId?: number;
  vertices?: boolean;
  clip?: boolean;
}
export interface PdfHitClip {
  points: number[];
  matrix: number[];
  rule: 'nonzero' | 'evenodd';
  source?: PdfHitSource;
}
export interface PdfPathHit {
  points: number[];
  matrix: number[];
  clips: PdfHitClip[];
  fill?: PdfHitClip['rule'];
  stroke?: { width:number; cap:PdfGraphicsState['lineCap']; join:PdfGraphicsState['lineJoin']; miter:number; dash:number[]; phase:number };
  layerSources?: PdfLayerSource[];
  source: PdfHitSource;
}
export interface PdfFormHit extends PdfPathHit {
  source: PdfHitSource & {formName:string; formObjectNumber:number; formGenerationNumber:number}
    & ReturnType<typeof import('./editing/pdfFormObjectEditing.js').pdfFormOccurrenceProperties>;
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
  edit?: PdfImageEdit;
  opacity?: number;
  occurrenceId?: string;
  environmentBonds?: PdfEnvironment;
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
  definition?: Pick<PdfRefValue, 'objectNumber' | 'generationNumber'>;
  instanceKey?: string;
  inPageResources?: boolean;
  astSelection?: PdfAstSelection;
  paintOrder?: number;
  hitClips?: PdfHitClip[] | null;
  occurrenceId?: string;
  layerSources?: PdfLayerSource[];
  editablePlacement?: PdfImageEdit['placement'];
  renderingIntent?: string;
  jbig2Globals?: {byteLength: number; ref?: string};
  formPath?: PdfNestedImagePath;
  replacementTarget?: PdfNestedImage['replacementTarget'];
  editTarget?: PdfImageEdit['target'];
  editableCrop?: PdfImageEdit['crop'];
  opacity?: number;
}

export interface PdfOptionalContentState {
  baseVisible: boolean;
  groupStates: Map<string, boolean>;
}

export interface PdfLayerSource {
  type: 'OCG' | 'OCMD';
  id?: string;
  policy?: string;
  property?: string;
  visible: boolean;
  visibleByDefault: boolean;
}

export interface PdfOptionalContentVisibilityContext {
  beginMarkedContent(operands: PdfValue[], resources: PdfDictValue): void;
  endMarkedContent(): void;
  isVisible(): boolean;
  isOptionalContentVisible(value: PdfValue | undefined, resources: PdfDictValue | undefined): boolean;
  sources?: (value?: PdfValue, resources?: PdfDictValue) => PdfLayerSource[] | undefined;
  version?: number;
  usage?: string;
  groupVisibility?: () => Record<string, boolean>;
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
  opened?: {ref?: PdfRefValue | PdfResourceScope; operation:PdfContentAstNode; index:number};
}

export interface PdfPageInterpretation {
  textItems: PdfTextItemSnapshot[];
  images: PdfImageResourceSnapshot[];
  fonts: PdfFontSnapshot[];
  diagnostics: PdfDisplayDiagnosticSnapshot[];
  renderResources: PdfRenderResourcesSnapshot;
  renderOps: PdfRenderOpSnapshot[];
  operations: PdfPageOperationSnapshot[];
  unreadableContent?: string;
  pathHits?: PdfPathHit[];
  formHits?: PdfFormHit[];
  hiddenAnnotations?: Set<string>;
}

export type PdfSemanticTag = {language?:string; artifact?:boolean; mcid?:number; streamRef?:string; local?:boolean};
export type PdfTextAnchor = PdfStreamLocation & Partial<PdfAstSelection> & {textOperandIndex:number};
export type PdfTextEditTarget = PdfTextAnchor & (
  | { formText?:undefined }
  | (PdfFormEdge & { formText:{calls:PdfFormEdge[]; leaf:PdfTextAnchor} })
);
type PdfTextOrigin = {
  formPath?:{calls:PdfFormEdge[]};
  kind?: PdfResourceScope['kind'];
  start:number; end:number; operatorIndex:number; textOperandIndex:number;
  streamReference?:number[];
};
type PdfTextSelection = PdfAstSelection & {textOperandIndex:number;start:number;end:number};
type PdfDecorations = {underline?:boolean; strike?:boolean};
export interface PdfTextItemSnapshot extends PdfPageTextItemLike {
  writingMode?:number;
  readingBaseline?:number[];
  readingRegion?:'side-column'|'vertical';
  readingColumn?:number;
  groupingConflict?:'overlap';
  structureElementId?:string;
  alternateDescription?:string;
  language?:string;
  astSelection?:PdfTextSelection;
  nativeText?:string;
  actualText?:string;
  nativeSources?:{selection?:PdfTextSelection; origin?:PdfTextOrigin}[];
  nativeEditRestriction?:string;
  shaped?:boolean;
  clusters?:{start:number; end:number; glyphStart:number; glyphEnd:number; text:string;
    glyphs:{origin:number[]; width:number; code?:string}[]}[];
  compoundGlyphRanges?:[number,number][];
  style?:PdfDecorations & {color:number[]; strokeColor:number[]; fontSize:number; charSpacing:number; wordSpacing:number; scale:number; rise:number};
  editorAppearance?:PdfDecorations & {fontName?:string; color:number[]; opacity:number; spacing:number; risePoints?:number; bold:boolean; italic:boolean};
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
  vectorAlternative?: {nodeId?:string; streamRef?:string; segments:number; operatorIndex?:number};
  semanticTag?: PdfSemanticTag;
  contentSource?: PdfTextOrigin;
  source?: string;
  layerSources?: PdfLayerSource[];
  paintsVisibleInk?: boolean;
  sourceCodes?: { hex?: string; cid?:number; unicode?: string; mapping?: string; conflict?: boolean; glyphName?: string; outlineSource?: string; gid?: number }[];
  glyphPositions?: {origin: number[]; baseline: number[]; endPoint: number[]; widthEnd: number[]; emTop: number[]; nativeAdvance: number;
    ink?: {matrix: PdfMatrix; box: number[]}; outlineBounds?: ReturnType<typeof import('./geometry/pdfGlyphBounds.js').pdfGlyphBounds>}[];
  editTarget?: PdfTextEditTarget;
}

export interface PdfSoftMaskGroupCommandContext {
  document: ParsedPdfDocument;
  graphicsState: PdfGraphicsState;
  pathState: PdfPathState;
  resourceStack: PdfDictValue[];
  currentResources(): PdfDictValue;
  processContent(content: PdfStreamValue, source?: PdfRefValue, scope?: PdfResourceScope, resourceRef?: PdfRefValue, invocation?: PdfFormInvocation, glyphWidth?: number): void;
  withRenderOps(commands: PdfRenderOpSnapshot[], run: () => void): void;
}

export interface PdfImageEncodingContext {
  objects: Map<string, PdfIndirectObject>;
  colorContext: PdfColorContext;
  decodeStream(stream: PdfStreamValue, options?: { withoutLastFilter?: boolean }): Buffer;
  imageFilters?: (dict: PdfDictValue) => PdfValue | undefined;
  resolve?: (value: PdfValue | undefined) => PdfValue | undefined;
  resolveValues?: (value: PdfValue | undefined) => PdfValue | undefined;
  resources?: PdfDictValue;
}

export type PdfGlyphHits = ReturnType<typeof import('./content/pdfGlyphHitGeometry.js').outlinePdfGlyphHit>[];
export type PdfObservedText = Omit<PdfTextTrace, 'outlines'>;
export interface PdfTextTrace {
  rawText:string; font:PdfFontDefinition; decoded:PdfDecodedTextRun;
  textState:PdfTextState; textMatrix:PdfMatrix; textOperandIndex:number;
  outlines: ({path:PdfGlyphPathCommand[]; transform:PdfMatrix; sourceKey:string} | undefined)[];
}

type PdfOutlineTrace = (index:number, path:PdfGlyphPathCommand[], transform:PdfMatrix, sourceKey:string, gid:number) => void;
export interface PdfTextShowingContext {
  renderOps: PdfRenderOpSnapshot[];
  textItems: PdfTextItemSnapshot[];
  graphicsState: PdfGraphicsState;
  textOperationState: PdfTextOperationState;
  currentFont(): PdfFontDefinition;
  appendType3Glyphs(font: PdfFontDefinition, decoded: PdfDecodedTextRun, hits?: PdfGlyphHits): { handled: boolean; painted: boolean };
  addGlyphPathResource(params: PdfGlyphPathResourceRegistration): number;
  traceText?: (run: PdfTextTrace) => void;
  observeText?: (text:PdfObservedText) => void;
  textSource: {span:PdfContentSourceSpan; operatorIndex:number; reference?:PdfContentOwner;
    astSelection?:PdfAstSelection; formPath?:{calls:PdfFormEdge[]}; appearance?:PdfResourceScope['kind']};
  diagnostics?: (Partial<PdfDisplayDiagnosticSnapshot> & { textOperandIndex?: number; streamReference?: number[]; fontResource?: string | null; byteOffset?: number; sourceHex?: string; glyphName?: string })[];
  pageNumber?: number;
  currentEditTarget?: (operandIndex:number) => PdfTextEditTarget | undefined;
  textRestriction?: string;
  fontDiagnostics?: boolean;
  ocr?: {
    source: 'ocr';
    confidence?: PdfValue;
    ocrCorrected?: boolean;
    ocrBlock?: ReturnType<typeof import('./editing/pdfOcrTextLayer.js').readPdfEditableOcrBlock>;
    ocrRecognition?: {channel:string; revision:number; pageRevision:number; line:number; input:string; languages:string; reviewed:number; confirmed:boolean};
  };
  glyphDetails?: boolean;
  agentReading?: boolean;
  semanticTag?: PdfSemanticTag;
  editorTextStyle?: PdfDecorations;
  textGeometry?: boolean | string;
  inspectGlyphs?: boolean;
  collectTextClip?: (path:PdfGlyphPathCommand[], matrix:PdfMatrix) => void;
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
  environmentBonds?: PdfEnvironment;
  renderingIntent?: string;
  readContentAst?: (content:PdfStreamValue, reference?:PdfRefValue) => PdfContentStreamAst;
  observeContent?: (contentAst: PdfContentStreamAst) => void;
  observeOperation?: (node:PdfContentAstNode, resources:PdfDictValue, scope:PdfResourceScope[]) => void;
  currentCtm?: PdfMatrix;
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
  processContent(content: PdfStreamValue, source?: PdfRefValue, scope?: PdfResourceScope, resourceRef?: PdfRefValue, invocation?: PdfFormInvocation, glyphWidth?: number): void;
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
  processContent(content: PdfStreamValue, source?: PdfRefValue, scope?: PdfResourceScope, resourceRef?: PdfRefValue, invocation?: PdfFormInvocation, glyphWidth?: number): void;
  environmentBonds?: PdfEnvironment;
  currentImageEditContext?: (imageName:string) => PdfImageEdit | undefined;
  nestedImage?: (reference:PdfRefValue, name:string) => PdfNestedImage | undefined;
  astSelection?: PdfAstSelection;
  streamIndex?: number;
  currentPaintOrder?: () => number;
  currentImageClips?: () => PdfHitClip[] | null | undefined;
  formPaint?: (reference:PdfRefValue, name:string, stream:PdfStreamValue, bbox:number[], matrix:PdfMatrix) => void;
  formInvocation?: (reference:PdfRefValue, name:string, stream:PdfStreamValue, bbox:number[] | null | undefined, matrix:PdfMatrix) => PdfFormInvocation | undefined;
  imagePaint?: (reference:PdfRefValue | null, matrix:PdfMatrix, operation:PdfRenderOpSnapshot | undefined) => void;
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
  syntax?: PdfDocumentStructureSnapshot['syntax'];
  astRevision?: {readonly documentId: string; readonly revision: number};
  pageLabels?: PdfDocumentStructureSnapshot['pageLabels'];
  pageLabelRanges?: ReturnType<typeof import('./document/pdfPageLabelStructure.js').extractPdfPageLabels>['pageLabelRanges'];
  layerVisibility?: Record<string, boolean>;
  namedDestinations?: ReturnType<typeof import('./document/pdfDestinationStructure.js').extractPdfNamedDestinations>;
  pageLinks?: {from?: number; to: number}[];
  annotationIndex?: PdfAnnotationSnapshot[];
  annotationTabOrders?: ReturnType<typeof import('./document/pdfAnnotationTabOrder.js').extractPdfAnnotationTabOrders>;
  documentInfo?: ReturnType<typeof import('./document/pdfDocumentInfoStructure.js').extractPdfDocumentInfo>;
  documentLanguage?: string;
  profileDeclarations?: { family: string; label?: string; source: string }[];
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
  bleedBox?: number[];
  trimBox?: number[];
  artBox?: number[];
  userUnit?: number;
  astSelection?: PdfAstSelection;
  measurements?: ReturnType<typeof import('./document/pdfAnnotationMeasurement.js').readPdfPageMeasurements>;
  textBlocks?: Omit<ReturnType<typeof import('./editing/pdfTextBlockGeometry.js').projectPdfTextBlocks>[number], 'members'>[];
  readingOrder?: ReturnType<typeof import('./document/pdfReadingOrder.js').orderPdfPageText>['readingOrder'];
  colorTarget?: {space:string; usage:string; simulation?:string};
  pathHits?: PdfPathHit[];
  formHits?: PdfFormHit[];
  markedContent?: ReturnType<typeof import('./document/pdfLogicalStructure.js').pdfPageMarkedContent>;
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
  pageLabels?: PdfDocumentStructureSnapshot['pageLabels'];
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

export type PdfPreviewTextItemSnapshot = PdfTextItemSnapshot;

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
  value?: PdfFormValue;
  defaultValue?: PdfFormValue;
  flags?: number;
  defaultAppearance?: string;
  quadding?: number;
  parentRef?: string;
  signatureValue?: PdfValue;
  signatureDefault?: PdfValue;
  maxLength?: number;
  options?: PdfFormFieldOptionSnapshot[];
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
  page?: ParsedPdfPage;
}

export interface PdfDocumentParseOptions extends PdfSecurityOptions {
  signal?: Pick<AbortSignal, 'throwIfAborted'>;
  parseBudget?: import('@mokrew/document/pdf/document/pdfParseBudget').PdfParseBudget;
  strictSyntax?: boolean;
  externalXrefFiles?: ReadonlyMap<string, Uint8Array>;
  parseLimits?: Record<string, number>;
}

export interface PdfSecurityOptions {
  password?: string;
  recipient?: import('./document/pdfPublicKeyProtection.js').PdfRecipientKey;
  originalBytes?: Uint8Array;
  environmentBonds?: PdfEnvironment;
  attachedMacCoverage?: (reference: string | undefined) => import('./document/pdfSignatureCoverage.js').PdfSignatureCoverage | undefined;
}

export interface PdfNameTreeTraversal {
  rootRef?: string;
  nodes: PdfNameTreeNodeSnapshot[];
  entries: PdfNameTreeTraversalEntry[];
  diagnostics?: {code:string; ref?:string; depth:number}[];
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
  source?:string;
  layoutBreak?:import('./document/pdfReadingEvidence.js').TextLayoutBreak;
  readingLine?: number;
  spaceBefore?: boolean;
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
  methodForFilter?: (name: string) => PdfStandardCryptMethod;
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
  | keyof PdfAnnotationInputs
  | 'pdf.addAttachment' | 'pdf.addEmbeddedMedia'
  | 'pdf.addFormField'
  | 'pdf.addImage' | 'pdf.addImageWatermark'
  | 'pdf.addNamedDestination' | 'pdf.addOutlineItem'
  | 'pdf.addReusableForm'
  | 'pdf.addVectorShape' | 'pdf.appendText'
  | 'pdf.applyOptionalContentConfiguration' | 'pdf.clearTextStyle'
  | 'pdf.deleteAttachment' | 'pdf.deleteFormInstance' | 'pdf.deleteImage'
  | 'pdf.deleteNamedDestination' | 'pdf.deleteOutlineItem' | 'pdf.deletePage'
  | 'pdf.deletePageLabelRange' | 'pdf.deleteVectorPath' | 'pdf.detachFormInstance'
  | 'pdf.duplicateFormField' | 'pdf.duplicatePage' | 'pdf.editOcrBlock'
  | 'pdf.executeFormAction' | 'pdf.groupVectorShapes' | 'pdf.importAnnotations'
  | 'pdf.importFormData' | 'pdf.importPages' | 'pdf.insertBlankPage'
  | 'pdf.keepPages' | 'pdf.moveOutlineItem'
  | 'pdf.movePage' | 'pdf.moveVectorShape' | 'pdf.orderVectorShape'
  | 'pdf.placeReusableForm' | 'pdf.reflowTextBlock' | 'pdf.removePageDecoration'
  | 'pdf.removePageWatermark' | 'pdf.replaceImage' | 'pdf.replaceImageDefinition'
  | 'pdf.replaceImageOccurrence' | 'pdf.replaceText' | 'pdf.replaceTextWithFont'
  | 'pdf.resetForm' | 'pdf.restoreObjectGraph'
  | 'pdf.setAttachmentCollectionValues' | 'pdf.setAttachmentThumbnail'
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
  | 'pdf.ungroupVectorShapes' | 'pdf.updateAttachment'
  | 'pdf.updateFormField'
  | 'pdf.updateNamedDestination' | 'pdf.updateOutlineItem'
  | 'pdf.useDefaultProcessScreen'
  | 'pdf.writeContentsPage' | 'pdf.writeOcrEditableBlocks' | 'pdf.writeOcrTextLayer';

interface PdfEditorInputs extends PdfAnnotationInputs {
  'pdf.setFormFieldValue': import('./editing/pdfFormEditingValues.js').FillField;
  'pdf.resetForm': import('./editing/pdfFormEditingValues.js').ResetFields;
  'pdf.executeFormAction': import('./editing/pdfFormEditingValues.js').ExecuteAction;
  'pdf.importFormData': import('./editing/pdfFormEditingValues.js').FormImport;
  'pdf.setFormAction': import('./editing/pdfFormEditingValues.js').SetFormAction;
  'pdf.writeOcrTextLayer': import('./editing/pdfOcrTextLayer.js').LayerRequest;
  'pdf.writeOcrEditableBlocks': import('./editing/pdfOcrTextLayer.js').LayerRequest & import('./editing/pdfOcrTextLayer.js').Glyphs;
  'pdf.editOcrBlock': import('./editing/pdfOcrTextLayer.js').BlockRequest & import('./editing/pdfOcrTextLayer.js').Glyphs;

  'pdf.tagContent': import('./editing/pdfPageTagEditing.js').ContentTag;
  'pdf.addNamedDestination': import('./editing/pdfNamedDestinationEditing.js').DestinationView & {name:string;pageNumber:number};
  'pdf.updateNamedDestination': import('./editing/pdfNamedDestinationEditing.js').DestinationView & {destinationName:string;name?:string;pageNumber?:number};
  'pdf.deleteNamedDestination': {destinationName:string};
  'pdf.setOptionalContentGroupVisibility': {groupId:string;visible:boolean};
  'pdf.setOptionalContentGroupLocked': {groupId:string;locked:boolean};
  'pdf.setOptionalContentBaseState': {baseState:'ON'|'OFF'|'Unchanged'};
  'pdf.applyOptionalContentConfiguration': {configId:string};
  'pdf.setViewerPreferences': import('./editing/pdfViewerPreferencesEditing.js').ViewerPreferences;
  'pdf.setCatalogMetadata': import('./editing/pdfMetadataEditing.js').CatalogMetadata;
  'pdf.setPageLabelRange': import('./editing/pdfPageLabelEditing.js').PageLabel;
  'pdf.deletePageLabelRange': {pageNumber:number};
  'pdf.addOutlineItem': import('./editing/pdfOutlineEditing.js').NewBookmark;
  'pdf.moveOutlineItem': import('./editing/pdfOutlineEditing.js').MovedBookmark;
  'pdf.updateOutlineItem': import('./editing/pdfOutlineEditing.js').BookmarkChanges;
  'pdf.setOutlineItemOpen': {outlineId:string;open:boolean};
  'pdf.deleteOutlineItem': {outlineId:string};
  'pdf.addAttachment': import('./editing/pdfAttachmentEditing.js').AttachmentChanges & {filename:string; dataBase64:string};
  'pdf.updateAttachment': import('./editing/pdfAttachmentEditing.js').AttachmentChanges & {attachmentId:string};
  'pdf.deleteAttachment': {attachmentId:string};
  'pdf.importAnnotations': import('./editing/pdfAnnotationInterchange.js').AnnotationImport;
  'pdf.removePageWatermark': Parameters<typeof import('./editing/pdfPageDecorations.js').selectedPdfDecoration>[2] & {pageNumber: number};
  'pdf.removePageDecoration': Parameters<typeof import('./editing/pdfPageDecorations.js').selectedPdfDecoration>[2] & {pageNumber: number};
  'pdf.duplicatePage': {pageNumber: number; position: number; preserveSourceLabel?: boolean};
  'pdf.keepPages': {pageNumbers: number[]};
  'pdf.movePage': {pageNumber: number; position: number};
  'pdf.deletePage': {pageNumber: number};
  'pdf.insertBlankPage': {position: number; width: number; height: number};
  'pdf.stitchPages': Parameters<typeof import('./editing/pdfPageStitch.js').planPdfPageStitch>[1];
  'pdf.replaceImageDefinition': Parameters<typeof import('./editing/pdfImageDefinition.js').planPdfImageDefinition>[1];
  'pdf.deleteVectorPath': Parameters<typeof import('./editing/pdfPageVectorEditing.js').planPdfDeleteVectorPath>[1];
  'pdf.setVectorOutline': Parameters<typeof import('./editing/pdfPageVectorEditing.js').planPdfVectorOutline>[1];
  'pdf.setVectorVertices': Parameters<typeof import('./editing/pdfPageVectorEditing.js').planPdfVectorVertices>[1];
  'pdf.orderVectorShape': Parameters<typeof import('./editing/pdfPageVectorEditing.js').planPdfVectorOrder>[1];
  'pdf.moveVectorShape': Parameters<typeof import('./editing/pdfPageVectorEditing.js').planPdfVectorMove>[1];
  'pdf.transformVectorShape': Parameters<typeof import('./editing/pdfPageVectorEditing.js').planPdfTransformVectorShape>[1];
  'pdf.groupVectorShapes': Parameters<typeof import('./editing/pdfPageVectorEditing.js').planPdfVectorGroup>[1];
  'pdf.ungroupVectorShapes': Parameters<typeof import('./editing/pdfPageVectorEditing.js').planPdfVectorGroup>[1];
  'pdf.useDefaultProcessScreen': Parameters<typeof import('./editing/pdfProcessScreenEditing.js').planPdfProcessScreenDefault>[1];
  'pdf.setProcessScreenOrigin': Parameters<typeof import('./editing/pdfProcessScreenEditing.js').planPdfProcessScreenOrigin>[1];
  'pdf.setLegacyProcessCurve': Parameters<typeof import('./editing/pdfProcessScreenEditing.js').planPdfLegacyProcessCurve>[1];
  'pdf.writeContentsPage': Parameters<typeof import('./editing/pdfContentsPages.js').buildPdfContentsPage>[1];
  'pdf.setTextStyle': Parameters<typeof import('./editing/pdfTextStyleEditing.js').planPdfTextStyle>[1];
  'pdf.addReusableForm': Parameters<typeof import('./editing/pdfFormObjectEditing.js').planPdfAddReusableForm>[1];
  'pdf.placeReusableForm': Parameters<typeof import('./editing/pdfFormObjectEditing.js').planPdfPlaceReusableForm>[1];
  'pdf.detachFormInstance': Parameters<typeof import('./editing/pdfFormObjectEditing.js').planPdfDetachFormInstance>[1];
  'pdf.deleteFormInstance': Parameters<typeof import('./editing/pdfFormObjectEditing.js').planPdfDeleteFormInstance>[1];
  'pdf.transformFormInstance': Parameters<typeof import('./editing/pdfFormObjectEditing.js').planPdfTransformFormInstance>[1];
  'pdf.setFormInstanceFill': Parameters<typeof import('./editing/pdfFormObjectEditing.js').planPdfSetFormInstanceFill>[1];
  'pdf.addImage': import('./editing/pdfImageReplacement.js').AddImage;
  'pdf.replaceImage': import('./editing/pdfImageReplacement.js').ReplaceImage;
  'pdf.setImageOpacity': import('./editing/pdfImagePlacementEditing.js').Occurrence & {opacity:number};
  'pdf.setImageCrop': import('./editing/pdfImagePlacementEditing.js').Occurrence & import('./editing/pdfImagePlacementEditing.js').Crop;
  'pdf.setImagePlacement': import('./editing/pdfImagePlacementEditing.js').Occurrence & import('./editing/pdfImagePlacementEditing.js').Placement;
  'pdf.deleteImage': import('./editing/pdfImagePlacementEditing.js').Occurrence;
  'pdf.setPageBackground': import('./editing/pdfPageSurfaceEditing.js').Background;
  'pdf.addImageWatermark': import('./editing/pdfPageSurfaceEditing.js').Watermark;
  'pdf.replaceImageOccurrence': import('./editing/pdfFormObjectEditing.js').ImageReplacement;
  'pdf.replaceText': import('./editing/pdfPageTextEditing.js').TextReplacement;
  'pdf.replaceTextWithFont': Parameters<typeof import('./editing/pdfTextStyleEditing.js').planPdfTextStyle>[1];
  'pdf.reflowTextBlock': Parameters<typeof import('./editing/pdfTextStyleEditing.js').planPdfTextStyle>[1];
  'pdf.clearTextStyle': Parameters<typeof import('./editing/pdfTextStyleEditing.js').planPdfTextStyle>[1];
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
  'pdf.appendText': import('./editing/pdfPageDecorations.js').AppendedText & {pageNumber:number};
}
type PdfEditorCommand = {
  [K in PdfEditorCommandKind]: { readonly kind: K } & (
    K extends keyof PdfAnnotationInputs ? PdfAnnotationInputs[K]
    : { readonly [field: string]: any } & (K extends keyof PdfEditorInputs ? PdfEditorInputs[K] : {})
  )
}[PdfEditorCommandKind];

export type Pdf2DocumentEditCommand =
  | PdfEditorCommand
  | Readonly<{
      readonly kind: 'pdf.setMetadata';
      readonly values: Readonly<Record<string, string | null>>;
      readonly syncXmp?:boolean;
    }>;

export interface PdfFilterDict {
  kind?: 'dict';
  entries: Record<string, PdfValue | undefined>;
}

export interface PdfStreamDecodeResult {
  diagnostics?: {code:string; filter:string; filterIndex:number; offset:number}[];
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
  collection?: {registry?: string; ordering?: string; supplement?: number} | null;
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
  resolveValue(value: PdfValue | undefined): PdfValue | undefined;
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
  jpx?: { components:number; alphaChannel?:number; maskMode?:number; colorChannels?:number[] };
  alphaChannel?: number;
  components?: number;
  channelDefinition?: { alpha: number; colors: number[] };
  maskMode?: number;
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
  resolve?: (value: PdfValue | undefined) => PdfValue | undefined;
  resolveValues?: (value: PdfValue | undefined) => PdfValue | undefined;
}

export type PdfImageStream = PdfStreamValue;

export interface PdfImageMaskSnapshot {
  width: number;
  height: number;
  opaqueBit: 0 | 1;
  data: Buffer;
  softMask?: {width: number; height: number; interpolate: boolean; alpha: string};
}

export interface ReadPdfOptions {
  pageOffset?: number;
  pageLimit?: number;
  password?: string;
  printBox?: 'cropBox' | 'mediaBox' | 'bleedBox' | 'trimBox' | 'artBox';
  layers?: Parameters<typeof import('./content/pdfPageInterpreter.js').interpretPdfPage>[5];
  textHitGeometry?: boolean;
  textGeometry?: string | boolean;
  slideObjects?: boolean;
  environmentBonds?: PdfEnvironment;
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
  document?: ParsedPdfDocument;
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
  readonly kind?: string;
  readonly [field: string]: any;
}

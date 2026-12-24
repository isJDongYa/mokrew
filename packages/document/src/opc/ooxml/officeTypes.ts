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
import type { OoxmlPackageRelationship, OoxmlXmlDocument, OoxmlXmlElement } from './types.js';
export interface OfficePackage<XmlPart = { tree: OoxmlXmlDocument }> {
  resolvePartPath?(path: string): string | undefined;
  peekXmlTree?(path: string): OoxmlXmlDocument | undefined;
  readXmlPart?(path: string): XmlPart;
  partTypes?: ReadonlyMap<string, string>;
  relationshipsBySource?: ReadonlyMap<string, readonly OoxmlPackageRelationship[]>;
  namespaceAudit?: { visitPart(path: string): (element: OoxmlXmlElement) => void };
  readBuffer(partPath: string): Buffer | null;
  readText(partPath: string): string | null;
  hasPart(partPath: string): boolean;
  parts(): readonly string[];
}

export interface XmlNode {
  name: string;
  attributes: Record<string, string>;
  children: XmlNode[];
  text: string;
}

export interface Relationship {
  resolvedTarget?: string;
  id: string;
  type: string;
  target: string;
  targetMode?: string;
}

export interface OfficeAltChunkSourceElement {
  kind: 'element';
  name: string;
  namespaceUri?: string;
  attributes: Record<string, string>;
  children: OfficeAltChunkSourceNode[];
}

export type OfficeAltChunkSourceNode = OfficeAltChunkSourceElement | OfficeAltChunkSourceText;

export interface OfficeAltChunkSourceText { kind: 'text'; text: string }

interface ChartColors { fillColor?: string; lineColor?: string; shadow?: boolean }

export interface OfficeWordChartContent {
  elementAppearance?: { chart: ChartColors; plot: ChartColors; title: ChartColors; legend: ChartColors };
  format: 'classic' | 'chartex';
  title?: string;
  plots: OfficeWordChartPlot[];
  axes: OfficeWordChartAxis[];
  legend?: {
    position?: 'bottom' | 'left' | 'right' | 'top' | 'top-right';
    overlay?: boolean;
  };
  plotVisibleOnly?: boolean;
  displayBlanksAs?: 'gap' | 'span' | 'zero';
  userShapes?: {
    relationshipId: string;
    partPath?: string;
    issue?: 'chart-drawing-relationship' | 'chart-drawing-structure';
    members?: { id: string; name: string; kind: string }[];
  };
}

export interface OfficeWordChartPlot {
  type: OfficeWordChartPlotType;
  direction?: 'bar' | 'column';
  grouping?: string;
  scatterStyle?: string;
  radarStyle?: string;
  holeSize?: number;
  firstSliceAngle?: number;
  varyColors?: boolean;
  axisIds: string[];
  series: OfficeWordChartSeries[];
}

export type OfficeWordChartPlotType =
  | 'area'
  | 'bar'
  | 'box-whisker'
  | 'bubble'
  | 'clustered-column'
  | 'doughnut'
  | 'funnel'
  | 'line'
  | 'of-pie'
  | 'pareto-line'
  | 'pie'
  | 'radar'
  | 'region-map'
  | 'scatter'
  | 'stock'
  | 'sunburst'
  | 'surface'
  | 'treemap'
  | 'waterfall'
  | 'unknown';

export interface OfficeWordChartSeries {
  index: number;
  order: number;
  dataId?: string;
  uniqueId?: string;
  hidden?: boolean;
  ownerIndex?: number;
  name?: string;
  nameFormula?: string;
  categoryFormula?: string;
  valueFormula?: string;
  xFormula?: string;
  yFormula?: string;
  bubbleSizeFormula?: string;
  categories: Array<string | {index: number; value: string}>;
  categoryLevels?: (string | {index: number; value: number | string})[][];
  pointColors?: readonly unknown[] | Record<string, string>
    | Record<string, {fillColor?: string; lineColor?: string; shadow?: boolean}>;
  values?: Array<number | {index: number; value: number}>;
  xValues?: (number | string)[];
  yValues?: (number | string)[];
  bubbleSizes?: (number | string)[];
  numberFormat?: string;
  smooth?: boolean;
  marker?: string;
  layoutProperties?: OfficeWordChartSeriesLayoutProperties;
  valuePointCount?: number;
}

export interface OfficeWordChartSeriesLayoutProperties {
  parentLabelLayout?: string;
  regionLabelLayout?: string;
  visibility?: {
    connectorLines?: boolean;
    meanLine?: boolean;
    meanMarker?: boolean;
    nonOutliers?: boolean;
    outliers?: boolean;
  };
  aggregation?: boolean;
  binning?: {
    binSize?: number;
    binCount?: number;
    intervalClosed?: 'left' | 'right';
    underflow?: number | 'auto';
    overflow?: number | 'auto';
  };
  geography?: {
    projectionType?: string;
    viewedRegionType?: string;
    cultureLanguage?: string;
    cultureRegion?: string;
    attribution?: string;
  };
  statistics?: { quartileMethod?: 'inclusive' | 'exclusive' };
  subtotals?: number[];
}

export interface OfficeWordChartAxis {
  majorGridlines?: boolean;
  minorGridlines?: boolean;
  id: string;
  type: 'category' | 'date' | 'series' | 'value';
  position?: 'bottom' | 'left' | 'right' | 'top';
  title?: string;
  crossesAxisId?: string;
  minimum?: number;
  maximum?: number;
  majorUnit?: number;
  minorUnit?: number;
  numberFormat?: string;
  sourceLinked?: boolean;
  reversed?: boolean;
  logarithmicBase?: number;
  hidden?: boolean;
  gapWidth?: number | 'auto';
}

export interface OfficeWordDiagramContent {
  parts: {
    data: string;
    layout?: string;
    quickStyle?: string;
    colors?: string;
    drawing?: string;
  };
  layoutName?: string;
  layoutType?: 'composite' | 'cycle' | 'hierarchy' | 'linear' | 'pyramid' | 'snake' | 'space' | 'unknown';
  layoutDirection?: 'bottom-to-top' | 'left-to-right' | 'right-to-left' | 'top-to-bottom';
  styleName?: string;
  colorName?: string;
  nodes: OfficeWordDiagramNode[];
  connections: OfficeWordDiagramConnection[];
  definitions?: {
    part: string;
    issue?: string;
    options: {
      key: string; type: string; value?: string; unit?: string; defaulted?: boolean;
      issue?: string; readOnly?: boolean; alternatives?: string[];
    }[];
  }[];
}

export interface OfficeWordDiagramNode {
  id: string;
  type: 'assistant' | 'document' | 'node' | 'normal' | 'presentation' | 'sibling-transition' | 'parent-transition' | 'unknown';
  text: string;
  presentationAssociationId?: string;
  styleLabel?: string;
  placeholder?: boolean;
}

export interface OfficeWordDiagramConnection {
  id: string;
  type: 'parent-of' | 'presentation-of' | 'presentation-parent-of' | 'unknown';
  sourceId: string;
  destinationId: string;
  sourceOrder?: number;
  destinationOrder?: number;
}

export interface OfficeWordExtension {
  id: string;
  edition: '2010' | '2012' | '2015' | '2016' | '2018' | '2019' | '2020' | '2023' | '2024' | '2026';
  namespaceUri: string;
  name: string;
  partPath: string;
  parentName?: string;
  semantic: 'identity' | 'comments' | 'tasks' | 'content-control' | 'drawing' | 'settings' | 'embedded-content' | 'revision' | 'other';
  attributes: OfficeWordInfrastructureElement['attributes'];
  ast: OfficeWordInfrastructureElement;
}

export interface OfficeWordInfrastructureElement {
  kind: 'element';
  name: string;
  namespaceUri: string;
  attributes: Array<{ name: string; namespaceUri: string; value: string }>;
  children: OfficeWordInfrastructureNode[];
}

export type OfficeWordInfrastructureNode = OfficeWordInfrastructureElement | OfficeWordInfrastructureText;

export interface OfficeWordInfrastructureText { kind: 'text'; text: string }

export interface OfficeWordDocumentSettings {
  partPath: string;
  ast: OfficeWordInfrastructureElement;
  view: { mode?: string; zoomType?: string; zoomPercent?: number };
  flags: Record<string, boolean>;
  values: Record<string, string | number>;
  documentProtection?: {
    edit?: string;
    enforcement: boolean;
    formatting: boolean;
    cryptProviderType?: string;
    cryptAlgorithmClass?: string;
    cryptAlgorithmType?: string;
    cryptAlgorithmSid?: number;
    cryptSpinCount?: number;
    algorithmName?: string;
    hashValue?: string;
    saltValue?: string;
    spinCount?: number;
    hash?: string;
    salt?: string;
  };
  documentVariables: Array<{ name: string; value: string }>;
  compatibility: Array<{ name: string; uri: string; value: string }>;
  mailMerge?: OfficeWordMailMerge;
  legacyCompatibility?: Record<string, boolean>;
  officeSettings?: {
    docId2010?: string;
    docId2012?: string;
    chartTrackingRefBased?: boolean;
    defaultImageDpi?: number;
    conflictMode?: boolean;
    discardImageEditingData?: boolean;
    enableOpenTypeFeatures?: boolean;
    overrideTableStyleFontSizeAndJustification?: boolean;
    differentiateMultirowTableHeaders?: boolean;
    doNotFlipMirrorIndents?: boolean;
    allowTextAfterFloatingTableBreak?: boolean;
    trackBottomHyphenation?: 'allow' | 'moveWord' | 'moveLine';
  };
}

export interface OfficeWordMailMerge {
  mainDocumentType?: string;
  dataType?: string;
  destination?: string;
  linkToQuery: boolean;
  viewMergedData: boolean;
  activeRecord?: number;
  checkErrors?: number;
  connectionString?: string;
  query?: string;
  dataSourcePartPath?: string;
  dataSourceResourceId?: string;
  headerSourcePartPath?: string;
  headerSourceResourceId?: string;
  addressFieldName?: string;
  mailAsAttachment: boolean;
  mailSubject?: string;
  doNotSuppressBlankLines: boolean;
  odso?: {
    udl?: string;
    table?: string;
    sourcePartPath?: string;
    sourceResourceId?: string;
    columnDelimiter?: number;
    type?: string;
    firstRowHeader: boolean;
    recipientDataPartPath?: string;
    recipientDataResourceId?: string;
    fieldMappings: Array<{
      type?: string;
      name?: string;
      mappedName?: string;
      column?: number;
      dynamicAddress: boolean;
    }>;
  };
}

export interface OfficeWordWebSettings {
  partPath: string;
  ast: OfficeWordInfrastructureElement;
  flags: Record<string, boolean>;
  values: { pixelsPerInch?: number; targetScreenSize?: string };
}

export interface OfficeWordFontDefinition {
  name: string;
  alternateName?: string;
  panose1?: string;
  charset?: string;
  family?: string;
  pitch?: string;
  notTrueType: boolean;
  signature?: { unicodeSubsets: (string | null)[]; codePageSubsets: (string | null)[] };
  embeddings: Array<{
    style: 'regular' | 'bold' | 'italic' | 'boldItalic';
    partPath: string;
    resourceId: string;
    fontKey?: string;
    subsetted?: boolean;
  }>;
}


export interface XlsxCellReference {
  readonly column: number;
  readonly row: number;
}

export interface XlsxCellRangeReference {
  readonly reference: string;
  readonly startCell: string;
  readonly endCell: string;
  readonly start: XlsxCellReference;
  readonly end: XlsxCellReference;
}

export interface XlsxNamespaceProfile {
  readonly conformance: XlsxConformance;
  readonly spreadsheetml: string;
  readonly relationshipAttributes: string;
  readonly documentRelationships: string;
  readonly drawingml: string;
}

export type XlsxConformance = 'strict' | 'transitional';

export interface ChartExData {
  readonly category?: ChartExDimensionData;
  readonly value?: ChartExDimensionData;
  readonly x?: ChartExDimensionData;
  readonly y?: ChartExDimensionData;
  readonly size?: ChartExDimensionData;
}

export interface ChartExDimensionData {
  readonly formula?: string;
  readonly levels: Array<Array<string | number | {index: number; value: string | number}>>;
  readonly numberFormat?: string;
  count?: number;
}

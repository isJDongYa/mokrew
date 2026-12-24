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
import { optionalField } from '@mokrew/contracts/field-values';
import type {
  ChartExData, ChartExDimensionData, OfficePackage, OfficeWordChartAxis, OfficeWordChartContent,
  OfficeWordChartPlot, OfficeWordChartPlotType, OfficeWordChartSeries,
  OfficeWordChartSeriesLayoutProperties, OfficeWordDiagramConnection, OfficeWordDiagramContent,
  OfficeWordDiagramNode, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlParent,
} from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { readChartStyleChoice } from './chartSourceStyles.js';
import { chart2012,importNativeChartFilter } from './chartFilter.js';
import { parseXlsxPaperSetup } from './worksheetPrint.js';
import { readChartLayout } from './chartManualLayout.js';
import { textParagraphs } from './worksheetDrawingSource.js';
import { getOoxmlAttribute, parseOoxmlXml, } from '@mokrew/document/opc/ooxml/index';
type SparseValues = (number | string | undefined)[];
type XlsxChartSeries = Omit<OfficeWordChartSeries, 'values' | 'xValues' | 'yValues' | 'bubbleSizes'> & {
    values?: (number | {index:number; value:number} | undefined)[];
    xValues?: SparseValues; yValues?: SparseValues; bubbleSizes?: SparseValues;
};
type XlsxChartPlot = Omit<OfficeWordChartPlot, 'series'> & { series: XlsxChartSeries[] };
type XlsxChart = Omit<OfficeWordChartContent, 'plots'> & {
    plots: XlsxChartPlot[]; pivotSource?: string;
    titleSource?: {formula?:string;value?:string};
    unionHint?: NonNullable<ReturnType<typeof importNativeChartFilter>['unionHint']>;
};

const CHART_PLOTS = new Map<string, OfficeWordChartPlotType>([
    ['areaChart', 'area'],
    ['area3DChart', 'area'],
    ['barChart', 'bar'],
    ['bar3DChart', 'bar'],
    ['bubbleChart', 'bubble'],
    ['doughnutChart', 'doughnut'],
    ['lineChart', 'line'],
    ['line3DChart', 'line'],
    ['ofPieChart', 'of-pie'],
    ['pieChart', 'pie'],
    ['pie3DChart', 'pie'],
    ['radarChart', 'radar'],
    ['scatterChart', 'scatter'],
    ['stockChart', 'stock'],
    ['surfaceChart', 'surface'],
    ['surface3DChart', 'surface'],
]);
const AXIS_TYPES = new Map<string, 'category' | 'date' | 'value' | 'series'>([
    ['catAx', 'category'],
    ['dateAx', 'date'],
    ['serAx', 'series'],
    ['valAx', 'value'],
]);
const chartExNamespace='http://schemas.microsoft.com/office/drawing/2014/chartex';
const chartExVocabularies=new Set([chartExNamespace,ns.drawingml,ns.strictDrawingml]);
const CHARTEX_PLOTS = new Map<string, OfficeWordChartPlotType>([
    ['boxWhisker', 'box-whisker'],
    ['clusteredColumn', 'clustered-column'],
    ['funnel', 'funnel'],
    ['paretoLine', 'pareto-line'],
    ['regionMap', 'region-map'],
    ['sunburst', 'sunburst'],
    ['treemap', 'treemap'],
    ['waterfall', 'waterfall'],
]);
export function parseWordChartContent(pkg: OfficePackage<OoxmlXmlDocument>, partPath: string): XlsxChart | undefined {
    const root = parsePartRoot(pkg, partPath);
    if (!root) return undefined;
    if (root?.name.namespaceUri === chartExNamespace) {
        return parseChartExContent(root);
    }
    const chart = firstDescendant(root, 'chart') ?? root;
    let plotArea = firstDescendant(chart, 'plotArea');
    const mask=childElements(firstChild(chart,'extLst'),'ext').find(n=>getOoxmlAttribute(n,'','uri')==='urn:mokrew:xlsx:chart-selection:1');
    const hidden=firstChild(mask,'hidden');
    let native: ReturnType<typeof importNativeChartFilter> | undefined;
    if(!hidden&&plotArea&&(descendants(plotArea,'ser').some(n=>n.name.namespaceUri===chart2012)||
        descendants(plotArea,'fullRef').some(n=>n.name.namespaceUri===chart2012))){
        plotArea=structuredClone(plotArea);
        native=importNativeChartFilter(plotArea);
    }
    const sources=childElements(hidden,'source');
    const plots = childElements(plotArea).flatMap((element,index)=>{
        if(!CHART_PLOTS.has(element.name.localName))return [];
        const source=sources.find(s=>s.name.namespaceUri===hidden?.name.namespaceUri&&Number(getOoxmlAttribute(s,'','plot'))===index
            &&getOoxmlAttribute(s,'','kind')===element.name.localName);
        const original=childElements(source,'ser');
        return [parseChartPlot(original.length?{...element,children:[
            ...element.children.filter(n=>n.kind!=='element'||n.name.localName!=='ser'),...original,
        ]}:element)];
    });
    const axes = childElements(plotArea)
        .filter((element) => AXIS_TYPES.has(element.name.localName))
        .map(parseChartAxis);
    const title = drawingText(firstChild(chart, 'title'));
    const titleSource = chartTextSource(firstChild(chart, 'title'));
    const titleRich=firstChild(firstChild(firstChild(chart,'title'),'tx'),'rich');
    const choice = readChartStyleChoice(root);
    const builtInStyle = choice?.style ?? integerValue(firstChild(root, 'style'));
    const legendElement = firstChild(chart, 'legend');
    const legendPosition = chartLegendPosition(valueOf(firstChild(legendElement, 'legendPos')));
    const legendOverlay = booleanValue(firstChild(legendElement, 'overlay'));
    const indices=(key: string)=>(getOoxmlAttribute(hidden,'',key)||'').split(' ').filter(v=>/^\d{1,5}$/u.test(v)).map(Number);
    const plotVisibleOnly = booleanValue(firstChild(chart, 'plotVisOnly'));
    const displayBlanksAs = valueOf(firstChild(chart, 'dispBlanksAs'));
    const pageSetup = firstChild(firstChild(root, 'printSettings'), 'pageSetup');
    const pivotSource = textValue(firstChild(firstChild(root, 'pivotSource'), 'name'));
    const manualLayout=readChartLayout(plotArea);
    const titleLayout=readChartLayout(firstChild(chart,'title'));
    const legendLayout=readChartLayout(legendElement);
    return {
        format: 'classic' as const,
        ...(manualLayout&&{manualLayout}),
        ...(titleLayout&&{titleLayout}),
        ...(pageSetup && {printSettings: {pageSetup: parseXlsxPaperSetup(pageSetup)}}),
        ...(hidden?{hiddenCategories:indices('categories'),hiddenSeries:indices('series')}:native&&{...native,pointIndicesAreVisible:true}),
        ...(title ? { title } : {}),
        ...(titleRich?{titleParagraphs:textParagraphs(titleRich)}:{}),
        ...(titleSource ? { titleSource } : {}),
        ...(booleanValue(firstChild(firstChild(chart,'title'),'overlay'))?{titleOverlay:true}:{}),
        ...(firstChild(plotArea,'dTable')?{dataTable:true,dataTableKeys:booleanValue(firstChild(firstChild(plotArea,'dTable'),'showKeys'))===true}:{}),
        elementAppearance:{chart:chartColors(root),plot:chartColors(plotArea),title:chartColors(firstChild(chart,'title')),legend:chartColors(legendElement)},
        ...(builtInStyle !== undefined ? { builtInStyle } : {}),
        ...(choice && {styleChoice:choice.info}),
        plots,
        axes,
        ...(pivotSource ? { pivotSource } : {}),
        ...(firstChild(legendElement,'legendEntry')?{explicitLegendEntries:true}:{}),
        ...(legendElement ? {
            legend: {
                ...(legendLayout&&{manualLayout:legendLayout}),
                ...(legendPosition ? { position: legendPosition } : {}),
                ...(legendOverlay === undefined ? {} : { overlay: legendOverlay }),
            },
        } : {}),
        ...(plotVisibleOnly === undefined ? {} : { plotVisibleOnly }),
        ...(displayBlanksAs === 'gap' || displayBlanksAs === 'span' || displayBlanksAs === 'zero'
            ? { displayBlanksAs }
            : {}),
    };
}
function parseChartExContent(root: OoxmlXmlElement): OfficeWordChartContent {
    const chartData = firstChild(root, 'chartData');
    const dataById = new Map(childElements(chartData, 'data').map((data) => [
        valueOf(data, 'id') ?? '',
        parseChartExData(data),
    ]));
    const chart = firstChild(root, 'chart') ?? firstDescendant(root, 'chart');
    const plotArea = firstChild(chart, 'plotArea');
    const region = firstChild(plotArea, 'plotAreaRegion');
    const plotMap = new Map<OfficeWordChartPlotType, OfficeWordChartPlot>();
    childElements(region, 'series').forEach((element, index) => {
        const type = CHARTEX_PLOTS.get(valueOf(element, 'layoutId') ?? '') ?? 'unknown';
        const series = parseChartExSeries(element, index, dataById);
        const existing = plotMap.get(type);
        if (existing) {
            existing.series.push(series);
            for (const axisId of childElements(element, 'axisId').map(textValue).filter(isString)) {
                if (!existing.axisIds.includes(axisId))
                    existing.axisIds.push(axisId);
            }
            return;
        }
        plotMap.set(type, {
            type: type,
            axisIds: childElements(element, 'axisId').map(textValue).filter(isString),
            series: [series],
        });
    });
    const legendElement = firstChild(chart, 'legend');
    const legendPosition = chartLegendPosition(valueOf(legendElement, 'pos'));
    const legendOverlay = booleanAttribute(legendElement, 'overlay');
    const title = drawingText(firstChild(chart, 'title'));
    return {
        format: 'chartex',
        ...(title ? { title } : {}),
        plots: [...plotMap.values()],
        axes: childElements(plotArea, 'axis').map(parseChartExAxis),
        ...(legendElement ? {
            legend: {
                ...(legendPosition ? { position: legendPosition } : {}),
                ...(legendOverlay === undefined ? {} : { overlay: legendOverlay }),
            },
        } : {}),
    };
}
function parseChartExData(element: OoxmlXmlElement): ChartExData {
    const result: {
    category?: ChartExDimensionData;
    value?: ChartExDimensionData;
    x?: ChartExDimensionData;
    y?: ChartExDimensionData;
    size?: ChartExDimensionData;
  } = {};
    for (const dimension of childElements(element)) {
        const type = valueOf(dimension, 'type');
        if (dimension.name.localName === 'strDim' && type === 'cat') {
            result.category = parseChartExDimension(dimension, false);
        }
        else if (dimension.name.localName === 'numDim' && (type === 'val' || type === 'x' || type === 'y' || type === 'size')) {
            const key = type === 'val' ? 'value' : type;
            result[key] = parseChartExDimension(dimension, true);
        }
    }
    return result;
}
function parseChartExDimension(element: OoxmlXmlElement, numeric: boolean): ChartExDimensionData {
    const levels = childElements(element, 'lvl').map((level) => childElements(level, 'pt')
        .sort((left, right) => (integerAttribute(left, 'idx') ?? 0) - (integerAttribute(right, 'idx') ?? 0))
        .map((point) => numeric ? Number(textValue(point)) : textValue(point))
        .filter((value) => typeof value === 'string' || Number.isFinite(value)));
    const firstLevel = childElements(element, 'lvl')[0];
    const formula = textValue(firstChild(element, 'f')) || undefined;
    const numberFormat = valueOf(firstLevel, 'formatCode');
    return {
        ...(formula ? { formula } : {}),
        levels,
        ...(numberFormat ? { numberFormat } : {}),
    };
}
function parseChartExSeries(element: OoxmlXmlElement, index: number, dataById: ReadonlyMap<string, ChartExData>): OfficeWordChartSeries {
    const dataId = valueOf(firstChild(element, 'dataId'));
    const data = dataById.get(dataId ?? '');
    const categories = data?.category?.levels ?? [];
    const categoryCount = Math.max(0, ...categories.map((level) => level.length));
    const nameSource = firstChild(element, 'tx');
    const name = drawingText(nameSource);
    const nameFormula = textValue(firstDescendant(nameSource, 'f')) || undefined;
    const hidden = booleanAttribute(element, 'hidden');
    const ownerIndex = integerAttribute(element, 'ownerIdx');
    const uniqueId = valueOf(element, 'uniqueId');
    const layoutProperties = parseChartExLayoutProperties(firstChild(element, 'layoutPr'));
    return {
        index,
        order: index,
        ...(dataId ? { dataId } : {}),
        ...(uniqueId ? { uniqueId } : {}),
        ...(hidden === undefined ? {} : { hidden }),
        ...(ownerIndex === undefined ? {} : { ownerIndex }),
        ...(name ? { name } : {}),
        ...(nameFormula ? { nameFormula } : {}),
        ...(data?.category?.formula ? { categoryFormula: data.category.formula } : {}),
        ...(data?.value?.formula ? { valueFormula: data.value.formula } : {}),
        ...(data?.x?.formula ? { xFormula: data.x.formula } : {}),
        ...(data?.y?.formula ? { yFormula: data.y.formula } : {}),
        ...(data?.size?.formula ? { bubbleSizeFormula: data.size.formula } : {}),
        categories: Array.from({ length: categoryCount }, (_, categoryIndex) => categories
            .map((level) => level[categoryIndex])
            .filter((value) => value !== undefined && value !== '')
            .join(' / ')),
        ...(categories.length ? { categoryLevels: categories.map((level) => level.map(String)) } : {}),
        values: numericChartExValues(data?.value),
        ...(data?.x ? { xValues: numericChartExValues(data.x) } : {}),
        ...(data?.y ? { yValues: numericChartExValues(data.y) } : {}),
        ...(data?.size ? { bubbleSizes: numericChartExValues(data.size) } : {}),
        ...(data?.value?.numberFormat ? { numberFormat: data.value.numberFormat } : {}),
        ...(layoutProperties ? { layoutProperties } : {}),
    };
}
function numericChartExValues(data: ChartExDimensionData | undefined): number[] {
    return (data?.levels[0] ?? []).map(Number).filter(Number.isFinite);
}
function parseChartExLayoutProperties(element: OoxmlXmlElement | undefined): OfficeWordChartSeriesLayoutProperties | undefined {
    if (!element)
        return undefined;
    const visibilityElement = firstChild(element, 'visibility');
    const visibility = visibilityElement ? {
        ...optionalBooleanAttribute(visibilityElement, 'connectorLines'),
        ...optionalBooleanAttribute(visibilityElement, 'meanLine'),
        ...optionalBooleanAttribute(visibilityElement, 'meanMarker'),
        ...optionalBooleanAttribute(visibilityElement, 'nonoutliers', 'nonOutliers'),
        ...optionalBooleanAttribute(visibilityElement, 'outliers'),
    } : undefined;
    const binningElement = firstChild(element, 'binning');
    const binning = binningElement ? {
        ...optionalNumberElement(binningElement, 'binSize'),
        ...optionalNumberElement(binningElement, 'binCount'),
        ...chartExInterval(valueOf(binningElement, 'intervalClosed')),
        ...automaticNumberProperty('underflow', valueOf(binningElement, 'underflow')),
        ...automaticNumberProperty('overflow', valueOf(binningElement, 'overflow')),
    } : undefined;
    const geographyElement = firstChild(element, 'geography');
    const statisticsElement = firstChild(element, 'statistics');
    const quartileMethod = valueOf(statisticsElement, 'quartileMethod');
    const subtotals = childElements(firstChild(element, 'subtotals'), 'idx')
        .map((subtotal) => integerAttribute(subtotal, 'val')).filter(isNumber);
    const result: OfficeWordChartSeriesLayoutProperties = {
        ...stringProperty('parentLabelLayout', valueOf(firstChild(element, 'parentLabelLayout'))),
        ...stringProperty('regionLabelLayout', valueOf(firstChild(element, 'regionLabelLayout'))),
        ...(visibility && Object.keys(visibility).length ? { visibility } : {}),
        ...(firstChild(element, 'aggregation') ? { aggregation: true } : {}),
        ...(binning && Object.keys(binning).length ? { binning } : {}),
        ...(geographyElement ? { geography: {
                ...stringProperty('projectionType', valueOf(geographyElement, 'projectionType')),
                ...stringProperty('viewedRegionType', valueOf(geographyElement, 'viewedRegionType')),
                ...stringProperty('cultureLanguage', valueOf(geographyElement, 'cultureLanguage')),
                ...stringProperty('cultureRegion', valueOf(geographyElement, 'cultureRegion')),
                ...stringProperty('attribution', valueOf(geographyElement, 'attribution')),
            } } : {}),
        ...(quartileMethod === 'inclusive' || quartileMethod === 'exclusive'
            ? { statistics: { quartileMethod } }
            : {}),
        ...(subtotals.length ? { subtotals } : {}),
    };
    return Object.keys(result).length ? result : undefined;
}
function parseChartExAxis(element: OoxmlXmlElement): OfficeWordChartAxis {
    const categoryScaling = firstChild(element, 'catScaling');
    const valueScaling = firstChild(element, 'valScaling');
    const numberFormat = firstChild(element, 'numFmt');
    const gapWidthValue = valueOf(categoryScaling, 'gapWidth');
    const gapWidth = gapWidthValue === 'auto' ? 'auto' : finiteNumber(gapWidthValue);
    const hidden = booleanAttribute(element, 'hidden');
    return {
        id: valueOf(element, 'id') ?? '',
        type: categoryScaling ? 'category' : 'value',
        ...stringProperty('title', drawingText(firstChild(element, 'title'))),
        ...numberProperty('minimum', finiteNumber(valueOf(valueScaling, 'min'))),
        ...numberProperty('maximum', finiteNumber(valueOf(valueScaling, 'max'))),
        ...numberProperty('majorUnit', finiteNumber(valueOf(valueScaling, 'majorUnit'))),
        ...numberProperty('minorUnit', finiteNumber(valueOf(valueScaling, 'minorUnit'))),
        ...stringProperty('numberFormat', valueOf(numberFormat, 'formatCode')),
        ...optionalField('sourceLinked', booleanAttribute(numberFormat, 'sourceLinked')),

        ...(hidden === undefined ? {} : { hidden }),
        ...(gapWidth === undefined ? {} : { gapWidth }),
    };
}
export function parseWordDiagramContent(pkg: OfficePackage<OoxmlXmlDocument>, input: {
    readonly data?: string;
    readonly layout?: string;
    readonly quickStyle?: string;
    readonly colors?: string; drawing?: string; points: readonly OoxmlXmlElement[]; edges: readonly OoxmlXmlElement[] }): OfficeWordDiagramContent | undefined {
    if (!input.data || !pkg.hasPart(input.data))
        return undefined;
    const dataRoot = parsePartRoot(pkg, input.data);
    if (!dataRoot)
        return undefined;
    const drawing = input.drawing;
    const nodes = input.points.map(parseDiagramNode);
    const connections = input.edges.map(parseDiagramConnection);
    const layoutRoot = input.layout ? parsePartRoot(pkg, input.layout) : undefined;
    const styleRoot = input.quickStyle ? parsePartRoot(pkg, input.quickStyle) : undefined;
    const colorsRoot = input.colors ? parsePartRoot(pkg, input.colors) : undefined;
    const algorithm = firstDescendant(layoutRoot, 'alg');
    const layoutType = diagramLayoutType(valueOf(algorithm, 'type'));
    const layoutDirection = diagramLayoutDirection(valueOf(descendants(algorithm, 'param').find(param => valueOf(param, 'type') === 'linDir')));
    const layoutName = definitionTitle(layoutRoot);
    const styleName = definitionTitle(styleRoot);
    const colorName = definitionTitle(colorsRoot);
    return {
        parts: {
            data: input.data,
            ...(input.layout ? { layout: input.layout } : {}),
            ...(input.quickStyle ? { quickStyle: input.quickStyle } : {}),
            ...(input.colors ? { colors: input.colors } : {}),
            ...(drawing ? { drawing } : {}),
        },
        ...(layoutName ? { layoutName } : {}),
        ...(layoutType ? { layoutType } : {}),
        ...(layoutDirection ? { layoutDirection } : {}),
        ...(styleName ? { styleName } : {}),
        ...(colorName ? { colorName } : {}),
        nodes,
        connections,
    };
}
function parseChartPlot(element: OoxmlXmlElement): XlsxChartPlot {
    const type = CHART_PLOTS.get(element.name.localName) ?? 'unknown';
    const directionValue = valueOf(firstChild(element, 'barDir'));
    const grouping = valueOf(firstChild(element, 'grouping'));
    const scatterStyle = valueOf(firstChild(element, 'scatterStyle'));
    const radarStyle = valueOf(firstChild(element, 'radarStyle'));
    const hole = firstChild(element, 'holeSize');
    const holeSize = hole && finiteNumber(valueOf(hole)?.replace(/%$/u, ''));
    const firstSliceAngle = numberValue(firstChild(element, 'firstSliceAng'));
    const varyColors = booleanValue(firstChild(element, 'varyColors'));
    const labels = firstChild(element, 'dLbls');
    return {
        type,
        ...(directionValue === 'bar' || directionValue === 'col'
            ? { direction: directionValue === 'col' ? 'column' : 'bar' }
            : {}),
        ...(grouping ? { grouping } : {}),
        ...(scatterStyle ? { scatterStyle } : {}),
        ...(firstChild(element,'marker')?{markers:booleanValue(firstChild(element,'marker'))}:{}),
        ...(firstChild(element,'ofPieType')?{pieVariant:valueOf(firstChild(element,'ofPieType'))}:{}),
        ...(element.name.localName==='pie3DChart'?{pieVariant:'3d'}:{}),
        ...(firstChild(element,'upDownBars')?{barGap:Number(String(valueOf(firstChild(firstChild(element,'upDownBars'),'gapWidth'))??150).replace('%',''))}:{}),
        ...Object.fromEntries(['dropLines','hiLowLines','upDownBars'].filter(key=>firstChild(element,key)).map(key=>[key,true])),
        ...(radarStyle ? { radarStyle } : {}),
        ...(holeSize === undefined ? {} : { holeSize }),
        ...(firstSliceAngle === undefined ? {} : { firstSliceAngle }),
        ...(varyColors === undefined ? {} : { varyColors }),
        ...(labels ? { dataLabels: parseSeriesLabels(labels) } : {}),
        axisIds: childElements(element, 'axId').map((axis) => valueOf(axis)).filter(isString),
        series: childElements(element, 'ser').map(parseChartSeries),
    };
}
function parseChartSeries(element: OoxmlXmlElement): XlsxChartSeries {
    const nameSource = firstChild(element, 'tx');
    const categorySource = firstChild(element, 'cat');
    const valueSource = firstChild(element, 'val');
    const xSource = firstChild(element, 'xVal');
    const ySource = firstChild(element, 'yVal');
    const bubbleSource = firstChild(element, 'bubbleSize');
    const nameData = referenceData(nameSource, 'string');
    const categoryData = referenceData(categorySource, 'category');
    const valueData = referenceData(valueSource, 'number');
    const xData = referenceData(xSource, 'number');
    const yData = referenceData(ySource, 'number');
    const bubbleData = referenceData(bubbleSource, 'number');
    const sparsePoints=Object.fromEntries(Object.entries({categories:categoryData,values:valueData,xValues:xData,yValues:yData,bubbleSizes:bubbleData})
        .flatMap(([key,data])=>data.sparse?[ [key,data.sparse] ]:[]));
    const smooth = booleanValue(firstChild(element, 'smooth'));
    const marker = valueOf(firstDescendant(firstChild(element, 'marker'), 'symbol'));
    const trendlines = childElements(element, 'trendline').map(line => ({
        type: valueOf(firstChild(line, 'trendlineType')), displayEquation: booleanValue(firstChild(line, 'dispEq')) === true,
        equationLabel: drawingText(firstChild(line, 'trendlineLbl')), intercept: numberValue(firstChild(line, 'intercept')),
        name: textValue(firstChild(line, 'name')) || undefined, order: integerValue(firstChild(line, 'order')),
        period: integerValue(firstChild(line, 'period')), forward: numberValue(firstChild(line, 'forward')),
        backward: numberValue(firstChild(line, 'backward')), displayRSquared: booleanValue(firstChild(line, 'dispRSqr')) === true,
    }));
    const labels = firstChild(element, 'dLbls');
    const errors = childElements(element, 'errBars').map(item => ({ direction: valueOf(firstChild(item, 'errDir')) ?? 'y',
        sign: valueOf(firstChild(item, 'errBarType')), type: valueOf(firstChild(item, 'errValType')), amount: numberValue(firstChild(item, 'val')),
        endCaps: booleanValue(firstChild(item, 'noEndCap')) !== true,
        ...(firstChild(item, 'plus') ? { plus: referenceData(firstChild(item, 'plus'), 'number') } : {}),
        ...(firstChild(item, 'minus') ? { minus: referenceData(firstChild(item, 'minus'), 'number') } : {}) }));
    return {
        ...chartColors(element),
        pointColors:Object.fromEntries(childElements(element,'dPt').map(n=>{
            const source=descendants(n,'sourcePoint').find(item=>item.name.namespaceUri==='urn:mokrew:xlsx:source-point:1');
            return [String(integerValue(source)??integerValue(firstChild(n,'idx'))),chartColors(n)] as const;
        })),
        index: integerValue(firstChild(element, 'idx')) ?? 0,
        order: integerValue(firstChild(element, 'order')) ?? 0,
        ...(nameData.values[0] ? { name: String(nameData.values[0]) } : {}),
        ...(nameData.formula ? { nameFormula: nameData.formula } : {}),
        ...(categoryData.formula ? { categoryFormula: categoryData.formula } : {}),
        ...(valueData.formula ? { valueFormula: valueData.formula } : {}),
        ...(xData.formula ? { xFormula: xData.formula } : {}),
        ...(yData.formula ? { yFormula: yData.formula } : {}),
        ...(bubbleData.formula ? { bubbleSizeFormula: bubbleData.formula } : {}),
        categories: categoryData.values.map(String),
        values: valueData.values,
        ...(Object.keys(sparsePoints).length?{sparsePoints}:{}),
        ...(xData.values.length ? { xValues: xData.values } : {}),
        ...(yData.values.length ? { yValues: yData.values } : {}),
        ...(bubbleData.values.length ? { bubbleSizes: bubbleData.values } : {}),
        ...(valueData.numberFormat ? { numberFormat: valueData.numberFormat } : {}),
        ...(smooth === undefined ? {} : { smooth }),
        ...(marker ? { marker } : {}),
        ...(trendlines.length ? { trendlines } : {}),
        ...(labels ? { dataLabels: parseSeriesLabels(labels) } : {}),
        ...(errors.length ? { errorBars: errors } : {}),
    };
}
function parseSeriesLabels(labels: OoxmlXmlElement) {
    const points = childElements(labels, 'dLbl').map(label => ({ index: integerValue(firstChild(label, 'idx')),
        ...(firstChild(label,'showVal')?{showValue:booleanValue(firstChild(label,'showVal'))===true}:{}),
        ...(firstChild(label,'showCatName')?{showCategory:booleanValue(firstChild(label,'showCatName'))===true}:{}),
        textSource: chartTextSource(label), hidden: booleanValue(firstChild(label, 'delete')) === true, position: valueOf(firstChild(label, 'dLblPos')) }));
    return {
        position: valueOf(firstChild(labels, 'dLblPos')),
        hidden: booleanValue(firstChild(labels, 'delete')) === true,
        showValue: booleanValue(firstChild(labels, 'showVal')) === true,
        ...(firstChild(labels, 'showPercent') && {showPercent: booleanValue(firstChild(labels, 'showPercent')) === true}),
        showCategory: booleanValue(firstChild(labels, 'showCatName')) === true,
        showSeries: booleanValue(firstChild(labels, 'showSerName')) === true,
        separator: textValue(firstChild(labels, 'separator')) || undefined,
        ...(points.length ? { points } : {}),
    };
}
function chartTextSource(element: OoxmlXmlElement | undefined) {
    const text = firstChild(element, 'tx');
    if (!text) return undefined;
    const reference = referenceData(text, 'string');
    const value = reference.values[0] ?? drawingText(text);
    if (reference.formula) return { type: 'reference', formula: reference.formula, ...optionalField('value', value) };
    if (value) return { type: 'literal', value };
    return undefined;
}
function parseChartAxis(element: OoxmlXmlElement): OfficeWordChartAxis {
    const id = valueOf(firstChild(element, 'axId')) ?? '';
    const position = chartAxisPosition(valueOf(firstChild(element, 'axPos')));
    const title = drawingText(firstChild(element, 'title'));
    const crossesAxisId = valueOf(firstChild(element, 'crossAx'));
    const scaling = firstChild(element, 'scaling');
    const minimum = numberValue(firstChild(scaling, 'min'));
    const maximum = numberValue(firstChild(scaling, 'max'));
    const logarithmicBase = numberValue(firstChild(scaling, 'logBase'));
    const reversed = valueOf(firstChild(scaling, 'orientation')) === 'maxMin';
    const majorUnit = numberValue(firstChild(element, 'majorUnit'));
    const minorUnit = numberValue(firstChild(element, 'minorUnit'));
    const numberFormat = firstChild(element, 'numFmt');
    const numberFormatCode = valueOf(numberFormat, 'formatCode');
    const sourceLinked = booleanAttribute(numberFormat, 'sourceLinked');
    return {
        id,
        ...(booleanValue(firstChild(element, 'delete')) === true ? { hidden: true } : {}),
        majorGridlines:Boolean(firstChild(element,'majorGridlines')),
        ...(firstChild(element,'minorGridlines')?{minorGridlines:true}:{}),
        ...(chartColors(element).lineColor?{lineColor:chartColors(element).lineColor}:{}),
        ...(chartColors(firstChild(element,'majorGridlines')).lineColor?{gridColor:chartColors(firstChild(element,'majorGridlines')).lineColor}:{}),
        type: AXIS_TYPES.get(element.name.localName) ?? 'value',
        ...(position ? { position } : {}),
        ...(title ? { title } : {}),
        ...(crossesAxisId ? { crossesAxisId } : {}),
        ...(minimum === undefined ? {} : { minimum }),
        ...(maximum === undefined ? {} : { maximum }),
        ...(majorUnit === undefined ? {} : { majorUnit }),
        ...(minorUnit === undefined ? {} : { minorUnit }),
        ...(numberFormatCode ? { numberFormat: numberFormatCode } : {}),
        ...(sourceLinked === undefined ? {} : { sourceLinked }),
        ...(reversed ? { reversed: true } : {}),
        ...(logarithmicBase === undefined ? {} : { logarithmicBase }),
    };
}
function parseDiagramNode(element: OoxmlXmlElement): OfficeWordDiagramNode {
    const properties = firstChild(element, 'prSet');
    const rawType = valueOf(element, 'type');
    return {
        id: valueOf(element, 'modelId') ?? '',
        type: diagramNodeType(rawType),
        ...stringProperty('connectionId',valueOf(element,'cxnId')),
        ...optionalBooleanAttribute(properties,'coherent3DOff','coherent3DOff'),
        text: descendants(firstChild(element, 't'), 't').map(textValue).join(''),
        ...stringProperty('presentationAssociationId', valueOf(properties, 'presAssocID')),
        ...stringProperty('styleLabel', valueOf(properties, 'styleLbl')),
        ...optionalField('placeholder', booleanAttribute(properties, 'phldr')),

    };
}
function parseDiagramConnection(element: OoxmlXmlElement): OfficeWordDiagramConnection {
    const sourceOrder = integerAttribute(element, 'srcOrd');
    const destinationOrder = integerAttribute(element, 'destOrd');
    return {
        id: valueOf(element, 'modelId') ?? '',
        type: diagramConnectionType(valueOf(element, 'type') ?? 'parOf'),
        ...stringProperty('parentTransitionId',valueOf(element,'parTransId')),
        ...stringProperty('siblingTransitionId',valueOf(element,'sibTransId')),
        sourceId: valueOf(element, 'srcId') ?? '',
        destinationId: valueOf(element, 'destId') ?? '',
        ...(sourceOrder === undefined ? {} : { sourceOrder }),
        ...(destinationOrder === undefined ? {} : { destinationOrder }),
    };
}
type ChartReference<T> = {
    formula?: string; values: T[]; numberFormat?: string;
    sparse?: {count:number; indices:number[]};
};
// An empty numeric cache slot still occupies its source index.
function referenceData(element: OoxmlXmlElement | undefined, kind: 'number'): ChartReference<number | undefined>;
function referenceData(element: OoxmlXmlElement | undefined, kind: 'category' | 'string'): ChartReference<string>;
function referenceData(element: OoxmlXmlElement | undefined, kind: 'category' | 'number' | 'string'): ChartReference<number | string | undefined> {
    if (!element)
        return { values: [] };
    const direct = kind === 'string' && firstChild(element, 'v');
    if (direct) return { values: [textValue(direct)] };
    const formula = textValue(firstDescendant(element, 'f')) || undefined;
    const cache = firstDescendant(element, 'numCache')
        ?? firstDescendant(element, 'strCache')
        ?? firstDescendant(element, 'numLit')
        ?? firstDescendant(element, 'strLit')
        ?? firstDescendant(element, 'multiLvlStrCache');
    const numberFormat = textValue(firstChild(cache, 'formatCode')) || undefined;
    const pointGroups = cache?.name.localName === 'multiLvlStrCache'
        ? childElements(cache, 'lvl')
        : cache ? [cache] : [];
    const pointMaps = pointGroups.map((group) => new Map(childElements(group, 'pt').map((point, index) => [
        integerAttribute(point, 'idx') ?? index,
        textValue(firstChild(point, 'v')),
    ])));
    const seen = [...new Set(pointMaps.flatMap((points) => [...points.keys()]))].filter(index => index >= 0).sort((left, right) => left - right);
    const count = Math.max(integerValue(firstChild(cache, 'ptCount')) ?? 0, (seen.at(-1) ?? -1) + 1);
    const indexes = count <= 10_000 ? Array.from({length:count},(_,index)=>index) : seen;
    const values = indexes.map(index => {
        const parts = pointMaps.map(points => points.get(index)).filter(isString);
        const value = parts.join(pointMaps.length > 1 ? ' / ' : '');
        return kind === 'number' ? finiteNumber(value) : value;
    });
    return {
        ...(formula ? { formula } : {}),
        values,
        ...(seen.length<count&&{sparse:{count,indices:seen}}),
        ...(numberFormat ? { numberFormat } : {}),
    };
}
function definitionTitle(root: OoxmlXmlElement | undefined): string | undefined {
    const title = firstDescendant(root, 'title');
    return valueOf(title) ?? (textValue(title) || undefined);
}
function drawingText(element: OoxmlXmlElement | undefined) {
    if (!element)
        return undefined;
    const text = descendants(element, 't').map(textValue).join('')
        || descendants(element, 'v').map(textValue).join('');
    return text || undefined;
}
function chartLegendPosition(value: string | undefined): NonNullable<OfficeWordChartContent['legend']>['position'] {
    return value === 'b' ? 'bottom'
        : value === 'l' ? 'left'
            : value === 'r' ? 'right'
                : value === 't' ? 'top'
                    : value === 'tr' ? 'top-right'
                        : undefined;
}
function chartAxisPosition(value: string | undefined): OfficeWordChartAxis['position'] {
    return value === 'b' ? 'bottom'
        : value === 'l' ? 'left'
            : value === 'r' ? 'right'
                : value === 't' ? 'top'
                    : undefined;
}
function diagramNodeType(value: string | undefined): OfficeWordDiagramNode['type'] {
    if (!value || value === 'node')
        return 'node';
    if (value === 'asst')
        return 'assistant';
    if (value === 'doc')
        return 'document';
    if (value === 'norm')
        return 'normal';
    if (value === 'pres')
        return 'presentation';
    if (value === 'sibTrans')
        return 'sibling-transition';
    if (value === 'parTrans')
        return 'parent-transition';
    return 'unknown';
}
function diagramConnectionType(value: string | undefined): OfficeWordDiagramConnection['type'] {
    if (value === 'parOf')
        return 'parent-of';
    if (value === 'presOf')
        return 'presentation-of';
    if (value === 'presParOf')
        return 'presentation-parent-of';
    return 'unknown';
}
function diagramLayoutType(value: string | undefined): OfficeWordDiagramContent['layoutType'] {
    if (value === 'comp')
        return 'composite';
    if (value === 'cycle')
        return 'cycle';
    if (value === 'hierRoot' || value === 'hierChild')
        return 'hierarchy';
    if (value === 'lin')
        return 'linear';
    if (value === 'pyra')
        return 'pyramid';
    if (value === 'snake')
        return 'snake';
    if (value === 'sp')
        return 'space';
    return value ? 'unknown' : undefined;
}
function diagramLayoutDirection(value: string | undefined): OfficeWordDiagramContent['layoutDirection'] {
    return value === 'fromB' ? 'bottom-to-top'
        : value === 'fromL' ? 'left-to-right'
            : value === 'fromR' ? 'right-to-left'
                : value === 'fromT' ? 'top-to-bottom'
                    : undefined;
}
function firstElement(parent: OoxmlXmlDocument) {
    return parent.children.find((node) => node.kind === 'element');
}
function childElements(parent: OoxmlXmlParent | undefined, localName?: string): OoxmlXmlElement[] {
    if (!parent)
        return [];
    return parent.children.filter((node):node is OoxmlXmlElement => (node.kind === 'element' && (!localName || node.name.localName === localName)
        && (parent.kind!=='element' || parent.name.namespaceUri !== chartExNamespace || chartExVocabularies.has(node.name.namespaceUri))));
}
function firstChild(parent: OoxmlXmlElement | undefined, localName: string) {
    return childElements(parent, localName)[0];
}
function descendants(parent: OoxmlXmlParent | undefined, localName: string): OoxmlXmlElement[] {
    if (!parent)
        return [];
    const result: OoxmlXmlElement[] = [];
    for (const child of childElements(parent)) {
        if (child.name.localName === localName)
            result.push(child);
        result.push(...descendants(child, localName));
    }
    return result;
}
function firstDescendant(parent: OoxmlXmlParent | undefined, localName: string): OoxmlXmlElement | undefined {
    return descendants(parent, localName)[0];
}
function textValue(element: OoxmlXmlElement | undefined): string {
    if (!element)
        return '';
    return element.children.map((node) => node.kind === 'text' || node.kind === 'cdata'
        ? node.value
        : node.kind === 'element' ? textValue(node) : '').join('');
}
function valueOf(element: OoxmlXmlElement | undefined, attribute = 'val') {
    return getOoxmlAttribute(element, undefined, attribute);
}
function numberValue(element: OoxmlXmlElement | undefined) {
    const value = Number(valueOf(element));
    return Number.isFinite(value) ? value : undefined;
}
function integerValue(element: OoxmlXmlElement | undefined) {
    const value = numberValue(element);
    return value === undefined ? undefined : Math.trunc(value);
}
function integerAttribute(element: OoxmlXmlElement | undefined, name: string): number | undefined {
    const value = Number(valueOf(element, name));
    return Number.isInteger(value) ? value : undefined;
}
function booleanValue(element: OoxmlXmlElement | undefined) {
    if (!element)
        return undefined;
    return booleanLexical(valueOf(element) ?? '1');
}
function booleanAttribute(element: OoxmlXmlElement | undefined, name: string): boolean | undefined {
    if (!element)
        return undefined;
    const value = valueOf(element, name);
    return (value === undefined ? undefined : booleanLexical(value));
}
function booleanLexical(value: string): boolean {
    return value !== '0' && value !== 'false' && value !== 'off';
}
function parsePartRoot(pkg: OfficePackage<OoxmlXmlDocument>, partPath: string): OoxmlXmlElement | undefined {
    if (pkg.readXmlPart && pkg.hasPart(partPath)) return firstElement(pkg.readXmlPart(partPath));
    const xml = pkg.readText(partPath);
    return xml ? firstElement(parseOoxmlXml(xml)) : undefined;
}
function stringProperty<Key extends string>(key: Key, value: string | undefined): Record<Key, string> | object {
    return value ? { [key]: value } : {};
}
function numberProperty<Key extends string>(key: Key, value: number | undefined): Record<Key, number> | object {
    return value === undefined ? {} : { [key]: value };
}
function optionalBooleanAttribute(element: OoxmlXmlElement | undefined, attribute: string, outputName = attribute): Record<string, boolean> | object {
    const value = booleanAttribute(element, attribute);
    return value === undefined ? {} : { [outputName]: value };
}
function optionalNumberElement(parent: OoxmlXmlElement, localName: string): Record<string, number> | object {
    const element = firstChild(parent, localName);
    const value = finiteNumber(element ? textValue(element) || valueOf(element) : undefined);
    return value === undefined ? {} : { [localName]: value };
}
function chartExInterval(value: string | undefined): { intervalClosed?: 'left' | 'right' } {
    return value === 'l' ? { intervalClosed: 'left' }
        : value === 'r' ? { intervalClosed: 'right' }
            : {};
}
function automaticNumberProperty<Key extends string>(key: Key, value: string | undefined): Partial<Record<Key, number | 'auto'>> {
    const result: Partial<Record<Key, number | 'auto'>> = {};
        const number = value === 'auto' ? value : finiteNumber(value);
    if (number !== undefined) result[key] = number;
    return result;
}
function finiteNumber(value: string | number | undefined): number | undefined {
    if (value === undefined || typeof value==='string' && value.trim() === '')
        return undefined;
    const number = Number(value);
    return (Number.isFinite(number) ? number : undefined);
}
function isString(value: unknown) {
    return typeof value === 'string';
}
function isNumber(value: number | undefined): value is number {
    return typeof value === 'number' && Number.isFinite(value);
}

function chartColors(element: OoxmlXmlElement | undefined){
    const shape=firstChild(element,'spPr');
    const color=(node: OoxmlXmlElement | undefined)=>{
        const value=valueOf(firstChild(firstChild(node,'solidFill'),'srgbClr'));
        return /^[a-f0-9]{6}$/iu.test(value??'')?'#'+value:undefined;
    };
    return {...optionalField('fillColor', color(shape)),...optionalField('lineColor', color(firstChild(shape,'ln'))),
      ...(firstChild(firstChild(shape,'effectLst'),'outerShdw')?{shadow:true}:{})};
}

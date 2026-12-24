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
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  OfficePackage, OfficeWordChartAxis, OfficeWordChartContent,
  OfficeWordChartPlot, OfficeWordChartPlotType, OfficeWordChartSeries,
  OfficeWordChartSeriesLayoutProperties, OfficeWordDiagramConnection, OfficeWordDiagramContent,
  OfficeWordDiagramNode, OoxmlXmlElement, OoxmlXmlParent,
} from '@mokrew/document/opc/ooxml/index';
import { varyChartPoints } from '../compatibility/chartColors.js';
import { OOXML_NAMESPACE, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { parseInkMl } from '@mokrew/document/opc/ooxml/ink-ml';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
import { diagramSources, diagramDefinition } from '../wordDiagramOptions.js';
import { chartDrawingLink, chartDrawingMembers } from '../wordChartDrawing.js';
import { chartDrawingOptions, themeDrawingOptions } from '../wordDrawingOptions.js';
import { categoryAlternative } from '../wordChartPointExtensions.js';
import { officeChartExtensions } from '../wordChartExtensions.js';
import { readWordChartStyle, chartTheme } from './wordChartStyle.js';
import { chartExCanDraw } from './wordChartEx.js';
import { wordBoolean } from './wordSchemaValues.js';
import { filteredChartSeries, filteredChartCaptions, chartFilterReferences } from '../wordChartFilters.js';
import { wordChartOptions } from '../wordChartOptions.js';
import { chartWorkbook } from '@mokrew/document/drawing/chart-workbook';
import { paint, readWordDiagramCache, readWordDrawingPartRoot } from './wordDiagramDrawing.js';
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
const AXIS_TYPES = new Map<string, OfficeWordChartAxis['type']>([
    ['catAx', 'category'],
    ['dateAx', 'date'],
    ['serAx', 'series'],
    ['valAx', 'value'],
]);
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
export function parseWordChartContent(pkg: OfficePackage, partPath: string, palette: Record<string, string> = {}): (OfficeWordChartContent & {options?:ReturnType<typeof wordChartOptions>; drawingOptions?: ReturnType<typeof chartDrawingOptions>}) | undefined {
    if (!pkg.hasPart(partPath) || !pkg.readXmlPart)
        return undefined;
    const root = firstElement(pkg.readXmlPart(partPath).tree);
    if (!root) return undefined;
    if (root?.name.namespaceUri === 'http://schemas.microsoft.com/office/drawing/2014/chartex') {
        return parseChartExContent(root);
    }
    const relationships = pkg.relationshipsBySource
        ? pkg.relationshipsBySource.get(partPath) ?? []
        : [...parseRelationships(pkg, partPath).values()].map(relationship => ({
            ...relationship, resolvedTarget: relationship.target,
        }));
    const link = root && chartDrawingLink(root);
    let userShapes: OfficeWordChartContent['userShapes'];
    if (link) {
        const relation = relationships.find((item)=>item.id===link.id);
        const part = relation?.targetMode!=='External' && relation?.type===link.type && relation.resolvedTarget;
        userShapes = {relationshipId:link.id};
        if (!part || !pkg.hasPart(part)) userShapes.issue = 'chart-drawing-relationship';
        else {
            userShapes.partPath=part;
            try {
                const source = pkg.readXmlPart(part).tree;
                userShapes.members=chartDrawingMembers(firstElement(source) as Parameters<typeof chartDrawingMembers>[0],root.name.namespaceUri,id=>{
                    const references=pkg.relationshipsBySource ? pkg.relationshipsBySource.get(part) ?? []
                        : [...parseRelationships(pkg,part).values()].map(rel=>({...rel,resolvedTarget:rel.target}));
                    const matches=references.filter((r)=>r.id===id);
                    const link=matches[0],target=link?.resolvedTarget;
                    const rel=root.name.namespaceUri===OOXML_NAMESPACE.strictChart?OOXML_NAMESPACE.strictRelationshipAttributes:OOXML_NAMESPACE.relationshipAttributes;
                    if (matches.length!==1 || !link || link.targetMode==='External' || link.type!==rel+'/customXml' ||
                        !target || !pkg.readXmlPart || !pkg.hasPart(target) || pkg.partTypes?.get(target)!=='application/inkml+xml') return;
                    const model=parseInkMl(pkg.readXmlPart(target).tree,target);
                    if (model?.traces.length) return model;
                });
            } catch { userShapes.issue='chart-drawing-structure' }
        }
    }
    const drawingOptions=chartDrawingOptions(root as Parameters<typeof chartDrawingOptions>[0]);
    const overrides=relationships.filter((r)=>r.type?.endsWith('/themeOverride'));
    if(overrides.length===1){
        const strict=root.name.namespaceUri===OOXML_NAMESPACE.strictChart;
        const ns=strict?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
        const rel=strict?OOXML_NAMESPACE.strictRelationshipAttributes:OOXML_NAMESPACE.relationshipAttributes;
        const target=itemAt(overrides, 0);
        if(target.targetMode!=='External' && target.type===rel+'/themeOverride'
            && target.resolvedTarget && pkg.hasPart(target.resolvedTarget)) {
            try {
                const document=pkg.readXmlPart(target.resolvedTarget).tree;
                const host=firstElement(document);
                if(host?.name.localName==='themeOverride' && host.name.namespaceUri===ns){
                    palette = chartTheme(host as Parameters<typeof chartTheme>[0], palette);
                    for (const option of themeDrawingOptions(host))drawingOptions.push(option);
                }
            } catch { /* Leave unreadable optional parts intact for schema diagnostics. */ }
        }
    }
    const data = chartWorkbook(root, relationships as Parameters<typeof chartWorkbook>[1]);
    const workbook = data?.kind === 'embedded' && !pkg.hasPart(data.partPath)
        ? { kind: 'missing', relationshipId: data.relationshipId, partPath: data.partPath } : data;
    const chart = firstDescendant(root, 'chart') ?? root;
    const plotArea = firstDescendant(chart, 'plotArea');
    const plots = childElements(plotArea)
        .filter((element) => CHART_PLOTS.has(element.name.localName))
        .map(element => parseChartPlot(element, palette));
    const axes = childElements(plotArea)
        .filter((element) => AXIS_TYPES.has(element.name.localName))
        .map(parseChartAxis);
    const title = drawingText(firstChild(chart, 'title'));
    const legendElement = firstChild(chart, 'legend');
    const position = firstChild(legendElement, 'legendPos');
    const legendPosition = position && chartLegendPosition(valueOf(position) ?? 'r');
    const legendOverlay = booleanValue(firstChild(legendElement, 'overlay'));
    const plotVisibleOnly = booleanValue(firstChild(chart, 'plotVisOnly'));
    const blanks = firstChild(chart, 'dispBlanksAs');
    const displayBlanksAs = blanks && (valueOf(blanks) ?? 'zero');
    const extensions = officeChartExtensions(root as Parameters<typeof officeChartExtensions>[0]);
    // Keep the cycle separate from dPt overrides, including gaps in sparse caches.
    const vary = varyChartPoints(plots);
    const slots = plots.reduce((count,plot) => Math.max(count, vary || plot.type === 'pie'
        ? plot.series[0]?.valuePointCount ?? plot.series[0]?.values?.length ?? 0 : plot.series.length), 0);
    const styles = readWordChartStyle(pkg as Parameters<typeof readWordChartStyle>[0], relationships, palette, slots);
    const cycle = 'colorStyle' in styles ? styles.colorStyle?.cycle : undefined;
    const pointPalette = vary && (cycle?.length ? cycle : Array.from({ length: 6 }, (_, index) => {
        const color = palette['accent' + (index + 1)];
        return color && '#' + color;
    }));
    return {
        format: 'classic',
        ...styles,
        ...(pointPalette && { pointPalette }),
        ...(extensions.length ? {extensions} : {}),
        options: wordChartOptions(root as Parameters<typeof wordChartOptions>[0]),
        drawingOptions,
        ...(userShapes ? { userShapes } : {}),
        ...(title ? { title } : {}),
        ...(workbook ? { workbook } : {}),
        plots,
        axes,
        ...(legendElement ? {
            legend: {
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
            type,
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
        ...(chartExCanDraw(root) ? {renderAs:'clustered-column'} : {}),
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
type ChartExDimensionData = { formula?: string; levels: {index:number;value:string|number}[][]; count:number; numberFormat?:string };
type ChartExData = Partial<Record<'category' | 'value' | 'x' | 'y' | 'size', ChartExDimensionData>>;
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
        else if (dimension.name.localName === 'numDim' && type && ['val', 'x', 'y', 'size'].includes(type)) {
            const key = type === 'val' ? 'value' : type;
            result[key as keyof typeof result] = parseChartExDimension(dimension, true);
        }
    }
    return result;
}
function parseChartExDimension(element: OoxmlXmlElement, numeric: boolean): ChartExDimensionData {
    // A missing pt index is a hole, not a shift of later values. Keep
    // explicit indexes compact even for a very large declared ptCount.
    let count=0;
    const levels=childElements(element,'lvl').map(level=>{
        count=Math.max(count,integerAttribute(level,'ptCount')??0);
        const slots=new Map<number,string|number>();
        for (const point of childElements(level,'pt')) {
            const index=integerAttribute(point,'idx'), text=textValue(point);
            if (index === undefined || !Number.isInteger(index) || index<0 || index>0xffffffff ||
                numeric && (!text?.trim() || !Number.isFinite(Number(text)))) continue;
            slots.set(index,numeric ? Number(text) : text);
            count=Math.max(count,index+1);
        }
        return [...slots].sort(([a],[b])=>a-b).map(([index,value])=>({index,value}));
    });
    const firstLevel = childElements(element, 'lvl')[0];
    const formula = textValue(firstChild(element, 'f')) || undefined;
    const numberFormat = valueOf(firstLevel, 'formatCode');
    return {
        ...(formula ? { formula } : {}),
        levels, count,
        ...(numberFormat ? { numberFormat } : {}),
    };
}
function parseChartExSeries(element: OoxmlXmlElement, index: number, dataById: ReadonlyMap<string, ChartExData>): OfficeWordChartSeries {
    const dataId = valueOf(firstChild(element, 'dataId'));
    const data = dataById.get(dataId ?? '');
    const categories = (data?.category?.levels ?? []) as {index:number; value:string|number}[][];
    const labels = new Map<number, (string | number)[]>();
    for (const level of categories) for (const {index,value} of level) {
        const current=labels.get(index)??[];
        if (value!==undefined && value!=='') current.push(value);
        labels.set(index,current);
    }
    const categoryIndexes=[...labels.keys()].sort((a,b)=>a-b);
    const sparse=(key: string,indices: number[],count=indices.length)=>count!==indices.length || indices.some((v,i: number)=>v!==i)
        ? {[key+'Indexes']:indices,[key+'PointCount']:count} : {};
    const numeric=(field: string,key: string,dim: ChartExDimensionData | undefined)=>{
        const points=dim?.levels[0]??[];
        return {[field]:points.map(p=>p.value),...sparse(key,points.map(p=>p.index),dim?.count)};
    };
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
        categories:categoryIndexes.map(i=>(labels.get(i) ?? []).join(' / ')),
        ...(categories.length && data?.category ? {categoryLevels:categories,...sparse('category',categoryIndexes,data.category.count)} : {}),
        ...numeric('values','value',data?.value),
        ...(data?.x ? numeric('xValues','x',data.x) : {}),
        ...(data?.y ? numeric('yValues','y',data.y) : {}),
        ...(data?.size ? numeric('bubbleSizes','bubbleSize',data.size) : {}),
        ...(data?.value?.numberFormat ? { numberFormat: data.value.numberFormat } : {}),
        ...(layoutProperties ? { layoutProperties } : {}),
    };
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
        ...(booleanAttribute(numberFormat, 'sourceLinked') === undefined
            ? {}
            : { sourceLinked: booleanAttribute(numberFormat, 'sourceLinked') }),
        ...(hidden === undefined ? {} : { hidden }),
        ...(gapWidth === undefined ? {} : { gapWidth }),
    };
}
export function parseWordDiagramContent(pkg: OfficePackage, input: {
    readonly data?: string;
    readonly layout?: string;
    readonly quickStyle?: string;
    readonly colors?: string; relationships?: Parameters<typeof readWordDiagramCache>[3]; size?: Parameters<typeof readWordDiagramCache>[4]; palette?: Record<string,string>; namespace?: string }): OfficeWordDiagramContent | undefined {
    if (!input.data || !pkg.hasPart(input.data))
        return undefined;
    const dataRoot = readWordDrawingPartRoot(pkg as Parameters<typeof readWordDrawingPartRoot>[0], input.data);
    if (!dataRoot)
        return undefined;
    const cache = readWordDiagramCache(pkg as Parameters<typeof readWordDiagramCache>[0], input.data, dataRoot, input.relationships ?? new Map<string, import('./wordDiagramDrawing.js').Relation>(), input.size, input.palette);
    const listItems=(list: string,child: string)=>childElements(firstChild(dataRoot as OoxmlXmlParent,list),child).filter(n=>n.name.namespaceUri===dataRoot.name.namespaceUri);
    const nodes = listItems('ptLst','pt').map(parseDiagramNode);
    const connections = listItems('cxnLst','cxn').map(parseDiagramConnection);
    const layoutRoot = input.layout ? readWordDrawingPartRoot(pkg as Parameters<typeof readWordDrawingPartRoot>[0], input.layout) : undefined;
    const styleRoot = input.quickStyle ? readWordDrawingPartRoot(pkg as Parameters<typeof readWordDrawingPartRoot>[0], input.quickStyle) : undefined;
    const colorsRoot = input.colors ? readWordDrawingPartRoot(pkg as Parameters<typeof readWordDrawingPartRoot>[0], input.colors) : undefined;
    const roots={data:dataRoot,layout:layoutRoot,quickStyle:styleRoot,colors:colorsRoot};
    const definitions=diagramSources.filter(source=>input[source.part]).map(source=>
        diagramDefinition(roots[source.part] as Parameters<typeof diagramDefinition>[0],source,input.namespace ?? dataRoot.name.namespaceUri));
    const algorithm = firstDescendant(layoutRoot as OoxmlXmlParent, 'alg');
    const layoutType = diagramLayoutType(valueOf(algorithm, 'type'));
    const layoutDirection = diagramLayoutDirection(valueOf(descendants(algorithm, 'param').find((param) => valueOf(param, 'type') === 'linDir')));
    const layoutName = definitionTitle(layoutRoot as OoxmlXmlElement);
    const styleName = definitionTitle(styleRoot as OoxmlXmlElement);
    const colorName = definitionTitle(colorsRoot as OoxmlXmlElement);
    return {
        parts: {
            data: input.data,
            ...(input.layout ? { layout: input.layout } : {}),
            ...(input.quickStyle ? { quickStyle: input.quickStyle } : {}),
            ...(input.colors ? { colors: input.colors } : {}),
            ...(cache ? { drawing: cache.partPath } : {}),
        },
        definitions,
        ...(layoutName ? { layoutName } : {}),
        ...(layoutType ? { layoutType } : {}),
        ...(layoutDirection ? { layoutDirection } : {}),
        ...(styleName ? { styleName } : {}),
        ...(colorName ? { colorName } : {}),
        nodes,
        connections,
        ...(cache?.drawing?.length ? { cachedDrawing: cache.drawing } : {}),
        ...(cache?.canAppendNode ? { canAppendNode: true } : {}),
        ...(cache?.hierarchy ? { hierarchy: cache.hierarchy } : {}),
    };
}
function chartPercentage(parent: OoxmlXmlElement, tag: string, key: string, fallback: number) {
    const element = firstChild(parent, tag);
    if (!element) return {};
    const value = valueOf(element);
    if (value === undefined) return { [key]: fallback };
    if (!/^[+-]?\d+%?$/u.test(value.trim())) return {};
    const number = Number(value.trim().replace(/%$/u, ''));
    return Number.isSafeInteger(number) ? { [key]: number } : {};
}
// Keep explicit false values. A series can turn off labels inherited
// from the plot, while a point can hide one value or supply its own text.
function chartLabels(host: OoxmlXmlElement) {
    const child = (node: OoxmlXmlElement | undefined, key: string | undefined) => childElements(node, key).find(item => item.name.namespaceUri === host.name.namespaceUri);
    const labels = child(host, 'dLbls');
    if (!labels) return {};
    const settings = (node: OoxmlXmlElement) => {
        const data: {hidden?: boolean; showValue?:boolean; showCategory?:boolean; showSeries?:boolean; position?:string; separator?:string} = {};
        for (const [field, key] of [['hidden','delete'], ['showValue','showVal'], ['showCategory','showCatName'], ['showSeries','showSerName']] as const) {
            const flag = booleanValue(child(node, key));
            if (flag !== undefined) data[field] = flag;
        }
        const position = valueOf(child(node, 'dLblPos'));
        if (position) data.position = position;
        const separator = child(node, 'separator');
        if (separator) data.separator = textValue(separator);
        return data;
    };
    const dataLabels = settings(labels);
    const points: ({ index: number; textSource?: {value: string} } & ReturnType<typeof settings>)[] = [];
    for (const item of childElements(labels, 'dLbl')) {
        if (item.name.namespaceUri !== host.name.namespaceUri) continue;
        const index = numberValue(child(item, 'idx'));
        if (index === undefined || !Number.isSafeInteger(index) || index < 0) continue;
        const source = child(item, 'tx');
        const value = drawingText(child(source, 'rich')) || textValue(child(child(child(source, 'strRef'), 'strCache'), 'pt'));
        points.push({ index, ...settings(item), ...(value ? { textSource: { value } } : {}) });
    }
    if (points.length) Object.assign(dataLabels, {points});
    return { dataLabels };
}
function parseChartPlot(element: OoxmlXmlElement, palette: Record<string, string>): OfficeWordChartPlot {
    const filtered = filteredChartSeries(element);
    const type = CHART_PLOTS.get(element.name.localName) ?? 'unknown';
    const directionValue = valueOf(firstChild(element, 'barDir'));
    const grouping = valueOf(firstChild(element, 'grouping'));
    const scatterStyle = valueOf(firstChild(element, 'scatterStyle'));
    const radarStyle = valueOf(firstChild(element, 'radarStyle'));
    const firstSliceAngle = numberValue(firstChild(element, 'firstSliceAng'));
    const ns = element.name.namespaceUri;
    const flags = ns === OOXML_NAMESPACE.chart || ns === OOXML_NAMESPACE.strictChart
        ? childElements(element, 'varyColors').filter(node => node.name.namespaceUri === ns) : [];
    const varyColors = flags.length === 1 ? wordBoolean(valueOf(flags[0]) ?? '1', ns) : undefined;
    return {
        type,
        ...(directionValue === 'bar' || directionValue === 'col'
            ? { direction: directionValue === 'col' ? 'column' : 'bar' }
            : {}),
        ...(grouping ? { grouping } : {}),
        ...(scatterStyle ? { scatterStyle } : {}),
        ...(radarStyle ? { radarStyle } : {}),
        ...chartPercentage(element, 'holeSize', 'holeSize', 10),
        ...chartPercentage(element, 'gapWidth', 'gapWidth', 150),
        ...chartPercentage(element, 'gapDepth', 'gapDepth', 150),
        ...chartPercentage(element, 'overlap', 'overlap', 0),
        ...(firstSliceAngle === undefined ? {} : { firstSliceAngle }),
        ...(varyColors === undefined ? {} : { varyColors }),
        ...chartLabels(element),
        axisIds: childElements(element, 'axId').map((axis) => valueOf(axis)).filter(isString),
        series: childElements(element, 'ser').filter(ser=>ser.name.namespaceUri===element.name.namespaceUri).map(ser => parseChartSeries(ser, palette)),
        ...(filtered.length ? { filteredSeries:filtered.map(({node})=>parseChartSeries(node, palette)) } : {}),
    };
}
function parseChartSeries(element: OoxmlXmlElement, palette: Record<string, string>): OfficeWordChartSeries {
    const pointColors: Record<string, NonNullable<ReturnType<typeof paint>>> = {};
    const child = (parent: OoxmlXmlElement, local: string) => childElements(parent, local).find(n => n.name.namespaceUri === element.name.namespaceUri);
    const properties = child(element, 'spPr');
    const fill = paint(properties as Parameters<typeof paint>[0], palette);
    const line = paint(firstChild(properties, 'ln') as Parameters<typeof paint>[0], palette);
    for (const point of childElements(element, 'dPt')) {
        if (point.name.namespaceUri !== element.name.namespaceUri) continue;
        const index = integerValue(child(point, 'idx'));
        const color = paint(child(point, 'spPr') as Parameters<typeof paint>[0], palette);
        if (index !== undefined && Number.isSafeInteger(index) && index >= 0 && color) pointColors[index] = color;
    }
    const nameSource = firstChild(element, 'tx');
    const categorySource = firstChild(element, 'cat');
    const valueSource = firstChild(element, 'val');
    const xSource = firstChild(element, 'xVal');
    const ySource = firstChild(element, 'yVal');
    const bubbleSource = firstChild(element, 'bubbleSize');
    const captions = filteredChartCaptions(element);
    const filteredTitle = captions.title[0]?.node;
    const filteredCategories = captions.categories[0]?.node;
    const filteredTitleData = referenceData(filteredTitle, 'string');
    const filterReferences = Object.fromEntries(([['title', nameSource], ['categories', categorySource],
        ['values', valueSource], ['x', xSource], ['y', ySource], ['sizes', bubbleSource]] as const)
        .flatMap(([key,source]) => {
            const references = source && chartFilterReferences(source);
            return references ? [[key, references] as const] : [];
        }));
    const nameData = referenceData(nameSource, 'string');
    const name = nameData.values[0] ?? textValue(firstChild(nameSource, 'v'));
    const categoryData = referenceData(categorySource, 'category');
    const valueData = referenceData(valueSource, 'number');
    const xData = referenceData(xSource, 'number');
    const yData = referenceData(ySource, 'number');
    const bubbleData = referenceData(bubbleSource, 'number');
    const smooth = booleanValue(firstChild(element, 'smooth'));
    const marker = valueOf(firstDescendant(firstChild(element, 'marker'), 'symbol'));
    return {
        ...(filteredTitle ? {filteredTitle:{name:filteredTitleData.values[0] ?? textValue(firstChild(filteredTitle,'v')),
            formula:filteredTitleData.formula}} : {}),
        ...(filteredCategories ? {filteredCategories:referenceData(filteredCategories,'category')} : {}),
        ...(Object.keys(filterReferences).length ? {filterReferences} : {}),
        index: integerValue(firstChild(element, 'idx')) ?? 0,
        order: integerValue(firstChild(element, 'order')) ?? 0,
        ...(name ? { name: String(name) } : {}),
        ...(nameData.formula ? { nameFormula: nameData.formula } : {}),
        ...(categoryData.formula ? { categoryFormula: categoryData.formula } : {}),
        ...(valueData.formula ? { valueFormula: valueData.formula } : {}),
        ...(xData.formula ? { xFormula: xData.formula } : {}),
        ...(yData.formula ? { yFormula: yData.formula } : {}),
        ...(bubbleData.formula ? { bubbleSizeFormula: bubbleData.formula } : {}),
        ...chartLabels(element),
        ...(fill ? {fill} : {}),
        ...(line ? {line} : {}),
        ...(Object.keys(pointColors).length ? { pointColors } : {}),
        categories: categoryData.values.map(String),
        ...(categoryData.levels ? { categoryLevels:categoryData.levels } : {}),
        ...(categoryData.indexes ? { categoryIndexes:categoryData.indexes, categoryPointCount:categoryData.count } : {}),
        values: valueData.values.filter(isNumber),
        ...(valueData.indexes ? { valueIndexes:valueData.indexes, valuePointCount:valueData.count } : {}),
        ...(xData.values.length ? { xValues: xData.values.filter(isNumber) } : {}),
        ...(xData.indexes ? { xIndexes:xData.indexes, xPointCount:xData.count } : {}),
        ...(yData.values.length ? { yValues: yData.values.filter(isNumber) } : {}),
        ...(yData.indexes ? { yIndexes:yData.indexes, yPointCount:yData.count } : {}),
        ...(bubbleData.values.length ? { bubbleSizes: bubbleData.values.filter(isNumber) } : {}),
        ...(bubbleData.indexes ? { bubbleSizeIndexes:bubbleData.indexes, bubbleSizePointCount:bubbleData.count } : {}),
        ...(valueData.numberFormat ? { numberFormat: valueData.numberFormat } : {}),
        ...(smooth === undefined ? {} : { smooth }),
        ...(marker ? { marker } : {}),
    };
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
        type: AXIS_TYPES.get(element.name.localName) ?? 'value',
        ...(position ? { position } : {}),
        ...(title ? { title } : {}),
        ...(crossesAxisId ? { crossesAxisId } : {}),
        ...chartPercentage(element, 'lblOffset', 'labelOffset', 100),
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
        ...stringProperty('geometry',valueOf(firstDescendant(firstChild(element,'spPr'),'prstGeom'),'prst')),
        text: descendants(firstChild(element, 't'), 't').map(textValue).join(''),
        ...stringProperty('presentationAssociationId', valueOf(properties, 'presAssocID')),
        ...stringProperty('styleLabel', valueOf(properties, 'styleLbl')),
        ...(booleanAttribute(properties, 'phldr') === undefined
            ? {}
            : { placeholder: booleanAttribute(properties, 'phldr') }),
    };
}
function parseDiagramConnection(element: OoxmlXmlElement): OfficeWordDiagramConnection {
    const sourceOrder = integerAttribute(element, 'srcOrd');
    const destinationOrder = integerAttribute(element, 'destOrd');
    return {
        id: valueOf(element, 'modelId') ?? '',
        type: diagramConnectionType(valueOf(element, 'type')),
        sourceId: valueOf(element, 'srcId') ?? '',
        destinationId: valueOf(element, 'destId') ?? '',
        ...stringProperty('parentTransitionId',valueOf(element,'parTransId')),
        ...stringProperty('siblingTransitionId',valueOf(element,'sibTransId')),
        ...(sourceOrder === undefined ? {} : { sourceOrder }),
        ...(destinationOrder === undefined ? {} : { destinationOrder }),
    };
}
function referenceData(element: OoxmlXmlElement | undefined, kind: 'category' | 'number' | 'string'): { formula?: string; values: Array<number | string>; numberFormat?: string; indexes?: number[]; count?: number; sparse?: boolean; levels?: { index: number; value: string }[][] } {
    if (!element)
        return { values: [] };
    const formula = textValue(firstDescendant(element, 'f')) || undefined;
    const layered=kind==='category'?categoryAlternative(element as Parameters<typeof categoryAlternative>[0]):undefined;
    const cache = layered?.data ?? firstDescendant(element, 'numCache')
        ?? firstDescendant(element, 'strCache')
        ?? firstDescendant(element, 'numLit')
        ?? firstDescendant(element, 'strLit')
        ?? firstDescendant(element, 'multiLvlStrCache');
    const numberFormat = textValue(firstChild(cache, 'formatCode')) || undefined;
    const pointGroups = layered || cache?.name.localName === 'multiLvlStrCache'
        ? childElements(cache, 'lvl')
        : cache ? [cache] : [];
    const pointMaps = pointGroups.map((group) => new Map(childElements(group, 'pt').map((point, index) => [
        integerAttribute(point, 'idx') ?? index,
        textValue(firstChild(point, 'v')),
    ])));
    const indexes = [...new Set(pointMaps.flatMap((points) => [...points.keys()]))].sort((left, right) => left - right);
    const rawValues = indexes.map((index) => pointMaps
        .map((points) => points.get(index))
        .filter(isString)
        .join(pointMaps.length > 1 ? ' / ' : ''));
    // A missing c:pt is a gap, not an instruction to move subsequent
    // points to earlier categories. Retain sparse coordinates without
    // allocating an array whose length comes from untrusted OOXML.
    const numeric = kind === 'number';
    const values: (number | string)[] = [], positions: number[] = [];
    for (const [i, raw] of rawValues.entries()) {
        if (numeric && (!raw.trim() || !Number.isFinite(Number(raw)))) continue;
        positions.push(itemAt(indexes, i));
        values.push(numeric ? Number(raw) : raw);
    }
    const count = Math.max(integerValue(firstChild(cache, 'ptCount')) ?? 0, (positions.at(-1) ?? -1) + 1);
    const sparse = (numeric || kind === 'category') && (count !== values.length || positions.some((v,i) => v !== i));
    return {
        ...(formula ? { formula } : {}),
        ...(layered || cache?.name.localName==='multiLvlStrCache' ? { levels:pointMaps.map(points=>
            [...points].sort(([a],[b])=>a-b).map(([index,value])=>({index,value}))) } : {}),
        ...(sparse ? { indexes:positions, count } : {}),
        values,
        ...(numberFormat ? { numberFormat } : {}),
    };
}
function definitionTitle(root: OoxmlXmlElement | undefined): string | undefined {
    const title = firstChild(root, 'title');
    return valueOf(title) ?? (textValue(title) || undefined);
}
function drawingText(element: OoxmlXmlElement | undefined): string | undefined {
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
    if (!value || value === 'parOf')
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
function firstElement(parent: OoxmlXmlParent): OoxmlXmlElement | undefined {
    return parent.children.find((node) => node.kind === 'element');
}
function childElements(parent: OoxmlXmlParent | undefined, localName?: string): OoxmlXmlElement[] {
    if (!parent)
        return [];
    return parent.children.filter((node) => (node.kind === 'element' && (!localName || node.name.localName === localName))) as OoxmlXmlElement[];
}
function firstChild(parent: OoxmlXmlParent | undefined, localName: string): OoxmlXmlElement | undefined {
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
function valueOf(element: OoxmlXmlElement | undefined, attribute = 'val'): string | undefined {
    return getOoxmlAttribute(element, undefined, attribute);
}
function numberValue(element: OoxmlXmlElement | undefined): number | undefined {
    const value = Number(valueOf(element));
    return Number.isFinite(value) ? value : undefined;
}
function integerValue(element: OoxmlXmlElement | undefined): number | undefined {
    const value = numberValue(element);
    return value === undefined ? undefined : Math.trunc(value);
}
function integerAttribute(element: OoxmlXmlElement | undefined, name: string): number | undefined {
    const value = Number(valueOf(element, name));
    return Number.isInteger(value) ? value : undefined;
}
function booleanValue(element: OoxmlXmlElement | undefined): boolean | undefined {
    if (!element)
        return undefined;
    return booleanLexical(valueOf(element) ?? '1');
}
function booleanAttribute(element: OoxmlXmlElement | undefined, name: string): boolean | undefined {
    if (!element)
        return undefined;
    const value = valueOf(element, name);
    return value === undefined ? undefined : booleanLexical(value);
}
function booleanLexical(value: string): boolean {
    return value !== '0' && value !== 'false' && value !== 'off';
}
function stringProperty<Key extends string>(key: Key, value: string | undefined): Record<Key, string> | object {
    return value ? { [key]: value } : {};
}
function numberProperty<Key extends string>(key: Key, value: number | undefined): Record<Key, number> | object {
    return value === undefined ? {} : { [key]: value };
}
function optionalBooleanAttribute(element: OoxmlXmlElement, attribute: string, outputName = attribute): Record<string, boolean> | object {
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
    if (value === 'auto')
        return { [key]: 'auto' } as Partial<Record<Key, 'auto'>>;
    const number = finiteNumber(value);
    return number === undefined ? {} : { [key]: number } as Partial<Record<Key, number>>;
}
function finiteNumber(value: string | undefined): number | undefined {
    if (value === undefined || value.trim() === '')
        return undefined;
    const number = Number(value);
    return Number.isFinite(number) ? number : undefined;
}
function isString(value: string | undefined): value is string {
    return typeof value === 'string';
}
function isNumber(value: unknown): value is number {
    return typeof value === 'number' && Number.isFinite(value);
}

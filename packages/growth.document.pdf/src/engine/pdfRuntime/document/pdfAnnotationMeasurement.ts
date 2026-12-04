// @ts-nocheck
import { pdfStructureResolvedValue,pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import { pdfNameValue,pdfNumberArray } from '../syntax/pdfValueAccessors.js';
import { isPdfDict } from '../syntax/pdfValues.js';

export function pdfPolygonArea(vertices) {
    const [x, y] = vertices;
    let sum = 0;
    for (let index = 2; index + 3 < vertices.length; index += 2) {
        sum += (vertices[index] - x) * (vertices[index + 3] - y) - (vertices[index + 2] - x) * (vertices[index + 1] - y);
    }
    return Math.abs(sum / 2);
}

const unitCollections={X:'horizontal',Y:'vertical',D:'distance',A:'area',T:'angle',S:'slope'};
const fractionModes=new Set(['D','F','R','T']);
const positive=value=>typeof value==='number' && Number.isFinite(value) && value>0 ? value : undefined;
const stringValue=value=>typeof value==='string' ? pdfStructureStringValue(value) : undefined;

function formatUnits(value,resolve) {
    const values=resolve(value);
    if (!Array.isArray(values) || values.length<1 || values.length>256) return undefined;
    const formats=[];
    for (const item of values) {
        const format=resolve(item);
        if (!isPdfDict(format)) return undefined;
        const get=key=>resolve(format.entries[key]);
        const unit=stringValue(get('U'));
        const factor=positive(get('C'));
        if (!unit || factor===undefined) return undefined;
        const mode=pdfNameValue(get('F')) ?? 'D';
        const precision=get('D');
        const positioning=pdfNameValue(get('O'));
        const group=stringValue(get('RT'));
        const separator=stringValue(get('RD'));
        const before=stringValue(get('PS'));
        const after=stringValue(get('SS'));
        formats.push({
            unit,factor,
            fractionMode:fractionModes.has(mode) ? mode : 'D',
            precision:Number.isSafeInteger(precision) && precision>0 ? precision : mode==='F' ? 16 : 100,
            keepUnits:get('FD')===true,
            groupingSeparator:group ?? ',',
            decimalSeparator:separator ?? '.',
            prefix:before ?? ' ',
            suffix:after ?? ' ',
            placement:positioning==='P' ? 'prefix' : 'suffix',
        });
    }
    return formats;
}

export function readPdfMeasurementDefinition(measure,resolve=value=>value) {
    const dictionary=resolve(measure);
    if (!isPdfDict(dictionary)) return;
    const {entries}=dictionary;
    const subtype=pdfNameValue(resolve(entries.Subtype)) ?? 'RL';
    if (subtype!=='RL') return {subtype};
    const groups=Object.fromEntries(Object.entries(unitCollections).flatMap(([key,label])=>{
        const row=formatUnits(entries[key],resolve);
        return row ? [[label,row]] : [];
    }));
    const origin=pdfNumberArray(resolve(entries.O));
    const verticalToHorizontal=positive(resolve(entries.CYX));
    const ratio=stringValue(resolve(entries.R));
    return {
        subtype, ...(ratio===undefined ? {} : {ratio}), units:groups,
        ...(origin?.length===2 ? {origin} : {}),
        ...(verticalToHorizontal===undefined ? {} : {verticalToHorizontal}),
        ...(entries.Y!==undefined ? {hasVerticalCalibration:true} : {}),
    };
}

export function readPdfPageMeasurements(document,page) {
    const resolve=value=>pdfStructureResolvedValue(document,value);
    const viewports=resolve(page.entries.VP);
    if (!Array.isArray(viewports)) return [];
    return viewports.flatMap(value=>{
        const viewport=resolve(value);
        if (!isPdfDict(viewport)) return [];
        const box=pdfNumberArray(resolve(viewport.entries.BBox));
        const calibration=readPdfMeasurementDefinition(viewport.entries.Measure,resolve);
        if (box?.length!==4 || !calibration) return [];
        const label=stringValue(resolve(viewport.entries.Name));
        return [{box,calibration,...(label ? {label} : {})}];
    });
}

function formatMeasuredValue(value,formats) {
    const parts=[];
    let amount=value;
    for (const [index,format] of formats.entries()) {
        if (index) amount*=format.factor;
        if (!Number.isFinite(amount) || Math.abs(amount)>Number.MAX_SAFE_INTEGER) return undefined;
        const nearest=Math.round(amount);
        if (Math.abs(amount-nearest)<Number.EPSILON*Math.max(1,Math.abs(amount))*8) amount=nearest;
        const last=index===formats.length-1;
        const integer=Math.floor(amount);
        const mode=last ? format.fractionMode : 'T';
        let display=String(integer);
        if (mode==='D') {
            const places=Math.min(12,Math.ceil(Math.log10(format.precision)));
            display=(Math.round(amount*format.precision)/format.precision).toFixed(places);
            if (!format.keepUnits) display=display.replace(/(\.\d*?)0+$/u,'$1').replace(/\.$/u,'');
        } else if (mode==='R') display=String(Math.round(amount));
        else if (mode==='F') {
            let numerator=Math.round((amount-integer)*format.precision);
            let denominator=format.precision;
            if (numerator===denominator) display=String(integer+1);
            else if (numerator) {
                if (!format.keepUnits) {
                    let a=denominator,b=numerator;
                    while(b) [a,b]=[b,a%b];
                    numerator/=a; denominator/=a;
                }
                display=(integer ? display+' ' : '')+numerator+'/'+denominator;
            }
        }
        const [whole,fraction]=display.split('.');
        display=whole.replace(/\B(?=(\d{3})+(?!\d))/du,()=>format.groupingSeparator)
            +(fraction===undefined ? '' : format.decimalSeparator+fraction);
        const label=format.prefix+format.unit+format.suffix;
        if (integer || last || !parts.length) parts.push((format.placement==='prefix' ? label+display : display+label).trim());
        amount-=integer;
        if (!amount) break;
    }
    return parts.join(' ');
}

export function readPdfAnnotationMeasurement(measure, shapeType, geometry, resolve=value=>value, definition) {
    const scale=definition ?? readPdfMeasurementDefinition(measure,resolve);
    if (scale?.subtype!=='RL' || !Array.isArray(geometry) || !['Line','Polygon','PolyLine'].includes(shapeType)
        || geometry.length<4 || geometry.length%2 || !geometry.every(Number.isFinite)) return;
    const area=shapeType==='Polygon';
    const axis=scale.units.horizontal?.[0];
    const formats=area ? scale.units.area : scale.units.distance;
    const format=formats?.[0];
    if (!axis || !format) return;
    const xScale=axis.factor;
    const vertical=scale.hasVerticalCalibration ? scale.units.vertical?.[0] : undefined;
    const yScale=scale.hasVerticalCalibration ? vertical?.factor * scale.verticalToHorizontal : xScale;
    if (!Number.isFinite(yScale) || yScale<=0) return;
    let amount=0;
    if (area) {
        if (geometry.length<6) return;
        amount=pdfPolygonArea(geometry)*xScale*yScale;
    } else for (let next=2; next<geometry.length; next+=2) {
        const dx=(geometry[next]-geometry[next-2])*xScale;
        const dy=(geometry[next+1]-geometry[next-1])*yScale;
        amount+=Math.hypot(dx,dy);
    }
    const result=amount*format.factor;
    const formatted=formats.length>1 || vertical ? formatMeasuredValue(result,formats) : undefined;
    if (Number.isFinite(result)) return {
        kind:area ? 'area' : 'length',value:result,unit:format.unit,axisUnit:axis.unit,
        unitPerPoint:xScale,factor:format.factor,ratio:scale.ratio,
        ...(vertical ? {verticalUnit:vertical.unit,verticalUnitPerPoint:vertical.factor,verticalToHorizontal:scale.verticalToHorizontal} : {}),
        ...(formatted ? {formatted} : {}),
    };
}

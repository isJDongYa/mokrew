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
import { isList } from '@mokrew/contracts/field-values';
import type { PdfDictValue, PdfPageModel, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { projectPdfViewport } from './pdfViewportRegistration.js';
import { pdfActiveMember } from './pdfFieldUse.js';
import { pdfStructureResolvedValue,pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import { pdfPageToUserTransform } from '../geometry/pdfPageGeometry.js';
import { pdfNameValue,pdfNumberArray } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';

type Pair = [number,number];
type Resolve = (value: PdfValue | undefined) => PdfValue | undefined;

function point(values: number[], offset: number): Pair {
    const x = values[offset], y = values[offset+1];
    if (x===undefined || y===undefined) throw new RangeError('PDF 测量坐标超出范围');
    return [x,y];
}

export function pdfPolygonArea(vertices: number[]) {
    if(vertices.length<6)return 0;
    const [x,y] = point(vertices,0);
    let sum = 0;
    for (let index = 2; index + 3 < vertices.length; index += 2) {
        const [x1,y1] = point(vertices,index), [x2,y2] = point(vertices,index+2);
        sum += (x1-x)*(y2-y) - (x2-x)*(y1-y);
    }
    return Math.abs(sum / 2);
}

const unitCollections={X:'horizontal',Y:'vertical',D:'distance',A:'area',T:'angle',S:'slope'} as const;
type UnitGroup = NonNullable<ReturnType<typeof formatUnits>>;
type CalibrationUnits = Partial<Record<typeof unitCollections[keyof typeof unitCollections], UnitGroup>>;
const fractionModes=new Set(['D','F','R','T']);
const positive=(value: unknown)=>typeof value==='number' && Number.isFinite(value) && value>0 ? value : undefined;
const stringValue=(value: PdfValue | undefined)=>typeof value==='string' ? pdfStructureStringValue(value) : undefined;

function formatUnits(value: PdfValue | undefined,resolve: Resolve) {
    const values=resolve(value);
    if (!isList(values) || values.length<1 || values.length>256) return undefined;
    const formats: { unit: string; factor: number; fractionMode: string; precision: number; keepUnits: boolean; groupingSeparator: string; decimalSeparator: string; prefix: string; suffix: string; placement: string; }[]=[];
    for (const item of values) {
        const format=resolve(item);
        if (!isPdfDict(format)) return undefined;
        const get=(key: string)=>resolve(format.entries[key]);
        const unit=stringValue(get('U'));
        const factor=positive(get('C'));
        if (!unit || factor===undefined) return undefined;
        const last: boolean=formats.length===values.length-1;
        const mode: string | undefined=last?pdfNameValue(get('F'))??'D':'T';
        const precision: PdfValue | undefined=last?get('D'):undefined;
        if (precision!=null && (typeof precision!=='number' || !Number.isSafeInteger(precision) || precision<=0 || mode==='D' && precision%10!==0)) return;
        const positioning=pdfNameValue(get('O'));
        const group=stringValue(get('RT'));
        const separator=stringValue(get('RD'));
        const before=stringValue(get('PS'));
        const after=stringValue(get('SS'));
        formats.push({
            unit,factor,
            fractionMode:fractionModes.has(mode) ? mode : 'D',
            precision:precision ?? (mode==='F' ? 16 : 100),
            keepUnits:last&&get('FD')===true,
            groupingSeparator:group ?? ',',
            decimalSeparator:separator ?? '.',
            prefix:before ?? ' ',
            suffix:after ?? ' ',
            placement:positioning==='P' ? 'prefix' : 'suffix',
        });
    }
    return formats;
}

type Calibration =
    | {subtype:string; units?:never}
    | {subtype:'RL'; units:CalibrationUnits; ratio?:string; origin?:Pair; verticalToHorizontal?:number; hasVerticalCalibration?:boolean};

export function readPdfMeasurementDefinition(measure: PdfValue | undefined,resolve:Resolve=value=>value): Calibration|undefined {
    const dictionary=resolve(measure);
    if (!isPdfDict(dictionary)) return;
    const {entries}=dictionary;
    const subtype=pdfNameValue(resolve(entries.Subtype)) ?? 'RL';
    if (subtype!=='RL') return {subtype};
    const groups: CalibrationUnits = {};
    for(const [key,label] of Object.entries(unitCollections)){
        const row=formatUnits(entries[key],resolve);
        if(row)groups[label]=row;
    }
    const origin=pdfNumberArray(resolve(entries.O));
    const verticalToHorizontal=positive(pdfActiveMember('calibration','CYX',key=>resolve(entries[key])));
    const ratio=stringValue(resolve(entries.R));
    return {
        subtype, ...(ratio===undefined ? {} : {ratio}), units:groups,
        ...(origin?.length===2 ? {origin:point(origin,0)} : {}),
        ...(verticalToHorizontal===undefined ? {} : {verticalToHorizontal}),
        ...(resolve(entries.Y)!=null ? {hasVerticalCalibration:true} : {}),
    };
}

export function readPdfPageMeasurements(document: Pick<PdfDocumentModel, 'objects'>,page: PdfDictValue,includeSource=false) {
    const resolve=(value: PdfValue | undefined)=>pdfStructureResolvedValue(document,value);
    const viewports=resolve(page.entries.VP);
    if (!isList(viewports)) return [];
    return viewports.flatMap(value=>{
        const viewport=resolve(value);
        if (!isPdfDict(viewport)) return [];
        const raw=resolve(viewport.entries.BBox);
        const bounds=isList(raw)&&raw.length===4?pdfNumberArray(raw.map(resolve)):null;
        if(!bounds)return [];
        const [l,b]=point(bounds,0), [r,t]=point(bounds,2);
        const box:[number,number,number,number]=[Math.min(l,r),Math.min(b,t),Math.max(l,r),Math.max(b,t)];
        const calibration=readPdfMeasurementDefinition(viewport.entries.Measure,resolve);
        if (!calibration) return [];
        const label=stringValue(resolve(viewport.entries.Name));
        return [{box,calibration,...(includeSource?{measure:viewport.entries.Measure}:{}),...(label ? {label} : {})}];
    });
}

function formatMeasuredValue(value: number,formats: UnitGroup) {
    const parts: string[]=[];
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
        const [whole='',fraction]=display.split('.');
        display=whole.replace(/\B(?=(\d{3})+(?!\d))/du,()=>format.groupingSeparator)
            +(fraction===undefined ? '' : format.decimalSeparator+fraction);
        const label=format.prefix+format.unit+format.suffix;
        if (integer || last || !parts.length) parts.push((format.placement==='prefix' ? label+display : display+label).trim());
        amount-=integer;
        if (!amount) break;
    }
    return parts.join(' ');
}

export function readPdfAnnotationMeasurement(measure: PdfValue | undefined, shapeType: string, geometry: number[] | undefined, resolve: Resolve=value=>value, definition?: ReturnType<typeof readPdfMeasurementDefinition>) {
    const scale=definition ?? readPdfMeasurementDefinition(measure,resolve);
    if (scale?.subtype!=='RL' || !scale.units || !isList(geometry) || !['Line','Polygon','PolyLine'].includes(shapeType)
        || geometry.length<4 || geometry.length%2 || !geometry.every(Number.isFinite)) return;
    const area=shapeType==='Polygon';
    const axis=scale.units.horizontal?.[0];
    const formats=area ? scale.units.area : scale.units.distance;
    const format=formats?.[0];
    if (!axis || !formats || !format) return;
    const xScale=axis.factor;
    const vertical=scale.hasVerticalCalibration ? scale.units.vertical?.[0] : undefined;
    if (scale.hasVerticalCalibration && (!vertical || scale.verticalToHorizontal===undefined)) return;
    const yScale=vertical && scale.verticalToHorizontal!==undefined ? vertical.factor * scale.verticalToHorizontal : xScale;
    if (!Number.isFinite(yScale) || yScale<=0) return;
    let amount=0;
    if (area) {
        if (geometry.length<6) return;
        amount=pdfPolygonArea(geometry)*xScale*yScale;
    } else for (let next=2; next<geometry.length; next+=2) {
        const [x,y]=point(geometry,next),[lastX,lastY]=point(geometry,next-2);
        const dx=(x-lastX)*xScale;
        const dy=(y-lastY)*yScale;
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
    return undefined;
}

// A viewport scale is expressed per default user-space unit. UserUnit only
// converts the physical sheet measurement, never the viewport's declared units.
export function measurePdfPagePath(document: PdfDocumentModel, page: PdfPageModel, request: Record<string, unknown>) {
    const { measurePath: points, measureKind: kind = 'distance', space = 'page' } = request;
    if ((kind!=='distance' && kind!=='perimeter' && kind!=='area') || (space!=='user' && space!=='page')
        || !isList(points) || points.length % 2 || points.length > 2048
        || (kind === 'distance' ? points.length !== 4 : points.length < 6)
        || !points.every((v:unknown):v is number=>typeof v==='number' && Number.isFinite(v))) throw new Error('PDF 测量需要有效的坐标和测量类型');
    const [a,b,c,d,e,f]: import('../pdfTypes.js').PdfMatrix = space === 'page' ? pdfPageToUserTransform(page) : [1,0,0,1,0,0];
    const geometry: number[] = [];
    for (let i = 0; i < points.length; i += 2) {
        const [x,y] = point(points,i);
        geometry.push(a*x+c*y+e,b*x+d*y+f);
    }
    if (!geometry.every(Number.isFinite)) throw new RangeError('PDF 测量坐标超出范围');
    const unit = page.userUnit || 1;
    const closed = kind === 'perimeter' ? [...geometry,...point(geometry,0)] : geometry;
    let distance = 0;
    for (let i=2;i<closed.length;i+=2) {
        const [x,y]=point(closed,i),[previousX,previousY]=point(closed,i-2);
        distance+=Math.hypot(x-previousX,y-previousY);
    }
    const value = kind === 'area' ? pdfPolygonArea(geometry)*unit*unit : distance*unit;
    if (!Number.isFinite(value)) throw new RangeError('PDF 测量值超出范围');
    const result = {kind,userPath:geometry,paper:{value,unit:kind==='area'?'pt^2':'pt'}};
    const frames = readPdfPageMeasurements(document,page.dict,true);
    const matching = frames.flatMap(({box,label,calibration,measure},index)=>{
        for (let i=0;i<geometry.length;i+=2) {
            const [x,y]=point(geometry,i);
            if (x<box[0] || x>box[2] || y<box[1] || y>box[3]) return [];
        }
        const geospatial=calibration.subtype==='GEO'?
            projectPdfViewport(document,measure,box,geometry,kind!=='distance'):undefined;
        return geospatial?.outside?[]:[{index,geospatial,box,label,calibration}];
    });
    if (matching.length!==1 || !matching[0]) return {...result,reason:matching.length?'ambiguous-viewport':'no-single-viewport'};
    const {index:viewport,geospatial,calibration,label,box}=matching[0];
    if(geospatial)return {...result,viewport,label,box,geospatial};
    const shape = kind==='area' ? 'Polygon' : kind==='distance' ? 'Line' : 'PolyLine';
    const measured = readPdfAnnotationMeasurement(undefined,shape,closed,undefined,calibration);
    if (!measured || !calibration.units) return {...result,viewport,label,reason:'unsupported-calibration'};
    const {units} = calibration;
    const origin:Pair = calibration.origin ?? [box[0],box[1]];
    const formats = kind==='area' ? units.area : units.distance;
    if (!formats || !units.horizontal) return {...result,viewport,label,reason:'unsupported-calibration'};
    const formatted = formatMeasuredValue(measured.value,formats);
    const coordinates: { x:ReturnType<typeof coordinate>; y:ReturnType<typeof coordinate> }[] = [];
    const coordinate = (v: number,group: UnitGroup)=> {
        if(!group[0])throw new RangeError("PDF 测量单位缺失");
        const value = v*group[0].factor;
        const display = formatMeasuredValue(Math.abs(value),group);
        if (!Number.isFinite(value)) throw new RangeError('PDF 测量坐标超出范围');
        return {value,unit:group[0].unit,...(display?{formatted:(value<0?'-':'')+display}:{})};
    };
    for (let i=0;i<geometry.length;i+=2) {
        const [x,y]=point(geometry,i);
        coordinates.push({x:coordinate(x-origin[0],units.horizontal),y:coordinate(y-origin[1],units.vertical??units.horizontal)});
    }
    return {...result,viewport,label,box,origin,coordinates,
        calibrated:{value:measured.value,unit:measured.unit,formatted,ratio:calibration.ratio}};
}

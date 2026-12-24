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
import type { PdfPageModel } from '../pdfTypes.js';
import type { PdfStreamValue, PdfValue, PdfRefValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { privateValue } from '../privateEntries.js';
import { isPdfName, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { validateRgb } from './pdfEditingValidation.js';
import { addPdfImageObjects, pdfImportedImage } from './pdfImageReplacement.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

export function isPdfPageBackground(stream: PdfValue | undefined): stream is PdfStreamValue {
    return isPdfStream(stream) && privateValue(stream.dict.entries, 'MokrewPageBackground') === true;
}

const backgroundKey = 'MokrewBackground';
const watermarkKey = 'MokrewWatermark';

type PageRange={pageNumber:number;lastPage?:number};
type Picture={mimeType:string;dataBase64:string};
export type Watermark=PageRange & Picture & {kind:'pdf.addImageWatermark';opacity:number;layer?:'front'|'back';positionX?:number;positionY?:number;rotationDegrees?:number};
export type Background=PageRange & {kind:'pdf.setPageBackground';offsetX?:number;offsetY?:number;scale?:number} & (
    {color:number[] | null; mimeType?:never; dataBase64?:never} | (Picture & {color?:never})
);
export type Surfaces={background?:Background;watermarks:Watermark[]};
export type SurfaceImages=Map<Background|Watermark,{width:number;height:number;ref:PdfRefValue}>;
export function validatePdfPageSurfaceCommand(command: Background | Watermark) {
    if (command.kind === 'pdf.setPageBackground' && Object.hasOwn(command, 'color')) {
        if (command.color !== null) validateRgb(command.color);
        if (command.mimeType !== undefined || command.dataBase64 !== undefined) throw new TypeError('PDF background requires one source');
        return;
    }
    if (command.kind === 'pdf.addImageWatermark' && (!Number.isFinite(command.opacity) || command.opacity <= 0 || command.opacity > 1)) {
        throw new RangeError('PDF watermark opacity must be greater than zero and at most one');
    }
    if (command.kind==='pdf.addImageWatermark') {
        if (command.layer!==undefined && !['front','back'].includes(command.layer)) {
            throw new RangeError('PDF watermark must be above or below the page content');
        }
        if ([command.positionX,command.positionY].some(value=>value!==undefined && (!Number.isFinite(value)||value<0||value>1))) {
            throw new RangeError('PDF watermark page position must be from zero through one');
        }
        if (command.rotationDegrees!==undefined && (!Number.isFinite(command.rotationDegrees)||Math.abs(command.rotationDegrees)>180)) {
            throw new RangeError('PDF watermark rotation must be within ±180 degrees');
        }
    } else {
        if (command.scale!==undefined && (!Number.isFinite(command.scale)||command.scale<=0||command.scale>10))
            throw new RangeError('PDF background scale must be above zero and at most 1000%');
        if ([command.offsetX,command.offsetY].some(v=>v!==undefined&&(!Number.isFinite(v)||Math.abs(v)>14400)))
            throw new RangeError('PDF background offsets must be within ±14400 pt');
    }
    pdfImportedImage(command);
}

const num = (value: number) => String(Number(value.toFixed(6)));
const matrix = (values: number[]) => values.map(num).join(' ') + ' cm';
const draw = (name: string, transform = '') => ['/Artifact BMC', 'q', transform, `/${name} Do`, 'Q', 'EMC'].filter(Boolean).join('\n');

function reserveName(entries: Record<string, PdfValue>, prefix: string) {
    let index = 1;
    while (Object.hasOwn(entries, `${prefix}${index}`)) index += 1;
    return `${prefix}${index}`;
}

export function writePdfPageSurfaces({ page, entries, background, watermarks, imageCache, nextRef, addObject, resolveValue, resolveDictionary }:
    import('./pdfImageReplacement.js').ImageWriter & Surfaces & {
        page:PdfPageModel; entries:Record<string,PdfValue>; imageCache:SurfaceImages;
        resolveValue(value:PdfValue | undefined):PdfValue | undefined;
    }) {
    if (!background && !watermarks.length) return;
    const source = resolveValue(entries.Contents);
    const contents = isList(source) ? [...source] : entries.Contents ? [entries.Contents] : [];
    const box = resolveValue(entries.CropBox) ?? page.cropBox;
    if (!isList(box)) throw new Error('Invalid PDF background box');
    const [left,bottom,right,top]=box;
    if(typeof left!=='number' || typeof bottom!=='number' || typeof right!=='number' || typeof top!=='number') throw new Error('Invalid PDF background box');
    const width = right - left, height = top - bottom;
    const rotation=resolveValue(entries.Rotate) ?? page.rotation;
    if(typeof rotation!=='number') throw new Error('Invalid PDF page rotation');
    const resourceEntries = resolveDictionary(entries.Resources)?.entries ?? page.resources.entries;
    const xObjects = { ...resolveDictionary(resourceEntries.XObject)?.entries };
    const makeStream = (program: string, metadata?: Record<string, PdfValue>) => {
        const reference = nextRef();
        addObject(reference, pdfAuthoredContentDraft(program, metadata));
        return reference;
    };
    const imageFrom = (command: Background|Watermark) => {
        const cached = imageCache.get(command);
        if (cached) return cached;
        const image = pdfImportedImage(command);
        const { width, height } = image;
        const result = { width, height, ref: addPdfImageObjects(image, nextRef, addObject) };
        imageCache.set(command, result);
        return result;
    };
    if (background) {
        const first = resolveValue(contents[0]);
        const previous = isPdfPageBackground(first) ? first : undefined;
        if (previous) {
            contents.shift();
            const binding = privateValue(previous.dict.entries, 'MokrewDecorationResource');
            if (isPdfName(binding)) delete xObjects[binding.value];
        }
        if (background.color !== null) {
            let program: string;
            let resource: string | undefined;
            if (background.color) {
                program = ['/Artifact BMC', 'q', `${background.color.map(num).join(' ')} rg`,
                    `${[left, bottom, width, height].map(num).join(' ')} re f`, 'Q', 'EMC'].join('\n');
            } else {
                resource = reserveName(xObjects, backgroundKey);
                xObjects[resource] = imageFrom(background).ref;
                const unit=resolveValue(entries.UserUnit) ?? page.userUnit ?? 1;
                if(typeof unit!=='number') throw new Error('Invalid PDF page unit');
                const dx=(background.offsetX??0)/unit,dy=(background.offsetY??0)/unit;
                const [ox,oy]=rotation===90?[dy,dx]:rotation===180?[-dx,dy]:rotation===270?[-dy,-dx]:[dx,-dy];
                const w=width*(background.scale??1),h=height*(background.scale??1);
                const x=left+(width-w)/2+ox,y=bottom+(height-h)/2+oy;
                if(x>=right || y>=top || x+w<=left || y+h<=bottom)
                    throw new RangeError('背景图片完全在可见页面之外，请调整缩放或偏移。');
                program = draw(resource, matrix([w,0,0,h,x,y]));
            }
            contents.unshift(makeStream(program, { MokrewPageBackground: true,
                ...(resource ? { MokrewDecorationResource: pdfName(resource) } : {}) }));
        }
    }
    if (watermarks.length) {
        const behind: string[]=[],above: string[]=[];
        for (const command of watermarks) {
            const image = imageFrom(command);
            const scale = Math.min(width * .58 / image.width, height * .58 / image.height);
            const w = image.width * scale, h = image.height * scale;
            const key = reserveName(xObjects, watermarkKey);
            const form = nextRef();
            addObject(form, pdfAuthoredContentDraft(`q\n/Opacity gs\n${matrix([w,0,0,h,0,0])}\n/Mark Do\nQ\n`, {
                Type: pdfName('XObject'), Subtype: pdfName('Form'), BBox: [0,0,w,h],
                Resources: pdfDict({ XObject: pdfDict({ Mark: image.ref }), ExtGState: pdfDict({
                    Opacity: pdfDict({ Type: pdfName('ExtGState'), ca: command.opacity, CA: command.opacity }),
                }) }),
            }));
            xObjects[key] = form;
            const px=command.positionX ?? .5, py=command.positionY ?? .5;
            const [nx,ny]=rotation===90 ? [py,px] : rotation===180 ? [1-px,py] : rotation===270 ? [1-py,1-px] : [px,1-py];
            const angle=command.rotationDegrees===undefined ? 0 : (rotation+command.rotationDegrees)*Math.PI/180;
            const cos=Math.cos(angle),sin=Math.sin(angle);
            const x=left+width*nx-(w*cos-h*sin)/2, y=bottom+height*ny-(w*sin+h*cos)/2;
            const layer=command.layer==='back'?behind:above;
            layer.push(draw(key,matrix([cos,sin,-sin,cos,x,y])));
        }
        const first=resolveValue(contents[0]);
        const index=isPdfPageBackground(first) ? 1 : 0;
        if (above.length && contents.length>index) {
            // Page contents form a single graphics program. Restore its entry state before drawing the overlay.
            contents.splice(index, 0, makeStream('q'));
            contents.push(makeStream('n\nQ'));
        }
        if(behind.length)contents.splice(index,0,makeStream(behind.join('\n')));
        if(above.length)contents.push(makeStream(above.join('\n')));
    }
    if (contents.length) entries.Contents = contents.length === 1 && contents[0]!==undefined ? contents[0] : contents;
    else delete entries.Contents;
    entries.Resources = pdfDict({ ...resourceEntries, XObject: pdfDict(xObjects) });
}

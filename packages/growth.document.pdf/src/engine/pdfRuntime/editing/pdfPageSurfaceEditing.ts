// @ts-nocheck
import { isPdfName, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { validateRgb } from './pdfEditingValidation.js';
import { addPdfImageObjects, pdfImportedImage } from './pdfImageReplacement.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

const backgroundKey = 'EchoInkBackground';
const watermarkKey = 'EchoInkWatermark';

export function validatePdfPageSurfaceCommand(command) {
    if (command.kind === 'pdf.setPageBackground' && Object.hasOwn(command, 'color')) {
        if (command.color !== null) validateRgb(command.color);
        if (command.mimeType !== undefined || command.dataBase64 !== undefined) throw new TypeError('PDF background requires one source');
        return;
    }
    if (command.kind === 'pdf.addImageWatermark' && (!Number.isFinite(command.opacity) || command.opacity <= 0 || command.opacity > 1)) {
        throw new RangeError('PDF watermark opacity must be greater than zero and at most one');
    }
    if (command.kind==='pdf.addImageWatermark') {
        if ([command.positionX,command.positionY].some(value=>value!==undefined && (!Number.isFinite(value)||value<0||value>1))) {
            throw new RangeError('PDF watermark page position must be from zero through one');
        }
        if (command.rotationDegrees!==undefined && (!Number.isFinite(command.rotationDegrees)||Math.abs(command.rotationDegrees)>180)) {
            throw new RangeError('PDF watermark rotation must be within ±180 degrees');
        }
    }
    pdfImportedImage(command);
}

const num = value => String(Number(value.toFixed(6)));
const matrix = values => values.map(num).join(' ') + ' cm';
const draw = (name, transform = '') => ['/Artifact BMC', 'q', transform, `/${name} Do`, 'Q', 'EMC'].filter(Boolean).join('\n');

function reserveName(entries, prefix) {
    let index = 1;
    while (Object.hasOwn(entries, `${prefix}${index}`)) index += 1;
    return `${prefix}${index}`;
}

export function writePdfPageSurfaces({ page, entries, background, watermarks, imageCache, nextRef, addObject, resolveValue, resolveDictionary }) {
    if (!background && !watermarks.length) return;
    const source = resolveValue(entries.Contents);
    const contents = Array.isArray(source) ? [...source] : entries.Contents ? [entries.Contents] : [];
    const box = resolveValue(entries.CropBox) ?? page.cropBox;
    const [left, bottom, right, top] = box;
    const width = right - left, height = top - bottom;
    const resourceEntries = resolveDictionary(entries.Resources)?.entries ?? page.resources.entries;
    const xObjects = { ...resolveDictionary(resourceEntries.XObject)?.entries };
    const makeStream = (program, metadata) => {
        const reference = nextRef();
        addObject(reference, pdfAuthoredContentDraft(program, metadata));
        return reference;
    };
    const imageFrom = command => {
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
        const previous = isPdfStream(first) && first.dict.entries.EchoInkPageBackground === true ? first : undefined;
        if (previous) {
            contents.shift();
            const binding = previous.dict.entries.EchoInkDecorationResource;
            if (isPdfName(binding)) delete xObjects[binding.value];
        }
        if (background.color !== null) {
            let program;
            let resource;
            if (background.color) {
                program = ['/Artifact BMC', 'q', `${background.color.map(num).join(' ')} rg`,
                    `${[left, bottom, width, height].map(num).join(' ')} re f`, 'Q', 'EMC'].join('\n');
            } else {
                resource = reserveName(xObjects, backgroundKey);
                xObjects[resource] = imageFrom(background).ref;
                program = draw(resource, matrix([width, 0, 0, height, left, bottom]));
            }
            contents.unshift(makeStream(program, { EchoInkPageBackground: true,
                ...(resource ? { EchoInkDecorationResource: pdfName(resource) } : {}) }));
        }
    }
    if (watermarks.length) {
        const programs = [];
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
            const rotation=resolveValue(entries.Rotate) ?? page.rotation;
            const [nx,ny]=rotation===90 ? [py,px] : rotation===180 ? [1-px,py] : rotation===270 ? [1-py,1-px] : [px,1-py];
            const angle=command.rotationDegrees===undefined ? 0 : (rotation+command.rotationDegrees)*Math.PI/180;
            const cos=Math.cos(angle),sin=Math.sin(angle);
            const x=left+width*nx-(w*cos-h*sin)/2, y=bottom+height*ny-(w*sin+h*cos)/2;
            programs.push(draw(key,matrix([cos,sin,-sin,cos,x,y])));
        }
        if (contents.length) {
            // Page contents form a single graphics program. Restore its entry state before drawing the overlay.
            const previous = resolveValue(contents[0]);
            const index = isPdfStream(previous) && previous.dict.entries.EchoInkPageBackground === true ? 1 : 0;
            contents.splice(index, 0, makeStream('q'));
            contents.push(makeStream('n\nQ'));
        }
        contents.push(makeStream(programs.join('\n')));
    }
    if (contents.length) entries.Contents = contents.length === 1 ? contents[0] : contents;
    else delete entries.Contents;
    entries.Resources = pdfDict({ ...resourceEntries, XObject: pdfDict(xObjects) });
}

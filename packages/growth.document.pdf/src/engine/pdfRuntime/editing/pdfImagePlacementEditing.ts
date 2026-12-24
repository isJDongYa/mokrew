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
import type { PdfImageEdit, PdfPageModel, Pdf2DocumentEditCommand } from '../pdfTypes.js';
import type { PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { decomposePdfImagePlacement, pdfImageOpacityResource, pdfImagePlacementMatrix } from '../content/pdfImagePlacement.js';
import { createPdfAuthoredContentStreamAst, readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from '../document/pdfDocumentAst.js';
import { pdfInlineImageEditName } from '../document/pdfResourceIds.js';
import { isPdfName, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDict, pdfName, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { addPdfImageObjects, pdfAddedImagePlan, pdfImageReplacementContext, pdfImportedImage } from './pdfImageReplacement.js';

import type { AddImage, ReplaceImage, ImageWriter, ContentWriter } from './pdfImageReplacement.js';
import type { ImageReplacement } from './pdfFormObjectEditing.js';
type Target=PdfImageEdit['target'];
export type Occurrence={pageNumber:number;imageName:string;target:Target};
export type Crop={left:number;right:number;top:number;bottom:number};
export type Placement=Parameters<typeof pdfImagePlacementMatrix>[0];
export type ImageCommand=Occurrence & (
    {kind:'pdf.deleteImage'}
    | {kind:'pdf.setImageOpacity';opacity:number}
    | ({kind:'pdf.setImagePlacement'} & Placement)
    | ({kind:'pdf.setImageCrop'} & Crop)
    | ({kind:'pdf.replaceImageOccurrence'} & Omit<ImageReplacement,'target'>)
);
type ResolveValue=(value:PdfValue | undefined)=>PdfValue | undefined;
type Program=ReturnType<typeof readPdfDocumentContentStreamAst>;
type Draft=Parameters<typeof replacePdfContentStreamAstNodes>[1][number];

export function isImageCommand(command:Pdf2DocumentEditCommand):command is Extract<Pdf2DocumentEditCommand,ImageCommand> |
    (Extract<Pdf2DocumentEditCommand,{kind:'pdf.replaceImageOccurrence'}> & ImageCommand) {
    return command.kind==='pdf.setImagePlacement' || command.kind==='pdf.setImageCrop'
        || command.kind==='pdf.setImageOpacity' || command.kind==='pdf.deleteImage'
        || command.kind==='pdf.replaceImageOccurrence' && !command.target?.nested;
}

const TARGET_FIELDS = [
    'streamObjectNumber',
    'streamGenerationNumber',
    'transformOperatorIndex',
    'operatorIndex',
] as const;

export function validatePdfImageEditCommand(model: PdfDocumentModel, page: PdfPageModel, command: AddImage | ReplaceImage | ImageCommand) {
    if (command.kind === 'pdf.addImage') return pdfAddedImagePlan(command);
    if (command.kind === 'pdf.replaceImage') return pdfImageReplacementContext(model, page, command);
    return validatePdfImageOccurrenceCommand(model, page, command);
}

export function isImageTarget(value:unknown): value is Pick<Target, typeof TARGET_FIELDS[number]> {
    if (!value || typeof value!=='object' || Array.isArray(value)) return false;
    const index=(entry:unknown)=>typeof entry==='number' && entry>=0 && Number.isSafeInteger(entry);
    return 'streamObjectNumber' in value && index(value.streamObjectNumber) && value.streamObjectNumber!==0
        && 'streamGenerationNumber' in value && index(value.streamGenerationNumber)
        && 'transformOperatorIndex' in value && index(value.transformOperatorIndex)
        && 'operatorIndex' in value && index(value.operatorIndex);
}

export function validatePdfImageOccurrenceCommand(model: PdfDocumentModel, page: PdfPageModel, command: ImageCommand) {
    validateImageName(command.imageName);
    validateTarget(command.target);
    if (command.kind === 'pdf.setImagePlacement') validatePlacement(command);
    if (command.kind === 'pdf.setImageCrop') validateCrop(command);
    if (command.kind === 'pdf.setImageOpacity' && (!Number.isFinite(command.opacity) || command.opacity < 0 || command.opacity > 1)) {
        throw new RangeError('PDF image opacity must be between 0 and 1');
    }
    if (command.kind === 'pdf.replaceImageOccurrence') {
        if (command.fit !== undefined && !['preserve','contain','cover'].includes(command.fit)) {
            throw new TypeError('Choose a supported PDF image replacement fit');
        }
        pdfImportedImage(command);
    }
    const source = pageContentSources(model, page.dict.entries.Contents, (value) => model.resolve(value))
        .find(({ key }) => key === targetKey(command.target));
    if (!source) throw new RangeError('PDF image edit target is stale or does not belong to the selected page');
    assertEditableOccurrence(source.ast, command);
}

export function writePdfImageOccurrenceCommands({
    model,
    page,
    entries,
    commands,
    nextRef,
    addObject,
    addContentStream,
    resolveValue,
    resolveDictionary,
}: ContentWriter & ImageWriter & {
    page:PdfPageModel; commands:ImageCommand[]; resolveValue:ResolveValue
}) {
    if (commands.length === 0) return;
    const rawContents = entries.Contents;
    const resolvedContents = resolveValue(rawContents);
    let contents = contentEntries(entries.Contents, resolvedContents);
    const sources = new Map(pageContentSources(model, rawContents, resolveValue).map((source) => [source.key, source]));
    // Keep named resources until the explicit whole-document cleanup pass has checked
    // shared dictionaries, nested programs and annotation appearances.
    for (const command of commands) {
        const key = targetKey(command.target);
        const source = sources.get(key);
        if (!source || contents.filter((entry) => isPdfRef(entry) && objectKey(entry.objectNumber, entry.generationNumber) === key).length !== 1) {
            throw new RangeError('PDF image edit target is stale or is not uniquely owned by the selected page content sequence');
        }
        assertEditableOccurrence(source.ast, command);
        const nodes: Draft[] = [...source.ast.nodes];
        if (command.kind === 'pdf.setImagePlacement') {
            const index = command.target.transformOperatorIndex;
            const transform = itemAt(nodes, index);
            const existing = transform.operands.every((v):v is number=>typeof v==='number') ? decomposePdfImagePlacement(transform.operands) : undefined;
            nodes[index] = { ...transform, operands: pdfImagePlacementMatrix({
                ...command,
                rotation: command.rotation ?? existing?.rotation ?? 0,
                flipX: command.flipX ?? existing?.flipX ?? false,
                skewX: command.skewX ?? existing?.skewX ?? 0,
            }) };
        }
        else if (command.kind === 'pdf.setImageCrop') {
            const replacement = pdfImageCropNodes(command);
            const cropEnd = command.target.operatorIndex - Number(Boolean(pdfImageOpacityResource(nodes[command.target.operatorIndex - 1])));
            nodes.splice(
                command.target.transformOperatorIndex + 1,
                cropEnd - command.target.transformOperatorIndex - 1,
                ...replacement,
            );
        }
        else if (command.kind === 'pdf.setImageOpacity') {
            const resources = resolveDictionary(entries.Resources) ?? page.resources;
            const states = { ...resolveDictionary(resources.entries.ExtGState)?.entries };
            let suffix = Math.round(command.opacity * 1_000_000);
            let name = `MokrewImageAlpha${suffix}`;
            while (Object.hasOwn(states, name)) {
                const existing = resolveDictionary(states[name]);
                if (existing?.entries.ca === command.opacity && Object.keys(existing.entries).every(key => key === 'Type' || key === 'ca')) break;
                name = `MokrewImageAlpha${++suffix}`;
            }
            if (!Object.hasOwn(states, name)) states[name] = pdfDict({ Type: pdfName('ExtGState'), ca: command.opacity });
            entries.Resources = pdfDict({ ...resources.entries, ExtGState: pdfDict(states) });
            const index = command.target.operatorIndex;
            const replacing = Number(Boolean(pdfImageOpacityResource(itemAt(nodes, index - 1))));
            nodes.splice(index - replacing, replacing, { ...(replacing ? nodes[index - 1] : {}),
                operator: 'gs', operands: [pdfName(name)] });
        }
        else if (command.kind === 'pdf.replaceImageOccurrence') {
            const replacement = pdfImportedImage(command);
            const resources = resolveDictionary(entries.Resources) ?? page.resources;
            const previous = resolveDictionary(resources.entries.XObject);
            const entriesByName = { ...previous?.entries };
            let suffix = 1;
            while (Object.hasOwn(entriesByName, `MokrewImage${suffix}`)) suffix += 1;
            const name = `MokrewImage${suffix}`;
            const prior=nodes[command.target.operatorIndex]?.operator==='Do'?resolveValue(entriesByName[command.imageName]):undefined;
            entriesByName[name] = addPdfImageObjects(replacement, nextRef, addObject,prior,model);
            entries.Resources = pdfDict({ ...resources.entries, XObject: pdfDict(entriesByName) });
            const index = command.target.operatorIndex;
            const { inlineImage: _inlineImage, ...draw } = itemAt(nodes, index);
            nodes[index] = { ...draw, operator:'Do', operands: [pdfName(name)] };
            if (command.fit === 'contain' || command.fit === 'cover') fitReplacement(nodes, command, replacement);
        }
        else {
            const start = command.target.transformOperatorIndex - 1;
            nodes.splice(start, command.target.operatorIndex + 2 - start);
        }
        const isOwned = isPdfRef(page.pageRef) && isPageOwnedStream(model, page.pageRef, rawContents, resolvedContents, key);
        const replacementRef = isOwned ? source.ref : nextRef();
        const replacement = isOwned ? source.stream : editableContentStream(source.stream);
        if (!isOwned) addObject(replacementRef, replacement);
        const ast = isOwned ? replacePdfContentStreamAstNodes(source.ast, nodes)
            : createPdfAuthoredContentStreamAst(model, replacementRef, nodes, source.ast);
        addContentStream(replacementRef, ast);
        contents = contents.map((entry) => sameTargetRef(entry, command.target) ? replacementRef : entry);
        sources.delete(key);
        sources.set(objectKey(replacementRef.objectNumber, replacementRef.generationNumber), {
            key: objectKey(replacementRef.objectNumber, replacementRef.generationNumber),
            ref: replacementRef,
            stream: replacement,
            ast,
        });
    }
    const oldContents = contentEntries(rawContents, resolvedContents);
    if (contents.some((reference, index) => reference !== oldContents[index])) {
        if (Array.isArray(resolvedContents)) entries.Contents = contents;
        else if(contents[0]!==undefined)entries.Contents = contents[0];
        else delete entries.Contents;
    }
}

export function fitReplacement(nodes: Draft[], {target,fit}: {target:Target; fit?:'contain'|'cover'|'preserve'}, image: {width:number;height:number}) {
    const transformIndex = target.transformOperatorIndex;
    const transform = nodes[transformIndex];
    if (!transform) throw new Error('PDF image transform is missing');
    const [a,b,c,d,e,f] = transform.operands;
    if (typeof a!=='number'||typeof b!=='number'||typeof c!=='number'||typeof d!=='number'||typeof e!=='number'||typeof f!=='number')
        throw new RangeError('Invalid PDF image transform');
    const width = Math.hypot(a,b), height = Math.hypot(c,d);
    if (!(width > 0 && height > 0)) throw new RangeError('PDF image has no visible dimensions');
    const first = nodes[transformIndex+1];
    const [left,bottom,visibleWidth,visibleHeight] = first?.operator === 're' ? first.operands : [0,0,1,1];
    if (typeof left!=='number'||typeof bottom!=='number'||typeof visibleWidth!=='number'||typeof visibleHeight!=='number'||!(visibleWidth > 0 && visibleHeight > 0)) throw new RangeError('PDF image crop has no visible dimensions');
    const widthRatio = width * visibleWidth / image.width;
    const heightRatio = height * visibleHeight / image.height;
    const scale = fit === 'contain' ? Math.min(widthRatio,heightRatio) : Math.max(widthRatio,heightRatio);
    const u = image.width * scale / width, v = image.height * scale / height;
    const x = left + (visibleWidth-u)/2, y = bottom + (visibleHeight-v)/2;
    nodes[transformIndex] = { ...transform, operands:[a*u,b*u,c*v,d*v,e+a*x+c*y,f+b*x+d*y] };
    const crop = fit === 'cover' ? pdfImageCropNodes({left:Math.max(0,(left-x)/u),right:Math.max(0,(left-x)/u),
        bottom:Math.max(0,(bottom-y)/v),top:Math.max(0,(bottom-y)/v)}) : [];
    const cropEnd = target.operatorIndex - Number(Boolean(pdfImageOpacityResource(nodes[target.operatorIndex-1])));
    nodes.splice(transformIndex+1,cropEnd-transformIndex-1,...crop);
}

function isPageOwnedStream(model: PdfDocumentModel, pageRef: PdfRefValue, contents: PdfValue|undefined, resolved: PdfValue|undefined, key: string) {
    const pageKey = objectKey(pageRef.objectNumber, pageRef.generationNumber);
    const incoming = model.objectReferences.incoming;
    const owners = new Set([pageKey]);
    if (isPdfRef(contents) && Array.isArray(resolved)) {
        const arrayKey = objectKey(contents.objectNumber, contents.generationNumber);
        if ((incoming.get(arrayKey) ?? []).every(owner => owner.fromKey === pageKey)) owners.add(arrayKey);
    }
    return (incoming.get(key) ?? []).every(owner => owner.fromKey!==null && owners.has(owner.fromKey));
}

function pageContentSources(model: PdfDocumentModel, rawContents: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined, resolveValue: ResolveValue) {
    return contentEntries(rawContents, resolveValue(rawContents)).flatMap((entry) => {
        if (!isPdfRef(entry)) return [];
        const value = resolveValue(entry);
        if (!isPdfStream(value)) return [];
        if (value.dict.entries.F !== undefined || value.dict.entries.FFilter !== undefined) {
            throw new Error('PDF image occurrence editing does not rewrite externally stored content streams');
        }
        return [{
            key: objectKey(entry.objectNumber, entry.generationNumber),
            ref: entry,
            stream: value,
            ast: readPdfDocumentContentStreamAst(model, value, { ref: entry }),
        }];
    });
}

function assertEditableOccurrence(ast: Program, command: ImageCommand) {
    const target = command.target;
    const save = ast.nodes[target.transformOperatorIndex - 1];
    const transform = ast.nodes[target.transformOperatorIndex];
    const draw = ast.nodes[target.operatorIndex];
    const restore = ast.nodes[target.operatorIndex + 1];
    const drawName = draw?.operands?.at(-1);
    const opacity = pdfImageOpacityResource(ast.nodes[target.operatorIndex - 1]);
    const middle = ast.nodes.slice(target.transformOperatorIndex + 1, target.operatorIndex - Number(Boolean(opacity)));
    const supportedMiddle = middle.length === 0 || (middle.length === 3
        && middle[0]?.operator === 're' && middle[0].operands?.length === 4
        && middle[0].operands.every(Number.isFinite)
        && middle[1]?.operator === 'W' && middle[2]?.operator === 'n');
    const external = draw?.operator === 'Do' && isPdfName(drawName) && drawName.value === command.imageName;
    const inline = draw?.operator === 'BI' && Boolean(draw.inlineImage?.spans.ei) && command.imageName === pdfInlineImageEditName;
    if (!supportedMiddle || save?.operator !== 'q' || transform?.operator !== 'cm'
        || !(external || inline) || restore?.operator !== 'Q'
        || transform.operands.length !== 6 || !transform.operands.every(Number.isFinite)) {
        throw new RangeError('PDF image edit target is stale or is not an isolated image occurrence');
    }
}

function editableContentStream(source: PdfStreamValue) {
    const entries = { ...source.dict.entries };
    delete entries.Length;
    delete entries.Filter;
    delete entries.DecodeParms;
    return pdfStream(Buffer.alloc(0), entries);
}

function validateTarget(target: Target) {
    if (!target || typeof target !== 'object' || Array.isArray(target)) {
        throw new TypeError('PDF image edit target must be an object');
    }
    for (const property of TARGET_FIELDS) {
        if (!Number.isSafeInteger(target[property]) || target[property] < 0) {
            throw new TypeError(`PDF image edit target ${property} must be a non-negative integer`);
        }
    }
    if (target.streamObjectNumber < 1) throw new RangeError('PDF image edit stream object number must be positive');
}

function validateImageName(value: string) {
    if (typeof value !== 'string' || value.length === 0 || value.length > 127) {
        throw new TypeError('PDF image edit requires a bounded image resource name');
    }
}

function validatePlacement(command: Placement) {
    for (const property of ['x', 'y'] as const) {
        if (!Number.isFinite(command[property]) || Math.abs(command[property]) > 10_000_000) {
            throw new TypeError(`PDF image placement ${property} must be finite and within page-coordinate limits`);
        }
    }
    for (const property of ['width', 'height'] as const) {
        if (!Number.isFinite(command[property]) || command[property] <= 0 || command[property] > 10_000_000) {
            throw new RangeError(`PDF image placement ${property} must be positive and at most 10000000`);
        }
    }
    if (command.rotation !== undefined
        && (!Number.isFinite(command.rotation) || Math.abs(command.rotation) > 360_000)) {
        throw new RangeError('PDF image placement rotation must be finite and within 360000 degrees');
    }
    if(command.skewX!==undefined && (!Number.isFinite(command.skewX)||Math.abs(command.skewX)>=89.999995))
        throw new RangeError('PDF 图片倾斜角过大或不可用');
    if (command.flipX !== undefined && typeof command.flipX !== 'boolean') throw new TypeError('PDF image horizontal flip must be boolean');
}

function validateCrop(command: Crop) {
    for (const property of ['left', 'top', 'right', 'bottom'] as const) {
        if (!Number.isFinite(command[property]) || command[property] < 0 || command[property] >= 1) {
            throw new RangeError(`PDF image crop ${property} must be finite and in the range [0, 1)`);
        }
    }
    if (command.left + command.right >= 1 || command.top + command.bottom >= 1) {
        throw new RangeError('PDF image crop must retain positive width and height');
    }
}

function pdfImageCropNodes(command: Crop) {
    if (command.left === 0 && command.top === 0 && command.right === 0 && command.bottom === 0) return [];
    return [
        { operator: 're', operands: [command.left, command.bottom, 1 - command.left - command.right, 1 - command.top - command.bottom] },
        { operator: 'W', operands: [] },
        { operator: 'n', operands: [] },
    ];
}

function targetKey(target: Target) {
    return objectKey(target.streamObjectNumber, target.streamGenerationNumber);
}

function contentEntries(value: PdfValue|undefined, resolved: PdfValue|undefined) {
    return value === undefined ? [] : Array.isArray(resolved) ? [...resolved] : [value];
}

function sameTargetRef(value: PdfValue, target: Target) {
    return isPdfRef(value)
        && value.objectNumber === target.streamObjectNumber
        && value.generationNumber === target.streamGenerationNumber;
}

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
import { pdfBoxCoordinates } from '@mokrew/document/pdf/document/pdfPageTree';
import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import {pdfWrapperFiles} from './pdfFileRelationships.js';
import { readPdfThumbnail } from './pdfAuthoredThumbnail.js';
import { describePdfCollectionFolders, pdfCollectionFields, readPdfCollectionSchema,
    hasPdf17AdobeExtensionLevel3 } from './pdfAttachmentCollection.js';
import { pdfIntegerValue, pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { extractPdfWebCapture } from './pdfWebCaptureStructure.js';
import { extractPdfAlternatePresentations } from './pdfAlternatePresentation.js';
import { readPdfMetadataEntry } from './pdfMetadataStructure.js';
import {
    collectPdfNameTree, pdfStructureNormalizedRect, pdfStructureRefSnapshot, pdfStructureResolvedArray, pdfStructureResolvedDict,
    pdfStructureResolvedValue, pdfStructureStringValue, pdfStructureValueType,
} from './pdfDocumentStructureHelpers.js';

const reference = (value: PdfValue | undefined) => isPdfRef(value) ? pdfStructureRefSnapshot(value) : undefined;

export function collectPdfNumberTree(document: PdfDocumentModel, root: PdfValue | undefined, {strict=false}: {strict?:boolean}={}) {
    const diagnostics: {code:string;ref?:string;depth:number;index?:number;key?:number;previous?:number;previousRef?:string;expected?:number[]}[]=[];
    const issue=(reason: string,ref: string | undefined,depth: number,detail:Pick<typeof diagnostics[number],"index"|"key"|"previous"|"previousRef"|"expected">={})=>{
        const diagnostic={code:'pdf-number-tree.'+reason,...(ref !== undefined && { ref }),depth,...detail};
        if (strict) throw Object.assign(new Error('Invalid PDF number tree at '+(ref??'direct dictionary')+' ('+reason+')'),
            {code:diagnostic.code,detail:diagnostic});
        if (diagnostics.length<256) diagnostics.push(diagnostic);
    };
    const nodes: {ref?:string;depth:number;entryCount:number;kidCount:number;limits?:number[]}[] = [];
    const entries: {key:number;value:PdfValue;sourceNodeRef?:string;depth:number}[] = [];
    const visited = new Set<string>();
    function visit(value: PdfValue | undefined, depth: number) {
        if (value === undefined) return;
        const ref = reference(value);
        if (depth>40) return issue('depth',ref,depth);
        if (ref && visited.has(ref)) return issue('repeated-node',ref,depth);
        if (ref) visited.add(ref);
        const node = pdfStructureResolvedDict(document, value);
        if (!node) return issue('invalid-node',ref,depth);
        const start=entries.length;
        const numbers = pdfStructureResolvedArray(document, node.entries.Nums);
        const kids = pdfStructureResolvedArray(document, node.entries.Kids);
        const limits = pdfStructureResolvedArray(document, node.entries.Limits);
        nodes.push({ ...(ref !== undefined && { ref }), depth, entryCount:Math.floor(numbers.length / 2), kidCount:kids.length,
            ...(limits.length === 2 && limits.every((item):item is number=>typeof item==="number" && Number.isSafeInteger(item)) ? { limits } : {}), });
        if (Object.hasOwn(node.entries,'Nums')===Object.hasOwn(node.entries,'Kids')) issue('node-kind',ref,depth);
        if (numbers.length%2) issue('incomplete-pair',ref,depth,{index:numbers.length-1});
        for (let index = 0; index + 1 < numbers.length; index += 2) {
            const key=numbers[index];
            const entryValue=numbers[index+1];
            if (entryValue===undefined || typeof key!=="number" || !Number.isSafeInteger(key)) {
                issue('non-integer',ref,depth,{index});
                continue;
            }
            const previous=entries.at(-1);
            if (previous && key<=previous.key) issue('order',ref,depth,
                {index,key,previous:previous.key,...optionalField('previousRef', previous.sourceNodeRef)});
            entries.push({ key, value:entryValue, ...optionalField('sourceNodeRef', ref), depth });
        }
        for (const kid of kids) visit(kid, depth + 1);
        const first=entries[start], last=entries.at(-1);
        if (depth && first && last && (limits.length!==2 || limits[0]!==first.key || limits[1]!==last.key)) {
            issue('limits',ref,depth,{expected:[first.key,last.key]});
        }
    }
    visit(root, 0);
    return { rootRef:reference(root), nodes, entries, ...(diagnostics.length ? {diagnostics} : {}) };
}

function numberTreeSnapshot(document: PdfDocumentModel, source: PdfValue | undefined) {
    const tree = collectPdfNumberTree(document, source);
    return tree.nodes.length ? {
        ...tree,
        entries: tree.entries.map(({ value, ...entry }) => ({
            ...entry, valueRef:reference(value), valueType:pdfStructureValueType(pdfStructureResolvedValue(document,value)),
        })),
    } : undefined;
}

function namedStreams(document: PdfDocumentModel,tree: PdfValue | undefined) {
    return collectPdfNameTree(document,tree).entries.flatMap(({name,value}) => {
        const stream=pdfStructureResolvedValue(document,value);
        return isPdfStream(stream) ? [{name,ref:reference(value),storedBytes:stream.data.length}] : [];
    });
}
function legacyCollectionNavigator(document: PdfDocumentModel,collection: PdfDictValue,navigator: PdfDictValue | null) {
    if (!navigator || !hasPdf17AdobeExtensionLevel3(document)) return;
    const {entries}=navigator;
    const get = (key: string) => pdfStructureResolvedValue(document,entries[key]);
    const text = (key: string) => pdfStructureStringValue(get(key));
    const movie = text('SWF');
    const assets = namedStreams(document,entries.Resources);
    const localizedStrings = collectPdfNameTree(document,entries.Strings).entries.flatMap(({name,value}) => {
        const label=pdfStructureStringValue(pdfStructureResolvedValue(document,value));
        return label===undefined ? [] : [{name,value:label}];
    });
    return {
        name:text('Name'),description:text('Desc'),category:text('Category'),id:text('ID'),version:text('Version'),
        apiVersion:text('APIVersion'),locale:text('Locale'),loadType:pdfNameValue(get('LoadType')) ?? 'Default',
        icon:text('Icon'),movie,movieEmbedded:assets.some(item=>item.name===movie),assets,localizedStrings,
        initialFields:readPdfCollectionSchema(document,entries.InitialFields),
        collectionResources:namedStreams(document,collection.entries.Resources),
    };
}

function catalogCollection(document: PdfDocumentModel) {
    const value = document.catalog.entries.Collection;
    const collection = pdfStructureResolvedDict(document,value);
    if (!collection) return undefined;
    const get = (key: string) => pdfStructureResolvedValue(document,collection.entries[key]);
    const sort = pdfStructureResolvedDict(document,collection.entries.Sort);
    const sortValues = pdfStructureResolvedValue(document,sort?.entries.S);
    const ascending = pdfStructureResolvedValue(document,sort?.entries.A);
    const navigator = pdfStructureResolvedDict(document,collection.entries.Navigator);
    const legacyNavigator = legacyCollectionNavigator(document,collection,navigator);
    const layout = pdfStructureResolvedValue(document,navigator?.entries.Layout);
    const layouts = Number.parseInt(effectivePdfVersion(document) ?? '',10)>=2 && navigator
        ? (Array.isArray(layout) ? layout : [layout]).map(item=>pdfNameValue(pdfStructureResolvedValue(document,item))).filter(Boolean) : [];
    const folders = describePdfCollectionFolders(document);
    const fields = pdfCollectionFields(document);
    const payloads=pdfWrapperFiles(document);
    const initial=get('D');
    return {
        ...(payloads.length?{encryptedWrapper:{count:payloads.length,
            initialPayload:typeof initial==='string' && payloads.includes(initial),hidden:pdfNameValue(get('View'))==='H'}}:{}),
        ref:reference(value), view:pdfNameValue(get('View')) ?? 'D', initialDocument:pdfStructureStringValue(get('D')),
        sort:(Array.isArray(sortValues) ? sortValues : sortValues ? [sortValues] : []).flatMap((value,index) => {
            const key = pdfNameValue(value);
            return key ? [{ key, ascending:(Array.isArray(ascending) ? ascending[index] : ascending) !== false }] : [];
        }),
        navigatorRef:reference(collection.entries.Navigator),
        ...(layouts.length ? {navigator:{layouts,selected:layouts.find(value=>value==='D' || value==='Tree' && folders.length) ?? 'D'}} : {}),
        ...(legacyNavigator ? {legacyNavigator} : {}),
        ...(folders.length ? {folders} : {}), split:pdfNameValue(get('Split')) ?? undefined,
        keys:Object.keys(collection.entries).filter(key => key !== 'Type'),
        fields,
    };
}

function documentRequirements(document: PdfDocumentModel) {
    return pdfStructureResolvedArray(document, document.catalog.entries.Requirements).flatMap((raw,index) => {
        const entry=pdfStructureResolvedDict(document,raw);
        const get=(key: string)=>pdfStructureResolvedValue(document,entry?.entries[key]);
        const type=pdfNameValue(get('S'));
        if (!entry || !type) return [];
        const version=get('V');
        const declaredHandlers=get('RH');
        const handlers=(Array.isArray(declaredHandlers) ? declaredHandlers : declaredHandlers ? [declaredHandlers] : []).flatMap(rawHandler => {
            const handler=pdfStructureResolvedDict(document,rawHandler);
            if (!handler) return [];
            const mode=pdfNameValue(pdfStructureResolvedValue(document,handler.entries.S));
            const script=mode==='JS' ? pdfStructureStringValue(pdfStructureResolvedValue(document,handler.entries.Script)) : undefined;
            return mode ? [{ mode, ref:reference(rawHandler), scriptDeclared:handler.entries.Script!==undefined,
                ...(script===undefined ? {} : {script}) }] : [];
        });
        const penalty=pdfIntegerValue(get('Penalty'));
        const signing=pdfStructureResolvedDict(document,entry.entries.DigSig);
        const signature=signing && ['DigSig','DigSigMDP','DigSigValidation'].includes(type) ? {
            ref:reference(entry.entries.DigSig),
            filter:pdfNameValue(pdfStructureResolvedValue(document,signing.entries.Filter)) ?? undefined,
            subFilter:pdfNameValue(pdfStructureResolvedValue(document,signing.entries.SubFilter)) ?? undefined,
        } : undefined;
        return [{
            index, type, ref:reference(raw),
            ...('Penalty' in entry.entries ? { penalty } : {}),
            ...(version===undefined ? {} : {version:pdfNameValue(version) ?? pdfStructureValueType(version)}),
            ...(signature ? {signature} : {}),
            handlers,
        }];
    });
}

function articleThreads(document: PdfDocumentModel, pages: import('@mokrew/document/pdf/syntax/pdfValues').ParsedPdfPage[]) {
    const byRef = new Map(pages.map(page => [reference(page.pageRef), page]));
    return pdfStructureResolvedArray(document, document.catalog.entries.Threads).flatMap(value => {
        const thread = pdfStructureResolvedDict(document,value);
        if (!thread) return [];
        const firstRef = reference(thread.entries.F);
        const threadRef = reference(value);
        const info = pdfStructureResolvedDict(document,thread.entries.I);
        const beads: {ref?:string;pageRef?:string;pageNumber?:number;readingOrder?:number;rect:ReturnType<typeof pdfStructureNormalizedRect>;previousRef?:string;nextRef?:string}[] = [];
        const seen = new Set<string | undefined>();
        let bead = thread.entries.F;
        while (reference(bead) && !seen.has(reference(bead)) && seen.size < 100_000) {
            const ref = reference(bead);
            seen.add(ref);
            const dict = pdfStructureResolvedDict(document,bead);
            if (!dict) break;
            const pageRef = reference(dict.entries.P);
            const page = byRef.get(pageRef);
            const siblings = page && pdfStructureResolvedArray(document,page.dict.entries.B);
            const readingOrder = Array.isArray(siblings) ? siblings.findIndex(value => reference(value) === ref) : -1;
            beads.push({ ...(ref !== undefined && { ref }), ...(pageRef !== undefined && { pageRef }), ...optionalField('pageNumber', page?.pageNumber), ...(!(readingOrder < 0) && { readingOrder: readingOrder + 1 }),
                rect:pdfStructureNormalizedRect(pdfStructureResolvedValue(document,dict.entries.R)),
                ...optionalField('previousRef', reference(dict.entries.V)), ...optionalField('nextRef', reference(dict.entries.N)) });
            bead = dict.entries.N;
        }
        const closed = Boolean(firstRef && reference(bead) === firstRef && beads.every((entry,index) =>
            entry.previousRef === beads[(index + beads.length - 1) % beads.length]?.ref));
        const metadata=thread.entries.Metadata===undefined ? undefined : readPdfMetadataEntry(document,thread.entries.Metadata);
        return [{ ref:threadRef, firstRef, title:pdfStructureStringValue(info?.entries.Title), closed, beads,
            ...(metadata ? { metadata } : {}) }];
    });
}

function rasterPageStrips(document: PdfDocumentModel, pages: import('@mokrew/document/pdf/syntax/pdfValues').ParsedPdfPage[]) {
    return pages.map(page => {
        const resources = pdfStructureResolvedDict(document,page.resources?.entries.XObject);
        const images = Object.entries(resources?.entries ?? {}).flatMap(([name,value]) => {
            const source = pdfStructureResolvedValue(document,value);
            if (!isPdfStream(source) || pdfNameValue(source.dict.entries.Subtype) !== 'Image') return [];
            const get = (key: string) => pdfStructureResolvedValue(document,source.dict.entries[key]);
            const space = get('ColorSpace');
            const colorSpace = pdfNameValue(Array.isArray(space) ? space[0] : space);
            const profileRef = colorSpace === 'ICCBased' && Array.isArray(space) ? reference(space[1]) : undefined;
            return [{ name, ref:reference(value), width:pdfIntegerValue(get('Width')) ?? undefined,
                height:pdfIntegerValue(get('Height')) ?? undefined, colorSpace, profileRef,
                bitsPerComponent:pdfIntegerValue(get('BitsPerComponent')) ?? undefined,
                filter:pdfNameValue(get('Filter')) ?? undefined }];
        });
        const strips = images.filter(image => /^strip[0-9]+$/u.test(image.name)).sort((left,right) =>
            Number(left.name.slice(5)) - Number(right.name.slice(5)));
        const firstStrip = strips[0];
        const width = firstStrip?.width;
        const consistent = Boolean(width && strips.every((strip,index) => strip.name === 'strip' + index && strip.width === width
            && strip.height !== undefined && strip.height > 0 && strip.colorSpace === firstStrip?.colorSpace && strip.profileRef === firstStrip?.profileRef
            && strip.bitsPerComponent === firstStrip?.bitsPerComponent));
        const [left,bottom,right,top] = pdfBoxCoordinates(page.mediaBox);
        const height = consistent ? strips.reduce((sum, strip) => sum + (strip.height ?? 0),0) : undefined;
        return { pageNumber:page.pageNumber, strips, unspecifiedImages:images.filter(image => !strips.includes(image)).map(image => image.name),
            ...(width !== undefined && height !== undefined ? { width, height, pixelsPerInch: [
                Math.round(720 * width / (right - left)) / 10,
                Math.round(720 * height / (top - bottom)) / 10,
            ] } : {}) };
    });
}

export function readPdfAuthoredThumbnail(document: PdfDocumentModel, pageNumber: number, environmentBonds: PdfEnvironment) {
    const page = document.getPages()[pageNumber-1];
    return readPdfThumbnail(document, page?.dict.entries.Thumb, environmentBonds, page?.resources);
}

export function extractPdfCatalogResources(document: PdfDocumentModel, rasterDeclaration = false) {
    const pages = document.getPages();
    const names = pdfStructureResolvedDict(document,document.catalog.entries.Names);
    const legacyXfaResources=hasPdf17AdobeExtensionLevel3(document)
        ? namedStreams(document,names?.entries.XFAResources) : [];
    const templateInstantiations=pages.flatMap(page=>{
        const template=pdfNameValue(pdfStructureResolvedValue(document,page.dict.entries.TemplateInstantiated));
        return template ? [{ pageNumber:page.pageNumber,template }] : [];
    });
    const thumbnails = pages.flatMap(page => {
        const value = page.dict.entries.Thumb;
        const thumb = pdfStructureResolvedValue(document,value);
        if (!isPdfStream(thumb)) return [];
        const get = (key: string) => pdfStructureResolvedValue(document,thumb.dict.entries[key]);
        return [{ pageNumber:page.pageNumber, ref:reference(value), width:pdfIntegerValue(get('Width')) ?? undefined,
            height:pdfIntegerValue(get('Height')) ?? undefined, byteLength:thumb.data.byteLength }];
    });
    const pieceInfo = [{ dict:document.catalog, pageNumber: undefined }, ...pages].flatMap(owner => {
        const pieces = pdfStructureResolvedDict(document,owner.dict.entries.PieceInfo);
        return Object.entries(pieces?.entries ?? {}).flatMap(([application,value]) => {
            const entry = pdfStructureResolvedDict(document,value);
            if (!entry) return [];
            const lastModified = pdfStructureResolvedValue(document,entry.entries.LastModified);
            return [{ application, pageNumber:owner.pageNumber, ref:reference(value), lastModified:pdfStructureStringValue(lastModified),
                privateRef:reference(entry.entries.Private), privateType:pdfStructureValueType(pdfStructureResolvedValue(document,entry.entries.Private)) }];
        });
    });
    return {
        thumbnails,
        articleThreads:articleThreads(document,pages),
        pieceInfo,
        collection:catalogCollection(document),
        requirements:documentRequirements(document),
        webCapture:extractPdfWebCapture(document),
        alternatePresentations:extractPdfAlternatePresentations(document),
        ...(legacyXfaResources.length ? {legacyXfaResources} : {}),
        ...(templateInstantiations.length ? {templateInstantiations} : {}),
        ...(rasterDeclaration ? { rasterPages:rasterPageStrips(document,pages) } : {}),
        numberTrees: [
            ['PageLabels', document.catalog.entries.PageLabels],
            ['ParentTree',pdfStructureResolvedDict(document,document.catalog.entries.StructTreeRoot)?.entries.ParentTree],
        ].flatMap(([name, value]) => {
            const tree = numberTreeSnapshot(document,value);
            return tree ? [{ name, ...tree }] : [];
        }),
    };
}

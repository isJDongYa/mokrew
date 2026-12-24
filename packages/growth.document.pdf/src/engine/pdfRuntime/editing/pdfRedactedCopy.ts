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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import { pdfDictFromValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import type { PdfGraphicsState, PdfContentAstNode, PdfEnvironment, PdfTextTrace, PdfRenderOpSnapshot, PdfMatrix } from '../pdfTypes.js';
import type { ParsedPdfDocument } from '../pdfTypes.js';
import type { ParsedPdfPage, PdfDocumentMutation, PdfNameValue, PdfDictValue, PdfPageModel, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { privateValue } from '../privateEntries.js';
import { createHash } from 'node:crypto';
import { isPdfLigature } from '../font/pdfTextRun.js';
import { interpretPdfPage } from '../content/pdfPageInterpreter.js';
import { applyPdfDocumentAstMutation, createPdfAuthoredContentStreamAst, createPdfDocumentAst, readPdfAstContentStream,
    replacePdfContentStreamAstNodes } from '../document/pdfDocumentAst.js';
import { compilePdfFullCopy } from '../document/pdfDocumentCompiler.js';
import { createParsedPdfDocumentFromModel } from '../document/pdfParsedDocument.js';
import { pdfStructureRefKey } from '../document/pdfDocumentStructureHelpers.js';
import { inspectReachablePdfValues, omitPdfValue } from '../document/pdfFullRewrite.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { pdfPageUserSpaceTransform } from '../geometry/pdfPageGeometry.js';
import { pdfRedactionPolygons } from '../geometry/pdfRedactionGeometry.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { verifyNativePdfOcrBounds } from './pdfRedactionOcr.js';
import { createPdfPathRedactionPlanner, type RedactionCanvas, type PathEdit } from './pdfRedactionPaths.js';
import { createPdfOptionalContentVisibilityContext } from '../content/pdfOptionalContentVisibility.js';
import { preparePdfImageRedaction } from './pdfRedactionImages.js';
import { countPdfSignatures } from './pdfSignatureEditingPolicy.js';
import { resolvePdfArray } from './pdfSessionMutationValues.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { assertNonTextDisjoint, boxPolygon, covers, expandedPolygon, normalizedBox, outlinePolygon,
    overlaps, point, strokePadding, type Polygon } from './pdfRedactionCoverage.js';

type LabelWriter = ReturnType<typeof import('../../../redaction-preview.js').redactionLabelWriter>;
type Mark = ReturnType<typeof listMarks>[number];
type Tag = {
    source?:PdfRefValue; index:number; property?:PdfNameValue|PdfDictValue;
    optional:boolean; hidden:boolean; depth:number;
};
type Area = {regions:Polygon[]; hits:number; effects?:{glyphHits:number; invisibleGlyphHits:number; wholeGlyphHits:number}};
type Group = ReturnType<typeof analyzePage>['groups'][number];
type Run = PdfTextTrace & {
    ctm:PdfMatrix; lineWidth:number; miterLimit:number; operatorIndex:number; stream?:PdfRefValue;
};
type TextEdits = Map<number, (string|number)[]>;
type StreamChanges = {
    stream:PdfRefValue; edits:Map<number,TextEdits>; aliases:Set<number>; paths:PathEdit[];
};
type ContentAst = NonNullable<ReturnType<typeof readPdfAstContentStream>>;
type ContentOps = Parameters<typeof replacePdfContentStreamAstNodes>[1][number][];
type Mcids = Map<number,Set<Group>>;
type SelectionRange = {page:number;polygons:Polygon[]};

const refKey = (ref: PdfValue | undefined) => isPdfRef(ref) ? objectKey(ref.objectNumber,ref.generationNumber) : '';
const textAliases = new Set(['ActualText','Alt','E','T']);
const withoutAliases = (entries: Record<string, PdfValue>) => Object.fromEntries(Object.entries(entries).filter(([key]) => !textAliases.has(key)));
const operation = (operator: string, operands: readonly PdfValue[] = []) => ({ operator, operands });
const failure = 'This mark includes PDF content that cannot be safely removed as text. No copy was created.';

function assertWritable(model: PdfDocumentModel) {
    if (model.security.encrypted || countPdfSignatures(model)) throw new Error('Open an unsigned and unencrypted PDF to redact text');
}

function listMarks(model: PdfDocumentModel) {
    return model.getPages().flatMap(page => resolvePdfArray(model,page.dict.entries.Annots).flatMap((ref,index) => {
        const annotation = model.resolve(ref);
        if (!isPdfRef(ref) || !isPdfDict(annotation)) return [];
        const entries = annotation.entries;
        if (pdfNameValue(model.resolve(entries.Subtype)) !== 'Redact') return [];
        const rect = normalizedBox(model.resolve(entries.Rect));
        if (!rect || rect[0] >= rect[2] || rect[1] >= rect[3]) return [];
        const annotationId = 'annot:' + pdfStructureRefKey(ref);
        return [{ id:page.pageNumber + '/' + annotationId, annotationId, page:page.pageNumber, index:index+1,
            rect, ref, annotation }];
    }));
}

export function pdfTextRedactionOptions(model: PdfDocumentModel) {
    assertWritable(model);
    return {
        marks:listMarks(model).map(({ id, annotationId, page, index, rect }) => ({ id, annotationId, page, index, rect })),
        ...(model.catalog.entries.OCProperties !== undefined ? { hasLayers:true } : {}),
    };
}

function contentsOf(model: PdfDocumentModel, page: PdfPageModel) {
    const raw = page.dict.entries.Contents;
    if (raw === undefined) return [];
    const resolved = model.resolve(raw);
    return isList(resolved) ? resolved : [raw];
}

function assertExclusive(model: PdfDocumentModel, page: PdfPageModel, ref: PdfRefValue) {
    const contentsRef = page.dict.entries.Contents;
    const direct = refKey(page.pageRef);
    const owner = isList(model.resolve(contentsRef)) && isPdfRef(contentsRef) ? refKey(contentsRef) : direct;
    const matching = (key: string, parent: string, entry: string | undefined) => {
        const uses = model.objectReferences.incoming.get(key) ?? [];
        return uses.length===1 && uses[0]?.fromKey===parent && (entry===undefined || uses[0].path[0]===entry);
    };
    if (!matching(refKey(ref), owner, owner === direct ? 'Contents' : undefined)
        || owner !== direct && !matching(owner,direct,'Contents')) throw new Error('The selected page shares its PDF content stream. No copy was created.');
}

function glyphReplacements<T extends Area>(run:Run, groups:T[], selectedGroup?: (group:T)=>void) {
    const { decoded, font, rawText, outlines, ctm, textState } = run;
    const { renderingMode, fontSize, charSpacing, wordSpacing, horizontalScale } = textState;
    const scale = fontSize * horizontalScale / 100;
    const supported = font.subtype && font.subtype !== 'Type3'
        && (font.fontSource === 'embedded' || font.fontSource === 'standard-font')
        && (font.subtype !== 'Type0' || font.predefinedCMap === 'Identity-H' && font.fontSource === 'embedded')
        && renderingMode >= 0 && renderingMode < 4 && Math.abs(scale) > 1e-9;
    const selected = new Set<number>();
    const glyphs = decoded.glyphs;
    if (!supported || !glyphs.length) throw new Error(failure);
    const positions = glyphs.map((glyph, index) => {
        if (font.subtype === 'Type0' && glyph.codeBytes.length !== 2) throw new Error(failure);
        const outline = outlines[index];
        if (outline) {
            if (outline.sourceKey.startsWith('fallback-')) throw new Error(failure);
            const polygon = outlinePolygon(outline.path, multiplyPdfMatrix(ctm,outline.transform));
            return renderingMode === 1 || renderingMode === 2 || renderingMode === 5 || renderingMode === 6
                ? expandedPolygon(polygon,strokePadding(ctm,run.lineWidth,run.miterLimit)) : polygon;
        }
        if (!glyph.text.trim() && glyph.codeBytes.length === 1 && glyph.codeBytes[0] === 32) return undefined;
        throw new Error(failure);
    });
    for (const group of groups) for (const region of group.regions) {
        const hits = positions.flatMap((polygon,index) => polygon && overlaps(polygon,region) ? [index] : []);
        const first=hits[0], last=hits.at(-1);
        if (first===undefined || last===undefined) continue;
        group.hits += hits.length;
        if (group.effects) {
            group.effects[renderingMode === 3 ? 'invisibleGlyphHits' : 'glyphHits'] += hits.length;
            group.effects.wholeGlyphHits += hits.filter(i => { const glyph=glyphs[i]; return glyph && isPdfLigature(glyph); }).length;
            selectedGroup?.(group);
        }
        for (const index of hits) selected.add(index);
        for (let index = first+1; index < last; index += 1) {
            if (!positions[index]) selected.add(index);
        }
    }
    if (!selected.size) return undefined;
    if (Buffer.from(glyphs.flatMap(glyph => glyph.codeBytes)).toString('latin1') !== rawText) throw new Error(failure);
    const replacement: (number|string)[] = [];
    for (const [index,glyph] of glyphs.entries()) {
        const bytes = Buffer.from(glyph.codeBytes).toString('latin1');
        if (glyph.width===undefined) throw new Error(failure);
        const actualAdvance = glyph.width + (charSpacing + (bytes === ' ' ? wordSpacing : 0)) * horizontalScale / 100;
        const value = selected.has(index) ? -1000*actualAdvance/scale : bytes;
        if (typeof value === 'number' && (!Number.isFinite(value) || Math.abs(value) >= 1e10)) throw new Error(failure);
        const previous = replacement.at(-1);
        if (typeof value === 'number' && typeof previous === 'number') replacement[replacement.length-1]=previous+value;
        else if (typeof value === 'string' && typeof previous === 'string') replacement[replacement.length-1]=previous+value;
        else replacement.push(value);
    }
    return { replacement, count:selected.size };
}

function rewriteText(node: ContentAst['nodes'][number], replacements: TextEdits): ContentOps {
    const input = node.operator === 'TJ' ? node.operands[0] : [node.operands.at(-1)];
    if (!isList(input) || !['Tj','TJ',"'",'"'].includes(node.operator)) throw new Error(failure);
    let index = 0;
    const entries = input.flatMap<PdfValue>(value => {
        if (value === undefined) throw new Error(failure);
        return typeof value === 'string' ? (replacements.get(index++) ?? [value]) : [value];
    });
    const show = { ...node, operator: 'TJ', operands: [entries] };
    if (node.operator === "'") return [operation('T*'),show];
    if (node.operator === '"') {
        const [wordSpacing, charSpacing] = node.operands;
        if (typeof wordSpacing!=='number' || typeof charSpacing!=='number' || ![wordSpacing,charSpacing].every(Number.isFinite)) throw new Error(failure);
        return [operation('Tw',[wordSpacing]),operation('Tc',[charSpacing]),operation('T*'),show];
    }
    return [show];
}

function rewriteStream(ast: ContentAst | undefined, text: Map<number, TextEdits>, aliasIndexes: Set<number>, paths: PathEdit[]) {
    if (!ast || ast.opaque) throw new Error(failure);
    const nodes: ContentOps = [...ast.nodes];
    const edits: {first:number; index:number; replacement:ContentOps}[] = [...paths];
    for (const index of new Set([...text.keys(),...aliasIndexes])) {
        const node = ast.nodes[index];
        if (!node) throw new Error(failure);
        const replacements = text.get(index);
        const nodesToWrite = replacements ? rewriteText(node,replacements) : [];
        if (aliasIndexes.has(index)) {
            if (node.operator !== 'BDC' || node.operands[0]===undefined || !isPdfDict(node.operands[1])) throw new Error(failure);
            nodesToWrite.push({ ...node, operands: [node.operands[0], pdfDict(withoutAliases(node.operands[1].entries))] });
        }
        edits.push({ first: index, index, replacement: nodesToWrite });
    }
    let previous = ast.nodes.length;
    for (const { first, index, replacement } of edits.sort((a,b) => b.first-a.first)) {
        if (first < 0 || first > index || index >= previous) throw new Error(failure);
        nodes.splice(first, index - first + 1, ...replacement);
        previous = first;
    }
    return replacePdfContentStreamAstNodes(ast, nodes);
}

function structureAliases(model: PdfDocumentModel, targets: Map<string,Mcids>) {
    const affected = new Set<PdfDictValue>();
    if (!targets.size) return affected;
    const active = new Set<PdfDictValue | PdfValue[]>();
    // Propagate the region identities up the structure tree. One semantic
    // alias can describe several MCIDs, possibly from different pages.
    const visit = (raw: PdfValue | undefined, page: string, depth = 0):Set<Group> | undefined => {
        if (depth > 128) throw new Error(failure);
        const value = model.resolve(raw);
        if (typeof value==="number" && Number.isSafeInteger(value)) return targets.get(page)?.get(value);
        if (!isPdfDict(value) && !isList(value)) return;
        if (active.has(value)) throw new Error(failure);
        active.add(value);
        const hit = new Set<Group>();
        const merge = (groups: Set<Group> | undefined) => { for (const group of groups ?? []) hit.add(group); };
        if (isList(value)) {
            for (const child of value) merge(visit(child,page,depth+1));
        } else {
            const entries = value.entries;
            const location = refKey(entries.Pg) || page;
            const content = typeof entries.MCID==="number" ? targets.get(location)?.get(entries.MCID) : undefined;
            if (content && entries.Stm) throw new Error(failure);
            merge(content);
            merge(visit(entries.K,location,depth+1));
            if (hit.size && Object.keys(entries).some(key => textAliases.has(key))) {
                affected.add(value);
                for (const group of hit) group.aliases.add(value);
            }
        }
        active.delete(value);
        return hit;
    };
    const root = model.resolve(model.catalog.entries.StructTreeRoot);
    if (isPdfDict(root)) visit(root.entries.K,'');
    return affected;
}

function scrubStructureAliases(value: PdfValue, aliases: ReadonlySet<PdfDictValue>): PdfValue {
    if (isList(value)) {
        const entries = value.map(entry => scrubStructureAliases(entry, aliases));
        return entries.every((entry: unknown, index: number) => entry === value[index]) ? value : entries;
    }
    if (isPdfStream(value)) {
        const dict = scrubStructureAliases(value.dict, aliases);
        if(!isPdfDict(dict)) throw new Error(failure);
        return dict === value.dict ? value : { ...value, dict };
    }
    if (!isPdfDict(value)) return value;
    const remove = aliases.has(value);
    const entries: Record<string,PdfValue> = {};
    let changed = false;
    for (const [key, field] of Object.entries(value.entries)) {
        if (remove && textAliases.has(key)) {
            changed = true;
            continue;
        }
        const entry = scrubStructureAliases(field, aliases);
        Object.defineProperty(entries, key, { value:entry, enumerable:true, writable:true, configurable:true });
        if (entry !== field) changed = true;
    }
    return changed ? pdfDict(entries) : value;
}

function analyzePage(model: PdfDocumentModel, document: ParsedPdfDocument, page: ParsedPdfPage, marks: Mark[], environmentBonds: PdfEnvironment, canvas: RedactionCanvas | undefined, imagePlan: ReturnType<typeof preparePdfImageRedaction>, labelWriter: LabelWriter | undefined) {
    const pageMatrix = pdfPageUserSpaceTransform(page);
    const layers = createPdfOptionalContentVisibilityContext(document,{usage:'View'});
    const groups = marks.flatMap(mark => {
        const read = (key: string) => model.resolve(mark.annotation.entries[key]);
        const flags=read('F') ?? 0;
        if (read('RO') || typeof flags!=='number' || (flags & (64 | 128))) throw new Error('This PDF redaction mark has a custom appearance or is locked');
        const color = read('IC');
        if (color !== undefined && (!isList(color) || color.length !== 3 || !color.every((channel):channel is number=>typeof channel==='number' && Number.isFinite(channel) && channel>=0 && channel<=1))) {
            throw new Error('Invalid PDF redaction fill color');
        }
        const text=decodePdfTextString(read('OverlayText'));
        if(read('OverlayText')&&(!text||!labelWriter||!color))throw new Error('This PDF redaction mark has a custom appearance or is locked');
        const caption=text?{text,defaultAppearance:read('DA'),repeat:read('Repeat')===true,justify:read('Q')}:undefined;
        const polygons = pdfRedactionPolygons(mark.rect,read('QuadPoints'));
        return polygons.map((polygon,index) => {
            const key=mark.id+'#'+index;
            return { id:mark.id, key, area:index+1, polygons:[polygon], regions:[polygon.map(p => point(pageMatrix,p))],
                fill:color, caption, hits:0, aliases:new Set<Tag|PdfDictValue>(), effects:{glyphHits:0,invisibleGlyphHits:0,wholeGlyphHits:0,
                    pathPaints:0,imagePaints:0,ocrBlocks:0,selectedAnnotations:1,otherAnnotations:0,
                    optionalContent:false,hiddenByDefault:false,...imagePlan?.details(key)} };
        });
    });
    const regions = groups.flatMap(group => group.regions);
    const selected = new Set(marks.map(mark => mark.annotation));
    for (const annotationRef of resolvePdfArray(model,page.dict.entries.Annots)) {
        const annotation = model.resolve(annotationRef);
        if(!isPdfDict(annotation)) throw new Error(failure);
        if (selected.has(annotation)) continue;
        const rect = normalizedBox(model.resolve(annotation?.entries?.Rect));
        if (!rect) throw new Error(failure);
        const polygon = boxPolygon(rect).map(p => point(pageMatrix,p));
        if (regions.some(region => overlaps(region,polygon))) throw new Error('This redaction mark intersects a PDF annotation. No copy was created.');
    }
    const targetStreams = new Map<string,StreamChanges>();
    const removedOcr = new Set<string>();
    const changedMcids = new Map<number,Set<typeof groups[number]>>();
    const tags: Tag[] = [];
    const target = (stream: PdfRefValue | undefined): StreamChanges => {
        if (!stream) throw new Error(failure);
        const key = refKey(stream);
        const prior=targetStreams.get(key);
        if (prior) return prior;
        assertExclusive(model,page,stream);
        const next:StreamChanges={ stream, edits:new Map<number, TextEdits>(), aliases:new Set<number>(), paths:[] };
        targetStreams.set(key,next);
        return next;
    };
    let glyphs = 0;
    let paths = 0;
    let textOpen = false;
    const planner = createPdfPathRedactionPlanner(groups,canvas);
    const verifiedPaints = new Set<PdfRenderOpSnapshot>();
    const noteTaggedContent = (group:typeof groups[number]) => {
        for (const tag of tags) {
            if (isPdfName(tag.property)) throw new Error(failure);
            const entries = tag.property?.entries ?? {};
            if (!tag.source && (Number.isSafeInteger(entries.MCID) || Object.keys(entries).some(key => textAliases.has(key)))) throw new Error(failure);
            if (tag.optional) {
                group.effects.optionalContent=true;
                if (tag.hidden) group.effects.hiddenByDefault=true;
            }
            if (typeof entries.MCID==="number" && Number.isSafeInteger(entries.MCID)) {
                const owners=changedMcids.get(entries.MCID) ?? new Set<typeof groups[number]>();
                owners.add(group);
                changedMcids.set(entries.MCID,owners);
            }
            if (Object.keys(entries).some(key => textAliases.has(key))) {
                target(tag.source).aliases.add(tag.index);
                group.aliases.add(tag);
            }
        }
    };
    const analysis = {
        includeHidden:true,
        content(ast: import('../pdfTypes.js').PdfContentStreamAst) {
            if (ast.trailingOperandCount) throw new Error('The PDF has text operands split across streams. No copy was created.');
        },
        skipStream(source: PdfStreamValue, ref: PdfRefValue | undefined, state: Parameters<typeof verifyNativePdfOcrBounds>[3]) {
            if (privateValue(source.dict.entries, 'MokrewOCR') !== true) return false;
            if (textOpen || state.pathOpen) throw new Error(failure);
            const shape = verifyNativePdfOcrBounds(model,page,source,state,pageMatrix).map(p => point(pageMatrix,p));
            const hit = groups.filter(group => group.regions.some(polygon => overlaps(polygon,shape)));
            const firstHit=hit[0];
            if (!firstHit) return true;
            // Native OCR stores a line in one isolated stream. Visible blocks may also record
            // the original line as metadata, so a partial hit cannot be edited by glyph alone.
            if (!hit.some(group => group.regions.some(polygon => covers(polygon,shape))) || !ref || tags.length) {
                throw new Error('Select the complete OCR line before applying its redaction mark. ['+firstHit.id+']');
            }
            assertExclusive(model,page,ref);
            removedOcr.add(refKey(ref));
            for (const group of hit) { group.hits++; group.effects.ocrBlocks++; }
            return true;
        },
        operator(node: PdfContentAstNode, source: PdfRefValue | undefined, index: number, resources: PdfDictValue, graphics: PdfGraphicsState, path: {pathOpen:boolean}) {
            const { operator:op, operands } = node;
            if (!node.supported || op === 'sh' || op === 'gs'
                || (op === 'scn' || op === 'SCN') && operands.some(isPdfName)) throw new Error(failure);
            if (op === 'BT' || op === 'ET') {
                if (textOpen === (op === 'BT') || operands.length) throw new Error(failure);
                textOpen = op === 'BT';
            }
            if (node.category === 'text-showing' && !textOpen) throw new Error(failure);
            if ((op === 'Tj' || op === "'") && (operands.length !== 1 || typeof operands[0] !== 'string')) throw new Error(failure);
            if (op === '"' && (operands.length !== 3 || !Number.isFinite(operands[0]) || !Number.isFinite(operands[1])
                || typeof operands[2] !== 'string')) throw new Error(failure);
            if (op === 'TJ' && (operands.length !== 1 || !isList(operands[0])
                || operands[0].some(value => typeof value !== 'string' && !Number.isFinite(value)))) throw new Error(failure);
            if (op === 'Do') {
                const xObjects = model.resolve(resources?.entries.XObject);
                const name=pdfNameValue(operands[0]);
                if(!name || !isPdfDict(xObjects)) throw new Error(failure);
                const object=model.resolve(xObjects.entries[name]);
                if(!isPdfStream(object)) throw new Error(failure);
                const type = pdfNameValue(model.resolve(object?.dict?.entries.Subtype));
                if (object?.dict?.entries.OC!==undefined) {
                    const layer=model.resolve(object.dict.entries.OC);
                    if (type!=='Image' || !imagePlan || !isPdfDict(layer) ||
                        !['OCG','OCMD'].includes(pdfNameValue(layer.entries.Type) ?? '') ||
                        Object.keys(layer.entries).some(key=>textAliases.has(key))) throw new Error(failure);
                }
                if (!isPdfStream(object) || type !== 'Image' && !(type === 'Form' && imagePlan?.images)) {
                    throw new Error(failure);
                }
            }
            for (const tag of tags) if (tag.optional) {
                if (op==='q') tag.depth++;
                if (op==='Q' && --tag.depth<0 || !tag.depth && ['cm','W','W*'].includes(op)) throw new Error(failure);
            }
            if (op === 'BDC' || op === 'BMC') {
                const optional = pdfNameValue(operands[0])==='OC';
                const property = op === 'BDC' ? operands[1] : undefined;
                if (op==='BDC' && property===undefined) throw new Error(failure);
                if (property!==undefined && !isPdfName(property) && !isPdfDict(property)) throw new Error(failure);
                if (optional) {
                    // Never silently skip hidden operators. Only accept independent layer scopes;
                    // a layer modifying a shared transform can move a target when toggled.
                    const properties=model.resolve(resources?.entries.Properties);
                    const layer=model.resolve(isPdfName(property) && isPdfDict(properties) ? properties.entries[property.value] : property);
                    if (textOpen || !isPdfDict(layer) || !['OCG','OCMD'].includes(pdfNameValue(layer.entries.Type) ?? '')
                        || Object.keys(layer.entries).some(key=>textAliases.has(key))) throw new Error(failure);
                }
                tags.push({ ...(source !== undefined && { source }),index,...optionalField('property', optional ? undefined : property), optional,
                    hidden:optional && !layers.isOptionalContentVisible(property,resources), depth:0 });
            } else if (op === 'EMC') {
                if (!tags.length) throw new Error(failure);
                const tag=tags.pop();
                if (!tag || tag.optional && (textOpen || tag.depth)) throw new Error(failure);
            } else if (op === 'DP' && (isPdfName(operands[1]) || Object.keys(isPdfDict(operands[1]) ? operands[1].entries : {}).some(key => textAliases.has(key)))) {
                throw new Error(failure);
            }
            const cut = planner?.observe(node,source,index,graphics,path);
            if (cut?.hits.size) {
                for (const edit of cut.edits) target(edit.source).paths.push(edit);
                for (const group of cut.hits) {
                    group.hits++;
                    group.effects.pathPaints++;
                    noteTaggedContent(group);
                }
                paths += 1;
            }
        },
        ...optionalField('pathPaint', planner && ((operation: PdfRenderOpSnapshot) => planner.markPaint(operation))),
        imagePaint(ref: PdfRefValue | null, ctm: PdfMatrix, operation: PdfRenderOpSnapshot | undefined) {
            if (!ref || !operation) return;
            const marks = imagePlan?.matches(page,ref,ctm);
            if (!marks) return;
            verifiedPaints.add(operation);
            const image=model.resolve(ref);
            const layer=isPdfStream(image) ? image.dict.entries.OC : undefined;
            for (const group of groups) if (marks.has(group.key)) {
                group.hits++;
                group.effects.imagePaints++;
                if (layer!==undefined) {
                    group.effects.optionalContent=true;
                    if (!layers.isOptionalContentVisible(layer,page.resources)) group.effects.hiddenByDefault=true;
                }
                noteTaggedContent(group);
            }
        },
        text(run: Run) {
            const match = glyphReplacements(run,groups,noteTaggedContent);
            if (!match) return;
            const state = target(run.stream);
            const nodeEdits = state.edits.get(run.operatorIndex) ?? new Map<number,(number|string)[]>();
            if (nodeEdits.has(run.textOperandIndex)) throw new Error(failure);
            nodeEdits.set(run.textOperandIndex,match.replacement);
            state.edits.set(run.operatorIndex,nodeEdits);
            glyphs += match.count;
        },
    };
    const interpretation = interpretPdfPage('redaction.pdf',document,page,undefined,environmentBonds,undefined,undefined,analysis);
    if (tags.length || textOpen || interpretation.diagnostics.some(diagnostic => diagnostic.severity === 'error')) throw new Error(failure);
    for (const operation of planner?.verifiedPaints ?? []) verifiedPaints.add(operation);
    assertNonTextDisjoint(interpretation.renderOps,regions,verifiedPaints);
    const reached = new Set(groups.filter(group=>group.hits).map(group=>group.id));
    if (marks.some(mark => !reached.has(mark.id))) throw new Error(planner ? 'Every selected mark must intersect text or a supported path or image.' : 'Every selected mark must intersect text.');
    return { groups, targetStreams, removedOcr, changedMcids, glyphs, paths };
}

export function createPdfTextRedactedCopy(model: PdfDocumentModel, request: Record<string, unknown>, environmentBonds: PdfEnvironment) {
    return createPdfContentRedactedCopy(model,request,environmentBonds);
}

export function planPdfContentRedaction(source: PdfDocumentModel | ReturnType<typeof createPdfDocumentAst>, request: {markIds?:readonly string[]}, environmentBonds: PdfEnvironment, canvas: RedactionCanvas | undefined, labelWriter?: LabelWriter) {
    const ast = 'kind' in source ? source : createPdfDocumentAst(source,{repairPageTree:false});
    const {model} = ast;
    assertWritable(model);
    const known = new Map(listMarks(model).map(mark => [mark.id,mark]));
    if (!request.markIds || !isList(request.markIds) || !request.markIds.length || request.markIds.length > 250
        || new Set(request.markIds).size !== request.markIds.length || request.markIds.some(id => !known.has(id))) {
        throw new RangeError('Choose one or more current PDF redaction marks');
    }
    const selected=request.markIds.map(id=>{
        const mark=known.get(id);
        if (!mark) throw new RangeError('Choose a current PDF redaction mark');
        return mark;
    });
    const byPage = new Map<number,Mark[]>();
    for (const mark of selected) {
        const group = byPage.get(mark.page) ?? [];
        group.push(mark);
        byPage.set(mark.page,group);
    }
    const document = createParsedPdfDocumentFromModel(model);
    const imagePlan = canvas && preparePdfImageRedaction(model,document.pages,new Map([...byPage].map(([number,marks])=>[number,
        marks.flatMap(mark=>pdfRedactionPolygons(mark.rect,model.resolve(mark.annotation.entries.QuadPoints))
            .map((polygon,index)=>({id:mark.id+'#'+index,polygons:[polygon]})))])));
    const changes: PdfDocumentMutation['objects'][number][] = [...imagePlan?.changes ?? []];
    const staleThumbnails = new Set<string>();
    const contentStreams: { ref: import('@mokrew/document/pdf/syntax/pdfValues').PdfRefValue; ast: import('../document/pdfDocumentContentAst.js').ContentAst }[] = [];
    const markedMcids = new Map<string,Mcids>();
    const coverage: { page:number; group:Group }[] = [];
    let sequence = maxPdfObjectNumber(model);
    let glyphs = 0;
    let paths = 0;
    let ocrBlocks = 0;
    const addContent = (operations: ContentOps) => {
        const ref = pdfRef(++sequence);
        changes.push({ ref, value: pdfStream(Buffer.alloc(0)) });
        contentStreams.push({ ref, ast: createPdfAuthoredContentStreamAst(model, ref, operations) });
        return ref;
    };
    for (const [pageNumber,marks] of byPage) {
        const page = pdfPageAt(document.pages,pageNumber);
        const result = analyzePage(model,document,page,marks,environmentBonds,canvas,imagePlan,labelWriter);
        coverage.push(...result.groups.map(group=>({page:pageNumber,group})));
        glyphs += result.glyphs;
        paths += result.paths;
        ocrBlocks += result.removedOcr.size;
        if (result.changedMcids.size) markedMcids.set(refKey(page.pageRef),result.changedMcids);
        for (const change of result.targetStreams.values()) {
            const source = readPdfAstContentStream(ast, change.stream);
            contentStreams.push({ ref: change.stream, ast: rewriteStream(source, change.edits, change.aliases, change.paths) });
        }
        const contents = contentsOf(model,page).filter(value => !result.removedOcr.has(refKey(value)));
        const fill = result.groups.filter(group => group.fill).flatMap(group => [
            operation('rg', group.fill), ...group.polygons.flatMap(polygon => [
                operation('m', polygon[0]), ...polygon.slice(1).map(point => operation('l', point)), operation('h'),
            ]), operation('f'),
        ]);
        let pictures: Record<string,PdfValue> | undefined;
        for (const group of result.groups) {
            if (!group.caption) continue;
            const polygon=group.polygons[0];
            if (!polygon) throw new Error(failure);
            if(!group.fill||!labelWriter) throw new Error(failure);
            const {width,height,bytes,matrix}=labelWriter(polygon,group.fill,group.caption);
            pictures??={...pdfDictFromValue(model.resolve(page.resources?.entries.XObject))?.entries};
            const ref=pdfRef(++sequence);
            let name='RedactionCaption'+sequence;
            while (Object.hasOwn(pictures,name)) name+='_';
            pictures[name]=ref;
            changes.push({ref,value:pdfStream(bytes,{Type:pdfName('XObject'),Subtype:pdfName('Image'),
                Width:width,Height:height,ColorSpace:pdfName('DeviceRGB'),BitsPerComponent:8,Filter:pdfName('FlateDecode')})});
            fill.push(operation('q'),operation('m',polygon[0]),...polygon.slice(1).map(p=>operation('l',p)),
                operation('h'),operation('W'),operation('n'),operation('cm',matrix),operation('Do',[pdfName(name)]),operation('Q'));
        }
        if (fill.length) {
            contents.unshift(addContent([operation('q')]));
            contents.push(addContent([operation('Q'), operation('q'), ...fill, operation('Q')]));
        }
        const removed = new Set(marks.map(mark => refKey(mark.ref)));
        const annots = resolvePdfArray(model,page.dict.entries.Annots).filter(annot => !removed.has(refKey(annot)));
        const entries: PdfDictValue['entries'] = { ...page.dict.entries, Contents:contents, Annots:annots };
        if (!annots.length) delete entries.Annots;
        if (entries.Thumb!==undefined) {
            if (!isPdfRef(entries.Thumb) || !isPdfStream(model.resolve(entries.Thumb))) throw new Error(failure);
            staleThumbnails.add(refKey(entries.Thumb));
            delete entries.Thumb;
        }
        if (result.removedOcr.size) {
            const fonts = { ...pdfDictFromValue(model.resolve(page.resources?.entries.Font))?.entries };
            const active = new Set(contents.flatMap(value => {
                const stream=model.resolve(value);
                const names = isPdfStream(stream) && privateValue(stream.dict.entries, 'MokrewOCRFonts');
                return isList(names) ? names.filter(isPdfName).map(name => name.value) : [];
            }));
            for (const [name,ref] of Object.entries(fonts)) {
                if (privateValue(pdfDictFromValue(model.resolve(ref))?.entries, 'MokrewOCRFont') === true && !active.has(name)) delete fonts[name];
            }
            entries.Resources = pdfDict({ ...page.resources?.entries, Font:pdfDict(fonts) });
        }
        if (pictures) entries.Resources=pdfDict({...pdfDictFromValue(model.resolve(entries.Resources))?.entries??page.resources?.entries,
            XObject:pdfDict(pictures)});
        changes.push({ ref:page.pageRef,value:pdfDict(entries) });
    }
    const aliases = structureAliases(model,markedMcids);
    const objects = new Map(changes.map(change => [refKey(change.ref), change]));
    if (aliases.size) {
        for (const { objectNumber, generationNumber, value } of model.objects.values()) {
            const key = objectKey(objectNumber, generationNumber);
            const pending = objects.get(key);
            const current = pending?.value ?? value;
            const scrubbed = scrubStructureAliases(current, aliases);
            if (scrubbed !== current) objects.set(key, {
                ref: { kind:'ref', objectNumber, generationNumber }, value:scrubbed,
            });
        }
    }
    const removedMarks = new Set(selected.map(mark => mark.annotation));
    const filter = (value: unknown) => isPdfDict(value) && removedMarks.has(value) ? omitPdfValue : undefined;
    const candidate=applyPdfDocumentAstMutation(ast, { objects: [...objects.values()], contentStreams });
    if (staleThumbnails.size) {
        const reachable=new Set<string>();
        inspectReachablePdfValues(candidate.model,reachable);
        if ([...staleThumbnails].some(ref=>reachable.has(ref)))
            throw new Error('The original page thumbnail is shared by another object. No copy was created.');
    }
    return {
        ast: candidate, filter,
        ranges: selected.map(mark=>{
            return {page:mark.page,polygons:pdfRedactionPolygons(mark.rect,model.resolve(mark.annotation.entries.QuadPoints))};
        }),
        report: { glyphs, ocrBlocks, paths, images: imagePlan?.images ?? 0, imageMasks: imagePlan?.masks ?? 0,
            ...(imagePlan?.alternates ? {alternateImages:imagePlan.alternates} : {}),
            ...(staleThumbnails.size ? {removedThumbnails:staleThumbnails.size} : {}),
            marks: request.markIds.length, coverage:coverage.map(({page,group})=>({
                page,id:group.id,area:group.area,polygon:group.polygons[0],imageMasks:0,alternateImages:0,
                ...group.effects,semanticAliases:group.aliases.size,
            })),
            scope: {
                kind:'selected-regions', included:['visible-and-hidden-text','optional-content','semantic-aliases','ocr-lines',
                    ...(imagePlan?.alternates ? ['alternate-images'] : []),
                    ...(imagePlan ? ['supported-paths','images','shared-image-uses','image-masks'] : [])],
                removed:['selected-annotations','prior-revisions','unreachable-objects',...(staleThumbnails.size?['stale-page-thumbnails']:[])],
                blockedOnOverlap:['other-annotations','unsupported-graphics','unverified-nested-content'],
                outsideScope:['unselected-regions','document-metadata','attachments','actions','form-values'],
            } },
    };
}

// Include masked and inactive image variants. A page-render digest alone
// cannot detect a changed print fallback or a hidden transparency plane.
export function inspectRedactedImageStreams(model: PdfDocumentModel,signal: AbortSignal | undefined) {
    const images: string[]=[];
    for (const value of inspectReachablePdfValues(model)) {
        signal?.throwIfAborted();
        if (isPdfStream(value) && pdfNameValue(model.resolve(value.dict.entries.Subtype))==='Image')
            images.push(createHash('sha256').update(value.data).digest('hex'));
    }
    return images.sort();
}

export function verifyRedactedPage(model: PdfDocumentModel,pageNumber: number,ranges: SelectionRange[],environmentBonds: PdfEnvironment) {
    const document=createParsedPdfDocumentFromModel(model);
    const page=document.pages[pageNumber-1];
    if (!page || !ranges.length) throw new Error('无法定位脱敏核验范围。');
    if (page.dict.entries.Thumb!==undefined) throw new Error('脱敏页仍有旧缩略图，无法确认内容已移除。');
    const matrix=pdfPageUserSpaceTransform(page);
    const groups=ranges.map(({polygons})=>({regions:polygons.map(polygon=>polygon.map(p=>point(matrix,p))),hits:0}));
    const glyphs: [string,PdfMatrix,PdfMatrix,number][]=[];
    const analysis={
        includeHidden:true,
        skipStream(stream: PdfStreamValue,source: PdfRefValue | undefined,state: Parameters<typeof verifyNativePdfOcrBounds>[3]) {
            if (privateValue(stream.dict.entries, 'MokrewOCR')!==true) return false;
            const shape=verifyNativePdfOcrBounds(model,page,stream,state,matrix).map(p=>point(matrix,p));
            for (const group of groups) if (group.regions.some(region=>overlaps(region,shape))) group.hits++;
            return true;
        },
        text(run: Run) {
            glyphReplacements(run,groups);
            glyphs.push([run.decoded.text,run.ctm,run.textMatrix,run.textState.renderingMode]);
        },
    };
    const result=interpretPdfPage('verification.pdf',document,page,undefined,environmentBonds,undefined,undefined,analysis);
    if (result.diagnostics.some(item=>item.severity==='error')) throw new Error(failure);
    return {remaining:groups.filter(group=>group.hits>0).length,glyphs};
}

export function createPdfContentRedactedCopy(source: PdfDocumentModel, request: Record<string, unknown>, environmentBonds: PdfEnvironment, canvas?: RedactionCanvas) {
    const { ast, filter, report } = planPdfContentRedaction(source, request, environmentBonds, canvas);
    return compilePdfFullCopy(ast, () => ({filter, report}));
}

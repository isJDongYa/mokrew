// @ts-nocheck
import { interpretPdfPage } from '../content/pdfPageInterpreter.js';
import { parsePdfContentStreamAst, serializePdfContentStreamAst } from '../content/pdfContentStream.js';
import { decodePdfStream } from '../content/pdfStreamContexts.js';
import { applyPdfMutationToDocumentModel } from '../document/pdfDocumentModel.js';
import { createParsedPdfDocumentFromModel } from '../document/pdfParsedDocument.js';
import { pdfStructureRefKey } from '../document/pdfDocumentStructureHelpers.js';
import { omitPdfValue, rewritePdfDocument } from '../document/pdfFullRewrite.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { pdfPageUserSpaceTransform } from '../geometry/pdfPageGeometry.js';
import { pdfRedactionPath, pdfRedactionPolygons } from '../geometry/pdfRedactionGeometry.js';
import { pdfNameValue } from '../syntax/pdfValueAccessors.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';
import { verifyNativePdfOcrBounds } from './pdfRedactionOcr.js';
import { createPdfPathRedactionPlanner } from './pdfRedactionPaths.js';
import { preparePdfImageRedaction } from './pdfRedactionImages.js';
import { countPdfSignatures } from './pdfSignatureEditingPolicy.js';
import { maxPdfObjectNumber, pdfDict, pdfRef, pdfStream, resolvePdfArray } from './pdfSessionMutationValues.js';
import { assertNonTextDisjoint, boxPolygon, covers, expandedPolygon, normalizedBox, outlinePolygon,
    overlaps, point, strokePadding } from './pdfRedactionCoverage.js';

const refKey = ref => isPdfRef(ref) ? objectKey(ref.objectNumber,ref.generationNumber) : '';
const textAliases = new Set(['ActualText','Alt','E','T']);
const withoutAliases = entries => Object.fromEntries(Object.entries(entries).filter(([key]) => !textAliases.has(key)));
const operation = (operator, operands = []) => ({ operator, operands });
const failure = 'This mark includes PDF content that cannot be safely removed as text. No copy was created.';

function assertWritable(model) {
    if (model.security.encrypted || countPdfSignatures(model)) throw new Error('Open an unsigned and unencrypted PDF to redact text');
}

function listMarks(model) {
    return model.getPages().flatMap(page => resolvePdfArray(model,page.dict.entries.Annots).flatMap((ref,index) => {
        const annotation = model.resolve(ref);
        const entries = annotation?.entries;
        if (!isPdfRef(ref) || !isPdfDict(annotation) || pdfNameValue(model.resolve(entries.Subtype)) !== 'Redact') return [];
        const rect = normalizedBox(model.resolve(entries.Rect));
        if (!rect || rect[0] >= rect[2] || rect[1] >= rect[3]) return [];
        const annotationId = 'annot:' + pdfStructureRefKey(ref);
        return [{ id:page.pageNumber + '/' + annotationId, annotationId, page:page.pageNumber, index:index+1,
            rect, ref, annotation }];
    }));
}

export function pdfTextRedactionOptions(model) {
    assertWritable(model);
    return { marks:listMarks(model).map(({ id, annotationId, page, index, rect }) => ({ id, annotationId, page, index, rect })) };
}

function contentsOf(model, page) {
    const raw = page.dict.entries.Contents;
    if (raw === undefined) return [];
    const resolved = model.resolve(raw);
    return Array.isArray(resolved) ? resolved : [raw];
}

function assertExclusive(model, page, ref) {
    const contentsRef = page.dict.entries.Contents;
    const direct = refKey(page.pageRef);
    const owner = Array.isArray(model.resolve(contentsRef)) && isPdfRef(contentsRef) ? refKey(contentsRef) : direct;
    const matching = (key, parent, entry) => {
        const uses = model.objectReferences.incoming.get(key) ?? [];
        return uses.length === 1 && uses[0].fromKey === parent && (entry === undefined || uses[0].path[0] === entry);
    };
    if (!matching(refKey(ref), owner, owner === direct ? 'Contents' : undefined)
        || owner !== direct && !matching(owner,direct,'Contents')) throw new Error('The selected page shares its PDF content stream. No copy was created.');
}

function glyphReplacements(run, groups) {
    const { decoded, font, rawText, outlines, ctm, textState } = run;
    const { renderingMode, fontSize, charSpacing, wordSpacing, horizontalScale } = textState;
    const scale = fontSize * horizontalScale / 100;
    const supported = font.subtype && font.subtype !== 'Type3'
        && (font.fontSource === 'embedded' || font.fontSource === 'standard-font')
        && (font.subtype !== 'Type0' || font.predefinedCMap === 'Identity-H' && font.fontSource === 'embedded')
        && renderingMode >= 0 && renderingMode < 4 && Math.abs(scale) > 1e-9;
    const selected = new Set();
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
        if (!hits.length) continue;
        group.hits += hits.length;
        for (const index of hits) selected.add(index);
        for (let index = hits[0]+1; index < hits.at(-1); index += 1) {
            if (!positions[index]) selected.add(index);
        }
    }
    if (!selected.size) return undefined;
    if (Buffer.from(glyphs.flatMap(glyph => glyph.codeBytes)).toString('latin1') !== rawText) throw new Error(failure);
    const replacement = [];
    for (const [index,glyph] of glyphs.entries()) {
        const bytes = Buffer.from(glyph.codeBytes).toString('latin1');
        const actualAdvance = glyph.width + (charSpacing + (bytes === ' ' ? wordSpacing : 0)) * horizontalScale / 100;
        const value = selected.has(index) ? -1000*actualAdvance/scale : bytes;
        if (typeof value === 'number' && (!Number.isFinite(value) || Math.abs(value) >= 1e10)) throw new Error(failure);
        const previous = replacement.at(-1);
        if (typeof value === 'number' && typeof previous === 'number') replacement[replacement.length-1] += value;
        else if (typeof value === 'string' && typeof previous === 'string') replacement[replacement.length-1] += value;
        else replacement.push(value);
    }
    return { replacement, count:selected.size };
}

function rewriteText(node, replacements) {
    const input = node.operator === 'TJ' ? node.operands[0] : [node.operands.at(-1)];
    if (!Array.isArray(input) || !['Tj','TJ',"'",'"'].includes(node.operator)) throw new Error(failure);
    let index = 0;
    const entries = input.flatMap(value => typeof value === 'string' ? (replacements.get(index++) ?? [value]) : [value]);
    const show = operation('TJ',[entries]);
    if (node.operator === "'") return [operation('T*'),show];
    if (node.operator === '"') {
        const [wordSpacing, charSpacing] = node.operands;
        if (![wordSpacing,charSpacing].every(Number.isFinite)) throw new Error(failure);
        return [operation('Tw',[wordSpacing]),operation('Tc',[charSpacing]),operation('T*'),show];
    }
    return [show];
}

function rewriteStream(stream, text, aliasIndexes, paths) {
    const content = decodePdfStream(stream).toString('latin1');
    const { nodes } = parsePdfContentStreamAst(content);
    const edits = [...paths];
    for (const index of new Set([...text.keys(),...aliasIndexes])) {
        const node = nodes[index];
        if (!node) throw new Error(failure);
        const nodesToWrite = text.has(index) ? rewriteText(node,text.get(index)) : [];
        if (aliasIndexes.has(index)) {
            if (node.operator !== 'BDC' || !isPdfDict(node.operands[1])) throw new Error(failure);
            nodesToWrite.push(operation('BDC',[node.operands[0],pdfDict(withoutAliases(node.operands[1].entries))]));
        }
        edits.push({ ...node.sourceSpan, replacement:serializePdfContentStreamAst({ nodes:nodesToWrite }) });
    }
    let rewritten = content;
    let previous = content.length;
    for (const { start,end,replacement } of edits.sort((a,b) => b.start-a.start)) {
        if (start < 0 || start >= end || end > previous) throw new Error(failure);
        rewritten = rewritten.slice(0,start) + '\n' + replacement + '\n' + rewritten.slice(end);
        previous = start;
    }
    const { Length, Filter, DecodeParms, ...entries } = stream.dict.entries;
    return pdfStream(Buffer.from(rewritten,'latin1'),entries);
}

function structureAliases(model, targets) {
    const affected = new Set();
    if (!targets.size) return affected;
    const active = new Set();
    const visit = (raw, page, depth = 0) => {
        if (depth > 128) throw new Error(failure);
        const value = model.resolve(raw);
        if (Number.isSafeInteger(value)) return targets.get(page)?.has(value) ?? false;
        if (!isPdfDict(value) && !Array.isArray(value)) return false;
        if (active.has(value)) throw new Error(failure);
        active.add(value);
        let hit;
        if (Array.isArray(value)) {
            hit = value.map(child => visit(child,page,depth+1)).some(Boolean);
        } else {
            const entries = value.entries;
            const location = refKey(entries.Pg) || page;
            const content = targets.get(location);
            if (content?.has(entries.MCID) && entries.Stm) throw new Error(failure);
            hit = Boolean(content?.has(entries.MCID)) || visit(entries.K,location,depth+1);
            if (hit && Object.keys(entries).some(key => textAliases.has(key))) affected.add(value);
        }
        active.delete(value);
        return hit;
    };
    const root = model.resolve(model.catalog.entries.StructTreeRoot);
    visit(root?.entries?.K,'');
    return affected;
}

function analyzePage(model, document, page, marks, environmentBonds, canvas, imagePlan) {
    const pageMatrix = pdfPageUserSpaceTransform(page);
    const groups = marks.map(mark => {
        const read = key => model.resolve(mark.annotation.entries[key]);
        if (read('RO') || read('OverlayText') || ((read('F') ?? 0) & (64 | 128))) throw new Error('This PDF redaction mark has a custom appearance or is locked');
        const color = read('IC');
        if (color !== undefined && (!Array.isArray(color) || color.length !== 3 || color.some(channel => !Number.isFinite(channel) || channel < 0 || channel > 1))) {
            throw new Error('Invalid PDF redaction fill color');
        }
        const polygons = pdfRedactionPolygons(mark.rect,read('QuadPoints'));
        return { id:mark.id, polygons, regions:polygons.map(polygon => polygon.map(p => point(pageMatrix,p))), fill:color, hits:0 };
    });
    const regions = groups.flatMap(group => group.regions);
    const selected = new Set(marks.map(mark => mark.annotation));
    for (const annotationRef of resolvePdfArray(model,page.dict.entries.Annots)) {
        const annotation = model.resolve(annotationRef);
        if (selected.has(annotation)) continue;
        const rect = normalizedBox(model.resolve(annotation?.entries?.Rect));
        if (!rect) throw new Error(failure);
        const polygon = boxPolygon(rect).map(p => point(pageMatrix,p));
        if (regions.some(region => overlaps(region,polygon))) throw new Error('This redaction mark intersects a PDF annotation. No copy was created.');
    }
    const targetStreams = new Map();
    const removedOcr = new Set();
    const changedMcids = new Set();
    const tags = [];
    const target = stream => {
        if (!stream) throw new Error(failure);
        const key = refKey(stream);
        if (!targetStreams.has(key)) {
            assertExclusive(model,page,stream);
            targetStreams.set(key,{ stream, edits:new Map(), aliases:new Set(), paths:[] });
        }
        return targetStreams.get(key);
    };
    let glyphs = 0;
    let paths = 0;
    let textOpen = false;
    const planner = createPdfPathRedactionPlanner(groups,canvas,nodes=>serializePdfContentStreamAst({ nodes }));
    const verifiedPaints = new Set();
    const noteTaggedContent = () => {
        for (const tag of tags) {
            if (isPdfName(tag.property)) throw new Error(failure);
            const entries = tag.property?.entries ?? {};
            if (!tag.source && (Number.isSafeInteger(entries.MCID) || Object.keys(entries).some(key => textAliases.has(key)))) throw new Error(failure);
            if (Number.isSafeInteger(entries.MCID)) changedMcids.add(entries.MCID);
            if (Object.keys(entries).some(key => textAliases.has(key))) target(tag.source).aliases.add(tag.index);
        }
    };
    const analysis = {
        content(ast) {
            if (ast.trailingOperandCount) throw new Error('The PDF has text operands split across streams. No copy was created.');
        },
        skipStream(source, ref, state) {
            if (source.dict.entries.EchoInkOCR !== true) return false;
            if (textOpen || state.pathOpen) throw new Error(failure);
            const shape = verifyNativePdfOcrBounds(model,page,source,state,pageMatrix).map(p => point(pageMatrix,p));
            const hit = groups.filter(group => group.regions.some(polygon => overlaps(polygon,shape)));
            if (!hit.length) return true;
            // Native OCR stores a line in one isolated stream. Visible blocks may also record
            // the original line as metadata, so a partial hit cannot be edited by glyph alone.
            if (!hit.some(group => group.regions.some(polygon => covers(polygon,shape))) || !ref || tags.length) {
                throw new Error('Select the complete OCR line before applying its redaction mark.');
            }
            assertExclusive(model,page,ref);
            removedOcr.add(refKey(ref));
            for (const group of hit) group.hits += 1;
            return true;
        },
        operator(node, source, index, resources, graphics, path) {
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
            if (op === 'TJ' && (operands.length !== 1 || !Array.isArray(operands[0])
                || operands[0].some(value => typeof value !== 'string' && !Number.isFinite(value)))) throw new Error(failure);
            if (op === 'Do') {
                const xObjects = model.resolve(resources?.entries.XObject);
                const object = model.resolve(xObjects?.entries[pdfNameValue(operands[0])]);
                const type = pdfNameValue(model.resolve(object?.dict?.entries.Subtype));
                if (!isPdfStream(object) || object.dict.entries.OC || type !== 'Image' && !(type === 'Form' && imagePlan?.images)) {
                    throw new Error(failure);
                }
            }
            if (op === 'BDC' || op === 'BMC') {
                if (pdfNameValue(operands[0]) === 'OC') throw new Error(failure);
                const property = op === 'BDC' ? operands[1] : undefined;
                if (op === 'BDC' && !isPdfName(property) && !isPdfDict(property)) throw new Error(failure);
                tags.push({ source,index,property });
            } else if (op === 'EMC') {
                if (!tags.length) throw new Error(failure);
                tags.pop();
            } else if (op === 'DP' && (isPdfName(operands[1]) || Object.keys(operands[1]?.entries ?? {}).some(key => textAliases.has(key)))) {
                throw new Error(failure);
            }
            const cut = planner?.observe(node,source,index,graphics,path);
            if (cut?.hits.size) {
                for (const edit of cut.edits) target(edit.source).paths.push(edit);
                for (const group of cut.hits) group.hits += 1;
                noteTaggedContent();
                paths += 1;
            }
        },
        pathPaint: planner && (operation => planner.markPaint(operation)),
        imagePaint(ref, ctm, operation) {
            const marks = imagePlan?.matches(page,ref,ctm);
            if (!marks) return;
            verifiedPaints.add(operation);
            for (const group of groups) if (marks.has(group.id)) group.hits += 1;
            if (marks.size) noteTaggedContent();
        },
        text(run) {
            const match = glyphReplacements(run,groups);
            if (!match) return;
            const state = target(run.stream);
            const nodeEdits = state.edits.get(run.operatorIndex) ?? new Map();
            if (nodeEdits.has(run.textOperandIndex)) throw new Error(failure);
            nodeEdits.set(run.textOperandIndex,match.replacement);
            state.edits.set(run.operatorIndex,nodeEdits);
            glyphs += match.count;
            noteTaggedContent();
        },
    };
    const interpretation = interpretPdfPage('redaction.pdf',document,page,undefined,environmentBonds,undefined,undefined,analysis);
    if (tags.length || textOpen || interpretation.diagnostics.some(diagnostic => diagnostic.severity === 'error')) throw new Error(failure);
    for (const operation of planner?.verifiedPaints ?? []) verifiedPaints.add(operation);
    assertNonTextDisjoint(interpretation.renderOps,regions,verifiedPaints);
    if (groups.some(group => !group.hits)) throw new Error(planner ? 'Every selected mark must intersect text or a supported path or image.' : 'Every selected mark must intersect text.');
    return { groups, targetStreams, removedOcr, changedMcids, glyphs, paths };
}

export function createPdfTextRedactedCopy(model, request, environmentBonds) {
    return createPdfContentRedactedCopy(model,request,environmentBonds);
}

export function createPdfContentRedactedCopy(model, request, environmentBonds, canvas) {
    assertWritable(model);
    const known = new Map(listMarks(model).map(mark => [mark.id,mark]));
    if (!Array.isArray(request.markIds) || !request.markIds.length || request.markIds.length > 250
        || new Set(request.markIds).size !== request.markIds.length || request.markIds.some(id => !known.has(id))) {
        throw new RangeError('Choose one or more current PDF redaction marks');
    }
    if (model.catalog.entries.OCProperties !== undefined) throw new Error('PDFs with optional layers require layer-aware redaction');
    const byPage = new Map();
    for (const id of request.markIds) {
        const mark = known.get(id);
        const group = byPage.get(mark.page) ?? [];
        group.push(mark);
        byPage.set(mark.page,group);
    }
    const document = createParsedPdfDocumentFromModel(model);
    const imagePlan = canvas && preparePdfImageRedaction(model,document.pages,new Map([...byPage].map(([number,marks])=>[number,
        marks.map(mark=>({ id:mark.id,polygons:pdfRedactionPolygons(mark.rect,model.resolve(mark.annotation.entries.QuadPoints)) }))])));
    const changes = [...imagePlan?.changes ?? []];
    const markedMcids = new Map();
    let sequence = maxPdfObjectNumber(model);
    let glyphs = 0;
    let paths = 0;
    let ocrBlocks = 0;
    const add = value => {
        const ref = pdfRef(++sequence);
        changes.push({ ref,value });
        return ref;
    };
    for (const [pageNumber,marks] of byPage) {
        const page = document.pages[pageNumber-1];
        const result = analyzePage(model,document,page,marks,environmentBonds,canvas,imagePlan);
        glyphs += result.glyphs;
        paths += result.paths;
        ocrBlocks += result.removedOcr.size;
        if (result.changedMcids.size) markedMcids.set(refKey(page.pageRef),result.changedMcids);
        for (const change of result.targetStreams.values()) {
            changes.push({ ref:change.stream,value:rewriteStream(model.resolve(change.stream),change.edits,change.aliases,change.paths) });
        }
        const contents = contentsOf(model,page).filter(value => !result.removedOcr.has(refKey(value)));
        const fill = result.groups.filter(group => group.fill).map(group => group.fill.join(' ') + ' rg\n'
            + group.polygons.map(polygon => pdfRedactionPath(polygon,0,0)).join('\n') + '\nf\n').join('');
        if (fill) {
            contents.unshift(add(pdfStream(Buffer.from('q\n','ascii'))));
            contents.push(add(pdfStream(Buffer.from('Q\nq\n' + fill + 'Q\n','ascii'))));
        }
        const removed = new Set(marks.map(mark => refKey(mark.ref)));
        const entries = { ...page.dict.entries, Contents:contents,
            Annots:resolvePdfArray(model,page.dict.entries.Annots).filter(annot => !removed.has(refKey(annot))) };
        if (!entries.Annots.length) delete entries.Annots;
        if (result.removedOcr.size) {
            const fonts = { ...model.resolve(page.resources?.entries.Font)?.entries };
            const active = new Set(contents.flatMap(value => {
                const names = model.resolve(value)?.dict?.entries.EchoInkOCRFonts;
                return Array.isArray(names) ? names.map(name => name.value) : [];
            }));
            for (const [name,ref] of Object.entries(fonts)) {
                if (model.resolve(ref)?.entries?.EchoInkOCRFont === true && !active.has(name)) delete fonts[name];
            }
            entries.Resources = pdfDict({ ...page.resources?.entries, Font:pdfDict(fonts) });
        }
        changes.push({ ref:page.pageRef,value:pdfDict(entries) });
    }
    const aliases = structureAliases(model,markedMcids);
    const scratch = applyPdfMutationToDocumentModel(model,{ objects:changes });
    const removedMarks = new Set(request.markIds.map(id => known.get(id).annotation));
    const output = rewritePdfDocument(scratch, value => {
        if (removedMarks.has(value)) return omitPdfValue;
        if (aliases.has(value)) return pdfDict(withoutAliases(value.entries));
        return undefined;
    });
    return { ...output, glyphs, ocrBlocks, paths, images:imagePlan?.images ?? 0, imageMasks:imagePlan?.masks ?? 0, marks:request.markIds.length };
}

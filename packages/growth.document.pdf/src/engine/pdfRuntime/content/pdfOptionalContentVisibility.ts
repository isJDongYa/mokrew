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
type VisibilityDocument = ParsedPdfDocument | import('../document/pdfDocumentModel.js').PdfDocumentModel;
import type { ParsedPdfDocument, PdfLayerSource, PdfOptionalContentState, PdfOptionalContentVisibilityContext } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfArrayValue, pdfDictFromValue, pdfDictValue, pdfNameValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefKey } from '../document/pdfDocumentStructureHelpers.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
function refStateKey(ref: PdfRefValue): string {
    return 'ocg:' + pdfStructureRefKey(ref);
}
function catalogOptionalContentProperties(document: VisibilityDocument): PdfDictValue | null {
    return pdfDictFromValue(resolvePdfValue(document.objects, document.catalog.entries.OCProperties));
}
function optionalContentDefaultConfig(document: VisibilityDocument, ocProperties: PdfDictValue | null): PdfDictValue | null {
    return pdfDictFromValue(ocProperties ? pdfDictValue(document.objects, ocProperties, 'D') : undefined);
}
function collectRefs(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): PdfRefValue[] {
    const resolved = resolvePdfValue(objects, value);
    return Array.isArray(resolved) ? resolved.filter(isPdfRef) : isPdfRef(value) ? [value] : [];
}
function createOptionalContentState(document: VisibilityDocument, { usage = 'View', visibility }: { usage?: string; visibility?: Record<string, boolean> } = {}): PdfOptionalContentState {
    const ocProperties = catalogOptionalContentProperties(document);
    const config = optionalContentDefaultConfig(document, ocProperties);
    const baseState = pdfNameValue(config?.entries.BaseState);
    const baseVisible = baseState !== 'OFF';
    const groupStates = new Map<string, boolean>();
    for (const ref of collectRefs(document.objects, ocProperties?.entries.OCGs)) {
        groupStates.set(refStateKey(ref), baseVisible);
    }
    for (const ref of collectRefs(document.objects, config?.entries.ON)) {
        groupStates.set(refStateKey(ref), true);
    }
    for (const ref of collectRefs(document.objects, config?.entries.OFF)) {
        groupStates.set(refStateKey(ref), false);
    }
    const groupRefs = collectRefs(document.objects, ocProperties?.entries.OCGs);
    for (const item of pdfArrayValue(resolvePdfValue(document.objects, config?.entries.AS))) {
        const application = resolvedDict(document.objects, item);
        if (!application || pdfNameValue(application.entries.Event) !== usage) continue;
        const categories = pdfArrayValue(resolvePdfValue(document.objects, application.entries.Category));
        if (!categories.some(category => pdfNameValue(category) === usage)) continue;
        const refs = application.entries.OCGs === undefined ? groupRefs : collectRefs(document.objects, application.entries.OCGs);
        for (const ref of refs) {
            const group = resolvedDict(document.objects, ref);
            const groupUsage = resolvedDict(document.objects, group?.entries.Usage);
            const entry = resolvedDict(document.objects, groupUsage?.entries[usage]);
            const state = pdfNameValue(entry?.entries[usage + 'State']);
            if (state === 'ON' || state === 'OFF') groupStates.set(refStateKey(ref), state === 'ON');
        }
    }
    if (usage === 'View' && visibility) for (const ref of groupRefs) {
        const key = refStateKey(ref);
        const value = visibility[key];
        if (typeof value === 'boolean') groupStates.set(key, value);
    }
    return { baseVisible, groupStates };
}
function resolvedDict(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): PdfDictValue | null {
    return pdfDictFromValue(resolvePdfValue(objects, value));
}
function propertyListValue(objects: Map<string, PdfIndirectObject>, resources: PdfDictValue | undefined, value: PdfValue | undefined): PdfValue | undefined {
    if (!isPdfName(value)) {
        return value;
    }
    const properties = pdfDictFromValue(pdfDictValue(objects, resources, 'Properties'));
    return properties?.entries[value.value];
}
function groupVisible(state: PdfOptionalContentState, ref: PdfRefValue | null): boolean {
    return ref ? state.groupStates.get(refStateKey(ref)) ?? state.baseVisible : state.baseVisible;
}
function visibilityExpressionValue(objects: Map<string, PdfIndirectObject>, state: PdfOptionalContentState, resources: PdfDictValue | undefined, value: PdfValue, depth: number): boolean {
    if (depth > 40) {
        return true;
    }
    const resolved = resolvePdfValue(objects, value);
    if (Array.isArray(resolved)) {
        return visibilityExpression(objects, state, resources, resolved, depth + 1);
    }
    return optionalContentVisible(objects, state, resources, value, depth + 1);
}
function visibilityExpression(objects: Map<string, PdfIndirectObject>, state: PdfOptionalContentState, resources: PdfDictValue | undefined, expression: PdfValue[], depth: number): boolean {
    const operator = isPdfName(expression[0]) ? expression[0].value : null;
    const operands = expression.slice(1);
    if (operator === 'And') {
        return operands.every((entry) => visibilityExpressionValue(objects, state, resources, entry, depth + 1));
    }
    if (operator === 'Or') {
        return operands.some((entry) => visibilityExpressionValue(objects, state, resources, entry, depth + 1));
    }
    if (operator === 'Not') {
        const entry = operands[0];
        return typeof entry === 'undefined' ? true : !visibilityExpressionValue(objects, state, resources, entry, depth + 1);
    }
    return true;
}
function ocmdVisible(objects: Map<string, PdfIndirectObject>, state: PdfOptionalContentState, resources: PdfDictValue | undefined, ocmd: PdfDictValue, depth: number): boolean {
    const expression = pdfArrayValue(resolvePdfValue(objects, ocmd.entries.VE));
    if (expression.length > 0) {
        return visibilityExpression(objects, state, resources, expression, depth + 1);
    }
    const rawGroups = ocmd.entries.OCGs;
    const resolved = resolvePdfValue(objects, rawGroups);
    const groups = Array.isArray(resolved) ? resolved : rawGroups === undefined ? [] : [rawGroups];
    if (groups.length === 0) {
        return true;
    }
    const visibilities = groups.map((entry) => optionalContentVisible(objects, state, resources, entry, depth + 1));
    const policy = pdfNameValue(ocmd.entries.P) ?? 'AnyOn';
    if (policy === 'AllOn') {
        return visibilities.every(Boolean);
    }
    if (policy === 'AnyOff') {
        return visibilities.some((visible) => !visible);
    }
    if (policy === 'AllOff') {
        return visibilities.every((visible) => !visible);
    }
    return visibilities.some(Boolean);
}
function optionalContentVisible(objects: Map<string, PdfIndirectObject>, state: PdfOptionalContentState, resources: PdfDictValue | undefined, value: PdfValue | undefined, depth = 0): boolean {
    if (depth > 40 || typeof value === 'undefined') {
        return true;
    }
    const propertyValue = propertyListValue(objects, resources, value);
    const ref = isPdfRef(propertyValue) ? propertyValue : null;
    const dict = resolvedDict(objects, propertyValue);
    if (!dict) {
        return true;
    }
    const type = pdfNameValue(dict.entries.Type);
    if (type === 'OCG') {
        return groupVisible(state, ref);
    }
    if (type === 'OCMD') {
        return ocmdVisible(objects, state, resources, dict, depth + 1);
    }
    return optionalContentVisible(objects, state, resources, dict.entries.OC, depth + 1);
}
export function createPdfOptionalContentVisibilityContext(document: VisibilityDocument, options: Parameters<typeof createOptionalContentState>[1], includeHidden = false): PdfOptionalContentVisibilityContext {
    const state = createOptionalContentState(document, options);
    const stack: boolean[] = [];
    const sources: (PdfLayerSource | undefined)[] | undefined = 'inspectLayerGeometry' in document && document.inspectLayerGeometry ? [] : undefined;
    const base = sources && createOptionalContentState(document,{usage:'View'});
    // Keep the actual OCG / OCMD reference and both evaluations. All-content
    // inspection must never mean turning all switches on (e.g. AllOff, Not).
    function describe(value: PdfValue | undefined,resources: PdfDictValue | undefined): PdfLayerSource | undefined {
        if (!sources || !base || value===undefined) return;
        const raw=propertyListValue(document.objects,resources,value);
        const dict=resolvedDict(document.objects,raw);
        if (!dict) return;
        const type=pdfNameValue(dict?.entries.Type);
        if (type!=='OCG' && type!=='OCMD') return;
        const id=isPdfRef(raw)?(type==='OCG'?refStateKey(raw):'ocmd:'+pdfStructureRefKey(raw)):undefined;
        const policy=type==='OCMD' ? (dict.entries.VE ? 'VE' : pdfNameValue(dict.entries.P) ?? 'AnyOn') : undefined;
        return {type,...(id !== undefined && { id }),...(policy !== undefined && { policy }),...(isPdfName(value) ? { property: value.value } : {}),
            visible:optionalContentVisible(document.objects,state,resources,raw),
            visibleByDefault:optionalContentVisible(document.objects,base,resources,raw)};
    }
    return {
        sources(value=undefined,resources=undefined) {
            if (!sources) return;
            const last=describe(value,resources);
            const matching=sources.filter(item=>item!==undefined);
            if (last) matching.push(last);
            if (matching.length>128) throw new Error('PDF 图层条件层级过深');
            return matching.length ? matching : undefined;
        },
        version: Number('version' in document && document.version != null ? document.version : 'header' in document ? effectivePdfVersion(document) : undefined),
        usage: options?.usage ?? 'View',
        beginMarkedContent(operands, resources) {
            stack.push(optionalContentVisible(document.objects, state, resources, operands[1]));
            sources?.push(describe(operands[1],resources));
        },
        endMarkedContent() {
            stack.pop();
            sources?.pop();
        },
        isVisible() {
            return includeHidden || stack.every(Boolean);
        },
        isOptionalContentVisible(value, resources) {
            return includeHidden || optionalContentVisible(document.objects, state, resources, value);
        },
        groupVisibility() {
            return Object.fromEntries(state.groupStates);
        },
    };
}
export function applyPdfMarkedContentVisibility(context: PdfOptionalContentVisibilityContext, operator: string, operands: PdfValue[], resources: PdfDictValue): boolean {
    if (operator === 'BMC' || operator === 'BDC') {
        context.beginMarkedContent(operands, resources);
        return true;
    }
    if (operator === 'EMC') {
        context.endMarkedContent();
        return true;
    }
    return operator === 'MP' || operator === 'DP';
}

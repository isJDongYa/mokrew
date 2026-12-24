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
import { omitUndefined, optionalField, isList } from '@mokrew/contracts/field-values';
import type {
  PdfLogicalStructureSnapshot, PdfStructureValue, PdfPageModel, PdfPageOperationSnapshot, PdfParentTreeSnapshot,
  PdfStructureAttributeSnapshot, PdfStructureClassMapEntrySnapshot, PdfStructureElementSnapshot,
  PdfStructureIdTreeSnapshot, PdfStructureKidSnapshot, PdfStructureNamespaceSnapshot,
} from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfBatesDeclared } from './pdfPaginationArtifact.js';
import { resolvePdfStructureAttributes, pdfStructureAttribute } from './pdfEffectiveAttributes.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { extractPdfMetadata } from './pdfMetadataStructure.js';
import { pdfArrayValue, pdfNameValue, pdfNumericValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, } from '@mokrew/document/pdf/syntax/pdfValues';
import { collectPdfNameTree, pdfStructureRefSnapshot, pdfStructureResolvedArray, pdfStructureResolvedDict, pdfStructureStringValue, pdfStructureValueType, } from './pdfDocumentStructureHelpers.js';
function extractRoleMap(document: PdfDocumentModel, root: PdfDictValue): Record<string, string> {
    const roleMap = pdfStructureResolvedDict(document, root.entries.RoleMap);
    if (!roleMap) {
        return {};
    }
    return Object.fromEntries(Object.entries(roleMap.entries).flatMap(([source, target]) => {
        const targetName = pdfNameValue(target);
        return targetName ? [[source, targetName]] : [];
    }));
}
function extractClassMapKeys(document: PdfDocumentModel, root: PdfDictValue): string[] {
    const classMap = pdfStructureResolvedDict(document, root.entries.ClassMap);
    return classMap ? Object.keys(classMap.entries) : [];
}
function extractClassMapEntries(document: PdfDocumentModel, root: PdfDictValue): PdfStructureClassMapEntrySnapshot[] {
    const classMap = pdfStructureResolvedDict(document, root.entries.ClassMap);
    if (!classMap) {
        return [];
    }
    return Object.entries(classMap.entries).map(([className, value]) => {
        const attributes = structureAttributes(document, value);
        return {
            className,
            valueType: pdfStructureValueType(value),
            ...(attributes ? { attributes } : {}),
        };
    });
}
function extractTopLevelStructureTypes(document: PdfDocumentModel, value: PdfValue | undefined): string[] {
    const values = isList(value) ? value : typeof value !== 'undefined' ? [value] : [];
    return values.flatMap((entry) => {
        const dict = pdfStructureResolvedDict(document, entry);
        const type = pdfNameValue(dict?.entries.S);
        return type ? [type] : [];
    });
}
function refSnapshot(value: Pick<PdfRefValue, 'objectNumber' | 'generationNumber'> | null): string | undefined {
    return pdfStructureRefSnapshot(value) ?? undefined;
}
function structureElementType(document: PdfDocumentModel, value: PdfValue | undefined): string | undefined {
    const dict = pdfStructureResolvedDict(document, value);
    return pdfNameValue(dict?.entries.S) ?? undefined;
}
function structureKidSnapshot(document: PdfDocumentModel, value: PdfValue, fallbackPageRef: string | undefined): PdfStructureKidSnapshot | null {
    if (typeof value==='number' && Number.isSafeInteger(value) && value >= 0) {
        return { kind:'mcid', mcid:value, ...(fallbackPageRef ? { pageRef:fallbackPageRef } : {}) };
    }
    const dict = pdfStructureResolvedDict(document, value);
    if (!dict) return isPdfRef(value) ? { kind:'unresolved', ...optionalField('ref', refSnapshot(value)) } : null;
    const type = pdfNameValue(dict.entries.Type);
    if (type === 'StructElem' || (type === null && dict.entries.S !== undefined)) return {
        kind:'element', ...(isPdfRef(value) ? { ...optionalField('ref', refSnapshot(value)) } : {}), ...optionalField('type', structureElementType(document,value)),
    };
    const pageRef = isPdfRef(dict.entries.Pg) ? refSnapshot(dict.entries.Pg) : fallbackPageRef;
    if (type === 'MCR') {
        const mcid = pdfNumericValue(dict.entries.MCID);
        return mcid !== null && Number.isSafeInteger(mcid) ? { kind: 'marked-content', mcid: mcid, ...(pageRef ? { pageRef } : {}),
            ...(isPdfRef(dict.entries.Stm) ? { ...optionalField('streamRef', refSnapshot(dict.entries.Stm)) } : {}) } : null;
    }
    if (type === 'OBJR') {
        const objectRef = isPdfRef(dict.entries.Obj) ? refSnapshot(dict.entries.Obj) : undefined;
        return { kind: 'object', ...(objectRef ? { ref: objectRef } : {}), ...(pageRef ? { pageRef } : {}) };
    }
    return null;
}
function structureKids(document: PdfDocumentModel, dict: PdfDictValue, pageRef?: string | undefined): PdfStructureKidSnapshot[] {
    const rawKids = dict.entries.K;
    const resolved = resolvePdfValue(document.objects,rawKids);
    const kids = isList(resolved) ? resolved : typeof rawKids !== 'undefined' ? [rawKids] : [];
    return kids.flatMap((kid) => {
        const snapshot = structureKidSnapshot(document, kid, pageRef);
        return snapshot ? [snapshot] : [];
    });
}
const LEGACY_STRUCTURE_NAMESPACE = 'http://iso.org/pdf/ssn';
const PDF2_STRUCTURE_NAMESPACE = 'http://iso.org/pdf2/ssn';
const MATHML_NAMESPACE = 'http://www.w3.org/1998/Math/MathML';

function structureNamespace(document: PdfDocumentModel, value: PdfValue | undefined): PdfStructureNamespaceSnapshot | undefined {
    const ref = isPdfRef(value) ? refSnapshot(value) : undefined;
    const dict = pdfStructureResolvedDict(document, value);
    const name = pdfStructureStringValue(resolvePdfValue(document.objects, dict?.entries.NS));
    const standard = name === LEGACY_STRUCTURE_NAMESPACE ? 'PDF1.7' :
        name === PDF2_STRUCTURE_NAMESPACE ? 'PDF2.0' : name === MATHML_NAMESPACE ? 'MathML' : undefined;
    return ref || name ? { ...(ref ? { ref } : {}), ...(name ? { name } : {}), ...(standard ? { standard } : {}) } : undefined;
}
function structureFile(document: PdfDocumentModel, value: PdfValue | undefined) {
    const file = pdfStructureResolvedDict(document, value);
    const filename = pdfStructureStringValue(file?.entries.UF ?? file?.entries.F ??
        resolvePdfValue(document.objects, value));
    const ref = isPdfRef(value) ? refSnapshot(value) : undefined;
    return filename || ref ? { ...(filename ? { filename } : {}), ...(ref ? { ref } : {}) } : undefined;
}
export function extractNamespaceDefinitions(document: PdfDocumentModel, root: PdfDictValue) {
    return pdfStructureResolvedArray(document, root.entries.Namespaces).flatMap(value => {
        const namespace = structureNamespace(document, value);
        if (!namespace) return [];
        const dict = pdfStructureResolvedDict(document,value);
        const map = pdfStructureResolvedDict(document,dict?.entries.RoleMapNS);
        const schema = structureFile(document,dict?.entries.Schema);
        type RoleTarget={role:string;namespace?:PdfStructureNamespaceSnapshot;malformed?:boolean};
        const roleMap = Object.fromEntries(Object.entries(map?.entries ?? {}).flatMap<[string,RoleTarget]>(([role,value]) => {
            const target = resolvePdfValue(document.objects,value);
            const targetRole = pdfNameValue(isList(target) ? target[0] : target);
            if (!targetRole) return [];
            const namespace = isList(target) ? structureNamespace(document,target[1]) : undefined;
            // A malformed [role, namespace] pair must not turn into a plain
            // name, which would silently place its target in the default namespace.
            const malformed = isList(target) && (target.length !== 2 || !namespace?.name);
            return [[role,{ role:targetRole, ...(namespace ? { namespace } : {}), ...(malformed ? {malformed:true} : {}) }]];
        }));
        return [{ ...namespace, roleMap, ...(schema ? { schema } : {}) }];
    });
}
export function effectiveRole(element: PdfStructureElementSnapshot, globalMap: Record<string, string>, definitions: ReturnType<typeof extractNamespaceDefinitions>) {
    let role = element.type;
    let namespace = element.namespace;
    const used = new Set<string>();
    const explicit = new Set<string>();
    const path: {role:string;ref?:string;namespace:string}[] = [];
    let issue: 'invalid-namespace-target'|'repeated-namespace'|undefined;
    function result(cycle=false) {
        return {...(role !== undefined && { role }),namespace:namespace ?? {name:LEGACY_STRUCTURE_NAMESPACE,standard:'PDF1.7'},
            ...(cycle?{cycle:true}:{}),...(cycle||issue?{mappingIssue:cycle?'cycle':issue,mappingPath:path}:{})};
    }
    while (role && used.size < 128) {
        const key = (namespace?.ref ?? namespace?.name ?? '') + '#' + role;
        path.push({role,...(namespace?.ref?{ref:namespace.ref}:{}),namespace:namespace?.name ?? LEGACY_STRUCTURE_NAMESPACE});
        if (used.has(key)) return result(true);
        // UA-2 §8.2.4 forbids returning to an explicit namespace even when
        // the chain terminates at a different, valid role in that namespace.
        if (namespace?.name) {
            if (explicit.has(namespace.name)) issue ??= 'repeated-namespace';
            explicit.add(namespace.name);
        }
        used.add(key);
        if (!namespace) {
            const mapped = Object.hasOwn(globalMap,role) ? globalMap[role] : undefined;
            if (mapped) {
                role = mapped;
                continue;
            }
        } else {
            const current=namespace;
            const definition = definitions.find(entry => current.ref ? entry.ref === current.ref : entry.name === current.name);
            const mapped = definition && Object.hasOwn(definition.roleMap,role) ? definition.roleMap[role] : undefined;
            if (mapped) {
                if (mapped.malformed) {
                    issue = 'invalid-namespace-target';
                    return result();
                }
                role = mapped.role;
                namespace = mapped.namespace ?? { name:LEGACY_STRUCTURE_NAMESPACE, standard:'PDF1.7' };
                continue;
            }
        }
        return result();
    }
    return result(!!role);
}
function structureAttributeValue(document: PdfDocumentModel, value: PdfValue | undefined, depth = 0): PdfStructureValue {
    if (depth > 10) return undefined;
    if (isPdfRef(value)) return { ref:refSnapshot(value) };
    if (isList(value)) return value.map(item => structureAttributeValue(document,item,depth + 1));
    if (isPdfDict(value)) return Object.fromEntries(Object.entries(value.entries).map(([key,item]) =>
        [key, structureAttributeValue(document,item,depth + 1)]));
    return pdfStructureStringValue(value) ?? pdfNameValue(value) ?? value;
}
// For standard scalar and array attributes the logical value may itself
// be indirect. Preserve reference identities in the raw attribute snapshot.
// Never project a referenced dictionary, stream, or cyclic array as text.
function attributeOperand(document: PdfDocumentModel, value: PdfValue | undefined, budget: { left: number; }, depth=0): PdfStructureValue {
    if (depth>5 || --budget.left<0) return;
    const resolved=resolvePdfValue(document.objects,value);
    if (isList(resolved)) {
        if (resolved.length>budget.left) return;
        const members=resolved.map(item=>attributeOperand(document,item,budget,depth+1));
        return members.includes(undefined) ? undefined : members;
    }
    if (resolved!=null && typeof resolved==='object' && !pdfNameValue(resolved)) return;
    return structureAttributeValue(document,resolved);
}
function structureAttributeSnapshot(document: PdfDocumentModel, value: PdfValue): PdfStructureAttributeSnapshot | null {
    const ref = isPdfRef(value) ? refSnapshot(value) : undefined;
    const dict = pdfStructureResolvedDict(document, value);
    if (!dict) {
        return null;
    }
    const keys = Object.keys(dict.entries).filter((key) => key !== 'O' && key !== 'R');
    const owner = pdfNameValue(resolvePdfValue(document.objects,dict.entries.O)) ?? undefined;
    const revision = pdfNumericValue(dict.entries.R);
    const operands={left:8192};
    const resolvedValues = ['Layout','List','Table','FENote','Artifact','PrintField'].includes(owner ?? '')
        && keys.some(key=>isPdfRef(dict.entries[key]) || isList(dict.entries[key]))
        ? Object.fromEntries(keys.flatMap(key=>{
            const result=attributeOperand(document,dict.entries[key],operands);
            return result===undefined ? [] : [[key,result]];
        })) : undefined;
    return {
        ...(resolvedValues ? {resolvedValues} : {}),
        ...(ref ? { ref } : {}),
        ...(owner ? { owner } : {}),
        ...(typeof revision === 'number' ? { revision } : {}),
        keys,
        valueTypes: Object.fromEntries(keys.map((key) => [key, pdfStructureValueType(dict.entries[key])])),
        values: Object.fromEntries(keys.map(key => [key, structureAttributeValue(document,dict.entries[key])])),
        ...(structureNamespace(document,dict.entries.NS) ? { ...optionalField('namespace', structureNamespace(document,dict.entries.NS)) } : {}),
    };
}
function structureAttributes(document: PdfDocumentModel, value: PdfValue | undefined): PdfStructureAttributeSnapshot[] | undefined {
    const resolved = resolvePdfValue(document.objects,value);
    const values = isList(resolved) ? resolved : value !== undefined ? [value] : [];
    const attributes = values.flatMap((entry,index) => {
        const snapshot = structureAttributeSnapshot(document, entry);
        const next=values[index+1];
        const revision = typeof next==='number' && Number.isSafeInteger(next) ? next : undefined;
        return snapshot ? [{ ...snapshot, ...(revision === undefined ? {} : { revision }) }] : [];
    });
    return attributes.length > 0 ? attributes : undefined;
}
function collectStructureElements(document: PdfDocumentModel, value: PdfValue | undefined, output: PdfStructureElementSnapshot[], visited: Set<string>, context: {pageRef?:string;treeParentId?:string;parentRef?:string;language?:string} = {}, depth = 0): void {
    if (depth > 80) return;
    const resolved = resolvePdfValue(document.objects,value);
    const values = isList(resolved) ? resolved : value !== undefined ? [value] : [];
    for (const entry of values) {
        const ref = isPdfRef(entry) ? refSnapshot(entry) : undefined;
        if (ref) {
            if (visited.has(ref)) {
                continue;
            }
            visited.add(ref);
        }
        const dict = pdfStructureResolvedDict(document, entry);
        if (!dict || !pdfNameValue(dict.entries.S) || ![null,'StructElem'].includes(pdfNameValue(dict.entries.Type))) {
            continue;
        }
        const pageRef = isPdfRef(dict.entries.Pg) ? refSnapshot(dict.entries.Pg) : context.pageRef;
        const parentRef = isPdfRef(dict.entries.P) ? refSnapshot(dict.entries.P) : undefined;
        const type = pdfNameValue(dict.entries.S) ?? undefined;
        const classValue = resolvePdfValue(document.objects,dict.entries.C);
        const classes = (isList(classValue) ? classValue : [classValue]).flatMap(value => {
            const name = pdfNameValue(resolvePdfValue(document.objects,value));
            return name ? [name] : [];
        });
        const attributes = structureAttributes(document, dict.entries.A);
        const namespace = structureNamespace(document, dict.entries.NS);
        const language = pdfStructureStringValue(dict.entries.Lang);
        const revision = pdfNumericValue(dict.entries.R);
        const id = ref ? `struct:${ref}` : `struct:inline:${output.length + 1}`;
        output.push({
            id,
            ...(ref ? { ref } : {}),
            ...(type ? { type } : {}),
            ...(pdfStructureStringValue(dict.entries.ID) ? { ...optionalField('structureId', pdfStructureStringValue(dict.entries.ID)) } : {}),
            ...(pdfStructureStringValue(dict.entries.T) ? { ...optionalField('title', pdfStructureStringValue(dict.entries.T)) } : {}),
            ...(language ? { language } : {}),
            ...(language || context.language ? { ...optionalField('effectiveLanguage', language || context.language) } : {}),
            ...(context.parentRef && context.parentRef !== parentRef ? { mismatchedParent:true } : {}),
            ...(context.treeParentId ? { treeParentId:context.treeParentId } : {}),
            ...(pdfStructureStringValue(dict.entries.Alt) ? { ...optionalField('alternateDescription', pdfStructureStringValue(dict.entries.Alt)) } : {}),
            ...(pdfStructureStringValue(dict.entries.E) ? { ...optionalField('expandedForm', pdfStructureStringValue(dict.entries.E)) } : {}),
            ...(pdfStructureStringValue(dict.entries.ActualText) ? { ...optionalField('actualText', pdfStructureStringValue(dict.entries.ActualText)) } : {}),
            ...(parentRef ? { parentRef } : {}),
            ...(pageRef ? { pageRef } : {}),
            ...(classes.length > 0 ? { classes } : {}),
            ...(attributes ? { attributes } : {}),
            ...(namespace ? { namespace } : {}),
            ...(revision != null && Number.isSafeInteger(revision) && revision >= 0 ? { revision } : {}),
            kids: structureKids(document, dict, pageRef),
        });
        if (dict.entries.K !== undefined) collectStructureElements(document,dict.entries.K,output,visited,omitUndefined({
            pageRef, language:language || context.language, parentRef:ref, treeParentId:id,
        }),depth + 1);
    }
}
function parentTreeElementRefs(value: PdfValue): string[] {
    if (isPdfRef(value)) {
        const ref = refSnapshot(value);
        return ref ? [ref] : [];
    }
    if (isList(value)) {
        return value.flatMap(parentTreeElementRefs);
    }
    return [];
}
function collectParentTreeEntries(document: PdfDocumentModel, value: PdfValue | undefined, output: NonNullable<PdfParentTreeSnapshot['entries']>, visited: Set<string>): void {
    const ref = isPdfRef(value) ? refSnapshot(value) : undefined;
    if (ref) {
        if (visited.has(ref)) {
            return;
        }
        visited.add(ref);
    }
    const tree = pdfStructureResolvedDict(document, value);
    if (!tree) {
        return;
    }
    const nums = pdfArrayValue(resolvePdfValue(document.objects, tree.entries.Nums));
    for (let index = 0; index + 1 < nums.length; index += 2) {
        const key = nums[index];
        const rawValue = nums[index + 1];
        if (typeof key === 'number' && typeof rawValue !== 'undefined') {
            const array=resolvePdfValue(document.objects,rawValue);
            const slots=isList(array)?array.map(r=>isPdfRef(r)?refSnapshot(r) ?? null:null):undefined;
            output.push({
                key,
                valueType: pdfStructureValueType(rawValue),
                ...(slots && (!isList(rawValue)||slots.includes(null)) ? {slots} : {}),
                elementRefs: parentTreeElementRefs(rawValue),
            });
        }
    }
    for (const kid of pdfArrayValue(resolvePdfValue(document.objects, tree.entries.Kids))) {
        collectParentTreeEntries(document, kid, output, visited);
    }
}
function extractParentTree(document: PdfDocumentModel, root: PdfDictValue): PdfParentTreeSnapshot | undefined {
    const entries: PdfParentTreeSnapshot['entries'] = [];
    collectParentTreeEntries(document, root.entries.ParentTree, entries, new Set<string>());
    return entries.length > 0 ? { entries } : undefined;
}
function extractIdTree(document: PdfDocumentModel, root: PdfDictValue): PdfStructureIdTreeSnapshot | undefined {
    const traversal = collectPdfNameTree(document, root.entries.IDTree);
    if (traversal.nodes.length === 0 && traversal.entries.length === 0) {
        return undefined;
    }
    return {
        ...(traversal.rootRef ? { rootRef: traversal.rootRef } : {}),
        nodes: traversal.nodes,
        entries: traversal.entries.map((entry) => ({
            key: entry.name,
            valueType: pdfStructureValueType(entry.value),
            ...(isPdfRef(entry.value) ? { ...optionalField('elementRef', refSnapshot(entry.value)) } : {}),
            ...(entry.sourceNodeRef ? { sourceNodeRef: entry.sourceNodeRef } : {}),
            ...(entry.sourceNodeLimits ? { sourceNodeLimits: entry.sourceNodeLimits } : {}),
            indexInNode: entry.indexInNode,
            depth: entry.depth,
        })),
    };
}
export function extractPdfLogicalStructure(document: PdfDocumentModel): PdfLogicalStructureSnapshot | undefined {
    const root = pdfStructureResolvedDict(document, document.catalog.entries.StructTreeRoot);
    if (!root) {
        return undefined;
    }
    const parentTreeNextKey = pdfNumericValue(root.entries.ParentTreeNextKey);
    const classMap = extractClassMapEntries(document, root);
    const namespaces = extractNamespaceDefinitions(document, root);
    const markInfo = pdfStructureResolvedDict(document,document.catalog.entries.MarkInfo);
    const snapshot: PdfLogicalStructureSnapshot = {
        roleMap: extractRoleMap(document, root),
        classMapKeys: classMap.length > 0 ? classMap.map((entry) => entry.className) : extractClassMapKeys(document, root),
        topLevelTypes: extractTopLevelStructureTypes(document, root.entries.K),
        topLevelKids: structureKids(document, root),
        elements: [],
    };
    collectStructureElements(document, root.entries.K, snapshot.elements, new Set<string>(), omitUndefined({
        parentRef:isPdfRef(document.catalog.entries.StructTreeRoot) ? refSnapshot(document.catalog.entries.StructTreeRoot) : undefined,
        language:pdfStructureStringValue(document.catalog.entries.Lang),
    }));
    if (namespaces.length) snapshot.namespaces = namespaces;
    const suspects = resolvePdfValue(document.objects,markInfo?.entries.Suspects);
    if (typeof suspects==='boolean') snapshot.suspects = suspects;
    const pronunciationLexicons = pdfStructureResolvedArray(document,root.entries.PronunciationLexicon)
        .filter(isPdfRef).map(value => structureFile(document,value)).filter(Boolean);
    if (pronunciationLexicons.length) snapshot.pronunciationLexicons = pronunciationLexicons;
    for (const element of snapshot.elements) {
        element.effectiveRole = effectiveRole(element,snapshot.roleMap,namespaces);
    }
    const version=Number(effectivePdfVersion(document));
    resolvePdfStructureAttributes(snapshot.elements,classMap,version);
    let wtpdf: boolean | undefined;
    for (const element of snapshot.elements) {
        if (element.effectiveRole?.role!=='FENote') continue;
        wtpdf ??= version >= 2 && extractPdfMetadata(document).declarations.some(entry=>
            entry.family==='WTPDF' || entry.family==='PDF/UA' && 'part' in entry && entry.part===2);
        const type=pdfStructureAttribute(element,'FENote','NoteType',wtpdf).value;
        if (type==='Footnote' || type==='Endnote' || type==='None') element.noteType=type;
    }
    const reachable = new Set(snapshot.elements.map(element => element.ref));
    const orphanedRefs = [...document.objects.values()].flatMap(object => {
        if (!isPdfDict(object.value) || pdfNameValue(object.value.entries.Type) !== 'StructElem') return [];
        const ref = refSnapshot(object);
        return reachable.has(ref) ? [] : [ref];
    });
    const unlinkedRefs = [...new Set(snapshot.elements.flatMap(element => element.kids
        .filter(kid => kid.kind === 'unresolved').map(kid => kid.ref)))];
    if (orphanedRefs.length || unlinkedRefs.length) snapshot.unlinkedElements = { orphanedRefs, unlinkedRefs };
    const parentTree = extractParentTree(document, root);
    if (parentTree) {
        snapshot.parentTree = parentTree;
    }
    if (classMap.length > 0) {
        snapshot.classMap = classMap;
    }
    const idTree = extractIdTree(document, root);
    if (idTree) {
        snapshot.idTree = idTree;
    }
    const rootType = pdfNameValue(root.entries.Type);
    if (rootType) {
        snapshot.rootType = rootType;
    }
    if (typeof parentTreeNextKey === 'number') {
        snapshot.parentTreeNextKey = parentTreeNextKey;
    }
    return snapshot;
}

export function pdfPageMarkedContent(page: PdfPageModel, operations: PdfPageOperationSnapshot[], structure: PdfLogicalStructureSnapshot | undefined, model: PdfDocumentModel) {
    const pageRef = isPdfRef(page.pageRef) ? refSnapshot(page.pageRef) : undefined;
    const byMcid = new Map<string,string[]>();
    for (const element of structure?.elements ?? []) {
        for (const kid of element.kids) {
            if (!('mcid' in kid) || kid.pageRef !== pageRef || !Number.isSafeInteger(kid.mcid)) continue;
            const key = (kid.streamRef ?? '') + ':' + kid.mcid;
            const ids = byMcid.get(key) ?? [];
            ids.push(element.id);
            byMcid.set(key,ids);
        }
    }
    return operations.flatMap((operation,index: number) => {
        const tagged = operation.markedContent;
        if (!tagged) return [];
        const properties = tagged.properties ?? {};
        const ref = operation.scope?.contentReference?.join(':');
        const local = !operation.scope?.resources?.length;
        const artifact = tagged.tag === 'Artifact';
        const hasId = Number.isSafeInteger(properties.MCID);
        if (!hasId && !artifact && tagged.actualText===undefined && typeof properties.Lang !== 'string') return [];
        const elementIds = hasId ? [...new Set([
            ...(byMcid.get(ref + ':' + properties.MCID) ?? []),
            ...(local ? byMcid.get(':' + properties.MCID) ?? [] : []),
        ])] : [];
        return [{ operationIndex:index, tag:tagged.tag, streamRef:ref, ...(hasId ? { mcid:properties.MCID, elementIds } : {}),
            ...(artifact ? { artifact:true, properties } : {}),
            ...(tagged.bates ? {bates:tagged.bates.error || model && pdfBatesDeclared(model) ? tagged.bates :
                {error:'pdf-bates.version'}} : {}),
            ...(tagged.initialStyle ? {initialStyle:tagged.initialStyle} : {}),
            ...(tagged.actualText!==undefined ? { actualText:tagged.actualText } : {}),
            ...(typeof properties.Lang === 'string' ? { language:pdfStructureStringValue(properties.Lang) } : {}) }];
    });
}

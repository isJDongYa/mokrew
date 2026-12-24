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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import { itemAt } from '@mokrew/contracts/field-values';
import type { Threshold, Visual, VisualColor } from './linkedDataBars.js';
import type {
  XlsxConditionalFormattingRuleModel, XlsxDeleteConditionalFormattingRuleEdit,
  XlsxSetConditionalFormattingRuleEdit, XlsxWorksheetModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { missingConditionalType, parseXlsxWorksheetConditionalFormatting, validateXlsxConditionalFormattingRule } from './conditionalFormatting.js';
import { parseXlsxCellRangeReference, parseXlsxSequenceOfReferences } from './cellReference.js';
import { translateXlsxFormulaA1References } from './formulaReferences.js';
import { attachDataBar, linkedDataBars, dataBarBinding, detachDataBar, writeLinkedDataBar } from './linkedDataBars.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { appendXlsxConditionalStyle } from './styleEditor.js';
import { importedXlsxObjectIdentity, newXlsxObjectIdentity, readXlsxConditionalRuleIdentity, writeXlsxConditionalRuleIdentity } from './objectIdentity.js';
export type RuleEdit = XlsxSetConditionalFormattingRuleEdit | (XlsxDeleteConditionalFormattingRuleEdit & {kind:'sheet.deleteConditionalFormattingRule';priority?:undefined;type?:undefined});
type BarCopy = {binding:NonNullable<ReturnType<typeof dataBarBinding>>;previous:Visual;id:string};

export function applyXlsxSetConditionalFormattingRuleEdit(entries: Map<string, Uint8Array>, edit:RuleEdit, newStyle?:Parameters<typeof appendXlsxConditionalStyle>[2], plannedUid?:string,
    source?: { sheetId: string; rule: XlsxConditionalFormattingRuleModel }): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    if (newStyle) appendXlsxConditionalStyle(entries, 'dxfId' in edit ? edit.dxfId : undefined, newStyle);
    const context = resolveContext(entries, edit.sheetId);
    const worksheet = openWorksheet(entries, context.sheet.partPath, context.spreadsheetNamespace);
    let copy: { binding: NonNullable<ReturnType<ReturnType<typeof linkedDataBars>['get']>>; previous: Visual; id: string; } | undefined;
    if (source?.rule.linkedDataBarId && !edit.ruleId) {
        const original = source.sheetId === edit.sheetId ? worksheet.root :
            openWorksheet(entries, resolveContext(entries, source.sheetId).sheet.partPath, context.spreadsheetNamespace).root;
        const binding = linkedDataBars(original).get(source.rule.linkedDataBarId);
        if (!binding||!source.rule.visual) throw new Error('XLSX source data bar extension is no longer available');
        copy = { binding, previous: source.rule.visual, id: newXlsxObjectIdentity(entries) };
    }
    updateRuleTree(worksheet.root, context.spreadsheetNamespace, context.model, edit,
        () => plannedUid ?? newXlsxObjectIdentity(entries), copy, source?.rule);
    writeXlsxPartTree(entries, context.sheet.partPath, worksheet.document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
export function applyXlsxDeleteConditionalFormattingRuleEdit(entries: Map<string, Uint8Array>, edit: XlsxDeleteConditionalFormattingRuleEdit): readonly string[] {
    return applyXlsxSetConditionalFormattingRuleEdit(entries, { ...edit, kind: 'sheet.deleteConditionalFormattingRule' });
}
export function planXlsxConditionalFormattingEdit(sheet: XlsxWorksheetModel, edit: RuleEdit, allocateObjectIdentity = newXlsxObjectIdentity) {
    const ns = OOXML_NAMESPACE.spreadsheetml;
    const root = ooxmlElement(ooxmlName('', 'worksheet', ns));
    const byId = new Map(sheet.conditionalFormattingRules.map(rule => [rule.id, rule]));
    for (const group of sheet.conditionalFormattings) {
        const element = createConditionalFormattingContainer(root, ns, group.ranges, group.pivot);
        for (const id of group.ruleIds) {
            const model = byId.get(id);
            if (!model) throw new Error('Missing XLSX conditional formatting rule');
            const rule = createRuleElement('', ns, model);
            if (model.linkedDataBarId && model.visual?.kind === 'dataBar') {
                attachDataBar(root,rule,model.ranges,model.visual,model.linkedDataBarId);
            }
            element.children.push(rule);
        }
    }
    const uid = updateRuleTree(root, ns, sheet, edit, allocateObjectIdentity);
    const planned = parseXlsxWorksheetConditionalFormatting(root, sheet.id, ns);
    return { ...planned, uid };
}
function updateRuleTree(root: OoxmlXmlElement, ns: string, model: XlsxWorksheetModel, edit: RuleEdit, allocateObjectIdentity: ()=>string, copy?:BarCopy, sourceRule?:XlsxConditionalFormattingRuleModel) {
    const existing = edit.ruleId === undefined ? undefined : model.conditionalFormattingRules.find(rule => rule.id === edit.ruleId);
    if (edit.ruleId !== undefined && !existing) throw new Error(`XLSX conditional formatting rule was not found: ${edit.ruleId}`);
    // Legacy rules without a type can survive unrelated edits. Reject
    // editing them implicitly, including a priority change caused by
    // inserting, reordering or deleting another rule on the same sheet.
    const deletion = edit.kind === 'sheet.deleteConditionalFormattingRule';
    // Independent x14 rules occupy priority slots in the same worksheet.
    const reserved = new Set(model.conditionalFormattingExtensionPriorities);
    const slots: number[] = [];
    const count = model.conditionalFormattingRules.length + (deletion ? -1 : existing ? 0 : 1);
    for (let priority = 1; slots.length < count; priority++) {
        if (!reserved.has(priority)) slots.push(priority);
    }
    const insertion = slots.findIndex(priority => priority >= (edit.priority ?? 1));
    let invalid: XlsxSetConditionalFormattingRuleEdit | XlsxConditionalFormattingRuleModel | undefined;
    if (existing && !existing.type) {
        if (!deletion && !edit.type) invalid = existing;
    } else if (model.conditionalFormattingRules.some(rule => !rule.type)) {
        const others: (XlsxConditionalFormattingRuleModel | XlsxSetConditionalFormattingRuleEdit)[] = model.conditionalFormattingRules.filter(rule => rule !== existing);
        if (!deletion && 'ranges' in edit) others.splice(insertion < 0 ? others.length : insertion, 0, edit);
        invalid = others.find((rule, index: number) => rule !== edit && !rule.type && rule.priority !== slots[index]);
    }
    if (invalid && 'id' in invalid) {
        const issue = missingConditionalType(invalid, model);
        throw Object.assign(new Error(issue.message), issue);
    }
    retainXlsxConditionalRuleIdentities(root, ns, model.conditionalFormattingRules);
    const target = existing ? resolveRuleElement(root, ns, existing.formattingIndex, existing.index) : undefined;
    const linked = target && existing?.linkedDataBarId && dataBarBinding(target.rule, linkedDataBars(root));
    if (target && linked && (deletion || edit.type !== 'dataBar')) detachDataBar(linked, target.rule);
    if (deletion) {
        if (!target) throw new Error('XLSX conditional formatting rule ID is required');
        target.container.children.splice(target.container.children.indexOf(target.rule), 1);
        cleanupEmptyContainers(root, ns);
        reorderPriorities(root, ns, slots);
        return;
    }
    if (!('ranges' in edit)) throw new Error('XLSX conditional formatting ranges are required');
    const source = existing ?? sourceRule;
    const importedFormulas = source?.visual && source.type === edit.type && source.formulas.length
        ? source.formulas : undefined;
    let retainedFormulas = importedFormulas;
    if (source && importedFormulas && edit.ranges?.length && source.ranges[0] !== edit.ranges[0]) {
        // Clipping or transferring a rule changes the base of relative
        // references. Only the original or its exact translation may survive.
        const from = parseXlsxCellRangeReference(itemAt(source.ranges, 0)).start;
        const to = parseXlsxCellRangeReference(itemAt(edit.ranges, 0)).start;
        const moved = importedFormulas.map((value: string) => translateXlsxFormulaA1References(value, to.row - from.row, to.column - from.column));
        if (!edit.formulas || edit.formulas.every((value, i: number) => value === moved[i])) retainedFormulas = moved;
    }
    if (retainedFormulas && edit.formulas === undefined) edit = { ...edit, formulas: retainedFormulas };
    validateXlsxConditionalFormattingRule(edit, retainedFormulas);
    if (edit.pivot !== undefined && typeof edit.pivot !== 'boolean') throw new TypeError('XLSX conditional formatting pivot must be boolean');
    const ranges = parseXlsxSequenceOfReferences(edit.ranges.join(' '));
    const pivot = edit.pivot ?? existing?.pivot ?? false;
    const retainGroup = existing && target && (target.rules.length === 1 || (existing.pivot === pivot && existing.ranges.join(' ') === ranges.join(' ')));
    let container: OoxmlXmlElement;
    if (retainGroup) {
        container = target.container;
        setOoxmlAttribute(container, ooxmlName('', 'sqref', ''), ranges.join(' '));
        setOoxmlAttribute(container, ooxmlName('', 'pivot', ''), pivot ? '1' : undefined);
    } else {
        if (target) target.container.children.splice(target.container.children.indexOf(target.rule), 1);
        container = findMatchingContainer(root, ns, ranges, pivot) ?? createConditionalFormattingContainer(root, ns, ranges, pivot);
    }
    const rule = createRuleElement(container.name.prefix, ns, edit);
    if (target && importedFormulas && edit.formulas?.length && edit.formulas.every((v, i: number) => v === importedFormulas[i])) {
        // Keep xml:space and the original text nodes when editing the
        // visual settings of a rule that came with helper formulas.
        rule.children.splice(0, importedFormulas.length, ...childOoxmlElements(target.rule, ns, 'formula'));
    }
    if (target) rule.children.push(...childOoxmlElements(target.rule, ns, 'extLst'));
    const uid = existing?.uid ?? allocateObjectIdentity();
    writeXlsxConditionalRuleIdentity(rule, uid);
    if (copy && edit.visual) writeLinkedDataBar(copy.binding, root, rule, ranges, copy.previous, edit.visual, copy.id);
    else if (linked && existing?.visual && edit.visual && edit.type === 'dataBar') writeLinkedDataBar(linked, root, rule, ranges, existing.visual, edit.visual);
    else if (edit.type === 'dataBar' && edit.visual?.gradient === false)
        attachDataBar(root,rule,ranges,edit.visual,importedXlsxObjectIdentity('data-bar:' + uid));
    if (retainGroup) container.children[container.children.indexOf(target.rule)] = rule;
    else {
        const extension = childOoxmlElements(container, ns, 'extLst')[0];
        const insertion = extension ? container.children.indexOf(extension) : container.children.length;
        container.children.splice(insertion, 0, rule);
    }
    cleanupEmptyContainers(root, ns);
    reorderPriorities(root, ns, slots, rule, insertion);
    return uid;
}
export function retainXlsxConditionalRuleIdentities(root: OoxmlXmlElement, namespace: string, rules: readonly XlsxConditionalFormattingRuleModel[]) {
    for (const { formattingIndex, index, uid } of rules) {
        const { rule } = resolveRuleElement(root, namespace, formattingIndex, index);
        if (uid && !readXlsxConditionalRuleIdentity(rule)) writeXlsxConditionalRuleIdentity(rule, uid);
    }
}
function resolveContext(entries: Map<string, Uint8Array>, sheetId: string) {
    if (!sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose conditional formatting: ${sheet.name}`);
    return {
        sheet,
        model: parseXlsxWorksheetModel(entries, sheetId),
        spreadsheetNamespace: inspection.profile.spreadsheetml,
    };
}
function openWorksheet(entries: Map<string, Uint8Array>, partPath: string, namespaceUri: string) {
    const document = readXlsxPartTree(entries, partPath);
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${partPath}`);
    }
    return { document, root: itemAt(roots, 0) };
}
function createRuleElement(prefix: string, namespaceUri: string, edit: XlsxSetConditionalFormattingRuleEdit | XlsxConditionalFormattingRuleModel): OoxmlXmlElement {
    const rule = ooxmlElement(ooxmlName(prefix, 'cfRule', namespaceUri));
    setOoxmlAttribute(rule, ooxmlName('', 'type', ''), edit.type);
    setOoxmlAttribute(rule, ooxmlName('', 'priority', ''), String(edit.priority));
    setNullableNumber(rule, 'dxfId', edit.dxfId);
    setTrueAttribute(rule, 'stopIfTrue', edit.stopIfTrue);
    if (edit.type === 'aboveAverage' && edit.aboveAverage === false) {
        setOoxmlAttribute(rule, ooxmlName('', 'aboveAverage', ''), '0');
    }
    setTrueAttribute(rule, 'percent', edit.percent);
    setTrueAttribute(rule, 'bottom', edit.bottom);
    setNullableAttribute(rule, 'operator', edit.operator);
    setNullableAttribute(rule, 'text', edit.text);
    setNullableAttribute(rule, 'timePeriod', edit.timePeriod);
    setNullableNumber(rule, 'rank', edit.rank);
    setNullableNumber(rule, 'stdDev', edit.stdDev);
    setTrueAttribute(rule, 'equalAverage', edit.equalAverage);
    for (const formula of edit.formulas ?? []) {
        rule.children.push(ooxmlElement(ooxmlName(prefix, 'formula', namespaceUri), [], [{ kind: 'text', value: formula }]));
    }
    if (edit.visual)
        rule.children.push(createVisualPayload(prefix, namespaceUri, edit.visual));
    return rule;
}

function createVisualPayload(prefix: string, namespaceUri: string, visual: Visual) {
    const thresholdElements = visual.thresholds.map((threshold: Threshold) => ooxmlElement(
        ooxmlName(prefix, 'cfvo', namespaceUri), [
            { name: ooxmlName('', 'type', ''), value: threshold.type },
            ...(threshold.value !== undefined ? [{ name: ooxmlName('', 'val', ''), value: threshold.value }] : []),
            ...(threshold.greaterThanOrEqual === false ? [{ name: ooxmlName('', 'gte', ''), value: '0' }] : []),
        ],
    ));
    if (visual.kind === 'colorScale') {
        return ooxmlElement(ooxmlName(prefix, 'colorScale', namespaceUri), [], [
            ...thresholdElements,
            ...(visual.colors??[]).map((color) => createVisualColor(prefix, namespaceUri, color)),
        ]);
    }
    if (visual.kind === 'dataBar') {
        return ooxmlElement(ooxmlName(prefix, 'dataBar', namespaceUri), [
            ...(visual.minLength !== undefined ? [{ name: ooxmlName('', 'minLength', ''), value: String(visual.minLength) }] : []),
            ...(visual.maxLength !== undefined ? [{ name: ooxmlName('', 'maxLength', ''), value: String(visual.maxLength) }] : []),
            ...(visual.showValue === false ? [{ name: ooxmlName('', 'showValue', ''), value: '0' }] : []),
        ], [...thresholdElements, ...(visual.color ? [createVisualColor(prefix, namespaceUri, visual.color)] : [])]);
    }
    return ooxmlElement(ooxmlName(prefix, 'iconSet', namespaceUri), [
        ...(visual.iconSet !== undefined ? [{ name: ooxmlName('', 'iconSet', ''), value: visual.iconSet }] : []),
        ...(visual.showValue === false ? [{ name: ooxmlName('', 'showValue', ''), value: '0' }] : []),
        ...(visual.percent === false ? [{ name: ooxmlName('', 'percent', ''), value: '0' }] : []),
        ...(visual.reverse === true ? [{ name: ooxmlName('', 'reverse', ''), value: '1' }] : []),
    ], thresholdElements);
}

function createVisualColor(prefix: string, namespaceUri: string, color: VisualColor) {
    const attributes = color.kind === 'rgb'
        ? [{ name: ooxmlName('', 'rgb', ''), value: color.rgb.toUpperCase() }]
        : color.kind === 'auto'
            ? [{ name: ooxmlName('', 'auto', ''), value: '1' }]
            : [{ name: ooxmlName('', color.kind, ''), value: String(color.index) }];
    if (color.tint !== undefined)
        attributes.push({ name: ooxmlName('', 'tint', ''), value: String(color.tint) });
    return ooxmlElement(ooxmlName(prefix, 'color', namespaceUri), attributes);
}
function resolveRuleElement(root: OoxmlXmlElement, namespaceUri: string, formattingIndex: number, ruleIndex: number): { container: OoxmlXmlElement; rules: OoxmlXmlElement[]; rule: OoxmlXmlElement } {
    const container = childOoxmlElements(root, namespaceUri, 'conditionalFormatting')[formattingIndex];
    const rules = container && childOoxmlElements(container, namespaceUri, 'cfRule');
    const rule = rules?.[ruleIndex];
    if (!container || !rules || !rule)
        throw new Error('XLSX conditional formatting rule XML identity is stale');
    return { container, rules, rule };
}
function findMatchingContainer(root: OoxmlXmlElement, namespaceUri: string, ranges: readonly string[], pivot: boolean): OoxmlXmlElement | undefined {
    const key = ranges.join(' ');
    return childOoxmlElements(root, namespaceUri, 'conditionalFormatting').find((container) => {
        const candidate = getOoxmlAttribute(container, undefined, 'sqref');
        if (!candidate)
            return false;
        const normalized = parseXlsxSequenceOfReferences(candidate).join(' ');
        return normalized === key && booleanAttribute(container, 'pivot', false) === pivot;
    });
}
function createConditionalFormattingContainer(root: OoxmlXmlElement, namespaceUri: string, ranges: readonly string[], pivot: boolean): OoxmlXmlElement {
    const container = ooxmlElement(ooxmlName(root.name.prefix, 'conditionalFormatting', namespaceUri), [
        { name: ooxmlName('', 'sqref', ''), value: ranges.join(' ') },
        ...(pivot ? [{ name: ooxmlName('', 'pivot', ''), value: '1' }] : []),
    ]);
    const order = requireWorksheetChildOrder('conditionalFormatting');
    const insertion = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(insertion >= 0 ? insertion : root.children.length, 0, container);
    return container;
}
function cleanupEmptyContainers(root: OoxmlXmlElement, namespaceUri: string): void {
    for (const container of childOoxmlElements(root, namespaceUri, 'conditionalFormatting')) {
        if (childOoxmlElements(container, namespaceUri, 'cfRule').length > 0)
            continue;
        const extension = childOoxmlElements(container, namespaceUri, 'extLst')[0];
        if (extension && childOoxmlElements(extension).length > 0) {
            throw new Error('XLSX conditional formatting extension cannot remain without a cfRule');
        }
        root.children.splice(root.children.indexOf(container), 1);
    }
}
function reorderPriorities(root: OoxmlXmlElement, namespaceUri: string, slots: number[], inserted?: OoxmlXmlElement, insertion?: number): void {
    const rules = childOoxmlElements(root, namespaceUri, 'conditionalFormatting')
        .flatMap((container) => childOoxmlElements(container, namespaceUri, 'cfRule'));
    const ordered = rules.filter((rule) => rule !== inserted).sort((left, right) => priorityOf(left) - priorityOf(right));
    if (inserted)
        ordered.splice((insertion===undefined || insertion < 0 ? ordered.length : insertion), 0, inserted);
    ordered.forEach((rule, index) => setOoxmlAttribute(rule, ooxmlName('', 'priority', ''), String(slots[index])));
}
function priorityOf(rule: OoxmlXmlElement): number {
    const raw = getOoxmlAttribute(rule, undefined, 'priority');
    return raw && /^\d+$/u.test(raw) ? Number(raw) : Number.MAX_SAFE_INTEGER;
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    return raw === '1' || raw === 'true' || raw === 'on';
}
function setTrueAttribute(element: OoxmlXmlElement, name: string, value: boolean | undefined): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value ? '1' : undefined);
}
function setNullableAttribute(element: OoxmlXmlElement, name: string, value: string | null | undefined): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null || value === undefined ? undefined : value);
}
function setNullableNumber(element: OoxmlXmlElement, name: string, value: number | null | undefined): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null || value === undefined ? undefined : String(value));
}

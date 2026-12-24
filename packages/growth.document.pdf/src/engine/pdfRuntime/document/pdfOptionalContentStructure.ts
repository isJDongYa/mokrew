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
  PdfOptionalContentConfigSnapshot, PdfOptionalContentGroupSnapshot,
  PdfOptionalContentMembershipSnapshot, PdfOptionalContentSnapshot,
  PdfOptionalContentVisibilityExpressionSnapshot,
} from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import {pdfProcessingStep} from './pdfProcessingSteps.js';
import { pdfArrayValue, pdfNameValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureNameArrayOrSingle, pdfStructureOcgRefIds, pdfStructureRefKey, pdfStructureResolvedArray, pdfStructureResolvedDict, pdfStructureResolvedValue, pdfStructureStringValue, } from './pdfDocumentStructureHelpers.js';
function compactObject<T extends Record<string, unknown>>(value: T) {
    return Object.values(value).some((entry) => (isList(entry) ? entry.length > 0 : typeof entry !== 'undefined'))
        ? omitUndefined(value)
        : undefined;
}
function resolvedDictEntry(document: PdfDocumentModel, dict: PdfDictValue, key: string) {
    return pdfStructureResolvedDict(document, dict.entries[key]);
}
function ocgRefIdsFromValue(document: PdfDocumentModel, value: PdfValue | undefined): string[] {
    if (isPdfRef(value)) {
        return [`ocg:${pdfStructureRefKey(value)}`];
    }
    if (Array.isArray(value)) {
        return value.flatMap((entry) => ocgRefIdsFromValue(document, entry));
    }
    const resolved = pdfStructureResolvedValue(document, value);
    return Array.isArray(resolved) ? resolved.flatMap((entry) => ocgRefIdsFromValue(document, entry)) : [];
}
function textArrayOrSingle(document: PdfDocumentModel, value: PdfValue | undefined): string[] {
    if (typeof value === 'string') {
        return [value];
    }
    return pdfArrayValue(pdfStructureResolvedValue(document, value)).filter((entry) => typeof entry === 'string');
}
function extractOptionalContentUsage(document: PdfDocumentModel, group: PdfDictValue): PdfOptionalContentGroupSnapshot['usage'] {
    const usage = pdfStructureResolvedDict(document, group.entries.Usage);
    if (!usage) {
        return undefined;
    }
    const creatorInfo = resolvedDictEntry(document, usage, 'CreatorInfo');
    const language = resolvedDictEntry(document, usage, 'Language');
    const preferredLanguage = pdfNameValue(language?.entries.Preferred);
    const exportUsage = resolvedDictEntry(document, usage, 'Export');
    const zoom = resolvedDictEntry(document, usage, 'Zoom');
    const print = resolvedDictEntry(document, usage, 'Print');
    const view = resolvedDictEntry(document, usage, 'View');
    const user = resolvedDictEntry(document, usage, 'User');
    const pageElement = resolvedDictEntry(document, usage, 'PageElement');
    return compactObject({
        ...optionalField('creatorInfo', creatorInfo ? compactObject({
            ...optionalField('creator', pdfStructureStringValue(creatorInfo.entries.Creator)),
            subtype: pdfNameValue(creatorInfo.entries.Subtype) ?? undefined,
        }) : undefined),
        language: language ? compactObject({
            lang: pdfStructureStringValue(language.entries.Lang),
            preferred: preferredLanguage === 'ON' ? true : preferredLanguage === 'OFF' ? false
                : typeof language.entries.Preferred === 'boolean' ? language.entries.Preferred : undefined,
        }) : undefined,
        export: exportUsage ? compactObject({
            exportState: pdfNameValue(exportUsage.entries.ExportState) ?? undefined,
        }) : undefined,
        zoom: zoom ? compactObject({
            min: pdfNumericValue(zoom.entries.min) ?? undefined,
            max: pdfNumericValue(zoom.entries.max) ?? undefined,
        }) : undefined,
        print: print ? compactObject({
            subtype: pdfNameValue(print.entries.Subtype) ?? undefined,
            printState: pdfNameValue(print.entries.PrintState) ?? undefined,
        }) : undefined,
        view: view ? compactObject({
            viewState: pdfNameValue(view.entries.ViewState) ?? undefined,
        }) : undefined,
        user: user ? compactObject({
            type: pdfNameValue(user.entries.Type) ?? undefined,
            names: textArrayOrSingle(document, user.entries.Name),
        }) : undefined,
        pageElement: pageElement ? compactObject({
            subtype: pdfNameValue(pageElement.entries.Subtype) ?? undefined,
        }) : undefined,
    });
}
function extractUsageApplications(document: PdfDocumentModel, value: PdfValue | undefined): NonNullable<NonNullable<PdfOptionalContentSnapshot['defaultConfig']>['usageApplications']> | undefined {
    const applications = pdfStructureResolvedArray(document, value).flatMap((entry) => {
        const application = pdfStructureResolvedDict(document, entry);
        if (!application) {
            return [];
        }
        const snapshot = compactObject({
            ...optionalField('event', pdfNameValue(application.entries.Event) ?? undefined),
            categories: pdfStructureNameArrayOrSingle(application.entries.Category),
            groups: ocgRefIdsFromValue(document, application.entries.OCGs),
        });
        return snapshot ? [snapshot] : [];
    });
    return applications.length > 0 ? applications : undefined;
}
function radioButtonGroups(document: PdfDocumentModel, value: PdfValue | undefined): string[][] | undefined {
    const groups = pdfStructureResolvedArray(document, value).flatMap((entry) => {
        const refs = ocgRefIdsFromValue(document, entry);
        return refs.length > 0 ? [refs] : [];
    });
    return groups.length > 0 ? groups : undefined;
}
function optionalContentOrderElement(document: PdfDocumentModel, value: PdfValue | undefined, depth: number): PdfOptionalContentConfigSnapshot['order'][number] | undefined {
    if (depth > 40) {
        return undefined;
    }
    if (isPdfRef(value)) {
        const resolved = pdfStructureResolvedValue(document, value);
        const group = pdfStructureResolvedDict(document, value);
        if (group && pdfNameValue(group.entries.Type) === 'OCG') {
            return { kind: 'group', groupId: `ocg:${pdfStructureRefKey(value)}` };
        }
        return optionalContentOrderElement(document, resolved, depth + 1);
    }
    const resolved = Array.isArray(value) ? value : pdfStructureResolvedValue(document, value);
    if (!Array.isArray(resolved)) {
        return undefined;
    }
    const label = pdfStructureStringValue(resolved[0]);
    const children = (label ? resolved.slice(1) : resolved).flatMap((entry) => {
        const child = optionalContentOrderElement(document, entry, depth + 1);
        return child ? [child] : [];
    });
    return { kind: 'section', ...(label ? { label } : {}), children };
}
function optionalContentOrder(document: PdfDocumentModel, value: PdfValue | undefined) {
    return pdfStructureResolvedArray(document, value).flatMap((entry) => {
        const element = optionalContentOrderElement(document, entry, 0);
        return element ? [element] : [];
    });
}
function extractOptionalContentConfig(document: PdfDocumentModel, config: PdfDictValue): PdfOptionalContentConfigSnapshot {
    const snapshot: PdfOptionalContentConfigSnapshot = {
        on: pdfStructureOcgRefIds(pdfStructureResolvedArray(document, config.entries.ON)),
        off: pdfStructureOcgRefIds(pdfStructureResolvedArray(document, config.entries.OFF)),
        order: optionalContentOrder(document, config.entries.Order),
    };
    const name = pdfStructureStringValue(config.entries.Name);
    const creator = pdfStructureStringValue(config.entries.Creator);
    const baseState = pdfNameValue(config.entries.BaseState);
    const intents = pdfStructureNameArrayOrSingle(config.entries.Intent);
    const listMode = pdfNameValue(config.entries.ListMode);
    const locked = ocgRefIdsFromValue(document, config.entries.Locked);
    const rbGroups = radioButtonGroups(document, config.entries.RBGroups);
    const usageApplications = extractUsageApplications(document, config.entries.AS);
    if (name) {
        snapshot.name = name;
    }
    if (creator) {
        snapshot.creator = creator;
    }
    if (baseState) {
        snapshot.baseState = baseState;
    }
    if (intents.length > 0) {
        snapshot.intents = intents;
    }
    if (listMode) {
        snapshot.listMode = listMode;
    }
    if (locked.length > 0) {
        snapshot.locked = locked;
    }
    if (rbGroups) {
        snapshot.radioButtonGroups = rbGroups;
    }
    if (usageApplications) {
        snapshot.usageApplications = usageApplications;
    }
    return snapshot;
}
function visibilityExpression(document: PdfDocumentModel, value: PdfValue | undefined): PdfOptionalContentVisibilityExpressionSnapshot | undefined {
    if (isPdfRef(value)) {
        const group = pdfStructureRefKey(value);
        return group ? { group: `ocg:${group}` } : undefined;
    }
    const entries = Array.isArray(value) ? value : pdfStructureResolvedArray(document, value);
    const operator = pdfNameValue(entries[0]);
    if (!operator) {
        return undefined;
    }
    const operands = entries.slice(1).flatMap((entry) => {
        const operand = visibilityExpression(document, entry);
        return operand ? [operand] : [];
    });
    return { operator, operands };
}
function extractOptionalContentMemberships(document: PdfDocumentModel): PdfOptionalContentMembershipSnapshot[] {
    return Array.from(document.objects.values()).flatMap((object) => {
        const value = object.value;
        const dict = isPdfStream(value) ? value.dict : isPdfDict(value) ? value : null;
        if (!dict || pdfNameValue(dict.entries.Type) !== 'OCMD') {
            return [];
        }
        const ref = `${object.objectNumber}:${object.generationNumber}`;
        const membership: PdfOptionalContentMembershipSnapshot = {
            id: `ocmd:${ref}`,
            ref,
            groups: ocgRefIdsFromValue(document, dict.entries.OCGs),
        };
        const policy = pdfNameValue(dict.entries.P);
        const expression = visibilityExpression(document, dict.entries.VE);
        if (policy) {
            membership.policy = policy;
        }
        if (expression) {
            membership.visibilityExpression = expression;
        }
        return [membership];
    });
}
export function extractPdfOptionalContent(document: PdfDocumentModel): PdfOptionalContentSnapshot | undefined {
    const ocProperties = pdfStructureResolvedDict(document, document.catalog.entries.OCProperties);
    if (!ocProperties) {
        return undefined;
    }
    const groups = pdfStructureResolvedArray(document, ocProperties.entries.OCGs).flatMap((groupValue, index) => {
        const groupRef = isPdfRef(groupValue) ? groupValue : null;
        const group = pdfStructureResolvedDict(document, groupValue);
        if (!group) {
            return [];
        }
        const snapshot: PdfOptionalContentGroupSnapshot = {
            id: `ocg:${pdfStructureRefKey(groupRef) ?? index + 1}`,
            intents: pdfStructureNameArrayOrSingle(group.entries.Intent),
        };
        const name = pdfStructureStringValue(group.entries.Name);
        if (name) {
            snapshot.name = name;
        }
        const process=pdfProcessingStep(document,group);
        if(process)snapshot.processingStep=process;
        const usage = extractOptionalContentUsage(document, group);
        if (usage) {
            snapshot.usage = usage;
        }
        return [snapshot];
    });
    const snapshot: PdfOptionalContentSnapshot = { groups };
    const config = pdfStructureResolvedDict(document, ocProperties.entries.D);
    if (config) {
        snapshot.defaultConfig = extractOptionalContentConfig(document, config);
    }
    const alternateConfigs = pdfStructureResolvedArray(document, ocProperties.entries.Configs).flatMap((entry, index) => {
        const alternateConfig = pdfStructureResolvedDict(document, entry);
        if (!alternateConfig) return [];
        const id = isPdfRef(entry) ? `occonfig:${pdfStructureRefKey(entry)}` : `occonfig:index:${index}`;
        return [{ id, ...extractOptionalContentConfig(document, alternateConfig) }];
    });
    if (alternateConfigs.length > 0) {
        snapshot.alternateConfigs = alternateConfigs;
    }
    const memberships = extractOptionalContentMemberships(document);
    if (memberships.length > 0) {
        snapshot.memberships = memberships;
    }
    return snapshot;
}

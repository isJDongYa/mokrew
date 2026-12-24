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
import { isBox } from '@mokrew/contracts/pdf-values';
import { omitUndefined, optionalField, itemAt, isObject } from '@mokrew/contracts/field-values';
import type {
  PdfAnnotationAppearanceSnapshot, PdfAnnotationAppearanceStateSnapshot, PdfAnnotationSnapshot,
  PdfAnnotationSnapshotContext,
} from '../pdfTypes.js';
import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfMarkupData, pdfReviewState, usePdfBorderStyle } from './pdfAnnotationSemantics.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { describePdfDate } from '../syntax/pdfDate.js';
import { readPdfAnnotationPath, supportsPdfAnnotationPath } from './pdfAnnotationPath.js';
import { pdfBooleanValue, pdfNameValue, pdfNumberArray, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { missingAnnotationEntries } from './pdfAnnotationRequirements.js';
import { extractPdfAnnotationAppearanceCharacteristics, extractPdfAnnotationBorderEffect, extractPdfAnnotationBorderStyle, } from './pdfAnnotationAppearanceDetails.js';
import { pdfAnnotationCanHavePopup, isStandardPdfAnnotationSubtype } from './pdfAnnotationTypes.js';
import { extractPdfDestinationSnapshot } from './pdfDestinationStructure.js';
import { extractPdfFileAttachmentAnnotation } from './pdfAttachmentStructure.js';
import {
  pdfStructureNormalizedRect, pdfStructureRefKey, pdfStructureResolvedArray, pdfStructureResolvedDict,
  pdfStructureResolvedValue, pdfStructureStringValue,
} from './pdfDocumentStructureHelpers.js';
import { pdfStructureActionSnapshot, pdfStructureAdditionalActionsSnapshot } from './pdfActionStructure.js';
import { readPdfAnnotationMeasurement,readPdfMeasurementDefinition } from './pdfAnnotationMeasurement.js';
import { snapshotPdfSpecialAnnotation } from './pdfSpecialAnnotationStructure.js';
import { pdfModelExternalMarkup } from '../model3d/pdfModelViewDetails.js';
import { pdfFixedPrintWatermark } from '../geometry/pdfAnnotationGeometry.js';
const PDF_ANNOTATION_FLAGS: Array<[number, string]> = [
    [1, 'Invisible'],
    [2, 'Hidden'],
    [4, 'Print'],
    [8, 'NoZoom'],
    [16, 'NoRotate'],
    [32, 'NoView'],
    [64, 'ReadOnly'],
    [128, 'Locked'],
    [256, 'ToggleNoView'],
    [512, 'LockedContents'],
];
function refSnapshot(value: PdfRefValue | null): string | undefined {
    return pdfStructureRefKey(value) ?? undefined;
}
function annotationFlagNames(flags: number | null): string[] | undefined {
    if (typeof flags !== 'number') {
        return undefined;
    }
    const names = PDF_ANNOTATION_FLAGS.flatMap(([bit, name]) => (flags & bit) !== 0 ? [name] : []);
    return names.length > 0 ? names : undefined;
}
function appearanceStreamSnapshot(document: PdfDocumentModel, value: PdfValue, state?: string): PdfAnnotationAppearanceStateSnapshot | null {
    const ref = isPdfRef(value) ? refSnapshot(value) : undefined;
    const resolved = pdfStructureResolvedValue(document, value);
    if (!isPdfStream(resolved)) {
        return null;
    }
    const subtype = pdfNameValue(pdfStructureResolvedValue(document, resolved.dict.entries.Subtype)) ?? undefined;
    const bbox = pdfStructureNormalizedRect(pdfStructureResolvedValue(document, resolved.dict.entries.BBox));
    return {
        ...(state ? { state } : {}),
        ...(ref ? { ref } : {}),
        ...(subtype ? { subtype } : {}),
        ...(bbox ? { bbox } : {}),
    };
}
function appearanceStates(document: PdfDocumentModel, value: PdfValue | undefined): PdfAnnotationAppearanceStateSnapshot[] | undefined {
    if (typeof value === 'undefined') {
        return undefined;
    }
    const directStream = appearanceStreamSnapshot(document, value);
    if (directStream) {
        return [directStream];
    }
    const resolved = pdfStructureResolvedValue(document, value);
    if (!isPdfDict(resolved)) {
        return undefined;
    }
    const states = Object.entries(resolved.entries).flatMap(([state, stateValue]) => {
        const snapshot = appearanceStreamSnapshot(document, stateValue, state);
        return snapshot ? [snapshot] : [];
    });
    return states.length > 0 ? states : undefined;
}
function extractAppearance(document: PdfDocumentModel, value: PdfValue | undefined): PdfAnnotationAppearanceSnapshot | undefined {
    const appearance = pdfStructureResolvedDict(document, value);
    if (!appearance) {
        return undefined;
    }
    const snapshot: PdfAnnotationAppearanceSnapshot = {};
    const normal = appearanceStates(document, appearance.entries.N);
    const rollover = appearanceStates(document, appearance.entries.R);
    const down = appearanceStates(document, appearance.entries.D);
    if (normal) {
        snapshot.normal = normal;
    }
    if (rollover) {
        snapshot.rollover = rollover;
    }
    if (down) {
        snapshot.down = down;
    }
    return Object.keys(snapshot).length > 0 ? snapshot : undefined;
}
export function createPdfAnnotationSnapshot(document: PdfDocumentModel, annotationValue: PdfValue, context: PdfAnnotationSnapshotContext, namedDestinations?: import('./pdfDestinationStructure.js').PdfNamedDestinations): PdfAnnotationSnapshot | null {
    const annotationRef = isPdfRef(annotationValue) ? annotationValue : null;
    const annotation = pdfStructureResolvedDict(document, annotationValue);
    const get = (key: string) => pdfStructureResolvedValue(document, annotation?.entries[key]);
    const subtype = pdfNameValue(get('Subtype'));
    if (!annotation || !subtype) {
        return null;
    }
    const explicitPageRef = isPdfRef(annotation.entries.P) ? annotation.entries.P : null;
    const pageRef = context.pageRef ?? explicitPageRef;
    const popup = subtype === 'Popup';
    const missingRequiredEntries = missingAnnotationEntries(document, annotation.entries);
    const annotationSnapshot: PdfAnnotationSnapshot = {
        ...(missingRequiredEntries.length ? { missingRequiredEntries } : {}),
        id: `annot:${pdfStructureRefKey(annotationRef) ?? context.fallbackIdIndex}`,
        ...(annotationRef ? { ...optionalField('ref', refSnapshot(annotationRef)) } : {}),
        ...(typeof context.pageNumber === 'number' ? { pageNumber: context.pageNumber } : {}),
        ...(pageRef ? { ...optionalField('pageRef', refSnapshot(pageRef)) } : {}),
        subtype,
        dictionaryKeys:Object.keys(annotation.entries).sort(),
        ...(annotationRef ? { canHaveReplies: true } : {}),
        ...(pdfAnnotationCanHavePopup(subtype) ? { canHavePopup: true } : {}),
    };
    const rect = pdfStructureNormalizedRect(get('Rect'));
    const contents = pdfStructureStringValue(get('Contents'));
    const name = pdfStructureStringValue(get('NM'));
    const modifiedAt = pdfStructureStringValue(get('M'));
    const createdAt = pdfStructureStringValue(get('CreationDate'));
    const title = pdfStructureStringValue(get('T'));
    const subject = pdfStructureStringValue(get('Subj'));
    const flags = pdfNumericValue(get('F'));
    const flagNames = annotationFlagNames(flags);
    const color = pdfNumberArray(get('C'));
    const styled=usePdfBorderStyle(document,annotation.entries);
    const borderValue = styled ? undefined : get('Border');
    const border = Array.isArray(borderValue) ? pdfNumberArray(borderValue.slice(0, 3)) : undefined;
    const borderDash = Array.isArray(borderValue) ? pdfNumberArray(pdfStructureResolvedValue(document, borderValue[3])) : undefined;
    const borderStyle = styled ? {width:1,...extractPdfAnnotationBorderStyle(document, annotation.entries.BS)} : undefined;
    const borderEffect = subtype === 'PolyLine' ? undefined : extractPdfAnnotationBorderEffect(document, annotation.entries.BE);
    const opacity = pdfNumericValue(get('CA'));
    const fillOpacity = pdfNumericValue(get('ca')) ?? opacity;
    const intent = pdfNameValue(get('IT')) ?? undefined;
    const stamp = subtype==='Stamp';
    const iconName = stamp && Number(effectivePdfVersion(document))>=2 && intent && intent!=='Stamp'
        ? undefined : pdfNameValue(get('Name')) ?? (stamp?'Draft':undefined);
    const caretSymbol = pdfNameValue(get('Sy')) ?? undefined;
    const open = pdfBooleanValue(get('Open'));
    const appearanceState = popup ? undefined : pdfNameValue(get('AS')) ?? undefined;
    const highlightingMode = pdfNameValue(annotation.entries.H) ?? undefined;
    const structParent = pdfNumericValue(get('StructParent'));
    const optionalContentRef = isPdfRef(annotation.entries.OC) ? refSnapshot(annotation.entries.OC) : undefined;
    const language = pdfStructureStringValue(get('Lang'));
    const quadPoints = pdfNumberArray(get('QuadPoints'));
    const overlayText = subtype === 'Redact' ? pdfStructureStringValue(annotation.entries.OverlayText) : undefined;
    const repeatOverlayText = subtype === 'Redact' ? pdfBooleanValue(annotation.entries.Repeat) : null;
    const boxText = subtype === 'Redact' || subtype === 'FreeText';
    const defaultAppearance = boxText ? pdfStructureStringValue(get('DA')) : undefined;
    const defaultStyle = subtype === 'FreeText' ? pdfStructureStringValue(get('DS')) : undefined;
    const justification = boxText ? pdfNumericValue(get('Q')) : null;
    const callout = subtype === 'FreeText' && intent==='FreeTextCallout' ? pdfNumberArray(get('CL')) : null;
    const padding = ['FreeText', 'Square', 'Circle', 'Caret'].includes(subtype) ? pdfNumberArray(get('RD')) : null;
    const richText = pdfStructureStringValue(get('RC'));
    const path = supportsPdfAnnotationPath(document,subtype)
        ? readPdfAnnotationPath(annotation.entries.Path,value => pdfStructureResolvedValue(document,value))
        : undefined;
    const ink = path ? undefined : get('InkList');
    const inkList = Array.isArray(ink)
        ? ink.map((path) => pdfNumberArray(pdfStructureResolvedValue(document, path))).filter(Boolean)
        : undefined;
    const linePoints = pdfNumberArray(get('L'));
    const points = path ? undefined : pdfNumberArray(get('Vertices'));
    const vertices = points && points.length%2===0 && points.length>=(subtype==='Polygon'?6:4) ? points : undefined;
    if (!path && get('Vertices')!=null && !vertices && ['Polygon','PolyLine'].includes(subtype))
        annotationSnapshot.invalidVertices=true;
    const endings = subtype === 'Polygon' ? undefined : get('LE');
    const lineEndings = Array.isArray(endings) ? endings.map(item => pdfNameValue(pdfStructureResolvedValue(document, item))) : undefined;
    const resolveMeasure=(value: PdfValue | undefined)=>pdfStructureResolvedValue(document,value);
    const measurementScale=readPdfMeasurementDefinition(annotation.entries.Measure,resolveMeasure);
    const measurement = readPdfAnnotationMeasurement(get('Measure'), subtype, linePoints ?? vertices,resolveMeasure,measurementScale);
    const interiorColor = pdfNumberArray(get('IC'));
    const action = popup ? undefined : pdfStructureActionSnapshot(document, annotation.entries.A, namedDestinations);
    const destination = popup ? undefined : extractPdfDestinationSnapshot(document, annotation.entries.Dest, namedDestinations)
        ?? (action?.type === 'GoTo' ? action.destination : undefined);
    const additionalActions = popup ? undefined : pdfStructureAdditionalActionsSnapshot(document, annotation.entries.AA, namedDestinations);
    const parentRef = isPdfRef(annotation.entries.Parent) ? refSnapshot(annotation.entries.Parent) : undefined;
    const popupRef = isPdfRef(annotation.entries.Popup) ? refSnapshot(annotation.entries.Popup) : undefined;
    const inReplyToRef = isPdfRef(annotation.entries.IRT) ? refSnapshot(annotation.entries.IRT) : undefined;
    const replyType = inReplyToRef && isPdfDict(get('IRT')) ? pdfNameValue(get('RT')) ?? 'R' : undefined;
    const stateModel = pdfStructureStringValue(get('StateModel'));
    const rawState = pdfStructureStringValue(get('State'));
    const {state,invalidState} = subtype==='Text' ? pdfReviewState(rawState,stateModel) : {state:rawState};
    if (invalidState || get('State')!=null && rawState===undefined) annotationSnapshot.invalidState=true;
    const appearanceCharacteristics = extractPdfAnnotationAppearanceCharacteristics(document, annotation.entries.MK);
    const appearance = popup ? undefined : extractAppearance(document, annotation.entries.AP);
    if (popup) {
        const parent = pdfStructureResolvedDict(document, annotation.entries.Parent);
        const inherited = (key: string) => pdfStructureResolvedValue(document, parent?.entries[key]) ?? get(key);
        annotationSnapshot.popupPresentation = omitUndefined({
            contents: pdfStructureStringValue(inherited('Contents')),
            title: pdfStructureStringValue(inherited('T')),
            color: pdfNumberArray(inherited('C')),
            modifiedAt: pdfStructureStringValue(inherited('M')),
            language: language ?? pdfStructureStringValue(pdfStructureResolvedValue(document, document.catalog.entries.Lang)),
        });
    }
    const specialized = snapshotPdfSpecialAnnotation(document,annotationValue,subtype,context.page);
    if (specialized) annotationSnapshot.specialized = specialized;
    if (subtype === 'Link' && annotation.entries.PA !== undefined) {
        const prior = pdfStructureActionSnapshot(document,annotation.entries.PA,namedDestinations);
        if (prior?.type === 'URI') annotationSnapshot.priorAction = prior;
    }
    if (annotation.entries.ExData) {
        const external=pdfMarkupData(document,annotation.entries.ExData);
        if (external) annotationSnapshot.externalData=external;
        const modelMarkup = external?.valid && pdfModelExternalMarkup(document,annotation.entries.ExData,context.page);
        if (modelMarkup) annotationSnapshot.modelMarkup = modelMarkup;
    }
    const fileAttachment = subtype === 'FileAttachment'
        ? extractPdfFileAttachmentAnnotation(document, annotation.entries.FS, annotationSnapshot.id)
        : undefined;
    if (rect) {
        annotationSnapshot.rect = pdfFixedPrintWatermark(rect,annotation,context.page,value=>document.resolve(value))?.pageRect ?? rect;
    }
    if (contents) {
        annotationSnapshot.contents = contents;
    }
    if (name) {
        annotationSnapshot.name = name;
    }
    annotationSnapshot.reviewDate = describePdfDate(modifiedAt ?? createdAt);
    if (modifiedAt) {
        annotationSnapshot.modifiedAt = modifiedAt;
    }
    if (createdAt) {
        annotationSnapshot.createdAt = createdAt;
    }
    if (title) {
        annotationSnapshot.title = title;
    }
    if (subject) {
        annotationSnapshot.subject = subject;
    }
    if (typeof flags === 'number') {
        annotationSnapshot.flags = flags;
        if ((flags & 1) !== 0 && !isStandardPdfAnnotationSubtype(subtype)) annotationSnapshot.screenVisible=false;
    }
    if (measurementScale) annotationSnapshot.measurementScale=measurementScale;
    if (flagNames) {
        annotationSnapshot.flagNames = flagNames;
    }
    if (color) {
        annotationSnapshot.color = color;
    }
    if (border) {
        annotationSnapshot.border = border;
    }
    if (borderDash) {
        annotationSnapshot.borderDash = borderDash;
    }
    if (borderStyle) {
        annotationSnapshot.borderStyle = borderStyle;
    }
    if (borderEffect) {
        annotationSnapshot.borderEffect = borderEffect;
    }
    if (typeof opacity === 'number') {
        annotationSnapshot.opacity = opacity;
    }
    if (typeof fillOpacity === 'number') annotationSnapshot.fillOpacity = fillOpacity;
    if (iconName) {
        annotationSnapshot.iconName = iconName;
    }
    if (caretSymbol) {
        annotationSnapshot.caretSymbol = caretSymbol;
    }
    if (typeof open === 'boolean') {
        annotationSnapshot.open = open;
    }
    if (appearanceState) {
        annotationSnapshot.appearanceState = appearanceState;
    }
    if (highlightingMode) {
        annotationSnapshot.highlightingMode = highlightingMode;
    }
    if (typeof structParent === 'number') {
        annotationSnapshot.structParent = structParent;
    }
    if (optionalContentRef) {
        annotationSnapshot.optionalContentRef = optionalContentRef;
    }
    if (language) {
        annotationSnapshot.language = language;
    }
    if (quadPoints) {
        annotationSnapshot.quadPoints = quadPoints;
    }
    if (overlayText) {
        annotationSnapshot.overlayText = overlayText;
    }
    if (typeof repeatOverlayText === 'boolean') {
        annotationSnapshot.repeatOverlayText = repeatOverlayText;
    }
    if (defaultAppearance) {
        annotationSnapshot.defaultAppearance = defaultAppearance;
    }
    if (defaultStyle) annotationSnapshot.defaultStyle = defaultStyle;
    if (callout) {
        annotationSnapshot.callout = callout;
        annotationSnapshot.calloutEnding = pdfNameValue(get('LE')) ?? 'None';
        const differences = pdfNumberArray(get('RD'));
        if (rect && differences?.length===4 && differences.every(value=>value>=0)) {
            const box = rect.map((value,index)=>value+(index<2 ? itemAt(differences,index) : -itemAt(differences,index)));
            if (isBox(box) && box[2]>box[0] && box[3]>box[1]) annotationSnapshot.calloutBox=box;
        }
    }
    if (padding) annotationSnapshot.padding = padding;
    if (intent) annotationSnapshot.intent = intent;
    if (richText) annotationSnapshot.richText = richText;
    if (typeof justification === 'number') {
        annotationSnapshot.justification = justification;
    }
    if (inkList?.length) {
        annotationSnapshot.inkList = inkList;
    }
    if (path) annotationSnapshot.path = path;
    if (linePoints) annotationSnapshot.linePoints = linePoints;
    if (subtype==='Line' && get('Cap')===true) {
        const offset=pdfNumberArray(get('CO'));
        annotationSnapshot.caption={position:pdfNameValue(get('CP'))??'Inline',offset:offset?.length===2?offset:[0,0]};
    }
    if (vertices) annotationSnapshot.vertices = vertices;
    if (lineEndings?.length === 2 && lineEndings.every((name): name is string => typeof name==='string' && name.length>0)) annotationSnapshot.lineEndings = lineEndings;
    if (measurement) annotationSnapshot.measurement = measurement;
    if (interiorColor) annotationSnapshot.interiorColor = interiorColor;
    if (isObject(destination) && typeof destination.valueType==='string') {
        annotationSnapshot.destination = { ...destination, valueType: destination.valueType };
    }
    if (action) {
        annotationSnapshot.action = action;
    }
    if (additionalActions) {
        annotationSnapshot.additionalActions = additionalActions;
    }
    if (parentRef) {
        annotationSnapshot.parentRef = parentRef;
    }
    if (popupRef) {
        annotationSnapshot.popupRef = popupRef;
    }
    if (inReplyToRef) {
        annotationSnapshot.inReplyToRef = inReplyToRef;
    }
    if (replyType) {
        annotationSnapshot.replyType = replyType;
    }
    if (state && !annotationSnapshot.invalidState) {
        annotationSnapshot.state = state;
    }
    if (stateModel) {
        annotationSnapshot.stateModel = stateModel;
    }
    if (appearanceCharacteristics) {
        annotationSnapshot.appearanceCharacteristics = appearanceCharacteristics;
    }
    if (appearance) {
        annotationSnapshot.appearance = appearance;
    }
    if (fileAttachment) {
        annotationSnapshot.fileAttachment = fileAttachment;
    }
    return annotationSnapshot;
}
export function extractPdfPageAnnotations(document: PdfDocumentModel, namedDestinations: import('./pdfDestinationStructure.js').PdfNamedDestinations): Map<number, PdfAnnotationSnapshot[]> {
    const annotationsByPage = new Map<number, PdfAnnotationSnapshot[]>();
    for (const page of document.getPages()) {
        const annotations = pdfStructureResolvedArray(document, page.dict.entries.Annots);
        const pageAnnotations: PdfAnnotationSnapshot[] = [];
        for (const annotationValue of annotations) {
            const annotationSnapshot = createPdfAnnotationSnapshot(document, annotationValue, {
                fallbackIdIndex: pageAnnotations.length + 1,
                pageNumber: page.pageNumber,
                pageRef: page.pageRef,
                page,
            }, namedDestinations);
            if (annotationSnapshot) {
                pageAnnotations.push(annotationSnapshot);
            }
        }
        if (pageAnnotations.length > 0) {
            annotationsByPage.set(page.pageNumber, pageAnnotations);
        }
    }
    return annotationsByPage;
}

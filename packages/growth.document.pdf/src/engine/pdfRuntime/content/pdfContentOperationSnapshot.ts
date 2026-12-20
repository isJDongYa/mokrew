// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/content/pdfContentOperationSnapshot.mjs
import { pdfBatesPropertyList } from '../document/pdfPaginationArtifact.js';
import { serializePdfOperand } from './pdfOperatorHelpers.js';
import { isPdfDict, isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';

function markedProperties(property, resourceDictionary, objects) {
    const named = isPdfName(property);
    const resources = named && resolvePdfValue(objects, resourceDictionary?.entries?.Properties);
    return named && isPdfDict(resources)
        ? resolvePdfValue(objects, resources.entries[property.value]) : property;
}

export function pdfMarkedContentLanguage(operands,resourceDictionary,objects) {
    const dictionary=markedProperties(operands[1],resourceDictionary,objects);
    const value=isPdfDict(dictionary) ? resolvePdfValue(objects,dictionary.entries.Lang) : undefined;
    return typeof value==='string' ? decodePdfTextString(value) : undefined;
}

function snapshotMarkedContent(operation, resourceDictionary, objects) {
    if (operation.category !== 'marked-content' || !isPdfName(operation.operands[0])) return undefined;
    const [tag, property] = operation.operands;
    const named = isPdfName(property);
    const dictionary=markedProperties(property,resourceDictionary,objects);
    const bates=tag.value==='Artifact' && operation.operator==='BDC' && pdfBatesPropertyList(dictionary,objects);
    const rawActualText=isPdfDict(dictionary) ? resolvePdfValue(objects,dictionary.entries.ActualText) : undefined;
    return {
        tag: tag.value,
        ...(bates?{bates}:{}),
        ...(typeof rawActualText==='string' ? { actualText: decodePdfTextString(rawActualText) } : {}),
        ...(named ? { propertyName: property.value } : {}),
        ...(isPdfDict(dictionary) ? {
            properties: Object.fromEntries(Object.entries(dictionary.entries)
                .map(([name, value]) => [name, serializePdfOperand(value)])),
        } : {}),
    };
}
export function createPdfContentOperationSnapshot(operation, scope, resourceDictionary, objects) {
    const markedContent = snapshotMarkedContent(operation, resourceDictionary, objects);
    return {
        operator: operation.operator,
        operands: operation.operands.map(serializePdfOperand),
        category: operation.category,
        supported: operation.supported,
        sourceSpan: { ...operation.sourceSpan },
        ...(operation.operandSources ? {operandSources:operation.operandSources} : {}),
        ...(operation.fragments ? {fragments:operation.fragments} : {}),
        ...(scope ? { scope } : {}),
        ...(markedContent ? { markedContent } : {}),
        ...(operation.operandError ? { operandError: operation.operandError } : {}),
        ...(operation.ignoredInCompatibility ? { ignoredInCompatibility: true } : {}),
        ...(operation.inlineImage ? {
            inlineImage: {
                dictionaryKeys: Object.keys(operation.inlineImage.dict.entries),
                dataLength: operation.inlineImage.data.length,
                spans: operation.inlineImage.spans,
            },
        } : {}),
    };
}

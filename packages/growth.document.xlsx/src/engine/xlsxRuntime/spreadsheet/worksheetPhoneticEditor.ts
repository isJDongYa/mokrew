// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/worksheetPhoneticEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { validateXlsxPhoneticProperties, } from './richText.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
export function applyXlsxWorksheetPhoneticPropertiesEdit(entries, edit) {
    validateEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet') {
        throw new Error(`XLSX ${sheet.kind} does not expose worksheet phonetic properties: ${sheet.name}`);
    }
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const source = readArchiveText(entries, sheet.partPath);
    const document = parseOoxmlXml(source, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const existing = childOoxmlElements(root, inspection.profile.spreadsheetml, 'phoneticPr');
    if (existing.length > 1)
        throw new Error('Duplicate XLSX worksheet phoneticPr element');
    if (existing[0])
        root.children.splice(root.children.indexOf(existing[0]), 1);
    if (edit.properties) {
        const attributes = [
            { name: ooxmlName('', 'fontId', ''), value: String(edit.properties.fontId) },
            ...(edit.properties.type === undefined
                ? []
                : [{ name: ooxmlName('', 'type', ''), value: edit.properties.type }]),
            ...(edit.properties.alignment === undefined
                ? []
                : [{ name: ooxmlName('', 'alignment', ''), value: edit.properties.alignment }]),
        ];
        const element = ooxmlElement(ooxmlName(root.name.prefix, 'phoneticPr', inspection.profile.spreadsheetml), attributes);
        const desiredOrder = xlsxWorksheetChildOrder('phoneticPr');
        const insertionIndex = root.children.findIndex((node) => node.kind === 'element'
            && node.name.namespaceUri === inspection.profile.spreadsheetml
            && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desiredOrder);
        root.children.splice(insertionIndex >= 0 ? insertionIndex : root.children.length, 0, element);
    }
    const serialized = serializeOoxmlXml(document);
    if (serialized === source)
        return Object.freeze([]);
    writeArchiveText(entries, sheet.partPath, serialized);
    return Object.freeze([sheet.partPath]);
}
function validateEdit(edit) {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.properties !== null)
        validateXlsxPhoneticProperties(edit.properties);
}

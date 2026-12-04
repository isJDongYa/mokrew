// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/conformanceEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { parseOoxmlXml, serializeOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';

const STRICT_DOCUMENT_RELATIONSHIPS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const TRANSITIONAL_DOCUMENT_RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const STRICT_TO_TRANSITIONAL_NAMESPACES = new Map([
    ['http://purl.oclc.org/ooxml/drawingml/chart', 'http://schemas.openxmlformats.org/drawingml/2006/chart'],
    ['http://purl.oclc.org/ooxml/drawingml/chartDrawing', 'http://schemas.openxmlformats.org/drawingml/2006/chartDrawing'],
    ['http://purl.oclc.org/ooxml/drawingml/diagram', 'http://schemas.openxmlformats.org/drawingml/2006/diagram'],
    ['http://purl.oclc.org/ooxml/drawingml/lockedCanvas', 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas'],
    ['http://purl.oclc.org/ooxml/drawingml/main', 'http://schemas.openxmlformats.org/drawingml/2006/main'],
    ['http://purl.oclc.org/ooxml/drawingml/picture', 'http://schemas.openxmlformats.org/drawingml/2006/picture'],
    ['http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing', 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'],
    ['http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'],
    ['http://purl.oclc.org/ooxml/presentationml/main', 'http://schemas.openxmlformats.org/presentationml/2006/main'],
    ['http://purl.oclc.org/ooxml/officeDocument/characteristics', 'http://schemas.openxmlformats.org/officeDocument/2006/characteristics'],
    ['http://purl.oclc.org/ooxml/officeDocument/bibliography', 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography'],
    ['http://purl.oclc.org/ooxml/officeDocument/sharedTypes', 'http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes'],
    ['http://purl.oclc.org/ooxml/officeDocument/customXml', 'http://schemas.openxmlformats.org/officeDocument/2006/customXml'],
    ['http://purl.oclc.org/ooxml/schemaLibrary/main', 'http://schemas.openxmlformats.org/schemaLibrary/2006/main'],
    ['http://purl.oclc.org/ooxml/officeDocument/customProperties', 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties'],
    ['http://purl.oclc.org/ooxml/officeDocument/extendedProperties', 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'],
    ['http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes', 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'],
    ['http://purl.oclc.org/ooxml/officeDocument/math', 'http://schemas.openxmlformats.org/officeDocument/2006/math'],
    [STRICT_DOCUMENT_RELATIONSHIPS, TRANSITIONAL_DOCUMENT_RELATIONSHIPS],
    ['http://purl.oclc.org/ooxml/spreadsheetml/main', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'],
    ['http://purl.oclc.org/ooxml/wordprocessingml/main', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'],
]);

export function convertXlsxConformance(entries, targetConformance) {
    if (targetConformance !== 'strict' && targetConformance !== 'transitional') {
        throw new TypeError(`XLSX conformance must be strict or transitional: ${targetConformance}`);
    }
    const sourceConformance = inspectXlsxPackage(entries).profile.conformance;
    if (sourceConformance === targetConformance)
        return Object.freeze({ changed: false, changedParts: Object.freeze([]) });
    if (targetConformance === 'strict') {
        throw new Error('Transitional to Strict XLSX migration is not supported until every migration feature has a proved semantic conversion');
    }
    const changedParts = [];
    for (const partPath of [...entries.keys()].sort()) {
        if (!isXmlPart(partPath))
            continue;
        const source = readArchiveText(entries, partPath);
        const document = parseOoxmlXml(source, partPath);
        let changed = false;
        visitOoxmlElements(document, (element) => {
            changed = rewriteNamespaceName(element.name) || changed;
            for (const attribute of element.attributes) {
                changed = rewriteNamespaceName(attribute.name) || changed;
                const namespaceValue = STRICT_TO_TRANSITIONAL_NAMESPACES.get(attribute.value);
                if (namespaceValue) {
                    attribute.value = namespaceValue;
                    changed = true;
                }
                else if (attribute.value.startsWith(`${STRICT_DOCUMENT_RELATIONSHIPS}/`)) {
                    attribute.value = `${TRANSITIONAL_DOCUMENT_RELATIONSHIPS}${attribute.value.slice(STRICT_DOCUMENT_RELATIONSHIPS.length)}`;
                    changed = true;
                }
            }
        });
        if (!changed)
            continue;
        writeArchiveText(entries, partPath, serializeOoxmlXml(document));
        changedParts.push(partPath);
    }
    const converted = inspectXlsxPackage(entries).profile.conformance;
    if (converted !== targetConformance) {
        throw new Error(`XLSX conformance conversion failed: expected ${targetConformance}, found ${converted}`);
    }
    return Object.freeze({
        changed: changedParts.length > 0,
        changedParts: Object.freeze(changedParts),
    });
}

function isXmlPart(partPath) {
    return partPath === '[Content_Types].xml' || partPath.endsWith('.xml') || partPath.endsWith('.rels');
}

function rewriteNamespaceName(name) {
    const namespaceUri = STRICT_TO_TRANSITIONAL_NAMESPACES.get(name.namespaceUri);
    if (!namespaceUri)
        return false;
    name.namespaceUri = namespaceUri;
    return true;
}

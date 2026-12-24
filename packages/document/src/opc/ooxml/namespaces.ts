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
export const OOXML_NAMESPACE = Object.freeze({
    xml: 'http://www.w3.org/XML/1998/namespace',
    xmlns: 'http://www.w3.org/2000/xmlns/',
    contentTypes: 'http://schemas.openxmlformats.org/package/2006/content-types',
    relationships: 'http://schemas.openxmlformats.org/package/2006/relationships',
    coreProperties: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
    extendedProperties: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    customProperties: 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
    relationshipAttributes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    strictRelationshipAttributes: 'http://purl.oclc.org/ooxml/officeDocument/relationships',
    markupCompatibility: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    wordprocessingml: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    strictWordprocessingml: 'http://purl.oclc.org/ooxml/wordprocessingml/main',
    spreadsheetml: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    strictSpreadsheetml: 'http://purl.oclc.org/ooxml/spreadsheetml/main',
    presentationml: 'http://schemas.openxmlformats.org/presentationml/2006/main',
    strictPresentationml: 'http://purl.oclc.org/ooxml/presentationml/main',
    spreadsheetNumberFormat16: 'http://schemas.microsoft.com/office/spreadsheetml/2015/02/main',
    spreadsheetMisleadingFormat: 'http://schemas.microsoft.com/office/spreadsheetml/2018/08/main',
    spreadsheet2010AdditionalCharacteristics: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac',
    spreadsheet2010DataValidation: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
    spreadsheet2012DataValidationList: 'http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac',
    spreadsheetRevision2014: 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
    spreadsheetRevision2015: 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2',
    excel2006Main: 'http://schemas.microsoft.com/office/excel/2006/main',
    powerpoint2010: 'http://schemas.microsoft.com/office/powerpoint/2010/main',
    powerpoint2012: 'http://schemas.microsoft.com/office/powerpoint/2012/main',
    powerpoint2015: 'http://schemas.microsoft.com/office/powerpoint/2015/main',
    powerpoint2015Morph: 'http://schemas.microsoft.com/office/powerpoint/2015/09/main',
    powerpoint2017MediaTracks: 'http://schemas.microsoft.com/office/powerpoint/2017/3/main',
    powerpoint2015Revision: 'http://schemas.microsoft.com/office/powerpoint/2015/10/main',
    powerpoint2013Command: 'http://schemas.microsoft.com/office/powerpoint/2013/main/command',
    drawing2010: 'http://schemas.microsoft.com/office/drawing/2010/main',
    drawingLegacyCompatibility: 'http://schemas.openxmlformats.org/drawingml/2006/compatibility',
    drawingSvg: 'http://schemas.microsoft.com/office/drawing/2016/SVG/main',
    drawingDecorative: 'http://schemas.microsoft.com/office/drawing/2017/decorative',
    drawing2013Command: 'http://schemas.microsoft.com/office/drawing/2013/main/command',
    powerpoint2018Comments: 'http://schemas.microsoft.com/office/powerpoint/2018/8/main',
    powerpoint2022Reactions: 'http://schemas.microsoft.com/office/powerpoint/2022/03/main',
    officeExtensionList2019: 'http://schemas.microsoft.com/office/2019/extlst',
    drawingml: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    strictDrawingml: 'http://purl.oclc.org/ooxml/drawingml/main',
    wordprocessingDrawing: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    strictWordprocessingDrawing: 'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing',
    wordprocessingShape: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    wordprocessingCanvas: 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
    picture: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    strictPicture: 'http://purl.oclc.org/ooxml/drawingml/picture',
    chart: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    strictChart: 'http://purl.oclc.org/ooxml/drawingml/chart',
    chartDrawing: 'http://schemas.openxmlformats.org/drawingml/2006/chartDrawing',
    strictChartDrawing: 'http://purl.oclc.org/ooxml/drawingml/chartDrawing',
    diagram: 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
    strictDiagram: 'http://purl.oclc.org/ooxml/drawingml/diagram',
    spreadsheetDrawing: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
    strictSpreadsheetDrawing: 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing',
    lockedCanvas: 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas',
    strictLockedCanvas: 'http://purl.oclc.org/ooxml/drawingml/lockedCanvas',
    wordprocessingGroup: 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
    math: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    strictMath: 'http://purl.oclc.org/ooxml/officeDocument/math',
    vml: 'urn:schemas-microsoft-com:vml',
    officeVml: 'urn:schemas-microsoft-com:office:office',
    wordVml: 'urn:schemas-microsoft-com:office:word',
    word2010Drawing: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
    word2010: 'http://schemas.microsoft.com/office/word/2010/wordml',
    word2012: 'http://schemas.microsoft.com/office/word/2012/wordml',
    word2015Symex: 'http://schemas.microsoft.com/office/word/2015/wordml/symex',
    word2016Cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
    word2016Se: 'http://schemas.microsoft.com/office/word/2015/wordml/symex',
    word2018: 'http://schemas.microsoft.com/office/word/2018/wordml',
    word2018Cid: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
    documentTasks: 'http://schemas.microsoft.com/office/tasks/2019/documenttasks',
    word2020OEmbed: 'http://schemas.microsoft.com/office/word/2020/wordml/oembed',
    word2020SdtDataHash: 'http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash',
    word2023: 'http://schemas.microsoft.com/office/word/2023/wordml/word16du',
    word2024SdtFormatLock: 'http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock',
    word2026CommentEntityInfo: 'http://schemas.microsoft.com/office/word/2026/wordml/cei',
    mokrewWordIdentifiers: 'urn:mokrew:word-identifiers:2026',
});
const packageNamespaces = new Set<string>([
    OOXML_NAMESPACE.contentTypes,
    OOXML_NAMESPACE.relationships,
    OOXML_NAMESPACE.coreProperties,
    OOXML_NAMESPACE.extendedProperties,
    OOXML_NAMESPACE.customProperties,
    OOXML_NAMESPACE.relationshipAttributes,
    OOXML_NAMESPACE.strictRelationshipAttributes,
]);
const wordNamespaces = new Set<string>([
    OOXML_NAMESPACE.wordprocessingml,
    OOXML_NAMESPACE.strictWordprocessingml,
]);
const spreadsheetNamespaces = new Set<string>([
    OOXML_NAMESPACE.spreadsheetml,
    OOXML_NAMESPACE.strictSpreadsheetml,
]);
const presentationNamespaces = new Set<string>([
    OOXML_NAMESPACE.presentationml,
    OOXML_NAMESPACE.strictPresentationml,
]);
const drawingNamespaces = new Set<string>([
    OOXML_NAMESPACE.drawingml,
    OOXML_NAMESPACE.strictDrawingml,
    OOXML_NAMESPACE.wordprocessingDrawing,
    OOXML_NAMESPACE.strictWordprocessingDrawing,
    OOXML_NAMESPACE.wordprocessingShape,
    OOXML_NAMESPACE.wordprocessingCanvas,
    OOXML_NAMESPACE.picture,
    OOXML_NAMESPACE.strictPicture,
    OOXML_NAMESPACE.chart,
    OOXML_NAMESPACE.strictChart,
    OOXML_NAMESPACE.chartDrawing,
    OOXML_NAMESPACE.diagram,
    OOXML_NAMESPACE.spreadsheetDrawing,
    OOXML_NAMESPACE.lockedCanvas,
]);
const presentationExtensionNamespaces = new Set<string>([
    OOXML_NAMESPACE.powerpoint2010,
    OOXML_NAMESPACE.powerpoint2012,
    OOXML_NAMESPACE.powerpoint2015,
    OOXML_NAMESPACE.powerpoint2015Morph,
    OOXML_NAMESPACE.powerpoint2017MediaTracks,
    OOXML_NAMESPACE.powerpoint2015Revision,
    OOXML_NAMESPACE.powerpoint2013Command,
    OOXML_NAMESPACE.drawing2010,
    OOXML_NAMESPACE.drawingSvg,
    OOXML_NAMESPACE.drawingDecorative,
    OOXML_NAMESPACE.drawing2013Command,
    OOXML_NAMESPACE.powerpoint2018Comments,
    OOXML_NAMESPACE.powerpoint2022Reactions,
    OOXML_NAMESPACE.officeExtensionList2019,
]);
const wordExtensionNamespaces = new Set<string>([
    OOXML_NAMESPACE.word2010,
    OOXML_NAMESPACE.word2012,
    OOXML_NAMESPACE.word2015Symex,
    OOXML_NAMESPACE.word2016Cid,
    OOXML_NAMESPACE.word2016Se,
    OOXML_NAMESPACE.word2018,
    OOXML_NAMESPACE.word2018Cid,
    OOXML_NAMESPACE.word2020OEmbed,
    OOXML_NAMESPACE.word2020SdtDataHash,
    OOXML_NAMESPACE.word2023,
    OOXML_NAMESPACE.word2024SdtFormatLock,
    OOXML_NAMESPACE.word2026CommentEntityInfo,
    OOXML_NAMESPACE.documentTasks,
]);
export const SUPPORTED_DOCX_NAMESPACES = new Set<string>([
    OOXML_NAMESPACE.word2010Drawing,
    OOXML_NAMESPACE.strictLockedCanvas,
    OOXML_NAMESPACE.wordprocessingGroup,
    ...packageNamespaces,
    ...wordNamespaces,
    ...drawingNamespaces,
    ...wordExtensionNamespaces,
    OOXML_NAMESPACE.markupCompatibility,
    OOXML_NAMESPACE.math,
    OOXML_NAMESPACE.strictMath,
    OOXML_NAMESPACE.vml,
    OOXML_NAMESPACE.officeVml,
    OOXML_NAMESPACE.wordVml,
    OOXML_NAMESPACE.xml,
    OOXML_NAMESPACE.xmlns,
    OOXML_NAMESPACE.mokrewWordIdentifiers,
]);
const strictSheetDrawingNamespaces = new Set<string>([
    OOXML_NAMESPACE.strictChartDrawing,
    OOXML_NAMESPACE.strictDiagram,
    OOXML_NAMESPACE.strictSpreadsheetDrawing,
]);
export const SUPPORTED_XLSX_NAMESPACES = new Set<string>([
    ...strictSheetDrawingNamespaces,
    OOXML_NAMESPACE.strictLockedCanvas,
    ...packageNamespaces,
    ...spreadsheetNamespaces,
    ...drawingNamespaces,
    OOXML_NAMESPACE.markupCompatibility,
    OOXML_NAMESPACE.vml,
    OOXML_NAMESPACE.officeVml,
    OOXML_NAMESPACE.xml,
    OOXML_NAMESPACE.xmlns,
    OOXML_NAMESPACE.spreadsheetNumberFormat16,
    OOXML_NAMESPACE.spreadsheetMisleadingFormat,
    OOXML_NAMESPACE.spreadsheet2010AdditionalCharacteristics,
    OOXML_NAMESPACE.spreadsheet2010DataValidation,
    OOXML_NAMESPACE.spreadsheet2012DataValidationList,
    OOXML_NAMESPACE.spreadsheetRevision2014,
    OOXML_NAMESPACE.spreadsheetRevision2015,
    OOXML_NAMESPACE.excel2006Main,
]);
export const SUPPORTED_PPTX_NAMESPACES = new Set<string>([
    ...packageNamespaces,
    ...presentationNamespaces,
    ...drawingNamespaces,
    ...presentationExtensionNamespaces,
    OOXML_NAMESPACE.markupCompatibility,
    OOXML_NAMESPACE.math,
    OOXML_NAMESPACE.strictMath,
    OOXML_NAMESPACE.drawingLegacyCompatibility,
    OOXML_NAMESPACE.vml,
    OOXML_NAMESPACE.officeVml,
    OOXML_NAMESPACE.xml,
    OOXML_NAMESPACE.xmlns,
]);
export function classifyOoxmlName(name: {namespaceUri:string; localName:string}) {
    const namespaceUri = name.namespaceUri;
    let family: 'package' | 'markup-compatibility' | 'wordprocessingml'
        | 'spreadsheetml' | 'presentationml' | 'drawingml'
        | 'mathml' | 'vml' | 'microsoft-word-extension'
        | 'microsoft-presentation-extension' | 'microsoft-office-extension' | 'xml'
        | 'application-extension';
    let standardDefined = true;
    if (packageNamespaces.has(namespaceUri))
        family = 'package';
    else if (namespaceUri === OOXML_NAMESPACE.markupCompatibility)
        family = 'markup-compatibility';
    else if (wordNamespaces.has(namespaceUri))
        family = 'wordprocessingml';
    else if (spreadsheetNamespaces.has(namespaceUri))
        family = 'spreadsheetml';
    else if (presentationNamespaces.has(namespaceUri))
        family = 'presentationml';
    else if (drawingNamespaces.has(namespaceUri) || strictSheetDrawingNamespaces.has(namespaceUri) || namespaceUri === OOXML_NAMESPACE.strictLockedCanvas)
        family = 'drawingml';
    else if (namespaceUri === OOXML_NAMESPACE.math || namespaceUri === OOXML_NAMESPACE.strictMath)
        family = 'mathml';
    else if (namespaceUri === OOXML_NAMESPACE.vml || namespaceUri === OOXML_NAMESPACE.officeVml || namespaceUri === OOXML_NAMESPACE.wordVml)
        family = 'vml';
    else if (wordExtensionNamespaces.has(namespaceUri))
        family = 'microsoft-word-extension';
    else if (presentationExtensionNamespaces.has(namespaceUri))
        family = 'microsoft-presentation-extension';
    else if (namespaceUri.startsWith('http://schemas.microsoft.com/office/'))
        family = 'microsoft-office-extension';
    else if (namespaceUri === OOXML_NAMESPACE.xml || namespaceUri === OOXML_NAMESPACE.xmlns)
        family = 'xml';
    else {
        family = 'application-extension';
        standardDefined = false;
    }
    return Object.freeze({ family, standardDefined, namespaceUri, localName: name.localName });
}

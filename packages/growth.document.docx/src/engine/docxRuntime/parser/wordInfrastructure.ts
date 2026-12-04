// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/preview/wordInfrastructure.mjs
import { wordBoolean, wordHex } from './wordSchemaValues.js';
import { childOoxmlElements, } from '@mokrew/document/opc/ooxml/index';
const DOCUMENT_SETTING_FLAGS = new Map([
    ['removePersonalInformation', 'removePersonalInformation'],
    ['removeDateAndTime', 'removeDateAndTime'],
    ['doNotDisplayPageBoundaries', 'doNotDisplayPageBoundaries'],
    ['displayBackgroundShape', 'displayBackgroundShape'],
    ['printPostScriptOverText', 'printPostScriptOverText'],
    ['printFractionalCharacterWidth', 'printFractionalCharacterWidth'],
    ['printFormsData', 'printFormsData'],
    ['printTwoOnOne', 'printTwoOnOne'],
    ['bookFoldPrinting', 'bookFoldPrinting'],
    ['bookFoldRevPrinting', 'bookFoldRevPrinting'],
    ['embedTrueTypeFonts', 'embedTrueTypeFonts'],
    ['embedSystemFonts', 'embedSystemFonts'],
    ['saveSubsetFonts', 'saveSubsetFonts'],
    ['saveFormsData', 'saveFormsData'],
    ['mirrorMargins', 'mirrorMargins'],
    ['autoHyphenation', 'autoHyphenation'],
    ['doNotHyphenateCaps', 'doNotHyphenateCaps'],
    ['alignBordersAndEdges', 'alignBordersAndEdges'],
    ['bordersDoNotSurroundHeader', 'bordersDoNotSurroundHeader'],
    ['bordersDoNotSurroundFooter', 'bordersDoNotSurroundFooter'],
    ['gutterAtTop', 'gutterAtTop'],
    ['hideSpellingErrors', 'hideSpellingErrors'],
    ['hideGrammaticalErrors', 'hideGrammaticalErrors'],
    ['formsDesign', 'formsDesign'],
    ['strictFirstAndLastChars', 'strictFirstAndLastChars'],
    ['linkStyles', 'linkStyles'],
    ['trackRevisions', 'trackChanges'],
    ['doNotTrackMoves', 'doNotTrackMoves'],
    ['doNotTrackFormatting', 'doNotTrackFormatting'],
    ['autoFormatOverride', 'autoFormatOverride'],
    ['doNotIncludeSubdocsInStats', 'doNotIncludeSubdocsInStats'],
    ['doNotAutoCompressPictures', 'doNotAutoCompressPictures'],
    ['forceUpgrade', 'forceUpgrade'],
    ['updateFields', 'updateFields'],
    ['evenAndOddHeaders', 'evenAndOddHeaders'],
]);
const DOCUMENT_SETTING_VALUES = new Map([
    ['defaultTabStop', 'defaultTabStop'],
    ['bookFoldPrintingSheets', 'bookFoldPrintingSheets'],
    ['hyphenationZone', 'hyphenationZone'],
    ['consecutiveHyphenLimit', 'consecutiveHyphenLimit'],
    ['decimalSymbol', 'decimalSymbol'],
    ['listSeparator', 'listSeparator'],
    ['characterSpacingControl', 'characterSpacingControl'],
    ['documentType', 'documentType'],
    ['stylePaneFormatFilter', 'stylePaneFormatFilter'],
    ['stylePaneSortMethod', 'stylePaneSortMethod'],
]);
const WEB_SETTING_FLAGS = new Map([
    ['optimizeForBrowser', 'optimizeForBrowser'],
    ['allowPNG', 'allowPng'],
    ['relyOnVML', 'relyOnVml'],
    ['doNotRelyOnCSS', 'doNotRelyOnCss'],
    ['doNotSaveAsSingleFile', 'doNotSaveAsSingleFile'],
    ['doNotOrganizeInFolder', 'doNotOrganizeInFolder'],
    ['doNotUseLongFileNames', 'doNotUseLongFileNames'],
    ['saveSmartTagsAsXml', 'saveSmartTagsAsXml'],
    ['saveInvalidXml', 'saveInvalidXml'],
]);
const legacyCompatibilityFlags = new Set(['noLeading', 'usePrinterMetrics', 'lineWrapLikeWord6', 'doNotWrapTextWithPunct',
    'doNotUseEastAsianBreakRules', 'useWord97LineBreakRules', 'applyBreakingRules', 'adjustLineHeightInTable', 'spacingInWholePoints']);
const sourceViews = new Set(['none', 'print', 'outline', 'masterPages', 'normal', 'web']);
const wordCompatibilityUri = 'http://schemas.microsoft.com/office/word';
export function wordInfrastructureAst(element) {
    return {
        kind: 'element',
        name: element.name.localName,
        namespaceUri: element.name.namespaceUri,
        attributes: element.attributes.map((attribute) => ({
            name: attribute.name.localName,
            namespaceUri: attribute.name.namespaceUri,
            value: attribute.value,
        })),
        children: element.children.flatMap((child) => {
            if (child.kind === 'element')
                return [wordInfrastructureAst(child)];
            if (child.kind === 'text' || child.kind === 'cdata')
                return [{ kind: 'text', text: child.value }];
            return [];
        }),
    };
}
export function parseWordDocumentSettings(partPath, root, relationships, pkg, addResource) {
    const flags = {};
    const values = {};
    for (const child of childOoxmlElements(root)) {
        const flag = DOCUMENT_SETTING_FLAGS.get(child.name.localName);
        if (flag)
            flags[flag] = toggle(child);
        const valueName = DOCUMENT_SETTING_VALUES.get(child.name.localName);
        const value = valueAttribute(child);
        if (valueName && value !== undefined)
            values[valueName] = numericOrText(value);
    }
    const viewMode = valueAttribute(directChild(root, 'view'));
    const zoom = directChild(root, 'zoom');
    const protection = directChild(root, 'documentProtection');
    const writeProtection = directChild(root, 'writeProtection');
    const mailMerge = directChild(root, 'mailMerge');
    const template = referenceTo(directChild(root, 'attachedTemplate'), relationships, '/attachedTemplate');
    const transformElement = directChild(root, 'saveThroughXslt');
    const transform = referenceTo(transformElement, relationships, '/transform');
    const colors = directChild(root, 'clrSchemeMapping');
    const compat = infrastructureChildren(directChild(root, 'compat'));
    const compatibility = compat.filter(({ name }) => name.localName === 'compatSetting').flatMap(element => {
        const name = localAttribute(element, 'name');
        const uri = localAttribute(element, 'uri');
        const value = localAttribute(element, 'val');
        return name && uri && value !== undefined ? [{ name, uri, value }] : [];
    });
    const mode = compatibility.findLast(item => item.name === 'compatibilityMode' && item.uri === wordCompatibilityUri)?.value;
    const lineBreaking = Object.fromEntries(['noLineBreaksBefore', 'noLineBreaksAfter'].flatMap(name => {
        const rule = directChild(root, name);
        if (!rule) return [];
        const language = localAttribute(rule, 'lang');
        const characters = localAttribute(rule, 'val');
        return language && characters !== undefined ? [[name, { language, characters }]] : [];
    }));
    return {
        partPath,
        ast: wordInfrastructureAst(root),
        view: {
            ...optional('mode', sourceViews.has(viewMode) ? viewMode : undefined),
            ...optional('zoomType', valueAttribute(zoom)),
            ...optional('zoomPercent', numberAttribute(zoom, 'percent')),
        },
        flags,
        values,
        legacyCompatibility: Object.fromEntries(compat.filter(node => legacyCompatibilityFlags.has(node.name.localName)).map(node => [node.name.localName, toggle(node)])),
        ...(mode !== undefined ? { compatibilityMode: mode } : {}),
        ...(Object.keys(lineBreaking).length ? { lineBreaking } : {}),
        ...(template ? { template } : {}),
        ...(transform ? { saveTransform: { ...transform, ...optional('solutionId', localAttribute(transformElement, 'solutionID')),
            ...(transform.targetMode === 'Internal' && pkg.hasPart(transform.target) ? { resourceId: addResource(transform.target) } : {}),
        } } : {}),
        ...(colors ? { colorSchemeMapping: Object.fromEntries(colors.attributes.filter(attribute => attribute.name.namespaceUri === colors.name.namespaceUri)
            .map(attribute => [attribute.name.localName, attribute.value])) } : {}),
        ...(protection ? { documentProtection: {
                ...optional('edit', localAttribute(protection, 'edit')),
                enforcement: attributeToggle(protection, 'enforcement'),
                formatting: attributeToggle(protection, 'formatting'),
                ...passwordHints(protection),
            } } : {}),
        ...(writeProtection ? { writeProtection: {
                recommended: attributeToggle(writeProtection, 'recommended', false),
                ...passwordHints(writeProtection),
            } } : {}),
        documentVariables: infrastructureChildren(directChild(root, 'docVars'))
            .filter(({ name }) => name.localName === 'docVar')
            .flatMap((element) => {
            const name = localAttribute(element, 'name');
            const value = localAttribute(element, 'val');
            return name !== undefined && value !== undefined ? [{ name, value }] : [];
        }),
        compatibility,
        ...(mailMerge ? { mailMerge: parseMailMerge(mailMerge, relationships, pkg, addResource) } : {}),
    };
}

const passwordHintAttributes = ['cryptProviderType', 'cryptAlgorithmClass', 'cryptAlgorithmType', 'cryptProvider',
    'algIdExt', 'algIdExtSource', 'cryptProviderTypeExt', 'cryptProviderTypeExtSource', 'hash', 'salt',
    'algorithmName', 'hashValue', 'saltValue'];
function passwordHints(protection) {
    return Object.assign(Object.fromEntries(passwordHintAttributes.flatMap(name => {
        const value = localAttribute(protection, name);
        return value === undefined ? [] : [[name, value]];
    })), ...['cryptAlgorithmSid', 'cryptSpinCount', 'spinCount'].map(name => optional(name, numberAttribute(protection, name))));
}

function referenceTo(element, relationships, type) {
    const id = element?.attributes.find(attribute => attribute.name.localName === 'id')?.value;
    const reference = id && relationships.get(id);
    if (!reference?.type.endsWith(type)) return undefined;
    return { id, type: reference.type, target: reference.target, targetMode: reference.targetMode };
}

export function parseWordNoteNumbering(root) {
    const numbering = {};
    for (const type of ['footnote', 'endnote']) {
        const note = directChild(root, type + 'Pr');
        if (!note) continue;
        const format = directChild(note, 'numFmt');
        const start = valueAttribute(directChild(note, 'numStart'));
        numbering[type] = {
            ...optional('restart', valueAttribute(directChild(note, 'numRestart'))),
            ...optional('start', start !== undefined && /^\d+$/u.test(start) ? Number(start) : undefined),
            ...optional('format', valueAttribute(format)),
            ...optional('customFormat', localAttribute(format, 'format')),
            ...optional('position', valueAttribute(directChild(note, 'pos'))),
        };
    }
    return Object.keys(numbering).length ? numbering : undefined;
}
function parseMailMerge(root, relationships, pkg, addResource) {
    const dataSource = relatedResource(directChild(root, 'dataSource'), relationships, pkg, addResource);
    const headerSource = relatedResource(directChild(root, 'headerSource'), relationships, pkg, addResource);
    const odso = directChild(root, 'odso');
    return {
        ...optional('mainDocumentType', childValue(root, 'mainDocumentType')),
        ...optional('dataType', childValue(root, 'dataType')),
        ...optional('destination', childValue(root, 'destination')),
        linkToQuery: toggle(directChild(root, 'linkToQuery')),
        viewMergedData: toggle(directChild(root, 'viewMergedData')),
        ...optional('activeRecord', childNumber(root, 'activeRecord')),
        ...optional('checkErrors', childNumber(root, 'checkErrors')),
        ...optional('connectionString', childValue(root, 'connectString')),
        ...optional('query', childValue(root, 'query')),
        ...relatedProperties('dataSource', dataSource),
        ...relatedProperties('headerSource', headerSource),
        ...optional('addressFieldName', childValue(root, 'addressFieldName')),
        mailAsAttachment: toggle(directChild(root, 'mailAsAttachment')),
        ...optional('mailSubject', childValue(root, 'mailSubject')),
        doNotSuppressBlankLines: toggle(directChild(root, 'doNotSuppressBlankLines')),
        ...(odso ? { odso: parseMailMergeOdso(odso, relationships, pkg, addResource) } : {}),
    };
}
function parseMailMergeOdso(root, relationships, pkg, addResource) {
    const source = relatedResource(directChild(root, 'src'), relationships, pkg, addResource);
    const recipient = relatedResource(directChild(root, 'recipientData'), relationships, pkg, addResource);
    return {
        ...optional('udl', childValue(root, 'udl')),
        ...optional('table', childValue(root, 'table')),
        ...relatedProperties('source', source),
        ...optional('columnDelimiter', childNumber(root, 'colDelim')),
        ...optional('type', childValue(root, 'type')),
        firstRowHeader: toggle(directChild(root, 'fHdr')),
        ...relatedProperties('recipientData', recipient),
        fieldMappings: childOoxmlElements(root).filter(({ name }) => name.localName === 'fieldMapData').map((field) => ({
            ...optional('type', childValue(field, 'type')),
            ...optional('name', childValue(field, 'name')),
            ...optional('mappedName', childValue(field, 'mappedName')),
            ...optional('column', childNumber(field, 'column')),
            dynamicAddress: toggle(directChild(field, 'dynamicAddress')),
        })),
    };
}
export function parseWordWebSettings(partPath, root) {
    const flags = {};
    for (const child of childOoxmlElements(root)) {
        const name = WEB_SETTING_FLAGS.get(child.name.localName);
        if (name)
            flags[name] = toggle(child);
    }
    return {
        partPath,
        ast: wordInfrastructureAst(root),
        flags,
        values: {
            ...optional('pixelsPerInch', childNumber(root, 'pixelsPerInch')),
            ...optional('targetScreenSize', childValue(root, 'targetScreenSz')),
        },
    };
}
export function parseWordFontTable(root, relationships, pkg, addResource) {
    return childOoxmlElements(root).filter(({ name }) => name.localName === 'font').flatMap((font) => {
        const name = localAttribute(font, 'name');
        if (!name)
            return [];
        const signature = directChild(font, 'sig');
        const characterSet = directChild(font, 'charset');
        const embeddingNames = new Map([
            ['embedRegular', 'regular'], ['embedBold', 'bold'], ['embedItalic', 'italic'], ['embedBoldItalic', 'boldItalic'],
        ]);
        const embeddings = childOoxmlElements(font).flatMap((element) => {
            const style = embeddingNames.get(element.name.localName);
            const resource = style ? relatedResource(element, relationships, pkg, addResource) : undefined;
            return style && resource ? [{
                    style,
                    partPath: resource.partPath,
                    resourceId: resource.resourceId,
                    ...optional('fontKey', localAttribute(element, 'fontKey')),
                    subsetted: attributeToggle(element, 'subsetted', false),
                }] : [];
        });
        return [{
                name,
                ...optional('alternateName', childValue(font, 'altName')),
                ...optional('panose1', wordHex(childValue(font, 'panose1'), 10)),
                ...optional('charset', wordHex(valueAttribute(characterSet), 1)),
                ...optional('characterSet', localAttribute(characterSet, 'characterSet')),
                ...optional('family', childValue(font, 'family')),
                ...optional('pitch', childValue(font, 'pitch')),
                notTrueType: toggle(directChild(font, 'notTrueType')),
                ...(signature ? { signature: {
                        unicodeSubsets: ['usb0', 'usb1', 'usb2', 'usb3'].flatMap((key) => {
                            const value = wordHex(localAttribute(signature, key), 4);
                            return value ? [value] : [];
                        }),
                        codePageSubsets: ['csb0', 'csb1'].flatMap((key) => {
                            const value = wordHex(localAttribute(signature, key), 4);
                            return value ? [value] : [];
                        }),
                    } } : {}),
                embeddings,
            }];
    });
}
function directChild(parent, localName) {
    return parent && childOoxmlElements(parent).find(({ name }) => name.localName === localName);
}
function infrastructureChildren(parent) {
    return parent ? childOoxmlElements(parent) : [];
}
function childValue(parent, localName) {
    return valueAttribute(directChild(parent, localName));
}
function childNumber(parent, localName) {
    const value = childValue(parent, localName);
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed : undefined;
}
function valueAttribute(element) {
    return localAttribute(element, 'val');
}
function localAttribute(element, localName) {
    return element?.attributes.find(({ name }) => name.localName === localName)?.value;
}
function numberAttribute(element, localName) {
    const value = localAttribute(element, localName);
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed : undefined;
}
function toggle(element) {
    if (!element)
        return false;
    const value = valueAttribute(element);
    return value === undefined || wordBoolean(value, element.name.namespaceUri) === true;
}
function attributeToggle(element, localName, fallback = true) {
    const value = localAttribute(element, localName);
    return value === undefined ? fallback : wordBoolean(value, element.name.namespaceUri) ?? fallback;
}
function relatedResource(element, relationships, pkg, addResource) {
    const id = element?.attributes.find(({ name }) => name.localName === 'id')?.value;
    const relationship = id ? relationships.get(id) : undefined;
    if (!relationship || relationship.targetMode === 'External' || !pkg.hasPart(relationship.target))
        return undefined;
    return { partPath: relationship.target, resourceId: addResource(relationship.target) };
}
function relatedProperties(name, value) {
    return value ? { [`${name}PartPath`]: value.partPath, [`${name}ResourceId`]: value.resourceId } : {};
}
function numericOrText(value) {
    const number = Number(value);
    return value.trim() !== '' && Number.isFinite(number) ? number : value;
}
function optional(key, value) {
    return value === undefined ? {} : { [key]: value };
}

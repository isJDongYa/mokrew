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
import type {
  OfficePackage, OfficeWordDocumentSettings, OfficeWordFontDefinition, OfficeWordInfrastructureElement,
  OfficeWordInfrastructureNode, OfficeWordMailMerge, OfficeWordWebSettings, OoxmlXmlElement,
  Relationship,
} from '@mokrew/document/opc/ooxml/index';
import { wordOfficeSettings } from './wordOfficeFeatures.js';
import { wordMergeReferenceId, wordMergeRelationshipRole, wordRecipientBinding } from '../wordRecipientRules.js';
import { wordBoolean, wordHex } from './wordSchemaValues.js';
import { internalDocxTarget } from '../opc/internalTarget.js';
import { childOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';
const DOCUMENT_SETTING_FLAGS = new Map<string, string>([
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
    ['evenAndOddHeaders', 'evenAndOddHeaders'],
    ['saveInvalidXml', 'saveInvalidXml'],
    ['useXSLTWhenSaving', 'useXSLTWhenSaving'],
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
const DOCUMENT_SETTING_VALUES = new Map<string, string>([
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
const WEB_SETTING_FLAGS = new Map<string, string>([
    ['optimizeForBrowser', 'optimizeForBrowser'],
    ['allowPNG', 'allowPng'],
    ['relyOnVML', 'relyOnVml'],
    ['doNotRelyOnCSS', 'doNotRelyOnCss'],
    ['doNotSaveAsSingleFile', 'doNotSaveAsSingleFile'],
    ['doNotOrganizeInFolder', 'doNotOrganizeInFolder'],
    ['doNotUseLongFileNames', 'doNotUseLongFileNames'],
    ['saveSmartTagsAsXml', 'saveSmartTagsAsXml'],
]);
const sharedCompatibilityFlags = new Set(['spaceForUL', 'balanceSingleByteDoubleByteWidth', 'doNotLeaveBackslashAlone',
    'ulTrailSpace', 'doNotExpandShiftReturn', 'adjustLineHeightInTable', 'applyBreakingRules']);
const legacyCompatibilityFlags = new Set([...sharedCompatibilityFlags, 'useFELayout', 'noLeading', 'usePrinterMetrics', 'lineWrapLikeWord6', 'doNotWrapTextWithPunct',
    'doNotUseEastAsianBreakRules', 'useWord97LineBreakRules', 'spacingInWholePoints']);
const sourceViews = new Set(['none', 'print', 'outline', 'masterPages', 'normal', 'web']);
const wordCompatibilityUri = 'http://schemas.microsoft.com/office/word';
export function wordInfrastructureAst(element: OoxmlXmlElement): OfficeWordInfrastructureElement {
    return {
        kind: 'element',
        name: element.name.localName,
        namespaceUri: element.name.namespaceUri,
        attributes: element.attributes.map((attribute) => ({
            name: attribute.name.localName,
            namespaceUri: attribute.name.namespaceUri,
            value: attribute.value,
        })),
        children: element.children.flatMap<OfficeWordInfrastructureNode>((child) => {
            if (child.kind === 'element')
                return [wordInfrastructureAst(child)];
            if (child.kind === 'text' || child.kind === 'cdata')
                return [{ kind: 'text', text: child.value }];
            return [];
        }),
    };
}
export function parseWordDocumentSettings(partPath: string, root: OoxmlXmlElement, relationships: ReadonlyMap<string, Relationship>, pkg: OfficePackage): OfficeWordDocumentSettings & {compatibilityMode?:string} {
    const flags: Record<string, boolean> = {};
    const values: Record<string, string | number> = {};
    for (const child of infrastructureChildren(root)) {
        const flag = DOCUMENT_SETTING_FLAGS.get(child.name.localName);
        if (flag)
            flags[flag] = toggle(child);
        const valueName = DOCUMENT_SETTING_VALUES.get(child.name.localName);
        const value = valueAttribute(child);
        if (valueName && value !== undefined)
            // ST_StyleSort includes four-digit tokens in Transitional documents.
            values[valueName] = valueName === 'stylePaneSortMethod' ? value : numericOrText(value);
    }
    const viewMode = valueAttribute(directChild(root, 'view'));
    const zoom = directChild(root, 'zoom');
    const strict = root.name.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml;
    const compatibilityFlags = strict ? sharedCompatibilityFlags : legacyCompatibilityFlags;
    const proof = directChild(root, 'proofState');
    const revision = directChild(root, 'revisionView');
    const proofState = Object.fromEntries(['grammar','spelling'].flatMap(name => {
        const value = localAttribute(proof,name);
        return value==='clean' || value==='dirty' ? [[name,value]] : [];
    }));
    const revisionView = Object.fromEntries(['markup','comments','insDel','formatting','inkAnnotations'].flatMap(name => {
        const raw = localAttribute(revision,name);
        const value = raw===undefined ? undefined : wordBoolean(raw,root.name.namespaceUri);
        return value===undefined ? [] : [[name,value]];
    }));
    const zoomToken = localAttribute(zoom,'percent');
    const zoomValid = zoomToken!==undefined && (/^-?[0-9]+(?:[.][0-9]+)?%$/u.test(zoomToken)
        || (!strict && /^[+-]?[0-9]+$/u.test(zoomToken.trim())));
    const protection = directChild(root, 'documentProtection');
    const writeProtection = directChild(root, 'writeProtection');
    const mailMerge = directChild(root, 'mailMerge');
    const diagnostics: { source?: string; part: string; code: string; role?:string; id?:string }[] = [];
    if (zoom && !zoomValid) diagnostics.push({ part: partPath, code: zoomToken === undefined
        ? 'missing-zoom-percent' : 'invalid-zoom-percent', ...optional('source', zoomToken) });
    // These are references, not preview resources. In particular the XSL
    // preference applies only to an optional single-XML export.
    const external = (element: OoxmlXmlElement | undefined, role: string, report = true) => {
        if (!element) return;
        const namespace = strict ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes;
        const id = getOoxmlAttribute(element, namespace, 'id');
        const reference = id && relationships.get(id);
        const links = pkg.relationshipsBySource?.get(partPath)?.filter((item) => item.id === id);
        const code = !reference || links && links.length !== 1 ? 'missing-relationship'
            : reference.type !== namespace + '/' + role || reference.targetMode !== 'External' ? 'invalid-relationship'
            : links?.[0]?.diagnostic;
        if (code) {
            if (report) diagnostics.push({ part: partPath, code, role, id });
            return;
        }
        if (reference) return { id, type: reference.type, target: reference.target, targetMode: reference.targetMode };
    };
    const template = external(directChild(root, 'attachedTemplate'), 'attachedTemplate', false);
    const transformElement = directChild(root, 'saveThroughXslt');
    const transform = external(transformElement, 'transform');
    const header = mailMerge && external(directChild(mailMerge, 'headerSource'), 'mailMergeHeaderSource');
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
            ...optional('mode', sourceViews.has(viewMode ?? '') ? viewMode : undefined),
            ...optional('zoomType', valueAttribute(zoom)),
            ...optional('zoomPercent', zoomPercentage(zoom)),
        },
        flags,
        values,
        ...(proof ? {proofState} : {}),
        ...(revision ? {revisionView} : {}),
        ...(diagnostics.length ? { diagnostics } : {}),
        ...wordOfficeSettings(root, compatibility),
        legacyCompatibility: Object.fromEntries(compat.filter(node => compatibilityFlags.has(node.name.localName)).map(node => [node.name.localName, toggle(node)])),
        ...(mode !== undefined ? { compatibilityMode: mode } : {}),
        ...(Object.keys(lineBreaking).length ? { lineBreaking } : {}),
        ...(template ? { template } : {}),
        ...(transform ? { saveTransform: { ...transform, ...optional('solutionId', localAttribute(transformElement, 'solutionID')) } } : {}),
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
        ...(mailMerge ? { mailMerge: {
            ...parseMailMerge(mailMerge, relationships, pkg, partPath),
            ...optional('headerSource', header),
            ...optional('dataSource', external(directChild(mailMerge, 'dataSource'), 'mailMergeSource', false)),
        } } : {}),
    };
}

const passwordHintAttributes = ['cryptProviderType', 'cryptAlgorithmClass', 'cryptAlgorithmType', 'cryptProvider',
    'algIdExt', 'algIdExtSource', 'cryptProviderTypeExt', 'cryptProviderTypeExtSource', 'hash', 'salt',
    'algorithmName', 'hashValue', 'saltValue'];
function passwordHints(protection: OoxmlXmlElement) {
    const hints: Record<string, string | number> = {};
    for (const name of passwordHintAttributes) {
        const value = localAttribute(protection, name);
        if (value !== undefined) hints[name] = value;
    }
    for (const name of ['cryptAlgorithmSid', 'cryptSpinCount', 'spinCount']) {
        const value = numberAttribute(protection, name);
        if (value !== undefined) hints[name] = value;
    }
    return hints;
}

export function parseWordNoteNumbering(root: OoxmlXmlElement | undefined) {
    type Format = {restart?:string; start?:number; format?:string; customFormat?:string; position?:string};
    const numbering: Partial<Record<'footnote' | 'endnote',Format>> = {};
    for (const type of ['footnote', 'endnote'] as const) {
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
// Mail-merge parts belong to the source configuration. They are never rendered
// as assets, so retain their package paths without registering preview resources.
function parseMailMerge(root: OoxmlXmlElement, relationships: ReadonlyMap<string, Relationship>, pkg: OfficePackage, settingsPart: string): OfficeWordMailMerge {
    const dataSource = relatedPartPath(directChild(root, 'dataSource'), relationships, pkg);
    const headerSource = relatedPartPath(directChild(root, 'headerSource'), relationships, pkg);
    const odso = childOoxmlElements(root, root.name.namespaceUri, 'odso')[0];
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
        ...optional('dataSourcePartPath', dataSource),
        ...optional('headerSourcePartPath', headerSource),
        ...optional('addressFieldName', childValue(root, 'addressFieldName')),
        mailAsAttachment: toggle(directChild(root, 'mailAsAttachment')),
        ...optional('mailSubject', childValue(root, 'mailSubject')),
        doNotSuppressBlankLines: toggle(directChild(root, 'doNotSuppressBlankLines')),
        ...(odso ? { odso: parseMailMergeOdso(odso, relationships, pkg, settingsPart) } : {}),
    };
}
function parseMailMergeOdso(root: OoxmlXmlElement, relationships: ReadonlyMap<string, Relationship>, pkg: OfficePackage, settingsPart: string): NonNullable<OfficeWordMailMerge['odso']> {
    const source = relatedPartPath(directChild(root, 'src'), relationships, pkg);
    const recipient = wordRecipientBinding(pkg as Parameters<typeof wordRecipientBinding>[0], settingsPart, root);
    return {
        ...optional('udl', childValue(root, 'udl')),
        ...optional('table', childValue(root, 'table')),
        ...optional('sourcePartPath', source),
        ...optional('columnDelimiter', childNumber(root, 'colDelim')),
        ...optional('type', childValue(root, 'type')),
        firstRowHeader: toggle(directChild(root, 'fHdr')),
        ...optional('recipientDataPartPath', recipient.path),
        ...optional('recipientProblem', recipient.problem),
        fieldMappings: childOoxmlElements(root, root.name.namespaceUri, 'fieldMapData').map((field) => ({
            ...optional('type', childValue(field, 'type')),
            ...optional('name', childValue(field, 'name')),
            ...optional('mappedName', childValue(field, 'mappedName')),
            ...optional('column', childNumber(field, 'column')),
            dynamicAddress: toggle(directChild(field, 'dynamicAddress')),
        })),
    };
}
export function parseWordWebSettings(partPath: string, root: OoxmlXmlElement): OfficeWordWebSettings {
    const flags: Record<string, boolean> = {};
    for (const child of infrastructureChildren(root)) {
        if (child.name.localName==='relyOnVML' && root.name.namespaceUri===OOXML_NAMESPACE.strictWordprocessingml) continue;
        const name = WEB_SETTING_FLAGS.get(child.name.localName);
        if (name)
            flags[name] = toggle(child);
    }
    return {
        partPath,
        ast: wordInfrastructureAst(root),
        flags,
        ...optional('encoding',childValue(root,'encoding')),
        ...optional('browserTarget',localAttribute(directChild(root,'optimizeForBrowser'),'target')),
        values: {
            ...optional('pixelsPerInch', childNumber(root, 'pixelsPerInch')),
            ...optional('targetScreenSize', childValue(root, 'targetScreenSz')),
        },
    };
}
const fontSlots = new Map<string, OfficeWordFontDefinition['embeddings'][number]['style']>([
    ['embedRegular', 'regular'], ['embedBold', 'bold'], ['embedItalic', 'italic'], ['embedBoldItalic', 'boldItalic'],
]);
const obfuscatedFont = 'application/vnd.openxmlformats-officedocument.obfuscatedFont';
const fontTypes = new Set([obfuscatedFont,'application/x-fontdata','application/vnd.ms-opentype',
    'application/font-sfnt','font/ttf','font/otf','font/collection']);

export function parseWordFontTable(root: OoxmlXmlElement, relationships: ReadonlyMap<string, Relationship>, pkg: OfficePackage, addResource: (partPath: string) => string, part: string, diagnostics: import('./model.js').WordDiagnostic[]): OfficeWordFontDefinition[] {
    const ns = root.name.namespaceUri;
    const rel = ns === OOXML_NAMESPACE.strictWordprocessingml
        ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes;
    const attr = (node: OoxmlXmlElement | undefined,key: string,uri=ns) => node?.attributes.find(({name})=>name.namespaceUri===uri && name.localName===key)?.value;
    return childOoxmlElements(root).filter(({name})=>name.namespaceUri===ns && name.localName==='font').flatMap((font,index)=>{
        const name=attr(font,'name');
        const issue=(code: string,details={})=>diagnostics.push({role:'font',part,index,name,code,...details});
        if(!name){issue('font-name');return []}
        const children=childOoxmlElements(font).filter(node=>node.name.namespaceUri===ns);
        const child=(key: string)=>children.find(el=>el.name.localName===key);
        const value=(key: string)=>attr(child(key),'val');
        const hex=(el: OoxmlXmlElement | undefined,key: string,length: number)=>{
            const raw=attr(el,key);
            const n=wordHex(raw,length);
            if(el && n===undefined && (raw!==undefined||el.name.localName!=='charset'))
                issue('font-hex',{element:el.name.localName,attribute:key,value:raw,length});
            return n;
        };
        const signature=child('sig');
        const characterSet=child('charset');
        const strict=ns===OOXML_NAMESPACE.strictWordprocessingml;
        if(strict&&attr(characterSet,'val')!==undefined)issue('font-charset-val-in-strict');
        const slots=new Set<string>();
        const embeddings=children.flatMap(element=>{
            const style=fontSlots.get(element.name.localName);
            if(!style)return [];
            const id=attr(element,'id',rel);
            const link=id ? relationships.get(id) : undefined;
            const path=internalDocxTarget(link);
            const partPath=path && pkg.resolvePartPath?.(path) || path;
            const contentType=partPath ? pkg.partTypes?.get(partPath) : undefined;
            const fault=(code: string)=>issue(code,{style,id,target:partPath,contentType});
            if(slots.has(style)){fault('duplicate-font-slot');return []}
            slots.add(style);
            if(!id || !link || link.type!==rel+'/font'){fault('font-relationship');return []}
            if(!partPath||!pkg.hasPart(partPath)){fault(link.targetMode==='External'?'external-font':'missing-font');return []}
            if(pkg.partTypes&&!fontTypes.has(contentType ?? '')){fault('font-content-type');return []}
            const fontKey=attr(element,'fontKey')?.trim();
            const keyValid=/^\{[0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/u.test(fontKey??'');
            if((fontKey!==undefined||contentType===obfuscatedFont)&&!keyValid){
                fault('font-key');
                if(!/^\{[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/iu.test(fontKey??''))return [];
            }
            const raw=attr(element,'subsetted');
            const subsetted=raw===undefined?false:wordBoolean(raw,ns);
            if(subsetted===undefined)fault('font-subsetted');
            return [{style,relationshipId:id,partPath,contentType,resourceId:addResource(partPath),
                ...optional('fontKey',fontKey),...optional('subsetted',subsetted)}];
        });
        const flag=child('notTrueType');
        const flagVal=value('notTrueType');
        return [{name,...optional('alternateName',value('altName')),
            ...optional('panose1',hex(child('panose1'),'val',10)),
            ...optional('charset',strict?undefined:hex(characterSet,'val',1)),
            ...optional('characterSet',attr(characterSet,'characterSet')),
            ...(characterSet?{effectiveCharacterSet:attr(characterSet,'characterSet')??'ISO-8859-1'}:{}),
            ...optional('family',value('family')),...optional('pitch',value('pitch')),
            notTrueType:!!flag && (flagVal===undefined||wordBoolean(flagVal,ns)===true),
            // A malformed or absent word must never shift the meaning of subsequent flag bits.
            ...(signature?{signature:{
                unicodeSubsets:['usb0','usb1','usb2','usb3'].map(key=>hex(signature,key,4)??null),
                codePageSubsets:['csb0','csb1'].map(key=>hex(signature,key,4)??null),
            }}:{}),embeddings}];
    });
}
function directChild(parent: OoxmlXmlElement | undefined, localName: string): OoxmlXmlElement | undefined {
    return parent && childOoxmlElements(parent,parent.name.namespaceUri,localName)[0];
}
function infrastructureChildren(parent: OoxmlXmlElement | undefined): OoxmlXmlElement[] {
    return parent ? childOoxmlElements(parent,parent.name.namespaceUri) : [];
}
function childValue(parent: OoxmlXmlElement, localName: string): string | undefined {
    return valueAttribute(directChild(parent, localName));
}
function childNumber(parent: OoxmlXmlElement, localName: string): number | undefined {
    const value = childValue(parent, localName);
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed : undefined;
}
function valueAttribute(element: OoxmlXmlElement | undefined): string | undefined {
    return localAttribute(element, 'val');
}
function localAttribute(element: OoxmlXmlElement | undefined, localName: string): string | undefined {
    return element && getOoxmlAttribute(element,element.name.namespaceUri,localName);
}
function zoomPercentage(element: OoxmlXmlElement | undefined) {
    // w:zoom is in whole percentages even when a Transitional writer omits %.
    const source = localAttribute(element, 'percent')?.trim();
    if (!source || !/^[+-]?[0-9]+(?:[.][0-9]+)?%?$/u.test(source)) return undefined;
    const value = Number(source.replace(/%$/u, ''));
    return Number.isFinite(value) && Math.abs(value) <= Number.MAX_SAFE_INTEGER ? value : undefined;
}
function numberAttribute(element: OoxmlXmlElement | undefined, localName: string): number | undefined {
    const value = localAttribute(element, localName);
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed : undefined;
}
function toggle(element: OoxmlXmlElement | undefined): boolean {
    if (!element)
        return false;
    const value = valueAttribute(element);
    return value === undefined || wordBoolean(value, element.name.namespaceUri) === true;
}
function attributeToggle(element: OoxmlXmlElement, localName: string, fallback = true): boolean {
    const value = localAttribute(element, localName);
    return value === undefined ? fallback : wordBoolean(value, element.name.namespaceUri) ?? fallback;
}
function relatedPartPath(element: OoxmlXmlElement | undefined, relationships: ReadonlyMap<string, Relationship>, pkg: OfficePackage) {
    const id = wordMergeReferenceId(element);
    const relationship = id ? relationships.get(id) : undefined;
    const role = element?.name.localName === 'headerSource' ? 'header' : 'data';
    if (!element || !relationship || wordMergeRelationshipRole(relationship.type, element.name.namespaceUri) !== role) return;
    const path = internalDocxTarget(relationship);
    return path && pkg.hasPart(path) ? path : undefined;
}
function numericOrText(value: string): string | number {
    const number = Number(value);
    return value.trim() !== '' && Number.isFinite(number) ? number : value;
}
function optional<K extends string, V>(key: K, value: V | undefined): Partial<Record<K, V>> {
    return value === undefined ? {} : { [key]: value } as Partial<Record<K, V>>;
}

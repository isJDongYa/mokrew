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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { XlsxMetadataModel, XlsxPackageInspection, XlsxWorksheetModel } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlPackageModel, OoxmlXmlElement, XlsxConformance, XlsxNamespaceProfile } from '@mokrew/document/opc/ooxml/index';
import { inspectXlsxPartTree, readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlName, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE as ns, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { ooxmlSchemaProfile, validateOoxmlSchema } from '@mokrew/document/opc/ooxml/schemaValidation';
import { customDataPropsType,isCustomDataRelationship } from './customData.js';
import { packageThumbnail } from './mediaResources.js';
import { sharedXmlSchema } from './xmlStorage.js';
import { convertXlsxIsoCell } from './cellContent.js';
import { convertDynamicFilter, convertSpreadsheetAliases, convertStrictDrawingPercentages } from './conformanceLexicals.js';
import { applyXlsxRangeStyleEdit } from './styleEditor.js';
import { inspectXlsxPackage } from './package.js';
import { validateXlsxPackageForSave } from './validation.js';

// Match the two editions of each Office vocabulary by its schema file.
// OPC itself uses the same namespaces in both conformance classes.
function schemaNames(family: XlsxConformance) {
    return new Map([...ooxmlSchemaProfile(family).paths].map(([uri, path]) => [path.split('/').pop(), uri]));
}

const propertyRoles = new Map([
    ['extended-properties','extendedProperties'],
    ['custom-properties','customProperties'],
]);
const diagramRoots = new Map([
    ['diagramColors','colorsDef'], ['diagramData','dataModel'],
    ['diagramLayout','layoutDef'], ['diagramQuickStyle','styleDef'],
]);
const roleSchema = new Map([
    ...['officeDocument','worksheet','chartsheet','dialogsheet','sharedStrings','styles','calcChain','sheetMetadata',
        'table','tableSingleCells','comments','pivotTable','pivotCacheDefinition','pivotCacheRecords','connections',
        'queryTable','externalLink','revisionHeaders','revisionLog','usernames','volatileDependencies','xmlMaps']
        .map(role => [role,'sml.xsd'] as const),
    ['drawing','dml-spreadsheetDrawing.xsd'], ['chart','dml-chart.xsd'], ['chartUserShapes','dml-chart.xsd'],
    ['theme','dml-main.xsd'], ['themeOverride','dml-main.xsd'],
    ['extendedProperties','shared-documentPropertiesExtended.xsd'], ['customProperties','shared-documentPropertiesCustom.xsd'],
    ['customXmlProps','shared-customXmlDataProperties.xsd'],
    ...[...diagramRoots.keys()].map(role => [role,'dml-diagram.xsd'] as const),
]);

function relationshipType(type: string, source: string, target: string) {
    if (!type.startsWith(source+'/')||isCustomDataRelationship(type)) return type;
    const role = type.slice(source.length+1);
    if(role==='metadata/thumbnail')return packageThumbnail;
    const replacement = target === ns.strictRelationshipAttributes
        ? propertyRoles.get(role) : [...propertyRoles].find(([,strict]) => strict === role)?.[0];
    return target+'/'+(replacement ?? role);
}

// Follow actual relationships, including cycles and non-.xml part names.
// Do not convert orphaned parts, foreign business XML or external targets.
type ConversionView = {
    readonly metadataCatalog?: XlsxMetadataModel;
    readonly workbook: {properties:{dateSystem:'1900'|'1904'|'strict1900'}};
    readonly worksheets: ReadonlyMap<string,
        | (Pick<XlsxWorksheetModel, 'cells' | 'cellPresentations'> & {opaqueSource?:false; pages?:never})
        | {opaqueSource:true; pages?:never}
        | {opaqueSource?:false; pages:import('../ast/rowPages.js').XlsxRowPages}>;
};
type MigrationIssue = {part:string; detail:string};
type MigrationPart = {
    path: string;
    contentType?: string;
    relationships?: boolean;
    custom?: boolean;
    schema?: string;
};
function reachableParts(entries: OoxmlArchiveEntries, model: OoxmlPackageModel, profile: XlsxNamespaceProfile, issues: MigrationIssue[]) {
    const sets = new Map(model.relationshipSets.map(set=>[set.sourcePart,set]));
    const pending = new Set(['']);
    const custom = new Set<string>();
    const schemas = new Map<string,string>();
    const parts = new Map<string,MigrationPart>();
    const opposite = profile.conformance === 'strict' ? ns.relationshipAttributes : ns.strictRelationshipAttributes;
    for (const source of pending) {
        const set = sets.get(source);
        if (!set) continue;
        parts.set(set.relationshipPart,{path:set.relationshipPart, relationships:true});
        for (const link of set.relationships) {
            const {type,id} = link;
            const fail = (detail: string) => issues.push({part:set.relationshipPart,detail:id+' '+detail});
            if (type.startsWith(opposite+'/')&&!isCustomDataRelationship(type)) fail('relationship namespace conflicts with workbook: '+type);
            if (link.diagnostic) fail(link.diagnostic);
            if (link.targetMode!=='Internal') continue;
            const path = itemAt(link.resolvedTarget.split('#',1), 0);
            if (!entries.has(path)) {
                fail('missing target '+path);
                continue;
            }
            const contentType = ooxmlContentTypeForPart(model.contentTypes,path);
            if (!contentType) fail('missing content type for '+path);
            const role = type.startsWith(profile.documentRelationships+'/') ? type.slice(profile.documentRelationships.length+1) : '';
            if (role==='customXml') custom.add(path);
            const schema = roleSchema.get(propertyRoles.get(role) ?? role);
            if (schema) {
                if (schemas.has(path) && schemas.get(path)!==schema) fail('incompatible roles for '+path);
                schemas.set(path,schema);
            }
            // A legacy gallery header is not a substitute for a referenced
            // diagram definition, even if the source XSD declares both roots.
            if (diagramRoots.has(role)) {
                const expectedRoot = diagramRoots.get(role);
                try {
                    const root = childOoxmlElements(inspectXlsxPartTree(entries,path))[0];
                    if (root?.name.localName!==expectedRoot)
                        fail(role+' requires '+expectedRoot+' at '+path+', found '+root?.name.localName);
                } catch { fail('unreadable diagram part '+path) }
            }
            if (role==='vmlDrawing' || contentType?.endsWith('.vmlDrawing') || /\.vml$/iu.test(path)) {
                fail('VML drawing cannot be migrated: '+path);
            }
            if (!pending.has(path)) {
                pending.add(path);
                parts.set(path,{path,...optionalField('contentType', contentType)});
            }
        }
    }
    function partAt(path: string) {
        const part = parts.get(path);
        if (!part) throw new Error('Unreachable XLSX package part: '+path);
        return part;
    }
    for (const [path,schema] of schemas) partAt(path).schema = schema;
    for (const path of custom) {
        if (schemas.has(path)) issues.push({part:path,detail:'customXml also used as a standard Office part'});
        else {
            const root = childOoxmlElements(inspectXlsxPartTree(entries,path))[0];
            const shared = sharedXmlSchema(root?.name.namespaceUri ?? '');
            if (shared) partAt(path).schema = shared;
            else partAt(path).custom = true;
        }
    }
    return parts;
}

// XSD validates r:id as a string. It cannot check what the relationship
// points at, or whether a header/footer slot still identifies a shape.
function checkDrawingReferences(entries: OoxmlArchiveEntries, graph: OoxmlPackageModel, {profile,parts}: XlsxPackageInspection, issues: MigrationIssue[]) {
    const drawingNamespace = profile.conformance==='strict' ? ns.strictSpreadsheetDrawing : ns.spreadsheetDrawing;
    const sets = new Map(graph.relationshipSets.map(set=>[set.sourcePart,set.relationships]));
    for (const {partPath} of parts.sheets) {
        const links = sets.get(partPath) ?? [];
        const tree = processMarkupCompatibility(inspectXlsxPartTree(entries,partPath),SUPPORTED_XLSX_NAMESPACES);
        for (const element of childOoxmlElements(itemAt(childOoxmlElements(tree), 0),profile.spreadsheetml)) {
            const kind = element.name.localName;
            if (kind!=='drawing' && kind!=='drawingHF') continue;
            const id = getOoxmlAttribute(element,profile.relationshipAttributes,'id');
            const link = links.find(item=>item.id===id);
            if (!link || link.targetMode!=='Internal' || !entries.has(link.resolvedTarget)
                || link.type!==profile.documentRelationships+'/drawing') {
                issues.push({part:partPath,detail:kind+' has no internal drawing for r:id '+(id ?? '<missing>')});
                continue;
            }
            const drawing = inspectXlsxPartTree(entries,link.resolvedTarget);
            const root = childOoxmlElements(drawing,drawingNamespace,'wsDr')[0];
            if (!root) {
                issues.push({part:link.resolvedTarget,detail:'expected spreadsheetDrawing wsDr'});
                continue;
            }
            if (kind!=='drawingHF') continue;
            const shapeIds = new Set(findOoxmlElements(root,drawingNamespace,'cNvPr')
                .map(shape=>Number(getOoxmlAttribute(shape,'','id'))));
            for (const {name,value} of element.attributes) {
                if (!name.namespaceUri && /^[lcr][hf][oef]$/u.test(name.localName) && !shapeIds.has(Number(value))) {
                    issues.push({part:partPath,detail:'drawingHF '+name.localName+' refers to missing shape '+value});
                }
            }
        }
    }
}

function rejectMigration(target: string, issues: MigrationIssue[]) {
    if (!issues.length) return;
    const summary = [...new Set(issues.map(({part,detail})=>part+': '+detail))];
    throw Object.assign(new Error('Cannot convert XLSX to '+target+'\n'+summary.join('\n')),
        {code:'XLSX_CONFORMANCE_UNSUPPORTED', issues});
}

// P1 §18.3.1.29–31, P4 §15.4.1.3. Both alias spellings are allowed in
// Transitional. Never resolve two contradictory aliases or choose between
// two different consolidation sources on the author's behalf.
function convertConsolidation(element: OoxmlXmlElement, strict: boolean) {
    const read = (node: OoxmlXmlElement, name: string) => getOoxmlAttribute(node, '', name);
    const left = element.attributes.find(a=>!a.name.namespaceUri && a.name.localName==='leftLabels');
    if (strict && left) {
        const start = read(element, 'startLabels');
        if (start===undefined) element.attributes.splice(element.attributes.indexOf(left),1,{...left,name:ooxmlName('','startLabels','')});
        else {
            const boolean = (value: string) => {
                if (['true','1'].includes(value.trim())) return true;
                if (['false','0'].includes(value.trim())) return false;
                throw new Error('Invalid dataConsolidate label switch: '+value);
            };
            if (boolean(start)!==boolean(left.value))
                throw new Error('Conflicting dataConsolidate leftLabels and startLabels');
            element.attributes.splice(element.attributes.indexOf(left),1);
        }
    }
    const namespace = element.name.namespaceUri;
    for (const collection of childOoxmlElements(element,namespace,'dataRefs')) {
        const refs = childOoxmlElements(collection,namespace,'dataRef');
        const count = read(collection,'count');
        if (count!==undefined && Number(count)!==refs.length)
            throw new Error('dataRefs count does not match the number of references');
        for (const [i,ref] of refs.entries()) {
            const name = read(ref,'name'), sheet = read(ref,'sheet'), range = read(ref,'ref');
            if (name!==undefined ? !name || sheet!==undefined || range!==undefined : !sheet || !range)
                throw new Error('dataRef['+(i+1)+'] must use either name or both sheet and ref');
        }
    }
}

export function convertXlsxConformance(entries: Map<string, Uint8Array>, target: 'strict' | 'transitional', ast: ConversionView) {
    if (target !== 'strict' && target !== 'transitional') {
        throw new TypeError('XLSX conformance must be strict or transitional: '+target);
    }
    const model = readXlsxPackageGraph(entries);
    const {profile,parts:layout} = inspectXlsxPackage(entries, model);
    if (profile.conformance === target)
        return Object.freeze({ changed: false, changedParts: Object.freeze([]) });

    const strict = target === 'strict';
    const schemas = schemaNames(profile.conformance);
    const destination = schemaNames(target);
    const rename = new Map<string,string>();
    for (const [file,uri] of schemas) {
        const next = destination.get(file);
        if (next) rename.set(uri,next);
    }
    const toRelationships = rename.get(profile.documentRelationships);
    if (!toRelationships) throw new Error('Missing XLSX target relationship namespace');
    const issues: MigrationIssue[] = [];
    const parts = reachableParts(entries, model, profile, issues);
    const dateParts = new Set(layout.sheets.map(sheet=>sheet.partPath));
    const changedParts = new Set<string>();
    const metadataBase = ast.metadataCatalog?.indexBase;
    const metadataDelta = metadataBase === undefined ? 0 : (strict ? 0 : 1) - metadataBase;
    for (const part of parts.values()) {
        const {path,contentType,schema,relationships} = part;

        if (!relationships && !/(?:\+|\/)xml$/iu.test(contentType ?? '')) {
            if (schema) issues.push({part:path,detail:'expected an XML content type for '+schema});
            continue;
        }
        try {
            const tree = readXlsxPartTree(entries,path);
            const root = itemAt(childOoxmlElements(tree), 0);
            if (part.custom) {
                if (rename.has(root.name.namespaceUri) || ooxmlSchemaProfile(target).paths.has(root.name.namespaceUri)) {
                    throw new Error('customXml uses a reserved Office vocabulary and cannot be rewritten');
                }
                continue;
            }
            if (schema && root.name.namespaceUri!==schemas.get(schema)) {
                throw new Error('expected '+schemas.get(schema)+', found '+root.name.namespaceUri);
            }
            // The x14 property vocabulary and its x:CT_ExtensionList payload stay in their own namespaces.
            if (contentType?.toLowerCase()===customDataPropsType) continue;
            if (!relationships && !rename.has(root.name.namespaceUri)) {
                if (contentType?.startsWith('application/vnd.openxmlformats-officedocument.')) {
                    throw new Error('unrecognized Office part namespace '+root.name.namespaceUri);
                }
                continue;
            }
            if (contentType?.endsWith('.revisionLog+xml')) dateParts.add(path);
            visitOoxmlElements(tree, element => {
                if (root.name.localName==='worksheet' && element.name.namespaceUri===profile.spreadsheetml
                    && element.name.localName==='dataConsolidate') convertConsolidation(element,strict);
                if (strict && element.name.namespaceUri===profile.spreadsheetml) {
                    if (['legacyDrawing','legacyDrawingHF'].includes(element.name.localName)) {
                        issues.push({part:path,detail:element.name.localName+' has no Strict equivalent'});
                    }
                    convertSpreadsheetAliases(element,profile.spreadsheetml,path===layout.calcChain);
                    if (element.name.localName==='dynamicFilter') convertDynamicFilter(element,ast.workbook.properties.dateSystem);
                }
                const name = element.name;
                name.namespaceUri = rename.get(name.namespaceUri) ?? name.namespaceUri;
                if (strict) convertStrictDrawingPercentages(element);
                for (const attribute of element.attributes) {
                    const key = attribute.name;
                    key.namespaceUri = rename.get(key.namespaceUri) ?? key.namespaceUri;
                    if (key.namespaceUri===ns.xmlns) {
                        attribute.value = (rename.get(attribute.value) ?? attribute.value);
                    } else if (!key.namespaceUri) {
                        if (relationships && name.namespaceUri===ns.relationships && name.localName==='Relationship' && key.localName==='Type') {
                            attribute.value = relationshipType(attribute.value,profile.documentRelationships,toRelationships);
                        } else if (name.namespaceUri===destination.get('dml-main.xsd') && name.localName==='graphicData' && key.localName==='uri') {
                            attribute.value = (rename.get(attribute.value) ?? attribute.value);
                        } else if (path===layout.workbook && element===root && key.localName==='conformance') {
                            attribute.value = target;
                        } else if (metadataDelta && dateParts.has(path) && name.namespaceUri===destination.get('sml.xsd')
                            && ['c','oc','nc'].includes(name.localName) && ['cm','vm'].includes(key.localName)) {
                            const ordinal = Number(attribute.value) + metadataDelta;
                            if (!Number.isSafeInteger(ordinal) || ordinal<0) throw new Error('invalid '+key.localName+' metadata index');
                            attribute.value = String(ordinal);
                        }
                    }
                }
            });
            if (dateParts.has(path)) visitOoxmlElements(tree, cell=>convertXlsxIsoCell(cell,ast.workbook.properties.dateSystem));
            if (writeXlsxPartTree(entries,path,tree)) changedParts.add(path);
        } catch (error) {
            issues.push({part:path,detail:error instanceof Error ? error.message : String(error)});
        }
    }
    rejectMigration(target,issues);
    if (!strict) addMissingDateFormats(entries,ast,changedParts);

    // Re-resolve the transformed graph (date formatting may have created a
    // stylesheet). Check the edited trees before the transaction can publish.
    // Package serialization belongs to the compiler.
    let converted: OoxmlPackageModel, result: XlsxPackageInspection;
    try {
        converted = readXlsxPackageGraph(entries);
        result = inspectXlsxPackage(entries,converted);
    } catch (error) {
        issues.push({part:layout.workbook,detail:error instanceof Error ? error.message : String(error)});
        rejectMigration(target,issues);
        throw error;
    }
    if (result.profile.conformance!==target) throw new Error('XLSX conversion did not produce '+target);
    const outputs = reachableParts(entries,converted,result.profile,issues);
    const readDraft = (path: string) => inspectXlsxPartTree(entries, path);
    for (const part of outputs.values()) {
        if (part.relationships || part.custom) continue;
        const report = validateOoxmlSchema(readDraft, [part], target);
        issues.push(...report.issues);
        if (part.schema && !report.checkedParts) issues.push({part:part.path,detail:'no target schema for '+part.schema});
    }
    if (!issues.length) {
        try {
            checkDrawingReferences(entries,converted,result,issues);
            validateXlsxPackageForSave(entries);
        } catch (error) {
            issues.push({part:layout.workbook,detail:error instanceof Error ? error.message : String(error)});
        }
    }
    rejectMigration(target,issues);
    return Object.freeze({changed:changedParts.size>0,changedParts:Object.freeze([...changedParts].sort())});
}

function addMissingDateFormats(entries: Map<string, Uint8Array>,ast: ConversionView,changedParts: Set<string>) {
    for (const [sheetId, sheet] of ast.worksheets) {
        if (sheet.pages || sheet.opaqueSource) continue;
        const groups = new Map<string,[string,...string[]]>();
        for (const cell of sheet.cells) {
            if (cell.content?.kind !== 'date' || cell.storageType !== 'd') continue;
            const style = sheet.cellPresentations.get(cell.reference)?.resolvedStyle?.numberFormat?.code;
            if (style && style !== 'General') continue;
            const format = cell.content.iso.includes('T') ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd';
            const existing = groups.get(format);
            if (existing) existing.push(cell.reference);
            else groups.set(format,[cell.reference]);
        }
        for (const [numberFormat,[range,...additionalRanges]] of groups) {
            const result = applyXlsxRangeStyleEdit(entries, {sheetId,range,additionalRanges,style:{numberFormat}});
            for (const part of result) changedParts.add(part);
        }
    }
}

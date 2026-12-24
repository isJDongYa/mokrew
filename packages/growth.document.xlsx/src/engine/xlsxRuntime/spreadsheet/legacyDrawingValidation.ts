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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlContentTypesModel, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { parseXlsxObjectAnchor, xlsxObjectFlag } from './objectAnchor.js';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, getOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';

type Entries = ReadonlyMap<string, Uint8Array>;
type Element = { name: { namespaceUri: string; localName: string }; children: {kind:string; value?:string}[] };
type Link = { id: string; type: string; targetMode: string; resolvedTarget: string };
type Graph = { contentTypes:OoxmlContentTypesModel; relationshipSets: readonly {sourcePart: string; relationships: readonly Link[]}[] };
type Profile = { spreadsheetml: string; documentRelationships: string; relationshipAttributes: string };
type Context = {
    worksheetRoot: Element; worksheetPart: string; spreadsheetNamespace: string;
    relationshipAttributeNamespace: string; documentRelationshipNamespace: string;
};
const mime = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const roles = ['legacyDrawing', 'legacyDrawingHF'];
const supported = new Set([...SUPPORTED_XLSX_NAMESPACES, 'urn:schemas-microsoft-com:office:excel']);
const vmlRelation = /^http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|purl\.oclc\.org\/ooxml\/officeDocument)\/relationships\/vmlDrawing$/u;

// Only direct children of a sheet bind legacy parts. A dml-compatibility
// legacyDrawing in a drawing extension has an unrelated, optional spid.
export function xlsxLegacyDrawingRelationship(entries: Entries, graph: Graph, context: Context, links: readonly Link[]) {
    const {worksheetRoot, worksheetPart, spreadsheetNamespace, relationshipAttributeNamespace, documentRelationshipNamespace} = context;
    const bound = new Set<string>();
    let drawing: Link | undefined;
    for (const role of roles) {
        const refs = childOoxmlElements(worksheetRoot, spreadsheetNamespace, role);
        if (!refs.length) continue;
        if (refs.length > 1 || spreadsheetNamespace !== OOXML_NAMESPACE.spreadsheetml)
            throw new Error('Unexpected XLSX ' + role + ' in ' + worksheetPart);
        const id = getOoxmlAttribute(refs[0], relationshipAttributeNamespace, 'id');
        const link = id && links.find(item => item.id === id);
        if (!link || link.type !== documentRelationshipNamespace + '/vmlDrawing' ||
            link.targetMode !== 'Internal' || !entries.has(link.resolvedTarget))
            throw new Error('Invalid XLSX ' + role + ' relationship: ' + worksheetPart + '#' + id);
        if (ooxmlContentTypeForPart(graph.contentTypes, link.resolvedTarget) !== mime)
            throw new Error('Invalid XLSX VML content type: ' + link.resolvedTarget);
        bound.add(id);
        if (role === 'legacyDrawing') drawing = link;
    }
    for (const link of links) {
        if (vmlRelation.test(link.type) && !bound.has(link.id))
            throw new Error('Unbound XLSX VML relationship: ' + worksheetPart + '#' + link.id);
    }
    validateControlBindings(entries, context, links);
    return drawing;
}

// Only check passive metadata. Both standard embedded controls and local
// form controls may have an associated DrawingML shape without VML.
function validateControlBindings(entries: Entries, context: Context, links: readonly Link[]) {
    const {worksheetRoot, spreadsheetNamespace: ns, relationshipAttributeNamespace: r, documentRelationshipNamespace: office} = context;
    const groups: Element[] = childOoxmlElements(worksheetRoot, ns, 'controls');
    const unbound=new Set(links.filter(link=>link.type===office+'/ctrlProp').map(link=>link.id));
    if (!groups.length) {
        if(unbound.size)throw new Error('Unbound XLSX ctrlProp relationship: '+[...unbound].join(', '));
        return;
    }
    const controls: Element[] = childOoxmlElements(itemAt(groups, 0), ns, undefined);
    if (groups.length !== 1 || !controls.length || controls.some(c => c.name.localName !== 'control'))
        throw new Error('Invalid XLSX controls collection');
    const shapes = new Set<number>();
    const requireLink = (id: string | undefined, allowForm: boolean) => {
        const link = links.find(item => item.id === id);
        if (!link || link.targetMode !== 'Internal' || !entries.has(link.resolvedTarget) ||
            (link.type !== office + '/control' && !(allowForm && link.type === office + '/ctrlProp')))
            throw new Error('Invalid XLSX control relationship: ' + id);
        return link;
    };
    for (const control of controls) {
        const raw = getOoxmlAttribute(control, '', 'shapeId')?.trim() ?? '';
        const id = Number(raw);
        if (!/^\+?\d+$/u.test(raw) || id > 0xffffffff || shapes.has(id))
            throw new Error('Invalid XLSX control shapeId: ' + raw);
        shapes.add(id);
        const source=requireLink(getOoxmlAttribute(control, r, 'id'), true);
        unbound.delete(source.id);
        const props: Element[] = childOoxmlElements(control, ns, undefined);
        if (!props.length) continue;
        if (props.length !== 1 || props[0]?.name.localName !== 'controlPr')
            throw new Error('Invalid XLSX controlPr');
        const bag = getOoxmlAttribute(props[0], r, 'id');
        if (bag !== undefined) {
            requireLink(bag, false);
            if (source.type===office+'/ctrlProp')throw new Error('XLSX control relationship conflicts with ctrlProp: '+source.id);
        }
        for (const flag of ['locked','defaultSize','print','disabled','recalcAlways','uiObject','autoFill','autoLine','autoPict'])
            xlsxObjectFlag(props[0], flag);
        parseXlsxObjectAnchor(props[0], source.type===office+'/ctrlProp');
    }
    if(unbound.size)throw new Error('Unbound XLSX ctrlProp relationship: '+[...unbound].join(', '));
}

export function xlsxVmlVisibility(style:string|undefined, visible:string|undefined) {
  const styledVisibility = /(?:^|;)\s*visibility\s*:\s*([^;]+)/iu.exec(style ?? '')?.[1]?.trim();
  const display = /(?:^|;)\s*display\s*:\s*([^;]+)/iu.exec(style ?? '')?.[1]?.trim();
  const visibleFlag = visible?.toLowerCase();
  const explicitVisibility = visibleFlag === undefined ? undefined : ['f', 'false', '0'].includes(visibleFlag) ? 'hidden' : 'visible';
  return display?.toLowerCase() === 'none' ? 'hidden' : styledVisibility ?? explicitVisibility;
}

// Select the editable source shapes while leaving unknown Choice branches
// intact. Returning projected copies here would discard edits on serialization.
export function selectedXlsxVmlShapes(root: OoxmlXmlElement) {
    const shapes: OoxmlXmlElement[] = [];
    processMarkupCompatibility({kind:'document', children:[root]}, supported, {
        ignorePreservation: true,
        onElement(source) {
            if (source.name.namespaceUri === OOXML_NAMESPACE.vml && source.name.localName === 'shape')
                shapes.push(source);
        },
    });
    return shapes;
}

export function xlsxLegacyDrawingRoot(entries: Entries, part: string) {
    const document = processMarkupCompatibility(inspectXlsxPartTree(entries, part), supported, {ignorePreservation: true});
    const roots = childOoxmlElements(document, undefined, undefined);
    if (roots.length !== 1 || itemAt(roots, 0).name.localName !== 'xml' || itemAt(roots, 0).name.namespaceUri !== '')
        throw new Error('XLSX VML drawing root is invalid: ' + part);
    return itemAt(roots,0);
}

function validateVmlImageLinks(entries: Entries, graph: Graph, part: string, office: string) {
    const root = xlsxLegacyDrawingRoot(entries, part);
    const links = new Map(graph.relationshipSets.find(set => set.sourcePart === part)?.relationships.map(link => [link.id, link]));
    visitOoxmlElements(root, (element: Element) => {
        if (element.name.namespaceUri !== OOXML_NAMESPACE.vml) return;
        for (const [namespace, name] of [[OOXML_NAMESPACE.officeVml, 'relid'], [office, 'id']] as const) {
            const id = getOoxmlAttribute(element, namespace, name);
            if (id === undefined) continue;
            const link = links.get(id);
            if (!link || link.type !== office + '/image')
                throw new Error('Invalid XLSX VML image reference: ' + part + '#' + id);
        }
    });
}

// P4 §8.2. Check the OPC graph independently of the extension on each part.
// Linked images remain opaque. No network access is needed to validate them.
export function validateXlsxLegacyDrawingParts(entries: Entries, graph: Graph, inspection: {
    profile: Profile; parts: {sheets: readonly {kind: string; partPath: string}[]};
}) {
    const {profile, parts} = inspection;
    const owners = new Set(parts.sheets.filter(sheet => sheet.kind === 'worksheet' || sheet.kind === 'dialogSheet')
        .map(sheet => sheet.partPath));
    const targets = new Set<string>();
    const office = profile.documentRelationships;
    for (const {sourcePart, relationships} of graph.relationshipSets) {
        for (const link of relationships) {
            if (!vmlRelation.test(link.type)) continue;
            if (!owners.has(sourcePart) || profile.spreadsheetml !== OOXML_NAMESPACE.spreadsheetml)
                throw new Error('Unexpected XLSX VML owner: ' + sourcePart);
            targets.add(link.resolvedTarget);
        }
    }
    for (const part of entries.keys()) {
        if (ooxmlContentTypeForPart(graph.contentTypes, part) !== mime) continue;
        if (!targets.has(part)) throw new Error('Unbound XLSX VML part: ' + part);
        const outgoing = graph.relationshipSets.find(set => set.sourcePart === part)?.relationships ?? [];
        for (const link of outgoing) {
            if (link.type !== office + '/image' || (link.targetMode === 'Internal' &&
                !ooxmlContentTypeForPart(graph.contentTypes, link.resolvedTarget)?.startsWith('image/')))
                throw new Error('Invalid XLSX VML image relationship: ' + part + '#' + link.id);
        }
        validateVmlImageLinks(entries, graph, part, office);
    }
    for (const sheet of parts.sheets) {
        if (sheet.kind !== 'dialogSheet') continue;
        const doc = processMarkupCompatibility(inspectXlsxPartTree(entries, sheet.partPath), supported, {ignorePreservation: true});
        const worksheetRoot = childOoxmlElements(doc, undefined, undefined)[0];
        if (!worksheetRoot) throw new Error('Missing XLSX dialog sheet root');
        const links = graph.relationshipSets.find(set => set.sourcePart === sheet.partPath)?.relationships ?? [];
        xlsxLegacyDrawingRelationship(entries, graph, {
            worksheetRoot, worksheetPart: sheet.partPath, spreadsheetNamespace: profile.spreadsheetml,
            relationshipAttributeNamespace: profile.relationshipAttributes, documentRelationshipNamespace: office,
        }, links);
    }
}

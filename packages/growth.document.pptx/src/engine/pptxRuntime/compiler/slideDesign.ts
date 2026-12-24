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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { posix as path } from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { PPTX_DEFAULT_DESIGN_COLOR_MAP, PPTX_DEFAULT_DESIGN_COLORS, PPTX_DESIGN_MASTER_ID_MIN,
  PPTX_LAYOUT_PLACEHOLDER_TYPES } from '../ast/masterDesign.js';
import { pptxMatchesTypeface, pptxTypefaceAttribute, pptxTypefaceKey, pptxTypefacePart, pptxTypefaceRoot } from '../ast/typefaces.js';
import {
  allocateRelationshipId, allDescendants, allShapeNodes, deletePart, elementChildrenInNamespace, firstChildInNamespace, insertBeforeNamedChildren,
  insertElementAt, relativeTarget, relationshipPart, removeNode, requiredShape, root, shapeIdentity, slideEditContext,
  transformElement, validateBounds, validateColor,
} from '../presentation/editorXmlSupport.js';
import { applyPptxSlideBackgroundEdit } from '../presentation/editorTextTransition.js';
import { inspectPptxPackage, pptxRelationshipsFor } from '../presentation/package.js';

const PART_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.';
const THEME_FONT_SCRIPTS = [['Latin', 'latin'], ['EastAsian', 'ea'], ['ComplexScript', 'cs']];
const THEME_COLOR_ROLES = new Set(['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3',
  'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']);

type DesignEvent = PresentationSnapshot['structuralEdits'][number];
type DesignPlan = Pick<DesignEvent, 'masterSamples' | 'layoutOrder' | 'placeholder' | 'masterPaths'> & {
  parts: readonly string[];
  ids: readonly number[];
  relations: readonly import('../ast/masterDesign.js').PptxDesignPartRelation[];
};

function writeDesignEvent(entries: Map<string, Uint8Array>, ast: PresentationSnapshot, edit: DesignEvent) {
  const { parts, command, ids, relations } = edit;
  if (!command || !parts || !parts.every(part => typeof part === 'string') || !ids || !relations) {
    throw new Error('Incomplete PPTX design plan');
  }
  return writePptxSlideDesign(entries, ast, command, { ...edit, parts, ids, relations }).entries;
}

export function writePptxSlideDesign(previous: Map<string, Uint8Array>, ast: PresentationSnapshot, command: PresentationEdit, plan?: DesignPlan) {
  const entries = new Map(previous);
  const inspection = inspectPptxPackage(previous);
  const { profile, packageModel } = inspection;
  const { presentationml: pml, drawingml: dml, relationshipAttributes: rel } = profile;
  const p = (name: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('p', name, pml), attributes, children);
  const a = (name: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlNode[] = []) => ooxmlElement(ooxmlName('a', name, dml), attributes, children);
  const ns = (prefix: string, value: string) => ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value });
  const plain = (name: string, value: number | string) => ({ name: ooxmlName('', name, ''), value: String(value) });
  const child = (parent: OoxmlXmlElement | undefined, name: string | undefined, namespace: string = pml) => name === undefined ? undefined : firstChildInNamespace(parent, name, namespace);
  const elements = (parent: OoxmlXmlElement | undefined, name?: string) => elementChildrenInNamespace(parent, name, pml);
  const rels = (part: string) => pptxRelationshipsFor(packageModel, part);
  const type = (kind: string) => profile.documentRelationships + '/' + kind;
  const attributes = (name: OoxmlXmlElement | undefined, value: string) => getOoxmlAttribute(name, '', value);
  const mainPart = inspection.parts.presentation;
  const main = load(mainPart);
  const mainRoot = root(main);
  const masterList = child(mainRoot, 'sldMasterIdLst');
  const occupiedParts = new Set([...entries.keys()].map(partKey));
  const contentTypes: Record<string, string | null> = {};
  const changes: {kind:string; nodeId:string; property?:string}[] = [];
  let mainChanged = false;
  let partPosition = 0;
  let idPosition = 0;

  function load(part: string) {
    return parseOoxmlXml(readArchiveText(entries, part), part);
  }
  function save(part: string, document: OoxmlXmlDocument) {
    writeArchiveText(entries, part, serializeOoxmlXml(document));
  }
  function set(node: OoxmlXmlElement | undefined, name: string, value: string | undefined) {
    if (attributes(node, name) === value) return false;
    if (!node) throw new Error('Missing PPTX design element for ' + name);
    setOoxmlAttribute(node, ooxmlName('', name, ''), value);
    return true;
  }
  function allocatePart(folder: string, stem: string) {
    let suffix = 1;
    let part: string | undefined;
    do { part = path.join(path.dirname(mainPart), folder, stem + suffix++ + '.xml') }
    while (occupiedParts.has(partKey(part)) || occupiedParts.has(partKey(relationshipPart(part))));
    if (plan) {
      part = plan.parts[partPosition++];
      if (!part || occupiedParts.has(partKey(part)) || occupiedParts.has(partKey(relationshipPart(part)))) {
        throw new Error('PPTX planned design part is unavailable: ' + part);
      }
    }
    occupiedParts.add(partKey(part));
    occupiedParts.add(partKey(relationshipPart(part)));
    return part;
  }
  function addRelation(owner: string, destination: string, kind: string) {
    const id = plan?.relations.find((relation) => relation.owner === owner && relation.destination === destination)?.id
      ?? allocateRelationshipId(rels(owner));
    if (rels(owner).some(relation => relation.id === id)) throw new Error('PPTX planned design relationship already exists: ' + id);
    updateOoxmlRelationships(entries, owner, { upsert: [{ id, type: type(kind), target: relativeTarget(owner, destination) }] });
    return id;
  }
  function declaration(name: string, id: number, relationshipId: string) {
    return p(name, [ns('p', pml), ns('r', rel), plain('id', id), { name: ooxmlName('r', 'id', rel), value: relationshipId }]);
  }
  function registerMaster(master: string, id: number) {
    const list = masterList ?? p('sldMasterIdLst', [ns('p', pml)]);
    if (!masterList) insertBeforeNamedChildren(mainRoot, list, ['notesMasterIdLst', 'handoutMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz']);
    list.children.push(declaration('sldMasterId', id, addRelation(mainPart, master, 'slideMaster')));
    mainChanged = true;
  }
  function allocatedIds() {
    const used = new Set<number>();
    for (const node of elements(masterList, 'sldMasterId')) used.add(Number(attributes(node, 'id')));
    for (const master of inspection.parts.slideMasters) {
      const list = child(root(load(master.partPath)), 'sldLayoutIdLst');
      for (const node of elements(list, 'sldLayoutId')) used.add(Number(attributes(node, 'id')));
    }
    return () => {
      let id = PPTX_DESIGN_MASTER_ID_MIN;
      while (used.has(id)) id++;
      if (plan) {
        const planned = plan.ids[idPosition++];
        if (planned === undefined) throw new Error('Missing planned PPTX design ID');
        id = planned;
      }
      if (!Number.isSafeInteger(id) || used.has(id) || id > 4_294_967_295) throw new Error('PPTX master and layout IDs are exhausted');
      used.add(id);
      return id;
    };
  }
  function shapeTree() {
    return p('spTree', [], [
      p('nvGrpSpPr', [], [p('cNvPr', [plain('id', 1), plain('name', '')]), p('cNvGrpSpPr'), p('nvPr')]), p('grpSpPr'),
    ]);
  }
  function document(kind: string, name: string, attributes: OoxmlXmlAttribute[], elementsAfter: OoxmlXmlElement[]): OoxmlXmlDocument {
    return { kind: 'document', children: [p(kind, [ns('p', pml), ns('a', dml), ...attributes],
      [p('cSld', [plain('name', name)], [shapeTree()]), ...elementsAfter])] };
  }
  function blankLayout(part: string, master: string, name: string, layoutType: string) {
    save(part, document('sldLayout', name, [plain('type', layoutType)], [p('clrMapOvr', [], [a('masterClrMapping')])]));
    contentTypes[part] = PART_TYPE + 'slideLayout+xml';
    addRelation(part, master, 'slideMaster');
  }
  function copyRelations(from: string, to: string, replacements: Map<string, string>) {
    const relationships = rels(from).map(relation => {
      if (relation.targetMode === 'External') return relation;
      const targetPart = relation.resolvedTarget.replace(/[?#].*$/u, '');
      return { ...relation, target: relativeTarget(to, replacements.get(targetPart) ?? targetPart) + relation.resolvedTarget.slice(targetPart.length) };
    });
    if (relationships.length) updateOoxmlRelationships(entries, to, { upsert: relationships });
  }
  function originalType(part: string) {
    const mime = ooxmlContentTypeForPart(packageModel.contentTypes, part);
    if (!mime) throw new Error('Missing PPTX design content type: ' + part);
    return mime;
  }
  function privateTheme(master: string) {
    const part = copyTheme(master, new Map<string, string>());
    if (!part) throw new Error('PPTX slide master theme is missing');
    return part;
  }
  function copyTheme(base: string, replacements: Map<string, string>) {
    const theme = rels(base).find(relation => relation.type === type('theme'));
    if (!theme) return;
    const copied = allocatePart('theme', 'theme');
    const original = theme.resolvedTarget;
    const bytes = previous.get(original);
    if (!bytes) throw new Error('PPTX slide master theme is missing');
    entries.set(copied, bytes);
    contentTypes[copied] = originalType(original);
    replacements.set(original, copied);
    copyRelations(original, copied, replacements);
    return copied;
  }
  function defaultTheme() {
    const part = allocatePart('theme', 'theme');
    const name = [plain('name', 'mokrew')];
    const colors = a('clrScheme', name, Object.entries(PPTX_DEFAULT_DESIGN_COLORS)
      .map(([key, color]) => a(key, [], [a('srgbClr', [plain('val', color)])])));
    const fontSet = (family: string) => a(family + 'Font', [], [
      a('latin', [plain('typeface', 'Arial')]), a('ea', [plain('typeface', '')]), a('cs', [plain('typeface', '')]),
    ]);
    const fonts = a('fontScheme', name, [fontSet('major'), fontSet('minor')]);
    const fills = () => a('solidFill', [], [a('schemeClr', [plain('val', 'phClr')])]);
    const styles = a('fmtScheme', name, [
      a('fillStyleLst', [], Array.from({ length: 3 }, fills)),
      a('lnStyleLst', [], [9525, 19050, 28575].map(width => a('ln', [plain('w', width)], [fills(), a('prstDash', [plain('val', 'solid')])]))),
      a('effectStyleLst', [], Array.from({ length: 3 }, () => a('effectStyle', [], [a('effectLst')]))),
      a('bgFillStyleLst', [], Array.from({ length: 3 }, fills)),
    ]);
    save(part, { kind: 'document', children: [a('theme', [ns('a', dml), ...name], [a('themeElements', [], [colors, fonts, styles])])] });
    contentTypes[part] = 'application/vnd.openxmlformats-officedocument.theme+xml';
    return part;
  }
  function record(kind: string, design: string, property?: string) {
    const nodeId = typeof design === 'string' && design.startsWith('pptx:') ? design : 'pptx:design:' + design;
    changes.push(Object.freeze({ kind, nodeId, ...(property ? { property } : {}) }));
  }
  function removeParts(parts: Iterable<string, void, void>) {
    for (const part of parts) {
      deletePart(entries, part);
      contentTypes[part] = null;
    }
  }
  function hasExternalUse(parts: Set<string>, exceptions: readonly string[] = []) {
    return packageModel.relationshipSets.some(set => !parts.has(set.sourcePart) && !exceptions.includes(set.sourcePart)
      && set.relationships.some(relation => relation.targetMode === 'Internal' && parts.has(relation.resolvedTarget.replace(/[?#].*$/u, ''))));
  }
  function rename(document: OoxmlXmlDocument, name: string | undefined) {
    return set(child(root(document), 'cSld'), 'name', validatedName(name));
  }

  function addMaster(duplicate: boolean) {
    const name = validatedName(command.name);
    const base = command.masterPartPath || duplicate
      ? required(inspection.parts.slideMasters, command.masterPartPath ?? inspection.parts.slideMasters[0]?.partPath, 'slide master')
      : inspection.parts.slideMasters[0];
    const master = allocatePart('slideMasters', 'slideMaster');
    const allocateId = allocatedIds();
    const id = allocateId();
    const replacements = new Map(base ? [[base.partPath, master]] : []);
    const theme = (base && copyTheme(base.partPath, replacements)) ?? (duplicate ? undefined : defaultTheme());
    const layouts = duplicate && base ? base.layoutPartPaths : [];
    for (const layout of layouts) replacements.set(layout, allocatePart('slideLayouts', 'slideLayout'));
    if (duplicate && base) {
      const copied = load(base.partPath);
      const list = child(root(copied), 'sldLayoutIdLst');
      for (const own of elements(list, 'sldLayoutId')) set(own, 'id', String(allocateId()));
      rename(copied, name);
      save(master, copied);
      copyRelations(base.partPath, master, replacements);
      for (const original of layouts) {
        const layout = replacements.get(original);
        const source = previous.get(original);
        if (!layout || !source) throw new Error('Missing PPTX design template ' + original);
        entries.set(layout, source);
        contentTypes[layout] = originalType(original);
        copyRelations(original, layout, replacements);
      }
    } else {
      const layout = allocatePart('slideLayouts', 'slideLayout');
      const colors = Object.entries(PPTX_DEFAULT_DESIGN_COLOR_MAP).map(([key, value]) => plain(key, value));
      const layoutRel = 'rId1';
      const list = p('sldLayoutIdLst', [], [declaration('sldLayoutId', allocateId(), layoutRel)]);
      const design = document('sldMaster', name, [], [p('clrMap', colors), list]);
      const tree = child(child(root(design), 'cSld'), 'spTree');
      for (const sample of plan?.masterSamples ?? []) {
      if (!tree) throw new Error('PPTX master has no shape tree');
        const paragraphs = sample.textBody.paragraphs.map((paragraph) => a('p', [], [
          a('pPr', [plain('lvl', paragraph.level), plain('marL', paragraph.marginLeft * 12700), plain('algn', 'l')]),
          ...paragraph.runs.map((run) => a('r', [], [
            a('rPr', [plain('lang', run.language), plain('sz', run.fontSize * 100)]),
            a('t', [], [{ kind: 'text', value: run.text }]),
          ])),
        ]));
        tree.children.push(p('sp', [], [
          p('nvSpPr', [], [
            p('cNvPr', [plain('id', sample.id), plain('name', sample.name)]),
            p('cNvSpPr', [], [a('spLocks', [plain('noGrp', 1)])]),
            p('nvPr', [], [p('ph', [plain('type', sample.placeholder.type), plain('idx', sample.placeholder.index)])]),
          ]),
          p('spPr', [], [transformElement(sample.bounds, profile)]),
          p('txBody', [], [a('bodyPr'), a('lstStyle'), ...paragraphs]),
        ]));
      }
      save(master, design);
      if (!theme) throw new Error('PPTX slide master theme is missing');
      blankLayout(layout, master, 'Blank', 'blank');
      updateOoxmlRelationships(entries, master, { upsert: [
        { id: layoutRel, type: type('slideLayout'), target: relativeTarget(master, layout) },
        { id: 'rId2', type: type('theme'), target: relativeTarget(master, theme) },
      ] });
    }
    contentTypes[master] = PART_TYPE + 'slideMaster+xml';
    registerMaster(master, id);
    record('insert', master);
  }

  function editMaster() {
    const master = required(inspection.parts.slideMasters, command.masterPartPath, 'slide master');
    const part = master.partPath;
    const document = load(part);
    if (command.kind === 'presentation.deleteSlideMaster') {
      const owned = new Set([part, ...master.layoutPartPaths]);
      if (inspection.parts.slides.some(slide => slide.master?.partPath === part) || hasExternalUse(owned, [mainPart])) {
        throw new Error('A PPTX slide master in use cannot be deleted');
      }
      const declared = elements(masterList, 'sldMasterId').find(node => getOoxmlAttribute(node, rel, 'id') === master.relationshipId);
      if (!declared) throw new Error('PPTX slide master has no independent declaration');
      const theme = rels(part).find(relation => relation.type === type('theme'))?.resolvedTarget;
      if (theme && !hasExternalUse(new Set([theme]), [...owned])) owned.add(theme);
      removeNode(masterList, declared);
      updateOoxmlRelationships(entries, mainPart, { removeIds: [master.relationshipId] });
      mainChanged = true;
      removeParts(owned);
      record('delete', part);
      return;
    }
    const preserve = command.kind === 'presentation.setSlideMasterPreserve';
    if (preserve && typeof command.preserve !== 'boolean') throw new TypeError('PPTX preserve flag must be a boolean');
    const changed = preserve
      ? set(root(document), 'preserve', command.preserve ? '1' : undefined)
      : rename(document, command.name);
    if (changed) { save(part, document); record('property', part, preserve ? 'preserve' : 'name') }
  }

  function editMasterFonts() {
    const master = required(inspection.parts.slideMasters, command.masterPartPath, 'slide master');
    const theme = rels(master.partPath).find(relation => relation.type === type('theme'));
    if (!theme) throw new Error('PPTX master has no independent theme font scheme');
    const document = load(theme.resolvedTarget);
    const scheme = child(child(root(document), 'themeElements', dml), 'fontScheme', dml);
    if (!scheme) throw new Error('PPTX theme font scheme is missing');
    let changed = command.name !== undefined && set(scheme, 'name', validatedName(command.name));
    for (const family of ['major', 'minor']) {
      const collection = child(scheme, family + 'Font', dml);
      for (const [property, localName] of THEME_FONT_SCRIPTS) {
        const requested = Object.entries(command.fonts ?? {}).find(([key]) => key === family + property)?.[1];
        if (requested === undefined) continue;
        if (typeof requested !== 'string' || requested.length > 255 || /[\u0000-\u001f]/u.test(requested)) {
          throw new TypeError('Invalid PPTX theme font name');
        }
        const face = child(collection, localName, dml);
        if (!face) throw new Error('Incomplete PPTX theme font scheme');
        changed = set(face, 'typeface', requested.trim()) || changed;
      }
    }
    if (!changed) return;
    let destination = theme.resolvedTarget;
    if (plan ? plan.parts.length > 0 : hasExternalUse(new Set([destination]), [master.partPath])) {
      destination = privateTheme(master.partPath);
      updateOoxmlRelationships(entries, master.partPath, { upsert: [{
        ...theme, target: relativeTarget(master.partPath, destination),
      }] });
    }
    save(destination, document);
    record('property', master.partPath, 'themeFonts');
  }

  function setPresentationTheme() {
    const { partPath } = required(inspection.parts.themes, command.themePartPath, 'theme');
    const available = [...inspection.parts.slideMasters, ...inspection.parts.notesMasters, ...inspection.parts.handoutMasters];
    const targets = plan?.masterPaths ?? (command.masterPartPath ? [command.masterPartPath] : undefined);
    for (const master of targets ? targets.map((path: string) => required(available, path, 'master')) : inspection.parts.slideMasters) {
      const current = rels(master.partPath).find(relation => relation.type === type('theme'));
      if (current?.resolvedTarget === partPath) continue;
      if (command.component) {
        if (!current) throw new Error('Cannot change a theme component without a base theme');
        const document = load(current.resolvedTarget);
        const slot = ({ colors: 'clrScheme', fonts: 'fontScheme', effects: 'fmtScheme' } as Record<string, string>)[command.component];
        const source = root(load(partPath));
        const schemes = child(source, 'themeElements', dml);
        const donor = child(schemes, slot, dml);
        const destination = child(root(document), 'themeElements', dml);
        const previousScheme = child(destination, slot, dml);
        if (!schemes || !destination || !donor || !previousScheme || !slot) throw new Error('Missing PPTX theme component: ' + command.component);
        const replacement = structuredClone(donor);
        // Prefixes on the imported subtree can be inherited from either ancestor.
        for (const ancestor of [schemes, source]) {
          for (const attr of ancestor.attributes) {
            if (attr.name.namespaceUri === OOXML_NAMESPACE.xmlns && !replacement.attributes.some(item =>
              item.name.namespaceUri === OOXML_NAMESPACE.xmlns && item.name.localName === attr.name.localName)) {
              replacement.attributes.push(attr);
            }
          }
        }
        let output = current.resolvedTarget;
        if (plan ? plan.parts.length : hasExternalUse(new Set([output]), [master.partPath])) {
          output = privateTheme(master.partPath);
          updateOoxmlRelationships(entries, master.partPath, { upsert: [{
            ...current, target: relativeTarget(master.partPath, output),
          }] });
        }
        const relationships = rels(current.resolvedTarget);
        const imports = new Map<string, import('@mokrew/document/opc/ooxml/index').OoxmlRelationshipMutation>();
        for (const node of [replacement, ...allDescendants(replacement)]) {
          for (const attr of node.attributes) {
            if (attr.name.namespaceUri !== rel || !attr.value) continue;
            const link = rels(partPath).find(item => item.id === attr.value);
            if (!link) throw new Error('Missing PPTX theme resource: ' + attr.value);
            const existing = relationships.find(item => item.type === link.type && item.targetMode === link.targetMode
              && item.resolvedTarget === link.resolvedTarget && (link.targetMode !== 'External' || item.target === link.target));
            if (!existing && !imports.has(link.id)) {
              imports.set(link.id, { ...link, id: allocateRelationshipId([...relationships, ...imports.values()]),
                target: link.targetMode === 'External' ? link.target : relativeTarget(output, link.resolvedTarget) });
            }
            const assigned = existing?.id ?? imports.get(link.id)?.id;
            if (!assigned) throw new Error('Missing PPTX imported relationship: ' + link.id);
            attr.value = assigned;
          }
        }
        if (imports.size) updateOoxmlRelationships(entries, output, { upsert: [...imports.values()] });
        destination.children.splice(destination.children.indexOf(previousScheme), 1, replacement);
        save(output, document);
        record('property', master.partPath, command.component);
        continue;
      }
      if (current) updateOoxmlRelationships(entries, master.partPath, { upsert: [{
        id: current.id, type: current.type, target: relativeTarget(master.partPath, partPath),
      }] });
      else addRelation(master.partPath, partPath, 'theme');
      record('property', master.partPath, 'theme');
    }
  }

  function editMasterPalette() {
    const master = required(inspection.parts.slideMasters, command.masterPartPath, 'slide master');
    const theme = rels(master.partPath).find(relation => relation.type === type('theme'));
    if (!theme) throw new Error('PPTX master has no theme palette');
    if (!command.colors || typeof command.colors !== 'object' || isList(command.colors)) {
      throw new TypeError('PPTX theme colors must be an object');
    }
    const document = load(theme.resolvedTarget);
    const scheme = child(child(root(document), 'themeElements', dml), 'clrScheme', dml);
    if (!scheme) throw new Error('PPTX theme color scheme is missing');
    let changed = false;
    for (const [role, value] of Object.entries(command.colors)) {
      if (!THEME_COLOR_ROLES.has(role)) throw new TypeError('Unknown PPTX color role ' + role);
      const slot = child(scheme, role, dml);
      if (!slot) throw new Error('Incomplete PPTX theme color scheme: ' + role);
      const color = validateColor(value as string | undefined).slice(1);
      const current = child(slot, 'srgbClr', dml);
      if (attributes(current, 'val') === color && !elementChildrenInNamespace(current, undefined, dml).length) continue;
      const previous = elementChildrenInNamespace(slot, undefined, dml)[0];
      const replacement = a('srgbClr', [plain('val', color)]);
      if (previous) slot.children.splice(slot.children.indexOf(previous), 1, replacement);
      else slot.children.unshift(replacement);
      changed = true;
    }
    if (!changed) return;
    let destination = theme.resolvedTarget;
    if (plan ? plan.parts.length > 0 : hasExternalUse(new Set([destination]), [master.partPath])) {
      destination = privateTheme(master.partPath);
      updateOoxmlRelationships(entries, master.partPath, { upsert: [{
        ...theme, target: relativeTarget(master.partPath, destination),
      }] });
    }
    save(destination, document);
    record('property', master.partPath, 'themePalette');
  }

  function replacePresentationFonts() {
    const from = command.all === true ? null : pptxTypefaceKey(validatedName(command.from));
    const destination = validatedName(command.to);
    for (const part of previous.keys()) {
      if (command.partPaths && !command.partPaths.includes(part)) continue;
      if (!pptxTypefacePart(part, ooxmlContentTypeForPart(packageModel.contentTypes, part))) continue;
      const document = load(part);
      const parent = root(document);
      if (!pptxTypefaceRoot(parent)) continue;
      let changed = false;
      for (const element of allDescendants(parent)) {
        const family = pptxTypefaceAttribute(element)?.value;
        if (family !== undefined && pptxMatchesTypeface(family, from)) {
          changed = set(element, 'typeface', destination) || changed;
        }
      }
      if (changed) { save(part, document); record('property', part, 'typeface') }
    }
  }

  function editLayout() {
    const adding = command.kind === 'presentation.addSlideLayout';
    const layout = adding ? undefined : required(inspection.parts.slideLayouts, command.layoutPartPath, 'slide layout');
    const part = layout?.partPath ?? allocatePart('slideLayouts', 'slideLayout');
    const masterPath = adding ? command.masterPartPath : rels(part).find(item => item.type === type('slideMaster'))?.resolvedTarget;
    const master = required(inspection.parts.slideMasters, masterPath, 'slide master');
    const masterDocument = load(master.partPath);
    const masterRoot = root(masterDocument);
    const list = child(masterRoot, 'sldLayoutIdLst');
    const layoutRels = rels(master.partPath).filter(relation => relation.type === type('slideLayout'));
    const relation = layoutRels.find(item => item.resolvedTarget === part);
    const declared = elements(list, 'sldLayoutId').find(node => getOoxmlAttribute(node, rel, 'id') === relation?.id);
    if (adding) {
      const name = validatedName(command.name);
      blankLayout(part, master.partPath, name, 'cust');
      const target = list ?? p('sldLayoutIdLst', [ns('p', pml)]);
      if (!list) insertBeforeNamedChildren(masterRoot, target, ['transition', 'timing', 'hf', 'txStyles', 'extLst']);
      target.children.push(declaration('sldLayoutId', allocatedIds()(), addRelation(master.partPath, part, 'slideLayout')));
      save(master.partPath, masterDocument);
      record('insert', part);
    } else if (command.kind === 'presentation.moveSlideLayout') {
      const ordered = elements(list, 'sldLayoutId');
      const current = declared ? ordered.indexOf(declared) : -1;
      const destination = command.position;
      if (!declared || !list || current < 0 || typeof destination !== 'number' || !Number.isSafeInteger(destination) || destination < 0 || destination >= ordered.length) {
        throw new RangeError('PPTX layout position is outside the slide master');
      }
      if (plan?.layoutOrder) {
        const key = (node: OoxmlXmlElement) => getOoxmlAttribute(node, rel, 'id') ?? '';
        const targets = new Set(plan.layoutOrder);
        const members = new Map(ordered.filter(node => targets.has(key(node))).map(node => [key(node), node]));
        if (members.size !== targets.size) throw new Error('PPTX planned layout order no longer names the same declarations');
        const positions = ordered.filter(node => members.has(key(node))).map(node => list.children.indexOf(node));
        for (const [index, id] of plan.layoutOrder.entries()) {
          const declaration = members.get(id);
          if (!declaration) throw new Error('Missing PPTX slide layout declaration: ' + id);
          list.children[itemAt(positions, index)] = declaration;
        }
        save(master.partPath, masterDocument);
        record('move', part);
      } else if (current !== destination) {
        removeNode(list, declared);
        insertElementAt(list, 'sldLayoutId', destination, declared);
        save(master.partPath, masterDocument);
        record('move', part);
      }
    } else if (command.kind === 'presentation.deleteSlideLayout') {
      if (hasExternalUse(new Set([part]), [master.partPath])) throw new Error('A PPTX slide layout in use cannot be deleted');
      if (declared) { removeNode(list, declared); save(master.partPath, masterDocument) }
      if (relation) updateOoxmlRelationships(entries, master.partPath, { removeIds: [relation.id] });
      removeParts([part]);
      record('delete', part);
    } else {
      const document = load(part);
      if (rename(document, command.name)) { save(part, document); record('property', part, 'name') }
    }
  }

  function placeholderNode(shape: OoxmlXmlElement) {
    const metadata = elements(shape).find(node => ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr'].includes(node.name.localName));
    return child(child(metadata, 'nvPr'), 'ph');
  }
  function editPlaceholder() {
    const { partPath } = required(inspection.parts.slideLayouts, command.layoutPartPath, 'slide layout');
    const document = load(partPath);
    const slideRoot = root(document);
    const adding = command.kind === 'presentation.addLayoutPlaceholder';
    const shapes = allShapeNodes(slideRoot);
    const kind = command.type;
    if ((adding || kind !== undefined) && (!kind || !PPTX_LAYOUT_PLACEHOLDER_TYPES.has(kind))) throw new TypeError('Invalid PPTX placeholder type');
    const bounds = command.bounds === undefined && !adding ? undefined : validateBounds(command.bounds);
    if (adding && kind) {
      const tree = child(child(slideRoot, 'cSld'), 'spTree');
      if (!tree || !bounds) throw new Error('PPTX placeholder requires a shape tree and bounds');
      const indices = shapes.map(shape => placeholderNode(shape)).filter(Boolean).map(node => Number(attributes(node, 'idx') ?? '0'));
      const shapeId = plan?.placeholder?.shapeId ?? Math.max(1, ...shapes.map(shapeIdentity).map(Number).filter(Number.isSafeInteger)) + 1;
      const placeholderId = plan?.placeholder?.index ?? Math.max(0, ...indices.filter(Number.isSafeInteger)) + 1;
      if (shapes.some(shape => shapeIdentity(shape) === String(shapeId)) || indices.includes(placeholderId)) {
        throw new Error('PPTX planned layout placeholder identity is already in use');
      }
      const shape = p('sp', [ns('p', pml), ns('a', dml)], [
        p('nvSpPr', [], [
          p('cNvPr', [plain('id', shapeId), plain('name', 'Placeholder ' + placeholderId)]),
          p('cNvSpPr', [], [a('spLocks', [plain('noGrp', 1)])]),
          p('nvPr', [], [p('ph', [plain('type', kind), plain('idx', placeholderId), ...(command.vertical ? [plain('orient', 'vert')] : [])])]),
        ]),
        p('spPr', [], [transformElement(bounds, profile)]),
        p('txBody', [], [a('bodyPr', command.vertical ? [plain('vert', 'eaVert')] : []), a('lstStyle'), a('p')]),
      ]);
      insertBeforeNamedChildren(tree, shape, ['extLst']);
      save(partPath, document);
      record('insert', partPath, 'placeholder');
      return;
    }
    const shape = requiredShape(slideRoot, command.shapeId);
    const metadata = placeholderNode(shape);
    if (!metadata) throw new Error('PPTX design placeholder was not found');
    if (bounds === undefined && kind === undefined) throw new TypeError('PPTX placeholder update requires a type or bounds');
    let changed = kind !== undefined && set(metadata, 'type', kind);
    if (bounds) {
      const graph = shape.name.localName === 'graphicFrame';
      const props = graph ? shape : child(shape, 'spPr');
      const previous = child(props, 'xfrm', graph ? pml : dml);
      const next = transformElement(bounds, profile, graph ? 'p' : 'a', graph ? pml : dml);
      next.attributes.push(ns('a', dml));
      if (graph) next.attributes.push(ns('p', pml));
      for (const property of ['rot', 'flipH', 'flipV']) {
        const value = attributes(previous, property);
        if (value !== undefined) next.attributes.push(plain(property, value));
      }
      if (previous && props) props.children.splice(props.children.indexOf(previous), 1, next);
      else if (props) insertBeforeNamedChildren(props, next, graph ? ['graphic'] : ['prstGeom', 'custGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst']);
      else insertBeforeNamedChildren(shape, p('spPr', [ns('p', pml)], [next]), ['style', 'txBody', 'extLst']);
      changed = true;
    }
    if (changed) { save(partPath, document); record('property', partPath, kind === undefined ? 'placeholderBounds' : 'placeholderType') }
  }

  switch (command.kind) {
    case 'presentation.addSlideMaster': addMaster(false); break;
    case 'presentation.duplicateSlideMaster': addMaster(true); break;
    case 'presentation.renameSlideMaster':
    case 'presentation.deleteSlideMaster':
    case 'presentation.setSlideMasterPreserve': editMaster(); break;
    case 'presentation.setSlideMasterFonts': editMasterFonts(); break;
    case 'presentation.addSlideLayout':
    case 'presentation.moveSlideLayout':
    case 'presentation.renameSlideLayout':
    case 'presentation.deleteSlideLayout': editLayout(); break;
    case 'presentation.addLayoutPlaceholder':
    case 'presentation.setLayoutPlaceholder': editPlaceholder(); break;
    case 'presentation.setSlideBackground': {
      const target = command.layoutPartPath !== undefined
        ? required(inspection.parts.slideLayouts, command.layoutPartPath, 'slide layout')
        : required(inspection.parts.slideMasters, command.masterPartPath, 'slide master');
      const slideDocument = load(target.partPath);
      applyPptxSlideBackgroundEdit(entries, command, undefined, {
        entries, inspection, slide: target, slideDocument, slideRoot: root(slideDocument),
      } as Parameters<typeof applyPptxSlideBackgroundEdit>[3]);
      record('property', target.partPath, 'background');
      break;
    }
    case 'presentation.setPresentationTheme': setPresentationTheme(); break;
    case 'presentation.setSlideMasterPalette': editMasterPalette(); break;
    case 'presentation.replacePresentationFonts': replacePresentationFonts(); break;
  }
  if (!changes.length) return { entries: previous, changes };
  if (plan && (partPosition !== plan.parts.length || idPosition !== plan.ids.length)) {
    throw new Error('PPTX design write did not consume the current AST allocation');
  }
  if (mainChanged) save(mainPart, main);
  if (Object.keys(contentTypes).length) updateOoxmlContentTypes(entries, { overrides: contentTypes });
  return { entries, changes };
}

export function isPptxMasterDesignDeletion(edit: DesignEvent) {
  return edit.command?.kind === 'presentation.deleteSlideMaster' || edit.command?.kind === 'presentation.deleteSlideLayout';
}

export function writePptxMasterDesign(entries: Map<string, Uint8Array>, ast: PresentationSnapshot, edit: DesignEvent) {
  return writeDesignEvent(entries, ast, edit);
}

export function writePptxThemeDesign(entries: Map<string, Uint8Array>, ast: PresentationSnapshot, edit: DesignEvent) {
  return writeDesignEvent(entries, ast, edit);
}

export function writePptxPlaceholderTransformReset(entries: Map<string, Uint8Array>, slideId: string, shapeId: string) {
  const { slide, slideDocument, slideRoot, inspection } = slideEditContext(entries, slideId);
  const profile = inspection.profile;
  const shape = requiredShape(slideRoot, shapeId);
  const props = firstChildInNamespace(shape, 'spPr', profile.presentationml);
  const transform = firstChildInNamespace(props, 'xfrm', profile.drawingml);
  if (!transform) return;
  removeNode(props, transform);
  writeArchiveText(entries, slide.partPath, serializeOoxmlXml(slideDocument));
}

function required<T extends { partPath: string }>(records: readonly T[], partPath: string | undefined, label: string) {
  const record = records.find(record => record.partPath === partPath);
  if (!record) throw new Error('PPTX ' + label + ' was not found: ' + String(partPath));
  return record;
}

function validatedName(name: string | undefined) {
  if (typeof name !== 'string' || !name.trim() || name.trim().length > 255) throw new TypeError('PPTX master and layout names must contain 1–255 characters');
  return name.trim();
}

function partKey(part: string) {
  return decodeURIComponent(part).normalize('NFC').toLocaleLowerCase('en-US');
}

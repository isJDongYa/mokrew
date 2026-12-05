// @ts-nocheck
import { randomUUID } from 'node:crypto';
import { posix as path } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allocateRelationshipId, allDescendants, allShapeNodes, deletePart, elementChildrenInNamespace, firstChildInNamespace, insertBeforeNamedChildren,
  insertElementAt, relativeTarget, relationshipPart, removeNode, root, shapeIdentity, textElement, transformElement, validateBounds, validateColor,
} from '../presentation/editorXmlSupport.js';
import { inspectPptxPackage, pptxRelationshipsFor } from '../presentation/package.js';
import { createPptxDiagramFromSelection } from '../presentation/diagramCreation.js';
import { editPptxDiagram } from '../presentation/diagramModel.js';
import { applyPptxSlideBackgroundEdit } from '../presentation/editorTextTransition.js';
import { setSlideLayout } from '../presentation/editorSlideLifecycle.js';
import { PPTX_HANDOUT_COUNTS, resolvePptxSlidePlaceholders } from '../presentation/presentationModel.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';

const PLACEHOLDERS = new Set(['title', 'body', 'ctrTitle', 'subTitle', 'dt', 'sldNum', 'ftr', 'hdr', 'obj', 'chart', 'tbl',
  'clipArt', 'dgm', 'media', 'sldImg', 'pic']);
const MASTER_START = 2_147_483_648;
const PART_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.';
const THEME_FONT_SCRIPTS = [['Latin', 'latin'], ['EastAsian', 'ea'], ['ComplexScript', 'cs']];
const THEME_COLOR_ROLES = new Set(['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3',
  'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']);
const DRAWING_FONT_ELEMENTS = new Set(['latin', 'ea', 'cs', 'sym', 'font', 'buFont']);

export const pptxSlideDesignCommands = new Set([
  'presentation.addSlideMaster', 'presentation.duplicateSlideMaster', 'presentation.renameSlideMaster',
  'presentation.deleteSlideMaster', 'presentation.setSlideMasterPreserve',
  'presentation.addSlideLayout', 'presentation.moveSlideLayout', 'presentation.renameSlideLayout',
  'presentation.deleteSlideLayout', 'presentation.addLayoutPlaceholder', 'presentation.setLayoutPlaceholder',
  'presentation.setSlideMasterFonts', 'presentation.setSlideLayout', 'presentation.resetSlidePlaceholders',
  'presentation.setAuxiliaryMasterPlaceholder', 'presentation.setHandoutLayout',
  'presentation.setPrintProperties', 'presentation.setSlideBackgroundImage', 'presentation.setDiagramNodeText',
  'presentation.insertDiagramNode', 'presentation.changeDiagramNodeLevel', 'presentation.splitDiagramShapes',
  'presentation.setDiagramLayout', 'presentation.setDiagramPalette', 'presentation.resetDiagramStyle',
  'presentation.convertListToDiagram', 'presentation.convertPicturesToDiagram',
  'presentation.setHandoutPaper', 'presentation.setSlideFooter',
  'presentation.setPresentationTheme', 'presentation.setSlideMasterPalette', 'presentation.replacePresentationFonts',
]);

export function editPptxSlideDesign(previous, ast, command) {
  const entries = new Map(previous);
  const inspection = inspectPptxPackage(previous);
  const { profile, packageModel } = inspection;
  const { presentationml: pml, drawingml: dml, relationshipAttributes: rel } = profile;
  const p = (name, attributes = [], children = []) => ooxmlElement(ooxmlName('p', name, pml), attributes, children);
  const a = (name, attributes = [], children = []) => ooxmlElement(ooxmlName('a', name, dml), attributes, children);
  const ns = (prefix, value) => ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value });
  const plain = (name, value) => ({ name: ooxmlName('', name, ''), value: String(value) });
  const child = (parent, name, namespace = pml) => firstChildInNamespace(parent, name, namespace);
  const elements = (parent, name) => elementChildrenInNamespace(parent, name, pml);
  const rels = part => pptxRelationshipsFor(packageModel, part);
  const type = kind => profile.documentRelationships + '/' + kind;
  const attributes = (name, value) => getOoxmlAttribute(name, '', value);
  const mainPart = inspection.parts.presentation;
  const main = load(mainPart);
  const mainRoot = root(main);
  const masterList = child(mainRoot, 'sldMasterIdLst');
  const occupiedParts = new Set([...entries.keys()].map(partKey));
  const contentTypes = {};
  const changes = [];
  let mainChanged = false;

  function load(part) {
    return parseOoxmlXml(readArchiveText(entries, part), part);
  }
  function save(part, document) {
    writeArchiveText(entries, part, serializeOoxmlXml(document));
  }
  function set(node, name, value) {
    if (attributes(node, name) === value) return false;
    setOoxmlAttribute(node, ooxmlName('', name, ''), value);
    return true;
  }
  function allocatePart(folder, stem) {
    let suffix = 1;
    let part;
    do { part = path.join(path.dirname(mainPart), folder, stem + suffix++ + '.xml') }
    while (occupiedParts.has(partKey(part)) || occupiedParts.has(partKey(relationshipPart(part))));
    occupiedParts.add(partKey(part));
    occupiedParts.add(partKey(relationshipPart(part)));
    return part;
  }
  function addRelation(owner, destination, kind) {
    const id = allocateRelationshipId(rels(owner));
    updateOoxmlRelationships(entries, owner, { upsert: [{ id, type: type(kind), target: relativeTarget(owner, destination) }] });
    return id;
  }
  function declaration(name, id, relationshipId) {
    return p(name, [ns('p', pml), ns('r', rel), plain('id', id), { name: ooxmlName('r', 'id', rel), value: relationshipId }]);
  }
  function registerMaster(master, id) {
    const list = masterList ?? p('sldMasterIdLst', [ns('p', pml)]);
    if (!masterList) insertBeforeNamedChildren(mainRoot, list, ['notesMasterIdLst', 'handoutMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz']);
    list.children.push(declaration('sldMasterId', id, addRelation(mainPart, master, 'slideMaster')));
    mainChanged = true;
  }
  function allocatedIds() {
    const used = new Set();
    for (const node of elements(masterList, 'sldMasterId')) used.add(Number(attributes(node, 'id')));
    for (const master of inspection.parts.slideMasters) {
      const list = child(root(load(master.partPath)), 'sldLayoutIdLst');
      for (const node of elements(list, 'sldLayoutId')) used.add(Number(attributes(node, 'id')));
    }
    return () => {
      let id = MASTER_START;
      while (used.has(id)) id++;
      if (id > 4_294_967_295) throw new Error('PPTX master and layout IDs are exhausted');
      used.add(id);
      return id;
    };
  }
  function shapeTree() {
    return p('spTree', [], [
      p('nvGrpSpPr', [], [p('cNvPr', [plain('id', 1), plain('name', '')]), p('cNvGrpSpPr'), p('nvPr')]), p('grpSpPr'),
    ]);
  }
  function document(kind, name, attributes, elementsAfter) {
    return { kind: 'document', children: [p(kind, [ns('p', pml), ns('a', dml), ...attributes],
      [p('cSld', [plain('name', name)], [shapeTree()]), ...elementsAfter])] };
  }
  function blankLayout(part, master, name, layoutType) {
    save(part, document('sldLayout', name, [plain('type', layoutType)], [p('clrMapOvr', [], [a('masterClrMapping')])]));
    contentTypes[part] = PART_TYPE + 'slideLayout+xml';
    addRelation(part, master, 'slideMaster');
  }
  function copyRelations(from, to, replacements) {
    const relationships = rels(from).map(relation => {
      if (relation.targetMode === 'External') return relation;
      const targetPart = relation.resolvedTarget.replace(/[?#].*$/u, '');
      return { ...relation, target: relativeTarget(to, replacements.get(targetPart) ?? targetPart) + relation.resolvedTarget.slice(targetPart.length) };
    });
    if (relationships.length) updateOoxmlRelationships(entries, to, { upsert: relationships });
  }
  function copyTheme(base, replacements) {
    const theme = rels(base).find(relation => relation.type === type('theme'));
    if (!theme) return;
    const copied = allocatePart('theme', 'theme');
    const original = theme.resolvedTarget;
    if (!previous.has(original)) throw new Error('PPTX slide master theme is missing');
    entries.set(copied, previous.get(original));
    contentTypes[copied] = ooxmlContentTypeForPart(packageModel.contentTypes, original);
    replacements.set(original, copied);
    copyRelations(original, copied, replacements);
    return copied;
  }
  function defaultTheme() {
    const part = allocatePart('theme', 'theme');
    const colorScheme = {
      dk1: '000000', lt1: 'FFFFFF', dk2: '203040', lt2: 'E8EFF5',
      accent1: '156082', accent2: 'E97132', accent3: '196B24', accent4: '0F9ED5', accent5: 'A02B93', accent6: '4EA72E',
      hlink: '0563C1', folHlink: '954F72',
    };
    const name = [plain('name', 'mokrew')];
    const colors = a('clrScheme', name, Object.entries(colorScheme)
      .map(([key, color]) => a(key, [], [a('srgbClr', [plain('val', color)])])));
    const fontSet = family => a(family + 'Font', [], [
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
  function record(kind, design, property) {
    const nodeId = typeof design === 'string' && design.startsWith('pptx:') ? design : 'pptx:design:' + design;
    changes.push(Object.freeze({ kind, nodeId, ...(property ? { property } : {}) }));
  }
  function removeParts(parts) {
    for (const part of parts) {
      deletePart(entries, part);
      contentTypes[part] = null;
    }
  }
  function hasExternalUse(parts, exceptions = []) {
    return packageModel.relationshipSets.some(set => !parts.has(set.sourcePart) && !exceptions.includes(set.sourcePart)
      && set.relationships.some(relation => relation.targetMode === 'Internal' && parts.has(relation.resolvedTarget.replace(/[?#].*$/u, ''))));
  }
  function rename(document, name) {
    return set(child(root(document), 'cSld'), 'name', validatedName(name));
  }

  function addMaster(duplicate) {
    const name = validatedName(command.name);
    const base = command.masterPartPath || duplicate
      ? required(inspection.parts.slideMasters, command.masterPartPath ?? inspection.parts.slideMasters[0]?.partPath, 'slide master')
      : inspection.parts.slideMasters[0];
    const master = allocatePart('slideMasters', 'slideMaster');
    const allocateId = allocatedIds();
    const id = allocateId();
    const replacements = new Map(base ? [[base.partPath, master]] : []);
    const theme = (base && copyTheme(base.partPath, replacements)) ?? (duplicate ? undefined : defaultTheme());
    const layouts = duplicate ? base.layoutPartPaths : [];
    for (const layout of layouts) replacements.set(layout, allocatePart('slideLayouts', 'slideLayout'));
    if (duplicate) {
      const copied = load(base.partPath);
      const list = child(root(copied), 'sldLayoutIdLst');
      for (const own of elements(list, 'sldLayoutId')) set(own, 'id', String(allocateId()));
      rename(copied, name);
      save(master, copied);
      copyRelations(base.partPath, master, replacements);
      for (const original of layouts) {
        const layout = replacements.get(original);
        entries.set(layout, previous.get(original));
        contentTypes[layout] = ooxmlContentTypeForPart(packageModel.contentTypes, original);
        copyRelations(original, layout, replacements);
      }
    } else {
      const layout = allocatePart('slideLayouts', 'slideLayout');
      const colors = ['bg1:lt1', 'tx1:dk1', 'bg2:lt2', 'tx2:dk2', 'accent1:accent1', 'accent2:accent2', 'accent3:accent3',
        'accent4:accent4', 'accent5:accent5', 'accent6:accent6', 'hlink:hlink', 'folHlink:folHlink']
        .map(entry => entry.split(':')).map(([key, value]) => plain(key, value));
      const layoutRel = 'rId1';
      const list = p('sldLayoutIdLst', [], [declaration('sldLayoutId', allocateId(), layoutRel)]);
      save(master, document('sldMaster', name, [], [p('clrMap', colors), list]));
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
        const requested = command.fonts?.[family + property];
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
    if (hasExternalUse(new Set([destination]), [master.partPath])) {
      destination = copyTheme(master.partPath, new Map());
      updateOoxmlRelationships(entries, master.partPath, { upsert: [{
        ...theme, target: relativeTarget(master.partPath, destination),
      }] });
    }
    save(destination, document);
    record('property', master.partPath, 'themeFonts');
  }

  function setPresentationTheme() {
    const { partPath } = required(inspection.parts.themes, command.themePartPath, 'theme');
    for (const master of inspection.parts.slideMasters) {
      const current = rels(master.partPath).find(relation => relation.type === type('theme'));
      if (current?.resolvedTarget === partPath) continue;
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
    if (!command.colors || typeof command.colors !== 'object' || Array.isArray(command.colors)) {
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
      const color = validateColor(value).slice(1);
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
    if (hasExternalUse(new Set([destination]), [master.partPath])) {
      destination = copyTheme(master.partPath, new Map());
      updateOoxmlRelationships(entries, master.partPath, { upsert: [{
        ...theme, target: relativeTarget(master.partPath, destination),
      }] });
    }
    save(destination, document);
    record('property', master.partPath, 'themePalette');
  }

  function replacePresentationFonts() {
    const from = validatedName(command.from).normalize('NFC').toLowerCase();
    const destination = validatedName(command.to);
    const namespaces = new Set([dml, pml, profile.chart]);
    for (const part of previous.keys()) {
      const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, part) ?? '';
      if (!/(?:presentationml\.|drawingml\.|\.theme(?:Override)?\+xml$)/u.test(contentType) || !part.endsWith('.xml')) continue;
      const document = load(part);
      const parent = root(document);
      if (!parent || !namespaces.has(parent.name.namespaceUri)) continue;
      let changed = false;
      for (const element of allDescendants(parent)) {
        if (element.name.namespaceUri !== dml || !DRAWING_FONT_ELEMENTS.has(element.name.localName)) continue;
        const family = attributes(element, 'typeface');
        if (family?.trim().normalize('NFC').toLowerCase() === from) {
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
      const current = ordered.indexOf(declared);
      const destination = command.position;
      if (current < 0 || !Number.isSafeInteger(destination) || destination < 0 || destination >= ordered.length) {
        throw new RangeError('PPTX layout position is outside the slide master');
      }
      if (current !== destination) {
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

  function placeholderNode(shape) {
    const metadata = elements(shape).find(node => ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr'].includes(node.name.localName));
    return child(child(metadata, 'nvPr'), 'ph');
  }
  function editPlaceholder() {
    const auxiliary = command.kind === 'presentation.setAuxiliaryMasterPlaceholder';
    const { partPath } = auxiliary
      ? required([...inspection.parts.notesMasters, ...inspection.parts.handoutMasters], command.masterPartPath, 'notes or handout master')
      : required(inspection.parts.slideLayouts, command.layoutPartPath, 'slide layout');
    const document = load(partPath);
    const slideRoot = root(document);
    const adding = command.kind === 'presentation.addLayoutPlaceholder';
    const shapes = allShapeNodes(slideRoot);
    const kind = command.type;
    if ((adding || kind !== undefined) && !PLACEHOLDERS.has(kind)) throw new TypeError('Invalid PPTX placeholder type');
    const bounds = command.bounds === undefined && !adding ? undefined : validateBounds(command.bounds);
    if (adding) {
      const tree = child(child(slideRoot, 'cSld'), 'spTree');
      const indices = shapes.map(shape => placeholderNode(shape)).filter(Boolean).map(node => Number(attributes(node, 'idx') ?? '0'));
      const shapeId = Math.max(1, ...shapes.map(shapeIdentity).map(Number).filter(Number.isSafeInteger)) + 1;
      const placeholderId = Math.max(0, ...indices.filter(Number.isSafeInteger)) + 1;
      const shape = p('sp', [ns('p', pml), ns('a', dml)], [
        p('nvSpPr', [], [
          p('cNvPr', [plain('id', shapeId), plain('name', 'Placeholder ' + placeholderId)]),
          p('cNvSpPr', [], [a('spLocks', [plain('noGrp', 1)])]),
          p('nvPr', [], [p('ph', [plain('type', kind), plain('idx', placeholderId)])]),
        ]),
        p('spPr', [], [transformElement(bounds, profile)]),
        p('txBody', [], [a('bodyPr'), a('lstStyle'), a('p')]),
      ]);
      insertBeforeNamedChildren(tree, shape, ['extLst']);
      save(partPath, document);
      record('insert', partPath, 'placeholder');
      return;
    }
    const shape = shapes.find(node => shapeIdentity(node) === command.shapeId);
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
      if (previous) props.children.splice(props.children.indexOf(previous), 1, next);
      else if (props) insertBeforeNamedChildren(props, next, graph ? ['graphic'] : ['prstGeom', 'custGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst']);
      else insertBeforeNamedChildren(shape, p('spPr', [ns('p', pml)], [next]), ['style', 'txBody', 'extLst']);
      changed = true;
    }
    if (changed) { save(partPath, document); record('property', partPath, kind === undefined ? 'placeholderBounds' : 'placeholderType') }
  }

  function setHandoutLayout() {
    const master = required(inspection.parts.handoutMasters, command.masterPartPath, 'handout master');
    if (!PPTX_HANDOUT_COUNTS.includes(command.count)) throw new TypeError('PPTX handout layout accepts 1, 2, 3, 4, 6 or 9 slides per page');
    setPrintProperties({ printWhat: 'handouts' + command.count }, master.partPath, 'printLayout');
  }

  function setHandoutPaper() {
    const master = required(inspection.parts.handoutMasters, command.masterPartPath, 'handout master');
    const { width, height } = command;
    if (![width, height].every(value => Number.isSafeInteger(value) && value >= 914_400 && value <= 51_206_400)) {
      throw new RangeError('PPTX paper dimensions must be between 1 and 56 inches');
    }
    const oldSize = ast.presentation.notesSize;
    if (width === oldSize.width && height === oldSize.height) return;
    const current = child(mainRoot, 'notesSz');
    const paper = current ?? p('notesSz');
    if (!current) insertBeforeNamedChildren(mainRoot, paper, ['smartTags', 'embeddedFontLst', 'custShowLst', 'photoAlbum',
      'custDataLst', 'kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst']);
    set(paper, 'cx', String(width));
    set(paper, 'cy', String(height));
    mainChanged = true;
    const scaleX = width / oldSize.width;
    const scaleY = height / oldSize.height;
    const paperParts = new Set([...inspection.parts.notesMasters, ...inspection.parts.handoutMasters]
      .map(part => part.partPath).concat(ast.presentation.slides.map(slide => slide.notes?.partPath).filter(Boolean)));
    for (const part of paperParts) {
      const document = load(part);
      const tree = child(child(root(document), 'cSld'), 'spTree');
      let changed = false;
      for (const shape of elements(tree)) {
        const transform = shape.name.localName === 'graphicFrame' ? child(shape, 'xfrm')
          : child(child(shape, shape.name.localName === 'grpSp' ? 'grpSpPr' : 'spPr'), 'xfrm', dml);
        for (const [kind, x, y] of [['off', 'x', 'y'], ['ext', 'cx', 'cy']]) {
          const target = child(transform, kind, dml);
          if (!target) continue;
          for (const [key, factor] of [[x, scaleX], [y, scaleY]]) {
            const value = attributes(target, key);
            if (value !== undefined && Number.isFinite(Number(value))) {
              changed = set(target, key, String(Math.round(Number(value) * factor))) || changed;
            }
          }
        }
      }
      if (changed) save(part, document);
    }
    record('property', master.partPath, 'paperSize');
  }

  function setSlideFooter() {
    const slides = ast.presentation.slides;
    const index = slides.findIndex(slide => slide.id === command.slideId);
    const slide = slides[index];
    if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
    if (command.showNumber !== undefined && typeof command.showNumber !== 'boolean') throw new TypeError('Invalid PPTX slide number setting');
    const footer = command.footer;
    if (footer !== undefined && footer !== null && (typeof footer !== 'string' || !footer.trim() || footer.length > 512 || /[\x00-\x1f]/u.test(footer))) {
      throw new TypeError('PPTX footer must contain 1–512 printable characters');
    }
    const values = [['sldNum', command.showNumber === false ? null : command.showNumber && String(ast.presentation.properties.firstSlideNumber + index)],
      ['ftr', footer]];
    const document = load(slide.partPath);
    const tree = child(child(root(document), 'cSld'), 'spTree');
    const layout = ast.presentation.layouts.find(item => item.partPath === slide.layout?.partPath);
    const master = ast.presentation.masters.find(item => item.partPath === slide.master?.partPath);
    const { width, height } = ast.presentation.slideSize;
    for (const [kind, value] of values) {
      if (value === undefined) continue;
      const existing = elements(tree, 'sp').find(shape => attributes(placeholderNode(shape), 'type') === kind);
      if (value === null) {
        if (existing) { removeNode(tree, existing); record('delete', slide.partPath, kind) }
        continue;
      }
      const numbered = kind === 'sldNum';
      const field = a('fld', [plain('id', '{' + randomUUID().toUpperCase() + '}'), plain('type', 'slidenum')], [textElement(value, profile)]);
      const styled = a('r', [], [a('rPr', [plain('sz', 1200)]), textElement(value, profile)]);
      const source = [...(layout?.effectiveElements ?? layout?.elements ?? []), ...(master?.elements ?? [])]
        .find(shape => shape.placeholder?.type === kind && shape.bounds?.width && shape.bounds?.height);
      if (existing) {
        const previous = slide.elements.find(item => item.placeholder?.type === kind);
        if (numbered && previous?.textBody?.paragraphs.some(paragraph => paragraph.runs.some(run => run.fieldType === 'slidenum'))) continue;
        if (!numbered && previous?.text === value) continue;
        let body = child(existing, 'txBody');
        if (!body) {
          body = p('txBody', [], [a('bodyPr'), a('lstStyle')]);
          insertBeforeNamedChildren(existing, body, ['extLst']);
        }
        const firstParagraph = child(body, 'p', dml);
        const props = child(firstParagraph, 'pPr', dml);
        const runProps = child(child(firstParagraph, 'r', dml), 'rPr', dml);
        if (!numbered && runProps) styled.children[0] = runProps;
        for (const previous of elementChildrenInNamespace(body, 'p', dml)) removeNode(body, previous);
        body.children.push(a('p', [], [...(props ? [props] : []), numbered ? field : styled]));
        record('property', slide.partPath, kind);
        continue;
      }
      const shapeId = Math.max(1, ...allShapeNodes(root(document)).map(shapeIdentity).map(Number).filter(Number.isSafeInteger)) + 1;
      const bounds = source?.bounds ?? {
        x: Math.round(width * (numbered ? .86 : .07)), y: Math.round(height * .9),
        width: Math.round(width * (numbered ? .09 : .76)), height: Math.round(height * .075),
      };
      const placeholder = [plain('type', kind)];
      if (source?.placeholder?.index !== undefined) placeholder.push(plain('idx', source.placeholder.index));
      const shape = p('sp', [], [
        p('nvSpPr', [], [p('cNvPr', [plain('id', shapeId), plain('name', numbered ? 'Slide Number' : 'Footer')]),
          p('cNvSpPr'), p('nvPr', [], [p('ph', placeholder)])]),
        p('spPr', [], [transformElement(bounds, profile)]),
        p('txBody', [], [a('bodyPr', [plain('anchor', 'ctr')]), a('lstStyle'),
          a('p', [], [a('pPr', [plain('algn', numbered ? 'r' : 'l')], [a('defRPr', [plain('sz', 1200)])]), numbered ? field : styled])]),
      ]);
      insertBeforeNamedChildren(tree, shape, ['extLst']);
      record('insert', slide.partPath, kind);
    }
    if (changes.length) save(slide.partPath, document);
  }

  function setPrintProperties(values, subject = mainPart, property = 'printProperties') {
    const attributes = [];
    if (values.printWhat !== undefined) {
      const outputs = ['slides', 'notes', 'outline', ...PPTX_HANDOUT_COUNTS.map(count => 'handouts' + count)];
      if (!outputs.includes(values.printWhat)) throw new TypeError('Invalid PPTX print output selection');
      attributes.push(['prnWhat', values.printWhat]);
    }
    if (values.colorMode !== undefined) {
      if (!['clr', 'gray', 'bw'].includes(values.colorMode)) throw new TypeError('Invalid PPTX print color');
      attributes.push(['clrMode', values.colorMode]);
    }
    if (values.printHiddenSlides !== undefined) {
      if (typeof values.printHiddenSlides !== 'boolean') throw new TypeError('Invalid PPTX print hidden slides setting');
      attributes.push(['hiddenSlides', values.printHiddenSlides ? '1' : '0']);
    }
    const part = inspection.parts.presentationProperties?.partPath ?? allocatePart('', 'presProps');
    const exists = entries.has(part);
    const document = exists ? load(part) : { children: [p('presentationPr', [ns('p', pml)])] };
    const settings = root(document);
    const print = child(settings, 'prnPr') ?? p('prnPr', [ns('p', pml)]);
    const changed = attributes.map(([field, value]) => set(print, field, value)).some(Boolean);
    if (!changed) return;
    if (!child(settings, 'prnPr')) {
      insertBeforeNamedChildren(settings, print, ['showPr', 'clrMru', 'extLst']);
    }
    save(part, document);
    if (!exists) {
      addRelation(mainPart, part, 'presProps');
      contentTypes[part] = PART_TYPE + 'presProps+xml';
    }
    record('property', subject, property);
  }

  function resetSlide() {
    const slide = ast.presentation.slides.find(slide => slide.id === command.slideId);
    if (!slide) throw new Error('PPTX slide was not found');
    const layout = ast.presentation.layouts.find(item => item.partPath === slide.layout?.partPath);
    const master = ast.presentation.masters.find(item => item.partPath === slide.master?.partPath);
    const document = load(slide.partPath);
    let changed = false;
    for (const shape of allShapeNodes(root(document))) {
      const meta = placeholderNode(shape);
      if (!meta) continue;
      const type = attributes(meta, 'type') ?? 'body';
      const index = Number(attributes(meta, 'idx') ?? '0');
      const [reference] = resolvePptxSlidePlaceholders([{ placeholder: { type, index }, transformExplicit: false }],
        layout?.elements ?? [], master?.elements ?? []);
      if (!reference.transformExplicit) continue;
      const graph = shape.name.localName === 'graphicFrame';
      const props = graph ? shape : child(shape, 'spPr');
      const xfrm = child(props, 'xfrm', graph ? pml : dml);
      if (!xfrm) continue;
      if (graph) {
        const transform = transformElement(reference.bounds, profile, 'p', pml);
        transform.attributes.push(ns('a', dml), ns('p', pml));
        props.children.splice(props.children.indexOf(xfrm), 1, transform);
      } else removeNode(props, xfrm);
      changed = true;
    }
    if (changed) { save(slide.partPath, document); record('property', 'pptx:slide:' + slide.id, 'placeholderBounds') }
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
    case 'presentation.setLayoutPlaceholder':
    case 'presentation.setAuxiliaryMasterPlaceholder': editPlaceholder(); break;
    case 'presentation.setHandoutLayout': setHandoutLayout(); break;
    case 'presentation.setHandoutPaper': setHandoutPaper(); break;
    case 'presentation.setSlideFooter': setSlideFooter(); break;
    case 'presentation.setPrintProperties': setPrintProperties(command); break;
    case 'presentation.convertListToDiagram':
    case 'presentation.convertPicturesToDiagram': {
      const id = createPptxDiagramFromSelection(entries, ast, command);
      record('replace', 'pptx:slide:' + command.slideId + ':shape:' + id, 'diagram');
      break;
    }
    case 'presentation.setDiagramNodeText':
    case 'presentation.insertDiagramNode':
    case 'presentation.changeDiagramNodeLevel':
    case 'presentation.splitDiagramShapes':
    case 'presentation.setDiagramLayout':
    case 'presentation.setDiagramPalette':
    case 'presentation.resetDiagramStyle':
      if (editPptxDiagram(entries, ast, command)) record('property', 'pptx:slide:' + command.slideId + ':shape:' + command.shapeId, 'diagram');
      break;
    case 'presentation.setSlideBackgroundImage': {
      const slide = ast.presentation.slides.find(item => item.id === command.slideId);
      if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
      if (command.background === null && slide.directBackground?.fill?.kind !== 'image') break;
      applyPptxSlideBackgroundEdit(entries, command);
      record('property', 'pptx:slide:' + slide.id, 'background');
      break;
    }
    case 'presentation.setPresentationTheme': setPresentationTheme(); break;
    case 'presentation.setSlideMasterPalette': editMasterPalette(); break;
    case 'presentation.replacePresentationFonts': replacePresentationFonts(); break;
    case 'presentation.setSlideLayout': {
      const slide = ast.presentation.slides.find(slide => slide.id === command.slideId);
      setSlideLayout(entries, command);
      if (slide?.layout?.partPath !== command.layoutPartPath) record('property', 'pptx:slide:' + slide.id, 'layout');
      break;
    }
    case 'presentation.resetSlidePlaceholders': resetSlide(); break;
  }
  if (!changes.length) return { entries: previous, ast, result: { changed: false, changedNodeIds: [] } };
  if (mainChanged) save(mainPart, main);
  if (Object.keys(contentTypes).length) updateOoxmlContentTypes(entries, { overrides: contentTypes });
  validatePptxPackageForSave(entries);
  const next = parsePptxPresentationAst(entries);
  const meta = createNodeMeta({ ...next.meta, dirtyState: 'modified' });
  const changedNodeIds = Object.freeze(changes.map(change => change.nodeId));
  const changedParts = [...new Set([...previous.keys(), ...entries.keys()])].filter(part => previous.get(part) !== entries.get(part));
  return {
    entries, ast: Object.freeze({ ...next, meta, dirtyNodeIds: changedNodeIds, presentation: Object.freeze({ ...next.presentation, meta }) }),
    result: Object.freeze({ changed: true, changedNodeIds, changedParts: Object.freeze(changedParts), structuralChanges: Object.freeze(changes),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }) }),
  };
}

function required(records, partPath, label) {
  const record = records.find(record => record.partPath === partPath);
  if (!record) throw new Error('PPTX ' + label + ' was not found: ' + String(partPath));
  return record;
}

function validatedName(name) {
  if (typeof name !== 'string' || !name.trim() || name.trim().length > 255) throw new TypeError('PPTX master and layout names must contain 1–255 characters');
  return name.trim();
}

function partKey(part) {
  return decodeURIComponent(part).normalize('NFC').toLocaleLowerCase('en-US');
}

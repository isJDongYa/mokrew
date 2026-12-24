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
import { optionalField, omitUndefined, isList } from '@mokrew/contracts/field-values';
import type {DesignPart} from '../presentation/presentationModel.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot, PresentationTheme } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { normalizeSlideBackground } from '../presentation/slideBackground.js';
import { pptxSourceGraph } from '../ast/sourceGraph.js';
import { isDeepStrictEqual } from 'node:util';
import { posix } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import {
  PPTX_DEFAULT_DESIGN_COLOR_MAP, PPTX_DEFAULT_DESIGN_COLORS, PPTX_DESIGN_FONT_FIELDS, PPTX_DESIGN_FONT_TOKENS,
  PPTX_DESIGN_MASTER_ID_MAX, PPTX_DESIGN_MASTER_ID_MIN, PPTX_LAYOUT_PLACEHOLDER_TYPES,
} from '../ast/masterDesign.js';
import { pptxLayoutBindings } from '../ast/placeholder.js';
import { pptxAuthoredElementsForLayout } from '../ast/slideLayout.js';
import { copyPptxThemeProjection, pptxTableStyleThemeKey } from '../presentation/drawingModel.js';
import { relationshipPart, validateBounds } from '../presentation/editorXmlSupport.js';
import { pptxPartReference, resolvePptxSlidePlaceholders } from '../presentation/presentationModel.js';
import { refreshPptxLayoutText } from './slideLayout.js';
import { copyPptxTextBodies, projectPptxLayoutMarkup } from './textRange.js';

const EMPTY = Object.freeze([]);
type DesignFields = Partial<Pick<PresentationSnapshot['presentation'], 'masters' | 'layouts' | 'themes' | 'slides' | 'tableStyles'>>;
type DesignExtra = Partial<Pick<PresentationSnapshot, 'textInheritance' | 'masterDesignIdentities' | 'dirtyFields' |
  'textBodiesBySlide' | 'resourcePaths' | 'resourceMimeTypes'>>;
type DesignChange = Readonly<{
  kind: string;
  nodeId: string;
  property?: string;
  before?: PresentationDrawing['bounds'] | PresentationSlide['background'];
  after?: PresentationDrawing['bounds'] | PresentationSlide['background'];
}>;
export type PptxDesignPlan = ReturnType<typeof newPptxDesignPlan> & {
  masterSamples?: ReturnType<typeof sampleMasterPlaceholders>;
  layoutOrder?: readonly string[];
  placeholder?: { shapeId: number; index: number };
};
type DesignUpdate = (kind: string, partPath: string, property: string | undefined,
  changes: DesignFields, extra?: DesignExtra) => ReturnType<typeof finish>;

export function editPptxAstMasterDesign(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  const { presentation } = ast;
  const { masters, layouts } = presentation;
  const master = masters.find((part) => part.partPath === command.masterPartPath);
  const layout = layouts.find((part) => part.partPath === command.layoutPartPath);
  const plan: PptxDesignPlan = newPptxDesignPlan(ast);
  const update: DesignUpdate = (kind, partPath, property, changes, extra = {}) =>
    finish(ast, { ...changes }, [{ kind, nodeId: 'pptx:design:' + partPath, ...(property ? { property } : {}) }], command, plan, extra);
  const replaceMaster = (next: PresentationSnapshot['presentation']['masters'][number]) =>
    Object.freeze(masters.map((item) => item === master ? next : item));
  const replaceLayout = (next: PresentationSnapshot['presentation']['layouts'][number]) =>
    Object.freeze(layouts.map((item) => item === layout ? next : item));

  switch (command.kind) {
    case 'presentation.setSlideBackground': {
      if (command.slideId !== undefined || (command.layoutPartPath !== undefined) === (command.masterPartPath !== undefined)) {
        throw new TypeError('PPTX background requires exactly one target');
      }
      const isLayout = command.layoutPartPath !== undefined;
      const target = isLayout ? requirePart(layout, command.layoutPartPath, 'slide layout')
        : requirePart(master, command.masterPartPath, 'slide master');
      const scheme = command.background && 'scheme' in command.background ? command.background.scheme : undefined;
      const color = scheme && target.theme?.colors?.[target.theme.colorMap?.[scheme] ?? scheme];
      if (scheme && !color) throw new TypeError('PPTX design background theme color does not exist');
      const fill = command.background === null ? null : normalizeSlideBackground(color ? { ...command.background, color } : command.background);
      const background = fill ? Object.freeze({ kind: 'properties', fill }) : undefined;
      if (isDeepStrictEqual(background, target.background)) return unchanged(ast);
      const patch = omitUndefined({ background, themeSource: Object.freeze(omitUndefined({ useMasterMapping: false, ...target.themeSource, background: undefined })) });
      const nextLayouts = isLayout && layout ? replaceLayout(Object.freeze({ ...layout, ...patch })) : layouts;
      const nextMasters = !isLayout && master ? replaceMaster(Object.freeze({ ...master, ...patch })) : masters;
      const slides = Object.freeze(presentation.slides.map((slide: PresentationSlide) => {
        if ((isLayout ? slide.layout : slide.master)?.partPath !== target.partPath) return slide;
        const parent = nextMasters.find((m) => m.partPath === slide.master?.partPath);
        const template = nextLayouts.find((l) => l.partPath === slide.layout?.partPath);
        const inheritedBackground = template?.background ?? parent?.background ??
          Object.freeze({ kind: 'properties', fill: Object.freeze({ kind: 'solid', color: '#FFFFFF' }) });
        const inheritedBackgroundOrigin = template?.background ? 'layout' : parent?.background ? 'master' : 'default';
        return Object.freeze({ ...slide, inheritedBackground, inheritedBackgroundOrigin,
          background: slide.directBackground ?? inheritedBackground,
          backgroundOrigin: slide.directBackground ? 'slide' : inheritedBackgroundOrigin });
      }));
      return finish(ast, { layouts: nextLayouts, masters: nextMasters, slides },
        [{ kind: 'property', nodeId: 'pptx:design:' + target.partPath, property: 'background',
          ...optionalField('before', target.background), ...optionalField('after', background) }], { ...command, background: fill }, plan);
    }
    case 'presentation.addSlideMaster':
    case 'presentation.duplicateSlideMaster': {
      const duplicate = command.kind === 'presentation.duplicateSlideMaster';
      const sourcePath = duplicate ? command.masterPartPath : command.masterPartPath || undefined;
      const original = sourcePath === undefined ? masters[0] : requirePart(master, sourcePath, 'slide master');
      if (duplicate && !original) throw new Error('PPTX slide master was not found');
      const name = designName(command.name);
      const partPath = plan.part('slideMasters', 'slideMaster');
      const id = plan.id();
      const themeSource = findTheme(presentation, original?.theme?.partPath);
      const themePartPath = themeSource || !duplicate ? plan.part('theme', 'theme') : undefined;
      const theme = themePartPath ? themeSource ? copyPptxThemeProjection(themeSource, { partPath: themePartPath }) : defaultTheme(themePartPath) : undefined;
      const masterTheme = theme ? copyPptxThemeProjection(theme, { colorMap: duplicate ? original?.theme?.colorMap ?? PPTX_DEFAULT_DESIGN_COLOR_MAP : PPTX_DEFAULT_DESIGN_COLOR_MAP }) : undefined;
      const ownedLayouts = duplicate && original ? original.layoutPartPaths.map((part: string) => requirePart(layouts.find((item) => item.partPath === part), part, 'slide layout')) : [];
      const newLayoutParts = (duplicate ? ownedLayouts : [undefined]).map(() => plan.part('slideLayouts', 'slideLayout'));
      function layoutPart(index: number) {
        const path = newLayoutParts[index];
        if (!path) throw new Error('Missing PPTX layout allocation');
        return path;
      }
      const declarations = duplicate ? ownedLayouts.map((part, index: number) => {
        const from = original?.layoutDeclarations.find((item) => item.partPath === part.partPath);
        if (!from) throw new Error('PPTX slide layout has no owning relationship: ' + part.partPath);
        return Object.freeze({ ...from, partPath: layoutPart(index), ...(from.id ? { id: String(plan.id()) } : {}) });
      }) : [Object.freeze({ id: String(plan.id()), partPath: layoutPart(0), relationshipId: 'rId1' })];
      if (command.sampleLanguage !== undefined) {
        if (duplicate || !['zh', 'en'].includes(command.sampleLanguage)) throw new TypeError('Invalid master sample language');
        plan.masterSamples = sampleMasterPlaceholders(presentation.slideSize, command.sampleLanguage);
      }
      const nextMaster = Object.freeze({ ...(duplicate && original ? original : emptyDesign()), id: String(id),
        ...(plan.masterSamples ? { elements: plan.masterSamples } : {}),
        relationshipId: plan.relation(ast.source.presentationPart, partPath, 'Master' + id), name, partPath,
        ...(masterTheme ? { theme: masterTheme } : {}), layoutPartPaths: Object.freeze(newLayoutParts), layoutDeclarations: Object.freeze(declarations),
      });
      const stagedLayouts = duplicate ? ownedLayouts.map((from, index) => {
        const declaration = declarations[index];
        if (!declaration) throw new Error('Missing PPTX layout declaration');
        const { partPath, relationshipId, id } = declaration;
        const layoutTheme = from.theme && theme ? copyPptxThemeProjection(from.theme, { ...optionalField('partPath', theme.partPath) }) : from.theme;
        return withLayoutProjection(Object.freeze(omitUndefined({ ...from, partPath, relationshipId, id, theme: layoutTheme })), nextMaster);
      }) : [blankLayout(nextMaster, declarations[0], 'Blank', 'blank', plan)];
      const clonedStyles = { ...ast.textInheritance?.parts };
      const identities = { ...ast.masterDesignIdentities };
      if (duplicate && original) {
        const originalStyles = clonedStyles[original.partPath];
        if (originalStyles) clonedStyles[partPath] = originalStyles;
        for (const [index, source] of ownedLayouts.entries()) {
          const styles = clonedStyles[source.partPath], identity = identities[source.partPath];
          if (styles) clonedStyles[layoutPart(index)] = styles;
          if (identity) identities[layoutPart(index)] = identity;
        }
      }
      return update('insert', partPath, undefined, { masters: Object.freeze([...masters, nextMaster]),
        layouts: Object.freeze([...layouts, ...stagedLayouts]), themes: theme ? Object.freeze([...presentation.themes, theme]) : presentation.themes,
      }, { textInheritance: Object.freeze({ ...ast.textInheritance, parts: Object.freeze(clonedStyles) }),
        masterDesignIdentities: Object.freeze(identities) });
    }
    case 'presentation.renameSlideMaster': {
      if (!master) throw new Error('PPTX slide master was not found: ' + String(command.masterPartPath));
      const name = designName(command.name);
      if (master.name === name) return unchanged(ast);
      const renamed = Object.freeze({ ...master, name });
      const masterReference = pptxPartReference(renamed);
      return update('property', master.partPath, 'name', { masters: replaceMaster(renamed),
        layouts: Object.freeze(layouts.map((part) => part.master?.partPath === master.partPath ? Object.freeze({ ...part, master: masterReference }) : part)),
        slides: Object.freeze(presentation.slides.map((slide: PresentationSlide) => slide.master?.partPath === master.partPath ? Object.freeze({ ...slide, master: masterReference }) : slide)),
      });
    }
    case 'presentation.setSlideMasterPreserve': {
      if (!master) throw new Error('PPTX slide master was not found: ' + String(command.masterPartPath));
      if (typeof command.preserve !== 'boolean') throw new TypeError('PPTX preserve flag must be a boolean');
      if (master.preserve === command.preserve) return unchanged(ast);
      return update('property', master.partPath, 'preserve', { masters: replaceMaster(Object.freeze({ ...master, preserve: command.preserve })) });
    }
    case 'presentation.deleteSlideMaster': {
      if (!master) throw new Error('PPTX slide master was not found: ' + String(command.masterPartPath));
      if (!master.relationshipId) throw new Error('PPTX slide master has no independent declaration');
      const owners = new Set([master.partPath, ...master.layoutPartPaths]);
      if (presentation.slides.some((slide: PresentationSlide) => slide.master?.partPath === master.partPath || owners.has(slide.layout?.partPath ?? ''))
        || externallyUsed(ast, owners, [ast.source.presentationPart], true)) throw new Error('A PPTX slide master in use cannot be deleted');
      const themePart = master.theme?.partPath;
      const keepTheme = !themePart || [...masters, ...presentation.notesMasters, ...presentation.handoutMasters]
        .some(part => part !== master && part.theme?.partPath === themePart) || externallyUsed(ast, new Set([themePart]), [...owners]);
      return update('delete', master.partPath, undefined, { masters: Object.freeze(masters.filter((part) => part !== master)),
        layouts: Object.freeze(layouts.filter((part) => !owners.has(part.partPath))),
        themes: keepTheme ? presentation.themes : Object.freeze(presentation.themes.filter((part) => part.partPath !== themePart)),
      });
    }
    case 'presentation.addSlideLayout': {
      if (!master) throw new Error('PPTX slide master was not found: ' + String(command.masterPartPath));
      const name = designName(command.name);
      const partPath = plan.part('slideLayouts', 'slideLayout');
      const id = plan.id();
      const declaration = Object.freeze({ partPath, id: String(id), relationshipId: plan.relation(master.partPath, partPath, 'Layout' + id) });
      const child = blankLayout(master, declaration, name, 'cust', plan);
      const next = withDeclarations(master, [...master.layoutDeclarations, declaration]);
      return update('insert', partPath, undefined, { masters: replaceMaster(next), layouts: Object.freeze([...layouts, child]) });
    }
    case 'presentation.moveSlideLayout':
    case 'presentation.deleteSlideLayout': {
      if (!layout) throw new Error('PPTX slide layout was not found: ' + String(command.layoutPartPath));
      const owner = requirePart(masters.find((part) => part.partPath === layout.master?.partPath), layout.master?.partPath, 'slide master');
      const declarations = [...owner.layoutDeclarations];
      const index = declarations.findIndex(part => part.partPath === layout.partPath);
      const deleting = command.kind === 'presentation.deleteSlideLayout';
      if (deleting) {
        if (presentation.slides.some((slide: PresentationSlide) => slide.layout?.partPath === layout.partPath)
          || externallyUsed(ast, new Set([layout.partPath]), [owner.partPath], true)) throw new Error('A PPTX slide layout in use cannot be deleted');
        if (index >= 0) declarations.splice(index, 1);
      } else {
        const { position } = command;
        const declared = declarations.filter(part => part.id);
        const selected = declarations[index];
        if (!selected?.id || typeof position !== 'number' || !Number.isSafeInteger(position) || position < 0 || position >= declared.length) {
          throw new RangeError('PPTX layout position is outside the slide master');
        }
        if (index === position) return unchanged(ast);
        declarations.splice(index, 1);
        declarations.splice(position, 0, selected);
        plan.layoutOrder = Object.freeze(declarations.filter(part => part.id).map(part => part.relationshipId));
      }
      const next = withDeclarations(owner, declarations);
      return update(deleting ? 'delete' : 'move', layout.partPath, undefined, {
        masters: Object.freeze(masters.map((part) => part === owner ? next : part)),
        ...(deleting ? { layouts: Object.freeze(layouts.filter((part) => part !== layout)) } : {}),
      });
    }
    case 'presentation.renameSlideLayout': {
      if (!layout) throw new Error('PPTX slide layout was not found: ' + String(command.layoutPartPath));
      const name = designName(command.name);
      if (layout.name === name) return unchanged(ast);
      const next = Object.freeze({ ...layout, name });
      const layoutReference = pptxPartReference(next);
      return update('property', layout.partPath, 'name', { layouts: replaceLayout(next), slides: Object.freeze(presentation.slides
        .map((slide) => slide.layout?.partPath === layout.partPath ? Object.freeze({ ...slide, layout: layoutReference }) : slide)) });
    }
    case 'presentation.addLayoutPlaceholder':
    case 'presentation.setLayoutPlaceholder': {
      if (!layout) throw new Error('PPTX slide layout was not found: ' + String(command.layoutPartPath));
      const adding = command.kind === 'presentation.addLayoutPlaceholder';
      const type = command.type;
      if ((adding || type !== undefined) && (!type || !PPTX_LAYOUT_PLACEHOLDER_TYPES.has(type))) throw new TypeError('Invalid PPTX placeholder type');
      const bounds = command.bounds === undefined && !adding ? undefined : validateBounds(command.bounds);
      if (!bounds && type === undefined) throw new TypeError('PPTX placeholder update requires a type or bounds');
      const reserved = ast.masterDesignIdentities[layout.partPath];
      let elements: typeof layout.elements;
      let masterDesignIdentities = ast.masterDesignIdentities;
      if (adding && type) {
        const drawingIds = [...(reserved?.shapeIds ?? []), ...layout.elements.map((shape: PresentationDrawing) => shape.id)].map(Number);
        const indices = [...(reserved?.indices ?? []), ...layout.elements.flatMap((shape: PresentationDrawing) => shape.placeholder ? [shape.placeholder.index] : [])];
        // The max unsigned placeholder index is the reserved field sentinel, not an authored slot.
        const shapeId = nextUnsigned(drawingIds, 1);
        const titleWithoutSlot = (type === 'title' || type === 'ctrTitle') && !indices.includes(0);
        const index = titleWithoutSlot ? 0 : nextUnsigned(indices.filter((index): index is number => index !== undefined && index !== 0xffffffff), 0, 0xfffffffe);
        plan.placeholder = Object.freeze({ shapeId, index });
        if (command.vertical !== undefined && (typeof command.vertical !== 'boolean' || !['obj','body'].includes(type))) {
          throw new TypeError('Vertical placeholders require a content or text slot');
        }
        if (!bounds) throw new Error('PPTX placeholder bounds are required');
        elements = Object.freeze([...layout.elements, newPlaceholder(shapeId, index, type, bounds, command.vertical)]);
        masterDesignIdentities = Object.freeze({ ...masterDesignIdentities, [layout.partPath]: Object.freeze({
          shapeIds: Object.freeze([...new Set([...(reserved?.shapeIds ?? []), String(shapeId)])]),
          indices: Object.freeze([...new Set([...(reserved?.indices ?? []), index])]),
        }) });
      } else {
        let target: PresentationDrawing | undefined;
        elements = updateShapeTree(layout.elements, shape => {
          if (shape.id !== command.shapeId || !shape.placeholder) return shape;
          target = shape;
          if ((!bounds || shape.transformExplicit && isDeepStrictEqual(bounds, shape.bounds)) && (type === undefined || type === shape.placeholder.type)) return shape;
          return Object.freeze({ ...shape, ...(bounds ? { bounds, transformExplicit: true } : {}),
            ...(type === undefined ? {} : { placeholder: Object.freeze({ ...shape.placeholder, type }) }) });
        });
        if (!target) throw new Error('PPTX design placeholder was not found');
        if (elements === layout.elements) return unchanged(ast);
      }
      const owner = masters.find((part) => part.partPath === layout.master?.partPath);
      const next = withLayoutProjection(Object.freeze({ ...layout, elements }), owner);
      const nativeBodies = { ...ast.textBodiesBySlide };
      let dirtyFields = ast.dirtyFields;
      const resources = new Map<string, string | undefined>();
      const addResource = (part: string, mime?: string) => { if (part) resources.set(part, mime); return part; };
      const slides = Object.freeze(presentation.slides.map((slide: PresentationSlide) => {
        if (slide.layout?.partPath !== layout.partPath) return slide;
        const authored = pptxAuthoredElementsForLayout(slide, layout, owner, ast.dirtyFields);
        if (type === undefined) return projectSlidePlaceholders(slide, authored, next, owner);
        const native = copyPptxTextBodies(ast, slide);
        const markup = projectPptxLayoutMarkup(ast, slide, native, slide.theme, sourceEntries, addResource);
        const text = refreshPptxLayoutText({ ...ast, dirtyFields }, slide, native, authored, next, owner, markup.text);
        if (text.native) nativeBodies[slide.id] = text.native;
        dirtyFields = text.dirtyFields;
        return projectSlidePlaceholders(slide, text.elements, next, owner);
      }));
      return update(adding ? 'insert' : 'property', layout.partPath,
        adding ? 'placeholder' : type === undefined ? 'placeholderBounds' : 'placeholderType', { layouts: replaceLayout(next), slides }, {
          masterDesignIdentities, dirtyFields: Object.freeze(dirtyFields), textBodiesBySlide: Object.freeze(nativeBodies),
          ...(resources.size ? {
            resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, ...resources.keys()])].sort()),
            resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes, ...Object.fromEntries([...resources].filter((entry): entry is [string, string] => Boolean(entry[1]))) }),
          } : {}),
        });
    }
    case 'presentation.setSlideMasterFonts':
      return editMasterFonts(ast, command, master, plan, update);
    case 'presentation.resetSlidePlaceholders':
      return resetSlidePlaceholders(ast, command);
  }
  return undefined;
}

export function newPptxDesignPlan(ast: PresentationSnapshot) {
  const parts: string[] = [];
  const ids: number[] = [];
  const relations: { owner: string; destination: string; id: string }[] = [];
  const designEdits = ast.structuralEdits.filter((edit) => edit.kind === 'pptx.masterDesign' || edit.kind === 'pptx.themeDesign');
  const designParts = [...ast.presentation.masters, ...ast.presentation.layouts, ...ast.presentation.themes].flatMap(part => part.partPath ?? []);
  const key = (part: string) => decodeURIComponent(part).normalize('NFC').toLocaleLowerCase('en-US');
  const reserved = new Set([...ast.source.parts.map((part) => part.partPath), ...designParts, ...designEdits.flatMap(edit => (edit.parts ?? []).filter(part => typeof part === 'string'))]
    .map(key));
  const used = new Set([
    ...ast.presentation.masters.flatMap((part) => [part.id, ...part.layoutDeclarations.map((item) => item.id)]),
    ...designEdits.flatMap(edit => edit.ids ?? []),
  ].map(Number));
  return {
    parts, ids, relations,
    part(folder: string, stem: string) {
      const root = posix.dirname(ast.source.presentationPart);
      let suffix = 1;
      let part: string;
      do { part = posix.join(root, folder, stem + suffix++ + '.xml') }
      while (reserved.has(key(part)) || reserved.has(key(relationshipPart(part))));
      parts.push(part);
      reserved.add(key(part));
      reserved.add(key(relationshipPart(part)));
      return part;
    },
    id() {
      let id = PPTX_DESIGN_MASTER_ID_MIN;
      while (used.has(id)) id++;
      if (id > PPTX_DESIGN_MASTER_ID_MAX) throw new Error('PPTX master and layout IDs are exhausted');
      used.add(id);
      ids.push(id);
      return id;
    },
    relation(owner: string, destination: string, stem: string) {
      const used = new Set([
        ...(ast.source.relationshipSets.find((set) => set.sourcePart === owner)?.relationships ?? []),
        ...designEdits.flatMap((edit) => (edit.relations ?? []).filter((relation) => relation.owner === owner)),
      ].map(relation => relation.id));
      const base = 'rIdMokrew' + stem;
      let id = base;
      for (let suffix = 1; used.has(id); suffix++) id = base + '_' + suffix;
      relations.push(Object.freeze({ owner, destination, id }));
      return id;
    },
  };
}

function finish(ast: PresentationSnapshot, fields: DesignFields, changes: readonly DesignChange[], command: PresentationEdit,
  plan: PptxDesignPlan | undefined, extra: DesignExtra = {}) {
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const changedNodeIds = Object.freeze(changes.map((change) => change.nodeId));
  let presentation: PresentationSnapshot['presentation'] = { ...ast.presentation, ...fields, meta };
  if (fields.layouts || fields.masters) {
    const layouts = new Map(presentation.layouts.map((layout) => [layout.partPath, layout]));
    const order = [...new Set([...presentation.slides.flatMap((slide: PresentationSlide) => slide.layout?.partPath ? [slide.layout.partPath] : []),
      ...presentation.masters.flatMap((master) => master.layoutPartPaths), ...layouts.keys()])];
    presentation = { ...presentation,
      layouts: Object.freeze(order.flatMap(part => { const layout = layouts.get(part); return layout ? [layout] : []; })) };
  }
  const structuralEdits = !plan ? ast.structuralEdits : Object.freeze([...ast.structuralEdits, Object.freeze({
    kind: 'pptx.masterDesign',
    command: Object.freeze({ ...command, ...(command.bounds ? { bounds: validateBounds(command.bounds) } : {}),
      ...(command.fonts ? { fonts: Object.freeze({ ...command.fonts }) } : {}) }),
    parts: Object.freeze(plan.parts), ids: Object.freeze(plan.ids), relations: Object.freeze(plan.relations),
    ...(plan.placeholder ? { placeholder: plan.placeholder } : {}),
    ...(plan.masterSamples ? { masterSamples: plan.masterSamples } : {}),
    ...(plan.layoutOrder ? { layoutOrder: plan.layoutOrder } : {}),
  })]);
  return Object.freeze({ ast: Object.freeze({ ...ast, ...extra, meta, presentation: Object.freeze(presentation), structuralEdits,
    dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
  }), changed: true, changedNodeIds, reportChangedParts: true, structuralChanges: Object.freeze(changes.map(change => Object.freeze(change))),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}
function unchanged(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: EMPTY });
}

function requirePart<T extends DesignPart>(part: T | undefined, path: string | undefined, name: string) {
  if (!part) throw new Error('PPTX ' + name + ' was not found: ' + String(path));
  return part;
}

function designName(value: string | undefined) {
  if (typeof value !== 'string' || !value.trim() || value.trim().length > 255 || /[\u0000-\u001f]/u.test(value)) {
    throw new TypeError('PPTX master and layout names must contain 1–255 characters');
  }
  return value.trim();
}

function emptyDesign() {
  return { preserve: false, showMasterShapes: true, showMasterPlaceholderAnimations: true, elements: EMPTY };
}

function withDeclarations(master: PresentationSnapshot['presentation']['masters'][number], declarations: readonly import('../presentation/package.js').PptxRelatedPart[]) {
  return Object.freeze({ ...master, layoutDeclarations: Object.freeze(declarations),
    layoutPartPaths: Object.freeze(declarations.map(part => part.partPath)) });
}

function blankLayout(master: DesignPart, declaration: import('../presentation/package.js').PptxRelatedPart | undefined, name: string, type: string, plan: ReturnType<typeof newPptxDesignPlan>) {
  if (!declaration) throw new Error('Missing PPTX layout declaration');
  plan.relations.push(Object.freeze({ owner: declaration.partPath, destination: master.partPath, id: 'rId1' }));
  return Object.freeze({ ...emptyDesign(), ...declaration, name, type, master: pptxPartReference(master),
    ...(master.theme ? { theme: master.theme } : {}), effectiveElements: EMPTY });
}

function withLayoutProjection<T extends DesignPart>(layout: T, master: DesignPart | undefined) {
  return Object.freeze({ ...layout, ...(master ? { master: pptxPartReference(master),
    effectiveElements: resolvePptxSlidePlaceholders(layout.elements, [], master.elements, {
      directPartPath: layout.partPath, masterPartPath: master.partPath,
    }),
  } : {}) });
}

function projectSlidePlaceholders(slide: PresentationSlide, directElements: readonly PresentationDrawing[], layout: DesignPart | undefined, master: DesignPart | undefined) {
  return Object.freeze({ ...slide, directElements,
    elements: resolvePptxSlidePlaceholders(directElements, layout?.elements ?? [], master?.elements ?? [], {
      directPartPath: slide.partPath, layoutPartPath: layout?.partPath, masterPartPath: master?.partPath,
    }),
  });
}

function externallyUsed(ast: PresentationSnapshot, parts: Set<string>, exceptions: string[], ignoreSlides = false) {
  const except = new Set(exceptions);
  if (ignoreSlides) for (const part of ast.source.parts) if (part.contentType?.endsWith('.slide+xml')) except.add(part.partPath);
  const index = pptxSourceGraph(ast.source);
  return [...parts].some(part => index.incoming(part).some(({ owner }) => !parts.has(owner) && !except.has(owner)));
}

function updateShapeTree(elements: readonly PresentationDrawing[], replace: (shape: PresentationDrawing) => PresentationDrawing) {
  let changed = false;
  const next = elements.map(shape => {
    const children = shape.children ? updateShapeTree(shape.children, replace) : undefined;
    const item = children && children !== shape.children ? Object.freeze({ ...shape, children }) : shape;
    const updated = replace(item);
    changed ||= updated !== shape;
    return updated;
  });
  return changed ? Object.freeze(next) : elements;
}

function nextUnsigned(values: number[], minimum: number, limit = 0xffffffff) {
  let max = minimum;
  for (const value of values) if (Number.isSafeInteger(value)) max = Math.max(max, value);
  if (max >= limit) throw new Error('PPTX layout placeholder identities are exhausted');
  return max + 1;
}

function newPlaceholder(shapeId: number, index: number, type: string, bounds: { x: number; y: number; width: number; height: number }, vertical = false) {
  return Object.freeze({ type: 'shape', id: String(shapeId), name: 'Placeholder ' + index,
    bounds, rotation: 0, flipHorizontal: false, flipVertical: false, transformExplicit: true,
    locks: Object.freeze({ noGrp: true }), placeholder: Object.freeze({ type, index, ...(vertical ? { orientation: 'vert' } : {}) }), text: '',
    textBody: Object.freeze({ text: '', paragraphs: Object.freeze([Object.freeze({ text: '', runs: EMPTY })]),
      properties: Object.freeze(vertical ? { vertical: 'east-asian-vertical' } : {}) }),
  });
}

function sampleMasterPlaceholders({ width, height }: { width: number; height: number }, language: string) {
  const zh = language === 'zh';
  function sample(index: number, type: string, top: number, extent: number, lines: string[]) {
    const bounds = Object.freeze({ x: Math.round(width * .06), y: Math.round(height * top),
      width: Math.round(width * .88), height: Math.round(height * extent) });
    const title = type === 'title';
    const paragraphs = Object.freeze(lines.map((text, level) => {
      const fontSize = Math.max(8, Math.round((title ? 40 : 30 - level * 3) * height / 6858000));
      const run = Object.freeze({ id: 'run:0', text, fontSize, language: zh ? 'zh-CN' : 'en-US' });
      return Object.freeze({ id: 'paragraph:' + level, level, text, runs: Object.freeze([run]),
        marginLeft: level * 24, alignment: 'left' });
    }));
    const text = lines.join('\n');
    return Object.freeze({ ...newPlaceholder(index + 2, index, type, bounds), text,
      textBody: Object.freeze({ text, paragraphs, properties: Object.freeze({}) }) });
  }
  return Object.freeze([
    sample(0, 'title', .06, .17, [zh ? '单击此处编辑母版标题样式' : 'Click to edit master title style']),
    sample(1, 'body', .27, .60, zh ? ['单击此处编辑母版文本样式', '第二级', '第三级', '第四级', '第五级']
      : ['Click to edit master text styles', 'Second level', 'Third level', 'Fourth level', 'Fifth level']),
  ]);
}

function defaultTheme(partPath: string) {
  return Object.freeze({ partPath, name: 'mokrew', colorSchemeName: 'mokrew', fontSchemeName: 'mokrew', formatSchemeName: 'mokrew',
    colors: Object.freeze(Object.fromEntries(Object.entries(PPTX_DEFAULT_DESIGN_COLORS).map(([role, value]) => [role, '#' + value]))),
    fonts: Object.freeze(Object.fromEntries(PPTX_DESIGN_FONT_FIELDS.map(field => [field, field.endsWith('Latin') ? 'Arial' : '']))),
    supplementalFonts: Object.freeze({ major: Object.freeze({}), minor: Object.freeze({}) }), colorVariants: EMPTY,
    effectStyles: Object.freeze([1, 2, 3].map(index => Object.freeze(omitUndefined({ index, effects: EMPTY, appearance3d: undefined })))),
  });
}

function findTheme(presentation: PresentationSnapshot['presentation'], partPath: string | undefined) {
  return presentation.themes.find((part) => part.partPath === partPath);
}

export function isPptxThemeShared(ast: PresentationSnapshot, themePart: string, sourceMaster: string) {
  const all = [...ast.presentation.masters, ...ast.presentation.notesMasters, ...ast.presentation.handoutMasters];
  const current = new Set(all.map(({ partPath }) => partPath));
  const retired = new Set(ast.structuralEdits.filter((edit) => edit.kind === 'pptx.masterDesign'
    && edit.command?.kind === 'presentation.deleteSlideMaster').map((edit) => edit.command?.masterPartPath));
  if (all.some(master => master.partPath !== sourceMaster && master.theme?.partPath === themePart)) return true;
  return pptxSourceGraph(ast.source).incoming(themePart).some(({ owner, link }) => owner !== sourceMaster
    && owner !== themePart && !retired.has(owner) && !(current.has(owner) && link.type.endsWith('/theme')));
}

function editMasterFonts(ast: PresentationSnapshot, command: PresentationEdit, master: PresentationSnapshot['presentation']['masters'][number] | undefined,
  plan: PptxDesignPlan, update: DesignUpdate) {
  if (!master) throw new Error('PPTX slide master was not found: ' + String(command.masterPartPath));
  const { presentation } = ast;
  const previous = master.theme;
  const theme = findTheme(presentation, previous?.partPath);
  if (!theme?.partPath || !theme.fonts) throw new Error('PPTX master has no independent theme font scheme');
  const name = command.name === undefined ? theme.fontSchemeName : designName(command.name);
  const values = { ...theme.fonts };
  for (const field of PPTX_DESIGN_FONT_FIELDS) {
    const value = command.fonts?.[field];
    if (value === undefined) continue;
    if (typeof value !== 'string' || value.length > 255 || /[\u0000-\u001f]/u.test(value)) throw new TypeError('Invalid PPTX theme font name');
    values[field] = value.trim();
  }
  if (name === theme.fontSchemeName && isDeepStrictEqual(values, theme.fonts)) return unchanged(ast);
  const fonts = Object.freeze(values);
  const shared = isPptxThemeShared(ast, theme.partPath, master.partPath);
  const partPath = shared ? plan.part('theme', 'theme') : theme.partPath;
  const patch = { partPath, ...optionalField('fontSchemeName', name), fonts };
  const sameTheme = (value: PresentationTheme | undefined) => value?.partPath === theme.partPath;
  const usesFonts = (value: PresentationTheme | undefined) => value?.fonts === theme.fonts;
  const projectTheme = (value: PresentationTheme | undefined) => value && sameTheme(value) ? copyPptxThemeProjection(value, usesFonts(value) ? patch : { partPath }) : value;
  const projectElements = <T extends PresentationDrawing>(elements: readonly T[], value: PresentationTheme | undefined) => usesFonts(value) ? refreshProjectedFontFaces(elements, fonts) : elements;
  const nextMaster = Object.freeze(omitUndefined({ ...master, theme: projectTheme(previous), elements: projectElements(master.elements, previous) }));
  const belongs = (part: { master?: { partPath: string } }) => part.master?.partPath === master.partPath;
  const tableThemes = { ...presentation.tableStyles?.themes };
  const slides = Object.freeze(presentation.slides.map((slide: PresentationSlide) => {
    if (!belongs(slide)) return slide;
    const theme = projectTheme(slide.theme);
    const tableStyleThemeKey = pptxTableStyleThemeKey(theme);
    const tableStyle = slide.tableStyleThemeKey && tableThemes[slide.tableStyleThemeKey];
    if (tableStyle && !tableThemes[tableStyleThemeKey]) tableThemes[tableStyleThemeKey] = tableStyle;
    return Object.freeze(omitUndefined({ ...slide, theme, tableStyleThemeKey,
      elements: projectElements(slide.elements, slide.theme), directElements: projectElements(slide.directElements, slide.theme),
      inheritedElements: projectElements(slide.inheritedElements, slide.theme),
    }));
  }));
  return update('property', master.partPath, 'themeFonts', {
    masters: Object.freeze(presentation.masters.map((part) => part === master ? nextMaster : part)),
    layouts: Object.freeze(presentation.layouts.map((part) => belongs(part) ? withLayoutProjection(Object.freeze(omitUndefined({
      ...part, theme: projectTheme(part.theme), elements: projectElements(part.elements, part.theme),
    })), nextMaster) : part)),
    slides,
    ...(presentation.tableStyles ? { tableStyles: Object.freeze({ ...presentation.tableStyles, themes: Object.freeze(tableThemes) }) } : {}),
    themes: Object.freeze(shared ? [...presentation.themes, copyPptxThemeProjection(theme, patch)]
      : presentation.themes.map((part) => part === theme ? copyPptxThemeProjection(theme, patch) : part)),
  });
}

const fontTokens = new Map<string, keyof NonNullable<PresentationTheme['fonts']>>(Object.entries(PPTX_DESIGN_FONT_TOKENS));

export function refreshProjectedFontFaces<T>(value: T, fonts: NonNullable<PresentationTheme['fonts']>): T {
  if (!value || typeof value !== 'object') return value;
  const clone = () => isList(value) ? Object.assign([], value) : { ...value };
  let next: (T & object) | undefined;
  for (const key in value) {
    if (!Object.hasOwn(value, key) || ['meta', 'source', 'placeholderSources'].includes(key)) continue;
    const item = value[key];
    const changed = refreshProjectedFontFaces(item, fonts);
    if (changed !== item) (next ??= clone())[key] = changed;
  }
  const role = 'fontFamily' in value && typeof value.fontFamily === 'string' && fontTokens.get(value.fontFamily);
  if (role) {
    const face = fonts[role];
    const current = 'resolvedFontFamily' in value ? value.resolvedFontFamily : undefined;
    if (face !== (current ?? '')) {
      next ??= clone();
      if (face) Object.assign(next, { resolvedFontFamily: face });
      else if ('resolvedFontFamily' in next) delete next.resolvedFontFamily;
    }
  }
  return next ? Object.freeze(next) : value;
}

function resetSlidePlaceholders(ast: PresentationSnapshot, command: PresentationEdit) {
  const slides = ast.presentation.slides;
  const slide = slides.find((page) => page.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found');
  const layout = ast.presentation.layouts.find((part) => part.partPath === slide.layout?.partPath);
  const master = ast.presentation.masters.find((part) => part.partPath === slide.master?.partPath);
  const direct = pptxAuthoredElementsForLayout(slide, layout, master, ast.dirtyFields);
  const dirtyFields = { ...ast.dirtyFields };
  const changes: DesignChange[] = [];
  // A master can supply the geometry of a matched layout slot. Its role
  // alone cannot establish which missing layout slot an orphan belonged to.
  const targets = new Set<PresentationDrawing>();
  for (const { bound, compatible, ambiguous, owners, shape } of pptxLayoutBindings(direct, layout?.elements ?? [], item => item.placeholder)) {
    if (ambiguous && owners.some(item => item.transformExplicit)) {
      throw new Error('Ambiguous PPTX placeholder: ' + slide.partPath + ', shapes ' + owners.map(item => item.id).join(', ')
        + ', layout ' + layout?.partPath + ', shape ' + shape.id);
    }
    if (bound && compatible && bound.transformExplicit) targets.add(bound);
  }
  const updated = updateShapeTree(direct, shape => {
    if (!targets.has(shape)) return shape;
    const own = Object.freeze({ ...shape, bounds: Object.freeze({ x: 0, y: 0, width: 0, height: 0 }),
      rotation: 0, flipHorizontal: false, flipVertical: false, transformExplicit: false });
    const [inherited] = resolvePptxSlidePlaceholders([own], layout?.elements ?? [], master?.elements ?? []);
    if (!inherited || inherited.placeholderSources?.ambiguous) throw new Error('Ambiguous PPTX placeholder for shape ' + shape.id);
    if (!inherited.transformExplicit) return shape;
    const nodeId = `pptx:shape:${slide.id}:${shape.id}`;
    const graph = ['table', 'chart', 'diagram', 'embeddedObject', 'unknownGraphic'].includes(shape.type);
    const property = graph ? 'transform' : 'resetPlaceholderTransform';
    const projected = graph ? Object.freeze(omitUndefined({ ...inherited, placeholderSources: undefined })) : own;
    if (graph && isDeepStrictEqual(projected.bounds, shape.bounds) && projected.rotation === shape.rotation
      && projected.flipHorizontal === shape.flipHorizontal && projected.flipVertical === shape.flipVertical) return shape;
    const fields = (dirtyFields[nodeId] ?? []).filter((field) => field !== 'transform' && field !== 'resetPlaceholderTransform');
    dirtyFields[nodeId] = Object.freeze([...fields, property]);
    changes.push({ kind: 'property', nodeId, property: 'placeholderBounds', before: shape.bounds, after: inherited.bounds });
    return projected;
  });
  if (!changes.length) return unchanged(ast);
  return finish(ast, { slides: Object.freeze(slides.map((page) => page === slide ? projectSlidePlaceholders(slide, updated, layout, master) : page)) },
    changes, command, undefined, { dirtyFields: Object.freeze(dirtyFields) });
}

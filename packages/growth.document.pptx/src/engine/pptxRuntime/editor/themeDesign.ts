import type {DesignPart} from '../presentation/presentationModel.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot, PresentationTheme } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { PPTX_DEFAULT_DESIGN_COLORS } from '../ast/masterDesign.js';
import { copyPptxThemeProjection, pptxTableStyleThemeKey, projectPptxSchemeColors,
  projectPptxTableStyleCatalog } from '../presentation/drawingModel.js';
import { pptxPartReference, projectPptxSlideTheme, projectPptxNotesDrawing,
  resolvePptxSlidePlaceholders } from '../presentation/presentationModel.js';
import { validateColor } from '../presentation/editorXmlSupport.js';
import { isPptxThemeShared, newPptxDesignPlan, refreshProjectedFontFaces } from './masterDesign.js';
import { projectPptxSlideDesign } from './slideLayout.js';
import { projectPptxLayoutMarkup } from './textRange.js';
import { replacePptxAstTypefaces } from './typefaces.js';

export const pptxThemeDesignCommands = new Set([
  'presentation.setPresentationTheme', 'presentation.setSlideMasterPalette', 'presentation.replacePresentationFonts',
]);

export function editPptxAstThemeDesign(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  if (command.kind === 'presentation.replacePresentationFonts') {
    const changes = replacePptxAstTypefaces(ast, command);
    if (!changes) return unchanged(ast);
    const { command: normalized, ...updated } = changes;
    return finish(ast, updated, normalized, emptyPlan(),
      ((normalized as Record<string, any>).changedSlides ?? [null]).map((id: string)=>({ nodeId:id ? 'pptx:slide:' + id : 'pptx:presentation',
        property:'typefaces', before:(normalized as Record<string, any>).from, after:normalized.to })));
  }
  const { presentation } = ast;
  const plan = newPptxDesignPlan(ast);
  if (command.kind === 'presentation.setPresentationTheme') {
    const theme = presentation.themes.find((part) => part.partPath === command.themePartPath);
    if (!theme?.partPath) throw new Error('PPTX theme was not found: ' + command.themePartPath);
    const masters = command.masterPartPath === undefined ? presentation.masters :
      [...presentation.masters, ...presentation.notesMasters, ...presentation.handoutMasters]
        .filter(master => master.partPath === command.masterPartPath);
    if (command.masterPartPath !== undefined && masters.length !== 1) throw new Error('PPTX theme target master was not found');
    if (command.component !== undefined) {
      if (!command.masterPartPath || !['colors', 'fonts', 'effects'].includes(command.component)) {
        throw new TypeError('Theme components require a specific PPTX master and a valid scheme');
      }
      const [target] = masters;
      if (!target) throw new Error('PPTX theme target master was not found');
      const base = presentation.themes.find((candidate) => candidate.partPath === target.theme?.partPath);
      if (!base?.partPath) throw new Error('Cannot change a theme component without a base theme');
      if (base === theme) return unchanged(ast);
      const fork = isPptxThemeShared(ast, base.partPath, target.partPath);
      const partPath = fork ? plan.part('theme', 'theme') : base.partPath;
      const colors = command.component === 'colors' ? theme.colors : base.colors;
      const format = command.component === 'effects' ? theme : base;
      const font = command.component === 'fonts' ? theme : base;
      const scheme = copyPptxThemeProjection(format, { ...base, partPath,
        colorSchemeName: command.component === 'colors' ? theme.colorSchemeName : base.colorSchemeName, colors,
        fontSchemeName: font.fontSchemeName, fonts: font.fonts, supplementalFonts: font.supplementalFonts,
        formatSchemeName: format.formatSchemeName, effectStyles: projectPptxSchemeColors(format.effectStyles, { colors }),
      }, true);
      const themes = Object.freeze(fork ? [...presentation.themes, scheme] :
        presentation.themes.map((t: unknown) => t === base ? scheme : t));
      const origins = ast.themeCopyOrigins ?? {};
      const themeCopyOrigins = fork ? Object.freeze({ ...origins, [partPath]: origins[base.partPath] ?? base.partPath }) : origins;
      const projected = reprojectDesign({ ...ast, themeCopyOrigins }, new Map([[target.partPath, scheme]]), themes, sourceEntries);
      return finish(ast, { ...projected, themeCopyOrigins }, command,
        { ...plan, masterPaths: Object.freeze([target.partPath]) },
        [{ nodeId: 'pptx:design:' + target.partPath, property: command.component, before: base.partPath, after: theme.partPath }]);
    }
    const affected = masters.filter((master) => master.theme?.partPath !== theme.partPath);
    if (!affected.length) return unchanged(ast);
    for (const master of affected) {
      if (!master.theme) plan.relation(master.partPath, theme.partPath, 'Theme');
    }
    const projected = reprojectDesign(ast, new Map(affected.map((master) => [master.partPath, theme])), presentation.themes, sourceEntries);
    return finish(ast, projected, command, {
      ...plan, masterPaths: Object.freeze(affected.map((master: Record<string, unknown>) => master.partPath)),
    }, affected.map((master) => ({ nodeId: 'pptx:design:' + master.partPath, property: 'theme',
      before: master.theme?.partPath, after: theme.partPath })));
  }

  const master = presentation.masters.find((part) => part.partPath === command.masterPartPath);
  if (!master) throw new Error('PPTX slide master was not found: ' + command.masterPartPath);
  const theme = presentation.themes.find((part) => part.partPath === master.theme?.partPath);
  if (!theme?.partPath) throw new Error('PPTX master has no theme palette');
  if (!command.colors || typeof command.colors !== 'object' || Array.isArray(command.colors)) {
    throw new TypeError('PPTX theme colors must be an object');
  }
  const colors = Object.fromEntries(Object.entries(command.colors).flatMap(([role, value]) => {
    if (!Object.hasOwn(PPTX_DEFAULT_DESIGN_COLORS, role)) throw new TypeError('Unknown PPTX color role ' + role);
    if (!theme.colors || !Object.hasOwn(theme.colors, role)) throw new Error('Incomplete PPTX theme color scheme: ' + role);
    const color = validateColor(value as string | undefined);
    return color === theme.colors[role] ? [] : [[role, color]];
  }));
  if (!Object.keys(colors).length) return unchanged(ast);
  const fork = isPptxThemeShared(ast, theme.partPath, master.partPath);
  const partPath = fork ? plan.part('theme', 'theme') : theme.partPath;
  const revisedColors = Object.freeze({ ...theme.colors, ...colors });
  const palette = copyPptxThemeProjection(theme, { partPath, colors: revisedColors,
    effectStyles: projectPptxSchemeColors(theme.effectStyles, { colors: revisedColors }) });
  const themes = Object.freeze(fork ? [...presentation.themes, palette]
    : presentation.themes.map((candidate: unknown) => candidate === theme ? palette : candidate));
  const origins = ast.themeCopyOrigins ?? {};
  const themeCopyOrigins = fork ? Object.freeze({ ...origins, [partPath]: origins[theme.partPath] ?? theme.partPath }) : origins;
  const projected = reprojectDesign({ ...ast, themeCopyOrigins }, new Map([[master.partPath, palette]]), themes, sourceEntries);
  return finish(ast, { ...projected, themeCopyOrigins }, { ...command, colors: Object.freeze(colors) }, plan,
    [{ nodeId: 'pptx:design:' + master.partPath, property: 'themePalette', before: theme.colors, after: revisedColors }]);
}

function reprojectDesign(ast: PresentationSnapshot, replacements: Map<string, any>, themes: readonly any[], sourceEntries: OoxmlArchiveEntries) {
  const { presentation } = ast;
  const oldMasters = new Map(presentation.masters.map((master: Record<string, unknown>) => [master.partPath, master]));
  const oldLayouts = new Map(presentation.layouts.map((layout: Record<string, unknown>) => [layout.partPath, layout]));
  const textBodies = { ...ast.textBodiesBySlide };
  const resources = new Map();
  const addResource = (part: string, mime: unknown) => { resources.set(part, mime); return part; };
  const aliases = Object.entries(ast.themeCopyOrigins ?? {}).flatMap(([destination, original]) => {
    const source = ast.source.relationshipSets.find((set) => set.sourcePart === original);
    return source ? [{ ...source, sourcePart: destination }] : [];
  });
  const design = { ...ast, source: { ...ast.source, relationshipSets: [...ast.source.relationshipSets, ...aliases] },
    presentation: { ...presentation, themes } };
  const projectPart = (part: DesignPart, master: DesignPart | undefined, base?: PresentationTheme) => {
    const theme = projectPptxSlideTheme(part.themeSource, undefined, master, base);
    const elements = projectElements(part.elements, theme);
    const background = part.themeSource?.background
      ? projectPptxLayoutMarkup(design, part, undefined, theme, sourceEntries, addResource).background(part.themeSource.background)
      : projectPptxSchemeColors(part.background, theme);
    return Object.freeze({ ...part, theme, background, elements, ...(master ? {
      master: pptxPartReference(master),
      effectiveElements: resolvePptxSlidePlaceholders(elements, [], master.elements, {
        directPartPath: part.partPath, masterPartPath: master.partPath,
      }),
    } : {}) });
  };
  const masters = new Map(presentation.masters.map((master: DesignPart) => [master.partPath, replacements.has(master.partPath)
    ? projectPart(master, undefined, replacements.get(master.partPath)) : master]));
  const auxiliary = (parts: readonly any[]) => Object.freeze(parts.map(master => replacements.has(master.partPath)
    ? projectPart(master, undefined, replacements.get(master.partPath)) : master));
  const notesMasters = auxiliary(presentation.notesMasters);
  const handoutMasters = auxiliary(presentation.handoutMasters);
  const layouts = new Map(presentation.layouts.map((layout: DesignPart & {master?: {partPath: string}}) => {
    const masterPath = layout.master?.partPath;
    return [layout.partPath, masterPath && replacements.has(masterPath) ? projectPart(layout, masters.get(masterPath)) : layout];
  }));
  let dirtyFields = ast.dirtyFields;
  const slides = Object.freeze(presentation.slides.map((slide: PresentationSlide) => {
    const masterPath = slide.master?.partPath;
    const layoutPath = slide.layout?.partPath;
    const notesMasterPath = slide.notes?.master?.partPath;
    if (notesMasterPath && replacements.has(notesMasterPath)) {
      const master = notesMasters.find(item => item.partPath === notesMasterPath);
      const notes = slide.notes;
      const theme = projectPptxSlideTheme(notes.themeSource, undefined, master, master.theme);
      const directElements = projectElements(notes.directElements ?? notes.elements ?? [], theme);
      return Object.freeze({ ...slide, notes: Object.freeze({ ...notes, theme, directElements,
        ...projectPptxNotesDrawing(directElements, master, notes.partPath, notes.showMasterShapes !== false) }) });
    }
    if (!masterPath || !replacements.has(masterPath)) return slide;
    const { nextSlide, text, resources: slideResources } = projectPptxSlideDesign({ ...design, dirtyFields }, slide,
      layoutPath ? layouts.get(layoutPath) : undefined, masters.get(masterPath), oldLayouts.get(layoutPath), oldMasters.get(masterPath), sourceEntries);
    if (text.native) textBodies[slide.id] = text.native;
    dirtyFields = text.dirtyFields;
    for (const [part, mime] of slideResources) addResource(part, mime);
    return Object.freeze({ ...nextSlide, elements: projectElements(nextSlide.elements, nextSlide.theme),
      directElements: projectElements(nextSlide.directElements, nextSlide.theme),
      ...((nextSlide as Record<string, any>).notes?.theme?.partPath && !(nextSlide as Record<string, any>).notes.master ? { notes: Object.freeze({
        ...(nextSlide as Record<string, any>).notes, theme: nextSlide.theme, elements: projectElements((nextSlide as Record<string, any>).notes.elements, nextSlide.theme),
      }) } : {}),
    });
  }));
  const tableThemes = new Map(themes.map(theme => [theme.partPath, theme]));
  for (const part of [...masters.values(), ...layouts.values(), ...slides]) {
    if ((part as {partPath:string; id:string; name:string; [key:string]:any}).theme) tableThemes.set(pptxTableStyleThemeKey((part as {partPath:string; id:string; name:string; [key:string]:any}).theme), (part as {partPath:string; id:string; name:string; [key:string]:any}).theme);
  }
  const tableStyles = projectPptxTableStyleCatalog(presentation.tableStyles?.source, tableThemes, {
    entries: sourceEntries, packageModel: design.source, addResource,
  });
  return {
    presentation: { ...presentation, themes, notesMasters, handoutMasters, masters: Object.freeze([...masters.values()]),
      layouts: Object.freeze([...layouts.values()]), slides, tableStyles },
    textBodiesBySlide: Object.freeze(textBodies), dirtyFields: Object.freeze(dirtyFields),
    ...(resources.size ? {
      resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, ...resources.keys()])].sort()),
      resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes,
        ...Object.fromEntries([...resources].filter(([, mime]) => mime)) }),
    } : {}),
  };
}

function projectElements(elements: readonly PresentationDrawing[], theme: PresentationTheme | undefined) {
  const painted = projectPptxSchemeColors(elements, theme);
  return theme?.fonts ? refreshProjectedFontFaces(painted, theme.fonts) : painted;
}

function unchanged(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}

function emptyPlan() {
  return { parts: [], ids: [], relations: [] };
}

function finish(ast: PresentationSnapshot, updated: Record<string, any>, command: PresentationEdit, plan: Record<string, any>, changes: Record<string, any>) {
  const actual = changes.map((change: Record<string, any>) => Object.freeze({ kind: 'property', ...change }));
  const changedNodeIds = Object.freeze(actual.map((change: Record<string, unknown>) => change.nodeId));
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const event = Object.freeze({ kind: 'pptx.themeDesign', command: Object.freeze({ ...command }),
    parts: Object.freeze(plan.parts), ids: Object.freeze(plan.ids), relations: Object.freeze(plan.relations),
    ...(plan.masterPaths ? { masterPaths: plan.masterPaths } : {}),
  });
  return Object.freeze({
    ast: Object.freeze({ ...ast, ...updated, meta,
      presentation: Object.freeze({ ...updated.presentation, meta }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      structuralEdits: Object.freeze([...ast.structuralEdits, event]),
    }),
    changed: true, changedNodeIds, reportChangedParts: true, structuralChanges: Object.freeze(actual),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

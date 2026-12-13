// @ts-nocheck
// Rebind path-valued AST fields only. In particular a title, formula or run
// containing a literal source file name must remain byte-for-byte identical.
const pathFields = /(?:PartPath|Part|ResourceId|PartPaths|^resourceId|^partPath|^partPaths|^resolvedTarget|^target|^tableStyleThemeKey)$/u;

export function bindImportedPresentation(donor, edit, paths, authors) {
  const linked = new Map();
  const masterIds = new Map();
  for (const declaration of edit.masters) {
    const rel = edit.relationships.find(r => r.id === declaration.relationshipId);
    const part = edit.parts.find(p => p.partPath === rel?.resolvedTarget);
    if (part) masterIds.set(part.partPath, { id: String(declaration.id), relationshipId: declaration.relationshipId });
  }
  function rebind(value, field = '') {
    if (typeof value === 'string') {
      if (field === 'locator') {
        const [part, ...suffix] = value.split('#');
        return [paths.get(part) ?? part, ...suffix].join('#');
      }
      return pathFields.test(field) ? paths.get(value) ?? value : value;
    }
    if (!value || typeof value !== 'object') return value;
    if (linked.has(value)) return linked.get(value);
    if (Array.isArray(value)) return value.map(item => rebind(item, field));
    const copy = {};
    linked.set(value, copy);
    for (const [key, item] of Object.entries(value)) {
      copy[key] = rebind(item, key);
    }
    if (masterIds.has(copy.partPath)) Object.assign(copy, masterIds.get(copy.partPath));
    return copy;
  }
  const moved = records => records.filter(item => paths.has(item.partPath)).map(item => rebind(item));
  const index = values => Object.fromEntries(Object.entries(values ?? {}).flatMap(([name, data]) =>
    paths.has(name) ? [[paths.get(name), rebind(data)]] : []));
  const deck = donor.presentation;
  const presentation = {
    slides: deck.slides.map(page => rebind(page)),
    masters: moved(deck.masters), layouts: moved(deck.layouts), themes: moved(deck.themes),
    notesMasters: moved(deck.notesMasters), tableStyles: deck.tableStyles && { ...deck.tableStyles, themes: index(deck.tableStyles.themes) },
    commentAuthors: deck.commentAuthors.filter(a => paths.has(a.partPath) || authors?.has(a.id))
      .map(a => authors?.has(a.id) ? { ...a, id: authors.get(a.id), partPath: edit.commentAuthors.partPath } : rebind(a)),
    modernCommentAuthors: moved(deck.modernCommentAuthors),
  };
  return {
    rebind, presentation, textInheritance: { parts: index(donor.textInheritance?.parts) },
    resourcePaths: donor.resourcePaths.filter(path => paths.has(path)).map(path => paths.get(path)),
    resourceMimeTypes: index(donor.resourceMimeTypes),
    textBodiesBySlide: rebind(donor.textBodiesBySlide), mediaSourcesBySlide: rebind(donor.mediaSourcesBySlide),
    drawingWrappers: donor.drawingWrappers, authoredShapeIdsBySlide: donor.authoredShapeIdsBySlide,
    authoredGroupShapeIdsBySlide: donor.authoredGroupShapeIdsBySlide, authoredTypefaces: donor.authoredTypefaces,
  };
}

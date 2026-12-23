// Rebind path-valued AST fields only. In particular a title, formula or run
// containing a literal source file name must remain byte-for-byte identical.
const pathFields = /(?:PartPath|Part|ResourceId|PartPaths|^resourceId|^partPath|^partPaths|^resolvedTarget|^target|^tableStyleThemeKey)$/u;

export function bindImportedPresentation(donor: Record<string, any>, edit: Record<string, any>, paths: Map<string, any>) {
  const linked = new Map();
  const masterIds = new Map();
  for (const declaration of edit.masters) {
    const rel = edit.relationships.find((r: Record<string, any>) => r.id === declaration.relationshipId);
    const part = edit.parts.find((p: Record<string, any>) => p.partPath === rel?.resolvedTarget);
    if (part) masterIds.set(part.partPath, { id: String(declaration.id), relationshipId: declaration.relationshipId });
  }
  function rebind(value: unknown, field = ''): any {
    if (typeof value === 'string') {
      if (field === 'locator') {
        const [part, ...suffix] = value.split('#');
        return [paths.get(part!) ?? part, ...suffix].join('#');
      }
      return pathFields.test(field) ? paths.get(value) ?? value : value;
    }
    if (!value || typeof value !== 'object') return value;
    if (linked.has(value)) return linked.get(value);
    if (Array.isArray(value)) return (value as Record<string, any>).map((item: Record<string, unknown>) => rebind(item, field));
    const copy: Record<string, any> = {};
    linked.set(value, copy);
    for (const [key, item] of Object.entries(value)) {
      copy[key] = rebind(item as string | undefined, key);
    }
    if (masterIds.has(copy.partPath)) Object.assign(copy, masterIds.get(copy.partPath));
    return copy;
  }
  const moved = (records: any[]) => records.filter(item => paths.has(item.partPath)).map(item => rebind(item));
  const index = (values: any[]) => Object.fromEntries(Object.entries(values ?? {}).flatMap(([name, data]) =>
    paths.has(name) ? [[paths.get(name), rebind(data)]] : []));
  const deck = donor.presentation;
  const presentation = {
    slides: deck.slides.map((page: any) => rebind(page)),
    masters: moved(deck.masters), layouts: moved(deck.layouts), themes: moved(deck.themes),
    notesMasters: moved(deck.notesMasters), tableStyles: deck.tableStyles && { ...deck.tableStyles, themes: index(deck.tableStyles.themes) },
    commentAuthors: moved(deck.commentAuthors),
    modernCommentAuthors: moved(deck.modernCommentAuthors),
  };
  return {
    rebind, presentation, textInheritance: { parts: index(donor.textInheritance?.parts) },
    resourcePaths: donor.resourcePaths.filter((path: string) => paths.has(path)).map((path: string) => paths.get(path)),
    resourceMimeTypes: index(donor.resourceMimeTypes),
    textBodiesBySlide: rebind(donor.textBodiesBySlide), mediaSourcesBySlide: rebind(donor.mediaSourcesBySlide),
    drawingWrappers: donor.drawingWrappers, authoredShapeIdsBySlide: donor.authoredShapeIdsBySlide,
    authoredGroupShapeIdsBySlide: donor.authoredGroupShapeIdsBySlide, authoredTypefaces: donor.authoredTypefaces,
  };
}

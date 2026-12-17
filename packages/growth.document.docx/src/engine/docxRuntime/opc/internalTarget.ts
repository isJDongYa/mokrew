// External targets are URI references, even when their spelling matches a package part.
export function internalDocxTarget(relationship?: { targetMode?: string; target: string }) {
  if (!relationship || relationship.targetMode === 'External') return undefined;
  // The URI suffix belongs to the relationship, not to the ZIP entry name.
  const index = relationship.target.search(/[?#]/u);
  return index === -1 ? relationship.target : relationship.target.slice(0, index);
}

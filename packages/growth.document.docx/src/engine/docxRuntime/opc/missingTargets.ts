import type { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import type { DocxArchiveReader } from '../ast/xmlPart.js';

export type MissingDocxTarget = Readonly<{ part: string; id: string; target: string }>;

export function findMissingDocxTargets(entries: DocxArchiveReader,
  sets: ReturnType<typeof parseOoxmlPackageModel>['relationshipSets']): MissingDocxTarget[] {
  const missing: MissingDocxTarget[] = [];
  for (const { relationshipPart, relationships } of sets) {
    for (const relationship of relationships) {
      if (relationship.targetMode !== 'Internal') continue;
      const target: string = relationship.resolvedTarget.split(/[?#]/u, 1)[0];
      if (!entries.has(target)) missing.push({ part: relationshipPart, id: relationship.id, target: relationship.target });
    }
  }
  return missing;
}

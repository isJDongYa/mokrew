import { writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import type { PptxPresentationSnapshot } from '../ast/model.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { materializePptxPresentationAst } from './presentationMaterializer.js';

type Parts = ReadonlyMap<string, Uint8Array>;
type Snapshot = PptxPresentationSnapshot<{ readonly conformance: 'strict' | 'transitional' }>;

function changedParts(original: Parts, compiled: Parts): readonly string[] {
  return Object.freeze([...new Set([...original.keys(), ...compiled.keys()])]
    .filter(part => {
      const before = original.get(part);
      const after = compiled.get(part);
      return before !== after && (!before || !after || !Buffer.from(before).equals(after));
    }).sort());
}

export function compilePptxArchive(ast: Snapshot, sourceEntries: Parts, originalEntries: Parts = sourceEntries) {
  const entries = materializePptxPresentationAst(ast, sourceEntries) as Map<string, Uint8Array>;
  const validated = validatePptxPackageForSave(entries);
  if (validated.conformance !== ast.presentation.conformance) {
    throw new Error('Compiled PPTX conformance differs from the presentation AST');
  }
  return Object.freeze({
    bytes: writeOoxmlArchive(entries),
    conformance: validated.conformance as Snapshot['presentation']['conformance'],
    changedParts: changedParts(originalEntries, entries),
  });
}

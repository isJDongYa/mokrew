import { writeOoxmlArchive, writeOoxmlArchiveReusingParts } from '@mokrew/document/opc/opc/package';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { discoverOoxmlDigitalSignatureParts } from '@mokrew/document/opc/ooxml/packageModel';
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

function assessSignatures(original: Parts, source: Parts, compiled: Parts, ast: Snapshot, changes: readonly string[]) {
  const previous = discoverOoxmlDigitalSignatureParts(original) as readonly string[];
  if (!previous.length) return 'unsigned';
  if (!changes.length) return 'unchanged';
  const remaining = discoverOoxmlDigitalSignatureParts(compiled) as readonly string[];
  if (!remaining.length && (ast.signatureRemoval || (source !== original && !discoverOoxmlDigitalSignatureParts(source).length))) {
    return 'removed';
  }
  if (remaining.length !== previous.length || previous.some(part => !remaining.includes(part) || changes.includes(part))) {
    throw new Error('PPTX compilation would change the original package signatures');
  }
  const { signatures } = inspectOoxmlDigitalSignatures(compiled);
  if (signatures.length !== previous.length || signatures.some(({ status }) => status !== 'integrity-valid')) {
    throw new Error('PPTX compilation cannot preserve integrity across the original signature coverage');
  }
  return 'preserved';
}

export function compilePptxArchive(ast: Snapshot, sourceEntries: Parts, originalEntries: Parts = sourceEntries,
  options: { readonly incrementalFrom?: Uint8Array } = {}) {
  const entries = materializePptxPresentationAst(ast, sourceEntries) as Map<string, Uint8Array>;
  const validated = validatePptxPackageForSave(entries);
  if (validated.conformance !== ast.presentation.conformance) {
    throw new Error('Compiled PPTX conformance differs from the presentation AST');
  }
  const changes = changedParts(originalEntries, entries);
  const signatureState = assessSignatures(originalEntries, sourceEntries, entries, ast, changes);
  const archive = options.incrementalFrom ? writeOoxmlArchiveReusingParts(entries, options.incrementalFrom)
    : { bytes: writeOoxmlArchive(entries), reusedParts: [] };
  return Object.freeze({
    bytes: archive.bytes,
    archiveMode: archive.reusedParts.length ? 'incremental' : 'full',
    reusedParts: Object.freeze(archive.reusedParts),
    regeneratedCount: entries.size - archive.reusedParts.length,
    conformance: validated.conformance as Snapshot['presentation']['conformance'],
    changedParts: changes,
    signatureState,
  });
}

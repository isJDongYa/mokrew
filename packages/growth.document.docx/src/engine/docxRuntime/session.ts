// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/session.mjs
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { nextDocumentGuid } from '@mokrew/document/opc/opc/documentIdentifier';
import { documentFormat } from '@mokrew/contracts/file-format';
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { createOoxmlPartLookup, readOoxmlArchive, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { extname } from 'node:path';
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage, inspectOfficeCompoundContainer } from '@mokrew/document/opc/ooxml/encryption';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import {
  applyDocxDocumentAstCommand,
  materializeDocxDocumentAst,
  parseDocxDocumentAst,
  projectDocxDocumentAst,
} from './ast/documentAst.js';
import { applyWordDocumentCommand, projectWordReviewNodes } from './engine/wordDocumentEditor.js';
import { editDocxMainPart, supportsDocxMainPartEdit } from './ast/editor.js';
import { createDocxMainPartDraft, readDocxMainPart } from './ast/mainPart.js';
import { exportWordMailMerge } from './wordMailMergeOutput.js';
import { projectWordMailMergeRecord } from './wordMailMergeRuntime.js';
import { readWordFontPart } from './preview/wordFontPart.js';
import { readWordPackage } from './wordPackage.js';
import { inspectWordSourceAttributes, wordSourceParts } from './wordSourceAttributes.js';
import { applyOoxmlCustomPropertyCommand } from '@mokrew/document/opc/ooxml/properties';
import { readWordReferencedDocument } from './ast/wordLinkedEdits.js';
import { assertWordReadOnlyRangeEdit } from './wordPermissionRanges.js';

const officeCryptography = { createCipheriv, createDecipheriv, createHash, createHmac, timingSafeEqual };
const officeEntropy = { bytes: randomBytes };

export function createDocxDocumentSession(filePath, input, options = {}) {
  if (documentFormat(filePath) !== 'docx') throw new Error('Word document session requires a Word document extension');
  const originalBytes = Buffer.from(input);
  let sourceEntries = readOoxmlArchive(originalBytes);
  let documentAst = parseDocxDocumentAst(sourceEntries, filePath);
  const originalAst = documentAst;
  const reviewProjections = new WeakMap();
  const sourceAttributes = inspectWordSourceAttributes();
  let history = [];
  let cursor = 0;
  let cleanCursor = 0;
  let legacyFallbackCount = 0;
  let encryptedSource = options.encryptedSource === true;
  let sourceByteLength = options.sourceByteLength ?? originalBytes.length;
  let lastSerialized;
  const sessionId = `docx:${nextDocumentGuid()}`;
  const sourceDigest = sha256Hex(originalBytes);

  const snapshot = () => Object.freeze({ ast: documentAst, sourceEntries, legacyFallbackCount });
  const materializedEntries = () => materializeDocxDocumentAst(documentAst, sourceEntries, options.clock);
  const restore = (value) => {
    documentAst = value.ast;
    sourceEntries = value.sourceEntries;
    legacyFallbackCount = value.legacyFallbackCount;
  };
  const state = () => Object.freeze({
    id: sessionId, filePath, format: 'docx', sourceHash: sourceDigest,
    revision: cursor, dirty: cursor !== cleanCursor,
    canUndo: cursor > 0, canRedo: cursor < history.length,
    nativeAst: true, legacyFallbackCount,
  });
  const applyOne = (working, command) => {
    assertWordReadOnlyRangeEdit(working.ast.word, command);
    if (working.ast.noteEdits.length || working.ast.bookmarkEdits.length || working.ast.sectionBreakEdits.length
      || (command.kind === 'word.insertSectionBreak' || command.kind === 'word.deleteSectionBreak') && working.ast.dirtyNodeIds.length) {
      const entries = materializeDocxDocumentAst(working.ast, working.sourceEntries, options.clock);
      working = { ...working, sourceEntries: entries, ast: parseDocxDocumentAst(entries, filePath) };
    }
    if (command.kind === 'document.removeDigitalSignatures') {
      const entries = materializeDocxDocumentAst(working.ast, working.sourceEntries, options.clock);
      const before = cloneEntries(entries);
      removeOoxmlDigitalSignatures(entries, working.ast.container);
      const changedParts = changedArchiveParts(before, entries);
      return {
        ast: parseDocxDocumentAst(entries, filePath), sourceEntries: entries,
        fallbackCount: working.fallbackCount, result: legacyChangeResult(command, changedParts),
      };
    }
    if (command.kind === 'word.setCustomProperty') {
      const entries = materializeDocxDocumentAst(working.ast, working.sourceEntries, options.clock);
      const receipt = applyOoxmlCustomPropertyCommand(entries, command);
      if (!receipt.changed) return { ...working, result: legacyChangeResult(command, []) };
      return {
        ast: parseDocxDocumentAst(entries, filePath), sourceEntries: entries,
        fallbackCount: working.fallbackCount, result: legacyChangeResult(command, receipt.changedParts),
      };
    }
    if (!command.kind.startsWith('word.')) throw new Error(`DOCX does not support edit command ${command.kind}`);
    const change = applyDocxDocumentAstCommand(working.ast, command, { sourceByteLength });
    if (change) {
      const { writeCommand, skipWrite, ...native } = change;
      if (skipWrite) return { ...working, result: Object.freeze({ changed: false, changedParts: Object.freeze([]) }) };
      if (supportsDocxMainPartEdit(command) && !working.ast.dirtyNodeIds.length) {
        const edit = editDocxMainPart(working.ast.mainPart, working.sourceEntries, writeCommand ?? command, options.clock);
        if (!edit.changedParts.length) return { ...working, result: Object.freeze({ changed: false, changedParts: Object.freeze([]) }) };
        const ast = parseDocxDocumentAst(edit.entries, filePath, edit.mainPart);
        return {
          ...working, ast, sourceEntries: edit.entries,
          result: Object.freeze({ ...native, ast, changedParts: edit.changedParts }),
        };
      }
      const before = materializeDocxDocumentAst(working.ast, working.sourceEntries, options.clock);
      const validationEntries = cloneEntries(before);
      applyWordDocumentCommand(validationEntries, writeCommand ?? native.ast.sectionBreakEdits.at(-1) ?? native.ast.bookmarkEdits.at(-1) ?? native.ast.noteEdits.at(-1) ?? command, options.clock);
      const changedParts = changedArchiveParts(before, validationEntries);
      if (!changedParts.length) {
        return {
          ast: working.ast,
          sourceEntries: working.sourceEntries,
          fallbackCount: working.fallbackCount,
          result: Object.freeze({ changed: false, changedParts: Object.freeze([]) }),
        };
      }
      const ast = native.reparseAfterWrite ? parseDocxDocumentAst(validationEntries, filePath) : native.ast;
      return {
        ast, sourceEntries: native.reparseAfterWrite ? validationEntries : working.sourceEntries,
        fallbackCount: working.fallbackCount,
        result: Object.freeze({ ...native, ast, changedParts: Object.freeze(changedParts) }),
      };
    }
    const entries = materializeDocxDocumentAst(working.ast, working.sourceEntries, options.clock);
    const before = cloneEntries(entries);
    applyWordDocumentCommand(entries, command, options.clock);
    const changedParts = changedArchiveParts(before, entries);
    return {
      ast: changedParts.length ? parseDocxDocumentAst(entries, filePath) : working.ast,
      sourceEntries: changedParts.length ? entries : working.sourceEntries,
      fallbackCount: changedParts.length ? working.fallbackCount + 1 : working.fallbackCount,
      result: legacyChangeResult(command, changedParts),
    };
  };
  const execute = (command) => {
    const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
    let working = { ast: documentAst, sourceEntries, fallbackCount: legacyFallbackCount };
    const results = [];
    for (const nested of commands) {
      working = applyOne(working, nested);
      results.push(working.result);
    }
    return { working, result: mergeChangeResults(command, results) };
  };
  const mutate = (command, { derived = false } = {}) => {
    if (command.kind !== 'document.removeDigitalSignatures' && documentAst.container.signatureInspection.signatures.length) {
      throw new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed');
    }
    const before = snapshot();
    const historyBefore = derived ? [...history] : undefined;
    const { working, result } = execute(command);
    if (!result.changed) return Object.freeze({ changed: false, changedParts: Object.freeze([]), revision: cursor,
      ...(derived ? { rollback: () => undefined } : {}) });
    documentAst = working.ast;
    sourceEntries = working.sourceEntries;
    legacyFallbackCount = working.fallbackCount;
    if (!derived) {
      history = history.slice(0, cursor);
      history.push(Object.freeze({ before, after: snapshot(), command, result }));
      cursor += 1;
      return Object.freeze({ ...result, revision: cursor });
    }
    if (history[cursor - 1]) history[cursor - 1] = Object.freeze({ ...history[cursor - 1], after: snapshot() });
    if (history[cursor]) history[cursor] = Object.freeze({ ...history[cursor], before: snapshot() });
    let active = true;
    return Object.freeze({ ...result, revision: cursor, rollback() {
      if (!active) return;
      active = false;
      restore(before);
      history = historyBefore;
    } });
  };
  const serializePackage = () => documentAst === originalAst ? Buffer.from(originalBytes) : writeOoxmlArchive(materializedEntries());

  const recordSerialized = output => {
    lastSerialized = { ast: documentAst, byteLength: output.length };
    return output;
  };
  const acceptSaved = () => {
    if (lastSerialized?.ast === documentAst) sourceByteLength = lastSerialized.byteLength;
    cleanCursor = cursor;
  };

  const session = {
    state,
    ast: () => documentAst,
    apply: (command) => mutate(command),
    applyDerived: (command) => mutate(command, { derived: true }),
    undo() {
      if (!cursor) return false;
      restore(history[cursor - 1].before);
      cursor -= 1;
      return true;
    },
    redo() {
      if (cursor >= history.length) return false;
      restore(history[cursor].after);
      cursor += 1;
      return true;
    },
    serialize() {
      if (encryptedSource) throw new Error('This session came from an encrypted source; use serializeEncrypted to avoid exposing plaintext');
      return recordSerialized(serializePackage());
    },
    save() {
      if (encryptedSource) throw new Error('This session came from an encrypted source; use saveEncrypted to avoid silently writing plaintext');
      const output = recordSerialized(serializePackage());
      acceptSaved();
      return output;
    },
    serializeEncrypted(encryptionOptions = {}) {
      return recordSerialized(encryptOfficeOpenXmlPackage(serializePackage(), {
        ...encryptionOptions,
        cryptography: encryptionOptions.cryptography ?? options.cryptography ?? officeCryptography,
        entropy: encryptionOptions.entropy ?? options.entropy ?? officeEntropy,
      }));
    },
    saveEncrypted(encryptionOptions = {}) {
      const output = session.serializeEncrypted(encryptionOptions);
      acceptSaved();
      encryptedSource = true;
      return output;
    },
    saveAs(targetPath) {
      if (extname(filePath).toLowerCase() !== extname(targetPath).toLowerCase()) throw new Error(`Cannot save Word session as ${targetPath}`);
      return session.save();
    },
    acceptSaved,
    async convertConformance(target, publish, password, signal) {
      const { convertWordConformance } = await import('./wordConformanceConversion.js');
      signal?.throwIfAborted();
      const source = documentAst.word.documentFamily;
      const { report, output } = convertWordConformance(materializedEntries(), source, target, signal);
      if (output && publish) {
        signal?.throwIfAborted();
        const packageBytes = writeOoxmlArchive(output);
        if (encryptedSource && !password) throw new Error('Word 转换副本缺少原文档的打开密码');
        publish(encryptedSource ? encryptOfficeOpenXmlPackage(packageBytes, {
          password, cryptography: options.cryptography ?? officeCryptography, entropy: options.entropy ?? officeEntropy,
        }) : packageBytes);
      }
      return report;
    },
    async validateSchema(signal?: AbortSignal, partPath?: string) {
      const { validateWordSchema } = await import('./wordSchemaValidation.js');
      signal?.throwIfAborted();
      const entries = materializedEntries();
      const { parts } = readWordPackage(entries);
      const selected = partPath === undefined ? parts : parts.filter(item => item.path === partPath);
      if (partPath !== undefined && !selected.length) throw new Error('当前 Word 文档中没有此部件');
      return validateWordSchema(entries, selected, documentAst.word.documentFamily === 'strict' ? 'strict' : 'transitional', signal);
    },
    inspectSourceAttributes(request, signal) {
      signal?.throwIfAborted();
      const entries = materializedEntries();
      const mainPart = documentAst.container.documentPart;
      const types = new Map(documentAst.container.parts.map(part => [part.path, part.contentType]));
      const parts = wordSourceParts([...entries.keys()].map(path => ({ path, contentType: types.get(path) })), mainPart);
      const working = state().dirty;
      if (request.part === undefined) return { kind: 'parts', parts, mainPart, working };
      const chosen = parts.find(part => part.path === request.part);
      if (!chosen) throw new Error('请选择当前 Word 文档中的 XML 部件');
      return sourceAttributes(entries, chosen, working, request, signal);
    },
    exportMailMerge(request, resourceUrlBuilder, signal) {
      if (encryptedSource) throw new Error('Export from an explicitly decrypted DOCX copy before merging recipients');
      return exportWordMailMerge(documentAst, materializedEntries(), filePath, request, options.clock, signal, resourceUrlBuilder);
    },
    previewMailMerge(request = {}, resourceUrlBuilder) {
      return projectWordMailMergeRecord(documentAst, materializedEntries(), filePath, request, options.clock, resourceUrlBuilder);
    },
    previewWordFieldLayout(command, resourceUrlBuilder) {
      if (!command || !['word.refreshFields', 'word.insertHeadingContents', 'word.updateHeadingContents', 'word.refreshReferencedContents'].includes(command.kind)) {
        throw new Error('Select a DOCX pagination field or contents edit');
      }
      if (documentAst.container.signatureInspection.signatures.length) throw new Error('The signed DOCX must remain unchanged');
      const next = execute(command).working.ast;
      return projectDocxDocumentAst(next, filePath, resourceUrlBuilder);
    },
    previewReferencedWord(request) {
      const source = readWordReferencedDocument(documentAst, request);
      return projectDocxDocumentAst(source, request.sourceName, () => '');
    },
    preview(previewOptions = {}) {
      const { reviewMode, resourceUrlBuilder } = previewOptions;
      if (reviewMode !== 'final' && reviewMode !== 'original' || !documentAst.word.revisions.length) {
        return projectDocxDocumentAst(documentAst, filePath, resourceUrlBuilder);
      }
      let previews = reviewProjections.get(documentAst);
      if (!previews) reviewProjections.set(documentAst, previews = new Map());
      let projection = previews.get(reviewMode);
      if (!projection) {
        const hasPendingEdits = documentAst.dirtyNodeIds.length > 0;
        const entries = hasPendingEdits ? materializedEntries() : sourceEntries;
        const path = documentAst.mainPart.path;
        const source = hasPendingEdits ? readDocxMainPart(path, entries) : documentAst.mainPart;
        const draft = createDocxMainPartDraft(source);
        projectWordReviewNodes(entries, path, draft.tree, documentAst.word.revisions, reviewMode === 'final' ? 'accept' : 'reject');
        projection = parseDocxDocumentAst(entries, filePath, draft.commit());
        previews.set(reviewMode, projection);
      }
      const result = projectDocxDocumentAst(projection, filePath, resourceUrlBuilder);
      return { ...result, word: { ...result.word, revisions: documentAst.word.revisions } };
    },
    readPart(partPath) {
      const normalized = normalizePartPath(partPath);
      if (!normalized) throw new Error(`Invalid OOXML part path: ${partPath}`);
      const entries = materializedEntries();
      const bytes = entries.get(createOoxmlPartLookup(entries)(normalized));
      if (!bytes) throw new Error(`OOXML part is missing: ${partPath}`);
      return Buffer.from(bytes);
    },
    readPreviewResource(resourceId) {
      const normalized = normalizePartPath(resourceId);
      if (!normalized || normalized !== resourceId) throw new Error(`Invalid OOXML preview resource path: ${resourceId}`);
      const preview = session.preview({ resourceUrlBuilder: () => '' });
      const resource = preview.resources[normalized];
      if (!resource) throw new Error(`OOXML preview resource was not found: ${resourceId}`);
      const bytes = session.readPart(normalized);
      const embedding = preview.word?.fonts?.flatMap(font => font.embeddings).find(font => font?.partPath === normalized);
      return Object.freeze(embedding ? readWordFontPart(bytes, resource.mimeType, embedding.fontKey)
        : { bytes, mimeType: resource.mimeType });
    },
    entries: () => materializedEntries(),
    close() {
      sourceEntries = new Map(); documentAst = undefined; history = [];
      cursor = 0; cleanCursor = 0;
    },
  };
  return Object.freeze(session);
}

export async function createDocxDocumentSessionWithPassword(filePath, input, options = {}) {
  const { password, maxDecryptedBytes, maxEncryptedBytes, maxSpinCount, cryptography = officeCryptography, ...rest } = options;
  const decrypted = await decryptOfficeOpenXmlPackage(input, {
    password, cryptography,
    ...(maxDecryptedBytes === undefined ? {} : { maxDecryptedBytes }),
    ...(maxEncryptedBytes === undefined ? {} : { maxEncryptedBytes }),
    ...(maxSpinCount === undefined ? {} : { maxSpinCount }),
  });
  return createDocxDocumentSession(filePath, decrypted, { ...rest, cryptography, encryptedSource: true, sourceByteLength: input.length });
}

export function inspectDocxContainer(input) {
  const compound = inspectOfficeCompoundContainer(input);
  if (!compound) return Object.freeze({ kind: 'ooxml' });
  return Object.freeze({ kind: compound.kind, ...(compound.kind === 'encrypted' ? { method: compound.method, version: compound.version } : {}) });
}

function validateDocumentBatch(command) {
  if (!Array.isArray(command.commands)) throw new TypeError('Document batch commands must be an array');
  if (!command.commands.length) throw new RangeError('Document batch commands must not be empty');
  if (command.commands.length > 1_000) throw new RangeError('Document batch cannot contain more than 1,000 commands');
  for (const [index, nested] of command.commands.entries()) {
    if (!nested || typeof nested !== 'object' || Array.isArray(nested) || typeof nested.kind !== 'string') {
      throw new TypeError(`Document batch command ${index} must be an edit command object`);
    }
    if (nested.kind === 'document.batch') throw new TypeError('Nested document batches are not supported');
    if (nested.kind === 'document.removeDigitalSignatures') throw new TypeError('Digital signature removal must be an explicit standalone command');
  }
  return command.commands;
}

function legacyChangeResult(command, changedParts) {
  return Object.freeze({
    changed: changedParts.length > 0, changedParts: Object.freeze(changedParts),
    changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]),
    inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
  });
}

function mergeChangeResults(command, results) {
  const changed = results.filter((result) => result.changed);
  if (!changed.length) return Object.freeze({ changed: false, changedParts: Object.freeze([]) });
  const unique = (values) => Object.freeze([...new Set(values)]);
  return Object.freeze({
    changed: true,
    changedParts: unique(changed.flatMap(({ changedParts = [] }) => changedParts)),
    changedNodeIds: unique(changed.flatMap(({ changedNodeIds = [] }) => changedNodeIds)),
    structuralChanges: Object.freeze(changed.flatMap(({ structuralChanges = [] }) => structuralChanges)),
    inverse: command.kind === 'document.batch'
      ? Object.freeze({ kind: 'document.batch', commands: Object.freeze(changed.map(({ inverse }) => inverse).reverse()) })
      : changed[0].inverse,
  });
}

function changedArchiveParts(before, after) {
  return [...new Set([...before.keys(), ...after.keys()])].filter((entryPath) => {
    const left = before.get(entryPath);
    const right = after.get(entryPath);
    return !left || !right || !Buffer.from(left).equals(Buffer.from(right));
  }).sort();
}

function cloneEntries(entries) {
  return new Map([...entries].map(([partPath, bytes]) => [partPath, Buffer.from(bytes)]));
}

// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfDocumentSessionLifecycle.mjs
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { applyPdfMutationToDocumentModel, parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import {
  applyPdfDocumentAstMutation,
  createPdfDocumentAst,
  serializePdfDocumentAst,
} from '../document/pdfDocumentAst.js';
import { readPdfAttachmentResource } from '../document/pdfAttachmentStructure.js';
import { readPdfEmbeddedMediaResource } from '../document/pdfSpecialAnnotationStructure.js';
import {
  flattenPdfDocumentCommands,
  freezePdfDocumentCommand,
  preparePdfDocumentCommand,
} from './pdfDocumentCommand.js';
import { pdfEditingSessionState } from './pdfEditingSessionState.js';
import { countPdfSignatures } from './pdfSignatureEditingPolicy.js';
import { openPdfLegacyPageReorder } from './pdfLegacyPageReorder.js';
import { authenticatePdfForReading, withCertificateProtectedPdf } from '../document/pdfDocumentAccess.js';
import { createPdfProtectedIncrementalUpdate } from '../document/pdfProtectedIncrementalUpdate.js';
import { requirePermittedCertifiedAnnotationChange } from '../document/pdfCertificationChanges.js';
import { permitsNativeCertifiedAnnotations, requireCertifiedAnnotationCommands } from './pdfCertifiedAnnotationPolicy.js';

const verifiedCertification = Symbol('verified PDF certification');
const verifiedRecipient = Symbol('verified PDF recipient');

export function createPdfDocumentSessionClass({ buildMutation, validateCommand }) {
  return class Pdf2DocumentSession {
    model; documentAst; history = []; cursor = 0; cleanCursor = 0;
    sessionId; sourceDigest; signatureCount; filePath; clock;
    #protection;
    #legacyPageReorder;
    #certification;

    static async openCertifiedAnnotations(filePath,input,options={}) {
      const bytes=Buffer.from(input);
      const model=parsePdfDocumentModel(bytes);
      if (!await permitsNativeCertifiedAnnotations(model,options.trustAnchors)) return undefined;
      return new this(filePath,bytes,{...options,[verifiedCertification]:model});
    }

    static async openCertificateProtected(filePath, input, identity, options = {}) {
      return withCertificateProtectedPdf(input, identity, (model, locked, material) => {
        const signed = countPdfSignatures(model) > 0;
        const owner = !signed && model.security.decryption.authenticatedAs === 'owner';
        const legacyPageReorder = owner && material.method === 'RC4' ? openPdfLegacyPageReorder(locked, model) : undefined;
        const native = owner && (material.method !== 'RC4' || legacyPageReorder)
          ? new this(filePath, model.originalBytes, {...options, [verifiedRecipient]:{model, locked, material, legacyPageReorder}})
          : undefined;
        return {model, native, signed};
      });
    }

    get certifiedAnnotationsOnly() { return this.#certification !== undefined; }
    get legacyPageReorderOnly() { return this.#legacyPageReorder !== undefined; }

    constructor(filePath, input, options = {}) {
      this.sessionId = `pdf:${sha256Hex(Buffer.concat([Buffer.from(filePath), Buffer.from('\0'), Buffer.from(input)])).slice(0, 32)}`;
      this.filePath = filePath;
      this.clock = options.clock;
      this.sourceDigest = sha256Hex(input);
      const recipient = options[verifiedRecipient];
      const original = recipient?.locked ?? options[verifiedCertification]
        ?? parsePdfDocumentModel(input, { externalXrefFiles: options.externalXrefFiles });
      const encrypted = original.trailer.entries.Encrypt !== undefined;
      if (encrypted && original.xref.sections.some(section => section.externalFile !== undefined)) {
        throw new Error('Encrypted PDF editing with an external cross-reference stream is unavailable');
      }
      const model = recipient?.model ?? (encrypted && typeof options.password === 'string'
        ? authenticatePdfForReading(original, options.password) : original);
      if (encrypted && model?.security.decryption.authenticatedAs !== 'owner') {
        throw new Error('Encrypted PDF editing is unavailable without an explicit writable security context');
      }
      this.signatureCount = countPdfSignatures(model);
      this.#certification = options[verifiedCertification];
      if (this.signatureCount > 0 && !this.#certification) {
        throw Object.assign(new Error('Signed PDF editing is blocked because an incremental edit can invalidate document signatures'),
          { code: 'PDF_SIGNED_EDITING_BLOCKED' });
      }
      this.documentAst = createPdfDocumentAst(model);
      if (encrypted) {
        this.#protection = createPdfProtectedIncrementalUpdate(original, model, recipient?.material ?? options.password);
        if (!this.#protection && this.signatureCount === 0) {
          this.#legacyPageReorder = recipient?.legacyPageReorder ?? openPdfLegacyPageReorder(original, model);
          this.#protection = this.#legacyPageReorder;
        }
        if (!this.#protection) throw new Error('Encrypted PDF editing is unavailable without an explicit writable security context');
      }
      this.model = this.documentAst.model;
    }

    state() { return pdfEditingSessionState(this); }

    apply(command) {
      const mutate = this.#legacyPageReorder?.buildMutation ?? buildMutation;
      command = preparePdfDocumentCommand(command, {
        clock: this.clock,
        model: this.model,
        validate: validateCommand,
        advanceModel: (model, nested) => applyPdfMutationToDocumentModel(model, mutate(model, [nested])),
      });
      command = freezePdfDocumentCommand(command);
      const commands = flattenPdfDocumentCommands([command]);
      if (this.#certification) requireCertifiedAnnotationCommands(commands);
      const mutation = mutate(this.model, commands);
      const before = this.documentAst;
      const after = applyPdfDocumentAstMutation(before, mutation);
      if (this.#certification) requirePermittedCertifiedAnnotationChange(this.#certification,after.model);
      this.history.splice(this.cursor);
      this.history.push(Object.freeze({ before, after, command }));
      this.documentAst = after;
      this.model = after.model;
      this.cursor += 1;
      return Object.freeze({
        changed: true,
        revision: this.cursor,
        changedNodeIds: Object.freeze((mutation.objects ?? []).map(({ ref }) =>
          `pdf:object:${ref.objectNumber}:${ref.generationNumber}`)),
        structuralChanges: Object.freeze((mutation.objects ?? []).map(({ ref }) => Object.freeze({
          kind: 'replace-object',
          objectNumber: ref.objectNumber,
          generationNumber: ref.generationNumber,
        }))),
        inverse: Object.freeze({ kind: 'pdf.restoreObjectGraph', revision: this.cursor - 1 }),
      });
    }

    applyDerived(command) {
      const historyBefore = [...this.history];
      const astBefore = this.documentAst;
      const cursorBefore = this.cursor;
      const cleanCursorBefore = this.cleanCursor;
      const result = this.apply(command);
      let active = true;
      return Object.freeze({
        ...result,
        rollback: () => {
          if (!active) return;
          active = false;
          this.history = historyBefore;
          this.documentAst = astBefore;
          this.model = astBefore.model;
          this.cursor = cursorBefore;
          this.cleanCursor = cleanCursorBefore;
        },
      });
    }

    undo() {
      if (this.cursor === 0) return false;
      this.cursor -= 1;
      this.documentAst = this.history[this.cursor].before;
      this.model = this.documentAst.model;
      return true;
    }

    redo() {
      if (this.cursor >= this.history.length) return false;
      this.documentAst = this.history[this.cursor].after;
      this.model = this.documentAst.model;
      this.cursor += 1;
      return true;
    }

    save() {
      const output = this.serialize();
      this.acceptSaved();
      return output;
    }

    serialize() {
      const output=serializePdfDocumentAst(this.documentAst,this.#protection);
      if (this.#certification) requirePermittedCertifiedAnnotationChange(this.#certification,parsePdfDocumentModel(output));
      return output;
    }
    ast() { return this.documentAst; }
    readPreviewResource(resourceId) {
      if (resourceId.startsWith('embedded-media:')) return readPdfEmbeddedMediaResource(this.documentAst.model,resourceId);
      return readPdfAttachmentResource(this.documentAst.model, resourceId, this.filePath);
    }
    acceptSaved() { this.cleanCursor = this.cursor; }

    close() {
      this.#protection?.close();
      this.history.splice(0);
      this.documentAst = undefined;
      this.model = undefined;
      this.cursor = 0;
      this.cleanCursor = 0;
    }
  };
}

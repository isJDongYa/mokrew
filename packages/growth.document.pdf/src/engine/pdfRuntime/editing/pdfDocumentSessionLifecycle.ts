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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfEditInput } from './pdfDocumentEditor.js';
import type { Pdf2DocumentEditCommand, PdfEnvironment } from '../pdfTypes.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { randomUUID } from 'node:crypto';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import {
  type PdfDocumentAst,
  createPdfDocumentAst,
  pdfAstHistoryCheckpoint,
  serializePdfDocumentAst,
} from '../document/pdfDocumentAst.js';
import { readPdfAttachmentResource } from '../document/pdfAttachmentStructure.js';
import { readPdfEmbeddedMediaResource } from '../document/pdfSpecialAnnotationStructure.js';
import { editPdfDocumentAst, type PdfMutationBuilder } from './pdfDocumentEditor.js';
import { pdfEditingSessionState } from './pdfEditingSessionState.js';
import { countPdfSignatures } from './pdfSignatureEditingPolicy.js';
import { openPdfLegacyPageReorder } from './pdfLegacyPageReorder.js';
import { authenticatePdfForReading, withCertificateProtectedPdf } from '../document/pdfDocumentAccess.js';
import { createPdfProtectedIncrementalUpdate } from '../document/pdfProtectedIncrementalUpdate.js';
import { requirePermittedCertifiedChange } from '../document/pdfCertificationChanges.js';
import { verifiedPdfEditPolicy, requireCertifiedCommands } from './pdfCertifiedAnnotationPolicy.js';

import { pdfQueryUsage } from '../document/pdfQueryBudget.js';
import { pdfContentCacheUsage, evictPdfContentCache } from '../document/pdfDocumentContentAst.js';
import { clearOcrCandidates, captureOcrRollback, pdfOcrCandidateUsage } from '../document/pdfOcrCandidates.js';
import { attachmentResources } from '../document/pdfAttachmentResources.js';
import { pdfAffectedPages, pdfChangeLinks } from '../document/pdfChangeImpact.js';

const verifiedCertification = Symbol('verified PDF certification');
const verifiedRecipient = Symbol('verified PDF recipient');

export interface PdfSessionOptions {
  documentId?: string;
  clock?: { now(): Date };
  environmentBonds?: PdfEnvironment;
  password?: string;
  trustAnchors?: readonly string[];
  externalXrefFiles?: ReadonlyMap<string, Uint8Array>;
}

type Certification = {
  model: PdfDocumentModel;
  policy: Exclude<Awaited<ReturnType<typeof verifiedPdfEditPolicy>>, false | undefined | null>;
};
type LegacyReorder = ReturnType<typeof openPdfLegacyPageReorder>;
type VerifiedOptions = PdfSessionOptions & {
  [verifiedCertification]?: Certification;
  [verifiedRecipient]?: {
    model: PdfDocumentModel;
    locked: PdfDocumentModel;
    material: import('../document/pdfPublicKeyProtection.js').PdfRecipientKey;
    legacyPageReorder: LegacyReorder;
  };
};
type HistoryItem = {
  before: () => PdfDocumentAst;
  after: () => PdfDocumentAst;
  command: ReturnType<typeof editPdfDocumentAst>['replayCommand'];
};

export function createPdfDocumentSessionClass({ buildMutation, validateCommand }: {
  buildMutation: PdfMutationBuilder;
  validateCommand(model: PdfDocumentModel, command: Pdf2DocumentEditCommand): void;
}) {
  return class Pdf2DocumentSession {
    model: PdfDocumentModel | undefined;
    documentAst: PdfDocumentAst | undefined;
    history: HistoryItem[] = [];
    cursor = 0;
    cleanCursor = 0;
    sessionId; sourceDigest; signatureCount; filePath; clock; environmentBonds;
    #protection: Parameters<typeof serializePdfDocumentAst>[1];
    #initialAst: PdfDocumentAst | undefined;
    #legacyPageReorder: LegacyReorder;
    #certification: Certification | undefined;

    static async openCertified(filePath: string,input: Uint8Array,options: PdfSessionOptions={},annotationsOnly=false) {
      const bytes=Buffer.from(input);
      const model=parsePdfDocumentModel(bytes);
      const policy=await verifiedPdfEditPolicy(model,options.trustAnchors);
      if (!policy || (annotationsOnly && policy.permission!==3)) return undefined;
      return new this(filePath,bytes,{...options,[verifiedCertification]:{model,policy}});
    }

    static async openCertificateProtected(filePath: string, input: Uint8Array, identity: Parameters<typeof withCertificateProtectedPdf>[1], options: PdfSessionOptions = {}) {
      return withCertificateProtectedPdf(input, identity, (model, locked, material) => {
        const signed = countPdfSignatures(model) > 0;
        const owner = !signed && model.security.decryption.status === 'authenticated' && model.security.decryption.authenticatedAs === 'owner';
        const legacyPageReorder = owner && material.method === 'RC4' ? openPdfLegacyPageReorder(locked, model) : undefined;
        const native = owner && (material.method !== 'RC4' || legacyPageReorder)
          ? new this(filePath, model.originalBytes, {...options, [verifiedRecipient]:{model, locked, material, legacyPageReorder}})
          : undefined;
        return {model, native, signed};
      });
    }

    get certificationPolicy() { return this.#certification?.policy; }
    get certifiedAnnotationsOnly() { return this.#certification?.policy.permission===3; }
    get legacyPageReorderOnly() { return this.#legacyPageReorder !== undefined; }

    constructor(filePath: string, input: Buffer, options: VerifiedOptions = {}) {
      this.sessionId = options.documentId ?? 'pdf:session:' + randomUUID();
      this.filePath = filePath;
      this.clock = options.clock;
      this.environmentBonds = options.environmentBonds;
      this.sourceDigest = sha256Hex(input);
      const recipient = options[verifiedRecipient];
      const original = recipient?.locked ?? options[verifiedCertification]?.model
        ?? parsePdfDocumentModel(input, { ...optionalField('externalXrefFiles', options.externalXrefFiles) });
      if (original.xref.ending?.incompleteAt!==undefined) throw Object.assign(
        new Error('PDF 完整修订末尾存在未确认的附加数据或未完成修订，只允许读取。'),
        {code:'PDF_UNVERIFIED_TAIL',stage:'open-edit',at:original.xref.ending.incompleteAt,recovery:'read-only'});
      const encrypted = original.trailer.entries.Encrypt !== undefined;
      if (encrypted && original.xref.sections.some(section => section.externalFile !== undefined)) {
        throw new Error('Encrypted PDF editing with an external cross-reference stream is unavailable');
      }
      const model = recipient?.model ?? (encrypted && typeof options.password === 'string'
        ? authenticatePdfForReading(original, options.password) : original);
      if (!model || (encrypted && (model.security.decryption.status !== 'authenticated' || model.security.decryption.authenticatedAs !== 'owner'))) {
        throw new Error('Encrypted PDF editing is unavailable without an explicit writable security context');
      }
      this.signatureCount = countPdfSignatures(model);
      this.#certification = options[verifiedCertification];
      if (this.signatureCount > 0 && !this.#certification) {
        throw Object.assign(new Error('Signed PDF editing is blocked because an incremental edit can invalidate document signatures'),
          { code: 'PDF_SIGNED_EDITING_BLOCKED' });
      }
      this.documentAst = createPdfDocumentAst(model, { documentId: this.sessionId });
      this.#initialAst = this.documentAst;
      if (encrypted) {
        const credential = recipient?.material ?? options.password;
        if (credential === undefined) throw new Error('Missing PDF editing credential');
        this.#protection = createPdfProtectedIncrementalUpdate(original, model, credential);
        if (!this.#protection && this.signatureCount === 0) {
          this.#legacyPageReorder = recipient?.legacyPageReorder ?? openPdfLegacyPageReorder(original, model);
          this.#protection = this.#legacyPageReorder;
        }
        if (!this.#protection) throw new Error('Encrypted PDF editing is unavailable without an explicit writable security context');
      }
      this.model = this.documentAst.model;
    }

    state() { return pdfEditingSessionState(this); }

    stage(command: PdfEditInput, replay = false) {
      const before = this.requireAst();
      const certification = this.#certification;
      const result = editPdfDocumentAst(before, command, {
        ...optionalField('clock', this.clock), replay,
        ...optionalField('environmentBonds', this.environmentBonds),
        validateCommand,
        buildMutation: this.#legacyPageReorder?.buildMutation ?? ((model, commands) => buildMutation(model, commands, this.environmentBonds)),
        ...(certification ? {
          preflight: commands => requireCertifiedCommands(certification.policy,commands),
          validateResult: candidate => requirePermittedCertifiedChange(certification.model, candidate.model, certification.policy.permission),
        } : {}),
      });
      const {ast:after, structuralChanges}=result;
      const affectedPages=before===after?Object.freeze([]):pdfAffectedPages(before,after,structuralChanges,result.replayCommand);
      return {...result, affectedPages, changes:pdfChangeLinks(before,after,structuralChanges)};
    }

    // A stored command already owns its original timestamps, including the
    // absence of a timestamp on older commands. Never consult today's clock.
    replay(command: PdfEditInput) { return this.#apply(command, true); }

    apply(command: PdfEditInput) { return this.#apply(command, false); }

    #apply(command: PdfEditInput, replay: boolean) {
      const before = this.requireAst();
      const {ast:after,replayCommand,structuralChanges,affectedPages,changes,pageRelations}=this.stage(command, replay);
      if (before === after) return Object.freeze({ changed: false, revision: before.revision });
      const initial = this.#initialAst;
      if (!initial) throw new Error('PDF document session is closed');
      if (this.cleanCursor > this.cursor) this.cleanCursor = -1;
      this.history.splice(this.cursor);
      this.history.push(Object.freeze({
        before: pdfAstHistoryCheckpoint(initial, before),
        after: pdfAstHistoryCheckpoint(initial, after),
        command: replayCommand,
      }));
      clearOcrCandidates(before);
      attachmentResources.retire(before);
      this.documentAst = after;
      this.model = after.model;
      this.cursor += 1;
      return Object.freeze({
        changed: true,
        previousRevision: before.revision,
        revision: after.revision,
        documentId:after.documentId,changes,affectedPages,...(pageRelations?{pageRelations}:{}),
        changedNodeIds: Object.freeze([...new Set(structuralChanges.map(({ nodeId }) => nodeId))]),
        structuralChanges: Object.freeze(structuralChanges.map(Object.freeze)),
        inverse: Object.freeze({ kind: 'pdf.restoreObjectGraph', revision: before.revision }),
        replayCommand,
      });
    }

    applyDerived(command: PdfEditInput) {
      const historyBefore = [...this.history];
      const astBefore = this.requireAst();
      const restoreSuggestions = captureOcrRollback(astBefore);
      const restoreAttachments = attachmentResources.captureRollback(astBefore);
      const cursorBefore = this.cursor;
      const cleanCursorBefore = this.cleanCursor;
      const result = this.apply(command);
      const astAfter = this.requireAst();
      let active = true;
      return Object.freeze({
        ...result,
        rollback: () => {
          if (!active) return false;
          active = false;
          if (this.documentAst !== astAfter) return false;
          this.history = historyBefore;
          restoreSuggestions();
          attachmentResources.retire(astAfter);
          restoreAttachments();
          this.documentAst = astBefore;
          this.model = astBefore.model;
          this.cursor = cursorBefore;
          this.cleanCursor = cleanCursorBefore;
          return true;
        },
      });
    }

    undo() {
      if (this.cursor === 0) return false;
      const entry = this.history[this.cursor - 1];
      if (!entry) return false;
      const prior = entry.before();
      const previous = this.requireAst();
      clearOcrCandidates(previous);
      attachmentResources.retire(previous);
      this.cursor -= 1;
      this.documentAst = prior;
      this.model = this.documentAst.model;
      return true;
    }

    redo() {
      if (this.cursor >= this.history.length) return false;
      const entry = this.history[this.cursor];
      if (!entry) return false;
      const next = entry.after();
      const previous = this.requireAst();
      clearOcrCandidates(previous);
      attachmentResources.retire(previous);
      this.documentAst = next;
      this.model = this.documentAst.model;
      this.cursor += 1;
      return true;
    }

    save() {
      const output = this.serialize();
      this.acceptSaved(this.outputReceipt());
      return output;
    }

    serialize(snapshot = this.requireAst()) {
      if (snapshot.documentId !== this.requireAst().documentId) throw new Error('Cannot save a PDF snapshot from another document');
      const output=serializePdfDocumentAst(snapshot,this.#protection);
      if (this.#certification) {
        const {model,policy}=this.#certification;
        if (!Buffer.from(output).subarray(0,model.originalBytes.length).equals(model.originalBytes))
          throw new Error('签名修订的原始字节必须完整保留。');
        requirePermittedCertifiedChange(model,parsePdfDocumentModel(output),policy.permission);
      }
      return output;
    }
    private requireAst() {
      if (!this.documentAst) throw new Error('PDF document session is closed');
      return this.documentAst;
    }
    ast() { return this.documentAst; }
    readPreviewResource(resourceId: string) {
      if (resourceId.startsWith('embedded-media:')) return readPdfEmbeddedMediaResource(this.requireAst().model,resourceId);
      return readPdfAttachmentResource(this.requireAst().model, resourceId, this.filePath);
    }
    outputReceipt() { return this.cursor; }
    restoreCleanCursor() { this.cleanCursor = this.cursor; }
    acceptSaved(cursor: number) {
      if (!Number.isSafeInteger(cursor) || cursor < 0 || cursor > this.history.length) throw new Error('Invalid saved PDF cursor');
      this.cleanCursor = cursor;
    }

    // Count native objects, retained checkpoints and replay payloads separately.
    // Never restore an evicted AST or serialize its source just to report usage.
    resourceUsage() {
      const snapshot=this.documentAst;
      const history=this.history;
      const checkpoints=new Set<HistoryItem['before']>();
      let replayBytes=0;
      for(const change of history) {
        checkpoints.add(change.before);
        checkpoints.add(change.after);
        replayBytes+=Buffer.byteLength(JSON.stringify(change.command));
      }
      return {
        revision:snapshot?.revision, sourceBytes:snapshot?.baseModel.originalBytes.byteLength??0,
        decoded:snapshot?pdfContentCacheUsage(snapshot.model):{entries:0,estimatedBytes:0,editedStreams:0},
        queries:pdfQueryUsage(snapshot),ocr:pdfOcrCandidateUsage(snapshot),
        history:{entries:history.length,undo:this.cursor,redo:history.length-this.cursor,
          checkpoints:checkpoints.size,replayBytes,dirtyObjects:snapshot?.pendingObjects.size??0,
          editedStreams:snapshot?.contentStreams.size??0},
      };
    }

    releaseDerivedResources() {
      if(this.documentAst) evictPdfContentCache(this.documentAst.model);
    }

    close() {
      this.releaseDerivedResources();
      if (this.documentAst) {
        clearOcrCandidates(this.documentAst);
        attachmentResources.retire(this.documentAst);
      }
      this.#protection?.close();
      this.history.splice(0);
      this.documentAst = undefined;
      this.#initialAst = undefined;
      this.model = undefined;
      this.cursor = 0;
      this.cleanCursor = 0;
    }
  };
}

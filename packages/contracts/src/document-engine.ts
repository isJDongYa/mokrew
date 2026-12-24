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
import { isObject } from './field-values.js';
export * from './document-compatibility.js';
import { trait } from '@mokrew/trait';
import type { PdfAccessPermission } from './pdf-protection.js';
export { officePasswordRequiredCode, pdfCertificateRequiredCode, pdfPasswordRequiredCode, pdfAccessPermissions } from './pdf-protection.js';
export type { PdfAccessPermission } from './pdf-protection.js';

export { pptxDirectoryErrorCode, pptxModifyPasswordRequiredCode } from './presentation-protection.js';

export type Format = 'docx' | 'xlsx' | 'pptx' | 'pdf';
export type DocumentFields = Record<string, unknown>;
export type SheetPosition = { row: number; column: number };
export type SheetParticipant = {
  name: string; color: number; sheet: string; start: SheetPosition; end: SheetPosition;
};
export type SheetRelocation =
  | { sheet: string; action: 'insert' | 'delete' | 'move'; axis: 'row' | 'column'; start: number; count: number; before: number; range?: string }
  | { sheet: string; action: 'cut'; range: string; destination: string; destinationSheet: string; undo: boolean };
export type SheetPresence = { revision: number; peers: SheetParticipant[]; changes: SheetRelocation[] };
export interface OpenDocument {
  id: string;
  name: string;
  path?: string;
  bytes: Uint8Array;
  signal?: AbortSignal;
  password?: string;
  modifyPassword?: string;
  /** A saved-file query must not participate in live workbook calculations. */
  isolatedRead?: boolean;
  /** A replaced PDF source starts a new AST lineage within the same open tab. */
  pdfInstance?: string;
  pdfRecipient?: { bundle: Uint8Array; password: string };
  pdfExternalXrefFiles?: ReadonlyMap<string, Uint8Array>;
  history: readonly DocumentFields[];
  cursor: number;
  cleanCursor: number;
}
export interface DocumentAsset { bytes: Uint8Array; mimeType: string }
export function isDocumentAsset(value: unknown): value is DocumentAsset {
  return isObject(value) && value.bytes instanceof Uint8Array && typeof value.mimeType === 'string';
}
/** saveId identifies one ordinary save in this binding. Export/print never receive it. */
export interface DocumentCompileOptions {
  password?: string;
  saveId?: string;
  /** Set by the destination owner for a new file. Never supplied by document commands. */
  newFile?: boolean;
  signal?: AbortSignal;
}
export interface DocumentTarget {
  product: string;
  version: string;
  platform: string;
  language: string;
  fonts: string;
  purpose: 'display' | 'print';
}
export interface DocumentEngine {
  probe(name: string, signature?: Uint8Array): boolean;
  open(source: OpenDocument, signal?: AbortSignal): Promise<void>;
  project(id: string, request: DocumentFields, signal?: AbortSignal): Promise<unknown>;
  compare?(id: string, otherId: string, selector: DocumentFields, savedSource: boolean, signal: AbortSignal): Promise<unknown>;
  editable(id: string, modifyPassword?: string): boolean | void;
  preflight?(id: string, command: DocumentFields, signal?: AbortSignal, checkQuality?: boolean): unknown;
  apply(id: string, command: DocumentFields, context?: { signal?: AbortSignal; typingGroup?: string; mergeTyping?: boolean; wordParagraphUpdate?: boolean; typingCount?: number }): unknown;
  historyInfo?(id: string): { undo: number; redo: number; discarded: number } | undefined;
  undo(id: string): boolean;
  redo(id: string): boolean;
  serialize(id: string, unchanged: boolean, options?: DocumentCompileOptions): Promise<Uint8Array>;
  asset(id: string, resource: string): Promise<DocumentAsset | undefined>;
  render(id: string, page: number, signal: AbortSignal): Promise<DocumentAsset>;
  /** Acknowledge the exact published bytes for an ordinary save. */
  saved(id: string, bytes: Uint8Array, saveId: string): void;
  /** Release an unacknowledged compilation without disturbing a later save or a reopened document. */
  discardSave(id: string, saveId: string): void;
  close(id: string): void;
}
export const documentEngine = (format: Format) => trait<DocumentEngine>('mokrew.document.engine.' + format, 'mixed',
  'probe', 'open', 'project', 'editable', ...(format === 'pptx' ? ['preflight', 'compare'] as const : []), 'apply', 'undo', 'redo', 'serialize', 'asset', 'render', 'saved', 'discardSave', 'close');

export type ScanImage = { name: string; bytes: Uint8Array };
export type ScanPaper = 'image' | 'a4' | 'letter';
export type ScanPdfOptions = { paper: ScanPaper; orientation: 'auto' | 'portrait' | 'landscape'; margin: number; dpi: number };
export interface ScanPdfEngine {
  inspectScanImage(source: ScanImage, signal: AbortSignal): Promise<{ width: number; height: number; thumbnail: string }>;
  composeScanPdf(sources: ScanImage[], name: string, options: ScanPdfOptions, signal: AbortSignal): Promise<Uint8Array>;
}
export const scanPdfEngine = trait<ScanPdfEngine>('mokrew.document.scan-pdf', 'call', 'inspectScanImage', 'composeScanPdf');

export interface CreateDocxEngine {
  createBlankDocx(template?:Uint8Array): Uint8Array;
}
export const createDocxEngine = trait<CreateDocxEngine>('mokrew.document.create-docx', 'call', 'createBlankDocx');
export interface CreateXlsxEngine {
  createBlankXlsx(): Uint8Array;
}
export const createXlsxEngine = trait<CreateXlsxEngine>('mokrew.document.create-xlsx', 'call', 'createBlankXlsx');
export interface CreatePptxEngine {
  createBlankPptx(initialSlides?: 0 | 1): Uint8Array;
  recoverPptxDirectory(input: Uint8Array, signal?: AbortSignal): { bytes: Uint8Array; parts: number; slides: number };
}
export const createPptxEngine = trait<CreatePptxEngine>('mokrew.document.create-pptx', 'call', 'createBlankPptx', 'recoverPptxDirectory');

export interface CreatePdfEngine {
  createBlankPdf(): Uint8Array;
  createPdfFromTemplate(source: Uint8Array | undefined, previewOnly: boolean, repair?:'zero-offset'): {
    recovery?: DocumentFields;
    structure: { root: string; pages: { mediaBox: number[]; cropBox: number[]; resources: string[]; rotation: number; userUnit: number }[] };
    bytes?: Uint8Array;
  };
}
export const createPdfEngine = trait<CreatePdfEngine>('mokrew.document.create-pdf', 'call', 'createBlankPdf', 'createPdfFromTemplate');

export type WordPdfProperties = { title?: string; author?: string; subject?: string; keywords?: string };
export type PrintDeviceSettings = {
  deviceName: string;
  copies: number;
  collate: boolean;
  duplex: 'simplex' | 'longEdge' | 'shortEdge';
  background: boolean;
};

export type PrintedPage = {
  label: string; width: number; height: number;
  wordProperties?: WordPdfProperties;
  wordOutline?: { title: string; level: number; top: number }[];
};
export interface PrintRasterizer {
  rasterPrintedPdf(bytes: Uint8Array, plan: readonly PrintedPage[], signal: AbortSignal): Promise<{ label: string; base64: string }[]>;
}
export const printRasterizer = trait<PrintRasterizer>('mokrew.document.raster-print', 'call', 'rasterPrintedPdf');

export interface PdfReadAccess {
  authenticatedAs: 'user' | 'owner';
  method: 'AESV4' | 'AESV3' | 'AESV2' | 'RC4' | 'Identity';
  keyLengthBits: number;
  encryptMetadata: boolean;
  permissions: PdfAccessPermission[];
  print: boolean;
  printHigh: boolean;
  copy: boolean;
  assistive?: boolean;
  modify: boolean;
  annotate: boolean;
  form: boolean;
  assemble: boolean;
}

interface PdfProtectionBase {
  currentPassword?: string;
  permissions: readonly PdfAccessPermission[];
  encryptMetadata: boolean;
}

export interface PdfPasswordProtectionSettings extends PdfProtectionBase {
  method?: 'password';
  userPassword: string;
  ownerPassword: string;
}

export interface PdfCertificateProtectionSettings extends PdfProtectionBase {
  method: 'certificate';
  certificates: readonly Uint8Array[];
}

export interface PdfRemovePasswordSettings {
  method: 'remove-password';
  currentPassword: string;
}

export type PdfProtectionSettings = PdfPasswordProtectionSettings | PdfCertificateProtectionSettings | PdfRemovePasswordSettings;

export interface PdfProtectionEngine {
  protectPdf(documentId: string, settings: PdfProtectionSettings): Uint8Array | Promise<Uint8Array>;
}

export const pdfProtectionEngine = trait<PdfProtectionEngine>('mokrew.document.protect-pdf', 'call', 'protectPdf');

export interface PdfSigningIdentity {
  fingerprint: string;
  subject: string;
  issuer: string;
  validFrom: string;
  validUntil: string;
  algorithm: 'RSA' | 'EC';
}

export interface PdfSigningTargets {
  source?: {revision:number; dirty:boolean; sha256:string; size:number};
  fields: { id: string; label: string; staticDocumentCheck?: boolean; seed?: {
    reasons?: string[];
    certification?: 0 | 1 | 2 | 3;
    timestampAuthority?: string;
    credentialEnrollment?: string;
    signaturePolicy?: {
      oid: string;
      confirmation: string;
      digest?: { algorithm: string; value: string };
      commitments: string[];
      commitmentRequired: boolean;
    };
  } }[];
  canCertify: boolean;
  canTimestamp?: boolean;
  reason?: string;
}

export interface PdfSigningRequest {
  fieldId: string;
  fingerprint: string;
  kind: 'approval' | 'certification';
  permission?: 1 | 2 | 3;
  reason?: string;
  timestampAuthority?: string;
  staticDocumentCheck?: boolean;
  approvedSignaturePolicy?: string;
  signatureCommitment?: string;
}

export interface PdfSigningEngine {
  inspectPdfSigningIdentities(pfx: Uint8Array, password: string, signal?: AbortSignal): Promise<PdfSigningIdentity[]>;
  pdfSigningTargets(source: Uint8Array, signal?: AbortSignal): Promise<PdfSigningTargets>;
  signPdf(source: Uint8Array, pfx: Uint8Array, password: string, request: PdfSigningRequest, signal?: AbortSignal): Promise<Uint8Array>;
  appendPdfDocumentTimestamp(source: Uint8Array, authority: string, signal?: AbortSignal): Promise<Uint8Array>;
}

export const pdfSigningEngine = trait<PdfSigningEngine>('mokrew.document.sign-pdf', 'call',
  'inspectPdfSigningIdentities', 'pdfSigningTargets', 'signPdf', 'appendPdfDocumentTimestamp');

export interface PdfSigningCertificate extends PdfSigningIdentity {
  id: string;
  label: string;
  removalPending?: true;
}

export interface StoredPdfSigningCertificate extends PdfSigningCertificate {
  credential: string;
  deleting?: true;
}

import { labelPrintedPdf } from '@mokrew/document/pdf/printed-pages';
import { projectDocument, reviewDocument } from './read-projection.js';
import type { DocumentReviews } from './compatibility/index.js';
import {readRecipientWorksheet} from './word-merge-files.js';
import {saveNewWordFiles} from './word-output-files.js';
import {saveWordPictures} from './word-pictures.js';
import { type Binding, DocumentSessions, astRequest, branchHistory, historyNode } from './document-session.js';
import { docxSelection, docxRevisionConflict, type DocxSelection } from './docx-history.js';
import { checkDocxReference, resolveDocxReferences } from '@mokrew/contracts/docx-reference';
import { commandKind, type DocumentHandlers } from '@mokrew/contracts/document-tools';
import type { ManagedCredentialEnvironment } from '@mokrew/contracts/environment';
import { renderPdfPageOutput } from './pdf-page-output.js';
import type { Operations } from '@mokrew/contracts/operations';
import { documentEngine, pdfAccessPermissions } from '@mokrew/contracts/document-engine';
import { pdfCertificateRequiredCode, pdfExternalXrefFileLimit, pdfExternalXrefName,
  pdfExternalXrefRequiredCode } from '@mokrew/contracts/pdf-protection';
import type { CreateDocxEngine, CreatePdfEngine, CreatePptxEngine, CreateXlsxEngine, DocumentEngine, Format, OpenDocument, PdfAccessPermission, PdfProtectionEngine, PdfProtectionSettings, PdfSigningEngine, PdfSigningRequest, PrintRasterizer, ScanPdfEngine, ScanPdfOptions } from '@mokrew/contracts/document-engine';
import { versionOf } from '@mokrew/contracts/file-text';
import { documentFormat } from '@mokrew/contracts/file-format';
import type { ConversationReference } from '@mokrew/contracts/references';
import { officeSourceVersionViews, pdfSaveConflictCode, pptxSaveConflictCode, wordSaveConflictCode, xlsxSaveConflictCode } from '@mokrew/contracts/document-version';
import type { WordSourceVersions } from '@mokrew/contracts/document-version';
import type { Trait } from '@mokrew/trait';
export type { Format } from '@mokrew/contracts/document-engine';
import { createHash, hash as cryptoHash, randomUUID } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import { WorkbookPresence } from './sheet-presence.js';
import { compileWorksheetOutput } from './xlsx-output.js';
import { WorkbookRequests } from './xlsx-requests.js';
import { readWorkbookAst } from './xlsx-read.js';
import { isDeepStrictEqual } from 'node:util';
import { basename, dirname, extname, isAbsolute, join } from 'node:path';
import type { Resources } from '@mokrew/growth.resources/resources';
import { now, optionalString, record, string } from '@mokrew/contracts/schema';
import type { State } from '@mokrew/contracts/schema';
import { hasPresentationReferences, PptxEditorUse, presentationClient } from './pptxEditorUse.js';
import type { Store } from '@mokrew/storage';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { withToolResultAccess, pptxSelectionReply, sessionOwner, ToolExecutionError } from '@mokrew/contracts/tool';
import type { ToolContext } from '@mokrew/contracts/tool';
import { PdfLiveAccess } from './pdf-live-access.js';
import { PdfCertificateRegistry } from './pdf-certificates.js';
import type { DocumentFiles } from './storage/index.js';
import { convertPdfToPptx } from './pdfPptxConversion.js';
import { convertPdfToDocx } from './pdfDocxConversion.js';
import { convertPdfToXlsx } from './pdfXlsxConversion.js';
import { pdfSnapshotIdentity, readPdfSnapshot } from './pdf-read.js';
import { readOfficeSelection } from './reference-selection.js';

type Fields = Record<string, unknown>;
// Use the same snapshot identity for indirect and explicit DOCX reads.
const wordReads = channel('mokrew.docx.source');
function wordReadSource(entry: {id:string; revision:number} | {path:string; version:string}, route:string, scope?:unknown) {
  const source = 'revision' in entry
    ? { kind:'session' as const, id:entry.id, revision:entry.revision }
    : { kind:'saved' as const, path:entry.path, version:entry.version };
  if (wordReads.hasSubscribers) {
    // Paths, excerpts, searches and resource data stay out of diagnostic events.
    const snapshot = createHash('sha256').update(JSON.stringify(source)).digest('hex');
    wordReads.publish({ route, source:source.kind, snapshot,
      ...(source.kind==='session' ? {revision:source.revision} : {version:source.version}),
      ...(typeof scope==='string' && /^[a-zA-Z][a-zA-Z-]{0,58}$/u.test(scope) ? {scope} : {}) });
  }
  return source;
}

type PdfOutputReader = { id:string; provider:DocumentEngine; origin:Fields; verify:()=>void };
type PdfXrefCompanion = { id: string; name: string; path: string; hash: string };
const xrefCompanionLimit = 8;
const xrefStorageId = /^xref-[a-f0-9-]{36}$/u;
type NativeDocumentCommand = Fields & { kind: string };
function nativeDocumentCommand(value: unknown): NativeDocumentCommand {
  const command = record(value, '编辑命令');
  if (typeof command.kind !== 'string' || !commandKind.test(command.kind)) {
    throw new Error('编辑命令必须包含有效的 kind，例如 word.setRunFormat');
  }
  return command as NativeDocumentCommand;
}
const wordTrackedCommands = new Set([
  'word.setParagraph', 'word.setParagraphs', 'word.setParagraphFormat', 'word.setRunFormat',
  'word.moveText', 'word.moveParagraphs', 'word.setTableProperties', 'word.setTableRowProperties', 'word.setTableCellProperties',
  'word.insertTableRow', 'word.deleteTableRow', 'word.insertTableColumn', 'word.deleteTableColumn',
  'word.applyComparisonEdits', 'word.replaceTextAsRevision',
]);

function withWordCommandDates(command: Fields, fromAgent: boolean): Fields {
  const date = now();
  const stamp = (operation: Fields): Fields => {
    if ((operation.kind === 'word.addComment' || operation.kind === 'word.replyComment') && operation.date === undefined) {
      return { ...operation, date };
    }
    if (typeof operation.kind !== 'string' || !wordTrackedCommands.has(operation.kind)) return operation;
    return { ...operation, revisionDate: operation.revisionDate ?? date,
      ...(fromAgent && operation.revisionAuthor === undefined ? {revisionAuthor:'Mokrew Agent'} : {}) };
  };
  if (command.kind !== 'document.batch' || !Array.isArray(command.commands)) return stamp(command);
  return { ...command, commands: command.commands.map(operation =>
    operation && typeof operation === 'object' && !Array.isArray(operation) ? stamp(operation as Fields) : operation) };
}

type RelocatedWorkbook={bytes:Uint8Array;baseline?:Uint8Array;history:Fields[]};
type PdfReplayResource={operation:number;field:'dataBase64'|'fontBase64';sha256:string};
type PdfTransaction = {
  actor:'agent'|'user';
  operations:string[];
  revision:number;
  request?:{id:string;digest:string};
  replay?:{version:1;digest:string;resources?:PdfReplayResource[]};
};

// The persisted sequence includes redo entries. Detect missing, reordered or
// corrupted commands before any of the original content is made available.
// Encrypted command payloads remain authenticated by the credential store.
function pdfReplayDigest(id:string, index:number, command:Fields) {
  return versionOf(Buffer.from(JSON.stringify([1,id,index,command])));
}

function pdfReplayReceipt(id:string,index:number,command:Fields):NonNullable<PdfTransaction['replay']> {
  const resources:PdfReplayResource[]=[];
  const commands=Array.isArray(command.commands) ? command.commands : [command];
  for (const [operation,item] of commands.entries()) {
    for (const field of ['dataBase64','fontBase64'] as const) {
      const value=field==='fontBase64' ? item.replacement?.fontBase64 : item.dataBase64;
      if (typeof value==='string' && value) {
        resources.push({operation,field,sha256:createHash('sha256').update(value,'base64').digest('hex')});
      }
    }
  }
  return {version:1,digest:pdfReplayDigest(id,index,command),...(resources.length?{resources}:{})};
}

// Stop before returning any commands to the engine. A missing attachment cannot
// become an empty attachment, and the original redo tail must remain recoverable.
function verifyPdfHistory(entry:DocumentEntry) {
  const receipts=entry.pdfTransactions;
  if (!receipts?.some(item=>item?.replay)) return;
  if (entry.history.length!==receipts.length) throw new Error('PDF 恢复命令数量不符，已保留草稿');
  let verified=0;
  for (const [index,transaction] of receipts.entries()) {
    const receipt=transaction?.replay;
    if (!receipt) continue;
    const command=entry.history[index];
    if (command && receipt.version===1 && receipt.digest===pdfReplayDigest(entry.id,index,command)) {
      if (verified===index) verified++;
      continue;
    }
    if (receipt.version===1 && Array.isArray(receipt.resources)) {
      const commands=Array.isArray(command?.commands) ? command.commands : [command];
      const unavailable=receipt.resources.flatMap(resource=>{
        if (!resource || !Number.isSafeInteger(resource.operation) || resource.operation<0 || resource.operation>=1000 ||
          !['dataBase64','fontBase64'].includes(resource.field) || !/^[0-9a-f]{64}$/u.test(resource.sha256)) return [];
        const item=commands[resource.operation];
        const value=resource.field==='fontBase64' ? item?.replacement?.fontBase64 : item?.dataBase64;
        const missing=typeof value!=='string' || !value;
        if (!missing && createHash('sha256').update(value,'base64').digest('hex')===resource.sha256) return [];
        return [{operation:resource.operation+1,field:resource.field,sha256:resource.sha256,missing}];
      });
      if (unavailable.length) {
        const names=unavailable.map(item=>'第 '+item.operation+' 项'+(item.field==='fontBase64'?'字体':'数据')
          +' SHA-256 '+item.sha256.slice(0,12)+(item.missing?' 缺失':' 损坏'));
        throw Object.assign(new Error('PDF 恢复命令第 '+(index+1)+' 步输入资源不可用（'+names.join('、')
          +'）。校验停在第 '+verified+' 步，已保留草稿。'),
          {code:'PDF_RECOVERY_RESOURCES',verifiedThrough:verified,failedStep:index+1,unavailable});
      }
    }
    throw new Error('PDF 恢复命令第 ' + (index + 1) + ' 步版本或摘要不符，已保留草稿');
  }
}

// Persist only the operation names and request and replay digests. Content stays in the
// normal protected or unprotected command history, never in these receipts.
function pdfRequestIdentity(args:Fields, actor:PdfTransaction['actor']) {
  if (args.requestId===undefined) return;
  if (typeof args.requestId!=='string' || !/^[a-zA-Z0-9._:-]{1,128}$/u.test(args.requestId)) {
    throw new Error('PDF 编辑请求标识无效');
  }
  const digest=versionOf(Buffer.from(JSON.stringify([actor,args.revision,args.edit,args.command],(_,value)=>
    value && typeof value==='object' && !Array.isArray(value)
      ? Object.fromEntries(Object.keys(value).sort().map(key=>[key,value[key]])) : value)));
  return {id:versionOf(Buffer.from(args.requestId)),digest};
}

export interface DocumentEntry {
  lineage?: string[];
  id: string;
  schema?: 1;
  path?: string;
  shared?: true;
  liveSource?: true;
  recoveryBase?: string;
  pdfInstance?: string;
  pdfCertificateSession?: true;
  pdfEditorOwner?: string;
  pdfTransactions?: (PdfTransaction|null)[];
  sessionId?: string;
  homeWorkspaceId?: string;
  workspaceId?: string;
  resourceId?: string;
  name: string;
  format: Format;
  version: string;
  history: Fields[];
  docxSelections?: DocxSelection[];
  docxRecovery?: { source?:string; parts:{part:string; detail:string; retained:true}[] };
  xlsxJournal?: {version:1;digest:string;baseline?:string};
  xlsxAudit?: {revision:number;actor:'agent'|'human';kind:string;time:string;approved:boolean;nodes:number;parts:number}[];
  protectedHistory?: { credential: string; length: number };
  cursor: number;
  cleanCursor: number;
  revision: number;
  mode: 'read' | 'edit';
  peerDiskVersion?: string;
  password?: string;
  modifyPasswordCredential?: string;
  pdfXrefCompanions?: PdfXrefCompanion[];
  pending?: { saveId?: string; node?: string; revision?: number; hash: string; path: string; cursor: number; wordBackup?: string;
    staging?: {id:string; dev:number; ino:number}; docxStage?: { name: string; dev: number; ino: number } };
}

interface PptxRequest {
  hash: string;
  result: Promise<unknown>;
  completed: boolean;
}

type SavedDocumentRead<T> = (
  entry: { id: string; name: string; path: string; format: Format; version: string },
  engine: DocumentEngine,
) => Promise<T>;

export class Documents {
  readonly certificates: PdfCertificateRegistry;
  private readonly folder: string;
  private readonly sessions = new DocumentSessions<{ format: Format; provider: DocumentEngine; path?: string; ready: Promise<void>; pdfAccess?:PdfLiveAccess }>(format => this.formatEngine(format));
  private readonly engines = this.sessions.bindings;
  private readonly writing = new WeakMap<Binding,string>();
  private readonly workbookSaves = new Map<string, Promise<void>>();
  // Keep only registration IDs, scoped by the live engine instance.
  // Closing or replacing that engine drops any chance of reuse.
  private readonly pptxImageIds = new WeakMap<object, Map<string, string>>();
  private readonly originals = new Map<string, Buffer>();
  // Only retain address changes, scoped to the live engine. A discontinuity
  // (save, reload, undo or another engine) prevents speculative remapping.
  private readonly wordMovements = new WeakMap<object, {base:number; steps:readonly unknown[]}[]>();
  private readonly docxRequests = new Map<string, Map<string, { digest: string; response: Promise<unknown> }>>();
  private readonly presence = new WorkbookPresence();
  private readonly workbookRequests = new WorkbookRequests();
  sheetPresence(id: string, args: Fields) {
    const entry = this.get(id);
    if (entry.format !== 'xlsx') throw new Error('请选择工作簿');
    return this.presence.sync(id, entry.revision, args);
  }
  private readonly pptxRequests = new Map<string, { entries: Map<string, PptxRequest>; completed: number }>();
  readonly presentationEditors = new PptxEditorUse();
  // An engine session can have multiple async saves. A completed save invalidates
  // older continuations even when the resulting bytes match the previous version.
  private readonly pdfPublications = new WeakMap<object, object>();
  private readonly sourceStamps = new Map<string, string>();

  constructor(readonly store: Store, readonly resources: Pick<Resources, 'bytes' | 'create' | 'describe' | 'get'>,
    readonly tools: Pick<ToolKit, 'path' | 'plan' | 'scope'>,
    private readonly files: DocumentFiles, private readonly credentials: ManagedCredentialEnvironment,
    private readonly formatEngine: (format: Format) => DocumentEngine | undefined,
    readonly context: (args: Record<string, unknown>, signal: AbortSignal) => ToolContext,
    private readonly scanner?: () => ScanPdfEngine | undefined,
    private readonly rasterizer?: () => PrintRasterizer | undefined,
    private readonly signer?: () => PdfSigningEngine | undefined,
    private readonly protector?: () => PdfProtectionEngine | undefined,
    private readonly createDocx?: () => CreateDocxEngine | undefined, private readonly createXlsx?: () => CreateXlsxEngine | undefined,
    private readonly createPptx?: () => CreatePptxEngine | undefined,
    private readonly createPdf?: () => CreatePdfEngine | undefined,
    private readonly reviewService?: () => DocumentReviews) {
    this.certificates = new PdfCertificateRegistry(store, credentials);
    this.folder = store.paths.documents;
    this.files.mkdirSync(this.folder, { mode: 0o700, recursive: true });
    this.files.initializeBackups(store.paths.wordBackups);
  }

  private bytes(entry: DocumentEntry): Buffer {
    const loaded = this.originals.get(entry.id);
    if (loaded) return loaded;
    if (!entry.liveSource) return this.files.readFileSync(join(this.folder, entry.id));
    if (entry.recoveryBase) {
      const data=this.files.readFileSync(join(this.folder, entry.recoveryBase));
      if (entry.format==='xlsx' && 'base-'+versionOf(data)!==entry.recoveryBase)
        throw Object.assign(new Error('工作簿恢复基线损坏，已保留原文件'),{code:'XLSX_RECOVERY_BASE'});
      if (entry.format === 'pdf' && 'base-' + versionOf(data) !== entry.recoveryBase)
        throw new Error('PDF 恢复基线摘要不符，已保留草稿和恢复文件');
      return data;
    }
    if (entry.path) return this.files.readFileSync(entry.path);
    if (entry.resourceId) return this.resources.bytes(entry.resourceId);
    throw new Error('文档来源已不可用');
  }
  private keepBase(bytes: Buffer): string {
    const key = 'base-' + versionOf(bytes);
    const file = join(this.folder, key);
    if (!this.files.existsSync(file)) this.files.atomicWriteNew(file, bytes, 0o600);
    return key;
  }
  private releaseBase(key: string | undefined): void {
    if (!key || this.store.read().documents?.some(item => item.recoveryBase === key)) return;
    const file = join(this.folder, key);
    if (this.files.existsSync(file)) this.files.unlinkSync(file);
  }
  recover(): void {
    this.certificates.recover();
    const entries = this.store.read().documents ?? [];
    for (const entry of entries) this.checkState(entry);
    for (const entry of entries) if (entry.pending) this.get(entry.id);
    const current = this.store.read().documents ?? [];
    const oldFiles = current.filter(entry => !entry.liveSource);
    const retained = new Map(oldFiles.filter(entry => entry.cursor !== entry.cleanCursor)
      .map(entry => [entry.id, this.keepBase(this.bytes(entry))]));
    const clean = current.filter(entry => entry.cursor === entry.cleanCursor && this.historyLength(entry) > 0);
    if (oldFiles.length || clean.length || current.some(entry => entry.schema === undefined)) {
      const reset = new Set(clean.map(entry => entry.id));
      this.store.write(state => {
        for (const entry of state.documents ?? []) {
          entry.schema = 1;
          entry.liveSource = true;
          entry.recoveryBase ??= retained.get(entry.id);
          if (reset.has(entry.id)) {
            entry.history = [];
            delete entry.docxSelections;
            delete entry.xlsxJournal;
            delete entry.pdfTransactions;
            delete entry.protectedHistory;
            delete entry.recoveryBase;
            entry.cursor = entry.cleanCursor = 0;
            delete entry.lineage;
            entry.revision += 1;
          }
        }
      });
      for (const entry of clean) if (entry.protectedHistory) this.credentials.remove(entry.protectedHistory.credential);
    }
    for (const entry of oldFiles) {
      const file = join(this.folder, entry.id);
      if (this.files.existsSync(file)) this.files.unlinkSync(file);
    }
    this.files.cleanBackups();
    const companionIds = new Set(entries.flatMap(entry => entry.pdfXrefCompanions?.map(item => item.id) ?? []));
    const recoveryBases = new Set((this.store.read().documents ?? []).map(entry => entry.recoveryBase));
    for (const file of this.files.readdirSync(this.folder)) {
      if (xrefStorageId.test(file) && !companionIds.has(file)) this.files.unlinkSync(join(this.folder, file));
      if (/^base-[a-f0-9]{64}$/u.test(file) && !recoveryBases.has(file)) this.files.unlinkSync(join(this.folder, file));
    }
  }
  private checkState(entry: DocumentEntry): void {
    const sealed = entry.protectedHistory;
    const length = this.historyLength(entry);
    if ((entry.schema !== undefined && entry.schema !== 1) || !Array.isArray(entry.history)
      || entry.recoveryBase && !/^base-[a-f0-9]{64}$/u.test(entry.recoveryBase)
      || sealed && (!['pdf','xlsx','docx'].includes(entry.format) || entry.history.length || !Number.isSafeInteger(sealed.length) || sealed.length < 1)
      || entry.pdfXrefCompanions && (entry.format !== 'pdf' || !Array.isArray(entry.pdfXrefCompanions)
        || entry.pdfXrefCompanions.length > xrefCompanionLimit || entry.pdfXrefCompanions.some(item =>
          !xrefStorageId.test(item.id) || !pdfExternalXrefName.test(item.name) || !isAbsolute(item.path)
          || basename(item.path) !== item.name || !/^[a-f0-9]{64}$/u.test(item.hash)))
      || entry.modifyPasswordCredential !== undefined && (entry.format !== 'pptx'
        || typeof entry.modifyPasswordCredential !== 'string' || !/^[a-f0-9-]{36}$/u.test(entry.modifyPasswordCredential))
      || !Number.isInteger(entry.revision) || entry.revision < 0
      || !Number.isInteger(entry.cursor) || entry.cursor < 0 || entry.cursor > length
      || !Number.isInteger(entry.cleanCursor) || entry.cleanCursor < -1 || entry.cleanCursor > length
      || !['docx', 'xlsx', 'pptx', 'pdf'].includes(entry.format) || !['read', 'edit'].includes(entry.mode)) {
      throw new Error('文档状态版本无效 ' + entry.id);
    }
  }
  private historyLength(entry: DocumentEntry): number {
    return entry.protectedHistory?.length ?? entry.history?.length;
  }
  private history(entry: DocumentEntry): Fields[] {
    const sealed = entry.protectedHistory;
    if (!sealed && entry.format === 'pdf') {
      verifyPdfHistory(entry);
      return entry.history;
    }
    const description = entry.format === 'docx' ? '受保护的 Word 编辑历史' : entry.format === 'pdf' ? '受保护的 PDF 编辑历史' : '受保护的文档编辑历史';
    const saved = sealed && record(JSON.parse(this.credentials.get(sealed.credential)), description);
    if (sealed && (!saved || saved.id !== entry.id || !Array.isArray(saved.commands) || saved.commands.length !== sealed.length))
      throw new Error(description + '无效');
    const commands = (saved ? saved.commands : entry.history) as Fields[];
    if (entry.format==='xlsx' && entry.xlsxJournal) {
      const journal=entry.xlsxJournal;
      if (journal.version!==1 || journal.digest!==this.xlsxDigest(entry.id,journal.baseline,entry.cursor,commands)
          || entry.recoveryBase && entry.recoveryBase!==journal.baseline)
        throw Object.assign(new Error('工作簿恢复记录不完整，已保留原文件'),{code:'XLSX_RECOVERY_HISTORY'});
    }
    return commands;
  }
  private xlsxDigest(id:string,base:string|undefined,cursor:number,commands:Fields[]) {
    return versionOf(Buffer.from(JSON.stringify([1,id,base,cursor,commands])));
  }
  workbookAuditTrail(id:string) {
    const item=this.get(id);
    if(item.format!=='xlsx') throw new Error('请选择工作簿');
    return structuredClone(item.xlsxAudit ?? []);
  }
  private input(entry: DocumentEntry, suppliedPassword?:string): OpenDocument {
    this.checkState(entry);
    const bytes = this.bytes(entry);
    if (entry.pdfXrefCompanions?.length && !entry.recoveryBase && !this.originals.has(entry.id) && versionOf(bytes) !== entry.version)
      throw new Error('PDF 来源已更改，请重新打开并授权此版本的交叉引用文件。');
    return { id: entry.id, name: entry.name, path: entry.path, bytes,
      ...(entry.pdfInstance ? {pdfInstance:entry.pdfInstance} : {}),
      password: suppliedPassword ?? (entry.password ? this.credentials.get(entry.password) : undefined),
      ...(entry.modifyPasswordCredential ? {
        modifyPassword: documentPassword(JSON.parse(this.credentials.get(entry.modifyPasswordCredential))),
      } : {}),
      ...(entry.pdfXrefCompanions ? { pdfExternalXrefFiles: new Map(entry.pdfXrefCompanions.map(item => {
        const bytes = this.readPdfXrefCompanion(join(this.folder, item.id));
        if (versionOf(bytes) !== item.hash) throw new Error('已保存的 PDF 交叉引用文件校验失败，请重新打开 PDF 并选择文件。');
        return [item.name, bytes];
      })) } : {}),
      history: this.history(entry), cursor: entry.cursor, cleanCursor: entry.cleanCursor };
  }

  private checkPdfCompanion(companion:PdfXrefCompanion) {
    if (!this.files.existsSync(companion.path) || versionOf(this.readPdfXrefCompanion(companion.path)) !== companion.hash)
      throw new Error('所选 PDF 交叉引用文件已变更，请重新打开 PDF 并选择文件。');
  }
  private readPdfXrefCompanion(path: string): Buffer {
    const info = this.files.statSync(path);
    if (!info.isFile() || info.size < 1 || info.size > pdfExternalXrefFileLimit) {
      throw new Error('请选择 16 MiB 以内的本地 PDF 交叉引用文件。');
    }
    const bytes = this.files.readFileSync(path);
    if (bytes.length !== info.size) throw new Error('PDF 交叉引用文件已变更，请重新选择。');
    return bytes;
  }
  async validateProvider(contract: Trait, engine: DocumentEngine): Promise<() => void> {
    const entries = (this.store.read().documents ?? []).filter(entry => documentEngine(entry.format).id === contract.id);
    for (const entry of entries) {
      const source = this.input(entry);
      if (!engine.probe(entry.name, source.bytes.subarray(0, 8))) throw new Error('候选引擎不支持已打开的文档 ' + entry.id);
      try { await engine.open(source) }
      catch (error) {
        if (entry.format === 'pdf' && entry.mode === 'read' && error instanceof Error
          && 'code' in error && error.code === pdfCertificateRequiredCode) continue;
        throw error;
      }
      if (entry.mode === 'edit') engine.editable(entry.id);
    }
    return () => {
      const current = (this.store.read().documents ?? []).filter(entry => documentEngine(entry.format).id === contract.id);
      if (current.length !== entries.length || current.some((entry, index) =>
        entry.id !== entries[index]?.id || entry.revision !== entries[index]?.revision
        || entry.path !== entries[index]?.path || entry.version !== entries[index]?.version || entry.mode !== entries[index]?.mode
        || historyNode(entry) !== historyNode(entries[index]!) || entry.pending || entries[index]?.pending)) {
        throw new Error('文档在验证候选引擎期间已有更新');
      }
    };
  }
  providerReplaced(contract: Trait, previous: DocumentEngine, current: DocumentEngine): void {
    // The candidate opened the exact revision and history before publication.
    // Rotate each binding, including its save receipt and preview lifetime.
    const retiring: string[] = [];
    for (const [id, binding] of this.engines) {
      if (binding.provider !== previous || documentEngine(binding.format).id !== contract.id) continue;
      this.engines.set(id, { ...binding, provider: current, ready: Promise.resolve() });
      retiring.push(id);
    }
    const errors: unknown[] = [];
    for (const id of retiring) {
      try { previous.close(id) }
      catch (error) { errors.push(error) }
    }
    if (errors.length) throw new AggregateError(errors, '未能关闭旧文档会话');
  }
  private get(id: string, relocation?: RelocatedWorkbook): DocumentEntry {
    const entry = this.store.read().documents?.find(item => item.id === id);
    if (!entry) throw new Error('文档会话已关闭');
    return entry.pending ? this.recoverSave(entry,relocation) : entry;
  }
  private documentReadPath(context:ToolContext, input:unknown):string {
    const path=this.tools.path(context,input,{mode:'read'});
    // Extensionless files can be identified as PDF by the signature probe.
    // Enforce the same workspace boundary as a referenced PDF before that probe.
    const format=documentFormat(path);
    if (context.callId!==undefined && (!format || format==='pdf')) {
      return this.tools.path(context,path,{mode:'read',workspaceOnly:true});
    }
    return path;
  }
  private pdfEditorOwner(context:ToolContext) {
    return JSON.stringify([context.session.workspaceId,context.homeWorkspaceId,sessionOwner(context)]);
  }
  private checkPdfEditorOwner(entry:DocumentEntry, context:ToolContext) {
    if (entry.format==='pdf' && entry.shared && entry.pdfEditorOwner!==undefined &&
      entry.pdfEditorOwner!==this.pdfEditorOwner(context) && !this.referenced(entry.id,context)) {
      throw new Error('PDF 草稿不属于当前会话，请先在会话中引用此文档');
    }
  }
  private referenced(id: string, context: ToolContext): boolean {
    return Boolean(sessionOwner(context) && context.session.turns.some(turn => [turn.input,
      ...turn.steps.flatMap(step => step.kind === 'supplement' ? [step.input] : []),
    ].some(input => input.references.some(reference => reference.kind === 'document' && reference.documentId === id))));
  }
  documentInScope(id: string, context?: ToolContext): string {
    if (!context) return id;
    const sessionId = sessionOwner(context);
    const { homeWorkspaceId } = context;
    const entry = this.get(id);
    if (entry.shared && entry.path && context.callId === undefined) {
      this.checkPdfEditorOwner(entry,context);
      this.tools.path(context, entry.path, { mode: 'read' });
      return id;
    }
    if ((entry.sessionId === sessionId && entry.homeWorkspaceId === homeWorkspaceId) || this.referenced(id, context)) return id;
    if (homeWorkspaceId || entry.homeWorkspaceId || entry.sessionId || !sessionId) throw new Error('文档不属于当前会话');
    this.store.write(next => { next.documents!.find(item => item.id === id)!.sessionId = sessionId });
    return id;
  }
  private recoverSave(entry: DocumentEntry, relocation?: RelocatedWorkbook): DocumentEntry {
    const pending = entry.pending!;
    if (pending.node !== undefined && pending.node !== historyNode(entry, pending.cursor))
      throw new Error('待确认保存对应的历史分支已失效');
    const saved = historyFormat(entry.format) ? this.files.reconcile(pending)
      : this.files.existsSync(pending.path) && versionOf(this.files.readFileSync(pending.path)) === pending.hash;
    if (pending.wordBackup) this.files.settleBackup(pending.path, pending.wordBackup, saved);
    const result = this.store.write(next => {
      const document = next.documents!.find(item => item.id === entry.id)!;
      if (saved) {
        // Advancing the public revision is part of settlement. A failed
        // staging attempt leaves the previously issued editor references valid.
        // Older journals recorded the increment before publishing.
        if (historyFormat(entry.format) && document.revision===pending.revision) document.revision++;
        document.version = pending.hash;
        if (document.path !== pending.path) document.name = basename(pending.path);
        document.path = pending.path;
        document.cleanCursor = pending.cursor;
        if (document.cursor === pending.cursor) delete document.recoveryBase;
        delete document.peerDiskVersion;
        if(document.format==='xlsx' && relocation) {
          document.history=relocation.history;
          document.xlsxJournal={version:1,digest:this.xlsxDigest(document.id,undefined,document.cursor,document.history)};
        }
        if (document.format === 'xlsx') for (const peer of next.documents ?? []) {
          if (peer.id === document.id || peer.format !== 'xlsx' || peer.path !== pending.path) continue;
          if (peer.version === pending.hash) delete peer.peerDiskVersion;
          else peer.peerDiskVersion = pending.hash;
        }
      }
      delete document.pending;
      return document;
    });
    if (saved && relocation?.baseline) this.originals.set(entry.id,Buffer.from(relocation.baseline));
    if (saved && !result.recoveryBase) this.releaseBase(entry.recoveryBase);
    return result;
  }

  private provider(format: Format): DocumentEngine {
    const provider = this.formatEngine(format);
    if (!provider) throw new Error(format.toUpperCase() + ' 文档引擎不可用');
    return provider;
  }

  private sourceStamp(path: string): string {
    const stat = this.files.statSync(path);
    return JSON.stringify([path, stat.dev, stat.ino, stat.size, stat.mtimeMs, stat.ctimeMs]);
  }

  // Undo can return to a saved node while a newer local edit is still redoable.
  // Auto-refreshing that node from disk would silently replace the whole history.
  private retainLocalHistory(entry: DocumentEntry): boolean {
    return entry.cursor !== entry.cleanCursor ||
      (entry.format !== 'pdf' && entry.cursor < this.historyLength(entry) && this.engines.has(entry.id));
  }

  private async refreshSource(entry: DocumentEntry): Promise<DocumentEntry> {
    if (!entry.path || entry.pending || this.retainLocalHistory(entry)) return entry;
    if (!this.files.existsSync(entry.path) && this.originals.has(entry.id)) return entry;
    const stamp = this.sourceStamp(entry.path);
    if (this.sourceStamps.get(entry.id) === stamp) return entry;
    const bytes = this.files.readFileSync(entry.path);
    const version = versionOf(bytes);
    if (version !== entry.version) {
      const live = this.engines.get(entry.id);
      await live?.ready.catch(() => undefined);
      const latest = this.get(entry.id);
      if (latest.revision !== entry.revision || this.engines.get(entry.id) !== live) return latest;
      this.update(entry.id, entry.revision, item => {
        item.version = version;
        // A clean editor refreshes automatically. Keep the peer notice for the version it just loaded.
        if (item.peerDiskVersion !== version) delete item.peerDiskVersion;
        if (item.format==='pdf') {
          item.pdfInstance=randomUUID();
          // A companion authorization belongs to these exact source bytes.
          delete item.pdfXrefCompanions;
        }
        item.history = [];
        delete item.docxSelections;
        delete item.xlsxJournal;
        delete item.pdfTransactions;
        item.cursor = item.cleanCursor = 0;
        delete item.lineage;
        delete item.protectedHistory;
        delete item.recoveryBase;
      });
      this.presence.close(entry.id);
      if (live && live.provider === this.formatEngine(live.format)) live.provider.close(entry.id);
      this.forgetLive(entry.id);
      this.originals.delete(entry.id);
      if (entry.protectedHistory) this.credentials.remove(entry.protectedHistory.credential);
      this.releaseBase(entry.recoveryBase);
      for (const companion of entry.pdfXrefCompanions ?? []) {
        const snapshot = join(this.folder, companion.id);
        if (this.files.existsSync(snapshot)) this.files.unlinkSync(snapshot);
      }
      entry = this.get(entry.id);
    }
    if (!this.originals.has(entry.id)) this.originals.set(entry.id, bytes);
    this.sourceStamps.set(entry.id, stamp);
    return entry;
  }
  private trackPdfAccess(id:string,password?:string,recipient?:OpenDocument['pdfRecipient']) {
    const session=this.engines.get(id);
    if (!session || session.format!=='pdf') return;
    session.pdfAccess=new PdfLiveAccess(id,password,recipient,()=>{
      if(this.engines.get(id)!==session) return;
      this.forgetLive(id);
      if(session.provider===this.formatEngine('pdf')) session.provider.close(id);
      this.originals.delete(id);
      this.sourceStamps.delete(id);
    });
  }
  private forgetLive(id:string) {
    this.engines.get(id)?.pdfAccess?.close();
    this.engines.delete(id);
  }
  private async engine(entry: DocumentEntry, password?: string, recipient?: OpenDocument['pdfRecipient'],
    selection?: {paths:unknown;context:ToolContext}): Promise<DocumentEngine> {
    const provider = this.provider(entry.format);
    let active = this.engines.get(entry.id);
    const reuse=active?.provider===provider;
    if (active?.provider !== provider || entry.format === 'xlsx' && active.path !== entry.path) {
      if (active?.provider === provider) provider.close(entry.id);
      if(active) this.forgetLive(entry.id);
      const source = this.input(entry,password);
      this.originals.set(entry.id, Buffer.from(source.bytes.buffer, source.bytes.byteOffset, source.bytes.byteLength));
      if (password !== undefined) source.password = password;
      if (recipient) source.pdfRecipient = recipient;
      const opening = selection && entry.format==='pdf' && !entry.pdfXrefCompanions?.length
        ? this.authorizePdfRevision(provider, entry, source, selection) : provider.open(source);
      const ready = opening.then(() => {
        if (password === undefined) return;
        let credential: string | undefined;
        try {
          credential = password ? this.credentials.put(password) : undefined;
          this.store.write(state => {
            const document = state.documents?.find(item => item.id === entry.id);
            if (!document) throw new Error('文档会话已关闭');
            document.password = credential;
          });
        } catch (error) {
          provider.close(entry.id);
          if (credential) this.credentials.remove(credential);
          throw error;
        }
        if (entry.password && entry.password !== credential) this.credentials.remove(entry.password);
      });
      active = { ready, provider, format: entry.format, path: entry.path };
      this.engines.set(entry.id, active);
      this.trackPdfAccess(entry.id,source.password,recipient);
    }
    try { await active.ready }
    catch (error) {
      if (this.engines.get(entry.id) === active) this.forgetLive(entry.id);
      throw error;
    }
    if (active.pdfAccess) {
      if(this.engines.get(entry.id)!==active) throw new Error('PDF 会话已关闭，请重新打开');
      if(reuse) active.pdfAccess.check(password,recipient,()=>{
        const ref=this.get(entry.id).password;
        return ref ? this.credentials.get(ref) : undefined;
      });
    }
    return active.provider;
  }

  private view(entry: DocumentEntry) {
    const { lineage: _lineage, history: _history, docxSelections: _docxSelections, xlsxAudit: _audit, xlsxJournal: _journal, protectedHistory: _protectedHistory, password: _password, pending: _pending,
      modifyPasswordCredential: _modifyPasswordCredential, pdfXrefCompanions: _pdfXrefCompanions,
      pdfCertificateSession: _certificate, recoveryBase: _recoveryBase, liveSource: _liveSource, peerDiskVersion, pdfTransactions, pdfEditorOwner: _owner, ...display } = entry;
    const current=pdfTransactions?.[entry.cursor-1];
    const peerChanges = entry.format === 'xlsx' && entry.path ? {
      drafts: (this.store.read().documents ?? []).filter(peer => peer.id !== entry.id && peer.path === entry.path
        && peer.format === 'xlsx' && peer.cursor !== peer.cleanCursor).length,
      saved: Boolean(peerDiskVersion),
    } : undefined;
    const window = this.engines.get(entry.id)?.provider.historyInfo?.(entry.id);
    return { ...display, source: 'session' as const, binding: this.sessions.generation(entry.id), historyNode: historyNode(entry),
      savedNode: historyNode(entry, entry.cleanCursor), dirty: entry.cleanCursor !== entry.cursor,
      canUndo: entry.cursor > 0 && (!window || window.undo > 0),
      canRedo: entry.cursor < this.historyLength(entry) && (!window || window.redo > 0),
      ...(window?.discarded ? { historyWindow: window } : {}),
      ...(current ? {pdfTransaction:{actor:current.actor,operations:[...current.operations],revision:current.revision}} : {}),
      ...(peerChanges ? { peerChanges } : {}) };
  }

  recoverPptx(args: Fields, context: ToolContext) {
    const source = this.tools.path(context, args.source, { mode:'read' });
    const path = this.tools.path(context, args.path, { mode:'write', followTargetSymlink:false });
    if (source === path || ![source,path].every(file=>extname(file).toLowerCase()==='.pptx') || this.files.existsSync(path)) {
      throw new Error('请选择尚不存在的 PPTX 副本路径，不能覆盖文件。');
    }
    const engine = this.createPptx?.();
    if (!engine) throw new Error('演示文稿引擎不可用。');
    const original = this.files.readFileSync(source);
    const { bytes, parts, slides } = engine.recoverPptxDirectory(original, context.signal);
    context.signal.throwIfAborted();
    if (versionOf(this.files.readFileSync(source)) !== versionOf(original)) throw new Error('恢复过程中原件已变更，请重新打开。');
    this.files.atomicWriteNew(path,bytes,0o600);
    return { path, parts, slides };
  }

  private async openingView(entry: DocumentEntry, editor: boolean, client?: string, refresh = false) {
    const prepare = async () => {
      const current = refresh ? await this.refreshSource(this.get(entry.id)) : entry;
      if (editor && current.format === 'pptx' && current.cleanCursor === current.cursor) {
        const { content, document } = await this.previewPptx(current, {view: 'presentation-revision'});
        if (content && typeof content === 'object' && 'readOnlyRecommended' in content && content.readOnlyRecommended === true)
          return { ...document, readOnlyRecommended: true };
      }
      return this.view(current);
    };
    return client ? this.presentationEditors.acquire(entry.id, client, prepare) : prepare();
  }

  async open(args: unknown, context: ToolContext, editor = false): Promise<ReturnType<Documents['view']>> {
    const data = record(args);
    let resourceId = optionalString(data.resource, '资源 ID');
    if (editor && data.newWordDraft !== undefined) {
      if (data.path !== undefined || resourceId || typeof data.newWordDraft !== 'string'
        || !/^(?:文字文稿|Document)[1-9]\d{0,5}\.docx$/u.test(data.newWordDraft)) throw new Error('无效的空白稿名称');
      const creator=this.createDocx?.();
      if (!creator) throw new Error('Word 文档引擎不可用。');
      let template:Uint8Array|undefined;
      if(data.wordTemplate!==undefined) {
        const path=this.tools.path(context,data.wordTemplate,{mode:'read'});
        if(!/\.dotx$/iu.test(path))throw new Error('请选择不含宏的 DOTX 模板。');
        context.signal.throwIfAborted();
        template=this.files.readFileSync(path);
      }
      const blank=creator.createBlankDocx(template);
      context.signal.throwIfAborted();
      resourceId = this.resources.create(data.newWordDraft,blank,this.tools.scope(context),
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document').id;
    }
    const path = data.path === undefined ? undefined : this.documentReadPath(context,data.path);
    const asset = resourceId ? this.resources.get(resourceId, this.tools.scope(context)) : undefined;
    const name = path ? basename(path) : asset?.name ?? '';
    if (!path && !asset) throw new Error('需要文档路径或资源');
    if (!editor && path && !asset) {
      const current = this.store.read().documents?.find(item => item.shared && item.format==='pdf' && item.path===path
        && this.referenced(item.id,context));
      if (current) {
        this.tools.path(context,path,{mode:'read',workspaceOnly:true});
        return this.view(this.get(current.id));
      }
    }
    const shared = editor && path && !asset ? true : undefined;
    const client = shared && documentFormat(name) === 'pptx' ? presentationClient(data.pptxEditorClient) : undefined;
    const sessionId = shared ? undefined : sessionOwner(context);
    const homeWorkspaceId = shared ? undefined : context.homeWorkspaceId;
    const sameDocument = (item: DocumentEntry) => item.path === path && item.resourceId === resourceId
      && (!shared || item.format!=='pdf' || item.pdfEditorOwner===this.pdfEditorOwner(context))
      && item.shared === shared && (shared || item.workspaceId === context.session.workspaceId
        && item.sessionId === sessionId && item.homeWorkspaceId === homeWorkspaceId);
    const existing = this.store.read().documents?.find(sameDocument);
    const password = data.password === undefined ? undefined : documentPassword(data.password);
    const recipient = data.recipientIdentityPath === undefined ? undefined : {
      password:pdfSigningPassword(data.recipientIdentityPassword),
      bundle:this.pdfCertificateFile(data.recipientIdentityPath, context, /\.p(?:12|fx)$/iu, 8 * 1024 * 1024),
    };
    try {
      if (shared && !existing && data.draft !== undefined) {
        const prior = this.get(this.documentInScope(string(data.draft, '文档草稿 ID'), context));
        if (prior.path !== path || prior.resourceId || prior.cursor === prior.cleanCursor) throw new Error('文档草稿已变更');
        const promoted = this.update(prior.id, prior.revision, item => {
          item.shared = true;
          if (item.format==='pdf') item.pdfEditorOwner=this.pdfEditorOwner(context);
          delete item.sessionId;
          delete item.homeWorkspaceId;
          delete item.workspaceId;
        });
        return client ? this.openingView(this.get(prior.id), editor, client) : promoted;
      }
      if (existing) {
        if (client) return this.openingView(existing, editor, client, true);
        const current = await this.refreshSource(this.get(existing.id));
        if (current.format === 'pdf') await this.engine(current, password, recipient,
          data.pdfExternalXrefPaths === undefined ? undefined : { paths: data.pdfExternalXrefPaths, context });
        return this.openingView(this.get(existing.id), editor);
      }
      // Seed the PPTX and PDF source checks. Capture the stamp
      // before reading so a replacement during parsing triggers a fresh read.
      // Saves still compare the complete disk version before publication.
      const pptx = documentFormat(name) === 'pptx';
      if (pptx) context.signal.throwIfAborted();
      const initialStamp = path && (pptx || documentFormat(name)==='pdf') ? this.sourceStamp(path) : undefined;
      const bytes = path ? this.files.readFileSync(path) : this.resources.bytes(resourceId!, this.tools.scope(context));
      const signature = bytes.subarray(0, 8);
      const format = documentFormat(name, signature);
      if (!format) throw new Error('支持 DOCX、XLSX、PPTX、PDF 文档');
      const id = randomUUID();
      const provider = this.provider(format);
      if (!provider.probe(name, signature)) throw new Error('引擎不支持此文档格式');
      const input = { id, name, path, bytes, password, ...(format === 'docx' ? {signal:context.signal} : {}), ...(format === 'pdf' && recipient ? { pdfRecipient: recipient } : {}),
        history: [], cleanCursor: 0, cursor: 0 } satisfies OpenDocument;
      const companions = await this.openWithPdfXrefCompanions(provider, input, format, data.pdfExternalXrefPaths, context, client);
      const entry: DocumentEntry = {
        id, schema: 1, liveSource: true, shared, name, path, resourceId, sessionId, homeWorkspaceId,
        ...(shared && format==='pdf'?{pdfEditorOwner:this.pdfEditorOwner(context)}:{}),
        workspaceId: shared ? undefined : context.session.workspaceId, format,
        version: versionOf(bytes), history: [], cursor: 0, cleanCursor: 0, revision: 0, mode: 'read',
        ...(format==='pdf' && recipient ? {pdfCertificateSession:true as const} : {}),
        ...(companions.length ? { pdfXrefCompanions: companions.map(item => item.info) } : {}),
      };
      try {
        context.signal.throwIfAborted();
        if (format === 'docx') {
          const parts = await provider.project(id,{view:'word-recovery-parts'},context.signal) as NonNullable<DocumentEntry['docxRecovery']>['parts'];
          if (Array.isArray(parts) && parts.length) entry.docxRecovery = {source:path,parts};
        }
        const concurrent = this.store.read().documents?.find(sameDocument);
        if (concurrent) {
          provider.close(id);
          if(format==='pdf') await this.engine(this.get(concurrent.id),password,recipient);
          return this.openingView(this.get(concurrent.id), editor, client);
        }
        if (companions.length && path && versionOf(this.files.readFileSync(path)) !== entry.version)
          throw new Error('选择交叉引用文件时 PDF 已更改，请重新打开。');
        for (const { info, bytes } of companions) this.files.atomicWriteNew(join(this.folder, info.id), bytes, 0o600);
        if (password) entry.password = this.credentials.put(password);
        this.store.write(next => { (next.documents ??= []).push(entry) });
      } catch (error) {
        provider.close(id);
        for (const { info } of companions) {
          const snapshot = join(this.folder, info.id);
          if (this.files.existsSync(snapshot)) this.files.unlinkSync(snapshot);
        }
        if (entry.password) this.credentials.remove(entry.password);
        throw error;
      }
      this.engines.set(id, { ready: Promise.resolve(), provider, format, path });
      this.trackPdfAccess(id,password,recipient);
      this.originals.set(id, bytes);
      if (initialStamp) this.sourceStamps.set(id, initialStamp);
      return this.openingView(entry, editor, client);
    } finally { recipient?.bundle.fill(0) }
  }

  private async authorizePdfRevision(provider: DocumentEngine, entry:DocumentEntry, source:OpenDocument,
    selection:{paths:unknown;context:ToolContext}):Promise<void> {
    if (entry.cursor !== entry.cleanCursor || !entry.path) throw new Error('请先处理当前 PDF 草稿。');
    const companions = await this.openWithPdfXrefCompanions(provider, source, 'pdf', selection.paths, selection.context);
    if (!companions.length) return;
    const created:string[] = [];
    try {
      selection.context.signal.throwIfAborted();
      if (versionOf(Buffer.from(source.bytes.buffer, source.bytes.byteOffset, source.bytes.byteLength)) !== entry.version || versionOf(this.files.readFileSync(entry.path)) !== entry.version)
        throw new Error('选择交叉引用文件时 PDF 已更改，请重新打开。');
      for (const {info,bytes} of companions) {
        const path = join(this.folder, info.id);
        this.files.atomicWriteNew(path, bytes, 0o600);
        created.push(path);
      }
      this.update(entry.id, entry.revision, item => { item.pdfXrefCompanions = companions.map(c=>c.info) });
    } catch(error) {
      provider.close(entry.id);
      for (const path of created) this.files.unlinkSync(path);
      throw error;
    }
  }

  private async openWithPdfXrefCompanions(provider: DocumentEngine, input: OpenDocument, format: Format,
    selectedPaths: unknown, context: ToolContext, pptxClient?: string): Promise<{ info: PdfXrefCompanion; bytes: Buffer }[]> {
    if (selectedPaths === undefined) {
      if (format === 'pptx' && input.path && pptxClient) {
        await this.presentationEditors.open(input.path, pptxClient, context.signal, signal => provider.open(input, signal));
      } else if (format === 'pptx') await provider.open(input, context.signal);
      else await provider.open(input);
      return [];
    }
    if (format !== 'pdf' || !input.path || input.pdfRecipient || typeof input.password === 'string'
      || !Array.isArray(selectedPaths) || selectedPaths.length > xrefCompanionLimit
      || selectedPaths.some(path => typeof path !== 'string' || !isAbsolute(path) || !pdfExternalXrefName.test(basename(path)))) {
      throw new Error('请选择本地未加密的 PDF 和最多 8 个本地交叉引用文件。');
    }
    const paths = new Map(selectedPaths.map((path: string) => [basename(path), path]));
    if (paths.size !== selectedPaths.length) throw new Error('PDF 交叉引用文件名不能重复。');
    const supplied: { info: PdfXrefCompanion; bytes: Buffer }[] = [];
    const snapshots = new Map<string, Buffer>();
    while (true) {
      context.signal.throwIfAborted();
      try {
        await provider.open({ ...input, pdfExternalXrefFiles: snapshots });
        return supplied;
      } catch (error) {
        if (!(error instanceof Error && 'code' in error && error.code === pdfExternalXrefRequiredCode
          && 'fileName' in error && typeof error.fileName === 'string')) throw error;
        const name = error.fileName;
        const selected = paths.get(name);
        if (selected === undefined || snapshots.has(name)) throw error;
        const path = this.tools.path(context, selected);
        if (basename(path) !== name || path === input.path) throw new Error('所选文件与 PDF 所需的交叉引用文件名不匹配。');
        const bytes = this.readPdfXrefCompanion(path);
        snapshots.set(name, bytes);
        supplied.push({ info: { id: 'xref-' + randomUUID(), name, path, hash: versionOf(bytes) }, bytes });
      }
    }
  }

  private pdfCertificateFile(path: unknown, context: ToolContext, extension: RegExp, limit: number) {
    const location = this.tools.path(context, path);
    const info = this.files.statSync(location);
    if (!extension.test(location) || !info.isFile() || info.size <= 0 || info.size > limit) throw new Error('请选择有效的证书文件。');
    return this.files.readFileSync(location);
  }

  async status(id: string, signal?: AbortSignal, checkSource = false, keepDraft = false, wordFromRevision?: unknown) {
    const stored = this.get(id);
    let sourceState: 'missing' | 'changed' | undefined;
    let pdfSourceChange:'modified'|'replaced'|'companion-missing'|'companion-changed'|undefined;
    if (checkSource && stored.path) {
      if (!this.files.existsSync(stored.path)) sourceState = 'missing';
      else if ((keepDraft || this.retainLocalHistory(stored)) && versionOf(this.files.readFileSync(stored.path)) !== stored.version) {
        sourceState = 'changed';
        if(stored.format==='pdf') {
          const stamp=this.sourceStamps.get(id);
          const [,dev,ino]=stamp ? JSON.parse(stamp) as [string,number,number] : [];
          const stat=this.files.statSync(stored.path);
          pdfSourceChange=stamp && (stat.dev!==dev || stat.ino!==ino) ? 'replaced':'modified';
        }
      }
      if (!sourceState && stored.format==='pdf') for(const companion of stored.pdfXrefCompanions??[]) {
        signal?.throwIfAborted();
        try { this.checkPdfCompanion(companion) }
        catch {
          sourceState='changed';
          pdfSourceChange=this.files.existsSync(companion.path)?'companion-changed':'companion-missing';
          break;
        }
      }
    }
    const entry = stored.shared && !keepDraft && sourceState !== 'missing' ? await this.refreshSource(stored) : stored;
    if (entry.format === 'pptx' && this.engines.has(id)) {
      return { ...(await this.previewPptx(entry, { view: 'presentation-revision' }, signal)).document, sourceState };
    }
    if (entry.format === 'docx' && typeof wordFromRevision === 'number' && wordFromRevision < entry.revision) {
      const engine = this.engines.get(id);
      const recent = engine && this.wordMovements.get(engine);
      if (recent?.at(-1)?.base === entry.revision - 1) {
        const from = recent.findIndex(step => step.base === wordFromRevision);
        if (from >= 0) return { ...this.view(entry), sourceState,
          wordPositionChanges: recent.slice(from).flatMap(step => step.steps) };
      }
    }
    return { ...this.view(entry), sourceState, ...(pdfSourceChange?{pdfSourceChange}:{}) };
  }
  private selectionVersion(entry: DocumentEntry): string {
    if (entry.cursor === entry.cleanCursor) return entry.version;
    return versionOf(Buffer.from(JSON.stringify([entry.version, this.history(entry).slice(0, entry.cursor)])));
  }
  async readReferenceSelection(item: Extract<ConversationReference, { kind: 'document' }>, context: ToolContext,
    materialize: boolean, fromAgent: boolean): Promise<Extract<ConversationReference, { kind: 'document' }>> {
    const stored = this.get(item.documentId);
    const sessionId = sessionOwner(context);
    if (stored.shared && stored.path) {
      this.checkPdfEditorOwner(stored,context);
      this.tools.path(context, stored.path, { mode: 'read', workspaceOnly: fromAgent });
    } else if (stored.sessionId ? stored.sessionId !== sessionId && !this.referenced(stored.id, context)
      : stored.workspaceId !== context.session.workspaceId) {
      throw new Error('文档引用不在当前会话的访问范围');
    }
    const liveWord = stored.format === 'docx' && this.engines.has(stored.id);
    if (!liveWord && stored.format !== 'pdf' && stored.path && stored.cursor === stored.cleanCursor && !this.files.existsSync(stored.path)) {
      throw new Error('文档源文件不存在：' + stored.path);
    }
    const entry = stored.path && !liveWord && stored.format !== 'pdf' ? await this.refreshSource(stored) : stored;
    const changed = () => new Error('文档选区已失效，请重新选择：' + entry.name);
    const selectionVersion = this.selectionVersion(entry);
    if (entry.format !== item.anchor.format || (item.version && item.version !== entry.version)
      || (item.selectionVersion ? item.selectionVersion !== selectionVersion || item.revision > entry.revision : item.revision !== entry.revision)) throw changed();
    const provider = await this.engine(entry);
    const excerpt = await readOfficeSelection(request => provider.project(entry.id, request, context.signal), item.anchor, materialize);
    const latest = this.get(entry.id);
    if (latest.revision !== entry.revision && this.selectionVersion(latest) !== selectionVersion) throw changed();
    if (entry.format === 'docx') wordReadSource(latest,'reference',materialize?'excerpt':'validate');
    return { ...item, ...(entry.format === 'docx' && !materialize ? {excerpt:undefined} : {}),
      name: latest.name, revision: latest.revision, version: latest.version, selectionVersion, ...(materialize ? {
      path: latest.path, workspaceId: latest.workspaceId, resourceId: latest.resourceId, excerpt,
      ...(latest.format==='pdf' && (latest.password || latest.pdfCertificateSession ||
          this.engines.get(latest.id)?.pdfAccess?.protectedSource) ? {transientPdf:true as const} : {}),
      savedSelection: latest.path && latest.cursor === latest.cleanCursor ? true : undefined,
    } : {}) };
  }
  movePathsIn(state: State, project: (path?: string) => string | undefined): void {
    for (const document of state.documents ?? []) {
      const path = project(document.path);
      if (path === document.path) continue;
      document.path = path;
      if (path) document.name = basename(path);
      document.revision += 1;
    }
  }
  // Re-derive visible OCR ink and background on this AST even when a caller
  // supplies its own glyph program or a prior preparation. Verified replay
  // commands are loaded internally by NativeFormat and do not pass this boundary.
  private checkPdfSources(command:Fields) {
    const commands=command.edits??command.commands;
    if (Array.isArray(commands))for(const child of commands)this.checkPdfSources(record(child));
    if (!command.importBinding)return;
    const binding=record(command.importBinding);
    const source=this.get(string(binding.id,'PDF 来源 ID'));
    if (binding.kind==='active' ? source.revision!==binding.documentRevision :
        !source.path||source.version!==binding.version||versionOf(this.files.readFileSync(source.path))!==binding.version)
      throw new Error('PDF 来源版本已更改，请重新选择来源页面。');
  }

  private async preparePdfEdit(id:string, provider:DocumentEngine, command:Fields, signal?:AbortSignal,agent=false): Promise<Fields> {
    const op=String(command.operation??command.kind).replace(/^pdf\./u,'');
    const members=op==='batch' ? 'edits' : op==='document.batch' ? 'commands' : undefined;
    if (members) {
      const commands=command[members];
      if (!Array.isArray(commands) || commands.length>1000) throw new Error('PDF 批量编辑参数无效');
      const items=[];
      for (const member of commands) {
        const item=record(member);
        if (item.operation==='batch' || item.kind==='document.batch') throw new Error('PDF 不支持嵌套的批量编辑');
        items.push(await this.preparePdfEdit(id,provider,item,signal,agent));
      }
      return {...command,[members]:items};
    }
    if (command.importBinding!==undefined)throw new Error('请通过文档 ID 选择来源版本。');
    if (op==='importPages' && command.source!==undefined) {
      if(command.dataBase64!==undefined)throw new Error('请选择一种 PDF 页面来源。');
      const descriptor=record(command.source,'PDF 页面来源');
      const target=this.get(id),reference=this.get(string(descriptor.id,'PDF 来源 ID'));
      if (id===reference.id || reference.format!=='pdf' || reference.workspaceId!==target.workspaceId ||
          reference.sessionId!==target.sessionId || reference.homeWorkspaceId!==target.homeWorkspaceId)
        throw new Error('请选择当前会话工作区内另一份 PDF。');
      const kind=descriptor.kind;
      if(kind!=='saved'&&kind!=='active')throw new Error('请选择已保存或活动的 PDF 来源。');
      if(kind==='active' ? descriptor.revision!==reference.revision : descriptor.version!==reference.version)
        throw new Error('PDF 来源版本已更改，请重新读取。');
      const cancel=signal??new AbortController().signal;
      const {source:_selection,...edit}=command;
      return this.withPdfOutput(reference,kind,cancel,async reader=>{
        if(kind==='saved'&&reader.origin.version!==descriptor.version)throw new Error('已保存的 PDF 已更改。');
        const frozen=record(await reader.provider.project(reader.id,{view:'pdf-import-source'},cancel));
        const tree=record(reader.origin.ast);
        if(frozen.documentId!==tree.documentId||frozen.revision!==tree.revision)
          throw new Error('PDF 来源树版本不一致。');
        return {...edit,dataBase64:frozen.dataBase64,importBinding:{id:reference.id,kind,version:reader.origin.version,
          documentRevision:reference.revision,documentId:tree.documentId,revision:tree.revision}};
      });
    }
    if (op==='writeOcrTextLayer'||op==='writeOcrEditableBlocks'||op==='editOcrBlock') {
      const pages=Array.isArray(command.pages)?command.pages.map(page=>{
        const p=record(page);
        if(!Array.isArray(p.runs))return p;
        return {...p,runs:p.runs.map(line=>{
          const {recognition:_derived,corrected:_flag,...run}=record(line);
          return run;
        })};
      }):undefined;
      command={...command,...(pages?{pages}:{}),ocrChannel:agent?'agent':'editor'};
    }
    if (op!=='writeOcrEditableBlocks' && op!=='editOcrBlock') return command;
    const data=op==='editOcrBlock' ? {page:command.pageNumber,blockRef:command.blockRef,text:command.text} : {pages:command.pages};
    const prepared=record(await provider.project(id,{view:'ocr-block-prepare',...data},signal));
    const result=record(command.operation===undefined?prepared.command:prepared.edit);
    if ((result.operation??result.kind)!==(command.operation??command.kind)) throw new Error('识别块编辑类型不一致');
    return {...command,...result};
  }

  private reviews() {
    if (!this.reviewService) throw Object.assign(new Error('未安装文档检查服务'), { code: 'DOCUMENT_REVIEW_UNAVAILABLE' });
    return this.reviewService();
  }

  private async review(id: string, request: Fields, signal?: AbortSignal) {
    const entry=this.get(id);
    if (entry.format==='pdf' || request.revision!==undefined && request.revision!==entry.revision)
      throw new Error('请使用支持兼容检查的当前文档版本');
    const engine=await this.engine(entry);
    const check=this.sessions.guard(entry,engine);
    const origin={source:'active' as const,binding:this.sessions.generation(id)!,revision:entry.revision,version:entry.version};
    if (request.binding!==undefined && origin.binding!==request.binding) throw new Error('文档绑定已变更，请重新检查');
    const destination=request.destination===undefined ? undefined : string(request.destination,'副本路径');
    if (destination && (entry.path===destination || extname(destination).toLowerCase()!==extname(entry.name).toLowerCase() ||
        this.files.existsSync(destination))) throw new Error('请选择新的同格式副本路径');
    check(this.get(id));
    const output=destination ? { scope: this.sessions.scope(id)!, destination } : undefined;
    const content=await reviewDocument(engine,id,origin,request.review,this.reviews(),signal,{
      output, verify: () => check(this.get(id)),
    });
    check(this.get(id));
    return {document:this.view(entry), content};
  }

  async saveCompatibleCopy(id: string, args: Fields, context: ToolContext, signal: AbortSignal) {
    return this.sessions.run(id,async()=>{
      signal.throwIfAborted();
      const entry=this.get(id);
      if (entry.format==='pdf' || args.password!==undefined || args.replaceWordTarget!==undefined)
        throw new Error('不支持此兼容副本请求');
      const resolve=()=>this.tools.path(context,string(args.path,'副本路径'),{mode:'write',followTargetSymlink:false});
      const path=resolve();
      const engine=await this.engine(entry);
      const check=this.sessions.guard(entry,engine);
      const verify=()=>{
        signal.throwIfAborted();
        check(this.get(id));
        this.documentInScope(id,context);
        if (path===entry.path || this.files.existsSync(path) || path!==resolve()) throw new Error('副本目标已变化');
      };
      verify();
      const copy=this.reviews().confirm(this.sessions.scope(id)!,path,entry.revision,entry.version,{
        revision:args.revision,planId:args.planId,approved:args.approved,
      });
      const bytes=Buffer.from(await engine.serialize(id,false,{copy,signal}));
      verify();
      const version=versionOf(bytes);
      this.files.atomicWriteNew(path,bytes,0o600,staged=>{
        if (versionOf(this.files.readFileSync(staged))!==version) throw new Error('副本输出校验失败');
        verify();
      });
      return {id,revision:entry.revision,path,version,planId:copy.planId,changes:copy.approved};
    });
  }

  async preview(id: string, request: Fields = {}, signal?: AbortSignal): Promise<unknown> {
    const entry = this.get(id);
    if (request.view === 'document-compatibility') return this.sessions.snapshot(id,()=>this.review(id,request,signal));
    if (request.view === 'workbook-relocation') throw new Error('请使用工作簿另存命令。');
    if (entry.format==='xlsx' && request.view==='sheet-compatible-copy' && request.export===true) {
      // Admission precedes the first await. Closing the final view must keep
      // the provider alive for the accepted export without locking new edits.
      return this.sessions.snapshot(id,async()=>{
        signal?.throwIfAborted();
        const provider=await this.engine(entry);
        if (this.get(id).revision!==entry.revision) throw new Error('工作簿已变更，请重新预览兼容副本。');
        const document=this.view(entry);
        const content=await provider.project(id,request,signal);
        signal?.throwIfAborted();
        return {document,content};
      });
    }
    const wordAst = request.view === 'word-agent-ast' || request.view === 'word-paper-positions';
    if (request.view === 'word-paper-positions' && request.revision !== entry.revision)
      throw new Error('Word 纸面布局的版本已过期');
    // Recipient ordinals only identify rows in the revision that supplied the selection.
    if(request.view==='word-output-source'){
      if(entry.format!=='docx')throw new Error('请从文字文档选择本地文稿。');
      const abort=signal??new AbortController().signal;
      const context=this.context(request,abort);
      const path=this.documentReadPath(context,request.source);
      if(extname(path).toLowerCase()!=='.docx')throw new Error('请选择 DOCX 文档。');
      return this.withSavedDocument(path,abort,async(source,engine)=>{
        if(source.format!=='docx')throw new Error('请选择 DOCX 文档。');
        const projection=record(await engine.project(source.id,{view:'workbench'},abort));
        if(this.documentReadPath(context,path)!==source.path || versionOf(this.files.readFileSync(path))!==source.version)
          throw new Error('来源文件已变化，请重新选择。');
        return {document:this.view(entry),content:{path:source.path,name:source.name,version:source.version,word:projection.word}};
      });
    }
    if (request.view==='word-merge-workbook') {
      if(entry.format!=='docx'||entry.revision!==request.revision)throw new Error('文档已变更，请重新选择数据源。');
      const abort=signal??new AbortController().signal;
      const context=this.context(request,abort);
      const path=this.documentReadPath(context,request.workbook);
      if(extname(path).toLowerCase()!=='.xlsx')throw new Error('请选择 XLSX 工作簿。');
      return this.withSavedDocument(path,abort,async(source,engine)=>{
        if(source.format!=='xlsx')throw new Error('请选择 XLSX 工作簿。');
        const content=await readRecipientWorksheet(source,request,query=>engine.project(source.id,query,abort));
        if (this.documentReadPath(context,request.workbook)!==source.path ||
            versionOf(this.files.readFileSync(source.path))!==source.version || this.get(id).revision!==entry.revision)
          throw new Error('文档或工作簿已变更，请重新选择数据源。');
        return {document:this.view(entry),content};
      });
    }
    if (entry.format === 'docx' && (request.view === 'word-mail-merge-preview' || request.view === 'word-mail-merge-export')
      && request.revision !== undefined && request.revision !== entry.revision)
      throw new Error('邮件合并的文档版本已过期，请重新选择收件人');
    if (wordAst && entry.format !== 'docx') {
      throw new Error('Word AST 按需读取只支持 DOCX 文档');
    }
    const pdfAst = request.view === 'pdf-agent-ast';
    const planning = request.view==='pdf-edit-plan';
    const protectionView = entry.format==='pdf' &&
      (request.view==='signatures' || request.view==='signed-revision' || request.view==='security');
    if (protectionView) {
      signal?.throwIfAborted();
      if (request.revision!==undefined && request.revision!==entry.revision) throw new Error('请先读取当前 PDF 版本');
    }
    if (planning && (entry.format!=='pdf' || entry.revision!==request.revision)) throw new Error('请先读取当前 PDF 版本');
    if (pdfAst && entry.format !== 'pdf') throw new Error('PDF AST 读取只支持 PDF 文档');
    if (request.view === 'pptx-agent-ast' && entry.format !== 'pptx') throw new Error('请选择要读取 AST 的 PPTX 演示文稿。');
    const xlsxAst = request.view === 'xlsx-agent-ast';
    if (xlsxAst && entry.format !== 'xlsx') throw new Error('请选择要读取 AST 的 XLSX 工作簿');
    const officeConversion = request.view === 'pdf-pptx-conversion' ? 'pptx'
      : request.view === 'pdf-xlsx-conversion' ? 'xlsx' : request.view === 'pdf-docx-conversion' ? 'docx' : undefined;
    const output=officeConversion || request.print===true || ['page-copy','compare-pdf','scan-export','text',
      'annotation-data','form-data','page-image','output-proof'].includes(String(request.view));
    if (entry.format==='pdf' && output && !pdfAst) {
      return this.previewPdfOutput(entry,request,signal ?? new AbortController().signal,officeConversion);
    }
    if (request.view === 'worksheet-output') {
      const content=await this.worksheetOutput(id,request,signal??new AbortController().signal);
      return {document:this.view(entry),content};
    }
    if (officeConversion || request.view==='compare-pdf' || request.pdfSource!==undefined) throw new Error('请选择有效的 PDF 输出类型');
    if (request.view === 'sheet-copy-package') throw new Error('请使用工作表复制命令。');
    if (Object.values(officeSourceVersionViews).some(view => view === request.view)) {
      if (request.view !== officeSourceVersionViews[entry.format]) throw new Error('当前文档格式没有可读取的来源版本');
      return { document: this.view(entry), content: this.sourceVersions(entry, this.context(request, signal ?? new AbortController().signal)) };
    }
    if (request.view==='pptx-backup-page') {
      if (entry.format!=='pptx' || !entry.path) throw new Error('请选择有本地备份的演示文稿');
      const backup=this.files.readBackup(entry.path);
      if (backup.state!=='available'||backup.file.version!==request.version) throw new Error('备份已变化，请重新打开文件版本');
      const page=request.page;
      if (typeof page!=='number'||!Number.isSafeInteger(page)||page<1) throw new Error('请检查备份页码');
      const engine=await this.engine(entry);
      const backupId=randomUUID();
      try {
        signal?.throwIfAborted();
        await engine.open({id:backupId,name:entry.name,bytes:backup.bytes,history:[],cursor:0,cleanCursor:0,
          password:entry.password?this.credentials.get(entry.password):undefined});
        const overview=record(await engine.project(backupId,{view:'pptx-agent-ast',selector:{scope:'overview',limit:1}},signal));
        const count=record(record(overview.pptx).slides).total;
        if (typeof count!=='number'||page>count) throw new Error('备份中没有这一页');
        const result=record(await engine.project(backupId,{view:'pptx-agent-page',selector:{page,width:800}},signal));
        if (!(result.bytes instanceof Uint8Array)||result.mimeType!=='image/png') throw new Error('无法绘制备份页');
        signal?.throwIfAborted();
        if (this.get(entry.id).revision!==entry.revision) throw new Error('演示文稿已变化，请刷新后重试');
        return {document:this.view(entry),content:{directory:this.store.paths.wordBackups,page,count,
          image:Buffer.from(result.bytes).toString('base64'),metadata:result.metadata}};
      } finally { engine.close(backupId) }
    }
    if (request.view === 'compare-word-file-version') {
      return this.compareWordFileVersion(entry, request, this.context(request, signal ?? new AbortController().signal));
    }
    if (request.view === 'compare-docx') return this.compareDocx(entry, request, false, signal);
    if (request.view === 'word-print-pdf' || request.view === 'word-print-images' || request.view === 'sheet-print-images') {
      return this.finalizeOfficePrint(entry, request, signal);
    }
    if (entry.format === 'pptx' && request.view !== 'compare-pdf' && request.view !== 'screenshot-ocr') {
      return this.previewPptx(entry, request, signal);
    }
    const provider = await this.engine(entry);
    if(request.view==='pdf-import-source')throw new Error('页面来源仅供导入事务使用。');
    if(entry.format==='pdf'&&(request.view==='watermark-copy'||request.view==='compressed-copy'||request.view==='finalized-copy'))
      throw new Error('该副本只允许写入独立输出文件。');
    if(entry.format==='pdf' && request.captureOffice!==undefined)throw new Error('PDF 来源快照仅供转换时使用。');
    if (planning) request={...request,edit:await this.preparePdfEdit(id,provider,record(request.edit),signal)};
    if(entry.format==='pdf' && request.view==='page-import-preview' && Array.isArray(request.sources)){
      const sources=[];
      for(const row of request.sources){
        const item=record(row);
        sources.push({...item,edit:await this.preparePdfEdit(id,provider,record(item.edit),signal)});
      }
      request={...request,sources};
    }
    const versionedWord = entry.format === 'docx';
    if (versionedWord && this.get(id).revision !== entry.revision)
      throw new Error('Word 文档版本在读取期间发生变化，请重新读取');
    const verify = this.sessions.guard(entry, provider);
    if (entry.format==='pdf' && request.view==='clean-copy') {
      const binding=this.engines.get(id);
      const document=this.view(entry);
      const ast=record(await provider.project(id,{view:'pdf-output-origin'},signal));
      verify(this.get(id));
      const content=record(await provider.project(id,request,signal));
      signal?.throwIfAborted();
      // The copy owns the captured revision. New edits can continue, but
      // changing the binding or replacing the source invalidates the export.
      const current=this.get(id);
      this.sessions.guard(current,provider);
      if (!binding || this.engines.get(id)!==binding || current.path!==entry.path || current.version!==entry.version
          || !isDeepStrictEqual(content.origin,ast) || record(content.coverage).verified!==true) {
        throw Object.assign(new Error('PDF 清理副本来源已变化，请重新选择清理项目'),{code:'DOCUMENT_STALE_RESULT'});
      }
      return {document,content,pdfOutput:{id:randomUUID(),purpose:'clean-copy',digest:content.digest,
        origin:{kind:'active',version:entry.version,documentRevision:entry.revision,ast}}};
    }
    const content = await provider.project(id, wordAst ? { ...request, snapshotKey: JSON.stringify([id, entry.revision]) } : request, signal);
    verify(this.get(id));
    if (planning) {
      signal?.throwIfAborted();
      this.checkPdfSources(record(request.edit));
    }
    if(request.view==='page-import-preview' && Array.isArray(request.sources)){
      for(const row of request.sources)this.checkPdfSources(record(record(row).edit));
      if (this.get(id).revision!==entry.revision)throw new Error('插页预演期间目标文档已更改。');
    }
    if (protectionView) signal?.throwIfAborted();
    if ((versionedWord || pdfAst || planning || protectionView) && this.get(id).revision !== entry.revision) {
      throw new Error((versionedWord ? 'Word' : 'PDF') + ' 文档版本在读取期间发生变化，请重新读取');
    }
    if (xlsxAst && this.get(id).revision !== entry.revision) throw new Error('工作簿版本已更改，请重新读取');
    const source = versionedWord && wordReadSource(entry, 'preview', request.view === 'word-agent-ast'
      ? (request.selector as Fields | undefined)?.scope ?? 'overview' : request.view ?? 'paper');
    const view = this.view(entry);
    const clipboardVersion = entry.format==='xlsx' && request.view==='workbench' ? this.selectionVersion(entry) : undefined;
    return { document:clipboardVersion ? {...view,clipboardVersion} : view,content, ...(source ? {source} : {}) };
  }

  private async previewPptx(entry: DocumentEntry, request: Fields, signal?: AbortSignal) {
    const { id } = entry;
    const provider = await this.engine(entry);
    for (let attempt = 0; attempt < 4; attempt++) {
      signal?.throwIfAborted();
      const before = this.get(id);
      const checkBinding = this.sessions.guard(before, provider);
      let content;
      try {
        content = await provider.project(id, request, signal);
      } catch (error) {
        signal?.throwIfAborted();
        // Retry an unpinned live read only when the very same document
        // advanced during projection. Never retry a scope or session mismatch.
        if (error instanceof Error && 'code' in error && error.code === 'pptx-stale-projection' &&
            !(request.selector as Fields | undefined)?.snapshot && this.engines.get(id)?.provider === provider &&
            before.revision !== this.get(id).revision) continue;
        throw error;
      }
      const after = this.get(id);
      if (before.revision === after.revision && this.engines.get(id)?.provider === provider) {
        checkBinding(after);
        const revision = content && typeof content === 'object' && 'revision' in content ? content.revision : undefined;
        return { document: { ...this.view(after), ...(typeof revision === 'number' ? { astRevision: revision } : {}),
          ...(request.view === 'pptx-agent-ast' ? { readSource: 'live' } : {}) }, content };
      }
    }
    throw new Error('演示文稿在读取期间持续更改，请重试。');
  }

  private async withPdfOutput<T>(entry:DocumentEntry,choice:unknown,signal:AbortSignal,run:(reader:PdfOutputReader)=>Promise<T>,
    office=false) {
    if (choice!==undefined && choice!=='active' && choice!=='saved') throw new Error('请选择活动版或已保存版 PDF');
    const use=async(id:string,provider:DocumentEngine,version:string,saved:boolean)=>{
      const check={view:'pdf-output-origin'};
      const binding=this.engines.get(id);
      let snapshot:DocumentEngine|undefined;
      const captureOffice=(reader:DocumentEngine)=>{
        this.sessions.guard(entry,provider)(this.get(id));
        snapshot=reader;
      };
      const verify=()=>{
        signal.throwIfAborted();
        if (saved) {
          if (versionOf(this.files.readFileSync(entry.path!))!==version) throw new Error('磁盘 PDF 已变更，请重新输出');
        } else if(snapshot) {
          // Later edits own the live session. The output owns its captured AST,
          // while closing or replacing the source invalidates the operation.
          const current=this.get(id);
          this.sessions.guard(current,provider);
          if (!binding || this.engines.get(id)!==binding || current.path!==entry.path || current.version!==version)
            throw new Error('转换来源已更改，请重新选择 PDF。');
        } else if (this.get(entry.id).revision!==entry.revision) throw new Error('PDF 已修改，请重新输出');
      };
      try {
        const ast=record(await provider.project(id,office&&!saved?{...check,captureOffice}:check,signal));
        verify();
        const source=snapshot??provider;
        const origin={kind:saved?'saved':'active',version,...(!saved?{documentRevision:entry.revision}:{}),ast};
        const result=await run({id,provider:source,origin,verify});
        if (!isDeepStrictEqual(ast,await source.project(id,check,signal))) throw new Error('PDF 输出期间 AST 已变更');
        verify();
        return result;
      } finally { snapshot?.close(id) }
    };
    if (choice==='saved') {
      if(!entry.path) throw new Error('该 PDF 没有可读取的磁盘版本');
      return this.withSavedDocument(entry.path,signal,({id,format,version},provider)=>{
        if (format!=='pdf') throw new Error('磁盘文件已不是 PDF');
        return use(id,provider,version,true);
      });
    }
    return use(entry.id,await this.engine(entry),entry.version,false);
  }

  private async previewPdfOutput(entry:DocumentEntry,request:Fields,signal:AbortSignal,office?:'pptx'|'xlsx'|'docx') {
    return this.withPdfOutput(entry,request.pdfSource,signal,async reader=>{
      const {provider,id,origin}=reader;
      const compare=request.view==='compare-pdf';
      const printing=request.print===true || request.view==='scan-export';
      const pages=office ? request.pages : compare ? [request.leftPage ?? 1]
        : request.pageNumbers ?? (request.page!==undefined ? [request.page] : 'all');
      const output={origin,pages,view:office ?? request.view ?? 'print',
        layers:office || compare ? 'View' : request.print===true ? 'Print' : request.baseLayerConfig===true?'Default':'View',
        ...(!office && !compare && request.layerVisibility ? {layerVisibility:request.layerVisibility} : {}),
        comments:printing && request.printComments===false?'exclude':'document',
        ...(request.print===true && request.printBox!==undefined?{printBox:request.printBox}:{}),
        forms:printing && request.printForms===false?'exclude':'document'};
      if (office) {
        const converted=await this.previewPdfOffice(entry,reader,office,request.pages,this.context(request,signal),request.pdfCellMode,request.pdfLayout);
        return {...converted,pdfOutput:output};
      }
      if (compare) {
        const reference = this.get(string(request.referenceId, '对比文档 ID'));
        if (reference.format !== 'pdf' || reference.workspaceId !== entry.workspaceId
          || reference.sessionId !== entry.sessionId || reference.homeWorkspaceId !== entry.homeWorkspaceId) {
          throw new Error('请选择当前会话工作区内的 PDF 文档');
        }
        return this.withPdfOutput(reference,request.referencePdfSource,signal,async other=>{
          const page=request.rightPage ?? request.leftPage ?? 1;
          const content=await provider.project(id,{...request,
            reference:(selected=page,plan=false)=>other.provider.project(other.id,
              {view:'compare-pdf-page',page:selected,...(plan?{plan}:{} )},signal)},signal);
          const views=record(content);
          const selected=request.align===true?record(views.original).page:undefined;
          const paired=request.align===true?record(views.comparison).page:page;
          return {document:this.view(entry),content,pdfOutput:{...output,...(request.align===true?{pages:selected?[selected]:[]}:{}),
            reference:{origin:other.origin,pages:paired?[paired]:[]}}};
        });
      }
      const content=await provider.project(id,request,signal);
      return {document:this.view(entry),content,pdfOutput:output};
    },office!==undefined);
  }

  private async convertPdfOffice(entry:DocumentEntry,reader:PdfOutputReader,format:'pptx'|'xlsx'|'docx',pages:unknown,context:ToolContext,cellMode:unknown,layout:unknown) {
    if(entry.format!=='pdf' || !Array.isArray(pages) || pages.some(page=>typeof page!=='number')) {
      throw new TypeError('请选择要转换的 PDF 页面。');
    }
    const target=this.formatEngine(format);
    if(!target) throw new Error('Office 文档引擎不可用。');
    const {provider,id,verify}=reader;
    const policy=record(await provider.project(id,{view:'security'},context.signal));
    if(policy.access && record(policy.access).copy===false) throw new Error('当前 PDF 的权限不允许转换页面。');
    const filename=entry.name.replace(/\.pdf$/iu,'')+'.'+format;
    if(format==='docx') {
      const blank=this.createDocx?.()?.createBlankDocx();
      if(!blank) throw new Error('Word 文档引擎不可用。');
      const converted=await convertPdfToDocx(provider,id,target,blank,filename,pages,context.signal,layout);
      verify();
      return {format,...converted} as const;
    }
    if(format==='xlsx') {
      const blank=this.createXlsx?.()?.createBlankXlsx();
      if(!blank) throw new Error('Excel 文档引擎不可用。');
      const converted=await convertPdfToXlsx(provider,id,target,blank,filename,pages,context.signal,cellMode,layout);
      verify();
      return {format,...converted} as const;
    }
    const blank=this.createPptx?.()?.createBlankPptx();
    if(!blank) throw new Error('PowerPoint 文档引擎不可用。');
    const converted=await convertPdfToPptx(provider,id,target,blank,filename,pages,context.signal,layout);
    verify();
    return {format,...converted} as const;
  }

  private async previewPdfOffice(entry:DocumentEntry,reader:PdfOutputReader,format:'pptx'|'xlsx'|'docx',pages:unknown,context:ToolContext,cellMode:unknown,layout:unknown) {
    const converted=await this.convertPdfOffice(entry,reader,format,pages,context,cellMode,layout);
    const {filename,bytes}=converted;
    const scope=this.tools.scope(context);
    if(converted.format==='docx') {
      const {word,estimatedPages,images,report}=converted;
      const draft=this.resources.create(filename,bytes,scope,'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      const media=images.map(({key,asset})=>({key,resource:this.resources.create(key,asset.bytes,scope,asset.mimeType).id}));
      return {document:this.view(entry),content:{filename,word,estimatedPages,report,media,resource:draft.id}};
    }
    if(converted.format==='xlsx') {
      const {worksheets,warnings}=converted;
      const workbook=this.resources.create(filename,bytes,scope,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      return {document:this.view(entry),content:{filename,worksheets,warnings,resource:workbook.id}};
    }
    const {dimensions,slides,report}=converted;
    const deck=this.resources.create(filename,bytes,scope,'application/vnd.openxmlformats-officedocument.presentationml.presentation');
    const images=slides.map(({page,bounds,image,model,media,preview,editableLabels})=>image?{page,bounds,editableLabels,
      resource:this.resources.create('PDF-page-'+page+'.png',(preview??image).bytes,scope,(preview??image).mimeType).id}:
      {page,bounds,model,media:media?.map(({key,asset})=>({key,resource:this.resources.create(key,asset.bytes,scope,asset.mimeType).id}))});
    return {document:this.view(entry),content:{filename,dimensions,slides:images,resource:deck.id,report}};
  }

  // Only the finalized output for this local document revision may be
  // written to a folder. Do not expose an arbitrary file writer via save.
  private readonly printedWordFiles=new Map<string,{
    ticket:string;revision:number;version:string;path:string;bytes:Buffer;
  }>();
  private expireWordPrint(id:string,ticket:string) {
    setTimeout(()=>{
      if(this.printedWordFiles.get(id)?.ticket===ticket)this.printedWordFiles.delete(id);
    },30_000).unref();
  }

  private async protectPrintedPdf(bytes:Buffer, name:string, value:unknown, signal:AbortSignal) {
    signal.throwIfAborted();
    const settings=record(value),protector=this.protector?.();
    const userPassword=documentPassword(settings.userPassword);
    const ownerPassword=documentPassword(settings.ownerPassword);
    const permissions=settings.permissions;
    if (!protector || !(userPassword || ownerPassword) || !Array.isArray(permissions)
        || !permissions.every(value=>pdfAccessPermissions.includes(value))) throw new Error('请检查密码和 PDF 输出权限。');
    const pdf=this.formatEngine('pdf');
    if (!pdf) throw new Error('PDF 保护引擎不可用');
    const pdfId=randomUUID();
    try {
      await pdf.open({id:pdfId,name:basename(name),bytes,history:[],cursor:0,cleanCursor:0},signal);
      signal.throwIfAborted();
      const protectedBytes=await protector.protectPdf(pdfId,{userPassword,ownerPassword:ownerPassword || randomUUID(),
        permissions:ownerPassword ? permissions as PdfAccessPermission[] : [...pdfAccessPermissions],encryptMetadata:true});
      signal.throwIfAborted();
      return Buffer.from(protectedBytes);
    } finally { pdf.close(pdfId) }
  }

  private async finalizeOfficePrint(entry: DocumentEntry, request: Fields, signal?: AbortSignal) {
    const sheetImage = request.view === 'sheet-print-images';
    if (entry.format !== (sheetImage ? 'xlsx' : 'docx') || entry.revision !== request.revision) throw new Error('请重新打开当前文档的打印预览');
    const input = string(request.base64, '打印 PDF');
    const pdf = Buffer.from(input, 'base64');
    if (pdf.subarray(0, 5).toString() !== '%PDF-' || !Array.isArray(request.plan) || !request.plan.length
      || request.plan.length > 100_000) throw new Error('打印 PDF 或所选页无效');
    let remainingTargets=20_000;
    const plan = request.plan.map((item,index) => {
      const { label, width, height } = record(item, '打印页');
      if (typeof label !== 'string' || label.length > 256 || typeof width !== 'number' || typeof height !== 'number'
        || !Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
        throw new Error('打印页页码或纸张尺寸无效');
      }
      const page:import('@mokrew/contracts/document-engine').PrintedPage={label,width,height};
      if(request.view==='word-print-pdf'){
        const {wordProperties,wordOutline}=record(item,'打印页');
        if(index===0&&wordProperties){
          const properties=record(wordProperties,'文档信息');
          page.wordProperties={};
          for(const key of ['title','author','subject','keywords'] as const){
            const value=properties[key];
            if(value!==undefined){
              if(typeof value!=='string'||value.length>16_384)throw new Error('无效的文档信息');
              page.wordProperties[key]=value;
            }
          }
        }
        if(wordOutline){
          if(!Array.isArray(wordOutline)||wordOutline.length>remainingTargets)throw new Error('输出书签数目过多');
          remainingTargets-=wordOutline.length;
          page.wordOutline=wordOutline.map(target=>{
            const {title,level,top}=record(target,'PDF 书签');
            if(typeof title!=='string'||!title.trim()||title.length>2048||
              typeof level!=='number'||!Number.isInteger(level)||level<1||level>9||
              typeof top!=='number'||!Number.isFinite(top)||top<0||top>1)throw new Error('无效的 PDF 书签');
            return {title,level,top};
          });
        }
      }
      return page;
    });
    let bytes = labelPrintedPdf(pdf, plan);
    if (request.view === 'word-print-images' || sheetImage) {
      const printer = this.rasterizer?.();
      if (!printer) throw new Error('未安装打印图像渲染服务');
      const images = await printer.rasterPrintedPdf(bytes, plan, signal ?? new AbortController().signal);
      return { document: this.view(entry), content: { images } };
    }
    if(request.protection!==undefined) {
      bytes=await this.protectPrintedPdf(Buffer.from(bytes),entry.name+'.pdf',request.protection,signal??new AbortController().signal);
      if(this.get(entry.id).revision!==request.revision)throw new Error('请重新打开当前文档的打印预览');
    }
    if(request.view==='word-print-pdf'&&request.forFolder===true){
      signal?.throwIfAborted();
      if(!entry.path)throw new Error('请先保存本地文稿。');
      const ticket=randomUUID();
      const {id,revision,version,path}=entry;
      this.printedWordFiles.set(id,{ticket,revision,version,path,bytes:Buffer.from(bytes)});
      this.expireWordPrint(id,ticket);
      return {document:this.view(entry),content:{ticket,revision}};
    }
    return { document: this.view(entry), content: { base64: Buffer.from(bytes).toString('base64') } };
  }

  private async compareDocx(entry: DocumentEntry, request: Fields, merge: boolean, signal?: AbortSignal) {
    const reference = this.get(string(request.referenceId, '对比文档 ID'));
    if (entry.id === reference.id || entry.format !== 'docx' || reference.format !== 'docx' || reference.workspaceId !== entry.workspaceId
      || reference.sessionId !== entry.sessionId || reference.homeWorkspaceId !== entry.homeWorkspaceId) {
      throw new Error('请选择同一会话工作区中的另一份 DOCX 文档');
    }
    if (merge && (entry.revision !== request.originalRevision || reference.revision !== request.referenceRevision)) {
      throw new Error('比对文档已发生变化，请重新比对');
    }
    const [original, other] = await Promise.all([this.engine(entry), this.engine(reference)]);
    const content = await original.project(entry.id, {
      view: merge ? 'merge-docx-comparison' : 'compare-docx',
      granularity: request.granularity, ids: request.ids, revisionAuthor: reference.name,
      reference: () => other.project(reference.id, { view: 'compare-docx-source' }, signal),
    }, signal);
    if (this.get(entry.id).revision !== entry.revision || this.get(reference.id).revision !== reference.revision) {
      throw new Error('比对文档已发生变化，请重新比对');
    }
    return { document: this.view(entry), reference: this.view(reference), content };
  }

  async previewResource(id: string, resource: string, revision?: unknown, nodeRef?: unknown): Promise<{ mime: string; base64: string }> {
    const entry = this.get(id);
    if (entry.format === 'docx') {
      checkDocxReference(nodeRef,JSON.stringify([id,entry.revision]),'resources',resource);
      if (revision !== undefined && revision !== entry.revision) throw new Error('文档版本已更改，请重新读取资源。');
    }
    if (entry.format === 'pptx' && revision !== undefined && revision !== entry.revision) {
      throw new Error('演示文稿版本已更改，请重新读取资源。');
    }
    const expectedPdfRevision=entry.format==='pdf' ? entry.revision : undefined;
    if (entry.format==='pdf' && revision!==undefined && revision!==expectedPdfRevision)
      throw new Error('PDF 资源版本已更改，请重新读取。');
    const provider = await this.engine(entry);
    const verify = this.sessions.guard(entry, provider);
    const asset = await provider.asset(id, resource);
    verify(this.get(id));
    if (entry.format === 'docx' && this.get(id).revision !== entry.revision) throw new Error('文档版本已更改，请重新读取资源。');
    if (entry.format==='pdf' && this.get(id).revision!==expectedPdfRevision)
      throw new Error('读取资源期间 PDF 版本已更改，请重新读取。');
    if (entry.format === 'pptx' && revision !== undefined && this.get(id).revision !== revision) {
      throw new Error('演示文稿版本已更改，请重新读取资源。');
    }
    if (!asset) throw new Error('找不到文档资源');
    if (entry.format === 'docx') wordReadSource(entry, 'resource');
    // PPTX readPreviewResource has already isolated the asset from the AST.
    // Encode that independent buffer directly, without another media-sized copy.
    const bytes = entry.format === 'pptx' && Buffer.isBuffer(asset.bytes) ? asset.bytes : Buffer.from(asset.bytes);
    return { mime: asset.mimeType, base64: bytes.toString('base64') };
  }

  private scanPaths(paths: unknown, context: ToolContext): string[] {
    if (!Array.isArray(paths) || !paths.length || paths.length > 64) throw new RangeError('请选择 1 至 64 张扫描图像');
    return paths.map(value => this.tools.path(context, value));
  }

  private readScanSource(path: string) {
    const stat = this.files.statSync(path);
    if (!stat.isFile() || !stat.size || stat.size > 32 * 1024 * 1024) throw new RangeError('图像文件须小于 32 MiB');
    const bytes = this.files.readFileSync(path);
    if (!bytes.length || bytes.length > 32 * 1024 * 1024) throw new RangeError('图像文件须小于 32 MiB');
    return { name: basename(path), bytes };
  }

  async scanSources(paths: unknown, context: ToolContext) {
    const scanner = this.scanner?.();
    if (!scanner) throw new Error('PDF 图像转换引擎不可用');
    const files = this.scanPaths(paths, context);
    const previews = [];
    for (const path of files) {
      context.signal.throwIfAborted();
      const source = this.readScanSource(path);
      const preview = await scanner.inspectScanImage(source, context.signal);
      previews.push({ ...preview, name: source.name, path, version: versionOf(source.bytes) });
    }
    return previews;
  }

  async scanCreate(args: Fields, context: ToolContext) {
    const scanner = this.scanner?.();
    if (!scanner) throw new Error('PDF 图像转换引擎不可用');
    if (!Array.isArray(args.sources)) throw new TypeError('请选择扫描图像');
    const sources = args.sources.map(item => record(item));
    const paths = this.scanPaths(sources.map(item => item.path), context);
    const requested = string(args.name, 'PDF 文件名').trim();
    if (!requested || requested.length > 140 || /[<>:"/\\|?*\x00-\x1f]/u.test(requested) || /^\.+$/u.test(requested)) {
      throw new TypeError('请输入有效的 PDF 文件名');
    }
    const name = /\.pdf$/iu.test(requested) ? requested : requested + '.pdf';
    const raw = record(args.options ?? {});
    const paper = raw.paper ?? 'image', orientation = raw.orientation ?? 'auto';
    const dpi = raw.dpi ?? 150, margin = raw.margin ?? 0;
    if (paper !== 'image' && paper !== 'a4' && paper !== 'letter'
      || orientation !== 'auto' && orientation !== 'portrait' && orientation !== 'landscape'
      || typeof dpi !== 'number' || !Number.isInteger(dpi) || dpi < 36 || dpi > 1200
      || typeof margin !== 'number' || !Number.isFinite(margin) || margin < 0 || margin > 120) {
      throw new RangeError('PDF 纸张、方向、边距或 DPI 设置无效');
    }
    const options: ScanPdfOptions = { paper, orientation, dpi, margin };
    let total = 0;
    const images = paths.map((path, index) => {
      context.signal.throwIfAborted();
      const input = this.readScanSource(path);
      total += input.bytes.length;
      if (total > 96 * 1024 * 1024) throw new RangeError('扫描图像的文件总大小须小于 96 MiB');
      if (versionOf(input.bytes) !== sources[index]!.version) throw new Error(input.name + ' · 图像已发生变化，请重新选择');
      return input;
    });
    const pdf = await scanner.composeScanPdf(images, name, options, context.signal);
    context.signal.throwIfAborted();
    const asset = this.resources.create(name, pdf, this.tools.scope(context), 'application/pdf');
    return this.resources.describe(asset.id);
  }

  async image(id: string, args: Fields, context: ToolContext) {
    const entry = this.get(id);
    const check = () => {
      context.signal.throwIfAborted();
      if (entry.format === 'docx' && ((args.revision !== undefined && args.revision !== entry.revision)
        || this.get(id).revision !== entry.revision)) throw new Error('文档版本已更改，请重新读取资源。');
    };
    check();
    const publish=await this.renderImage(entry, await this.engine(entry), args, context, check);
    if (entry.format==='pdf' && this.get(id).revision!==entry.revision) throw new Error('PDF 渲染期间版本已变化');
    check();
    return publish();
  }

  private async renderImage({ id, name, format, revision }: Pick<DocumentEntry, 'id' | 'name' | 'format'> & { revision?: number },
    provider: DocumentEngine, args: Fields, context: ToolContext, check?: () => void) {
    if (args.pdfPageOutput!==undefined && (format!=='pdf'||args.imageMode!=='page')) {
      throw new Error('pdfPageOutput 仅用于 PDF 整页输出。');
    }
    if (format === 'pptx') {
      const page = args.resource === undefined;
      const asset = await provider.project(id, page ? { view: 'pptx-agent-page', savedSource: revision === undefined,
        selector: { snapshot: args.snapshot, page: args.page, slideId: args.slideId, width: args.width, height: args.height,
          compareSaved: args.compareSaved, expectedRegion: args.expectedRegion } } :
        { view: 'pptx-agent-resource', resource: string(args.resource, '图像资源'), selector: { snapshot: args.snapshot },
          savedSource: revision === undefined }, context.signal) as
        { bytes: Uint8Array; mimeType: string; snapshot: string; revision: number; resourceId?: string; metadata: Fields };
      context.signal.throwIfAborted();
      check?.();
      if (revision !== undefined && (this.get(id).revision !== revision || this.engines.get(id)?.provider !== provider)) {
        throw new Error('演示文稿版本已更改，请重新读取资源。');
      }
      if (!asset?.mimeType.startsWith('image/')) throw new Error('所选资源不是图像');
      if (page) return () => ({ ...this.resources.create(name + '-page-' + asset.metadata.page + '.png', asset.bytes, this.tools.scope(context), asset.mimeType),
        pptx: { ...asset.metadata, snapshot: asset.snapshot, revision: asset.revision } });
      const scope = this.tools.scope(context);
      const active = this.engines.get(id);
      // The provider above still authorizes and reads every request.
      // A fresh, explicitly pinned live result may reuse the registration
      // only after Resources verifies its scope and every byte on disk.
      if (active && revision !== undefined && scope.workspaceId && scope.sessionId && scope.sessionId !== 'workbench' &&
          typeof args.resource === 'string' && args.resource === asset.resourceId && asset.snapshot && args.snapshot === asset.snapshot) {
        const key = createHash('sha256').update(JSON.stringify([scope.workspaceId, scope.sessionId,
          id, revision, asset.snapshot, asset.revision, args.resource, name, asset.mimeType])).digest('hex');
        const recent = this.pptxImageIds.get(active) ?? new Map<string, string>();
        const previous = recent.get(key);
        const image = this.resources.create(name + '-image', asset.bytes, scope, asset.mimeType, undefined,
          { pptxImage: previous ?? '' });
        recent.delete(key);
        if (recent.size >= 64) recent.delete(recent.keys().next().value!);
        recent.set(key, image.id);
        this.pptxImageIds.set(active, recent);
        return () => image;
      }
      return () => this.resources.create(name + '-image', asset.bytes, scope, asset.mimeType);
    }
    let resourceLifetime:AbortSignal|undefined;
    if (format === 'pdf') {
      const policy = await provider.project(id, { view: 'security' }, context.signal) as { encrypted?:boolean; access?: { copy: boolean } };
      if(policy.encrypted) resourceLifetime=this.engines.get(id)?.pdfAccess?.signal ?? AbortSignal.timeout(30*60_000);
      if (policy.access?.copy === false) throw new Error('当前 PDF 的用户权限不允许导出图像。');
    }
    const scope={...this.tools.scope(context),...(resourceLifetime?{resourceLifetime}:{})};
    if (args.imageMode!==undefined) {
      if (format!=='pdf') throw new Error('只有 PDF 支持此图像提取方式');
      const result=args.pdfPageOutput!==undefined ? await renderPdfPageOutput(id,provider,args,context.signal)
        : await provider.project(id,{view:'pdf-image-export',readOnly:revision===undefined,imageMode:args.imageMode,
        resource:args.resource,occurrenceId:args.occurrenceId,page:args.page,rect:args.rect,dpi:args.dpi,
        background:args.background},context.signal) as {bytes:Uint8Array;mimeType:string;metadata:Fields};
      const extension=result.mimeType==='image/png'?'.png':result.mimeType==='image/jpeg'?'.jpg':'.bin';
      const filename=name+'-'+result.metadata.page+'-'+args.imageMode+extension;
      return () => ({...this.resources.create(filename,Buffer.from(result.bytes),scope,result.mimeType),
        pdfImage:result.metadata});
    }
    if ([args.rect,args.dpi,args.background,args.occurrenceId].some(value=>value!==undefined))
      throw new Error('请先指定 PDF 图像提取方式 imageMode');
    if (args.resource !== undefined) {
      const asset = await provider.asset(id, string(args.resource, '图像资源'));
      check?.();
      if (!asset || !/^image\//.test(asset.mimeType)) throw new Error('所选资源不是图像');
      return () => this.resources.create(name + '-image', asset.bytes, scope, asset.mimeType);
    }
    const page = args.page ?? 1;
    if (typeof page !== 'number' || !Number.isInteger(page) || page < 1) throw new Error('页码必须是正整数');
    const asset = await provider.render(id, page, context.signal);
    check?.();
    return () => this.resources.create(name + '-page-' + page + '.png', asset.bytes, scope, asset.mimeType);
  }

  private readSavedTarget<T>(path: string, context: ToolContext, read: SavedDocumentRead<T>) {
    return this.withSavedDocument(path, context.signal, read, () => {
      if (this.documentReadPath(context, path) !== path) throw new Error('文档读取路径已变化，请重新选择');
    });
  }

  private async withSavedDocument<T>(path: string, signal: AbortSignal, read: SavedDocumentRead<T>,
    checkAccess?: () => void) {
    signal.throwIfAborted();
    checkAccess?.();
    const bytes = this.files.readFileSync(path);
    const name = basename(path);
    const signature = bytes.subarray(0, 8);
    const format = documentFormat(name, signature);
    if (!format) throw new Error('支持 DOCX、XLSX、PPTX、PDF 文档');
    const provider = this.provider(format);
    if (!provider.probe(name, signature)) throw new Error('引擎不支持此文档格式');
    const id = randomUUID();
    try {
      await provider.open({ id, name, path, bytes, history: [], cursor: 0, cleanCursor: 0, isolatedRead:true });
      signal.throwIfAborted();
      const version = versionOf(bytes);
      const result = await read({ id, name, path, format, version }, provider);
      signal.throwIfAborted();
      // The projected AST still describes the bytes we opened. Recheck the
      // grant before touching the path again, then reject a concurrent save
      // before returning an observation or publishing a render resource.
      checkAccess?.();
      if ((checkAccess || format === 'pdf') && versionOf(this.files.readFileSync(path)) !== version) {
        if (format === 'xlsx') throw Object.assign(new Error('已保存的工作簿已更改，请重新读取'), { code: 'XLSX_STALE_READ' });
        throw Object.assign(new Error(format === 'pdf' ? '磁盘 PDF 已变更，请重新读取' : '磁盘版本已变化，请重新读取'),
          { code: 'DOCUMENT_STALE_READ' });
      }
      return result;
    } finally {
      provider.close(id);
    }
  }

  async mode(id: string, editing: boolean, suppliedPassword?: unknown, revision?: unknown, signal?: AbortSignal): Promise<ReturnType<Documents['view']>> {
    return this.sessions.run(id, () => this.modeInSession(id, editing, suppliedPassword, revision, signal));
  }
  private async modeInSession(id: string, editing: boolean, suppliedPassword?: unknown, revision?: unknown, signal?: AbortSignal): Promise<ReturnType<Documents['view']>> {
    const entry = this.get(id);
    if (revision !== undefined && revision !== entry.revision) throw new Error('请先读取当前文档版本');
    if (!editing) return this.update(id, entry.revision, item => { item.mode = 'read' });
    const modifyPassword = entry.format === 'pptx' && suppliedPassword !== undefined
      ? documentPassword(suppliedPassword) : undefined;
    const provider = await this.engine(entry);
    signal?.throwIfAborted();
    if (this.get(id).revision !== entry.revision) throw new Error('文档版本已更改');
    const unlocked = provider.editable(id, modifyPassword);
    let credential: string | undefined;
    let updated: ReturnType<Documents['view']>;
    try {
      if (unlocked === true && modifyPassword !== undefined) credential = this.credentials.put(JSON.stringify(modifyPassword));
      updated = this.update(id, entry.revision, item => {
        item.mode = 'edit';
        if (credential) item.modifyPasswordCredential = credential;
      });
    } catch (error) {
      if (unlocked === true) {
        provider.close(id);
        this.forgetLive(id);
      }
      if (credential) this.credentials.remove(credential);
      throw error;
    }
    if (credential && entry.modifyPasswordCredential) this.credentials.remove(entry.modifyPasswordCredential);
    return updated;
  }
  private update(id: string, revision: number, change: (entry: DocumentEntry) => void): ReturnType<Documents['view']> {
    return this.store.write(next => {
      const entry = next.documents!.find(item => item.id === id);
      if (!entry || entry.revision !== revision) throw new Error('文档已被另一个操作修改');
      change(entry);
      entry.revision += 1;
      return this.view(entry);
    });
  }
  async command(id: string, args: Fields, fromAgent = false, signal?: AbortSignal, owner?: string): Promise<unknown> {
    signal?.throwIfAborted();
    if (this.get(id).format === 'pptx' || args.dryRun || args.checkQuality)
      return this.presentationCommand(id, args, fromAgent, signal);
    if (this.get(id).format === 'xlsx') {
      const input = structuredClone(args);
      if (input.requestId !== undefined) {
        return this.workbookRequests.apply(id,fromAgent,input,() => this.changeDocument(id,input,fromAgent,false,signal),() => this.get(id).revision);
      }
      return this.changeDocument(id,input,fromAgent,false,signal);
    }
    const { requestId, revision } = args;
    if (requestId === undefined || this.get(id).format !== 'docx') return this.changeDocument(id, args, fromAgent, false, signal);
    if (typeof requestId !== 'string' || !requestId.trim() || requestId.length > 256 || !Number.isSafeInteger(revision))
      throw new Error('请提供有效的 Word 请求 ID 和文档版本');
    const key = JSON.stringify([fromAgent, owner, requestId]);
    const digest = versionOf(Buffer.from(JSON.stringify([revision, args.command, args.direction, args.replaceWordPaste, args.typingGroup])));
    let cache = this.docxRequests.get(id);
    if (!cache) this.docxRequests.set(id, cache = new Map());
    const prior = cache.get(key);
    if (prior) {
      if (prior.digest !== digest) throw new Error('Word 请求 ID 已用于另一项操作');
      return structuredClone(await prior.response);
    }
    const response = this.changeDocument(id, args, fromAgent, false, signal);
    cache.set(key, { digest, response });
    try {
      const result = await response;
      if (cache.size > 128) cache.delete(cache.keys().next().value!);
      return structuredClone(result);
    } catch (error) {
      cache.delete(key);
      throw error;
    }
  }
  private async presentationCommand(id: string, args: Fields, fromAgent = false, signal?: AbortSignal): Promise<unknown> {
    const entry = this.get(id);
    if (entry.format !== 'pptx' && !args.dryRun && !args.checkQuality) return this.changeDocument(id, args, fromAgent, false, signal);
    if (entry.format === 'pptx' && !Number.isSafeInteger(args.revision)) {
      throw new Error('请先读取当前演示文稿版本');
    }
    if (args.dryRun !== undefined && typeof args.dryRun !== 'boolean') throw new TypeError('dryRun 必须是布尔值。');
    if (args.checkQuality !== undefined && (typeof args.checkQuality !== 'boolean' || args.checkQuality && !args.dryRun)) {
      throw new TypeError('检查编辑前后的差异需要同时指定 dryRun 和 checkQuality。');
    }
    if (args.dryRun && (entry.format !== 'pptx' || args.direction !== undefined || args.requestId !== undefined)) {
      throw new Error('预检只接受 PPTX 编辑命令，不能附带撤销、重做或请求标识。');
    }
    const perform = () => this.changeDocument(id, args, fromAgent, false, signal);
    const request = args.requestId;
    if (request === undefined) return perform();
    if (entry.format !== 'pptx' || typeof request !== 'string' || !request.trim() || request.length > 128
        || !Number.isSafeInteger(args.revision)) throw new TypeError('演示文稿重试需要请求标识和基准版本');
    const cache = this.pptxRequests.get(id) ?? { entries: new Map<string, PptxRequest>(), completed: 0 };
    const requests = cache.entries;
    const prior = requests.get(request);
    // A replay can legitimately carry an earlier revision. For a new ID
    // let changeDocument reject a stale revision before reserving a slot.
    if (!prior && args.revision !== entry.revision) return perform();
    const hash = cryptoHash('sha256', JSON.stringify([fromAgent, args.revision, args.enterEdit === true, args.direction, args.command]), 'hex');
    if (prior) {
      if (prior.hash !== hash) throw new Error('该请求标识已用于其他操作');
      return structuredClone(await prior.result);
    }
    const registered = { hash, result: perform(), completed: false };
    requests.set(request, registered);
    this.pptxRequests.set(id, cache);
    let receipt: unknown;
    try {
      receipt = await registered.result;
    } catch (error) {
      requests.delete(request);
      if (!requests.size && this.pptxRequests.get(id) === cache) this.pptxRequests.delete(id);
      throw error;
    }
    // Only successful commands consume the 128 replay slots. Preserve
    // registration order and keep concurrent retries attached to their work.
    registered.completed = true;
    if (++cache.completed > 128) {
      for (const [key, item] of requests) {
        if (!item.completed) continue;
        requests.delete(key);
        cache.completed--;
        break;
      }
    }
    return structuredClone(receipt);
  }

  async editPdf(id: string, args: Fields, fromAgent = false): Promise<unknown> {
    if (this.get(id).format !== 'pdf') throw new Error('请选择 PDF 文档');
    if (!Number.isSafeInteger(args.revision) || Number(args.revision) < 0) throw new Error('请先读取当前 PDF 版本');
    return this.changeDocument(id, args, fromAgent, true);
  }

  private async legacyEdit(entry: DocumentEntry, input: unknown, fromAgent: boolean): Promise<Fields> {
    const supplied = nativeDocumentCommand(input);
    const nested = supplied.kind === 'document.batch' && Array.isArray(supplied.commands) ? supplied.commands : [supplied];
    if (nested.some(item => item && typeof item === 'object' && item.kind === 'word.applyComparisonEdits')) {
      throw new Error('请从文档比对中选择要合并的差异');
    }
    if (nested.some(item => item && typeof item === 'object' && item.kind === 'workbook.importWorksheet')) {
      throw new Error('请选择要跨文件复制的现有工作表。');
    }
    let proposed = supplied.kind === 'word.mergeComparison'
      ? record((await this.compareDocx(entry, supplied, true)).content, 'DOCX 比对合并命令')
      : supplied.kind === 'workbook.copyWorksheetFrom' ? await this.copyWorkbookSheet(entry,supplied) : supplied;
    if (entry.format==='xlsx' && supplied.kind==='document.batch' &&
        nested.some(item=>item?.kind==='workbook.copyWorksheetFrom')) {
      const commands:Fields[]=[];
      for(const item of nested)commands.push(item?.kind==='workbook.copyWorksheetFrom'
        ?await this.copyWorkbookSheet(entry,item,nested.filter(other=>
          other?.kind==='workbook.copyWorksheetFrom'&&other.sourceId===item.sourceId&&other.sourceRevision===item.sourceRevision)):item);
      proposed={...supplied,commands};
    }
    if (entry.format === 'docx') return withWordCommandDates(resolveDocxReferences(proposed, JSON.stringify([entry.id,entry.revision])),fromAgent);
    if (entry.format === 'xlsx' && proposed.kind === 'document.batch') return { ...proposed, revisionIdentity: {
      guid: '{' + randomUUID().toUpperCase() + '}', dateTime: now(), author: 'mokrew',
    } };
    return proposed;
  }

  private async changeDocument(id: string, args: Fields, fromAgent: boolean, pdfEditor = false, signal?: AbortSignal): Promise<unknown> {
    signal?.throwIfAborted();
    const execute = () => this.applyChange(id, args, fromAgent, pdfEditor, signal);
    if (this.get(id).format === 'docx' || this.get(id).format === 'pptx') return this.sessions.run(id, execute);
    if (this.get(id).format === 'xlsx') {
      // The source projection may be waiting on another workbook. Keep the
      // destination editable and check both revisions again before applying.
      if ((args.command as Fields | undefined)?.kind === 'workbook.copyWorksheetFrom')
        return this.sessions.snapshot(id, execute);
      return this.sessions.run(id, execute);
    }
    // This adapter can confirm a frozen prefix while later appends are live.
    if (this.get(id).format === 'pdf') return this.sessions.run(id, execute);
    return this.sessions.edit(id, args, fromAgent, execute);
  }

  private async applyChange(id: string, args: Fields, fromAgent: boolean, pdfEditor = false, signal?: AbortSignal): Promise<unknown> {
    signal?.throwIfAborted();
    const entry = this.get(id);
    if (entry.format==='pdf' && (args.signedRevision!==undefined || args.view==='signed-revision'))
      throw new Error('PDF 签名历史修订只允许查看。');
    const editOnCopy = entry.mode === 'read' && entry.format === 'xlsx' && !pdfEditor && args.direction === undefined
      && args.editOnApply === true && args.command && typeof args.command === 'object'
      && 'kind' in args.command && args.command.kind === 'workbook.copyWorksheetFrom';
    // The write-authorized tool can explicitly enter edit mode. Publish that
    // transition together with its edit, never on a stale or rejected request.
    const entering = entry.format === 'pptx' && fromAgent && entry.mode === 'read' && args.enterEdit === true;
    if (entry.mode !== 'edit' && !editOnCopy && (!fromAgent || entry.format === 'pptx' && !entering)) {
      throw new Error('文档处于只读模式，请先进入编辑模式。');
    }
    const actor=fromAgent ? 'agent' : 'user';
    const request=entry.format==='pdf' ? pdfRequestIdentity(args,actor) : undefined;
    if (request) {
      const index=entry.pdfTransactions?.findIndex(item=>item?.request?.id===request.id) ?? -1;
      if (index>=0) {
        const prior=entry.pdfTransactions![index]!;
        if (prior.request?.digest!==request.digest) throw new Error('已使用的 PDF 请求标识不能用于其他编辑');
        return {...this.view(entry),duplicate:true,appliedAt:prior.revision,inCurrentHistory:index<entry.cursor};
      }
    }
    const checkRevision = (expected:unknown,actual:number) => {
      if (expected === actual) return;
      if (entry.format==='pdf') throw Object.assign(new Error('请先读取当前文档版本。PDF 会话 '+entry.id+
        ' 当前 revision 为 '+entry.revision+'，请重查目标后合并修改。'),{code:'PDF_SESSION_CONFLICT',revision:entry.revision});
      if (entry.format === 'docx') throw docxRevisionConflict(expected,actual);
      if (entry.format === 'xlsx') throw Object.assign(new Error('请先读取当前文档版本'),{code:'XLSX_STALE_REVISION',currentRevision:actual});
      throw new Error(expected === entry.revision ? '文档版本已更改' : '请先读取当前文档版本');
    };
    if (args.revision !== undefined) checkRevision(args.revision,entry.revision);
    const native = await this.engine(entry);
    const verify = this.sessions.guard(entry, native);
    if (args.binding !== undefined && args.binding !== this.sessions.generation(id)) throw new Error('文档绑定已变更，请重新读取');
    if (editOnCopy) native.editable(id);
    const sealed = entry.protectedHistory;
    // DOCX replay commands contain the text and resources of a draft.
    // Keep them out of the workspace database and its write-ahead log.
    let protectHistory = entry.format === 'docx' || entry.format === 'xlsx' ? !!entry.password || !!sealed : entry.format === 'pdf' && (!!sealed || !!entry.password
      && (await native.project(id, {view:'security'}) as {writable?: boolean}).writable === true);
    checkRevision(entry.revision,this.get(id).revision);
    signal?.throwIfAborted();
    let receipt: Fields | undefined;
    const selections=entry.format==='docx' ? [...(entry.docxSelections??[])] : undefined;
    let cursor = entry.cursor;
    const verb = args.direction;
    // A PPTX preflight or rejected/no-op command never publishes history.
    // Preserve the other engines' early history validation (including sealed PDF).
    let pendingHistory = entry.format === 'pptx' ? undefined : [...this.history(entry)];
    let xlsxChange:unknown;
    let applied = verb === 'undo' ? pendingHistory?.[cursor-1] : pendingHistory?.[cursor];
    let rollback:(()=>boolean)|undefined;
    let pdfChange:Fields|undefined;
    let transaction:PdfTransaction|undefined;
    let clean = entry.cleanCursor;
    verify(this.get(id));
    if (verb === 'undo') {
      if (!native.undo(id)) return this.view(entry);
      cursor -= 1;
      if (selections) receipt={selection:selections[cursor]?.before};
    } else if (verb === 'redo') {
      if (!native.redo(id)) return this.view(entry);
      if (selections) receipt={selection:selections[cursor]?.after};
      cursor += 1;
    } else {
      let change = pdfEditor ? record(args.edit, 'PDF 编辑操作') : await this.legacyEdit(entry, args.command,fromAgent);
      if (pdfEditor && (typeof change.operation !== 'string' || Object.hasOwn(change, 'kind'))) {
        throw new Error('请选择 PDF Editor 操作');
      }
      if (entry.format==='pdf') {
        change=await this.preparePdfEdit(id,native,change,undefined,fromAgent);
        this.checkPdfSources(change);
      }
      if (this.get(id).revision !== entry.revision) throw new Error('文档版本已更改');
      if (fromAgent && entry.format === 'pdf') {
        const commands = change.operation === 'batch' ? change.edits : change.kind === 'document.batch' ? change.commands : [change];
        if (!Array.isArray(commands)) throw new Error('PDF 批量编辑参数无效');
        for (const item of commands) {
          const operation = record(item);
          if (String(operation.operation ?? operation.kind).replace(/^pdf\./u,'')==='replaceImageDefinition'
            && (typeof operation.documentId!=='string' || !operation.documentId || !Number.isSafeInteger(operation.revision))) {
            throw new Error('请从当前 PDF AST 读取图片定义和所有实例');
          }
          if (['replaceText','setTextStyle','clearTextStyle','replaceTextWithFont','reflowTextBlock','setTextBlockGeometry']
              .includes(String(operation.operation ?? operation.kind).replace(/^pdf\./u,''))) {
            const target = record(operation.target, 'PDF 原生文字位置');
            if (!target.documentId || !Number.isSafeInteger(target.revision) || !target.nodeId) {
              throw new Error('请先读取当前 PDF 的原生文字目标');
            }
          }
        }
      }
      const interaction = change.xlsxInteraction;
      if (entry.format === 'xlsx' && interaction && typeof interaction === 'object' && 'replace' in interaction
          && interaction.replace === true && args.revision !== entry.revision) throw new Error('请先读取当前工作簿版本');
      if (entry.format === 'xlsx' && args.revision === undefined) {
        const operations = change.kind === 'document.batch' && Array.isArray(change.commands) ? change.commands : [change];
        if (operations.some(item=>item?.kind === 'sheet.mergeCells' && item.discardCoveredContent === true))
          throw Object.assign(new Error('请读取当前工作簿版本再确认合并范围'),{code:'XLSX_STALE_REVISION',currentRevision:entry.revision});
      }
      // The transfer may have awaited another provider. Verify both
      // endpoints again immediately before publishing the destination.
      const suppliedEdit=entry.format==='xlsx'?record(args.command,'工作簿命令'):undefined;
      const transfers:Fields[]=suppliedEdit?.kind==='document.batch'&&Array.isArray(suppliedEdit.commands)?
        suppliedEdit.commands.filter(item=>item?.kind==='workbook.copyWorksheetFrom'):
        suppliedEdit?.kind==='workbook.copyWorksheetFrom'?[suppliedEdit]:[];
      for(const request of transfers){
        const from=this.get(string(request.sourceId,'来源工作簿 ID'));
        if (from.revision!==request.sourceRevision || from.sessionId!==entry.sessionId ||
            from.workspaceId!==entry.workspaceId || from.homeWorkspaceId!==entry.homeWorkspaceId ||
            this.get(id).revision!==entry.revision || !this.engines.has(from.id))
          throw Object.assign(new Error('来源或目标工作簿已更改，请重新开始复制。'),{code:'XLSX_STALE_REVISION'});
      }
      checkRevision(entry.revision,this.get(id).revision);
      // Resolving the comparison and preparing its command both yield. Recheck
      // the other document at the same commit boundary as the edited one.
      if (entry.format === 'docx' && change.kind === 'word.applyComparisonEdits') {
        const { referenceId, referenceRevision } = nativeDocumentCommand(args.command);
        if (this.get(string(referenceId, '对比文档 ID')).revision !== referenceRevision) {
          throw new Error('比对文档已发生变化，请重新比对');
        }
      }
      signal?.throwIfAborted();
      const replaceWordPaste = entry.format === 'docx' && args.replaceWordPaste === true;
      if (replaceWordPaste) {
        const previous = pendingHistory![cursor - 1];
        if (cursor === 0 || cursor !== pendingHistory!.length || cursor === clean || !isWordPasteEdit(change)
          || !previous || !isWordPasteEdit(previous) || previous.wordPasteId !== change.wordPasteId || !native.undo(id)) {
          throw new Error('粘贴位置已更改，请重新选择粘贴选项。');
        }
      }
      let result: unknown;
      const typingGroup=!fromAgent && !replaceWordPaste && typeof args.typingGroup==='string' ? args.typingGroup : undefined;
      if (args.dryRun && !native.preflight) throw new Error('当前引擎不支持命令预检。');
      verify(this.get(id));
      try { result = args.dryRun ? native.preflight!(id, change, signal, args.checkQuality === true) : entry.format === 'docx' ? native.apply(id, change, {
        signal, typingGroup, typingCount:typingGroup && typeof args.typingCount === 'number' ? args.typingCount : undefined,
        wordParagraphUpdate: !fromAgent && args.wordParagraphUpdate === true, mergeTyping: cursor>0 && cursor===pendingHistory!.length && clean!==cursor,
      }) : native.apply(id, change) }
      catch (error) {
        if (replaceWordPaste) native.redo(id);
        throw error;
      }
      if (entry.format === 'pptx' && result && typeof result === 'object') {
        const { changed, changedNodeIds, affectedSlideIds, resourceChanges, transactionId, structuralChanges, quality } = result as Fields;
        // Return semantic locations, never old/new text, undo snapshots or embedded files.
        const changes = (Array.isArray(structuralChanges) ? structuralChanges : []).flatMap(item => {
          if (!item || typeof item.nodeId !== 'string' || typeof item.kind !== 'string') return [];
          return [{ kind: item.kind, nodeId: item.nodeId, ...(typeof item.field === 'string' ? { field: item.field } : {}) }];
        });
        const nodes = new Set<string>(Array.isArray(changedNodeIds) ? changedNodeIds : []);
        for (const change of changes) nodes.add(change.nodeId);
        receipt = { changed, baseRevision: entry.revision, revision: entry.revision + (changed ? 1 : 0),
          changedNodeIds: [...nodes], changes, affectedSlideIds, resourceChanges, transactionId };
        if (args.dryRun) return { ...this.view(entry), preflight: {
          valid: true, wouldChange: changed, baseRevision: entry.revision, requiresEdit: entering,
          changedNodeIds: receipt.changedNodeIds, changes, affectedSlideIds, resourceChanges,
          ...(args.checkQuality ? { quality } : {}),
        } };
        if (changed === false) return { ...this.view(entry), receipt };
      }
      if (args.dryRun) throw new Error('引擎未返回可用的预检结果。');
      if (entry.format === 'xlsx' && result && typeof result === 'object' && 'summary' in result) xlsxChange = {...(result.summary as object),status:'status' in result ? result.status : undefined,historyPosition:'revision' in result ? result.revision : cursor};
      if (result && typeof result === 'object' && 'changed' in result && result.changed === false) {
        if (replaceWordPaste) native.redo(id);
        if (entry.format==='docx' && 'diagnostics' in result && Array.isArray(result.diagnostics) && result.diagnostics.length)
          return { ...this.view(entry), change: { changed:false, documentId:id, revision:entry.revision,
            baseRevision:entry.revision, warnings:result.diagnostics } };
        return xlsxChange ? {...this.view(entry),xlsxChange} : this.view(entry);
      }
      if (entry.format === 'docx' && result && typeof result === 'object') {
        const { changedParts, changedNodeIds, structuralChanges, positionChanges, historyMerged, typingGroup, paragraphUpdate } = result as Fields;
        receipt = { changedParts, changedNodeIds, structuralChanges, positionChanges, historyMerged, typingGroup,
          ...(Array.isArray((result as Fields).diagnostics) ? {warnings:(result as Fields).diagnostics} : {}),
          ...(paragraphUpdate && !fromAgent ? {paragraphUpdate} : {}) };
      }
      if (entry.format === 'docx') {
        // A salted proof permits recovery of a successful stop-protection edit.
        // Never put that command in the ordinary workspace history or its WAL.
        const commands = change.kind === 'document.batch' && Array.isArray(change.commands) ? change.commands : [change];
        if (commands.some(item => item?.kind === 'word.setDocumentProtection' && item.editRestrictionProof !== undefined))
          protectHistory = true;
      }
      applied = change;
      if (entry.format==='pdf' && result && typeof result==='object') {
        const record=result as Fields;
        if(typeof record.rollback==='function') rollback=record.rollback as ()=>boolean;
        pdfChange={changed:record.changed,revision:record.revision,previousRevision:record.previousRevision,
          documentId:record.documentId,changes:record.changes,
          changedNodeIds:record.changedNodeIds,affectedPages:record.affectedPages,...(record.pageRelations?{pageRelations:record.pageRelations}:{})};
      }
      let replay:Fields;
      try {
        replay = result && typeof result === 'object' && 'replayCommand' in result
          ? nativeDocumentCommand(result.replayCommand) : change;
        if (entry.format==='pdf') {
          const operations=(Array.isArray(replay.commands) ? replay.commands : [replay]).map(item=>String(item.kind));
          transaction={actor,operations,revision:entry.revision+1,...(request?{request}:{}),
            ...(!protectHistory ? {replay:pdfReplayReceipt(id,cursor,replay)} : {})};
        }
      } catch(error) {
        if (entry.format==='pdf' && !rollback?.()) { native.close(id); this.forgetLive(id); }
        throw error;
      }
      if (entry.format === 'pptx') {
        if (clean > cursor) clean = -1;
        pendingHistory ??= entry.history.slice(0, cursor);
        pendingHistory.splice(cursor, pendingHistory.length - cursor, replay);
        cursor += 1;
      } else {
        const history = pendingHistory!;
        if (entry.format === 'xlsx' && result && typeof result === 'object' && 'replacedLast' in result && result.replacedLast) {
          if ('removedLast' in result && result.removedLast) {
            cursor -= 1;
            history.splice(cursor,1);
          } else history[cursor - 1] = replay;
        } else {
          if (clean > cursor) clean = -1;
          const join=receipt?.historyMerged===true;
          const replacing = replaceWordPaste || join ? cursor - 1 : cursor;
          const last=history[replacing];
          const prior=join && last?.kind==='document.batch' && Array.isArray(last.commands) ? last.commands : [last];
          history.splice(replacing, history.length - replacing, join ? {kind:'document.batch',commands:[...prior,replay]} : replay);
          if (selections) {
            const selected=docxSelection(change,fromAgent?undefined:args.beforeSelection,
              fromAgent?undefined:args.afterSelection,receipt?.positionChanges);
            if (join || replaceWordPaste) selected.before=selections[replacing]?.before??selected.before;
            selections.length=replacing;
            selections.push(selected);
            receipt={...receipt,selection:selected.after};
          }
          cursor = replacing + 1;
        }
      }
    }
    const history = pendingHistory ?? entry.history.slice();
    let next = sealed;
    let recoveryBase = entry.recoveryBase;
    let updated: ReturnType<Documents['view']>;
    try {
      recoveryBase = cursor !== clean ? recoveryBase ?? this.keepBase(this.bytes(entry)) : undefined;
      if (protectHistory && history.length && (!sealed || verb !== 'undo' && verb !== 'redo')) {
        next = {credential:this.credentials.put(JSON.stringify({id,commands:history})),length:history.length};
      }
      updated = this.update(id, entry.revision, item => {
        if (editOnCopy || entering) item.mode = 'edit';
        item.cursor = cursor;
        item.cleanCursor = clean;
        if (verb !== 'undo' && verb !== 'redo') item.lineage = branchHistory(entry, cursor);
        item.history = next ? [] : history;
        if (selections) item.docxSelections=selections;
        if (transaction) {
          item.pdfTransactions=Array.from({length:cursor-1},(_,i)=>entry.pdfTransactions?.[i]??null);
          item.pdfTransactions.push(transaction);
        }
        item.recoveryBase = recoveryBase;
        if (entry.format==='xlsx') {
          item.xlsxJournal={version:1,baseline:recoveryBase,digest:this.xlsxDigest(id,recoveryBase,cursor,history)};
          const summary=xlsxChange as {nodeCount?:number;partCount?:number}|undefined;
          const action=verb==='undo'||verb==='redo'?verb:String(applied?.kind ?? 'edit');
          const audit= item.xlsxAudit ??= [];
          audit.push({revision:item.revision+1,time:now(),actor:fromAgent?'agent':'human',
            kind:action,approved:!!applied?.validationApproval,nodes:summary?.nodeCount??0,parts:summary?.partCount??0});
          if(audit.length>1024) audit.splice(0,audit.length-1024);
        }
        if (next) item.protectedHistory = next;
      });
    } catch (error) {
      if (!rollback?.()) {
        native.close(id);
        this.forgetLive(id);
      }
      if (recoveryBase !== entry.recoveryBase) this.releaseBase(recoveryBase);
      if (next && next !== sealed) this.credentials.remove(next.credential);
      throw error;
    }
    if (entry.format === 'xlsx') {
      this.presence.record(id, updated.revision, applied, verb === 'undo');
    }
    if (sealed && next !== sealed) this.credentials.remove(sealed.credential);
    if (recoveryBase !== entry.recoveryBase) this.releaseBase(entry.recoveryBase);
    const engine = entry.format === 'docx' && this.engines.get(id);
    if (engine) {
      const recent = this.wordMovements.get(engine) ?? [];
      const steps = receipt?.positionChanges;
      if (recent.at(-1)?.base !== entry.revision - 1 || !Array.isArray(steps) || steps.length > 2048) recent.length = 0;
      if (Array.isArray(steps) && steps.length <= 2048) {
        recent.push({base:entry.revision, steps});
        while (recent.length > 32 || recent.reduce((sum,row)=>sum+row.steps.length,0) > 2048) recent.shift();
      }
      this.wordMovements.set(engine,recent);
    }
    if (entry.format === 'docx') return { ...updated, change: {
      ...receipt, documentId:id, baseRevision: entry.revision, revision: updated.revision, requestId: args.requestId,
      warnings:receipt?.warnings ?? [],
      origin: fromAgent ? 'agent' : 'editor', action: verb ?? 'apply',
    } };
    if (pdfChange) return {...updated,pdfChange};
    return entry.format === 'pptx' && receipt ? { ...updated, receipt } : xlsxChange ? {...updated,xlsxChange} : updated;
  }

  private async copyWorkbookSheet(destination: DocumentEntry, command: Fields, group:Fields[]=[]): Promise<Fields> {
    if(command.sourceId===destination.id)throw new Error('请选择当前会话内的另一个 Excel 工作簿。');
    return this.worksheetImport(destination,command,group);
  }

  // Both ordinary cross-book edits and new output books resolve all content
  // from an authorized, revision-checked session. Never accept a transfer from a caller.
  private async worksheetImport(destination: DocumentEntry, command: Fields, group:Fields[]): Promise<Fields> {
    const source = this.get(string(command.sourceId,'来源工作簿 ID'));
    const sheet = string(command.sheetId,'来源工作表 ID');
    if (source.format!=='xlsx' || destination.format!=='xlsx' || source.workspaceId!==destination.workspaceId
        || source.sessionId!==destination.sessionId || source.homeWorkspaceId!==destination.homeWorkspaceId) {
      throw new Error('请选择当前会话内的另一个 Excel 工作簿。');
    }
    if (command.sourceRevision!==source.revision) throw new Error('来源工作簿已更改，请重新开始复制。');
    const provider = await this.engine(source);
    const peers=group.filter(member=>member.sheetId!==sheet).map(member=>({sheet:member.sheetId,name:member.name}));
    const transfer = await provider.project(source.id,{ view:'sheet-copy-package',sheet,peers });
    if (this.get(source.id).revision!==source.revision || this.get(destination.id).revision!==destination.revision) {
      throw new Error('工作簿在复制期间已更改，请重新开始复制。');
    }
    return { kind:'workbook.importWorksheet',transfer:record(transfer,'原生工作表'),
      ...(typeof command.name==='string' ? { name:command.name } : {}),
      ...(command.position!==undefined ? { position:command.position } : {}),
      ...(command.state!==undefined ? { state:command.state } : {}) };
  }

  async worksheetOutput(id:string,request:Fields,signal:AbortSignal,path?:string){
    const entry=this.get(id);
    if(entry.format!=='xlsx'||!Array.isArray(request.sheets)||!request.sheets.length||
       (path!==undefined&&extname(path).toLowerCase()!=='.xlsx'))throw new Error('请指定要导出的工作表和 XLSX 文件。');
    const sheets=request.sheets.map((row,index)=>{
      const item=record(row,'工作表');
      return {sourceId:string(item.sourceId,'来源工作簿 ID'),sourceRevision:item.sourceRevision,
        sheetId:string(item.sheetId,'来源工作表 ID'),name:string(item.name,'目标工作表名'),state:'visible',position:index+1};
    });
    if(new Set(sheets.map(s=>JSON.stringify([s.sourceId,s.sheetId]))).size!==sheets.length)
      throw new Error('请勿重复指定同一工作表。');
    signal.throwIfAborted();
    if(entry.revision!==request.revision)throw new Error('来源工作簿已更改，请重新预览。');
    const engine=await this.engine(entry);
    const blank=this.createXlsx?.()?.createBlankXlsx();
    if(!blank)throw new Error('工作簿引擎不可用。');
    const imports:Fields[]=[];
    for(const source of sheets){
      signal.throwIfAborted();
      const group=sheets.filter(other=>other.sourceId===source.sourceId);
      try{imports.push(await this.worksheetImport(entry,source,group))}
      catch(error){throw new Error(source.name+' · '+(error instanceof Error?error.message:String(error)))}
    }
    const {bytes,names}=await compileWorksheetOutput(engine,blank,imports,signal);
    signal.throwIfAborted();
    if(this.get(id).revision!==entry.revision||sheets.some(s=>this.get(s.sourceId).revision!==s.sourceRevision))
      throw new Error('来源工作簿已更改，请重新预览。');
    if(path!==undefined)this.files.atomicWriteNew(path,Buffer.from(bytes),0o644);
    return {sheets:names,size:bytes.byteLength};
  }

  async serialized(id: string): Promise<Buffer> {
    const entry = this.get(id);
    return Buffer.from(await (await this.engine(entry)).serialize(id, this.historyLength(entry) === 0));
  }

  private sourceVersions(entry: DocumentEntry, context: ToolContext): WordSourceVersions {
    const asset = entry.resourceId ? this.resources.get(entry.resourceId, this.tools.scope(context)) : undefined;
    const origin = entry.path ?? asset?.sourcePath;
    const source: WordSourceVersions['source'] = { kind: entry.path ? 'file' : 'resource',
      name: asset?.name ?? entry.name, ...(origin ? { path: origin } : {}),
      ...(asset ? { resourceId: asset.id } : {}), version: entry.version };
    let disk: WordSourceVersions['disk'] = { state: 'resource' };
    if (origin) {
      try {
        const current = this.files.readVersion(this.tools.path(context, origin));
        disk = current.state === 'available' ? { state: current.state, file: current.file } : { state: current.state };
      } catch { disk = { state: 'unreadable' } }
    }
    const previous = historyFormat(entry.format) && entry.path && this.files.readBackup(entry.path);
    return {
      source, disk, ...(previous && previous.state === 'available' ? { backup: previous.file } : {}),
      loadedVersion: entry.version, revision: entry.revision, dirty: entry.cursor !== entry.cleanCursor,
      conflict: Boolean(entry.path && (disk.state !== 'available' || disk.file.version !== entry.version)),
    };
  }

  private async compareWordFileVersion(entry: DocumentEntry, request: Fields, context: ToolContext) {
    if (entry.format !== 'docx' || !entry.path) throw new Error('此文档没有可比对的磁盘版本');
    if (request.versionSource !== undefined && request.versionSource !== 'disk' && request.versionSource !== 'backup')
      throw new Error('未知的本地版本来源');
    const backup = request.versionSource === 'backup';
    const path = this.tools.path(context, entry.path);
    const read = () => backup ? this.files.readBackup(path) : this.files.readVersion(path);
    const changed = backup ? '本地备份已变更，请重新选择' : '磁盘版本已再次变化，请重新比对';
    const { revision, version } = entry;
    if (request.revision !== undefined && request.revision !== revision) throw new Error('编辑器中的版本已变更，请重新比对');
    const disk = read();
    if (disk.state !== 'available') throw new Error(backup ? '当前文档没有可读取的本地备份' : '磁盘文件不可读取。可以保存当前文档的审阅副本。');
    if ((backup || request.version !== undefined) && request.version !== disk.file.version) throw new Error(changed);
    const engine = await this.engine(entry);
    const versionId = randomUUID();
    const source = {
      id: versionId, name: entry.name, bytes: disk.bytes, history: [], cursor: 0, cleanCursor: 0,
      password: entry.password ? this.credentials.get(entry.password) : undefined,
    };
    try {
      context.signal.throwIfAborted();
      await engine.open(source);
      const content = await engine.project(entry.id, {
        view: 'compare-docx', granularity: request.granularity,
        reference: () => engine.project(versionId, { view: 'compare-docx-source' }, context.signal),
      }, context.signal);
      const current = this.get(entry.id);
      if (current.revision !== revision || current.path !== entry.path || current.version !== version)
        throw new Error('编辑器中的版本已变更，请重新比对');
      const final = read();
      if (final.state !== 'available' || final.file.version !== disk.file.version)
        throw new Error(changed);
      return { document: this.view(entry),
        reference: { name: basename(entry.path), revision: 0, version: disk.file.version, modifiedAt: disk.file.modifiedAt }, content };
    } finally { engine.close(versionId) }
  }

  async savePresentationHandoff(id:string,target:string,request:Fields,context:ToolContext,signal:AbortSignal) {
    const source=this.get(id);
    const root=source.path;
    const zip=request.archive===true;
    if(!root||source.format!=='pptx'||source.revision!==request.revision||!Array.isArray(request.paths)||
      (zip&&!/\.zip$/i.test(target))||!basename(target))throw new Error('请重新确认打包位置、稿件和相对链接。');
    const engine=await this.engine(source);
    const paths=request.paths;
    const check=()=>{
      signal.throwIfAborted();
      const current=this.get(id);
      if(current.revision!==source.revision||current.path!==root||current.version!==source.version)throw new Error('演示文稿已变更。');
      if(this.files.existsSync(target))throw new Error('目标已存在，请另选名称。');
    };
    check();
    const files=new Map<string,Buffer>();
    let archive:Buffer|undefined;
    await engine.project(id,{view:'presentation-handoff',
      publish:(bytes:Uint8Array,relative:string[],pack:(entries:Map<string,Buffer>)=>Uint8Array)=>{
        if(paths.length!==relative.length||relative.some((name,i)=>name!==paths[i]))throw new Error('相对链接清单已变更。');
        const base=dirname(root);
        const folder=this.files.realpathSync(base);
        const names=new Set<string>();
        const add=(name:string,data:Buffer)=>{
          const key=name.normalize('NFC').toLowerCase();
          if(names.has(key))throw new Error('同名目标冲突：'+name);
          names.add(key);
          files.set(name,data);
        };
        add(basename(root),Buffer.from(bytes));
        let total=bytes.length;
        for(const name of relative){
          const input=this.tools.path(context,join(base,name),{mode:'read',followTargetSymlink:false});
          if(this.files.realpathSync(input)!==join(folder,name)||!this.files.statSync(input).isFile())
            throw new Error('相对链接不是本机普通文件：'+name);
          total+=this.files.statSync(input).size;
          if(total>512*1024*1024)throw new Error('当前打包总大小超过 512 MiB。');
          add(name,this.files.readFileSync(input));
        }
        if(zip)archive=Buffer.from(pack(files));
      },
    },signal);
    check();
    if(!files.size)throw new Error('无法编译演示文稿。');
    if(zip){
      if(!archive)throw new Error('无法生成压缩文件。');
      this.files.atomicWriteNew(target,archive);
    }else{
      this.files.mkdirSync(target,{mode:0o700});
      const created:string[]=[];
      const folders=new Set<string>([target]);
      try{
        for(const [name,data] of files){
          signal.throwIfAborted();
          let parent=target;
          for(const part of name.split('/').slice(0,-1)){
            parent=join(parent,part);
            if(!folders.has(parent)){this.files.mkdirSync(parent,{mode:0o700});folders.add(parent)}
          }
          const file=join(target,name);
          this.files.atomicWriteNew(file,data);
          created.push(file);
        }
      }catch(error){
        for(const file of created.reverse())try{this.files.unlinkSync(file)}catch{}
        for(const dir of [...folders].reverse())try{this.files.rmdirSync(dir)}catch{}
        throw error;
      }
    }
    return {path:target,items:files.size};
  }

  async savePresentationOutput(id: string, target: string, request: Fields, signal: AbortSignal) {
    const source = this.get(id);
    if (source.format !== 'pptx' || source.revision !== request.revision || target === source.path) {
      throw new Error('原稿已变更，请重新选择演示页面。');
    }
    const extension = extname(target).toLowerCase();
    let bytes: Buffer;
    if (extension === '.png' && request.slideId !== undefined) {
      if (typeof request.snapshot !== 'string' || typeof request.slideId !== 'string' || !request.slideId ||
          request.base64 !== undefined) throw new Error('请指定同一快照中的幻灯片。');
      const provider = await this.engine(source);
      const verify = this.sessions.guard(source, provider);
      const page = record(await provider.project(id, { view:'presentation-print-page',
        slideId:request.slideId, snapshot:request.snapshot, target:request.target }, signal));
      verify(this.get(id));
      if (page.slideId !== request.slideId || page.snapshot !== request.snapshot) {
        throw new Error('导出页与文稿快照不一致。');
      }
      bytes = Buffer.from(string(page.base64, '页面输出'), 'base64');
      if (versionOf(bytes) !== page.sha256 || bytes.subarray(0,8).toString('hex') !== '89504e470d0a1a0a')
        throw new Error('导出页校验失败。');
    } else if (extension === '.pptx' && Array.isArray(request.pictures)) {
      const engine = await this.engine(source);
      let result: Buffer | undefined;
      await engine.project(id,{ view:'presentation-assembly', pictures:request.pictures,pages:request.pages,
        publish:(value:Uint8Array)=>{ result=Buffer.from(value) } },signal);
      if (!result) throw new Error('无法生成图片演示文稿。');
      bytes=result;
    } else {
      bytes=Buffer.from(string(request.base64,'页面输出'),'base64');
      if (extension === '.pdf' && bytes.subarray(0,5).toString()==='%PDF-' && bytes.subarray(-64).includes('%%EOF')) {
        if (request.protection)bytes=await this.protectPrintedPdf(bytes,target,request.protection,signal);
      } else if (!(extension === '.webm' && bytes.subarray(0,4).toString('hex')==='1a45dfa3'
          && bytes.subarray(0,128).includes('webm') || extension === '.png' && bytes.subarray(0,8).toString('hex')==='89504e470d0a1a0a'
          || extension === '.jpg' && bytes.subarray(0,3).toString('hex')==='ffd8ff')) {
        throw new Error('页面内容与扩展名不匹配。');
      }
    }
    signal.throwIfAborted();
    const latest=this.get(id);
    if (latest.revision!==source.revision || latest.version!==source.version || latest.path!==source.path) {
      throw new Error('演示文稿已变化，请重新输出。');
    }
    if (request.byPresentation===true && ['.png','.jpg'].includes(extension)) this.files.mkdirSync(dirname(target),{recursive:true});
    const original=target.slice(0,-extension.length);
    let index=1;
    while (this.files.existsSync(target)) {
      signal.throwIfAborted();
      if (++index>10000) throw new Error('目录中重名文件过多，请另选输出目录。');
      target=original+' ('+index+')'+extension;
    }
    this.files.atomicWriteNew(target,bytes);
    return { path:target,name:basename(target),size:bytes.length,version:versionOf(bytes) };
  }

  replacePresentationFile(target:string, bytes:Buffer, overwriteVersion:unknown, validate:()=>void) {
    const result={path:target,name:basename(target),size:bytes.length,version:versionOf(bytes)};
    const inspect=()=>{
      validate();
      const stat=this.files.statSync(target);
      if (this.files.realpathSync(target)!==target || !stat.isFile() || stat.nlink!==1) throw new Error('请另选常规文件，不能替换链接或文件夹。');
      for (const doc of this.store.read().documents ?? []) {
        if (!doc.path) continue;
        if (doc.path===target) throw new Error('请先关闭目标文档，或使用其他文件名。');
        if (this.files.existsSync(doc.path)) {
          const other=this.files.statSync(doc.path);
          if (other.dev===stat.dev && other.ino===stat.ino) throw new Error('目标文档正在使用，请选择其他文件名。');
        }
      }
      const disk=this.files.readVersion(target);
      if (disk.state!=='available') throw new Error('无法读取目标文件，请重新选择。');
      if (overwriteVersion!==undefined && disk.file.version!==overwriteVersion)
        throw new Error('目标文件已更改，请重新确认。');
      return disk;
    };
    const disk=inspect();
    if (overwriteVersion===undefined) return {...result,existingVersion:disk.file.version};
    this.files.atomicWrite(target,bytes,disk.mode,()=>{inspect()});
    return {...result,existingVersion:undefined};
  }

  async exportWordPages(id:string,context:ToolContext,args:Fields,signal:AbortSignal){
    const caller=this.get(id);
    if(caller.format!=='docx'||!Array.isArray(args.inputs)||!args.inputs.length)throw new Error('请选择文档。');
    const inputs=args.inputs.map(input=>{
      const {path,revision,version,range}=record(input);
      const file=this.documentReadPath(context,path);
      if(extname(file).toLowerCase()!=='.docx')throw new Error('请选择 DOCX 文档。');
      return {file,revision,version:string(version,'文稿版本'),range:record(range)};
    });
    const verify=()=>{
      signal.throwIfAborted();
      if(typeof args.deadline==='number'&&Date.now()>=args.deadline)throw new Error('文档输出超时。');
      const live=this.get(id);
      for(const {file,version,revision} of inputs){
        const changed=revision===undefined
          ? this.documentReadPath(context,file)!==file || versionOf(this.files.readFileSync(file))!==version
          : live.path!==file || live.version!==version || live.revision!==revision;
        if(changed)throw new Error(basename(file)+' 已更改，请重新选择文稿。');
      }
    };
    const authorize=(path:string)=>this.tools.path(context,path,{mode:'write',followTargetSymlink:false});
    const folder=authorize(args.folder===undefined?dirname(inputs[0]!.file):string(args.folder,'输出文件夹'));
    const name=string(args.name,'新文稿名称');
    if(extname(name).toLowerCase()!=='.docx')throw new Error('请使用 DOCX 后缀。');
    verify();
    const additional:{name:string;bytes:Buffer}[]=[];
    const compile=async(source:typeof inputs[number],rest:typeof additional)=>{
      const compose=async(entry:{id:string;name:string;format:Format;version?:string},engine:DocumentEngine)=>{
        if(entry.format!=='docx'||entry.version!==source.version)throw new Error('文稿已更改，请重新选择。');
        let bytes:Buffer|undefined;
        await engine.project(entry.id,{view:'word-compose-pages',range:source.range,additional:rest,
          publish:(output:Uint8Array)=>{bytes=Buffer.from(output)}},signal);
        if(!bytes?.length)throw new Error('文档未生成。');
        return {name:entry.name,bytes};
      };
      if(source.revision===undefined)return this.withSavedDocument(source.file,signal,compose);
      const engine=await this.engine(caller);
      verify();
      return compose(this.get(id),engine);
    };
    for(const input of inputs.slice(1)){
      signal.throwIfAborted();
      additional.push(await compile(input,[]));
    }
    const {bytes}=await compile(inputs[0]!,additional);
    const {paths}=saveNewWordFiles(this.files,folder,[{name,bytes}],authorize,verify);
    return {path:paths[0]};
  }

  async exportWordRecipients(id:string,context:ToolContext,args:Fields,signal:AbortSignal) {
    const source=this.get(id);
    const verify=()=>{
      signal.throwIfAborted();
      const current=this.get(id);
      if(source.format!=='docx'||current.revision!==args.revision||current.version!==source.version||current.path!==source.path)
        throw new Error('文档已变化，请重新选择收件人。');
    };
    verify();
    const path=(name:string)=>this.tools.path(context,name,{mode:'write',followTargetSymlink:false});
    const folder=path(string(args.path,'输出文件夹'));
    const engine=await this.engine(source);
    const outputs:{name:string;bytes:Buffer}[]=[];
    const {rows,fillInAnswers,locale}=args;
    await engine.project(id,{view:'word-mail-merge-export',destination:'separate',rows,fillInAnswers,locale,
      emitDocument:(name:string,bytes:Buffer)=>{
        verify();
        if(extname(name).toLowerCase()!=='.docx')throw new Error('请选择 DOCX 邮件合并模板。');
        outputs.push({name,bytes});
      },
    },signal);
    if(!outputs.length)throw new Error('没有可以合并的收件人。');
    return saveNewWordFiles(this.files,folder,outputs,path,verify);
  }

  exportWordPdf(id:string,context:ToolContext,args:Fields,signal:AbortSignal) {
    const pending=this.printedWordFiles.get(id);
    if(!pending||pending.ticket!==args.ticket||args.base64!==undefined)
      throw new Error('请重新生成文稿的 PDF。');
    this.printedWordFiles.delete(id);
    const verify=()=>{
      signal.throwIfAborted();
      const current=this.get(id);
      if(current.format!=='docx'||current.revision!==args.revision||current.revision!==pending.revision||
        current.version!==pending.version||current.path!==pending.path)
        throw new Error('文稿已变更，请重新打开打印预览。');
    };
    const name=string(args.name,'PDF 文件名');
    if(!/^.{1,200}\.pdf$/iu.test(name)||/[\\/:\x00-\x1f\x7f*?"<>|]/u.test(name)||/[. ]\.pdf$/iu.test(name))
      throw new Error('无效的 PDF 文件名。');
    const path=(value:string)=>this.tools.path(context,value,{mode:'write',followTargetSymlink:false});
    return saveNewWordFiles(this.files,path(string(args.path,'保存路径')),[{name,bytes:pending.bytes}],path,verify);
  }

  async exportWordPictures(id:string,context:ToolContext,args:Fields,signal:AbortSignal) {
    const source=this.get(id);
    const verify=()=>{
      signal.throwIfAborted();
      const current=this.get(id);
      if(source.format!=='docx'||current.revision!==args.revision||current.version!==source.version||current.path!==source.path)
        throw new Error('文档已变化，请重新选择图片。');
    };
    const path=(name:string)=>this.tools.path(context,name,{mode:'write',followTargetSymlink:false});
    return saveWordPictures(this.files,path(string(args.path,'保存路径')),args,path,
      resource=>this.previewResource(id,resource,args.revision),verify);
  }

  async savePresentationPictures(id:string,target:string,request:Fields,signal:AbortSignal) {
    const source=this.get(id);
    const validate=()=>{
      signal.throwIfAborted();
      const current=this.get(id);
      if (source.format!=='pptx'||source.path===target||current.revision!==request.revision||
        current.path!==source.path||source.version!==current.version) throw new Error('演示文稿已变更，请重新选择图片。');
    };
    validate();
    const engine=await this.engine(source);
    const {picturePositions,format,names,prefix,start,interval}=request;
    const asset=record(await engine.project(id,{view:'presentation-export-pictures',picturePositions,format,names,prefix,start,interval},signal));
    const extension=extname(string(asset.filename,'图片名称')).toLowerCase();
    if (!/^\.(?:zip|png|jpe?g|webp|bmp|gif|svg|tiff?|wmf|emf)$/u.test(extension)||extname(target).toLowerCase()!==extension)
      throw new Error('文件名扩展名与图片格式不匹配。');
    const bytes=Buffer.from(string(asset.base64,'图片内容'),'base64');
    validate();
    if (this.files.existsSync(target)||request.overwriteVersion!==undefined)
      return this.replacePresentationFile(target,bytes,request.overwriteVersion,validate);
    this.files.atomicWriteNew(target,bytes);
    return {path:target,name:basename(target),size:bytes.length,version:versionOf(bytes)};
  }

  async copyPresentationFile(id:string,target:string,request:Fields,context:ToolContext,signal:AbortSignal) {
    const entry=this.get(id);
    if (entry.format!=='pptx'||entry.path===target||extname(target).toLowerCase()!=='.pptx')
      throw new Error('请选择独立的 .pptx 演示文稿路径。');
    // The initial entry was read synchronously above. After any asynchronous
    // work re-read the live session before creating or replacing the copy.
    const validate=(current?:DocumentEntry)=>{
      signal.throwIfAborted();
      current ??= this.get(id);
      if (current.revision!==request.revision||current.path!==entry.path||current.version!==entry.version)
        throw new Error('演示文稿已更改，请重新保存。');
    };
    validate(entry);
    const render=async (engine:DocumentEngine,sourceId:string,unchanged:boolean)=>{
      let converted:Buffer|undefined;
      const result=record(await engine.project(sourceId,{view:'presentation-save-copy',targetPath:target,
        publish:(bytes:Uint8Array)=>{ converted=Buffer.from(bytes) }},signal));
      if (result.converted===false) return Buffer.from(await engine.serialize(sourceId,unchanged));
      if (!converted) throw new Error('无法按目标类型编译演示文稿。');
      return converted;
    };
    let bytes:Buffer;
    if (request.template!==undefined) {
      const path=this.tools.path(context,request.template);
      if (!/\.(?:pptx|potx)$/iu.test(path)||path===target||this.files.existsSync(target))
        throw new Error('请选用本地 .potx 模板或 .pptx 演示文稿以及未使用的目标文件名。');
      bytes=await this.withSavedDocument(path,signal,async(source,engine)=>{
        if (source.format!=='pptx') throw new Error('所选模板不是演示文稿。');
        return render(engine,source.id,true);
      });
    } else {
      const engine=await this.engine(entry);
      bytes=await render(engine,id,this.historyLength(entry)===0);
    }
    validate();
    if (request.template===undefined && (request.overwriteVersion!==undefined || this.files.existsSync(target)))
      return this.replacePresentationFile(target,bytes,request.overwriteVersion,validate);
    this.files.atomicWriteNew(target,bytes,0o644);
    return {path:target,name:basename(target),size:bytes.length,version:versionOf(bytes)};
  }

  async savePresentationAssembly(id: string, target: string, request: Fields, context: ToolContext, signal: AbortSignal) {
    if (extname(target).toLowerCase() !== '.pptx' || this.get(id).format !== 'pptx'
      || !Array.isArray(request.sources) || !request.sources.length) throw new Error('请选择 PPTX 来源与输出路径。');
    const inputs = request.sources.map(item => {
      const source = record(item);
      const input = this.get(this.documentInScope(string(source.id,'演示文稿 ID'),context));
      if (input.format !== 'pptx' || input.revision !== source.revision || input.path === target) {
        throw new Error('请检查原稿的版本和副本路径。');
      }
      return { input, pages:source.pages };
    });
    const groups: unknown[] = [];
    for (const { input, pages } of inputs) {
      signal.throwIfAborted();
      const engine = await this.engine(input);
      await engine.project(input.id,{ view:'presentation-assembly',pages,publish:(value: unknown)=>groups.push(value) },signal);
    }
    if (groups.length !== inputs.length) throw new Error('无法取得所选页面。');
    const engine = await this.engine(inputs[0]!.input);
    let bytes: Buffer | undefined;
    await engine.project(inputs[0]!.input.id,{view:'presentation-assembly',groups,
      publish:(value: Uint8Array)=>{ bytes=Buffer.from(value) }},signal);
    signal.throwIfAborted();
    if (!bytes) throw new Error('无法生成演示文稿副本。');
    for (const { input } of inputs) {
      const current = this.get(input.id);
      if (current.revision !== input.revision || current.path !== input.path || current.version !== input.version) {
        throw new Error('原稿已修改，请重新选择页面。');
      }
    }
    this.files.atomicWriteNew(target,bytes);
    return {path:target,name:basename(target),size:bytes.length,version:versionOf(bytes)};
  }

  private async searchablePdfCopy(reader:PdfOutputReader,request:Fields,signal:AbortSignal) {
    const pages=request.pages;
    const languages=request.languages;
    const {provider,id,verify}=reader;
    if(!Array.isArray(pages) || !pages.length || pages.length>200 || new Set(pages).size!==pages.length
      || pages.some(page=>!Number.isSafeInteger(page)||page<1) || !Array.isArray(languages)
      || languages.length>1 || languages.some(value=>typeof value!=='string'||!value.trim())) {
      throw new Error('请选择有效的页码和本机识别语言。');
    }
    const security=record(await provider.project(id,{view:'security',policy:true},signal));
    if(security.encrypted || security.certification || security.legacyPageReorderOnly) {
      throw new Error('受保护的 PDF 不能批量改写。');
    }
    const proposals=request.proposals;
    if(!Array.isArray(proposals) || proposals.length!==pages.length
      || proposals.some((proposal,i)=>!proposal || proposal.pageNumber!==pages[i])) {
      throw new Error('请重新识别已选择的全部页面。');
    }
    verify();
    let bytes:Uint8Array|undefined;
    const result=record(await provider.project(id,{view:'ocr-layer-copy',proposals,languages,
      publish:(data:Uint8Array)=>{bytes=data}},signal));
    if(!bytes?.length)throw new Error('无法生成可搜索 PDF 副本。');
    verify();
    return {bytes,written:result.written};
  }

  async savePdfFinalization(id:string,target:string,request:Fields,signal:AbortSignal){
    const entry=this.get(id);
    if(entry.format!=='pdf'||extname(target).toLowerCase()!=='.pdf'||target===entry.path||
      request.replaceVersion!==undefined||request.confirmed!==true)
      throw new Error('请确认定稿策略，并为副本选择独立的 PDF 文件名。');
    const check=()=>{
      signal.throwIfAborted();
      const current=this.get(id);
      if(current.revision!==request.revision||current.version!==entry.version||current.path!==entry.path)
        throw new Error('PDF 已变更，请重新预检。');
      if(entry.path&&versionOf(this.files.readFileSync(entry.path))!==entry.version)
        throw new Error('磁盘 PDF 已变更，请重新预检。');
      if(this.files.existsSync(target))throw new Error('定稿副本已存在，请另选文件名。');
    };
    check();
    const {bytes,report}=await this.withPdfOutput(entry,'active',signal,async({provider,id,verify})=>{
      let bytes:Uint8Array|undefined;
      const report=record(await provider.project(id,{view:'finalized-copy',plan:request.plan,confirmed:true,
        publish:(value:Uint8Array)=>{bytes=value}},signal));
      verify();
      if(!bytes?.length||versionOf(Buffer.from(bytes))!==report.digest)throw new Error('无法核验定稿副本。');
      if(report.policy==='preserve-signatures'&&(entry.cleanCursor!==entry.cursor||entry.version!==report.digest))
        throw new Error('仅可按已保存的签名原件生成保留签名副本。');
      return {bytes,report};
    });
    check();
    this.files.atomicWriteNew(target,bytes,0o600,check);
    return {path:target,name:basename(target),size:bytes.length,version:report.digest,report};
  }

  private async compressedPdfCopy(reader:PdfOutputReader,request:Fields,signal:AbortSignal) {
    const {provider,id,verify}=reader;
    verify();
    let bytes:Uint8Array|undefined;
    const result=record(await provider.project(id,{view:'compressed-copy',quality:request.quality,
      inspect:request.inspect===true,publish:(data:Uint8Array)=>{bytes=data}},signal));
    verify();
    const compression=record(result.compression);
    if(request.inspect!==true&&(!bytes?.length||compression.after!==bytes.length))throw new Error('压缩副本长度不匹配。');
    return {bytes:bytes??new Uint8Array(),compression};
  }

  private async watermarkedPdfCopy(reader:PdfOutputReader,request:Fields,signal:AbortSignal) {
    const {provider,id,verify}=reader;
    verify();
    let bytes:Uint8Array|undefined;
    const result=record(await provider.project(id,{view:'watermark-copy',watermark:request.watermark,
      pages:request.pages,inspect:request.inspect===true,publish:(data:Uint8Array)=>{bytes=data}},signal));
    verify();
    if(!bytes?.length&&request.inspect!==true)throw new Error('无法生成水印副本。');
    return {bytes:bytes??new Uint8Array(),written:result.written,skipped:result.skipped};
  }

  async savePdfConversion(id:string, target:string, request:Fields, signal:AbortSignal) {
    const entry=this.get(id);
    const format=request.format;
    const watermark=request.copy==='pdf-watermark-copy',compress=request.copy==='pdf-compress-copy';
    if (entry.format!=='pdf' || (format!=='docx' && format!=='xlsx' && format!=='pptx' && format!=='pdf')
      || (format==='pdf' && (request.replaceVersion!==undefined || !watermark && !compress && request.copy!=='pdf-ocr-copy'))
      || (format!=='pdf' && request.copy!=='pdf-office-conversion')
      || extname(target).toLowerCase()!=='.'+format || target===entry.path) throw new Error('请选择匹配转换格式的独立输出文件。');
    let verifySource:(()=>void)|undefined;
    const current=()=>{
      signal.throwIfAborted();
      if(verifySource)verifySource();
      else if(this.get(id).revision!==request.revision) throw new Error('PDF 已修改，请刷新文件并重新选择页码。');
      if(watermark&&entry.path) {
        if(!(this.files.statSync(entry.path).mode & 0o222))throw new Error('源文件只读，未写入水印。');
        if(versionOf(this.files.readFileSync(entry.path))!==entry.version)throw new Error('磁盘 PDF 已变化，请重新选择水印。');
      }
      if(!this.files.existsSync(target)) return;
      const stat=this.files.statSync(target);
      if(!stat.isFile()) throw new Error('输出位置不是普通文件。');
      return {version:versionOf(this.files.readFileSync(target)),mode:stat.mode & 0o777};
    };
    const previous=current();
    if(request.inspect===true) {
      if(compress){
        const {compression}=await this.withPdfOutput(entry,'active',signal,reader=>this.compressedPdfCopy(reader,request,signal));
        return {path:target,version:previous?.version,compression};
      }
      if(!watermark)return {path:target,version:previous?.version};
      const {written,skipped}=await this.withPdfOutput(entry,'active',signal,reader=>this.watermarkedPdfCopy(reader,request,signal));
      return {path:target,version:previous?.version,written,skipped};
    }
    const check=()=>{
      const existing=current();
      if(existing?.version!==request.replaceVersion || (existing && !request.replaceVersion)) {
        throw new Error('输出文件已存在或已变更，请重新确认名称和覆盖策略。');
      }
      if(existing && this.store.read().documents?.some(d=>d.path===target && d.cursor!==d.cleanCursor)) {
        throw new Error('输出文件有未保存的编辑，请另选文件名。');
      }
    };
    check();
    const context=this.context(request,signal);
    const pages=Array.isArray(request.pages)?[...request.pages]:request.pages;
    let origin:Fields|undefined;
    const converted=compress
      ? await this.withPdfOutput(entry,'active',signal,reader=>this.compressedPdfCopy(reader,request,signal))
      :format==='pdf'
      ? watermark
        ? await this.withPdfOutput(entry,'active',signal,reader=>this.watermarkedPdfCopy(reader,request,signal))
        : await this.withPdfOutput(entry,'active',signal,reader=>this.searchablePdfCopy(reader,request,signal))
      : await this.withPdfOutput(entry,'active',signal,reader=>{
        verifySource=reader.verify;
        origin=reader.origin;
        return this.convertPdfOffice(entry,reader,format,pages,context,request.pdfCellMode,request.pdfLayout);
      },true);
    const {bytes}=converted;
    // Publish only after the output reader has rechecked the source AST.
    check();
    if(previous) this.files.atomicWrite(target,bytes,previous.mode,check);
    else this.files.atomicWriteNew(target,bytes,0o600,check);
    return {path:target,name:basename(target),size:bytes.length,version:versionOf(Buffer.from(bytes)),
      ...(origin?{pdfOutput:{id,origin,pages,format,path:target}}:{}),
      ...('skipped' in converted?{skipped:converted.skipped}:{}),
      ...('compression' in converted?{compression:converted.compression}:{}),
      ...('written' in converted?{written:converted.written}:{})};
  }

  async saveOfficeCopy(id: string, target: string, kind: 'word-backup' | 'word-reviewed' | 'word-conformance' | 'word-container' | 'word-compressed' | 'word-inspection' | 'xlsx-backup' | 'pptx-backup',
    request: Fields, signal: AbortSignal) {
    const entry = this.get(id);
    const format = kind === 'xlsx-backup' ? 'xlsx' : kind === 'pptx-backup' ? 'pptx' : 'docx';
    if (entry.format !== format || documentFormat(target) !== format
      || (format !== 'docx' && extname(target).toLowerCase() !== extname(entry.name).toLowerCase())) {
      throw new Error('副本须使用与原文件相同的 Office 封装类型');
    }
    if (entry.revision !== request.revision) throw new Error('当前文档已变更，请重新打开这项操作');
    let bytes: Buffer | undefined;
    if (kind === 'word-backup' || kind === 'xlsx-backup' || kind === 'pptx-backup') {
      if (!entry.path) throw new Error('此来源没有磁盘备份');
      if (kind === 'xlsx-backup' && target === entry.path) throw new Error('请选择独立的工作簿副本路径');
      if (kind === 'pptx-backup' && target === entry.path) throw new Error('请选择独立的演示文稿副本路径');
      const snapshot = this.files.readBackup(entry.path);
      if (snapshot.state !== 'available' || snapshot.file.version !== request.version) throw new Error('备份已变更，请刷新后选择');
      bytes = snapshot.bytes;
      if (kind === 'word-backup') await this.assertWordDestination(entry, target, signal, bytes);
    } else if(kind==='word-inspection'){
      if(target===entry.path || request.confirm!==true)throw new Error('请确认检查范围，另选新路径保存副本。');
      const engine=await this.assertWordDestination(entry,target,signal);
      await engine.project(id,{view:'word-inspection-copy',mode:request.mode,
        publish:(data:Uint8Array)=>{bytes=Buffer.from(data)}},signal);
      if(!bytes?.length)throw new Error('无法生成检查后的副本。');
    } else if(kind==='word-compressed'){
      const engine=await this.assertWordDestination(entry,target,signal);
      await engine.project(id,{view:'word-compression',pictures:request.pictures,whole:request.whole,discard:request.discard,
        publish:(data:Uint8Array)=>{bytes=Buffer.from(data)}},signal);
      if(!bytes?.length)throw new Error('无法生成压缩副本。');
    } else if(kind==='word-container'){
      const engine=await this.engine(entry);
      await engine.project(id,{view:'word-container',target:extname(target).toLowerCase(),
        publish:(data:Uint8Array)=>{bytes=Buffer.from(data)}},signal);
      if(!bytes?.length)throw new Error('无法生成所选格式的文稿。');
    } else if (kind === 'word-conformance') {
      // A schema conversion changes the namespace family, not the Word identity.
      const engine = await this.assertWordDestination(entry, target, signal);
      await engine.project(id, { view: 'word-conformance-conversion', target: request.conformance,
        publish: (converted: Uint8Array) => { bytes = Buffer.from(converted) } }, signal);
      if (!bytes) throw new Error('文档含有无法转换的兼容功能，请查看一致性转换报告。');
    } else {
      await this.assertWordDestination(entry, target, signal);
      bytes = await this.serialized(id);
    }
    signal.throwIfAborted();
    const current = this.get(id);
    if (current.revision !== entry.revision || current.version !== entry.version || current.path !== entry.path) {
      throw new Error('当前文档已变更，请重新打开这项操作');
    }
    this.files.atomicWriteNew(target, bytes);
    return { path: target, name: basename(target), size: bytes.length, version: versionOf(bytes) };
  }

  // A Save As confirmation applies only to the destination revision shown in
  // the picker. Ordinary saves and the document_save tool never opt into this.
  private async assertWordDestination(entry: DocumentEntry, path: string, signal?: AbortSignal, backup?: Buffer) {
    const engine = await this.engine(entry);
    // A replacement can displace a different package under a renamed file.
    // Inspect the prior ZIP in an isolated session. Never unlock a sealed
    // backup or serialize the snapshot just to choose its extension.
    let expected: unknown;
    if (backup && backup[0] === 0x50 && backup[1] === 0x4b) {
      const id = randomUUID();
      try {
        signal?.throwIfAborted();
        await engine.open({ id, name: entry.name, bytes: backup, history: [], cursor: 0, cleanCursor: 0 });
        expected = await engine.project(id, { view:'word-save-extension' }, signal);
      } finally { engine.close(id) }
    } else expected = await engine.project(entry.id, { view:'word-save-extension' }, signal);
    const extension = typeof expected === 'string' ? expected : extname(entry.name).toLowerCase();
    if (extname(path).toLowerCase() !== extension) throw new Error('请按文档实际类型另存为 ' + extension + ' 文件');
    return engine;
  }

  async wordSaveTarget(id: string, destination: string, context: ToolContext) {
    const entry = this.get(id);
    const path = this.tools.path(context, destination, {mode: 'write'});
    if (entry.format !== 'docx') throw new Error('请指定 DOCX 文件');
    await this.assertWordDestination(entry, path, context.signal);
    if (path === entry.path || !this.files.existsSync(path)) return null;
    if (entry.docxRecovery?.source === path) throw new Error('请另存到其他位置，保留原稿。');
    if (!this.files.lstatSync(path).isFile()) throw new Error('目标不是普通文件，请选择其他文件名。');
    const file = this.files.readVersion(path);
    if (file.state !== 'available') throw new Error('无法核对同名文件，请重试或选择其他名称。');
    return { path, version: file.file.version, revision: entry.revision };
  }

  async save(id: string, target?: string, context?: ToolContext, revision?: unknown, signal = context?.signal,
    replace?: { path: string; version: string; revision: number }): Promise<ReturnType<Documents['view']>> {
    const entry = this.get(id);
    if (entry.format === 'xlsx') {
      // Admit every save before waiting so closing the last view drains the
      // whole queue. Only saves compete for the binding's single receipt.
      const previous = this.workbookSaves.get(id);
      const execute = async () => {
        if (previous) await previous;
        const live = this.get(id);
        if (live.revision !== entry.revision || live.path !== entry.path ||
            (revision !== undefined && revision !== live.revision))
          throw Object.assign(new Error('当前文档已变更，请重新保存'), { code: 'XLSX_STALE_REVISION' });
        return this.saveInSession(id, target, context, signal, replace, revision);
      };
      // An explicit revision owns its place in the editing history. A caller
      // without one can lose an optimistic compilation to a newer author edit.
      const result = revision === undefined ? this.sessions.snapshot(id, execute) : this.sessions.run(id, execute);
      const release = () => { if (this.workbookSaves.get(id) === tail) this.workbookSaves.delete(id) };
      const tail = result.then(release, release);
      this.workbookSaves.set(id, tail);
      return result;
    }
    const execute = () => this.saveInSession(id, target, context, signal, replace, revision);
    // An explicit revision has a place in the edit queue. An implicit save
    // must let later commands run while the compiler holds an older snapshot.
    // Revalidate that snapshot and its publication token just before writing.
    return entry.format === 'pdf' || revision === undefined
      ? this.sessions.snapshot(id,execute) : this.sessions.run(id,execute);
  }
  private async saveInSession(id: string, target?: string, context?: ToolContext, signal = context?.signal,
    replace?: { path: string; version: string; revision: number }, revision?: unknown): Promise<ReturnType<Documents['view']>> {
    const entry = this.get(id);
    if (entry.format === 'pdf' && revision !== undefined && revision !== entry.revision) throw new Error('当前文档版本已变化，请重新读取');
    if (entry.format === 'docx') {
      signal?.throwIfAborted();
      if (revision !== undefined && revision !== entry.revision) throw docxRevisionConflict(revision, entry.revision);
    } else if (entry.format === 'pptx' && revision !== undefined && revision !== entry.revision) {
      throw new Error('当前文档版本已变化，请重新读取');
    }
    const destination = target ?? entry.path;
    if (!destination) throw new Error('请为资源副本选择保存路径');
    const resolvePath = () => context ? this.tools.path(context, destination, { mode: 'write' }) : destination;
    const path = resolvePath();
    if (replace && (!context || entry.format !== 'docx' || path === entry.path
      || replace.path !== path || replace.revision !== entry.revision || !replace.version)) {
      throw new Error('原稿或另存位置已变更，请重新确认。');
    }
    const extension = entry.format === 'pdf' ? '.pdf' : extname(entry.name).toLowerCase();
    if (entry.format !== 'docx' && path !== entry.path && extname(path).toLowerCase() !== extension)
      throw new Error('另存路径须使用相同格式');
    const engine = entry.format === 'docx' && (path !== entry.path || entry.cursor !== entry.cleanCursor)
      ? await this.assertWordDestination(entry, path, signal) : await this.engine(entry);
    const saveId = randomUUID();
    try {
      return await this.publishDocument(entry, engine, saveId, path, resolvePath, signal, replace);
    } finally {
      // Compilation can succeed before a disk conflict, cancellation or rejected rename.
      // Only the publication that acquired this receipt can release it.
      engine.discardSave(id, saveId);
    }
  }
  private async publishDocument(entry: DocumentEntry, engine: DocumentEngine, saveId: string, path: string,
    resolvePath: () => string, signal?: AbortSignal, replace?: { path: string; version: string; revision: number }): Promise<ReturnType<Documents['view']>> {
    const { id } = entry;
    const binding = this.engines.get(id);
    const optimistic=binding && (entry.format==='docx' || entry.format==='pptx');
    let acquired=false;
    const assertSaveRevision = () => {
      if (entry.format !== 'pdf') signal?.throwIfAborted();
      const latest = this.get(id);
      if ((optimistic && acquired && this.writing.get(binding)!==saveId) ||
          this.engines.get(id) !== binding || latest.revision !== entry.revision || latest.path !== entry.path || latest.version !== entry.version
        || this.engines.get(id)?.provider !== engine || this.formatEngine(entry.format) !== engine) {
        throw new Error('当前文档已变更，请重新保存');
      }
    };
    assertSaveRevision();
    const externalChange = () => {
      const error = new Error('磁盘文件已外部修改，请选择另存或重新打开');
      const code = entry.format === 'docx' ? wordSaveConflictCode : entry.format === 'xlsx' ? xlsxSaveConflictCode
        : entry.format === 'pptx' ? pptxSaveConflictCode : entry.format === 'pdf' ? pdfSaveConflictCode : undefined;
      return code ? Object.assign(error, { code }) : error;
    };
    // The target and the editing session have already passed permission,
    // extension and revision checks. Avoid compiling an occupied Save As
    // target. Keep the post-serialize check and exclusive create for races.
    if (entry.format === 'pptx' && entry.mode === 'edit' && path !== entry.path && this.files.existsSync(path)) {
      throw new Error('另存目标已存在');
    }
    if (entry.format === 'pptx' && path === entry.path) {
      engine.editable(id);
      // A clean PPTX can still have a long edit history. Saving it in place
      // only verifies the existing saved revision and the actual disk bytes.
      if (entry.cleanCursor === entry.cursor) {
        const disk = this.files.readVersion(path);
        if (disk.state !== 'available' || disk.file.version !== entry.version) throw externalChange();
        assertSaveRevision();
        return this.view(entry);
      }
    }
    // A clean DOCX needs only the external-version guard below. In particular,
    // repeating Save must not trigger a package compile or create a backup.
    const unchanged = entry.format === 'docx' && entry.path === path && entry.cursor === entry.cleanCursor;
    if (!unchanged && entry.format === 'docx' && entry.docxRecovery?.source === path) {
      throw Object.assign(new Error('文档含有损坏的导入部件，已保留原始内容。请另存副本，原件不会被覆盖。'), {
        code:'docx-recovery-copy-required', action:'save-as', parts:entry.docxRecovery.parts,
      });
    }
    const relocated = entry.format==='xlsx' && entry.path && dirname(entry.path)!==dirname(path)
      ? await engine.project(id,{view:'workbook-relocation',destination:path,history:this.history(entry)}) as RelocatedWorkbook|undefined
      : undefined;
    if (relocated!==undefined && (!(relocated?.bytes instanceof Uint8Array) || entry.protectedHistory ||
        relocated.baseline!==undefined && !(relocated.baseline instanceof Uint8Array) ||
        !Array.isArray(relocated.history) || relocated.history.length!==this.historyLength(entry)))
      throw new Error('工作簿另存结果无效');
    const session = this.engines.get(id)!;
    const publication = this.pdfPublications.get(session);
    const snapshotHistory = entry.format==='pdf' ? this.history(entry).slice(0,entry.cursor) : undefined;
    if (optimistic && !unchanged) {
      this.writing.set(binding,saveId);
      acquired=true;
    }
    const output = unchanged ? undefined : relocated?.bytes ?? await engine.serialize(id, this.historyLength(entry) === 0, {
      saveId, newFile: path !== entry.path && !replace, ...(entry.format!=='pdf' && {signal}),
    });
    const bytes = output && Buffer.from(output);
    const latest = this.get(id);
    if (snapshotHistory && (this.engines.get(id)!==session || this.pdfPublications.get(session)!==publication)) {
      throw new Error('当前文档已变更，请重新保存');
    }
    // A later append leaves the serialized prefix valid. Replacing the source,
    // switching engines, undoing the prefix or publishing another save does not.
    if (snapshotHistory && latest.revision!==entry.revision) {
      if (latest.cursor<=entry.cursor || historyNode(latest,entry.cursor)!==historyNode(entry) || latest.version!==entry.version || latest.path!==entry.path
        || latest.mode!==entry.mode || !latest.recoveryBase || this.formatEngine(entry.format)!==engine
        || !isDeepStrictEqual(snapshotHistory,this.history(latest).slice(0,entry.cursor))) {
        throw new Error('当前文档已变更，请重新保存');
      }
    } else assertSaveRevision();
    for (const companion of entry.pdfXrefCompanions ?? []) {
      if (dirname(path) !== dirname(companion.path)) {
        throw new Error('此 PDF 需要配套交叉引用文件，请保存到所选文件所在的目录。');
      }
      this.checkPdfCompanion(companion);
    }
    const found = this.files.existsSync(path);
    const current = historyFormat(entry.format) && (path === entry.path || replace) ? this.files.readVersion(path) : undefined;
    const checkReplacement = () => {
      if (!replace) return;
      if (!this.files.existsSync(path) || !this.files.lstatSync(path).isFile()
        || current?.state !== 'available' || current.file.version !== replace.version) {
        throw new Error('同名文件已变更，未替换。请重新确认。');
      }
      if (this.store.read().documents?.some(peer => peer.id !== id && peer.path === path &&
        (peer.cursor !== peer.cleanCursor || peer.pending))) throw new Error('同名文档有未保存的修改，请先保存或关闭它。');
    };
    checkReplacement();
    if (path === entry.path) {
      const matches = current ? current.state === 'available' && current.file.version === entry.version
        : found && versionOf(this.files.readFileSync(path)) === entry.version;
      if (!matches) throw externalChange();
    }
    if (!bytes || current && !replace && entry.cleanCursor === entry.cursor) return this.view(entry);
    if (path !== entry.path && found && !replace) throw new Error('另存目标已存在');
    const hash = versionOf(bytes);
    const wordBackup = current?.state === 'available' && current.file.version !== hash
      ? this.files.stageBackup(current.bytes) : undefined;
    const pending = { hash, path, saveId, revision: entry.revision, node: historyNode(entry), cursor: entry.cursor, ...(wordBackup ? { wordBackup } : {}) };
    try {
      if (wordBackup) {
        const latest = this.files.readVersion(path);
        if (latest.state !== 'available' || latest.file.version !== (replace?.version ?? entry.version)) throw externalChange();
      }
      if (entry.format === 'pdf') this.update(id, latest.revision, item => { item.pending = pending });
    }
    catch (error) {
      if (wordBackup) this.files.settleBackup(path, wordBackup, false);
      throw error;
    }
    const guard = entry.format === 'pdf' ? undefined : (staging: string, identity: {dev: number; ino: number}) => {
      signal?.throwIfAborted();
      const receipt = this.files.verifyStaging(staging, identity, path, hash, entry.format);
      assertSaveRevision();
      if (resolvePath() !== path) throw externalChange();
      if (path === entry.path || replace) {
        checkReplacement();
        const disk = this.files.readVersion(path);
        if (disk.state !== 'available' || disk.file.version !== (replace?.version ?? entry.version)) throw externalChange();
      }
      this.store.write(next => {
        const item = next.documents!.find(candidate => candidate.id === id);
        if (!item || item.pending || item.revision !== entry.revision || item.path !== entry.path ||
            item.version !== entry.version || item.cursor !== pending.cursor || historyNode(item) !== pending.node)
          throw externalChange();
        item.pending = { ...pending, staging: receipt };
      });
    };
    try {
      if (path === entry.path || replace) {
        const mode = current?.state === 'available' ? current.mode : this.files.statSync(path).mode & 0o777;
        if (entry.format === 'pdf') {
          // Another application can replace the source while the staged PDF
          // is being written. Recheck after fsync, immediately before rename.
          this.files.atomicWrite(path, bytes, mode, () => {
            if (!this.files.existsSync(path) || versionOf(this.files.readFileSync(path)) !== entry.version)
              throw externalChange();
            for (const companion of entry.pdfXrefCompanions ?? []) this.checkPdfCompanion(companion);
          });
        } else this.files.atomicWrite(path, bytes, mode, guard);
      } else this.files.atomicWriteNew(path, bytes, 0o644, guard);
    } catch (error) {
      const settled = this.get(id);
      // A failure before verification leaves no pending record to settle.
      if (wordBackup && settled.version!==hash) this.files.settleBackup(path, wordBackup, false);
      if (entry.format==='docx' && settled.path === path && settled.version === hash && settled.cleanCursor === entry.cursor)
        engine.saved(id, bytes, saveId);
      if (entry.format !== 'pptx' || path !== entry.path || hash === entry.version ||
          settled.version !== hash || settled.path !== path || settled.cleanCursor !== entry.cursor ||
          settled.cursor !== entry.cursor || this.engines.get(id)?.provider !== engine) throw error;
      engine.saved(id, bytes, saveId);
      return this.view(settled);
    }
    const result = this.get(id,relocated);
    if (result.path !== path || result.version !== hash || result.cleanCursor !== pending.cursor
      || historyNode(result, result.cleanCursor) !== pending.node || this.engines.get(id) !== binding
      || this.formatEngine(entry.format) !== engine) throw externalChange();
    // Acknowledge the compiled cursor before a queued edit can advance the live AST.
    // XLSX saved to a new path reopens from the persisted cursor on the next access.
    if (entry.format==='pdf') {
      this.pdfPublications.set(session,{});
      engine.saved(id, bytes, saveId);
      // Refresh the inode used for diagnostics after our own atomic rename.
      // Publication has already succeeded even if the target moves again.
      try { this.sourceStamps.set(id,this.sourceStamp(path)) }
      catch { this.sourceStamps.delete(id) }
    } else if (entry.format !== 'xlsx' || result.path === entry.path) engine.saved(id, bytes, saveId);
    return this.view(result);
  }
  async saveProtectedOfficeCopy(id: string, target: string, password: string, revision: unknown, signal: AbortSignal) {
    const entry = this.get(id);
    if (documentFormat(target) !== entry.format
      || !/\.(?:docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(target)
      || (entry.format !== 'docx' && extname(target).toLowerCase() !== extname(entry.name).toLowerCase()))
      throw new Error('受保护副本须使用与原文件相同的 Office 封装类型');
    if (revision !== undefined && revision !== entry.revision) throw new Error('原文档已变更，请重新打开保护设置');
    if (!password || password.length > 255) throw new Error('打开密码长度须为 1 至 255 个字符');
    if (this.files.existsSync(target)) throw new Error('目标文件已存在，请选择另一个名称');
    if (entry.format === 'docx') signal.throwIfAborted();
    const engine = entry.format === 'docx' ? await this.assertWordDestination(entry, target, signal) : await this.engine(entry);
    const bytes = await engine.serialize(id, false, { password });
    signal.throwIfAborted();
    const current = this.get(id);
    if (current.revision !== entry.revision || current.version !== entry.version || current.path !== entry.path) {
      throw new Error('原文档已变更，请重新打开保护设置');
    }
    if (entry.path && (!this.files.existsSync(entry.path) || versionOf(this.files.readFileSync(entry.path)) !== entry.version)) {
      throw new Error('磁盘上的原文档已变更，请重新打开后保存受保护副本');
    }
    this.files.atomicWriteNew(target, bytes);
    return { path: target, name: basename(target), size: bytes.length };
  }
  private pdfSigningEngine(): PdfSigningEngine {
    const signer = this.signer?.();
    if (!signer) throw new Error('PDF 签名引擎不可用');
    return signer;
  }

  private signingDocument(id: string, revision: unknown): DocumentEntry {
    const entry = this.get(id);
    if (entry.format !== 'pdf' || entry.revision !== revision) throw new Error('文档已变更，请重新打开 PDF 签名');
    return entry;
  }

  async pdfSigningTargets(id: string, revision: unknown, signal: AbortSignal) {
    this.signingDocument(id, revision);
    const bytes = await this.serialized(id);
    const targets = await this.pdfSigningEngine().pdfSigningTargets(bytes, signal);
    const entry=this.signingDocument(id, revision);
    signal.throwIfAborted();
    return {...targets,source:{revision:entry.revision,dirty:entry.cursor!==entry.cleanCursor,
      sha256:versionOf(Buffer.from(bytes)),size:bytes.byteLength}};
  }

  private async pdfSigningSource(id:string,args:Fields,signal:AbortSignal) {
    const bytes=await this.serialized(id);
    this.signingDocument(id,args.revision);
    signal.throwIfAborted();
    if (args.sourceSha256!==undefined && args.sourceSha256!==versionOf(Buffer.from(bytes)))
      throw new Error('当前 PDF 与确认时的待签内容不同，请重新选择签名域。');
    return bytes;
  }

  async importPdfSigningCertificate(args: Fields, context: ToolContext) {
    const path = this.tools.path(context, args.path);
    const info = this.files.statSync(path);
    const maxBytes = 16 * 1024 * 1024;
    if (!info.isFile() || info.size < 1 || info.size > maxBytes) throw new Error('请选择 16 MiB 以内的 PKCS #12 文件');
    const pfx = this.files.readFileSync(path);
    try {
      if (pfx.length > maxBytes) throw new Error('PKCS #12 文件大小已变更');
      return await this.certificates.import(this.pdfSigningEngine(), pfx, pdfSigningPassword(args.password), context.signal);
    } finally { pfx.fill(0) }
  }

  async signPdf(id: string, args: Fields, context: ToolContext) {
    const current = this.signingDocument(id, args.revision);
    const target = this.tools.path(context, args.path);
    if (extname(target).toLowerCase() !== '.pdf') throw new Error('请使用 .pdf 扩展名保存签名副本');
    if (this.files.existsSync(target)) throw new Error('签名副本目标已存在，请选择另一个文件名');
    const identity = string(args.certificate, '签名证书');
    const password = pdfSigningPassword(args.password);
    const kind = args.kind;
    if (kind !== 'approval' && kind !== 'certification') throw new Error('请选择有效的 PDF 签名类型');
    const permission = args.permission;
    if (kind === 'certification' ? permission !== 1 && permission !== 2 && permission !== 3 : permission !== undefined) {
      throw new Error('请选择有效的 PDF 认证权限');
    }
    const reason = typeof args.reason === 'string' && !args.reason.trim() ? undefined : optionalString(args.reason, '签名原因');
    if (reason && reason.length > 240) throw new Error('签名原因最多 240 个字符');
    const timestampAuthority = optionalString(args.timestampAuthority, '时间戳服务地址');
    const approvedSignaturePolicy = optionalString(args.approvedSignaturePolicy, '已确认的 PDF 签名策略');
    const signatureCommitment = optionalString(args.signatureCommitment, 'PDF 签名承诺类型');
    const staticDocumentCheck = args.staticDocumentCheck;
    if (staticDocumentCheck !== undefined && typeof staticDocumentCheck !== 'boolean') throw new Error('PDF/SigQ 文档检查选项必须为布尔值');
    const fieldId = string(args.field, '签名域');
    const bytes = await this.pdfSigningSource(id,args,context.signal);
    const { pfx, fingerprint, credential } = this.certificates.open(identity);
    const plan: PdfSigningRequest = { fieldId, fingerprint, kind, ...(permission === 1 || permission === 2 || permission === 3 ? { permission } : {}),
      ...(reason ? { reason } : {}), ...(timestampAuthority ? { timestampAuthority } : {}),
      ...(staticDocumentCheck ? { staticDocumentCheck } : {}),
      ...(approvedSignaturePolicy ? { approvedSignaturePolicy } : {}), ...(signatureCommitment ? { signatureCommitment } : {}) };
    let signed: Uint8Array;
    try {
      signed = await this.pdfSigningEngine().signPdf(bytes, pfx, password, plan, context.signal);
    } finally { pfx.fill(0) }
    context.signal.throwIfAborted();
    this.signingDocument(id, args.revision);
    this.certificates.confirm(identity, credential);
    if (current.path && (!this.files.existsSync(current.path) || versionOf(this.files.readFileSync(current.path)) !== current.version)) {
      throw new Error('原 PDF 在磁盘上已变更，请重新打开后签署');
    }
    if (signed.length <= bytes.length || !Buffer.from(signed.subarray(0, bytes.length)).equals(bytes)) {
      throw new Error('签名引擎未保留 PDF 的原始修订');
    }
    try { this.files.atomicWriteNew(target, signed) }
    catch (error) {
      if (error instanceof Error && 'code' in error && error.code === 'EEXIST')
        throw new Error('签名副本目标已存在，请选择另一个文件名');
      throw error;
    }
    return { path: target, name: basename(target), size: signed.length };
  }

  async timestampPdf(id: string, args: Fields, context: ToolContext) {
    const current = this.signingDocument(id, args.revision);
    const target = this.tools.path(context, args.path);
    if (extname(target).toLowerCase() !== '.pdf') throw new Error('请使用 .pdf 扩展名保存带文档时间戳的副本');
    if (this.files.existsSync(target)) throw new Error('目标已存在，请选择另一个文件名');
    const authority = string(args.timestampAuthority, '时间戳服务地址');
    const bytes = await this.pdfSigningSource(id,args,context.signal);
    const stamped = await this.pdfSigningEngine().appendPdfDocumentTimestamp(bytes, authority, context.signal);
    context.signal.throwIfAborted();
    this.signingDocument(id, args.revision);
    if (current.path && (!this.files.existsSync(current.path) || versionOf(this.files.readFileSync(current.path)) !== current.version)) {
      throw new Error('原 PDF 在磁盘上已变更，请重新打开后添加文档时间戳');
    }
    if (stamped.length <= bytes.length || !Buffer.from(stamped.subarray(0, bytes.length)).equals(bytes)) {
      throw new Error('时间戳修订未保留 PDF 的原始字节');
    }
    this.files.atomicWriteNew(target, stamped);
    return { path: target, name: basename(target), size: stamped.length };
  }

  private pdfCopyPolicy(args: Fields, context: ToolContext): PdfProtectionSettings {
    if(args.method==='remove-password'){
      if(['permissions','encryptMetadata','userPassword','ownerPassword','recipients'].some(key=>args[key]!==undefined))
        throw new Error('移除密码保护时请勿同时设置新密码、证书或权限。');
      return {method:'remove-password',currentPassword:documentPassword(args.currentPassword)};
    }
    const permissions = args.permissions;
    if (!Array.isArray(permissions) || permissions.length > pdfAccessPermissions.length
      || permissions.some(value => !pdfAccessPermissions.includes(value)) || typeof args.encryptMetadata !== 'boolean') {
      throw new Error('PDF 保护设置无效');
    }
    const base = {
      currentPassword: args.currentPassword === undefined ? undefined : documentPassword(args.currentPassword),
      permissions: permissions as PdfAccessPermission[], encryptMetadata: args.encryptMetadata,
    };
    if (args.method === 'certificate') {
      if (!Array.isArray(args.recipients) || !args.recipients.length || args.recipients.length > 32)
        throw new Error('请选择 1 至 32 个收件人证书。');
      return { ...base, method:'certificate',
        certificates:args.recipients.map(path => this.pdfCertificateFile(path, context, /\.(?:cer|crt|der|pem)$/iu, 512 * 1024)) };
    } else if (args.method === undefined || args.method === 'password') {
      return { ...base, userPassword:documentPassword(args.userPassword), ownerPassword:documentPassword(args.ownerPassword) };
    } else throw new Error('PDF 保护方式无效');
  }

  async protectPdf(id: string, args: Fields, context: ToolContext) {
    const initial = this.get(id);
    if (initial.format !== 'pdf' || initial.revision !== args.revision) throw new Error('PDF 已变更，请重新打开保护设置');
    const target = this.tools.path(context, args.path);
    if (extname(target).toLowerCase() !== '.pdf') throw new Error('请使用 .pdf 扩展名保存副本');
    if (this.files.existsSync(target)) throw new Error('目标文件已存在，请选择另一个名称');
    const protector = this.protector?.();
    if (!protector) throw new Error('PDF 保护引擎不可用');
    const settings=this.pdfCopyPolicy(args,context);
    await this.engine(initial);
    context.signal.throwIfAborted();
    const protectedCopy = await protector.protectPdf(id, settings);
    context.signal.throwIfAborted();
    const latest = this.get(id);
    if (latest.revision !== initial.revision || latest.version !== initial.version || latest.path !== initial.path
      || initial.path && (!this.files.existsSync(initial.path) || versionOf(this.files.readFileSync(initial.path)) !== initial.version)) {
      throw new Error('原 PDF 已变更，请重新打开后另存副本');
    }
    try { this.files.atomicWriteNew(target, protectedCopy) }
    catch (error) {
      if (error instanceof Error && 'code' in error && error.code === 'EEXIST')
        throw new Error('目标文件已存在，请选择另一个名称');
      throw error;
    }
    return { path: target, name: basename(target), size: protectedCopy.length };
  }

  private async publishPdfRevision<T>(entry:DocumentEntry,request:{revision:unknown;signal:AbortSignal;checkScope:()=>void}|undefined,
    publish:(bytes:Buffer)=>T) {
    if(entry.pdfXrefCompanions?.length)throw new Error('此 PDF 需要配套交叉引用文件，请在该文件所在目录保存。');
    request?.signal.throwIfAborted();
    if(request?.revision!==undefined&&entry.revision!==request.revision)
      throw new Error('PDF 版本已更改，请确认当前文档后重新下载。');
    const provider=await this.engine(entry);
    const verify=this.sessions.guard(entry,provider);
    verify(this.get(entry.id));
    const bytes=Buffer.from(await provider.serialize(entry.id,this.historyLength(entry)===0));
    // Keep the binding check and publication together, including when the destination is a new file.
    request?.signal.throwIfAborted();
    request?.checkScope();
    verify(this.get(entry.id));
    return publish(bytes);
  }

  async savePdfRevision(id:string,target:string,request:{revision:unknown;signal:AbortSignal;checkScope:()=>void}){
    const source=this.get(id);
    if(source.format!=='pdf'||extname(target).toLowerCase()!=='.pdf'||target===source.path)
      throw new Error('请为 PDF 副本选择另一条 .pdf 路径。');
    if(source.revision!==request.revision)throw new Error('PDF 已修改，请重新选择要保存的修订。');
    if(this.files.existsSync(target))throw new Error('另存目标已存在，请更换文件名。');
    return this.publishPdfRevision(source,request,bytes=>{
      this.files.atomicWriteNew(target,bytes);
      return {name:basename(target),path:target,size:bytes.length,revision:source.revision};
    });
  }

  async download(id: string, context?: ToolContext,
    request?: {revision:unknown;signal:AbortSignal;checkScope:()=>void}): Promise<ReturnType<Resources['describe']>> {
    const entry = this.get(id);
    const publish=(bytes:Buffer)=>{
      const asset = this.resources.create(entry.name, bytes,
        context ? this.tools.scope(context) : { workspaceId: entry.workspaceId, sessionId: entry.sessionId });
      return this.resources.describe(asset.id);
    };
    if (entry.format==='pdf')return this.publishPdfRevision(entry,request,publish);
    return publish(await this.serialized(id));
  }
  // A clean tab close may shed the parsed tree, never the persistent record.
  // The next preview rebuilds the same id through engine() and refreshSource().
  releasePptxEditor(id: string, client: unknown, revision: unknown): { released: boolean } {
    const binding = this.engines.get(id);
    const release = () => this.releaseIdlePresentation(id, revision, binding);
    if (!this.presentationEditors.detach(id, client, () => { release() })) return { released: false };
    return release();
  }

  private releaseIdlePresentation(id: string, revision: unknown, binding: Binding | undefined) {
    const state = this.store.read();
    const entry = state.documents?.find(doc => doc.id === id);
    const live = this.engines.get(id);
    if (!entry?.shared || entry.format !== 'pptx'
      || !entry.liveSource || !entry.path || entry.revision !== revision || entry.pending
      || entry.cursor !== entry.cleanCursor || entry.history.length || entry.protectedHistory
      || entry.password || entry.modifyPasswordCredential || entry.recoveryBase || this.pptxRequests.has(id)
      || !live || live !== binding || live.provider !== this.formatEngine('pptx') || hasPresentationReferences(state, id)) {
      return { released: false };
    }
    // The file could have changed or disappeared while a writer was active.
    // An unverified source must stay resident, including on an I/O failure.
    try {
      if (versionOf(this.files.readFileSync(entry.path)) !== entry.version) return { released: false };
    } catch { return { released: false } }
    live.provider.close(id);
    this.engines.delete(id);
    this.originals.delete(id);
    this.sourceStamps.delete(id);
    this.presentationEditors.forget(id);
    return { released: true };
  }

  async discard(id: string, revision?: unknown): Promise<{ closed: boolean }> {
    if (this.get(id).format === 'xlsx' || this.get(id).format === 'pdf')
      return this.sessions.closeDocument(id, () => this.discardInSession(id, revision));
    return this.sessions.run(id, () => this.discardInSession(id, revision));
  }
  private async discardInSession(id: string, revision?: unknown): Promise<{ closed: boolean }> {
    const entry = this.get(id);
    if (revision !== undefined && revision !== entry.revision) throw new Error('文档已被另一个操作修改');
    await this.closeLive(id);
    this.forgetLive(id);
    this.originals.delete(id);
    this.pptxRequests.delete(id);
    this.presentationEditors.forget(id);
    this.sourceStamps.delete(id);
    this.workbookRequests.discard(id);
    const modifyPasswordCredential = this.store.write(next => {
      const current = next.documents?.find(item => item.id === id);
      if (!current || current.revision !== entry.revision) throw new Error('文档已被另一个操作修改');
      const credential = current.modifyPasswordCredential;
      next.documents = (next.documents ?? []).filter(item => item.id !== id);
      return credential;
    });
    this.releaseBase(entry.recoveryBase);
    this.presence.close(id);
    for (const companion of entry.pdfXrefCompanions ?? []) this.files.unlinkSync(join(this.folder, companion.id));
    if (entry.password) this.credentials.remove(entry.password);
    if (modifyPasswordCredential) this.credentials.remove(modifyPasswordCredential);
    if (entry.protectedHistory) this.credentials.remove(entry.protectedHistory.credential);
    this.sessions.forget(id);
    return { closed: true };
  }
  async close(): Promise<void> {
    await this.sessions.drain();
    for (const id of this.engines.keys()) await this.closeLive(id);
    this.engines.clear();
    this.docxRequests.clear();
    this.originals.clear();
    this.presentationEditors.clear();
    this.sourceStamps.clear();
    this.workbookRequests.clear();
  }
  private async closeLive(id: string): Promise<void> {
    this.docxRequests.delete(id);
    const record = this.engines.get(id);
    if (!record) return;
    await record.ready.catch(() => undefined);
    record.pdfAccess?.close();
    if (record.provider === this.formatEngine(record.format)) record.provider.close(id);
  }

  toolHandlers(): DocumentHandlers {
    const document = (args: Record<string, unknown>, context: ToolContext): DocumentEntry => {
      const value = this.get(string(args.id, '文档会话 ID'));
      if (value.shared) {
        // Match the desktop's explicit selection. An Agent must have the document
        // attached to its own session, not just know a path or another tab's ID.
        const localEditor = context.callId === undefined && (value.format === 'pdf'
          ? value.pdfEditorOwner === this.pdfEditorOwner(context) : !sessionOwner(context) && context.session.workspaceId);
        if (!value.path || (!localEditor && !this.referenced(value.id, context))) {
          throw new Error('请在当前 Agent 会话中打开或引用此文件');
        }
        if (value.format === 'pdf') this.checkPdfEditorOwner(value,context);
        this.tools.path(context, value.path, { mode:'read', workspaceOnly:true });
        return value;
      }
      if ((value.homeWorkspaceId !== context.homeWorkspaceId
        || (value.sessionId ? value.sessionId !== sessionOwner(context) : !value.homeWorkspaceId && value.workspaceId !== context.session.workspaceId)) &&
        !this.referenced(value.id, context)) {
        throw new Error('文档不属于当前会话或工作区');
      }
      return value;
    };
    const documentView = (value: DocumentEntry) => ({
      type: 'document' as const, resource: value.id, name: value.name, path: value.path,
    });
    const pdfActor = (context:ToolContext) => JSON.stringify([context.session.workspaceId, context.homeWorkspaceId, context.session.id]);
    const pdfReadCheck=(context:ToolContext,entry:DocumentEntry|undefined,path?:string)=>{
      const issuer=new WeakRef(context),actor=pdfActor(context);
      const id=entry?.id,revision=entry?.revision,version=entry?.version;
      const binding=id?this.sessions.generation(id):undefined;
      return (caller?:ToolContext)=>{
        const current=caller??issuer.deref();
        if (!current || pdfActor(current)!==actor) throw new Error('PDF 详情不属于当前会话或工作区，请重新读取');
        if (id) {
          const allowed=document({id},current);
          if (allowed.format!=='pdf' || allowed.revision!==revision || allowed.version!==version ||
              this.sessions.generation(id)!==binding) throw new Error('PDF 详情快照已失效，请重新读取');
        } else if (!path || this.documentReadPath(current,path)!==path) throw new Error('PDF 文件引用已失效，请重新读取');
      };
    };
    const target = (args: Fields, context: ToolContext) => {
      if ((args.id === undefined) === (args.path === undefined)) throw new Error('请选择文档会话 ID 或已保存文件的路径');
      if (args.path !== undefined) {
        const path = this.documentReadPath(context,args.path);
        return { entry: undefined, path, view: { type: 'file' as const, resource: path, name: basename(path), path } };
      }
      if (context.session.goalChecker) throw new Error('目标检查请用 path 读取已保存的文件');
      const entry = document(args, context);
      return { entry, path: undefined, view: documentView(entry) };
    };
    const withTarget = async <T>(view: ReturnType<typeof target>['view'], execute: () => Promise<T>) => {
      try { return await execute() }
      catch (error) {
        const failure=error as {code?:unknown;commandIndex?:number;commandKind?:string;sheetId?:string;cell?:string;currentRevision?:number;severity?:string;offset?:number;endOffset?:number;fields?:string[];partPath?:string;range?:string}|undefined;
        const detail=typeof failure?.code==='string' && /^XLSX_[A-Z_]+$/u.test(failure.code)
          ? {code:failure.code,commandIndex:failure.commandIndex,kind:failure.commandKind,sheetId:failure.sheetId,
              cell:failure.cell,currentRevision:failure.currentRevision,severity:failure.severity,
              offset:failure.offset,endOffset:failure.endOffset,fields:failure.fields,partPath:failure.partPath,range:failure.range}
          : undefined;
        const wrapped = new ToolExecutionError(error, { ok: false, text: error instanceof Error ? error.message : String(error),
          ...(detail && {value:{error:detail}}),views:[view] });
        if (typeof failure?.code === 'string') Object.assign(wrapped, { code: failure.code });
        throw wrapped;
      }
    };
    const createDocument = (args: Record<string, unknown>, context: ToolContext) => {
      const path = this.tools.path(context, args.path, { mode: 'write' });
      const format = extname(path).slice(1).toLowerCase();
      const initial = args.pptxInitialSlides;
      if (initial !== undefined && (format !== 'pptx' || initial !== 0 && initial !== 1)) {
        throw new Error('只有 PPTX 可指定初始页数，支持 0 或 1。');
      }
      const templates = {
        docx: () => this.createDocx?.()?.createBlankDocx(),
        xlsx: () => this.createXlsx?.()?.createBlankXlsx(),
        pptx: () => this.createPptx?.()?.createBlankPptx(initial ?? 1),
        pdf: () => this.createPdf?.()?.createBlankPdf(),
      };
      if (!Object.hasOwn(templates, format)) throw new Error('请选择 DOCX、XLSX、PPTX 或 PDF 文件名');
      const fromTemplate = args.templatePath !== undefined;
      const recovery = args.pdfRecovery;
      if (recovery !== undefined && (recovery !== 'zero-offset' || !fromTemplate || format !== 'pdf'))
        throw new Error('零偏移恢复需要 PDF 源件及独立的 PDF 副本路径。');
      const preview = args.previewOnly === true;
      if (args.previewOnly !== undefined && typeof args.previewOnly !== 'boolean') throw new Error('新建预演参数无效');
      if (args.templateVersion !== undefined && !fromTemplate) throw new Error('请提供 PDF 模板路径');
      if ((fromTemplate || preview) && format !== 'pdf') throw new Error('仅 PDF 支持模板或新建预演');
      const templatePath = () => {
        const path = this.tools.path(context, args.templatePath, { mode: 'read', workspaceOnly: true });
        if (documentFormat(path) !== 'pdf') throw new Error('请使用 PDF 模板');
        return path;
      };
      const template = fromTemplate ? templatePath() : undefined;
      if (recovery && template===path) throw new Error('恢复只允许创建独立副本，不能覆盖源文件。');
      if (recovery && !preview && !args.templateVersion) throw new Error('请先预演恢复副本，核对丢失风险并回传源文件版本。');
      return this.tools.plan(context, preview, () => {
        if (template !== undefined && templatePath() !== template) throw new Error('PDF 模板路径已变更');
        const source = template !== undefined ? this.files.readFileSync(template) : undefined;
        const templateVersion = source && versionOf(source);
        if (args.templateVersion !== undefined && args.templateVersion !== templateVersion) throw new Error('PDF 模板版本已变更');
        const created = fromTemplate || preview ? this.createPdf?.()?.createPdfFromTemplate(source, preview, recovery) : undefined;
        if (preview) {
          if (!created) throw new Error('PDF 引擎不可用');
          const value = { path, templateVersion, structure: created.structure, ...(created.recovery ? {recovery:created.recovery} : {}) };
          return { ok: true, text: JSON.stringify(value), value };
        }
        const raw = fromTemplate ? created?.bytes : templates[format as keyof typeof templates]();
        if (!raw) throw new Error('当前文档格式的引擎不可用');
        const bytes = Buffer.from(raw);
        this.files.atomicWriteNew(path, bytes, 0o644);
        return { ok: true, text: path, value: { path, version: versionOf(bytes) },
          views: [{ type: 'file', resource: path, name: basename(path) }] };
      }, [{ kind: 'file', value: path }]);
    };
    const openDocument: DocumentHandlers['document_open'] = (args, context) => {
      return this.tools.plan(context, true, async () => {
        const value = await this.open(context.callId === undefined ? args : { path: args.path, resource: args.resource }, context);
        return { ok: true, text: JSON.stringify(value), value, views: [{ type: 'document', resource: value.id, name: value.name, path: value.path }] };
      });
    };
    const readDocument: DocumentHandlers['document_read'] = (args, context) => {
      const { entry, path, view } = target(args, context);
      if (context.documentAccess) {
        const grant=context.documentAccess;
        const access=Object.freeze({id:grant.id,scopes:Object.freeze([...grant.scopes])});
        const denied=()=>Object.assign(new Error('无法在授权范围内读取此文档内容'),{code:'DOCUMENT_SCOPE_DENIED'});
        const authorize=()=>{
          context.signal.throwIfAborted();
          if (context.documentAccess!==grant || !isDeepStrictEqual(access,grant)) throw denied();
        };
        if (args.view!==undefined || args.page!==undefined || args.review!==undefined &&
            ['pptx','word','xlsx','pdf'].some(k=>args[k]!==undefined)) throw denied();
        const project=async(engine:DocumentEngine,id:string,format:Format,origin:Parameters<typeof reviewDocument>[2])=>{
          authorize();
          const query=astRequest(format,args);
          if (format==='docx' && args.word===undefined) query.selector=undefined;
          try {
            const result=args.review!==undefined
              ? await reviewDocument(engine,id,origin,args.review,this.reviews(),context.signal,{access})
              : await projectDocument(engine,id,{...query,snapshotKey:JSON.stringify([origin,access]),
                  // Resolve page positions against the actual active layout.
                  // Read handles and output caches still include the grant.
                  ...(format==='docx' && origin.source==='active' && {layoutKey:JSON.stringify([id,origin.revision])}),
                },context.signal,access);
            authorize();
            return result;
          } catch {
            // Provider exceptions can include source text. Never copy such
            // diagnostics into an observation outside the allowed projection.
            context.signal.throwIfAborted();
            throw denied();
          }
        };
        return {canRetry:true,execute:()=>withTarget(view,async()=>{
          authorize();
          const value=entry ? await this.sessions.snapshot(entry.id,async()=>{
            const current=document(args,context);
            const engine=await this.engine(current);
            const verify=this.sessions.guard(entry,engine);
            verify(current);
            const binding=this.sessions.generation(entry.id)!;
            const {id,format,revision,version}=entry;
            const content=await project(engine,id,format,{source:'active',binding,revision,version});
            verify(document(args,context));
            return {document:{id,format,binding,revision,version,source:'session'},content};
          }) : await this.readSavedTarget(path!,context,async(saved,engine)=>{
            const {id,version,format}=saved;
            const content=await project(engine,id,format,{source:'saved',binding:id,revision:0,version});
            return {document:{format,version,source:'disk'},content};
          });
          authorize();
          return {ok:true,text:JSON.stringify(value),value,views:[view]};
        })};
      }
      if (args.review!==undefined) {
        if (['pptx','word','xlsx','pdf','page','view'].some(k=>args[k]!==undefined))
          throw new Error('兼容检查不能与其他 AST 范围混用');
        return {canRetry:true,execute:()=>withTarget(view,async()=>{
          const value=entry ? await this.preview(document(args,context).id,
            {view:'document-compatibility',review:args.review,revision:entry.revision},context.signal)
            : await this.readSavedTarget(path!,context,async({id,...saved},engine)=>{
              if (saved.format==='pdf') throw new Error('当前格式不支持此兼容检查');
              const content=await reviewDocument(engine,id,{source:'saved',binding:id,revision:0,version:saved.version},
                args.review,this.reviews(),context.signal);
              return {document:{...saved,source:'disk'},content};
            });
          context.signal.throwIfAborted();
          if (entry) document(args,context);
          return {ok:true,text:JSON.stringify(value),value,views:[view]};
        })};
      }
      const selector = args.pptx as Fields | undefined;
      const other = selector?.against === undefined ? undefined : target(selector.against as Fields, context);
      if (other && selector?.scope !== 'comparison') throw new Error('仅 comparison 可选择另一份演示文稿。');
      const readRequest = (format: Format) => {
        if (args.view !== undefined) throw new Error(format.toUpperCase() + ' document_read 请指定 AST 范围');
        const query = astRequest(format, args);
        if (format === 'docx' && args.word === undefined) query.selector = undefined;
        return format === 'pptx' ? { ...query, savedSource: !entry } : query;
      };
      return { canRetry: true,
        execute: () => withTarget(view, async () => {
          if (other && selector) {
            const openSide = async <T>(side: ReturnType<typeof target>, run: (id: string, document: Fields, provider: DocumentEngine) => Promise<T>) => {
              if (side.entry) {
                const current = this.get(side.entry.id);
                if (current.format !== 'pptx') throw new Error('比较双方都需要是 PPTX 演示文稿。');
                const engine = await this.engine(current);
                const output = await run(current.id, { ...this.view(current), readSource: 'live' }, engine);
                if (this.get(current.id).revision !== current.revision || this.engines.get(current.id)?.provider !== engine) {
                  throw new Error('比较期间文稿版本已变更，请重新读取。');
                }
                return output;
              }
              return this.readSavedTarget(side.path!, context, async ({ id, ...saved }, engine) => {
                if (saved.format !== 'pptx') throw new Error('比较双方都需要是 PPTX 演示文稿。');
                return run(id, { ...saved, readSource: 'saved' }, engine);
              });
            };
            const value = await openSide({ entry, path, view } as ReturnType<typeof target>, (id, document, provider) =>
              openSide(other, async (otherId, baseline, otherProvider) => {
                if (provider !== otherProvider || !provider.compare) throw new Error('无法在当前引擎比较两份演示文稿。');
                const content = await provider.compare(id, otherId, { ...selector, page: selector.page ?? args.page }, !entry, context.signal);
                return { document, baseline, content };
              }));
            context.signal.throwIfAborted();
            return { ok: true, text: JSON.stringify(value), value, views: [view, other.view] };
          }
          const activeWorkbook = async () => {
            const now = document(args, context);
            const { id, revision, version } = now;
            const engine = await this.engine(now);
            const checkBinding = this.sessions.guard(now, engine);
            const content = await readWorkbookAst(args, now, request => engine.project(id, request, context.signal));
            const latest = document(args, context);
            if (latest.id !== id || latest.revision !== revision || latest.version !== version)
              throw Object.assign(new Error('工作簿版本已更改，请重新读取'), { code:'XLSX_STALE_READ' });
            checkBinding(latest);
            return { document: this.view(now), content };
          };
          const actor = pdfActor(context);
          let transientPdf=false;
          const pdfQuery = async (source: {id:string;version:string;path?:string;revision?:number;dirty?:boolean}, provider:DocumentEngine) => {
            readRequest('pdf'); // Validate the selector against the actual file type.
            const result=await readPdfSnapshot(source, actor, args, query => provider.project(source.id, query, context.signal));
            transientPdf='protectedSource' in result && result.protectedSource===true;
            return result;
          };
          const content = entry?.format === 'pdf'
            ? await (async () => {
              const current = document(args, context);
              if (current.revision !== entry.revision) throw new Error('PDF 版本已变化，请重新读取');
              const info = this.view(current);
              const engine = await this.engine(current);
              const checkBinding = this.sessions.guard(current, engine);
              const result = await pdfQuery(info, engine);
              checkBinding(document(args, context));
              if (document(args, context).revision !== current.revision) throw new Error('PDF 读取期间版本已变化');
              return { document:info, content:result };
            })()
            : entry ? entry.format === 'xlsx' ? await activeWorkbook()
            : await this.preview(entry.id, readRequest(entry.format), context.signal)
            : await this.readSavedTarget(path!, context, async ({ id, ...document }, provider) => ({
              document: { ...document, source: 'disk', ...(document.format === 'pptx' ? {readSource:'saved'} : {}) }, content: document.format === 'pdf' ? await pdfQuery({id,...document},provider) : document.format === 'xlsx'
                ? await readWorkbookAst(args, { id, ...document }, request => provider.project(id, request, context.signal))
                : await provider.project(id, { ...readRequest(document.format),
                ...(document.format === 'docx' ? { snapshotKey: JSON.stringify([document.path, document.version]) } : {}) }, context.signal),
            }));
          if (entry?.format === 'pptx' && (content as {content?:Fields} | undefined)?.content?.kind === 'pptx.ast-selection') {
            return pptxSelectionReply(content,[view]);
          }
          const response = record(content, '文档读取结果');
          const metadata = record(response.document, '文档读取来源');
          const result = metadata.format === 'docx' ? { ...response,
            source: wordReadSource(entry ? {id:entry.id,revision:Number(metadata.revision)}
              : {path:path!,version:String(metadata.version)}, 'document_read', (args.word as Fields | undefined)?.scope ?? 'overview') } : content;
          const reply={ ok: true, text: JSON.stringify(result), value: result, views: [view], ...(transientPdf ? {transientPdf:true as const} : {}) };
          return metadata.format==='pdf' && !transientPdf ? withToolResultAccess(reply,pdfReadCheck(context,entry,path)) : reply;
        }),
      };
    };
    const renderDocument: DocumentHandlers['document_render'] = (args, context) => {
      const { entry, path, view } = target(args, context);
      return { canRetry: true, execute: () => withTarget(view, async () => {
        const scope = args.resource === undefined ? 'page' : 'resource';
        const render = async (source: {id:string;path?:string;name:string;format:Format;version:string;revision?:number;dirty?:boolean},
          provider:DocumentEngine) => {
          const identity = source.format === 'pdf' ? pdfSnapshotIdentity(source,pdfActor(context)) : undefined;
          if (identity && (args.resource !== undefined || args.imageMode !== undefined || args.snapshot !== undefined) && args.snapshot !== identity.snapshot) {
            throw new Error('请用当前 PDF 快照读取图像');
          }
          const check = () => {
            context.signal.throwIfAborted();
            if (entry && source.format === 'docx' && ((args.revision !== undefined && args.revision !== source.revision)
                || this.get(source.id).revision !== source.revision)) throw new Error('文档版本已更改，请重新读取资源。');
          };
          check();
          const image = await this.renderImage(source,provider,args,context,check);
          check();
          if (entry && identity && document(args,context).revision !== source.revision) throw new Error('PDF 渲染期间版本已变化');
          return { image, format:source.format, identity, source:source.format==='docx' && wordReadSource(source.revision !== undefined ? {id:source.id,revision:source.revision} : {path:source.path!,version:source.version},'document_render',scope) };
        };
        const rendered = entry ? await render(this.view(document(args,context)),await this.engine(entry))
          : await this.readSavedTarget(path!,context,render);
        context.signal.throwIfAborted();
        const published=rendered.image();
        const detail='pdfImage' in published ? {pdfImage:published.pdfImage} : undefined;
        return { ok: true, text: 'pptx' in published ? JSON.stringify(published.pptx) : detail?JSON.stringify({name:published.name,...detail}):published.name, resources: [published.id],
          summary: { name: view.name, format: rendered.format, ...rendered.identity, ...(rendered.source ? {source:rendered.source}:{}), ...detail }, views: [view] };
      }) };
    };
    const editDocument = (args: Record<string, unknown>, context: ToolContext) => {
      const value = document(args, context);
      if ([args.command,args.edit,args.direction].filter(v=>v!==undefined).length!==1) throw new Error('请选择一种文档编辑操作');
      const direction=args.direction;
      if (direction!==undefined && (value.format!=='xlsx'||direction!=='undo'&&direction!=='redo'))
        throw new Error('请选择 XLSX 撤销或重做操作');
      if (args.dryRun !== undefined && (typeof args.dryRun !== 'boolean' || args.command === undefined && args.dryRun)) {
        throw new Error('预检必须提供 PPTX 命令和有效的 dryRun 参数。');
      }
      if (args.checkQuality && args.command === undefined) throw new Error('检查编辑差异需要 PPTX 命令。');
      const command = args.command === undefined ? undefined : nativeDocumentCommand(args.command);
      const revision = args.revision;
      if ((value.shared || value.format === 'pdf' || value.format === 'xlsx' || context.callId !== undefined || command === undefined || revision !== undefined)
        && (!Number.isSafeInteger(revision) || Number(revision) < 0)) throw new Error('请提交当前文档 revision');
      const target = value.path ? this.tools.path(context, value.path, { mode: 'write' }) : undefined;
      const view = documentView(value);
      return this.tools.plan(context, false, () => withTarget(view, async () => {
        if (value.format === 'pdf') document(args, context);
        const sensitive=value.format==='pdf' && (value.password || value.protectedHistory || this.engines.get(value.id)?.pdfAccess?.protectedSource)
          ? {transientPdf:true as const} : {};
        if (args.previewOnly!==undefined && typeof args.previewOnly!=='boolean') throw new Error('编辑预演参数无效');
        if (args.previewOnly===true) {
          if (value.format!=='pdf' || command!==undefined) throw new Error('预演仅支持 PDF Editor 操作');
          const result=await this.preview(value.id,{view:'pdf-edit-plan',edit:args.edit,page:args.previewPage,revision},context.signal);
          document(args,context);
          context.signal.throwIfAborted();
          return {ok:true,text:JSON.stringify(result),value:result,views:[view],...sensitive};
        }
        const result = direction!==undefined
          ? await this.command(value.id,{direction,revision,requestId:args.requestId},true,context.signal,sessionOwner(context))
          : command === undefined
          ? await this.editPdf(value.id, { edit: record(args.edit, 'PDF 编辑操作'), revision, requestId:args.requestId }, true)
          : await this.command(value.id, { command, revision, requestId: args.requestId, enterEdit: args.enterEdit, dryRun: args.dryRun, checkQuality: args.checkQuality }, true, context.signal, sessionOwner(context));
        return { ok: true, text: JSON.stringify(result), value: result, views: [view], ...sensitive };
      }), [target ? { kind: 'file', value: target } : { kind: 'operation', value: value.id, label: value.name }]);
    };
    const saveDocument: DocumentHandlers['document_save'] = (args, context) => {
      const value = document(args, context);
      if (value.shared && args.revision === undefined) throw new Error('请提交当前文档 revision');
      const path = args.path === undefined ? value.path : args.path;
      if (path === undefined) throw new Error('请为资源副本选择保存路径');
      const target = this.tools.path(context, path, { mode: 'write' });
      const view = target === value.path ? documentView(value)
        : { type: 'file' as const, resource: target, name: basename(target), path: target };
      return this.tools.plan(context, false, () => withTarget(view, async () => {
        const expected = args.revision ?? (value.format === 'pdf' ? value.revision : undefined);
        if (expected !== undefined && document(args, context).revision !== expected) throw new Error('当前文档版本已变化，请重新读取');
        const current = await this.save(value.id, target, undefined, expected, context.signal);
        // PDF saves publish the approved AST even if a later edit has already
        // advanced the live view. Keep the published receipt separate.
        const result = value.format === 'pdf' ? { ...current, saved: {
          id: current.id, path: current.path, revision: expected, version: current.version, historyNode: current.savedNode,
        } } : current;
        return { ok: true, text: JSON.stringify(result), value: result,
          views: [{ type: 'document', resource: result.id, name: result.name, path: result.path }] };
      }), [{ kind: 'file', value: target }]);
     };
    return { document_create: createDocument, document_open: openDocument, document_read: readDocument,
      document_render: renderDocument, document_edit: editDocument, document_save: saveDocument };
  }
}

function documentPassword(value: unknown): string {
  if (typeof value !== 'string' || value.length > 4096) throw new Error('文档密码格式无效');
  return value;
}

function pdfSigningPassword(value: unknown): string {
  if (typeof value !== 'string' || value.length > 4096) throw new Error('请输入有效的证书密码');
  return value;
}

const historyFormat = (format: Format) => format === 'docx' || format === 'xlsx' || format === 'pptx';

function isWordPasteEdit(command: Fields): boolean {
  if (typeof command.wordPasteId !== 'string' || !/^[a-f0-9-]{36}$/u.test(command.wordPasteId)) return false;
  const insertionAllowed = (value:Fields) => value.kind === 'word.editTextSelection' || !value.split && !value.format &&
    (value.kind==='word.editTextBoxParagraph' || value.kind==='word.editNoteRange' || value.kind==='word.editPageStory' && value.action==='editRange'
      || value.kind==='word.updateContentControl' && typeof value.range==='object' && value.range!==null && typeof (value.range as Fields).text==='string');
  if (insertionAllowed(command)) return true;
  const actions = command.commands;
  if (command.kind !== 'document.batch' || !Array.isArray(actions)) return false;
  // Only changes confined to one text paste may replace its history entry.
  let n = 0;
  const start = actions.find(item => item?.kind === 'word.joinParagraphs')?.paragraphId;
  while (start && n < actions.length) {
    const drop = actions[n]?.kind === 'word.editTextSelection' && actions[n].text === '' ? actions[n] : undefined;
    const join = actions[n + (drop ? 1 : 0)];
    if (join?.kind !== 'word.joinParagraphs') break;
    if (join.paragraphId !== start || drop && (drop.paragraphId !== join.nextParagraphId || drop.startOffset !== 0)) return false;
    n += drop ? 2 : 1;
  }
  while (actions[n]?.kind === 'word.createStyle') n++;
  const insertion = actions[n++];
  if (!insertion || !insertionAllowed(insertion) || start && insertion.paragraphId !== start) return false;
  if (insertion.kind !== 'word.editTextSelection') return !start && n===actions.length;
  let id = insertion.paragraphId;
  const paragraphs = [id];
  for (; n < actions.length && actions[n]?.kind==='word.splitAtSelection'; n++) {
    const split = actions[n];
    if (split?.kind !== 'word.splitAtSelection' || split.paragraphId !== id || !split.newParagraphId) return false;
    id = split.newParagraphId;
    paragraphs.push(id);
  }
  // Only newly split paragraphs, or a replaced first paragraph without a prefix, can adopt a list.
  let next = insertion.startOffset === 0 ? 0 : 1;
  for (; n<actions.length;n++) {
    const list=actions[n];
    // A structured paste may only attach its objects and marks to paragraphs
    // created by this insertion, or the insertion's own starting paragraph.
    if (list?.kind==='word.pasteTable' && paragraphs.includes(list.afterParagraphId)) continue;
    if (list?.kind==='word.insertImage' && paragraphs.includes(list.paragraphId)) continue;
    if (list?.kind==='word.insertBookmark' && paragraphs.includes(list.startParagraphId)
      && paragraphs.includes(list.endParagraphId)) continue;
    if (list?.kind!=='word.editList' || list.action!=='set' || list.scope!=='selected'
      || !Array.isArray(list.levels) || !Array.isArray(list.paragraphLevels)) return false;
    const first=paragraphs.indexOf(list.startParagraphId,next);
    const last=paragraphs.indexOf(list.endParagraphId,first);
    if (first<next || last<first || last-first+1!==list.paragraphLevels.length) return false;
    next=last+1;
  }
  return true;
}

const documentId = (owner: Documents, args: Fields, signal: AbortSignal) => owner.documentInScope(string(args.id, '文档 ID'),
  args.session === undefined && args.homeWorkspace === undefined ? undefined : owner.context(args, signal));

export const documentOperations = {
  'document.open': (owner, args, signal) => owner.open(args, owner.context(args, signal), args.editor === true),
  'document.cancelPptxOpen': (owner, args, signal) => owner.presentationEditors.cancel(
    owner.tools.path(owner.context(args, signal), args.path, { mode: 'read' }), args.client),
  'document.recoverPptx': (owner, args, signal) => owner.recoverPptx(args, owner.context(args, signal)),
  'document.status': (owner, args, signal) => owner.status(documentId(owner, args, signal), signal,
    args.checkSource === true, args.keepDraft === true, args.wordFromRevision),
  'document.sheetPresence': (owner, args, signal) => owner.sheetPresence(documentId(owner, args, signal), args),
  'document.preview': (owner, args, signal) => {
    const id=documentId(owner,args,signal);
    if (args.view!=='document-compatibility') return owner.preview(id,args,signal);
    const context=owner.context(args,signal);
    const resolve=()=>args.destination===undefined ? undefined :
      owner.tools.path(context,string(args.destination,'副本路径'),{mode:'write',followTargetSymlink:false});
    const destination=resolve();
    return owner.preview(id,{...args,destination},signal).then(result=>{
      signal.throwIfAborted();
      if (documentId(owner,args,signal)!==id || resolve()!==destination) throw new Error('文档检查范围已变化');
      return result;
    });
  },
  'document.scanSources': (owner, args, signal) => owner.scanSources(args.paths, owner.context(args, signal)),
  'document.scanCreate': (owner, args, signal) => owner.scanCreate(args, owner.context(args, signal)),
  'document.pdfSigningTargets': (owner, args, signal) => owner.pdfSigningTargets(documentId(owner, args, signal), args.revision, signal),
  'document.pdfSigningCertificates': owner => owner.certificates.list(),
  'document.pdfSigningImport': (owner, args, signal) => owner.importPdfSigningCertificate(args, owner.context(args, signal)),
  'document.pdfSigningRename': (owner, args) => owner.certificates.rename(string(args.certificate, '签名证书'), string(args.label, '证书名称')),
  'document.pdfSigningRemove': (owner, args) => owner.certificates.remove(string(args.certificate, '签名证书')),
  'document.pdfProtect': (owner, args, signal) => owner.protectPdf(documentId(owner, args, signal), args, owner.context(args, signal)),
  'document.pdfSign': (owner, args, signal) => owner.signPdf(documentId(owner, args, signal), args, owner.context(args, signal)),
  'document.pdfTimestamp': (owner, args, signal) => owner.timestampPdf(documentId(owner, args, signal), args, owner.context(args, signal)),
  'document.resource': (owner, args, signal) => owner.previewResource(documentId(owner, args, signal), string(args.resource, '文档资源'), args.revision, args.nodeRef),
  'document.mode': (owner, args, signal) => owner.mode(documentId(owner, args, signal), args.edit === true,
    args.modifyPassword, args.revision, signal),
  'document.command': (owner, args, signal) => owner.command(documentId(owner, args, signal), args, false, signal),
  'document.pdfEdit': (owner, args, signal) => owner.editPdf(documentId(owner, args, signal), args),
  'document.save': (owner, args, signal) => {
    const id = documentId(owner, args, signal);
    if (args.copy==='compatible-copy') return owner.saveCompatibleCopy(id,args,owner.context(args,signal),signal);
    if(args.copy==='pdf-revision'){
      const context=owner.context(args,signal);
      const target=owner.tools.path(context,args.path,{mode:'write',followTargetSymlink:false});
      return owner.savePdfRevision(id,target,{revision:args.revision,signal,checkScope:()=>documentId(owner,args,signal)});
    }
    if(args.copy==='pdf-finalized'){
      const path=owner.tools.path(owner.context(args,signal),args.path);
      return owner.savePdfFinalization(id,path,args,signal);
    }
    if (args.copy === 'pdf-office-conversion' || args.copy === 'pdf-ocr-copy' || args.copy==='pdf-watermark-copy' || args.copy==='pdf-compress-copy') {
      const path=owner.tools.path(owner.context(args,signal),args.path);
      return owner.savePdfConversion(id,path,args,signal);
    }
    if(args.copy==='xlsx-worksheets'){
      if(args.password!==undefined)throw new Error('整表副本不支持同时设置文件密码。');
      const target=owner.tools.path(owner.context(args,signal),string(args.path,'保存路径'),{mode:'write'});
      return owner.worksheetOutput(id,args,signal,target);
    }
    if (args.copy === 'word-print-pdf') return owner.exportWordPdf(id,owner.context(args,signal),args,signal);
    if (args.copy === 'word-pages') return owner.exportWordPages(id,owner.context(args,signal),args,signal);
    if (args.copy === 'word-recipients') return owner.exportWordRecipients(id,owner.context(args,signal),args,signal);
    if (args.copy === 'word-pictures' || args.copy === 'word-page-images') return owner.exportWordPictures(id,owner.context(args,signal),args,signal);
    if (args.copy === 'pptx-pictures') {
      const context=owner.context(args,signal);
      return owner.savePresentationPictures(id,owner.tools.path(context,args.path,{mode:'write',followTargetSymlink:false}),args,signal);
    }
    if (args.copy === 'pptx-copy') {
      const context=owner.context(args,signal);
      return owner.copyPresentationFile(id,owner.tools.path(context,args.path,{mode:'write',followTargetSymlink:false}),args,context,signal);
    }
    if(args.copy==='pptx-handoff'){
      const context=owner.context(args,signal);
      return owner.savePresentationHandoff(id,owner.tools.path(context,args.path,{mode:'write',followTargetSymlink:false}),args,context,signal);
    }
    if (args.copy === 'pptx-output') {
      return owner.savePresentationOutput(id,owner.tools.path(owner.context(args,signal),args.path),args,signal);
    }
    if (args.copy === 'pptx-assembly') {
      const context = owner.context(args,signal);
      return owner.savePresentationAssembly(id,owner.tools.path(context,args.path),args,context,signal);
    }
    if (args.copy === 'word-backup' || args.copy === 'word-reviewed' || args.copy === 'word-container' || args.copy === 'word-conformance'
      || args.copy === 'word-compressed' || args.copy === 'word-inspection'
      || args.copy === 'xlsx-backup' || args.copy === 'pptx-backup') {
      if (args.path === undefined) throw new Error('请先选择保存副本的位置');
      return owner.saveOfficeCopy(id, owner.tools.path(owner.context(args, signal), args.path), args.copy, args, signal);
    }
    if (args.copy!==undefined || args.planId!==undefined || args.approved!==undefined)
      throw new Error('无法识别副本操作，请重新检查');
    if (args.password !== undefined) {
      if (args.path === undefined) throw new Error('请为受保护副本选择保存路径');
      const path = owner.tools.path(owner.context(args, signal), args.path);
      return owner.saveProtectedOfficeCopy(id, path, documentPassword(args.password), args.revision, signal);
    }
    const context = owner.context(args, signal);
    if (args.checkWordTarget === true) return owner.wordSaveTarget(id, string(args.path, '保存路径'), context);
    const replace = args.replaceWordTarget === undefined ? undefined : record(args.replaceWordTarget);
    if (replace && typeof replace.revision !== 'number') throw new Error('请确认同名文档版本');
    return owner.save(id, args.path === undefined ? undefined : string(args.path, '保存路径'), context, args.revision, signal,
      replace ? {path: string(replace.path, '目标路径'), version: string(replace.version, '目标版本'), revision: Number(replace.revision)} : undefined);
  },
  'document.download': (owner, args, signal) => owner.download(documentId(owner, args, signal),undefined,
    {revision:args.revision,signal,checkScope:()=>documentId(owner,args,signal)}),
  'document.releasePptxEditor': (owner, args, signal) => owner.releasePptxEditor(documentId(owner, args, signal), args.client, args.revision),
  'document.discard': (owner, args, signal) => owner.discard(documentId(owner, args, signal), args.revision),
} satisfies Operations<Documents>;

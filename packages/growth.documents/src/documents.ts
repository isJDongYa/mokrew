import { DocumentSessions, astRequest, branchHistory, historyNode } from './document-session.js';
import type { FileEnvironment, ManagedCredentialEnvironment } from '@mokrew/contracts/environment';
import type { Operations } from '@mokrew/contracts/operations';
import { documentEngine, pdfAccessPermissions } from '@mokrew/contracts/document-engine';
import { pdfCertificateRequiredCode, pdfExternalXrefFileLimit, pdfExternalXrefName,
  pdfExternalXrefRequiredCode } from '@mokrew/contracts/pdf-protection';
import type { CreateDocxEngine, CreatePdfEngine, CreatePptxEngine, CreateXlsxEngine, DocumentEngine, Format, OpenDocument, PdfAccessPermission, PdfProtectionEngine, PdfProtectionSettings, PdfSigningEngine, PdfSigningRequest, PrintPdfEngine, ScanPdfEngine, ScanPdfOptions } from '@mokrew/contracts/document-engine';
import { versionOf } from '@mokrew/contracts/file-text';
import { documentFormat } from '@mokrew/contracts/file-format';
import type { ConversationReference } from '@mokrew/contracts/references';
import { officeSourceVersionViews, pdfSaveConflictCode, pptxSaveConflictCode, wordSaveConflictCode, xlsxSaveConflictCode } from '@mokrew/contracts/document-version';
import type { WordSourceVersions } from '@mokrew/contracts/document-version';
import type { Trait } from '@mokrew/trait';
export type { Format } from '@mokrew/contracts/document-engine';
import { randomUUID } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { basename, dirname, extname, isAbsolute, join } from 'node:path';
import type { Resources } from '@mokrew/growth.resources/resources';
import { now, optionalString, record, string } from '@mokrew/contracts/schema';
import type { State } from '@mokrew/contracts/schema';
import type { Store } from '@mokrew/storage';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { sessionOwner, tool, ToolExecutionError } from '@mokrew/contracts/tool';
import type { ToolContext } from '@mokrew/contracts/tool';
import { PdfLiveAccess } from './pdf-live-access.js';
import { PdfCertificateRegistry } from './pdf-certificates.js';
import { readWordVersion, WordFileBackups } from './word-versions.js';
import { convertPdfToPptx } from './pdfPptxConversion.js';
import { convertPdfToDocx } from './pdfDocxConversion.js';
import { convertPdfToXlsx } from './pdfXlsxConversion.js';
import { pdfReadSelectorSchema, pdfSnapshotIdentity, readPdfSnapshot } from './pdf-read.js';
import { readOfficeSelection } from './reference-selection.js';

type Fields = Record<string, unknown>;
type PdfOutputReader = { id:string; provider:DocumentEngine; origin:Fields; verify:()=>void };
type PdfXrefCompanion = { id: string; name: string; path: string; hash: string };
const xrefCompanionLimit = 8;
const xrefStorageId = /^xref-[a-f0-9-]{36}$/u;
type NativeDocumentCommand = Fields & { kind: string };
const commandKind = /^[a-z][a-z0-9]*(?:\.[A-Za-z][A-Za-z0-9]*)+$/u;
const wordReadSelectorSchema = {
  type: 'object',
  description: 'DOCX 仅返回当前 AST 的所需范围。没有指定 word 时返回原有预览结构。',
  required: ['scope'],
  properties: {
    scope: { type: 'string', enum: ['overview', 'outline', 'body', 'section', 'paragraph', 'table', 'cell', 'search', 'package', 'charts', 'controls', 'styles', 'diagrams', 'comments', 'fields'],
      description: 'overview 列出各节及版式，outline 列出标题，body 列出正文块。section、paragraph、table、cell 按节点 ID 读取。search 在正文和表格内查找文字。package 列出文档标准和包内各部件，可指定部件路径查看保留的未知 XML 节点。charts、controls、styles、diagrams、comments、fields 分别列出正文图表、内容控件、命名样式、SmartArt、批注和字段，各支持传 ID 获取细节。' },
    id: { type: 'string', description: '从此前读取结果取得的节点 ID。section、paragraph、table、cell 必填。package 可填写部件路径。图表、控件、样式、SmartArt、批注和字段可填。' },
    query: { type: 'string', minLength: 1, maxLength: 512, description: 'search 需要的文字，按字面匹配，忽略大小写。' },
    offset: { type: 'integer', minimum: 0, description: '分页起点，默认 0，续读使用上次返回的 nextOffset。paragraph 的单位为 UTF-16。' },
    limit: { type: 'integer', minimum: 1, description: '本次最多返回的条数（最高 100）。paragraph 按 UTF-16 文字长度限制（最高 8000）。' },
    column: { type: 'integer', minimum: 1, description: 'table 可选，只返回与指定网格列相交的单元格。第一列为 1。' },
  },
  additionalProperties: false,
};
const nativeDocumentCommandSchema = {
  type: 'object',
  required: ['kind'],
  properties: {
    kind: { type: 'string', pattern: commandKind.source,
      description: '原生命令类型，例如 word.setRunFormat、sheet.setCell、presentation.insertTextToken 或 pdf.replaceText。PDF 正文替换使用当前 AST 或页面预览返回的 editTarget。' },
    paragraphId: { type: 'string', description: 'Word 段落 ID，从 document_read 的正文块中读取。' },
    startOffset: { type: 'integer', minimum: 0, description: 'Word 正文选区起点，使用 UTF-16 偏移。' },
    endOffset: { type: 'integer', minimum: 0, description: 'Word 正文选区终点，不含该位置。' },
    sheet: { type: 'string', description: 'XLSX 工作表节点 ID，取 document_read 的工作表摘要 id。' },
    cell: { type: 'string', description: 'sheet.setCell 的 A1 单元格地址，取 document_read 的 reference。' },
    value: { description: 'sheet.setCell 的单元格值。需要随引用单元格重算时，同时提供 formula。' },
    formula: { type: 'object', description: 'sheet.setCell 的公式。常规公式使用 kind 为 normal，text 填公式正文，例如 SUM(A1:A8)。',
      required: ['kind'], properties: { kind: { type: 'string' }, text: { type: 'string' } }, additionalProperties: true },
    format: { type: 'object', description: '用于 word.setRunFormat 的修改选项，仅提交需要改变的属性。',
      properties: { bold: { type: 'boolean' }, italic: { type: 'boolean' }, fontSize: { type: 'number' }, fontFamily: { type: 'string' } },
      additionalProperties: true },
  },
  additionalProperties: true,
};
const pdfEditSchema = {
  type: 'object',
  required: ['operation'],
  properties: {
    operation: { type: 'string', pattern: '^[a-z][A-Za-z0-9]*$',
      description: 'PDF Editor operation such as replaceText, setTextStyle, setTextBlockGeometry, setImagePlacement or transformPageContent. For transformPageContent use positive scale, dx and dy in default page coordinates. This also transforms annotations, fields and local destinations. Page boxes stay fixed. Use batch with edits for one atomic edit.' },
    pageNumber: { type: 'integer', minimum: 1 },
    pageId:{type:'string',description:'PDF 页的原生 ID，可按此身份在同一批编辑中跟踪移位的页面。'},
    expectedInstances:{type:'array',minItems:1,maxItems:10000,items:{type:'string',maxLength:4096},
      description:'replaceImageDefinition 需先从 objects 收集对应 definition 的全部 instanceKey，并传入同一版本的 documentId、revision、objectNumber 与 generationNumber。单处替换请用 replaceImageOccurrence。'},
    rotationDelta:{type:'integer',enum:[-270,-180,-90,90,180,270],description:'setPageGeometry 的相对旋转，与绝对 rotation 互斥。'},
    target: { type: 'object', description: 'The PDF object or text target returned by document_read. Use the current AST node and revision.' },
    flow: {type:'string',enum:['inline','preserve-position'],description:'replaceText 的行内续排或原位替换，原位模式保留后续字形位置。'},
  },
  additionalProperties: true,
};
const pptxReadSelectorSchema = {
  type: 'object',
  description: '按需读取 PPTX 的当前 AST。形状和单页使用幻灯片 ID 或页码。公式子式、表格、文本、图表数据、图示、单页批注、母版和版式可翻页读取。',
  properties: {
    scope: { type: 'string', enum: ['overview', 'slides', 'slide', 'shape', 'text', 'math', 'table', 'chart', 'notes', 'timing', 'comments', 'resources', 'auxiliary-master', 'master', 'model3d', 'diagram'] },
    slideId: { type: 'string', description: '演示 AST 返回的幻灯片 ID。' },
    shapeId: { type: 'string', description: '当前幻灯片、母版或版式中的形状 ID。model3d 范围可按原生模型 ID 或兼容预览形状 ID 查找源关系。' },
    masterPartPath: { type: 'string', description: 'master 或 auxiliary-master 范围可选。省略时列出对应母版，传入返回的路径可读取该母版的形状。' },
    layoutPartPath: { type: 'string', description: 'master 范围可选。可按母版返回的版式路径读取该版式的形状。' },
    commentId: { type: 'string', description: '在 comments 范围传入批注列表的 nodeId 或 commentId，可读取此批注和分页回复。' },
    nodeId: { type: 'string', description: '在 diagram 范围按原生图示节点 ID 读取。省略时按图示顺序分页读取可编辑内容。' },
    page: { type: 'integer', minimum: 1 },
    paragraph: { type: 'integer', minimum: 0, description: 'math 范围的形状段落序号，从 0 开始。' },
    equation: { type: 'integer', minimum: 0, description: 'math 范围的段内公式序号，从 0 开始。省略时列出公式。' },
    address: { type: 'string', maxLength: 447, description: 'math 范围使用返回的子式地址读取单个节点。节点的 expected 可用于 presentation.setMathSlot。' },
    offset: { type: 'integer', minimum: 0, description: '使用上一页结果的 nextOffset 继续读取。' },
    limit: { type: 'integer', minimum: 1, maximum: 100 },
    detail: { type: 'boolean', description: 'timing 范围分页读取时间轴节点。shape 范围分页读取当前几何。diagram 范围分页读取原生节点关系。' },
    pathIndex: { type: 'integer', minimum: 0, description: 'shape 范围读取这一条自定义路径的原生命令和坐标。使用路径摘要返回的序号，从 0 开始。' },
    query: { type: 'string', maxLength: 512, description: 'timing 范围按节点名、原生类型或结构路径搜索，并返回匹配节点。' },
    seriesIndex: { type: 'integer', minimum: 0, description: '要读取的数据系列序号，从 0 开始。' },
    cacheLevel: { type: 'integer', minimum: 0, description: 'chart 范围可选。多级分类缓存的层级序号，从 0 开始。' },
  },
  additionalProperties: false,
};

const xlsxAgentSelectorSchema = {
  type: 'object',
  required: ['scope'],
  additionalProperties: false,
  description: '读取 XLSX 当前工作副本。先读 overview 获取工作表节点 ID，再指定工作表、区域或搜索条件。',
  properties: {
    scope: { type: 'string', enum: ['overview', 'sheet', 'range', 'cell', 'search', 'names', 'tables', 'objects', 'extensions', 'package'] },
    sheetId: { type: 'string', maxLength: 128, description: '工作表节点 ID，例如 workbook:sheet:1。' },
    range: { type: 'string', maxLength: 48, description: 'range 范围的 A1 或 A1:B6 地址。' },
    cell: { type: 'string', maxLength: 48, description: 'cell 范围的单个 A1 地址。' },
    query: { type: 'string', maxLength: 512, description: 'search 需要的字面文本，或 names 的可选名称筛选。' },
    target: { type: 'string', enum: ['value', 'formula', 'both'], description: 'search 查找单元格值、公式文本或两者。' },
    part: { type: 'string', maxLength: 2048, description: 'package 范围中的部件路径，取上一级索引项的 path。' },
    offset: { type: 'integer', minimum: 0, description: '读取下一页时传入上次返回的 nextOffset。' },
    limit: { type: 'integer', minimum: 1, maximum: 100, description: '每页返回的项目数。' },
  },
};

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

function withWordCommandDates(command: Fields): Fields {
  const date = now();
  const stamp = (operation: Fields): Fields => {
    if ((operation.kind === 'word.addComment' || operation.kind === 'word.replyComment') && operation.date === undefined) {
      return { ...operation, date };
    }
    return typeof operation.kind === 'string' && wordTrackedCommands.has(operation.kind) && operation.revisionDate === undefined
      ? { ...operation, revisionDate: date } : operation;
  };
  if (command.kind !== 'document.batch' || !Array.isArray(command.commands)) return stamp(command);
  return { ...command, commands: command.commands.map(operation =>
    operation && typeof operation === 'object' && !Array.isArray(operation) ? stamp(operation as Fields) : operation) };
}

type PdfTransaction = {
  actor:'agent'|'user';
  operations:string[];
  revision:number;
  request?:{id:string;digest:string};
  replay?:{version:1;digest:string};
};

// The persisted sequence includes redo entries. Detect missing, reordered or
// corrupted commands before any of the original content is made available.
// Encrypted command payloads remain authenticated by the credential store.
function pdfReplayDigest(id:string, index:number, command:Fields) {
  return versionOf(Buffer.from(JSON.stringify([1,id,index,command])));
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
  protectedHistory?: { credential: string; length: number };
  cursor: number;
  cleanCursor: number;
  revision: number;
  mode: 'read' | 'edit';
  peerDiskVersion?: string;
  password?: string;
  modifyPasswordCredential?: string;
  pdfXrefCompanions?: PdfXrefCompanion[];
  pending?: { saveId?: string; node?: string; revision?: number; hash: string; path: string; cursor: number; wordBackup?: string };
}

export class Documents {
  readonly certificates: PdfCertificateRegistry;
  private readonly folder: string;
  private readonly wordBackups: WordFileBackups;
  private readonly sessions = new DocumentSessions<{ format: Format; provider: DocumentEngine; path?: string; ready: Promise<void>; pdfAccess?:PdfLiveAccess }>(format => this.formatEngine(format));
  private readonly engines = this.sessions.bindings;
  private readonly originals = new Map<string, Buffer>();
  // An engine session can have multiple async saves. A completed save invalidates
  // older continuations even when the resulting bytes match the previous version.
  private readonly pdfPublications = new WeakMap<object, object>();
  private readonly sourceStamps = new Map<string, string>();

  constructor(readonly store: Store, readonly resources: Pick<Resources, 'bytes' | 'create' | 'describe' | 'get'>,
    readonly tools: Pick<ToolKit, 'path' | 'plan' | 'register' | 'scope'>,
    private readonly files: FileEnvironment, private readonly credentials: ManagedCredentialEnvironment,
    private readonly formatEngine: (format: Format) => DocumentEngine | undefined,
    readonly context: (args: Record<string, unknown>, signal: AbortSignal) => ToolContext,
    private readonly scanner?: () => ScanPdfEngine | undefined,
    private readonly printer?: () => PrintPdfEngine | undefined,
    private readonly signer?: () => PdfSigningEngine | undefined,
    private readonly protector?: () => PdfProtectionEngine | undefined,
    private readonly createDocx?: () => CreateDocxEngine | undefined, private readonly createXlsx?: () => CreateXlsxEngine | undefined,
    private readonly createPptx?: () => CreatePptxEngine | undefined,
    private readonly createPdf?: () => CreatePdfEngine | undefined) {
    this.certificates = new PdfCertificateRegistry(store, credentials);
    this.folder = store.paths.documents;
    this.files.mkdirSync(this.folder, { mode: 0o700, recursive: true });
    this.wordBackups = new WordFileBackups(store.paths.wordBackups, files);
    this.installTools();
  }

  private bytes(entry: DocumentEntry): Buffer {
    const loaded = this.originals.get(entry.id);
    if (loaded) return loaded;
    if (!entry.liveSource) return this.files.readFileSync(join(this.folder, entry.id));
    if (entry.recoveryBase) {
      const bytes = this.files.readFileSync(join(this.folder, entry.recoveryBase));
      if (entry.format === 'pdf' && 'base-' + versionOf(bytes) !== entry.recoveryBase)
        throw new Error('PDF 恢复基线摘要不符，已保留草稿和恢复文件');
      return bytes;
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
    this.wordBackups.clean();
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
      || sealed && (entry.format !== 'pdf' || entry.history.length || !Number.isSafeInteger(sealed.length) || sealed.length < 1)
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
    if (!sealed) {
      if (entry.format === 'pdf' && entry.pdfTransactions?.some(t => t?.replay)) {
        if (entry.history.length !== entry.pdfTransactions.length) throw new Error('PDF 恢复命令数量不符，已保留草稿');
        for (const [index, transaction] of entry.pdfTransactions.entries()) {
          const replay = transaction?.replay;
          if (replay && (replay.version !== 1 || replay.digest !== pdfReplayDigest(entry.id,index,entry.history[index]!)))
            throw new Error('PDF 恢复命令第 ' + (index + 1) + ' 步版本或摘要不符，已保留草稿');
        }
      }
      return entry.history;
    }
    const saved = record(JSON.parse(this.credentials.get(sealed.credential)), '受保护的 PDF 编辑历史');
    if (saved.id !== entry.id || !Array.isArray(saved.commands) || saved.commands.length !== sealed.length)
      throw new Error('受保护的 PDF 编辑历史无效');
    return saved.commands;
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
        entry.id !== entries[index]?.id || entry.revision !== entries[index]?.revision || entry.pending)) {
        throw new Error('文档在验证候选引擎期间已有更新');
      }
    };
  }
  private get(id: string): DocumentEntry {
    const entry = this.store.read().documents?.find(item => item.id === id);
    if (!entry) throw new Error('文档会话已关闭');
    return entry.pending ? this.recoverSave(entry) : entry;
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
  private recoverSave(entry: DocumentEntry): DocumentEntry {
    const pending = entry.pending!;
    if (pending.node !== undefined && pending.node !== historyNode(entry, pending.cursor))
      throw new Error('待确认保存对应的历史分支已失效');
    const written = historyFormat(entry.format) ? readWordVersion(pending.path, this.files) : undefined;
    const saved = written ? written.state === 'available' && written.file.version === pending.hash
      : this.files.existsSync(pending.path) && versionOf(this.files.readFileSync(pending.path)) === pending.hash;
    if (pending.wordBackup) this.wordBackups.settle(pending.path, pending.wordBackup, saved);
    const result = this.store.write(next => {
      const document = next.documents!.find(item => item.id === entry.id)!;
      if (saved) {
        document.version = pending.hash;
        if (document.path !== pending.path) document.name = basename(pending.path);
        document.path = pending.path;
        document.cleanCursor = pending.cursor;
        if (document.cursor === pending.cursor) delete document.recoveryBase;
        delete document.peerDiskVersion;
        if (document.format === 'xlsx') for (const peer of next.documents ?? []) {
          if (peer.id !== document.id && peer.format === 'xlsx' && peer.path === pending.path) peer.peerDiskVersion = pending.hash;
        }
      }
      delete document.pending;
      return document;
    });
    if (saved && !result.recoveryBase) this.releaseBase(entry.recoveryBase);
    return result;
  }

  private provider(format: Format): DocumentEngine {
    const provider = this.formatEngine(format);
    if (!provider) throw new Error(format.toUpperCase() + ' 文档引擎不可用');
    return provider;
  }

  private async refreshSource(entry: DocumentEntry): Promise<DocumentEntry> {
    if (!entry.path || entry.pending || entry.cursor !== entry.cleanCursor) return entry;
    if (!this.files.existsSync(entry.path) && this.originals.has(entry.id)) return entry;
    const stat = this.files.statSync(entry.path);
    const stamp = JSON.stringify([entry.path, stat.dev, stat.ino, stat.size, stat.mtimeMs, stat.ctimeMs]);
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
        if (item.format==='pdf') {
          item.pdfInstance=randomUUID();
          // A companion authorization belongs to these exact source bytes.
          delete item.pdfXrefCompanions;
        }
        item.history = [];
        delete item.pdfTransactions;
        item.cursor = item.cleanCursor = 0;
        delete item.lineage;
        delete item.protectedHistory;
        delete item.recoveryBase;
      });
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
    const { lineage: _lineage, history: _history, protectedHistory: _protectedHistory, password: _password, pending: _pending,
      modifyPasswordCredential: _modifyPasswordCredential, pdfXrefCompanions: _pdfXrefCompanions,
      pdfCertificateSession: _certificate, recoveryBase: _recoveryBase, liveSource: _liveSource, peerDiskVersion, pdfTransactions, pdfEditorOwner: _owner, ...display } = entry;
    const current=pdfTransactions?.[entry.cursor-1];
    const peerChanges = entry.format === 'xlsx' && entry.path ? {
      drafts: (this.store.read().documents ?? []).filter(peer => peer.id !== entry.id && peer.path === entry.path
        && peer.format === 'xlsx' && peer.cursor !== peer.cleanCursor).length,
      saved: Boolean(peerDiskVersion && peerDiskVersion !== entry.version),
    } : undefined;
    return { ...display, source: 'session' as const, binding: this.sessions.generation(entry.id), historyNode: historyNode(entry),
      savedNode: historyNode(entry, entry.cleanCursor), dirty: entry.cleanCursor !== entry.cursor, canUndo: entry.cursor > 0, canRedo: entry.cursor < this.historyLength(entry),
      ...(current ? {pdfTransaction:{actor:current.actor,operations:[...current.operations],revision:current.revision}} : {}),
      ...(peerChanges ? { peerChanges } : {}) };
  }

  async open(args: unknown, context: ToolContext, editor = false): Promise<ReturnType<Documents['view']>> {
    const data = record(args);
    const resourceId = optionalString(data.resource, '资源 ID');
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
        return this.update(prior.id, prior.revision, item => {
          item.shared = true;
          if (item.format==='pdf') item.pdfEditorOwner=this.pdfEditorOwner(context);
          delete item.sessionId;
          delete item.homeWorkspaceId;
          delete item.workspaceId;
        });
      }
      if (existing) {
        const current = await this.refreshSource(this.get(existing.id));
        if (current.format === 'pdf') await this.engine(current, password, recipient,
          data.pdfExternalXrefPaths === undefined ? undefined : { paths: data.pdfExternalXrefPaths, context });
        return this.view(this.get(existing.id));
      }
      const bytes = path ? this.files.readFileSync(path) : this.resources.bytes(resourceId!, this.tools.scope(context));
      const signature = bytes.subarray(0, 8);
      const format = documentFormat(name, signature);
      if (!format) throw new Error('支持 DOCX、XLSX、PPTX、PDF 文档');
      const id = randomUUID();
      const provider = this.provider(format);
      if (!provider.probe(name, signature)) throw new Error('引擎不支持此文档格式');
      const input = { id, name, path, bytes, password, ...(format === 'pdf' && recipient ? { pdfRecipient: recipient } : {}),
        history: [], cleanCursor: 0, cursor: 0 } satisfies OpenDocument;
      const companions = await this.openWithPdfXrefCompanions(provider, input, format, data.pdfExternalXrefPaths, context);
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
        const concurrent = this.store.read().documents?.find(sameDocument);
        if (concurrent) {
          provider.close(id);
          if(format==='pdf') await this.engine(this.get(concurrent.id),password,recipient);
          return this.view(this.get(concurrent.id));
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
      return this.view(entry);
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
    selectedPaths: unknown, context: ToolContext): Promise<{ info: PdfXrefCompanion; bytes: Buffer }[]> {
    if (selectedPaths === undefined) { await provider.open(input); return []; }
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

  async status(id: string, signal?: AbortSignal, checkSource = false, keepDraft = false) {
    const stored = this.get(id);
    let sourceState: 'missing' | 'changed' | undefined;
    if (checkSource && stored.path) {
      if (!this.files.existsSync(stored.path)) sourceState = 'missing';
      else if ((keepDraft || stored.cursor !== stored.cleanCursor) && versionOf(this.files.readFileSync(stored.path)) !== stored.version) {
        sourceState = 'changed';
      }
    }
    const entry = stored.shared && !keepDraft && sourceState !== 'missing' ? await this.refreshSource(stored) : stored;
    if (entry.format === 'pptx' && this.engines.has(id)) {
      return { ...(await this.previewPptx(entry, { view: 'presentation-revision' }, signal)).document, sourceState };
    }
    return { ...this.view(entry), sourceState };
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
    if (stored.format !== 'pdf' && stored.path && stored.cursor === stored.cleanCursor && !this.files.existsSync(stored.path)) {
      throw new Error('文档源文件不存在：' + stored.path);
    }
    const entry = stored.path && stored.format !== 'pdf' ? await this.refreshSource(stored) : stored;
    const changed = () => new Error('文档选区已失效，请重新选择：' + entry.name);
    const selectionVersion = this.selectionVersion(entry);
    if (entry.format !== item.anchor.format || (item.version && item.version !== entry.version)
      || (item.selectionVersion ? item.selectionVersion !== selectionVersion || item.revision > entry.revision : item.revision !== entry.revision)) throw changed();
    const provider = await this.engine(entry);
    const excerpt = await readOfficeSelection(request => provider.project(entry.id, request, context.signal), item.anchor, materialize);
    const latest = this.get(entry.id);
    if (latest.revision !== entry.revision && this.selectionVersion(latest) !== selectionVersion) throw changed();
    return { ...item, name: latest.name, revision: latest.revision, version: latest.version, selectionVersion, ...(materialize ? {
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

  async preview(id: string, request: Fields = {}, signal?: AbortSignal): Promise<unknown> {
    const entry = this.get(id);
    const wordAst = request.view === 'word-agent-ast';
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
    if (officeConversion || request.view==='compare-pdf' || request.pdfSource!==undefined) throw new Error('请选择有效的 PDF 输出类型');
    if (request.view === 'sheet-copy-package') throw new Error('请使用工作表复制命令。');
    if (Object.values(officeSourceVersionViews).some(view => view === request.view)) {
      if (request.view !== officeSourceVersionViews[entry.format]) throw new Error('当前文档格式没有可读取的来源版本');
      return { document: this.view(entry), content: this.sourceVersions(entry, this.context(request, signal ?? new AbortController().signal)) };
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
    if (planning) request={...request,edit:await this.preparePdfEdit(id,provider,record(request.edit),signal)};
    if(entry.format==='pdf' && request.view==='page-import-preview' && Array.isArray(request.sources)){
      const sources=[];
      for(const row of request.sources){
        const item=record(row);
        sources.push({...item,edit:await this.preparePdfEdit(id,provider,record(item.edit),signal)});
      }
      request={...request,sources};
    }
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
    const content = await provider.project(id, request, signal);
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
    if ((wordAst || pdfAst || planning || protectionView) && this.get(id).revision !== entry.revision) {
      throw new Error((wordAst ? 'Word' : 'PDF') + ' 文档版本在读取期间发生变化，请重新读取');
    }
    if (xlsxAst && this.get(id).revision !== entry.revision) throw new Error('工作簿版本已更改，请重新读取');
    return { document: this.view(entry), content };
  }

  private async previewPptx(entry: DocumentEntry, request: Fields, signal?: AbortSignal) {
    const { id } = entry;
    const provider = await this.engine(entry);
    for (let attempt = 0; attempt < 4; attempt++) {
      signal?.throwIfAborted();
      const before = this.get(id);
      const checkBinding = this.sessions.guard(before, provider);
      const content = await provider.project(id, request, signal);
      const after = this.get(id);
      if (before.revision === after.revision && this.engines.get(id)?.provider === provider) {
        checkBinding(after);
        const revision = content && typeof content === 'object' && 'revision' in content ? content.revision : undefined;
        return { document: { ...this.view(after), ...(typeof revision === 'number' ? { astRevision: revision } : {}) }, content };
      }
    }
    throw new Error('演示文稿在读取期间持续更改，请重试。');
  }

  private async withPdfOutput<T>(entry:DocumentEntry,choice:unknown,signal:AbortSignal,run:(reader:PdfOutputReader)=>Promise<T>) {
    if (choice!==undefined && choice!=='active' && choice!=='saved') throw new Error('请选择活动版或已保存版 PDF');
    const use=async(id:string,provider:DocumentEngine,version:string,saved:boolean)=>{
      const check={view:'pdf-output-origin'};
      const ast=record(await provider.project(id,check,signal));
      const verify=()=>{
        signal.throwIfAborted();
        if (saved) {
          if (versionOf(this.files.readFileSync(entry.path!))!==version) throw new Error('磁盘 PDF 已变更，请重新输出');
        } else if (this.get(entry.id).revision!==entry.revision) throw new Error('PDF 已修改，请重新输出');
      };
      verify();
      const origin={kind:saved?'saved':'active',version,...(!saved?{documentRevision:entry.revision}:{}),ast};
      const result=await run({id,provider,origin,verify});
      if (!isDeepStrictEqual(ast,await provider.project(id,check,signal))) throw new Error('PDF 输出期间 AST 已变更');
      verify();
      return result;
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
    });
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
      const converted=await convertPdfToXlsx(provider,id,target,blank,filename,pages,context.signal,cellMode);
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
      const {worksheets}=converted;
      const workbook=this.resources.create(filename,bytes,scope,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      return {document:this.view(entry),content:{filename,worksheets,resource:workbook.id}};
    }
    const {dimensions,slides,report}=converted;
    const deck=this.resources.create(filename,bytes,scope,'application/vnd.openxmlformats-officedocument.presentationml.presentation');
    const images=slides.map(({page,bounds,image,model,media})=>image?{page,bounds,
      resource:this.resources.create('PDF-page-'+page+'.png',image.bytes,scope,image.mimeType).id}:
      {page,bounds,model,media:media?.map(({key,asset})=>({key,resource:this.resources.create(key,asset.bytes,scope,asset.mimeType).id}))});
    return {document:this.view(entry),content:{filename,dimensions,slides:images,resource:deck.id,report}};
  }

  private async finalizeOfficePrint(entry: DocumentEntry, request: Fields, signal?: AbortSignal) {
    const sheetImage = request.view === 'sheet-print-images';
    if (entry.format !== (sheetImage ? 'xlsx' : 'docx') || entry.revision !== request.revision) throw new Error('请重新打开当前文档的打印预览');
    const printer = this.printer?.();
    if (!printer) throw new Error('PDF 打印引擎不可用');
    const input = string(request.base64, '打印 PDF');
    const pdf = Buffer.from(input, 'base64');
    if (pdf.subarray(0, 5).toString() !== '%PDF-' || !Array.isArray(request.plan) || !request.plan.length
      || request.plan.length > 100_000) throw new Error('打印 PDF 或所选页无效');
    const plan = request.plan.map(item => {
      const { label, width, height } = record(item, '打印页');
      if (typeof label !== 'string' || label.length > 256 || typeof width !== 'number' || typeof height !== 'number'
        || !Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
        throw new Error('打印页页码或纸张尺寸无效');
      }
      return { label, width, height };
    });
    const bytes = printer.labelPrintedPdf(pdf, plan);
    if (request.view === 'word-print-images' || sheetImage) {
      const images = await printer.rasterPrintedPdf(bytes, plan, signal ?? new AbortController().signal);
      return { document: this.view(entry), content: { images } };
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

  async previewResource(id: string, resource: string, revision?: unknown): Promise<{ mime: string; base64: string }> {
    const entry = this.get(id);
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
    if (entry.format==='pdf' && this.get(id).revision!==expectedPdfRevision)
      throw new Error('读取资源期间 PDF 版本已更改，请重新读取。');
    if (entry.format === 'pptx' && revision !== undefined && this.get(id).revision !== revision) {
      throw new Error('演示文稿版本已更改，请重新读取资源。');
    }
    if (!asset) throw new Error('找不到文档资源');
    return { mime: asset.mimeType, base64: Buffer.from(asset.bytes).toString('base64') };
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
    const publish=await this.renderImage(entry, await this.engine(entry), args, context);
    if (entry.format==='pdf' && this.get(id).revision!==entry.revision) throw new Error('PDF 渲染期间版本已变化');
    context.signal.throwIfAborted();
    return publish();
  }

  private async renderImage({ id, name, format, revision }: Pick<DocumentEntry, 'id' | 'name' | 'format'> & {revision?:number},
    provider: DocumentEngine, args: Fields, context: ToolContext) {
    let pdfLifetime:AbortSignal|undefined;
    if (format === 'pdf') {
      const policy = await provider.project(id, { view: 'security' }, context.signal) as { encrypted?:boolean; access?: { copy: boolean } };
      if(policy.encrypted) pdfLifetime=this.engines.get(id)?.pdfAccess?.signal ?? AbortSignal.timeout(30*60_000);
      if (policy.access?.copy === false) throw new Error('当前 PDF 的用户权限不允许导出图像。');
    }
    const scope={...this.tools.scope(context),...(pdfLifetime?{pdfLifetime}:{})};
    if (args.imageMode!==undefined) {
      if (format!=='pdf') throw new Error('只有 PDF 支持此图像提取方式');
      const result=await provider.project(id,{view:'pdf-image-export',readOnly:revision===undefined,imageMode:args.imageMode,
        resource:args.resource,occurrenceId:args.occurrenceId,page:args.page,rect:args.rect,dpi:args.dpi,
        background:args.background},context.signal) as {bytes:Uint8Array;mimeType:string;metadata:Fields};
      const filename=name+'-'+result.metadata.page+'-'+args.imageMode+(result.mimeType==='image/png'?'.png':'.bin');
      return () => ({...this.resources.create(filename,Buffer.from(result.bytes),scope,result.mimeType),
        pdfImage:result.metadata});
    }
    if ([args.rect,args.dpi,args.background,args.occurrenceId].some(value=>value!==undefined))
      throw new Error('请先指定 PDF 图像提取方式 imageMode');
    if (args.resource !== undefined) {
      const asset = await provider.asset(id, string(args.resource, '图像资源'));
      if (!asset || !/^image\//.test(asset.mimeType)) throw new Error('所选资源不是图像');
      return () => this.resources.create(name + '-image', asset.bytes, scope, asset.mimeType);
    }
    const page = args.page ?? 1;
    if (typeof page !== 'number' || !Number.isInteger(page) || page < 1) throw new Error('页码必须是正整数');
    const asset = await provider.render(id, page, context.signal);
    return () => this.resources.create(name + '-page-' + page + '.png', asset.bytes, scope, asset.mimeType);
  }

  private async withSavedDocument<T>(path: string, signal: AbortSignal,
    read: (entry: { id: string; name: string; path: string; format: Format; version: string }, engine: DocumentEngine) => Promise<T>) {
    signal.throwIfAborted();
    const bytes = this.files.readFileSync(path);
    const name = basename(path);
    const signature = bytes.subarray(0, 8);
    const format = documentFormat(name, signature);
    if (!format) throw new Error('支持 DOCX、XLSX、PPTX、PDF 文档');
    const provider = this.provider(format);
    if (!provider.probe(name, signature)) throw new Error('引擎不支持此文档格式');
    const id = randomUUID();
    try {
      await provider.open({ id, name, path, bytes, history: [], cursor: 0, cleanCursor: 0 });
      signal.throwIfAborted();
      const version = versionOf(bytes);
      const result = await read({ id, name, path, format, version }, provider);
      signal.throwIfAborted();
      if (format === 'pdf' && versionOf(this.files.readFileSync(path)) !== version) throw new Error('磁盘 PDF 已变更，请重新读取');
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
  async command(id: string, args: Fields, fromAgent = false): Promise<unknown> {
    return this.changeDocument(id, args, fromAgent);
  }

  async editPdf(id: string, args: Fields, fromAgent = false): Promise<unknown> {
    if (this.get(id).format !== 'pdf') throw new Error('请选择 PDF 文档');
    if (!Number.isSafeInteger(args.revision) || Number(args.revision) < 0) throw new Error('请先读取当前 PDF 版本');
    return this.changeDocument(id, args, fromAgent, true);
  }

  private async legacyEdit(entry: DocumentEntry, input: unknown): Promise<Fields> {
    const supplied = nativeDocumentCommand(input);
    const nested = supplied.kind === 'document.batch' && Array.isArray(supplied.commands) ? supplied.commands : [supplied];
    if (nested.some(item => item && typeof item === 'object' && item.kind === 'word.applyComparisonEdits')) {
      throw new Error('请从文档比对中选择要合并的差异');
    }
    if (nested.some(item => item && typeof item === 'object' && item.kind === 'workbook.importWorksheet')) {
      throw new Error('请选择要跨文件复制的现有工作表。');
    }
    const proposed = supplied.kind === 'word.mergeComparison'
      ? record((await this.compareDocx(entry, supplied, true)).content, 'DOCX 比对合并命令')
      : supplied.kind === 'workbook.copyWorksheetFrom' ? await this.copyWorkbookSheet(entry,supplied) : supplied;
    if (entry.format === 'docx') return withWordCommandDates(proposed);
    if (entry.format === 'xlsx' && proposed.kind === 'document.batch') return { ...proposed, revisionIdentity: {
      guid: '{' + randomUUID().toUpperCase() + '}', dateTime: now(), author: 'mokrew',
    } };
    return proposed;
  }

  private async changeDocument(id: string, args: Fields, fromAgent: boolean, pdfEditor = false): Promise<unknown> {
    const execute = () => this.applyChange(id, args, fromAgent, pdfEditor);
    // This adapter can confirm a frozen prefix while later appends are live.
    if (this.get(id).format === 'pdf') return this.sessions.run(id, execute);
    return this.sessions.edit(id, args, fromAgent, execute);
  }

  private async applyChange(id: string, args: Fields, fromAgent: boolean, pdfEditor = false): Promise<unknown> {
    const entry = this.get(id);
    if (entry.format==='pdf' && (args.signedRevision!==undefined || args.view==='signed-revision'))
      throw new Error('PDF 签名历史修订只允许查看。');
    if (entry.mode !== 'edit' && !fromAgent) throw new Error('文档处于只读模式');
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
    if (args.revision !== undefined && args.revision !== entry.revision) {
      if (entry.format==='pdf') throw Object.assign(new Error('请先读取当前文档版本。PDF 会话 '+entry.id+
        ' 当前 revision 为 '+entry.revision+'，请重查目标后合并修改。'),{code:'PDF_SESSION_CONFLICT',revision:entry.revision});
      throw new Error('请先读取当前文档版本');
    }
    const native = await this.engine(entry);
    const verify = this.sessions.guard(entry, native);
    if (args.binding !== undefined && args.binding !== this.sessions.generation(id)) throw new Error('文档绑定已变更，请重新读取');
    const sealed = entry.protectedHistory;
    const protectHistory = entry.format === 'pdf' && (!!sealed || !!entry.password
      && (await native.project(id, {view:'security'}) as {writable?: boolean}).writable === true);
    if (this.get(id).revision !== entry.revision) throw new Error('文档版本已更改');
    let cursor = entry.cursor;
    const history = [...this.history(entry)];
    const verb = args.direction;
    let rollback:(()=>boolean)|undefined;
    let pdfChange:Fields|undefined;
    let transaction:PdfTransaction|undefined;
    let clean = entry.cleanCursor;
    verify(this.get(id));
    if (verb === 'undo') {
      if (!native.undo(id)) return this.view(entry);
      cursor -= 1;
    } else if (verb === 'redo') {
      if (!native.redo(id)) return this.view(entry);
      cursor += 1;
    } else {
      let change = pdfEditor ? record(args.edit, 'PDF 编辑操作') : await this.legacyEdit(entry, args.command);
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
      verify(this.get(id));
      const result = native.apply(id, change);
      if (result && typeof result === 'object' && 'changed' in result && result.changed === false) return this.view(entry);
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
            ...(!protectHistory ? {replay:{version:1,digest:pdfReplayDigest(id,cursor,replay)}} : {})};
        }
      } catch(error) {
        if (entry.format==='pdf' && !rollback?.()) { native.close(id); this.forgetLive(id); }
        throw error;
      }
      if (clean > cursor) clean = -1;
      history.splice(cursor, history.length - cursor, replay);
      cursor += 1;
    }
    let next = sealed;
    let recoveryBase = entry.recoveryBase;
    let updated: ReturnType<Documents['view']>;
    try {
      recoveryBase = cursor !== clean ? recoveryBase ?? this.keepBase(this.bytes(entry)) : undefined;
      if (protectHistory && history.length && (!sealed || verb !== 'undo' && verb !== 'redo')) {
        next = {credential:this.credentials.put(JSON.stringify({id,commands:history})),length:history.length};
      }
      updated = this.update(id, entry.revision, item => {
        item.cursor = cursor;
        item.cleanCursor = clean;
        if (verb !== 'undo' && verb !== 'redo') item.lineage = branchHistory(entry, cursor);
        item.history = next ? [] : history;
        if (transaction) {
          item.pdfTransactions=Array.from({length:cursor-1},(_,i)=>entry.pdfTransactions?.[i]??null);
          item.pdfTransactions.push(transaction);
        }
        item.recoveryBase = recoveryBase;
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
    if (sealed && next !== sealed) this.credentials.remove(sealed.credential);
    if (recoveryBase !== entry.recoveryBase) this.releaseBase(entry.recoveryBase);
    return pdfChange ? {...updated,pdfChange} : updated;
  }

  private async copyWorkbookSheet(destination: DocumentEntry, command: Fields): Promise<Fields> {
    const source = this.get(string(command.sourceId,'来源工作簿 ID'));
    const sheet = string(command.sheetId,'来源工作表 ID');
    if (source.id===destination.id || source.format!=='xlsx' || destination.format!=='xlsx' || source.workspaceId!==destination.workspaceId
        || source.sessionId!==destination.sessionId || source.homeWorkspaceId!==destination.homeWorkspaceId) {
      throw new Error('请选择当前会话内的另一个 Excel 工作簿。');
    }
    if (command.sourceRevision!==source.revision) throw new Error('来源工作簿已更改，请重新开始复制。');
    const provider = await this.engine(source);
    const transfer = await provider.project(source.id,{ view:'sheet-copy-package',sheet });
    if (this.get(source.id).revision!==source.revision || this.get(destination.id).revision!==destination.revision) {
      throw new Error('工作簿在复制期间已更改，请重新开始复制。');
    }
    return { kind:'workbook.importWorksheet',transfer:record(transfer,'原生工作表'),
      ...(typeof command.name==='string' ? { name:command.name } : {}) };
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
        const current = readWordVersion(this.tools.path(context, origin), this.files);
        disk = current.state === 'available' ? { state: current.state, file: current.file } : { state: current.state };
      } catch { disk = { state: 'unreadable' } }
    }
    const previous = historyFormat(entry.format) && entry.path && this.wordBackups.read(entry.path);
    return {
      source, disk, ...(previous && previous.state === 'available' ? { backup: previous.file } : {}),
      loadedVersion: entry.version, revision: entry.revision, dirty: entry.cursor !== entry.cleanCursor,
      conflict: Boolean(entry.path && (disk.state !== 'available' || disk.file.version !== entry.version)),
    };
  }

  private async compareWordFileVersion(entry: DocumentEntry, request: Fields, context: ToolContext) {
    if (entry.format !== 'docx' || !entry.path) throw new Error('此文档没有可比对的磁盘版本');
    const disk = readWordVersion(this.tools.path(context, entry.path), this.files);
    if (disk.state !== 'available') throw new Error('磁盘文件不可读取。可以保存当前文档的审阅副本。');
    if (request.version !== undefined && request.version !== disk.file.version) throw new Error('磁盘版本已再次变化，请重新比对');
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
      if (current.revision !== entry.revision || current.path !== entry.path || current.version !== entry.version)
        throw new Error('编辑器中的版本已变更，请重新比对');
      const final = readWordVersion(entry.path, this.files);
      if (final.state !== 'available' || final.file.version !== disk.file.version)
        throw new Error('磁盘版本已再次变化，请重新比对');
      return { document: this.view(entry),
        reference: { name: basename(entry.path), revision: 0, version: disk.file.version, modifiedAt: disk.file.modifiedAt }, content };
    } finally { engine.close(versionId) }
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

  async savePdfConversion(id:string, target:string, request:Fields, signal:AbortSignal) {
    const entry=this.get(id);
    const format=request.format;
    if (entry.format!=='pdf' || (format!=='docx' && format!=='xlsx' && format!=='pptx' && format!=='pdf')
      || (format==='pdf' && (request.replaceVersion!==undefined || request.copy!=='pdf-ocr-copy'))
      || (format!=='pdf' && request.copy!=='pdf-office-conversion')
      || extname(target).toLowerCase()!=='.'+format || target===entry.path) throw new Error('请选择匹配转换格式的独立输出文件。');
    const current=()=>{
      signal.throwIfAborted();
      if(this.get(id).revision!==request.revision) throw new Error('PDF 已修改，请刷新文件并重新选择页码。');
      if(!this.files.existsSync(target)) return;
      const stat=this.files.statSync(target);
      if(!stat.isFile()) throw new Error('输出位置不是普通文件。');
      return {version:versionOf(this.files.readFileSync(target)),mode:stat.mode & 0o777};
    };
    const previous=current();
    if(request.inspect===true) return {path:target,version:previous?.version};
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
    const converted=format==='pdf'
      ? await this.withPdfOutput(entry,'active',signal,reader=>this.searchablePdfCopy(reader,request,signal))
      : await this.withPdfOutput(entry,'active',signal,reader=>
        this.convertPdfOffice(entry,reader,format,request.pages,context,request.pdfCellMode,request.pdfLayout));
    const {bytes}=converted;
    // Publish only after the output reader has rechecked the source AST.
    check();
    if(previous) this.files.atomicWrite(target,bytes,previous.mode,check);
    else this.files.atomicWriteNew(target,bytes);
    return {path:target,name:basename(target),size:bytes.length,version:versionOf(Buffer.from(bytes)),
      ...('written' in converted?{written:converted.written}:{})};
  }

  async saveOfficeCopy(id: string, target: string, kind: 'word-backup' | 'word-reviewed' | 'word-conformance' | 'xlsx-backup' | 'pptx-backup',
    request: Fields, signal: AbortSignal) {
    const entry = this.get(id);
    const format = kind === 'xlsx-backup' ? 'xlsx' : kind === 'pptx-backup' ? 'pptx' : 'docx';
    if (entry.format !== format || documentFormat(target) !== format
      || extname(target).toLowerCase() !== extname(entry.name).toLowerCase()) {
      throw new Error('副本须使用与原文件相同的 Office 封装类型');
    }
    if (entry.revision !== request.revision) throw new Error('当前文档已变更，请重新打开这项操作');
    let bytes: Buffer | undefined;
    if (kind === 'word-backup' || kind === 'xlsx-backup' || kind === 'pptx-backup') {
      if (!entry.path) throw new Error('此来源没有磁盘备份');
      if (kind === 'xlsx-backup' && target === entry.path) throw new Error('请选择独立的工作簿副本路径');
      if (kind === 'pptx-backup' && target === entry.path) throw new Error('请选择独立的演示文稿副本路径');
      const snapshot = this.wordBackups.read(entry.path);
      if (snapshot.state !== 'available' || snapshot.file.version !== request.version) throw new Error('备份已变更，请刷新后选择');
      bytes = snapshot.bytes;
    } else if (kind === 'word-conformance') {
      const engine = await this.engine(entry);
      await engine.project(id, { view: 'word-conformance-conversion', target: request.conformance,
        publish: (converted: Uint8Array) => { bytes = Buffer.from(converted) } }, signal);
      if (!bytes) throw new Error('文档含有无法转换的兼容功能，请查看一致性转换报告。');
    } else bytes = await this.serialized(id);
    signal.throwIfAborted();
    const current = this.get(id);
    if (current.revision !== entry.revision || current.version !== entry.version || current.path !== entry.path) {
      throw new Error('当前文档已变更，请重新打开这项操作');
    }
    this.files.atomicWriteNew(target, bytes);
    return { path: target, name: basename(target), size: bytes.length, version: versionOf(bytes) };
  }

  async save(id: string, target?: string, context?: ToolContext): Promise<ReturnType<Documents['view']>> {
    const execute = () => this.saveInSession(id, target, context);
    return this.get(id).format === 'pdf' ? this.sessions.snapshot(id, execute) : this.sessions.run(id, execute);
  }
  private async saveInSession(id: string, target?: string, context?: ToolContext): Promise<ReturnType<Documents['view']>> {
    const entry = this.get(id);
    const destination = target ?? entry.path;
    if (!destination) throw new Error('请为资源副本选择保存路径');
    const path = context ? this.tools.path(context, destination, { mode: 'write' }) : destination;
    const extension = entry.format === 'pdf' ? '.pdf' : extname(entry.name).toLowerCase();
    if (path !== entry.path && extname(path).toLowerCase() !== extension)
      throw new Error('另存路径须使用相同格式');
    const engine = await this.engine(entry);
    const saveId = randomUUID();
    const binding = this.engines.get(id);
    const assertSaveRevision = () => {
      const latest = this.get(id);
      if (this.engines.get(id) !== binding || latest.revision !== entry.revision || latest.path !== entry.path || latest.version !== entry.version
        || this.engines.get(id)?.provider !== engine || this.formatEngine(entry.format) !== engine) {
        throw new Error('当前文档已变更，请重新保存');
      }
    };
    assertSaveRevision();
    if (entry.format === 'pptx' && path === entry.path) engine.editable(id);
    const session = this.engines.get(id)!;
    const publication = this.pdfPublications.get(session);
    const snapshotHistory = entry.format==='pdf' ? this.history(entry).slice(0,entry.cursor) : undefined;
    const bytes = Buffer.from(await engine.serialize(id, this.historyLength(entry) === 0, { saveId }));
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
    const current = historyFormat(entry.format) && path === entry.path ? readWordVersion(path, this.files) : undefined;
    const externalChange = () => {
      const error = new Error('磁盘文件已外部修改，请选择另存或重新打开');
      const code = entry.format === 'docx' ? wordSaveConflictCode : entry.format === 'xlsx' ? xlsxSaveConflictCode
        : entry.format === 'pptx' ? pptxSaveConflictCode : entry.format === 'pdf' ? pdfSaveConflictCode : undefined;
      return code ? Object.assign(error, { code }) : error;
    };
    if (path === entry.path) {
      const matches = current ? current.state === 'available' && current.file.version === entry.version
        : found && versionOf(this.files.readFileSync(path)) === entry.version;
      if (!matches) throw externalChange();
    }
    if (current && entry.cleanCursor === entry.cursor) return this.view(entry);
    if (path !== entry.path && found) throw new Error('另存目标已存在');
    const hash = versionOf(bytes);
    const wordBackup = current?.state === 'available' && current.file.version !== hash
      ? this.wordBackups.stage(current.bytes) : undefined;
    const pending = { hash, path, saveId, revision: entry.revision, node: historyNode(entry), cursor: entry.cursor, ...(wordBackup ? { wordBackup } : {}) };
    try {
      if (wordBackup) {
        const latest = readWordVersion(path, this.files);
        if (latest.state !== 'available' || latest.file.version !== entry.version) throw externalChange();
      }
      this.update(id, latest.revision, item => { item.pending = pending });
    }
    catch (error) {
      if (wordBackup) this.wordBackups.settle(path, wordBackup, false);
      throw error;
    }
    try {
      if (path === entry.path) {
        const mode = current?.state === 'available' ? current.mode : this.files.statSync(path).mode & 0o777;
        if (entry.format === 'pdf') {
          // Another application can replace the source while the staged PDF
          // is being written. Recheck after fsync, immediately before rename.
          this.files.atomicWrite(path, bytes, mode, () => {
            if (!this.files.existsSync(path) || versionOf(this.files.readFileSync(path)) !== entry.version)
              throw externalChange();
            for (const companion of entry.pdfXrefCompanions ?? []) this.checkPdfCompanion(companion);
          });
        } else this.files.atomicWrite(path, bytes, mode);
      } else this.files.atomicWriteNew(path, bytes, 0o644);
    } catch (error) {
      this.get(id);
      throw error;
    }
    const result = this.get(id);
    if (result.path !== path || result.version !== hash || result.cleanCursor !== pending.cursor
      || historyNode(result, result.cleanCursor) !== pending.node || this.engines.get(id) !== binding
      || this.formatEngine(entry.format) !== engine) throw externalChange();
    // Acknowledge the compiled cursor before a queued edit can advance the live AST.
    // XLSX saved to a new path reopens from the persisted cursor on the next access.
    if (entry.format==='pdf') {
      this.pdfPublications.set(session,{});
      engine.saved(id, entry.cursor, saveId);
    } else if (entry.format !== 'xlsx' || result.path === entry.path) engine.saved(id, undefined, saveId);
    return this.view(result);
  }
  async saveProtectedOfficeCopy(id: string, target: string, password: string, revision: unknown, signal: AbortSignal) {
    const entry = this.get(id);
    if (documentFormat(target) !== entry.format
      || !/\.(?:docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(target)
      || extname(target).toLowerCase() !== extname(entry.name).toLowerCase())
      throw new Error('受保护副本须使用与原文件相同的 Office 封装类型');
    if (revision !== undefined && revision !== entry.revision) throw new Error('原文档已变更，请重新打开保护设置');
    if (!password || password.length > 255) throw new Error('打开密码长度须为 1 至 255 个字符');
    if (this.files.existsSync(target)) throw new Error('目标文件已存在，请选择另一个名称');
    const bytes = await (await this.engine(entry)).serialize(id, false, { password });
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

  async protectPdf(id: string, args: Fields, context: ToolContext) {
    const initial = this.get(id);
    if (initial.format !== 'pdf' || initial.revision !== args.revision) throw new Error('PDF 已变更，请重新打开保护设置');
    const target = this.tools.path(context, args.path);
    if (extname(target).toLowerCase() !== '.pdf') throw new Error('请使用 .pdf 扩展名保存受保护副本');
    if (this.files.existsSync(target)) throw new Error('目标文件已存在，请选择另一个名称');
    const protector = this.protector?.();
    if (!protector) throw new Error('PDF 保护引擎不可用');
    const permissions = args.permissions;
    if (!Array.isArray(permissions) || permissions.length > pdfAccessPermissions.length
      || permissions.some(value => !pdfAccessPermissions.includes(value)) || typeof args.encryptMetadata !== 'boolean') {
      throw new Error('PDF 保护设置无效');
    }
    const base = {
      currentPassword: args.currentPassword === undefined ? undefined : documentPassword(args.currentPassword),
      permissions: permissions as PdfAccessPermission[], encryptMetadata: args.encryptMetadata,
    };
    let settings: PdfProtectionSettings;
    if (args.method === 'certificate') {
      if (!Array.isArray(args.recipients) || !args.recipients.length || args.recipients.length > 32)
        throw new Error('请选择 1 至 32 个收件人证书。');
      settings = { ...base, method:'certificate',
        certificates:args.recipients.map(path => this.pdfCertificateFile(path, context, /\.(?:cer|crt|der|pem)$/iu, 512 * 1024)) };
    } else if (args.method === undefined || args.method === 'password') {
      settings = { ...base, userPassword:documentPassword(args.userPassword), ownerPassword:documentPassword(args.ownerPassword) };
    } else throw new Error('PDF 保护方式无效');
    await this.engine(initial);
    context.signal.throwIfAborted();
    const protectedCopy = await protector.protectPdf(id, settings);
    context.signal.throwIfAborted();
    const latest = this.get(id);
    if (latest.revision !== initial.revision || latest.version !== initial.version || latest.path !== initial.path
      || initial.path && (!this.files.existsSync(initial.path) || versionOf(this.files.readFileSync(initial.path)) !== initial.version)) {
      throw new Error('原 PDF 已变更，请重新打开后保存受保护副本');
    }
    try { this.files.atomicWriteNew(target, protectedCopy) }
    catch (error) {
      if (error instanceof Error && 'code' in error && error.code === 'EEXIST')
        throw new Error('目标文件已存在，请选择另一个名称');
      throw error;
    }
    return { path: target, name: basename(target), size: protectedCopy.length };
  }

  async download(id: string, context?: ToolContext): Promise<ReturnType<Resources['describe']>> {
    const entry = this.get(id);
    if (entry.pdfXrefCompanions?.length) throw new Error('此 PDF 需要配套交叉引用文件，请在该文件所在目录保存。');
    const asset = this.resources.create(entry.name, await this.serialized(id),
      context ? this.tools.scope(context) : { workspaceId: entry.workspaceId, sessionId: entry.sessionId });
    return this.resources.describe(asset.id);
  }
  async discard(id: string, revision?: unknown): Promise<{ closed: boolean }> {
    return this.sessions.closeDocument(id, () => this.discardInSession(id, revision));
  }
  private async discardInSession(id: string, revision?: unknown): Promise<{ closed: boolean }> {
    const entry = this.get(id);
    if (revision !== undefined && revision !== entry.revision) throw new Error('文档已被另一个操作修改');
    await this.closeLive(id);
    this.forgetLive(id);
    this.originals.delete(id);
    this.sourceStamps.delete(id);
    const modifyPasswordCredential = this.store.write(next => {
      const current = next.documents?.find(item => item.id === id);
      if (!current || current.revision !== entry.revision) throw new Error('文档已被另一个操作修改');
      const credential = current.modifyPasswordCredential;
      next.documents = (next.documents ?? []).filter(item => item.id !== id);
      return credential;
    });
    this.releaseBase(entry.recoveryBase);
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
    this.originals.clear();
    this.sourceStamps.clear();
  }
  private async closeLive(id: string): Promise<void> {
    const record = this.engines.get(id);
    if (!record) return;
    await record.ready.catch(() => undefined);
    record.pdfAccess?.close();
    if (record.provider === this.formatEngine(record.format)) record.provider.close(id);
  }

  private installTools(): void {
    const text = { type: 'string' };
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
        throw new ToolExecutionError(error, { ok: false, text: error instanceof Error ? error.message : String(error), views: [view] });
      }
    };
    const createDocument = (args: Record<string, unknown>, context: ToolContext) => {
      const path = this.tools.path(context, args.path, { mode: 'write' });
      const format = extname(path).slice(1).toLowerCase();
      const templates = {
        docx: () => this.createDocx?.()?.createBlankDocx(),
        xlsx: () => this.createXlsx?.()?.createBlankXlsx(),
        pptx: () => this.createPptx?.()?.createBlankPptx(),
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
    this.tools.register(tool('document_create', '按本地目标路径新建 DOCX、XLSX、PPTX 或 PDF，不覆盖已有文件。PDF 可从工作区内已保存的模板生成。', {
      path: text, templatePath: text, templateVersion: { type: 'string', description: '回传预演中的模板版本，拒绝过期模板。' },
      pdfRecovery: { type:'string',enum:['zero-offset'], description:'显式隔离 PDF 经典表中的零偏移对象。先用 templatePath 和 previewOnly 预演并核对丢失风险，再传入 templateVersion 编译独立副本。' },
      previewOnly: { type: 'boolean', description: '只检查 PDF 初始 AST 的根、页面、尺寸和资源，不写入文件。' },
    }, ['path'], createDocument));
    this.tools.register(tool('document_open', '打开实际 DOCX、XLSX、PPTX 或 PDF，返回文档会话 ID。', {
      path: text, resource: text,
    }, [], (args, context) => {
      return this.tools.plan(context, true, async () => {
        const value = await this.open(context.callId === undefined ? args : { path: args.path, resource: args.resource }, context);
        return { ok: true, text: JSON.stringify(value), value, views: [{ type: 'document', resource: value.id, name: value.name, path: value.path }] };
      });
    }, true));
    this.tools.register(tool('document_read', '按 id 阅读当前文档，或按 path 阅读已保存的文件。用 word、pdf、pptx 或 xlsx 指定 AST 范围。', {
      id: text, path: text, page: { type: 'integer' }, word: wordReadSelectorSchema, pdf: pdfReadSelectorSchema,
      pptx: pptxReadSelectorSchema, xlsx: xlsxAgentSelectorSchema,
    }, [], (args, context) => {
      const { entry, path, view } = target(args, context);
      const readRequest = (format: Format) => {
        if (args.view !== undefined) throw new Error(format.toUpperCase() + ' document_read 请指定 AST 范围');
        return astRequest(format, args);
      };
      return { canRetry: true,
        execute: () => withTarget(view, async () => {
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
            : entry ? await this.preview(entry.id, readRequest(entry.format), context.signal)
            : await this.withSavedDocument(this.documentReadPath(context,path!), context.signal, async ({ id, ...document }, provider) => ({
              document: { ...document, source: 'disk' }, content: document.format === 'pdf' ? await pdfQuery({id,...document},provider)
                : await provider.project(id, readRequest(document.format), context.signal),
            }));
          return { ok: true, text: JSON.stringify(content), value: content, views: [view],
            ...(transientPdf?{transientPdf:true as const}:{}) };
        }),
      };
    }, true));
    this.tools.register(tool('document_render', '按 id 或本地 path 渲染 PDF 页或 Office 文档内的图像资源。', {
      id: text, path: text, page: { type: 'integer' }, resource: text,
      imageMode: {type:'string',enum:['encoded','decoded','placement','page'],
        description:'PDF 原始编码流、固有尺寸解码图、实例所在可见区域（含页面内容）或页面。前三种从 document_read objects 取得 resourceId 传给 resource。'},
      occurrenceId:{type:'string',description:'仅 placement 必填，取自同一快照中的图像实例。'},
      rect:{type:'array',items:{type:'number'},description:'page 可选区域，显示页左下角为原点的 [左,下,右,上]，单位为点。'},
      dpi:{type:'number',description:'placement 和 page 每英寸像素数，默认 144。'},
      background:{type:'string',enum:['transparent','white']},
      snapshot: {type:'string',description:'指定 imageMode 或 resource 时必填，传入 document_read 的同版 snapshot。'},
    }, [], (args, context) => {
      const { entry, path, view } = target(args, context);
      return { canRetry: true, execute: () => withTarget(view, async () => {
        const render = async (source: {id:string;path?:string;name:string;format:Format;version:string;revision?:number;dirty?:boolean},
          provider:DocumentEngine) => {
          const identity = source.format === 'pdf' ? pdfSnapshotIdentity(source,pdfActor(context)) : undefined;
          if (identity && (args.resource !== undefined || args.imageMode !== undefined || args.snapshot !== undefined) && args.snapshot !== identity.snapshot) {
            throw new Error('请用当前 PDF 快照读取图像');
          }
          const image = await this.renderImage(source,provider,args,context);
          if (entry && identity && document(args,context).revision !== source.revision) throw new Error('PDF 渲染期间版本已变化');
          return { image, format:source.format, identity };
        };
        const rendered = entry ? await render(this.view(document(args,context)),await this.engine(entry))
          : await this.withSavedDocument(this.documentReadPath(context,path!),context.signal,render);
        context.signal.throwIfAborted();
        const published=rendered.image();
        const detail='pdfImage' in published ? {pdfImage:published.pdfImage} : undefined;
        return { ok: true, text: detail?JSON.stringify({name:published.name,...detail}):published.name, resources: [published.id],
          summary: { name: view.name, format: rendered.format, ...rendered.identity, ...detail }, views: [view] };
      }) };
    }, true));
    const editDocument = (args: Record<string, unknown>, context: ToolContext) => {
      const value = document(args, context);
      if ((args.command === undefined) === (args.edit === undefined)) throw new Error('请选择一种文档编辑操作');
      const command = args.command === undefined ? undefined : nativeDocumentCommand(args.command);
      const revision = args.revision;
      if ((value.shared || value.format === 'pdf' || context.callId !== undefined || command === undefined || revision !== undefined)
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
        const result = command === undefined
          ? await this.editPdf(value.id, { edit: record(args.edit, 'PDF 编辑操作'), revision,requestId:args.requestId }, true)
          : await this.command(value.id, { command, revision,requestId:args.requestId }, true);
        return { ok: true, text: JSON.stringify(result), value: result, views: [view], ...sensitive };
      }), [target ? { kind: 'file', value: target } : { kind: 'operation', value: value.id, label: value.name }]);
    };
    this.tools.register(tool('document_edit', '将格式支持的编辑操作交给与图形端共用的 Editor。DOCX、XLSX、PPTX 使用 command，PDF 对象编辑支持 edit。', {
      id: text, command: nativeDocumentCommandSchema, edit: pdfEditSchema,
      previewOnly:{type:'boolean',description:'PDF edit 可先生成候选 AST，返回影响页、节点、编译可行性与警告，不改变当前版本。'},
      previewPage:{type:'integer',minimum:1,description:'预演时可选的候选页渲染页号。'},
      requestId: {type:'string',description:'PDF 可为一次编辑指定唯一请求标识。响应丢失时用相同标识、修订和操作重试。',maxLength:128},
      revision: { type: 'integer', minimum: 0, description: '使用 document_read 返回的当前 revision，防止基于过期选区写入。' },
    }, ['id', 'revision'], editDocument));
    this.tools.register(tool('document_save', '核对版本后写回本机原文件，或另存为同格式本地文件，并返回保存路径。', {
      id: text, path: text, revision: { type: 'integer', minimum: 0 },
    }, ['id'], (args, context) => {
      const value = document(args, context);
      const path = args.path === undefined ? value.path : args.path;
      if (path === undefined) throw new Error('请为资源副本选择保存路径');
      const target = this.tools.path(context, path, { mode: 'write' });
      const view = target === value.path ? documentView(value)
        : { type: 'file' as const, resource: target, name: basename(target), path: target };
      return this.tools.plan(context, false, () => withTarget(view, async () => {
        const expected = args.revision ?? (value.format === 'pdf' ? value.revision : undefined);
        if (expected !== undefined && document(args, context).revision !== expected) throw new Error('当前文档版本已变化，请重新读取');
        const result = await this.save(value.id, target);
        return { ok: true, text: JSON.stringify(result), value: result,
          views: [{ type: 'document', resource: result.id, name: result.name, path: result.path }] };
      }), [{ kind: 'file', value: target }]);
    }));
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

const documentId = (owner: Documents, args: Fields, signal: AbortSignal) => owner.documentInScope(string(args.id, '文档 ID'),
  args.session === undefined && args.homeWorkspace === undefined ? undefined : owner.context(args, signal));

export const documentOperations = {
  'document.open': (owner, args, signal) => owner.open(args, owner.context(args, signal), args.editor === true),
  'document.status': (owner, args, signal) => owner.status(documentId(owner, args, signal), signal,
    args.checkSource === true, args.keepDraft === true),
  'document.preview': (owner, args, signal) => owner.preview(documentId(owner, args, signal), args, signal),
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
  'document.resource': (owner, args, signal) => owner.previewResource(documentId(owner, args, signal), string(args.resource, '文档资源'), args.revision),
  'document.mode': (owner, args, signal) => owner.mode(documentId(owner, args, signal), args.edit === true,
    args.modifyPassword, args.revision, signal),
  'document.command': (owner, args, signal) => owner.command(documentId(owner, args, signal), args),
  'document.pdfEdit': (owner, args, signal) => owner.editPdf(documentId(owner, args, signal), args),
  'document.save': (owner, args, signal) => {
    const id = documentId(owner, args, signal);
    if (args.copy === 'pdf-office-conversion' || args.copy === 'pdf-ocr-copy') {
      const path=owner.tools.path(owner.context(args,signal),args.path);
      return owner.savePdfConversion(id,path,args,signal);
    }
    if (args.copy === 'word-backup' || args.copy === 'word-reviewed' || args.copy === 'word-conformance'
      || args.copy === 'xlsx-backup' || args.copy === 'pptx-backup') {
      if (args.path === undefined) throw new Error('请先选择保存副本的位置');
      return owner.saveOfficeCopy(id, owner.tools.path(owner.context(args, signal), args.path), args.copy, args, signal);
    }
    if (args.password !== undefined) {
      if (args.path === undefined) throw new Error('请为受保护副本选择保存路径');
      const path = owner.tools.path(owner.context(args, signal), args.path);
      return owner.saveProtectedOfficeCopy(id, path, documentPassword(args.password), args.revision, signal);
    }
    const context = owner.context(args, signal);
    return owner.save(id, args.path === undefined ? undefined : string(args.path, '保存路径'), context);
  },
  'document.download': (owner, args, signal) => owner.download(documentId(owner, args, signal)),
  'document.discard': (owner, args, signal) => owner.discard(documentId(owner, args, signal), args.revision),
} satisfies Operations<Documents>;

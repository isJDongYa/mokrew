import { type Binding, DocumentSessions, astRequest, branchHistory, historyNode } from './document-session.js';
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
import { createHash, hash as cryptoHash, randomUUID } from 'node:crypto';
import { basename, dirname, extname, isAbsolute, join } from 'node:path';
import type { Resources } from '@mokrew/growth.resources/resources';
import { now, optionalString, record, string } from '@mokrew/contracts/schema';
import type { State } from '@mokrew/contracts/schema';
import { hasPresentationReferences, PptxEditorUse } from './pptxEditorUse.js';
import type { Store } from '@mokrew/storage';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { pptxSelectionReply, sessionOwner, tool, ToolExecutionError } from '@mokrew/contracts/tool';
import type { ToolContext } from '@mokrew/contracts/tool';
import { PdfCertificateRegistry } from './pdf-certificates.js';
import { readWordVersion, WordFileBackups } from './word-versions.js';
import { convertPdfToPptx } from './pdfPptxConversion.js';
import { convertPdfToDocx } from './pdfDocxConversion.js';
import { convertPdfToXlsx } from './pdfXlsxConversion.js';
import { readOfficeSelection } from './reference-selection.js';

type Fields = Record<string, unknown>;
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
const pdfReadSelectorSchema = {
  type: 'object',
  required: ['scope'],
  properties: {
    scope: { type: 'string', enum: ['overview', 'page', 'content-stream', 'node', 'object'],
      description: '读取当前 PDF AST。page 返回页面和内容流引用，content-stream 分页读取操作，node 读取稳定节点 ID，object 查看原生间接对象。' },
    page: { type: 'integer', minimum: 1, description: 'scope=page 时必填，第一页为 1。' },
    objectNumber: { type: 'integer', minimum: 1, description: 'content-stream 或 object 的对象号。' },
    generationNumber: { type: 'integer', minimum: 0, description: 'PDF 对象代号，默认为 0。' },
    nodeId: { type: 'string', description: 'scope=node 时必填，使用当前 AST 返回的节点 ID。' },
    offset: { type: 'integer', minimum: 0, description: '使用上次返回的 nextOffset 继续。' },
    limit: { type: 'integer', minimum: 1, maximum: 100 },
  },
  additionalProperties: false,
};
const nativeDocumentCommandSchema = {
  type: 'object',
  required: ['kind'],
  properties: {
    kind: { type: 'string', pattern: commandKind.source,
      description: '原生命令类型，例如 word.setRunFormat、sheet.setCell、presentation.insertTextToken 或 pdf.replaceText。presentation.formatTextRange 的 style.fontSize 使用磅，传 null 可单独清除字号并恢复继承。PDF 正文替换使用当前 AST 或页面预览返回的 editTarget。' },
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
      description: 'PDF Editor operation such as replaceText, setTextStyle, setTextBlockGeometry or setImagePlacement. Use batch with edits for one atomic edit.' },
    pageNumber: { type: 'integer', minimum: 1 },
    target: { type: 'object', description: 'The PDF object or text target returned by document_read. Use the current AST node and revision.' },
  },
  additionalProperties: true,
};
const pptxReadSelectorSchema = {
  type: 'object',
  description: '按需读取 PPTX 的当前 AST。形状和单页使用幻灯片 ID 或页码。公式子式、表格、文本、图表数据、图示、单页批注、母版和版式可翻页读取。template 查询版式槽位和匹配状态，capabilities 查询对象限制，quality 检查页面，styles 按非空文字段统计字体、字号和颜色。',
  properties: {
    scope: { type: 'string', enum: ['overview', 'slides', 'slide', 'shape', 'text', 'math', 'table', 'chart', 'notes', 'timing', 'playback', 'comments', 'resources', 'auxiliary-master', 'master', 'model3d', 'diagram', 'search', 'quality', 'region', 'capabilities', 'template', 'styles', 'layout', 'comparison', 'delivery', 'plan'] },
    timeMs: { type: 'integer', minimum: 0, maximum: 86400000, description: '仅 playback。相对本次进入该页的毫秒数，扣除暂停时间。' },
    history: { type: 'array', maxItems: 512, description: 'playback 需要当前 snapshot、时刻与本次进入该页后的所有触发事件。无操作时传空数组。其他读取范围返回作者设计。',
      items: { type: 'object', additionalProperties: false, required: ['type','atMs'], properties: {
        type: { type: 'string', enum: ['click','shapeClick','mediaBookmark'] }, atMs: { type: 'integer', minimum: 0 },
        shapeId: { type: 'string' }, bookmark: { type: 'string' },
      } } },
    action: { type: 'string', enum: ['fill-template', 'split-table', 'split-text', 'title-styles', 'role-styles'],
      description: 'plan 需要已打开文稿的 snapshot。只返回经过预检的方案，确认后将 command 和当前文稿 revision 交给 document_edit。' },
    pages: { type: 'array', minItems: 1, maxItems: 50, items: { type: 'object', required: ['bindings'], additionalProperties: false, properties: {
      bindings: { type: 'array', minItems: 1, items: { type: 'object', properties: {
        shapeId: { type: 'string' }, slotIndex: { type: 'integer', minimum: 0 }, text: { type: 'string' }, imageResourceId: { type: 'string' },
      }, additionalProperties: false } },
    } }, description: '按当前模板页复制新页。绑定形状 ID 或唯一槽位，填写纯文本或当前 AST 内的图像资源 ID。' },
    requiredShapeIds: { type: 'array', items: { type: 'string' }, uniqueItems: true, description: '模板每页都必须绑定的对象。' },
    maxHeight: { type: 'integer', minimum: 1, description: '续页内容可用高度，单位 EMU，表格包含重复表头。' },
    maxLines: { type: 'integer', minimum: 1, description: 'split-text 每页行数上限，按原生段落与列表项分页。' },
    constraints: { type: 'object', additionalProperties: false, properties: {
      minFontSize: { type: 'number', exclusiveMinimum: 0 }, minScale: { type: 'number', exclusiveMinimum: 0, maximum: 1 },
      maxLines: { type: 'integer', minimum: 1 }, maxHeight: { type: 'integer', minimum: 1 },
    }, description: 'fill-template 排版约束，无法满足时返回冲突和建议，不产生写入命令。' },
    rowsPerPage: { type: 'integer', minimum: 1, description: '表格每页总行数，包含重复表头。' },
    headerRows: { type: 'integer', minimum: 0 }, sectionId: { type: 'string' }, includeHidden: { type: 'boolean' },
    role: { type:'string',enum:['title','subtitle','body','text-box'],description:'role-styles 目标角色，可再指定母版、分节、页面或对象。' },
    exceptions: { type:'array',maxItems:500,items:{ type:'object',properties:{slideId:{type:'string'},shapeId:{type:'string'}},
      required:['slideId','shapeId'],additionalProperties:false },description:'有意保留现有样式的对象。' },
    style: { type: 'object', description: '按角色检查样式。省略时只报告与多数样式的差异。显式指定只改变局部属性。', properties: {
      alignment:{type:'string'}, marginLeft:{type:'number'},marginRight:{type:'number'},indent:{type:'number'},
      lineSpacing:{type:'object',properties:{kind:{type:'string'},value:{type:'number'}},required:['kind','value'],additionalProperties:false},
      fontFamily: { type: 'string' }, fontSize: { type: 'number' }, color: { type: 'string' }, bold: { type: 'boolean' }, italic: { type: 'boolean' },
    }, additionalProperties: false },
    against: { type: 'object', properties: { id: { type: 'string' }, path: { type: 'string' } }, additionalProperties: false,
      description: 'comparison 默认对比最近保存的版本，也可指定另一份已授权稿的 id 或 path。' },
    baselineSnapshot: { type: 'string', description: '比较续页时同时传入上次 baseline.snapshot 和当前稿 snapshot。' },
    ignoreStyles: { type: 'boolean', description: 'comparison 忽略样式差异。' },
    characterOffset: { type: 'integer', minimum: 0, description: 'layout 详情选中一个形状或单元格时返回字符多边形。续读需要原快照。' },
    characterLimit: { type: 'integer', minimum: 1, maximum: 256, description: '一页字符区域数量，默认 64。start、end 使用 UTF-16 偏移。' },
    tablePolicy: { type: 'string', enum: ['fixed', 'grow', 'manual'], description: 'layout 返回实测行框和表格行高建议。grow 可返回需预检的批量编辑命令，默认固定。' },
    compareSaved: { type: 'boolean', description: 'layout 同时对照已保存快照的排版与超出边界的变化。' },
    pointIndex: { type: 'integer', minimum: 0, description: 'chart 或 capabilities 查询图表原生数据点索引，可搭配 seriesIndex。返回候选命令，正式执行前可传 dryRun 预检。' },
    region: { type: 'object', description: 'region 反查需同时传 snapshot 和页码或 slideId。坐标从页面左上角起，默认 EMU。像素模式须提供整页 pixelWidth 和 pixelHeight。按层级返回相交对象框及合并主格。detail 为 true 时测量本机文字范围，复杂排版限制见 limitations。',
      properties: { x: { type: 'number' }, y: { type: 'number' }, width: { type: 'number' }, height: { type: 'number' },
        pixelWidth: { type: 'integer', minimum: 1 }, pixelHeight: { type: 'integer', minimum: 1 } },
      required: ['x', 'y', 'width', 'height'], additionalProperties: false },
    issueKind: { type: 'string', description: 'delivery 汇总交付风险，含字体回退、实测排版及实际输出包的格式诊断。package-format 复用当前版本显式验证结果，区分输入已有问题与编辑后新增问题。未验证时 format.verdict 为 not-validated。quality 只查结构和几何，默认检查所有页面，也可指定 slideId 或 page。重叠只表示文字框相交，实际字形、字体和外部依赖仍需另行检查。',
      enum: ['hidden-slide', 'comments', 'invalid-frame', 'outside', 'overflow', 'bleed', 'text-overlap', 'missing-resource', 'broken-link', 'unsupported', 'incomplete',
        'font-fallback', 'text-overflow', 'render-limitation', 'external-dependency', 'unmeasured', 'unavailable-image', 'accessibility', 'unsupported-font', 'package-format'] },
    range: { type: 'object', description: 'text 查询可传文字范围。按整框或单元格的 UTF-16 偏移，含 start、不含 end，段间换行占一位。',
      properties: { start: { type: 'integer', minimum: 0 }, end: { type: 'integer', minimum: 0 } },
      required: ['start', 'end'], additionalProperties: false },
    snapshot: { type: 'string', description: 'offset 大于 0 时必须回传上次的 snapshot。文稿变化后从第一页重新读取。' },
    cellId: { type: 'string', description: 'table 返回位置 id 与稳定 cellKey。跨插删行列时将 cellKey 作为 cellId 使用，合并格使用 ownerCellKey。text 与表格命令支持相同地址。' },
    slideId: { type: 'string', description: '演示 AST 返回的幻灯片 ID。' },
    shapeId: { type: 'string', description: '当前幻灯片、母版或版式中的形状 ID。model3d 范围可按原生模型 ID 或兼容预览形状 ID 查找源关系。' },
    masterPartPath: { type: 'string', description: 'master 或 auxiliary-master 范围可选。省略时列出对应母版，传入返回的路径可读取该母版的形状。' },
    layoutPartPath: { type: 'string', description: 'master 范围可选。按版式路径查询形状，指定母版或版式并传 detail 可分页查询引用页。' },
    commentId: { type: 'string', description: 'comments 可按 nodeId 或 commentId 读批注或单条回复。按页传 detail 可预览每条的前 3 条回复，按父批注 ID 可分页读取全部回复。' },
    nodeId: { type: 'string', description: '在 diagram 范围按原生图示节点 ID 读取。省略时按图示顺序分页读取可编辑内容。' },
    page: { type: 'integer', minimum: 1 },
    paragraph: { type: 'integer', minimum: 0, description: 'math 或 text 范围的段落序号，从 0 开始。text 可对该段的文字片段分页。' },
    equation: { type: 'integer', minimum: 0, description: 'math 范围的段内公式序号，从 0 开始。省略时列出公式。' },
    address: { type: 'string', maxLength: 447, description: 'chart 范围可传工作表名和地址（如 Review Data!B3）读取嵌入源格。math 范围使用返回的子式地址读取单个节点。节点的 expected 可用于 presentation.setMathSlot。' },
    offset: { type: 'integer', minimum: 0, description: '使用上一页结果的 nextOffset 继续读取。' },
    limit: { type: 'integer', minimum: 1, maximum: 100 },
    customShowId: { type:'string',minLength:1,maxLength:256,description:'在 slides 传 detail:true 先列方案，再传方案 ID 分页读 customShow 和 members。保留原顺序、隐藏页及重复引用。position 是方案序号，page 是原稿页码，未定位时标 unresolved。沿用 snapshot，不能指定单页、形状或 indexOnly:true。' },
    indexOnly: { type:'boolean',description:'仅用于 slides。传 true 可分页读页目录，包含 slideId、nodeId、页码、名称、隐藏状态和源部件路径。续页必须沿用 snapshot。不能与 detail:true 同用。省略时仍返回版式、母版、主题和背景。' },
    detail: { type: 'boolean', description: 'text 范围保留文字直接属性，并用 effective、sources、placeholderSources 给出有效值、继承层级和槽位。overview 范围列出自定义属性名称、ID 和类型。slides 范围同时读取实际放映顺序、方案、分节及计时设置。timing 范围分页读取时间轴节点。shape 范围分页读取当前几何。diagram 范围分页读取原生节点关系。' },
    pathIndex: { type: 'integer', minimum: 0, description: 'shape 范围读取这一条自定义路径的原生命令和坐标。使用路径摘要返回的序号，从 0 开始。' },
    query: { type: 'string', maxLength: 512, description: 'search 搜索正文、表格和备注并返回可定位的命中，timing 按节点名、原生类型或结构路径搜索。' },
    plotIndex: { type:'integer', minimum:0, description:'chart 范围可选，按原生绘图区顺序选取组合图中的一组系列，从 0 开始。' },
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

export interface DocumentEntry {
  lineage?: string[];
  id: string;
  schema?: 1;
  path?: string;
  shared?: true;
  liveSource?: true;
  recoveryBase?: string;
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

interface PptxRequest {
  hash: string;
  result: Promise<unknown>;
  completed: boolean;
}

export class Documents {
  readonly certificates: PdfCertificateRegistry;
  private readonly folder: string;
  private readonly wordBackups: WordFileBackups;
  private readonly sessions = new DocumentSessions<{ format: Format; provider: DocumentEngine; path?: string; ready: Promise<void> }>(format => this.formatEngine(format));
  private readonly engines = this.sessions.bindings;
  // Keep only registration IDs, scoped by the live engine instance.
  // Closing or replacing that engine drops any chance of reuse.
  private readonly pptxImageIds = new WeakMap<object, Map<string, string>>();
  private readonly originals = new Map<string, Buffer>();
  private readonly pptxRequests = new Map<string, { entries: Map<string, PptxRequest>; completed: number }>();
  readonly presentationEditors = new PptxEditorUse();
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
    if (entry.recoveryBase) return this.files.readFileSync(join(this.folder, entry.recoveryBase));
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
    if (!sealed) return entry.history;
    const saved = record(JSON.parse(this.credentials.get(sealed.credential)), '受保护的 PDF 编辑历史');
    if (saved.id !== entry.id || !Array.isArray(saved.commands) || saved.commands.length !== sealed.length)
      throw new Error('受保护的 PDF 编辑历史无效');
    return saved.commands;
  }
  private input(entry: DocumentEntry): OpenDocument {
    this.checkState(entry);
    return { id: entry.id, name: entry.name, path: entry.path, bytes: this.bytes(entry),
      password: entry.password ? this.credentials.get(entry.password) : undefined,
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
        delete document.recoveryBase;
        delete document.peerDiskVersion;
        if (document.format === 'xlsx') for (const peer of next.documents ?? []) {
          if (peer.id !== document.id && peer.format === 'xlsx' && peer.path === pending.path) peer.peerDiskVersion = pending.hash;
        }
      }
      delete document.pending;
      return document;
    });
    if (saved) this.releaseBase(entry.recoveryBase);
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

  private async refreshSource(entry: DocumentEntry): Promise<DocumentEntry> {
    if (!entry.path || entry.pending || entry.cursor !== entry.cleanCursor) return entry;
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
        item.history = [];
        item.cursor = item.cleanCursor = 0;
        delete item.lineage;
        delete item.protectedHistory;
        delete item.recoveryBase;
      });
      if (live && live.provider === this.formatEngine(live.format)) live.provider.close(entry.id);
      this.engines.delete(entry.id);
      this.originals.delete(entry.id);
      if (entry.protectedHistory) this.credentials.remove(entry.protectedHistory.credential);
      this.releaseBase(entry.recoveryBase);
      entry = this.get(entry.id);
    }
    if (!this.originals.has(entry.id)) this.originals.set(entry.id, bytes);
    this.sourceStamps.set(entry.id, stamp);
    return entry;
  }
  private async engine(entry: DocumentEntry, password?: string, recipient?: OpenDocument['pdfRecipient']): Promise<DocumentEngine> {
    const provider = this.provider(entry.format);
    let active = this.engines.get(entry.id);
    if (active?.provider !== provider || entry.format === 'xlsx' && active.path !== entry.path) {
      if (active?.provider === provider) provider.close(entry.id);
      const source = this.input(entry);
      this.originals.set(entry.id, Buffer.from(source.bytes.buffer, source.bytes.byteOffset, source.bytes.byteLength));
      if (password !== undefined) source.password = password;
      if (recipient) source.pdfRecipient = recipient;
      const ready = provider.open(source).then(() => {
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
    }
    try { await active.ready; return active.provider }
    catch (error) {
      if (this.engines.get(entry.id) === active) this.engines.delete(entry.id);
      throw error;
    }
  }

  private view(entry: DocumentEntry) {
    const { lineage: _lineage, history: _history, protectedHistory: _protectedHistory, password: _password, pending: _pending,
      modifyPasswordCredential: _modifyPasswordCredential, pdfXrefCompanions: _pdfXrefCompanions,
      recoveryBase: _recoveryBase, liveSource: _liveSource, peerDiskVersion, ...display } = entry;
    const peerChanges = entry.format === 'xlsx' && entry.path ? {
      drafts: (this.store.read().documents ?? []).filter(peer => peer.id !== entry.id && peer.path === entry.path
        && peer.format === 'xlsx' && peer.cursor !== peer.cleanCursor).length,
      saved: Boolean(peerDiskVersion && peerDiskVersion !== entry.version),
    } : undefined;
    return { ...display, source: 'session' as const, binding: this.sessions.generation(entry.id), historyNode: historyNode(entry),
      savedNode: historyNode(entry, entry.cleanCursor), dirty: entry.cleanCursor !== entry.cursor, canUndo: entry.cursor > 0, canRedo: entry.cursor < this.historyLength(entry),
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

  private async openingView(entry: DocumentEntry, editor: boolean, client?: unknown) {
    if (entry.shared && entry.format === 'pptx') this.presentationEditors.attach(entry.id, client);
    if (editor && entry.format === 'pptx' && entry.cleanCursor === entry.cursor) {
      const { content, document } = await this.previewPptx(entry, {view: 'presentation-revision'});
      if (content && typeof content === 'object' && 'readOnlyRecommended' in content && content.readOnlyRecommended === true) {
        return { ...document, readOnlyRecommended: true };
      }
    }
    return this.view(entry);
  }

  async open(args: unknown, context: ToolContext, editor = false): Promise<ReturnType<Documents['view']>> {
    const data = record(args);
    const resourceId = optionalString(data.resource, '资源 ID');
    const path = data.path === undefined ? undefined : this.tools.path(context, data.path, { mode: 'read' });
    const asset = resourceId ? this.resources.get(resourceId, this.tools.scope(context)) : undefined;
    const name = path ? basename(path) : asset?.name ?? '';
    if (!path && !asset) throw new Error('需要文档路径或资源');
    const shared = editor && path && !asset ? true : undefined;
    const sessionId = shared ? undefined : sessionOwner(context);
    const homeWorkspaceId = shared ? undefined : context.homeWorkspaceId;
    const sameDocument = (item: DocumentEntry) => item.path === path && item.resourceId === resourceId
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
          delete item.sessionId;
          delete item.homeWorkspaceId;
          delete item.workspaceId;
        });
      }
      if (existing) {
        if (existing.shared && existing.format === 'pptx') this.presentationEditors.attach(existing.id, data.pptxEditorClient);
        const current = await this.refreshSource(this.get(existing.id));
        if (current.format === 'pdf') await this.engine(current, password, recipient);
        return this.openingView(this.get(existing.id), editor, data.pptxEditorClient);
      }
      // Seed only the clean PPTX session's source check. Capture the stamp
      // before reading so a replacement during parsing triggers a fresh read.
      // Saves still compare the complete disk version before publication.
      const pptx = documentFormat(name) === 'pptx';
      if (pptx) context.signal.throwIfAborted();
      const initialStamp = path && pptx ? this.sourceStamp(path) : undefined;
      const bytes = path ? this.files.readFileSync(path) : this.resources.bytes(resourceId!, this.tools.scope(context));
      const signature = bytes.subarray(0, 8);
      const format = documentFormat(name, signature);
      if (!format) throw new Error('支持 DOCX、XLSX、PPTX、PDF 文档');
      const id = randomUUID();
      const provider = this.provider(format);
      if (!provider.probe(name, signature)) throw new Error('引擎不支持此文档格式');
      const input = { id, name, path, bytes, password, ...(format === 'pdf' && recipient ? { pdfRecipient: recipient } : {}),
        history: [], cleanCursor: 0, cursor: 0 } satisfies OpenDocument;
      const companions = await this.openWithPdfXrefCompanions(provider, input, format, data.pdfExternalXrefPaths, context,
        shared ? data.pptxEditorClient : undefined);
      const entry: DocumentEntry = {
        id, schema: 1, liveSource: true, shared, name, path, resourceId, sessionId, homeWorkspaceId,
        workspaceId: shared ? undefined : context.session.workspaceId, format,
        version: versionOf(bytes), history: [], cursor: 0, cleanCursor: 0, revision: 0, mode: 'read',
        ...(companions.length ? { pdfXrefCompanions: companions.map(item => item.info) } : {}),
      };
      try {
        context.signal.throwIfAborted();
        const concurrent = this.store.read().documents?.find(sameDocument);
        if (concurrent) { provider.close(id); return this.openingView(this.get(concurrent.id), editor, data.pptxEditorClient) }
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
      this.originals.set(id, bytes);
      if (initialStamp) this.sourceStamps.set(id, initialStamp);
      return this.openingView(entry, editor, data.pptxEditorClient);
    } finally { recipient?.bundle.fill(0) }
  }

  private async openWithPdfXrefCompanions(provider: DocumentEngine, input: OpenDocument, format: Format,
    selectedPaths: unknown, context: ToolContext, pptxClient?: unknown): Promise<{ info: PdfXrefCompanion; bytes: Buffer }[]> {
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
      this.tools.path(context, stored.path, { mode: 'read', workspaceOnly: fromAgent });
    } else if (stored.sessionId ? stored.sessionId !== sessionId && !this.referenced(stored.id, context)
      : stored.workspaceId !== context.session.workspaceId) {
      throw new Error('文档引用不在当前会话的访问范围');
    }
    if (stored.path && stored.cursor === stored.cleanCursor && !this.files.existsSync(stored.path)) {
      throw new Error('文档源文件不存在：' + stored.path);
    }
    const entry = stored.path ? await this.refreshSource(stored) : stored;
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
  async preview(id: string, request: Fields = {}, signal?: AbortSignal): Promise<unknown> {
    const entry = this.get(id);
    const wordAst = request.view === 'word-agent-ast';
    if (wordAst && entry.format !== 'docx') {
      throw new Error('Word AST 按需读取只支持 DOCX 文档');
    }
    const pdfAst = request.view === 'pdf-agent-ast';
    if (pdfAst && entry.format !== 'pdf') throw new Error('PDF AST 读取只支持 PDF 文档');
    if (request.view === 'pptx-agent-ast' && entry.format !== 'pptx') throw new Error('请选择要读取 AST 的 PPTX 演示文稿。');
    const xlsxAst = request.view === 'xlsx-agent-ast';
    if (xlsxAst && entry.format !== 'xlsx') throw new Error('请选择要读取 AST 的 XLSX 工作簿');
    const officeConversion = request.view === 'pdf-pptx-conversion' ? 'pptx'
      : request.view === 'pdf-xlsx-conversion' ? 'xlsx' : request.view === 'pdf-docx-conversion' ? 'docx' : undefined;
    if (officeConversion) {
      const cancel=signal ?? new AbortController().signal;
      return this.previewPdfOffice(entry,officeConversion,request.pages,this.context(request,cancel));
    }
    if (request.view === 'sheet-copy-package') throw new Error('请使用工作表复制命令。');
    if (Object.values(officeSourceVersionViews).some(view => view === request.view)) {
      if (request.view !== officeSourceVersionViews[entry.format]) throw new Error('当前文档格式没有可读取的来源版本');
      return { document: this.view(entry), content: this.sourceVersions(entry, this.context(request, signal ?? new AbortController().signal)) };
    }
    if (request.view==='pptx-backup-page') {
      if (entry.format!=='pptx' || !entry.path) throw new Error('请选择有本地备份的演示文稿');
      const backup=this.wordBackups.read(entry.path);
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
    if (request.view === 'compare-pdf') {
      const reference = this.get(string(request.referenceId, '对比文档 ID'));
      if (entry.format !== 'pdf' || reference.format !== 'pdf' || reference.workspaceId !== entry.workspaceId
        || reference.sessionId !== entry.sessionId || reference.homeWorkspaceId !== entry.homeWorkspaceId) {
        throw new Error('请选择当前会话工作区内的 PDF 文档');
      }
      const other = await this.engine(reference);
      const content = await provider.project(id, {
        ...request,
        reference: () => other.project(reference.id, { view: 'compare-pdf-page', page: request.rightPage ?? request.leftPage }, signal),
      }, signal);
      if (this.get(id).revision !== entry.revision || this.get(reference.id).revision !== reference.revision) {
        throw new Error('对比文档已发生变化，请重新比对');
      }
      return { document: this.view(entry), content };
    }
    const verify = this.sessions.guard(entry, provider);
    const content = await provider.project(id, request, signal);
    verify(this.get(id));
    return { document: this.view(entry), content };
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

  private async previewPdfOffice(entry:DocumentEntry,format:'pptx'|'xlsx'|'docx',pages:unknown,context:ToolContext) {
    if(entry.format!=='pdf' || !Array.isArray(pages) || pages.some(page=>typeof page!=='number')) {
      throw new TypeError('请选择要转换的 PDF 页面。');
    }
    const target=this.formatEngine(format);
    if(!target) throw new Error('Office 文档引擎不可用。');
    const provider=await this.engine(entry);
    const policy=record(await provider.project(entry.id,{view:'security'},context.signal));
    if(policy.access && record(policy.access).copy===false) throw new Error('当前 PDF 的权限不允许转换页面。');
    const filename=entry.name.replace(/\.pdf$/iu,'')+'.'+format;
    const scope=this.tools.scope(context);
    const verify=()=>{
      context.signal.throwIfAborted();
      if(this.get(entry.id).revision!==entry.revision) throw new Error('PDF 已修改，请重新预览转换。');
    };
    if(format==='docx') {
      const blank=this.createDocx?.()?.createBlankDocx();
      if(!blank) throw new Error('Word 文档引擎不可用。');
      const {word,estimatedPages,bytes}=await convertPdfToDocx(provider,entry.id,target,blank,filename,pages,context.signal);
      verify();
      const draft=this.resources.create(filename,bytes,scope,'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      return {document:this.view(entry),content:{filename,word,estimatedPages,resource:draft.id}};
    }
    if(format==='xlsx') {
      const blank=this.createXlsx?.()?.createBlankXlsx();
      if(!blank) throw new Error('Excel 文档引擎不可用。');
      const {worksheets,bytes}=await convertPdfToXlsx(provider,entry.id,target,blank,filename,pages,context.signal);
      verify();
      const workbook=this.resources.create(filename,bytes,scope,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      return {document:this.view(entry),content:{filename,worksheets,resource:workbook.id}};
    }
    const blank=this.createPptx?.()?.createBlankPptx();
    if(!blank) throw new Error('PowerPoint 文档引擎不可用。');
    const {dimensions,slides,bytes}=await convertPdfToPptx(provider,entry.id,target,blank,filename,pages,context.signal);
    verify();
    const deck=this.resources.create(filename,bytes,scope,'application/vnd.openxmlformats-officedocument.presentationml.presentation');
    const images=slides.map(({page,bounds,image,preview,editableLabels})=>({page,bounds,editableLabels,
      resource:this.resources.create('PDF-page-'+page+'.png',(preview??image).bytes,scope,'image/png').id}));
    return {document:this.view(entry),content:{filename,dimensions,slides:images,resource:deck.id}};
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
    const provider = await this.engine(entry);
    const verify = this.sessions.guard(entry, provider);
    const asset = await provider.asset(id, resource);
    verify(this.get(id));
    if (entry.format === 'pptx' && revision !== undefined && this.get(id).revision !== revision) {
      throw new Error('演示文稿版本已更改，请重新读取资源。');
    }
    if (!asset) throw new Error('找不到文档资源');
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
    return this.renderImage(entry, await this.engine(entry), args, context);
  }

  private async renderImage({ id, name, format, revision }: Pick<DocumentEntry, 'id' | 'name' | 'format'> & { revision?: number },
    provider: DocumentEngine, args: Fields, context: ToolContext) {
    if (format === 'pptx') {
      const page = args.resource === undefined;
      const asset = await provider.project(id, page ? { view: 'pptx-agent-page', savedSource: revision === undefined,
        selector: { snapshot: args.snapshot, page: args.page, slideId: args.slideId, width: args.width, height: args.height,
          compareSaved: args.compareSaved, expectedRegion: args.expectedRegion } } :
        { view: 'pptx-agent-resource', resource: string(args.resource, '图像资源'), selector: { snapshot: args.snapshot },
          savedSource: revision === undefined }, context.signal) as
        { bytes: Uint8Array; mimeType: string; snapshot: string; revision: number; resourceId?: string; metadata: Fields };
      context.signal.throwIfAborted();
      if (revision !== undefined && (this.get(id).revision !== revision || this.engines.get(id)?.provider !== provider)) {
        throw new Error('演示文稿版本已更改，请重新读取资源。');
      }
      if (!asset?.mimeType.startsWith('image/')) throw new Error('所选资源不是图像');
      if (page) return { ...this.resources.create(name + '-page-' + asset.metadata.page + '.png', asset.bytes, this.tools.scope(context), asset.mimeType),
        pptx: { ...asset.metadata, snapshot: asset.snapshot, revision: asset.revision } };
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
        return image;
      }
      return this.resources.create(name + '-image', asset.bytes, scope, asset.mimeType);
    }
    if (format === 'pdf') {
      const policy = await provider.project(id, { view: 'security' }, context.signal) as { access?: { copy: boolean } };
      if (policy.access?.copy === false) throw new Error('当前 PDF 的用户权限不允许导出图像。');
    }
    if (args.resource !== undefined) {
      const asset = await provider.asset(id, string(args.resource, '图像资源'));
      if (!asset || !/^image\//.test(asset.mimeType)) throw new Error('所选资源不是图像');
      return this.resources.create(name + '-image', asset.bytes, this.tools.scope(context), asset.mimeType);
    }
    const page = args.page ?? 1;
    if (typeof page !== 'number' || !Number.isInteger(page) || page < 1) throw new Error('页码必须是正整数');
    const asset = await provider.render(id, page, context.signal);
    return this.resources.create(name + '-page-' + page + '.png', asset.bytes, this.tools.scope(context), asset.mimeType);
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
      return await read({ id, name, path, format, version: versionOf(bytes) }, provider);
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
        this.engines.delete(id);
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
  async command(id: string, args: Fields, fromAgent = false, signal?: AbortSignal): Promise<unknown> {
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

  private async changeDocument(id: string, args: Fields, fromAgent: boolean, pdfEditor = false, signal?: AbortSignal): Promise<unknown> {
    signal?.throwIfAborted();
    let receipt: Fields | undefined;
    const execute = () => this.applyChange(id, args, fromAgent, pdfEditor, signal);
    if (this.get(id).format === 'pptx') return this.sessions.run(id, execute);
    return this.sessions.edit(id, args, fromAgent, execute);
  }

  private async applyChange(id: string, args: Fields, fromAgent: boolean, pdfEditor = false, signal?: AbortSignal): Promise<unknown> {
    signal?.throwIfAborted();
    let receipt: Fields | undefined;
    const entry = this.get(id);
    // The write-authorized tool can explicitly enter edit mode. Publish that
    // transition together with its edit, never on a stale or rejected request.
    const entering = entry.format === 'pptx' && fromAgent && entry.mode === 'read' && args.enterEdit === true;
    if (entry.mode !== 'edit' && (!fromAgent || entry.format === 'pptx' && !entering)) {
      throw new Error('文档处于只读模式，请先进入编辑模式。');
    }
    if (args.revision !== undefined && args.revision !== entry.revision) throw new Error('请先读取当前文档版本');
    const native = await this.engine(entry);
    const verify = this.sessions.guard(entry, native);
    if (args.binding !== undefined && args.binding !== this.sessions.generation(id)) throw new Error('文档绑定已变更，请重新读取');
    const sealed = entry.protectedHistory;
    const protectHistory = entry.format === 'pdf' && (!!sealed || !!entry.password
      && (await native.project(id, {view:'security'}) as {writable?: boolean}).writable === true);
    if (this.get(id).revision !== entry.revision) throw new Error('文档版本已更改');
    signal?.throwIfAborted();
    let cursor = entry.cursor;
    const verb = args.direction;
    // A PPTX preflight or rejected/no-op command never publishes history.
    // Preserve the other engines' early history validation (including sealed PDF).
    let pendingHistory = entry.format === 'pptx' ? undefined : [...this.history(entry)];
    let clean = entry.cleanCursor;
    verify(this.get(id));
    if (verb === 'undo') {
      if (!native.undo(id)) return this.view(entry);
      cursor -= 1;
    } else if (verb === 'redo') {
      if (!native.redo(id)) return this.view(entry);
      cursor += 1;
    } else {
      const change = pdfEditor ? record(args.edit, 'PDF 编辑操作') : await this.legacyEdit(entry, args.command);
      if (pdfEditor && (typeof change.operation !== 'string' || Object.hasOwn(change, 'kind'))) {
        throw new Error('请选择 PDF Editor 操作');
      }
      if (this.get(id).revision !== entry.revision) throw new Error('文档版本已更改');
      signal?.throwIfAborted();
      if (args.dryRun && !native.preflight) throw new Error('当前引擎不支持命令预检。');
      verify(this.get(id));
      const result = args.dryRun ? native.preflight!(id, change, signal, args.checkQuality === true) : native.apply(id, change);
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
      if (result && typeof result === 'object' && 'changed' in result && result.changed === false) return this.view(entry);
      const replay = result && typeof result === 'object' && 'replayCommand' in result
        ? nativeDocumentCommand(result.replayCommand) : change;
      if (clean > cursor) clean = -1;
      pendingHistory ??= entry.history.slice(0, cursor);
      pendingHistory.splice(cursor, pendingHistory.length - cursor, replay);
      cursor += 1;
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
        if (entering) item.mode = 'edit';
        item.cursor = cursor;
        item.cleanCursor = clean;
        if (verb !== 'undo' && verb !== 'redo') item.lineage = branchHistory(entry, cursor);
        item.history = next ? [] : history;
        item.recoveryBase = recoveryBase;
        if (next) item.protectedHistory = next;
      });
    } catch (error) {
      native.close(id);
      this.engines.delete(id);
      if (recoveryBase !== entry.recoveryBase) this.releaseBase(recoveryBase);
      if (next && next !== sealed) this.credentials.remove(next.credential);
      throw error;
    }
    if (sealed && next !== sealed) this.credentials.remove(sealed.credential);
    if (recoveryBase !== entry.recoveryBase) this.releaseBase(entry.recoveryBase);
    return receipt ? { ...updated, receipt } : updated;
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
        if (request.protection) {
          const settings=record(request.protection);
          const protector=this.protector?.();
          const userPassword=documentPassword(settings.userPassword);
          const ownerPassword=documentPassword(settings.ownerPassword);
          const permissions=settings.permissions;
          if (!protector || !(userPassword || ownerPassword) || !Array.isArray(permissions)
              || !permissions.every(value=>pdfAccessPermissions.includes(value))) throw new Error('请检查密码和 PDF 输出权限。');
          bytes=Buffer.from(await protector.protectPdf(bytes,{userPassword,ownerPassword:ownerPassword || randomUUID(),
            permissions:ownerPassword ? permissions as PdfAccessPermission[] : [...pdfAccessPermissions],encryptMetadata:true}));
        }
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
      const disk=readWordVersion(target,this.files);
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

  async save(id: string, target?: string, context?: ToolContext, expectedRevision?: unknown): Promise<ReturnType<Documents['view']>> {
    return this.sessions.run(id, () => this.saveInSession(id, target, context, expectedRevision));
  }
  private async saveInSession(id: string, target?: string, context?: ToolContext, expectedRevision?: unknown): Promise<ReturnType<Documents['view']>> {
    const entry = this.get(id);
    if (entry.format === 'pptx' && expectedRevision !== undefined && expectedRevision !== entry.revision) {
      throw new Error('当前文档版本已变化，请重新读取');
    }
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
        const disk = readWordVersion(path, this.files);
        if (disk.state !== 'available' || disk.file.version !== entry.version) throw externalChange();
        assertSaveRevision();
        return this.view(entry);
      }
    }
    const bytes = Buffer.from(await engine.serialize(id, this.historyLength(entry) === 0, { saveId }));
    assertSaveRevision();
    for (const companion of entry.pdfXrefCompanions ?? []) {
      if (dirname(path) !== dirname(companion.path)) {
        throw new Error('此 PDF 需要配套交叉引用文件，请保存到所选文件所在的目录。');
      }
      if (!this.files.existsSync(companion.path) || versionOf(this.readPdfXrefCompanion(companion.path)) !== companion.hash) {
        throw new Error('所选 PDF 交叉引用文件已变更，请重新打开 PDF 并选择文件。');
      }
    }
    const found = this.files.existsSync(path);
    const current = historyFormat(entry.format) && path === entry.path ? readWordVersion(path, this.files) : undefined;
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
      this.update(id, entry.revision, item => { item.pending = pending });
    }
    catch (error) {
      if (wordBackup) this.wordBackups.settle(path, wordBackup, false);
      throw error;
    }
    try {
      if (path === entry.path) {
        const mode = current?.state === 'available' ? current.mode : this.files.statSync(path).mode & 0o777;
        this.files.atomicWrite(path, bytes, mode, entry.format === 'pptx' ? () => {
          // A large presentation can take time to stage. Recheck after fsync,
          // immediately before rename. Reading via get() would settle pending.
          const latest = this.store.read().documents?.find(item => item.id === id);
          if (latest?.revision !== entry.revision + 1 || latest.pending?.hash !== hash || latest.path !== path
              || latest.cursor !== entry.cursor || latest.version !== entry.version) throw new Error('当前文档已变更，请重新保存');
          const disk = readWordVersion(path, this.files);
          if (disk.state !== 'available' || disk.file.version !== entry.version) throw externalChange();
        } : undefined);
      } else this.files.atomicWriteNew(path, bytes, 0o644);
    } catch (error) {
      // An adapter can fail after the atomic rename. Settle pending from the
      // on-disk hash before acknowledging exactly the version we tried to save.
      const settled = this.get(id);
      if (entry.format !== 'pptx' || path !== entry.path || hash === entry.version ||
          settled.version !== hash || settled.path !== path || settled.cleanCursor !== entry.cursor ||
          settled.cursor !== entry.cursor || this.engines.get(id)?.provider !== engine) throw error;
      engine.saved(id, undefined, saveId);
      return this.view(settled);
    }
    const result = this.get(id);
    if (result.path !== path || result.version !== hash || result.cleanCursor !== pending.cursor
      || historyNode(result, result.cleanCursor) !== pending.node || this.engines.get(id) !== binding
      || this.formatEngine(entry.format) !== engine) throw externalChange();
    // Acknowledge the compiled cursor before a queued edit can advance the live AST.
    // XLSX saved to a new path reopens from the persisted cursor on the next access.
    if (entry.format !== 'xlsx' || result.path === entry.path) engine.saved(id, undefined, saveId);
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
    this.signingDocument(id, revision);
    signal.throwIfAborted();
    return targets;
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
    const bytes = await this.serialized(id);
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
    const bytes = await this.serialized(id);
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
    const bytes = await this.serialized(id);
    context.signal.throwIfAborted();
    const protectedCopy = await protector.protectPdf(bytes, settings);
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
    return this.sessions.run(id, () => this.discardInSession(id, revision));
  }
  private async discardInSession(id: string, revision?: unknown): Promise<{ closed: boolean }> {
    const entry = this.get(id);
    if (revision !== undefined && revision !== entry.revision) throw new Error('文档已被另一个操作修改');
    await this.closeLive(id);
    this.engines.delete(id);
    this.originals.delete(id);
    this.pptxRequests.delete(id);
    this.presentationEditors.forget(id);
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
    this.presentationEditors.clear();
    this.sourceStamps.clear();
  }
  private async closeLive(id: string): Promise<void> {
    const record = this.engines.get(id);
    if (!record) return;
    await record.ready.catch(() => undefined);
    if (record.provider === this.formatEngine(record.format)) record.provider.close(id);
  }

  private installTools(): void {
    const text = { type: 'string' };
    const document = (args: Record<string, unknown>, context: ToolContext): DocumentEntry => {
      const value = this.get(string(args.id, '文档会话 ID'));
      if (value.shared) {
        const workbench = context.callId === undefined && !sessionOwner(context) && context.session.workspaceId;
        if (!value.path || !(workbench || this.referenced(value.id, context))) {
          throw new Error('请在当前 Agent 会话中打开或引用此文件');
        }
        this.tools.path(context, value.path, { mode: 'read', workspaceOnly: true });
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
    const target = (args: Fields, context: ToolContext) => {
      if ((args.id === undefined) === (args.path === undefined)) throw new Error('请选择文档会话 ID 或已保存文件的路径');
      if (args.path !== undefined) {
        const path = this.tools.path(context, args.path, { mode: 'read' });
        return { entry: undefined, path, view: { type: 'file' as const, resource: path, name: basename(path), path } };
      }
      if (context.session.goalChecker) throw new Error('目标检查请用 path 读取已保存的文件');
      const entry = document(args, context);
      return { entry, path: undefined, view: documentView(entry) };
    };
    const withTarget = async <T>(view: ReturnType<typeof target>['view'], execute: () => Promise<T>) => {
      try { return await execute() }
      catch (error) {
        const failure = new ToolExecutionError(error, { ok: false, text: error instanceof Error ? error.message : String(error), views: [view] });
        if (error instanceof Error && 'code' in error && typeof error.code === 'string') {
          Object.assign(failure, { code: error.code });
        }
        throw failure;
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
      return this.tools.plan(context, false, () => {
        const raw = templates[format as keyof typeof templates]();
        if (!raw) throw new Error('当前文档格式的引擎不可用');
        const bytes = Buffer.from(raw);
        this.files.atomicWriteNew(path, bytes, 0o644);
        return { ok: true, text: path, value: { path, version: versionOf(bytes) },
          views: [{ type: 'file', resource: path, name: basename(path) }] };
      }, [{ kind: 'file', value: path }]);
    };
    this.tools.register(tool('document_create', '按本地目标路径创建空白 DOCX、XLSX、PPTX 或 PDF。', {
      path: text, pptxInitialSlides: { type: 'integer', enum: [0, 1], description: '仅 PPTX，默认一张空白页。选择 0 时保留主题、母版和版式，按需添加首张幻灯片。' },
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
      const selector = args.pptx as Fields | undefined;
      const other = selector?.against === undefined ? undefined : target(selector.against as Fields, context);
      if (other && selector?.scope !== 'comparison') throw new Error('仅 comparison 可选择另一份演示文稿。');
      const readRequest = (format: Format) => {
        if (args.view !== undefined) throw new Error(format.toUpperCase() + ' document_read 请指定 AST 范围');
        const request = astRequest(format, args);
        // A path read opens a temporary engine per call. Its pagination token
        // belongs to the source digest, never to the temporary session ID.
        return format === 'pptx' ? { ...request, savedSource: !entry } : request;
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
              return this.withSavedDocument(side.path!, context.signal, async ({ id, ...saved }, engine) => {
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
          const content = entry ? await this.preview(entry.id, readRequest(entry.format), context.signal)
            : await this.withSavedDocument(path!, context.signal, async ({ id, ...document }, provider) => ({
              document: document.format === 'pptx' ? { ...document, readSource: 'saved' } : document,
              content: await provider.project(id, readRequest(document.format), context.signal),
            }));
          if (entry?.format === 'pptx' && (content as {content?:Fields} | undefined)?.content?.kind === 'pptx.ast-selection') {
            return pptxSelectionReply(content,[view]);
          }
          return { ok: true, text: JSON.stringify(content), value: content, views: [view] };
        }),
      };
    }, true));
    this.tools.register(tool('document_render', '按 id 渲染当前稿或按 path 渲染保存稿。支持 PDF 页、PPTX 整页和 Office 图像资源。PPTX 省略 resource 生成本机页面 PNG，返回字体、主题、资源和结果摘要。', {
      id: text, path: text, page: { type: 'integer' }, resource: text,
      slideId: text, width: { type: 'integer', minimum: 1, maximum: 4096 }, height: { type: 'integer', minimum: 1, maximum: 4096 },
      compareSaved: { type: 'boolean', description: '对比当前 PPTX 与保存版本的同一页，返回高亮差异图。' },
      expectedRegion: pptxReadSelectorSchema.properties.region,
      snapshot: { type: 'string', description: 'PPTX 可回传 document_read 的 content.snapshot，防止误取其他会话或版本的图像。' },
    }, [], (args, context) => {
      const { entry, path, view } = target(args, context);
      return { canRetry: true, execute: () => withTarget(view, async () => {
        const rendered = entry ? { image: await this.image(entry.id, args, context), format: entry.format }
          : await this.withSavedDocument(path!, context.signal, async (document, provider) => ({
            image: await this.renderImage(document, provider, args, context), format: document.format,
          }));
        return { ok: true, text: 'pptx' in rendered.image ? JSON.stringify(rendered.image.pptx) : rendered.image.name, resources: [rendered.image.id],
          summary: { name: view.name, format: rendered.format }, views: [view] };
      }) };
    }, true));
    const editDocument = (args: Record<string, unknown>, context: ToolContext) => {
      const value = document(args, context);
      if ((args.command === undefined) === (args.edit === undefined)) throw new Error('请选择一种文档编辑操作');
      if (args.dryRun !== undefined && (typeof args.dryRun !== 'boolean' || args.command === undefined && args.dryRun)) {
        throw new Error('预检必须提供 PPTX 命令和有效的 dryRun 参数。');
      }
      if (args.checkQuality && args.command === undefined) throw new Error('检查编辑差异需要 PPTX 命令。');
      const command = args.command === undefined ? undefined : nativeDocumentCommand(args.command);
      const revision = args.revision;
      if ((value.shared || context.callId !== undefined || command === undefined || revision !== undefined)
        && (!Number.isSafeInteger(revision) || Number(revision) < 0)) throw new Error('请提交当前文档 revision');
      const target = value.path ? this.tools.path(context, value.path, { mode: 'write' }) : undefined;
      const view = documentView(value);
      return this.tools.plan(context, false, () => withTarget(view, async () => {
        const result = command === undefined
          ? await this.editPdf(value.id, { edit: record(args.edit, 'PDF 编辑操作'), revision }, true)
          : await this.command(value.id, { command, revision, requestId: args.requestId, enterEdit: args.enterEdit, dryRun: args.dryRun, checkQuality: args.checkQuality }, true, context.signal);
        return { ok: true, text: JSON.stringify(result), value: result, views: [view] };
      }), [target ? { kind: 'file', value: target } : { kind: 'operation', value: value.id, label: value.name }]);
    };
    this.tools.register(tool('document_edit', '将格式支持的编辑操作交给与图形端共用的 Editor。DOCX、XLSX、PPTX 使用 command，PDF 对象编辑支持 edit。', {
      id: text, command: nativeDocumentCommandSchema, edit: pdfEditSchema,
      checkQuality: { type: 'boolean', description: '仅限 PPTX dryRun。比较当前与候选 AST 的整稿诊断，返回新增、消除和变化的问题，并实测最多 8 个变更页的文字排版。检查不完整时不推断问题已解决。' },
      dryRun: { type: 'boolean', description: '仅 PPTX。以相同权限和版本校验试运行命令或批处理，返回预计变化，不进入编辑、不修改历史。预检不能带 requestId。' },
      enterEdit: { type: 'boolean', description: 'PPTX 在阅读模式下修改时须明确选择进入编辑模式。仍要提供 revision 并通过文稿保护校验。' },
      requestId: { type: 'string', maxLength: 128, description: 'PPTX 编辑可指定请求标识。超时重试时原样提交标识、版本和命令。' },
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
        if (args.revision !== undefined && this.get(value.id).revision !== args.revision) throw new Error('当前文档版本已变化，请重新读取');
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
  'document.cancelPptxOpen': (owner, args, signal) => owner.presentationEditors.cancel(
    owner.tools.path(owner.context(args, signal), args.path, { mode: 'read' }), args.client),
  'document.recoverPptx': (owner, args, signal) => owner.recoverPptx(args, owner.context(args, signal)),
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
  'document.command': (owner, args, signal) => owner.command(documentId(owner, args, signal), args, false, signal),
  'document.pdfEdit': (owner, args, signal) => owner.editPdf(documentId(owner, args, signal), args),
  'document.save': (owner, args, signal) => {
    const id = documentId(owner, args, signal);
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
    return owner.save(id, args.path === undefined ? undefined : string(args.path, '保存路径'), context, args.revision);
  },
  'document.download': (owner, args, signal) => owner.download(documentId(owner, args, signal)),
  'document.releasePptxEditor': (owner, args, signal) => owner.releasePptxEditor(documentId(owner, args, signal), args.client, args.revision),
  'document.discard': (owner, args, signal) => owner.discard(documentId(owner, args, signal), args.revision),
} satisfies Operations<Documents>;

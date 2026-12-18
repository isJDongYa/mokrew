import { createHmac, randomBytes } from 'node:crypto';
import { record } from '@mokrew/contracts/schema';

type Fields = Record<string, unknown>;
type Source = { id:string; version:string; path?:string; revision?:number; dirty?:boolean };

export const pdfReadSelectorSchema = {
  type: 'object', additionalProperties: false, required: ['scope'],
  properties: {
    scope: { type: 'string', enum: ['overview','page','selection','text','search','objects','annotations','fields','outline',
      'attachments','paragraphs','tables','node','content-stream','object','diagnostics','compilation','ocr-candidates','signatures','layers','text-sources','capabilities'],
      description: '从 PDF AST 查询。text 取文字、样式和编辑目标，text-sources 同页列出文字、图片、标注了替代文本的路径与疑似字形轮廓。未确认识别结果单独查 ocr-candidates。search 返回精确命中和原生范围。若只命中字簇的一部分，parts 中的 selection 和 selectionText 指向可完整引用的字簇，selectionAdjusted 为真。page 取页结构，selection 用 page、point 与 intent 获取当前修订的命中候选，node 按稳定 ID 检查。capabilities 按对象列出受限功能的保留、静态显示、查询与编辑边界。已解锁但禁止复制时，仅按固定查询范围列出操作和受限原因，不枚举文件对象。signatures 离线核验 AST 基准修订及已嵌入的验证资料，hasSubsequentEdits 表示存在后续编辑。' },
    page: { type: 'integer', minimum: 1, description: '物理页号从 1 开始。文字默认第 1 页，搜索默认全文。' },
    lastPage: { type: 'integer', minimum: 1 },
    pageId: { type:'string', description:'使用 overview 中的页面 ID 定位。与页号或标签分开使用。' },
    label: { type:'string', description:'按文件定义的页标签定位。单页查询遇到同名标签时请改用页面 ID。' },
    measurePath:{type:'array',minItems:4,maxItems:2048,items:{type:'number'},description:'page 上按 x,y 对排列的路径。跨视区、无标定或不支持的比例仅提供纸面点值。'},
    measureKind:{type:'string',enum:['distance','perimeter','area'],description:'两点距离、自动闭合周长或面积。'},
    point:{type:'array',minItems:2,maxItems:2,items:{type:'number'},description:'page 或 selection 读取同一点的对象、显示层次和可用意图。objects 在指定的单页按绘制逆序返回裁剪后的路径与图片放置命中，嵌套调用见 formPath。坐标空间由 space 指定。'},
    intent:{type:'string',enum:['read','text','annotate','fill','design'],description:'可选的点选意图，不触发文档动作。'},
    rect: { type:'array', minItems:4, maxItems:4, items:{type:'number'}, description:'页面空间 [左, 下, 右, 上]，单位 pt' },
    space:{type:'string',enum:['page','user'],description:'page 为裁切与旋转后的左下原点坐标，单位 pt。user 为原生用户空间。page 查询返回 coordinates.userToPage 和 pageToUser。'},
    normalize:{type:'string',enum:['none','NFC','NFKC']},
    query: { type:'string', minLength:1, maxLength:2000 },
    caseSensitive: { type:'boolean' }, wholeWord: { type:'boolean' },
    order: { type:'string', enum:['reading','drawing','geometry'] },
    regions: {type:'string',enum:['all','body'],description:'paragraphs 在指定的相邻多页中识别重复页眉页脚、页码、跨页续行和编号。body 省略重复边栏，关联只读。'},
    grouping: {type:'string',enum:['flow','lines'],description:'paragraphs 默认按标签与段落排版合并。lines 只按物理行分组。两者均保留原生片段。'},
    inventory: {type:'boolean',description:'compilation 按对象列出复用、重新编码、释放或拒绝。默认只列拟写出的对象。'},
    mode: {type:'string',enum:['incremental','full'],description:'仅规划 PDF 的编译范围，不生成文件。'},
    objectNumber: { type: 'integer', minimum: 1 },
    generationNumber: { type: 'integer', minimum: 0, maximum:65535 },
    streamIndex:{type:'integer',minimum:0,description:'content-stream 指定 page 时，按 Contents 数组中从零开始的位置区分重复引用。跨流操作数会给出来源片段。'},
    combineContinuations:{type:'boolean',description:'按相邻页标题、续表说明、表头和列位置连接续表，跳过重复表头。保留物理页及原始行列。'},
    tableId:{type:'string',maxLength:512,description:'tables 返回的物理表格 ID。'},
    tableRow:{type:'integer',minimum:1,maximum:500},
    tableColumn:{type:'integer',minimum:1,maximum:128},
    tableBoundaries:{type:'boolean',description:'tables 单页读取时附带可复核的推断列线、合并范围和独立单元格 ID。'},
    editHints:{type:'boolean',description:'text、text-sources、fields、annotations、objects 可返回 editing.actions。选择其中一项，将 required 列出的参数补入 edit，连同外层文档的 revision 调用 document_edit。无可写目标时返回原因。'},
    glyphDetails:{type:'boolean',description:'text 按内容操作数列出原始代码、Unicode 来源、字形和字形簇边界。byteStart 和 byteEnd 相对于解码后的字符串操作数。可测量时 outlineBounds 给出页面坐标中的字形轮廓范围，不含描边扩张和裁剪。textPaint 区分填充与描边透明度、文字剪裁贡献。'},
    fontDiagnostics:{type:'boolean',description:'text 可按行返回字体文件摘要、匹配方式、覆盖与字宽差异，省略本机路径。'},
    layerMode:{type:'string',enum:['visible','all'],description:'仅 text、objects，显式指定后为只读。visible 按初始或指定的临时图层，all 另列隐藏绘制来源及其条件。'},
    layerVisibility:{type:'object',additionalProperties:{type:'boolean'},maxProperties:128,description:'按 layers 返回的组 ID 显式切换图层，仅供 text 和 objects 只读查询。返回默认可见性和本次图层选择，不更改工作台。'},
    sourceType:{type:'string',enum:['native','invisible','ocr-editable','ocr-hidden','outline','vector-label','outline-candidate','image'],description:'按 AST 文字来源筛选。image 和 outline-candidate 仅用于 text-sources，候选轮廓不含推测的文字。'},
    candidateId:{type:'string',maxLength:128,description:'ocr-candidates 按页查询未确认的本机识别建议。候选不计入已写入的正文。'},
    nodeId: { type:'string', maxLength:512 },
    handle:{type:'object',additionalProperties:false,required:['documentId','revision','nodeId'],
      description:'node 可直接传入已读取节点的 handle。跨文档或修订会拒绝，请重新定位。',
      properties:{documentId:{type:'string'},revision:{type:'integer',minimum:0},nodeId:{type:'string',maxLength:512}}},
    path: { type:'array', maxItems:16, items:{anyOf:[{type:'string',maxLength:512},{type:'integer',minimum:0}]},
      description:'object 从值展开，node 从指令操作数展开。数组使用从零起的下标，字典使用键，流使用 dictionary 或 data。空数组表示从根取数。' },
    offset: { type:'integer', minimum:0, description:'非零偏移需使用上页返回的 cursor。' },
    maxBytes: {type:'integer',minimum:1024,maximum:33554432,description:'AST 结果的 UTF-8 字节上限，不含服务身份和游标。单项无法放入时拒绝。'},
    timeoutMs: {type:'integer',minimum:1,maximum:120000,description:'AST 查询时限，单位毫秒。在页、结果项及返回前检查。'},
    limit: { type:'integer', minimum:1, maximum:100 },
    snapshot: { type:'string', description:'复用同一来源的快照标识，过期时重新查询。' },
    cursor: { type:'string', description:'保持查询参数，传入 nextCursor 继续。' },
  },
};

const secret = randomBytes(32);
function token(parts: unknown[]) {
  return createHmac('sha256', secret).update(JSON.stringify(parts)).digest('base64url');
}

export function pdfSnapshotIdentity(source: Source, actor:string) {
  const saved = source.revision === undefined;
  const origin = saved ? { kind:'saved', version:source.version }
    : { kind:'session', id:source.id, revision:source.revision, version:source.version, dirty:source.dirty };
  return {origin,snapshot:token([actor,origin,saved ? source.path : source.id])};
}

// Saved reads open a fresh isolated engine on every call. Bind them to the
// file version, not the temporary reader ID. An active undo still advances
// the service revision even if it restores an earlier AST object.
export async function readPdfSnapshot(source:Source, actor:string, input:Fields,
  project:(request:Fields)=>Promise<unknown>) {
  const saved = source.revision === undefined;
  const {origin,snapshot} = pdfSnapshotIdentity(source,actor);
  const raw = input.pdf === undefined ? {scope:'text'} : record(input.pdf,'PDF 读取范围');
  const { cursor, snapshot:expected, offset, ...selector } = raw;
  if (!pdfReadSelectorSchema.properties.scope.enum.includes(String(selector.scope))
    || Object.keys(raw).some(key=>!Object.hasOwn(pdfReadSelectorSchema.properties,key))) throw new Error('PDF 读取范围无效');
  if (input.page !== undefined) {
    if (selector.page !== undefined && selector.page !== input.page) throw new Error('PDF 查询页码不一致');
    selector.page = input.page;
  }
  if (expected !== undefined && expected !== snapshot) throw new Error('PDF 查询快照已失效，请重新读取');
  // A tool may request a point hit, never the full page snapshot the local
  // reference resolver uses to bind a text range across pages.
  if (selector.scope==='selection' && (
      !Number.isSafeInteger(selector.page) || !Array.isArray(selector.point) || selector.point.length!==2
      || !selector.point.every(Number.isFinite) || !['read','text','annotate','fill','design'].includes(String(selector.intent))
      || Object.keys(selector).some(key=>!['scope','page','point','intent','space','maxBytes','timeoutMs'].includes(key))))
    throw new Error('PDF 点选查询需要单个页码、有效的点坐标和点选意图。');
  const candidates=selector.scope==='ocr-candidates';
  if(candidates && typeof cursor==='string') selector.candidateId ??= cursor.split('.')[1];
  const continuation = (from:number) => {
    const entries=Object.entries(selector).sort(([a],[b])=>a.localeCompare(b));
    return String(from)+'.'+(candidates?String(selector.candidateId)+'.':'')+token([snapshot,entries,from]);
  };
  let from = 0;
  if (cursor !== undefined) {
    from = typeof cursor === 'string' ? Number(cursor.split('.')[0]) : NaN;
    if (!Number.isSafeInteger(from) || from < 1 || continuation(from)!==cursor) throw new Error('PDF 游标与查询或版本不符');
  }
  if (offset !== undefined && offset !== from) throw new Error('请使用当前 PDF 查询返回的游标');
  const result = record(await project({view:'pdf-agent-ast',selector:{...selector,offset:from},readOnly:saved}));
  if(candidates) selector.candidateId=result.candidateId;
  const next = result.nextOffset;
  return { ...result, origin, snapshot, ...(typeof next === 'number' ? {nextCursor:continuation(next)} : {}) };
}

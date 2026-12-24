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
import { isObject, strings } from '@mokrew/contracts/field-values';
import { wordReadSelectorSchema } from '@mokrew/contracts/docx-read';
import { tool, validateToolInput, type Tool } from '@mokrew/contracts/tool';
import { commandKind, pdfReadSelectorSchema, type DocumentHandlers } from '@mokrew/contracts/document-tools';

const nativeDocumentCommandSchema = {
  type: 'object',
  required: ['kind'],
  properties: {
    kind: { type: 'string', pattern: commandKind.source,
      description: '原生命令类型，例如 word.setRunFormat、sheet.setCell、presentation.insertTextToken 或 pdf.replaceText。presentation.formatTextRange 的 style.fontSize 使用磅，传 null 可单独清除字号并恢复继承。PDF 正文替换使用 document_read 从当前 AST 返回的 editTarget。' },
    nodeRef: { type: 'string', pattern: '^[0-9a-f]{64}$', description: '同一会话按 paragraphId 读取正文段落返回的引用，防止把另一个副本中的同名段落误作目标。' },
    paragraphId: { type: 'string', description: 'Word 段落 ID，从 document_read 的正文块中读取。' },
    expectedText: { type: 'string', description: '写入前核对原选区文字，取 Word 搜索结果的 text。' },
    target: { type: 'object', description: '核对 Word 段落与所属表格、行和单元格，使用搜索命中的 target。' },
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
    groupPath: { type: 'array', items: { type: 'string' }, description: '校验页内形状的祖先组合 ID，按 slide 返回的顺序从外到内传入。顶层形状传空数组。' },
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
    scope: { type: 'string', enum: ['overview', 'sheet', 'range', 'cell', 'search', 'names', 'tables', 'objects', 'extensions', 'package', 'diagnostics', 'capabilities', 'functions', 'references', 'syntax', 'precedents', 'dependents', 'impact', 'changes', 'details', 'field', 'object', 'availability', 'changeLog', 'calculation', 'compatibility', 'dependencies'] },
    section: { type: 'string', enum: ['nodes','parts','references','imports','structural'], description: 'changes 查询当前已发布变更的明细类型。' },
    since: {type:'integer',minimum:0,description:'changeLog 从指定的 AST 发布代次之后开始读取，超出保留范围时重新获取完整快照。'},
    scanLimit: {type:'integer',minimum:1,maximum:16384},
    maxBytes: {type:'integer',minimum:1024,maximum:1048576},
    locator: {type:'boolean',description:'活动文档单格查询可返回当前代次的 precondition。将它放入下一条命令的 preconditions 数组，变更后重新读取。'},
    parameters: {type:'object',description:'availability 的单格或区域参数，用于估计本次命令需要展开多少单元格。'},
    includeCost: {type:'boolean',description:'返回本页负载字节数、可测的扫描量和截断信息。'},
    selectorVersion: {type:'integer',enum:[1]},
    commandKind: { type: 'string', maxLength: 128, description: 'availability 查询指定命令在当前工作簿的执行条件。' },
    sheetId: { type: 'string', maxLength: 128, description: '工作表节点 ID，例如 workbook:sheet:1。' },
    range: { type: 'string', maxLength: 48, description: 'range 范围支持 A1、A1:B6、B:B 或 3:5，只返回已有节点。' },
    cell: { type: 'string', maxLength: 48, description: 'cell 范围的单个 A1 地址。' },
    query: { type: 'string', maxLength: 512, description: 'search 使用字面文本，names 可按名称筛选，object 和 field 按对象或定义名称 ID 分段读取。' },
    target: { type: 'string', enum: ['value', 'formula', 'both'], description: 'search 查找单元格值、公式文本或两者。' },
    part: { type: 'string', maxLength: 2048, description: 'package 范围中的部件路径，取上一级索引项的 path。' },
    cursor: { type: 'string', maxLength: 80, description: '保持查询条件不变，传入上次返回的 nextCursor。版本发生变化须重新读取。' },
    snapshot: { type: 'string', maxLength: 64, description: '按同一版本继续读取，传回上次 xlsx.snapshot。' },
    offset: { type: 'integer', minimum: 0, description: '按位置取数时需带上 snapshot。连续翻页用 cursor。' },
    limit: { type: 'integer', minimum: 1, maximum: 100, description: '每页返回的项目数。' },
  },
};

const text = { type: 'string' };

// Shared by execution and the reference pages bundled with the document skill.
export const documentContracts = {
  document_create: {
    description: '按扩展名新建空白文档或 PDF 模板副本，不覆盖文件。',
    properties: {
      path: text, templatePath: text, templateVersion: { type: 'string', description: '回传预演中的模板版本，拒绝过期模板。' },
      pdfRecovery: { type:'string',enum:['zero-offset'], description:'显式隔离 PDF 经典表中的零偏移对象。先用 templatePath 和 previewOnly 预演并核对丢失风险，再传入 templateVersion 编译独立副本。' },
      previewOnly: { type: 'boolean', description: '只检查 PDF 初始 AST 的根、页面、尺寸和资源，不写入文件。' },
      pptxInitialSlides: { type: 'integer', enum: [0, 1], description: '仅 PPTX，默认一张空白页。选择 0 时保留主题、母版和版式，按需添加首张幻灯片。' },
    },
    required: ['path'],
  },
  document_open: {
    description: '按 path 或 resource 打开文档，取得会话 id。',
    properties: {
      path: text, resource: text,
    },
    required: [],
  },
  document_read: {
    description: '读当前 id 或落盘 path 的 AST。按 document 技能选 word、xlsx、pptx 或 pdf。',
    properties: {
      id: text, path: text, page: { type: 'integer' }, word: wordReadSelectorSchema, pdf: pdfReadSelectorSchema,
      pptx: pptxReadSelectorSchema, xlsx: xlsxAgentSelectorSchema,
      review: { type:'object', required:['stage'], additionalProperties:false, properties:{
        stage:{type:'string',enum:['inspect','display','calculate','print','save']},
        targets:{type:'array'},object:text,viewId:text,
      } },
    },
    required: [],
  },
  document_render: {
    description: '从当前 id 或落盘 path 渲染 PDF、幻灯片或内嵌图像。',
    properties: {
      id: text, path: text, page: { type: 'integer' }, resource: text,
      slideId: text, width: { type: 'integer', minimum: 1, maximum: 4096 }, height: { type: 'integer', minimum: 1, maximum: 4096 },
      compareSaved: { type: 'boolean', description: '对比当前 PPTX 与保存版本的同一页，返回高亮差异图。' },
      expectedRegion: pptxReadSelectorSchema.properties.region,
      imageMode: {type:'string',enum:['encoded','decoded','placement','page'],
        description:'PDF 原始编码流、固有尺寸解码图、实例所在可见区域（含页面内容）或页面。前三种从 document_read objects 取得 resourceId 传给 resource。'},
      occurrenceId:{type:'string',description:'仅 placement 必填，取自同一快照中的图像实例。'},
      rect:{type:'array',items:{type:'number'},description:'page 可选区域，显示页左下角为原点的 [左,下,右,上]，单位为点。'},
      dpi:{type:'number',description:'placement 和 page 每英寸像素数，默认 144。'},
      background:{type:'string',enum:['transparent','white']},
      pdfPageOutput:{type:'object',description:'PDF 整页图像输出选项，见 PDF 技能。仅用于 imageMode=page。'},
      snapshot: { type: 'string', description: 'PPTX 可回传 document_read 的 content.snapshot，防止误取其他会话或版本的图像。PDF 指定 imageMode 或 resource 时须回传同版快照。' },
    },
    required: [],
  },
  document_edit: {
    description: '用当前 revision 经 Editor 修改 AST。按 document 技能选 command、PDF edit 或 XLSX direction。',
    properties: {
      id: text, command: nativeDocumentCommandSchema, edit: pdfEditSchema,
      previewOnly:{type:'boolean',description:'PDF edit 可先生成候选 AST，返回影响页、节点、编译可行性与警告，不改变当前版本。'},
      previewPage:{type:'integer',minimum:1,description:'预演时可选的候选页渲染页号。'},
      checkQuality: { type: 'boolean', description: '仅限 PPTX dryRun。比较当前与候选 AST 的整稿诊断，返回新增、消除和变化的问题，并实测最多 8 个变更页的文字排版。检查不完整时不推断问题已解决。' },
      dryRun: { type: 'boolean', description: '仅 PPTX。以相同权限和版本校验试运行命令或批处理，返回预计变化，不进入编辑、不修改历史。预检不能带 requestId。' },
      enterEdit: { type: 'boolean', description: 'PPTX 在阅读模式下修改时须明确选择进入编辑模式。仍要提供 revision 并通过文稿保护校验。' },
      direction: {type:'string',enum:['undo','redo'],description:'仅限 XLSX。撤销或重做最近一条文档操作，须核对当前 revision，不能同时提交 command。'},
      requestId: { type: 'string', maxLength: 256, description: 'DOCX 或 PDF、PPTX、XLSX（最多 128 字符）写操作的幂等请求 ID。相同文档、版本和命令的重试返回原始回执。' },
      revision: { type: 'integer', minimum: 0, description: '使用 document_read 返回的当前 revision，防止基于过期选区写入。' },
    },
    required: ['id', 'revision'],
  },
  document_save: {
    description: '校验版本并编译保存，path 可指定同格式副本。',
    properties: {
      id: text, path: text, revision: { type: 'integer', minimum: 0 },
    },
    required: ['id'],
  },
};

type Field = Record<string, unknown>;

// Only advertise the envelope and nested discriminators. The full selector
// schemas stay on the host, even for models with a large context window.
function publicField(field: Field): Field {
  const { description, properties, ...shape } = field;
  if (!properties) return shape;
  if(!isObject(properties))throw new Error('Invalid document tool fields');
  const required = strings(field.required) ? field.required : [];
  const keys = Object.hasOwn(properties, 'scope') ? ['scope'] : required;
  return {
    type: 'object', additionalProperties: true,
    properties: Object.fromEntries(keys.map(key => {
      const schema=properties[key];
      if(!isObject(schema))throw new Error('Unknown document tool field '+key);
      return [key, { type:schema.type }];
    })),
    ...(required.length ? { required } : {}),
  };
}

const limits: Partial<Record<keyof DocumentHandlers, Record<string, readonly string[]>>> = {
  document_create: { pdf: ['templatePath', 'templateVersion', 'pdfRecovery', 'previewOnly'], pptx: ['pptxInitialSlides'] },
  document_read: { docx: ['word'], xlsx: ['xlsx'], pptx: ['pptx'], pdf: ['pdf'] },
  document_render: { pptx: ['slideId', 'compareSaved', 'expectedRegion'],
    pdf: ['imageMode', 'occurrenceId', 'rect', 'dpi', 'background'] },
  document_edit: { xlsx: ['direction'], pptx: ['checkQuality', 'dryRun', 'enterEdit'], pdf: ['edit', 'previewOnly', 'previewPage'] },
};

export function selectedProperties(name: keyof DocumentHandlers, formats: readonly string[]) {
  const excluded = new Set(Object.entries(limits[name] ?? {}).flatMap(([format, keys]) => formats.includes(format) ? [] : keys));
  return Object.fromEntries(Object.entries(documentContracts[name].properties).filter(([key]) => !excluded.has(key)));
}

function isDocumentTool(name: string): name is keyof DocumentHandlers {
  return Object.hasOwn(documentContracts, name);
}

export function documentTools(handlers: DocumentHandlers, formats: readonly string[]): Tool[] {
  if (!formats.length) return [];
  return Object.keys(documentContracts).filter(isDocumentTool).map(name => {
    const readOnly = name === 'document_read' || name === 'document_open' || name === 'document_render';
    return documentTool(name, handlers[name], readOnly, formats);
  });
}

function documentTool(name: keyof DocumentHandlers, prepare: Tool['prepare'], readOnly: boolean, formats: readonly string[]): Tool {
  const { description, required } = documentContracts[name];
  const properties = selectedProperties(name, formats);
  const fields = Object.fromEntries(Object.entries(properties).map(([key, value]) => [key, publicField(value)]));
  const contract = { properties, required, additionalProperties: false };
  return tool(name, description, fields, required, (args, context) => {
    // This save operation has one contract for local and model callers.
    // Reject unknown fields before a write can be planned.
    if (context.callId !== undefined || name === 'document_save') validateToolInput(args, contract);
    if (context.documentAccess && name!=='document_read')
      throw Object.assign(new Error('当前文档授权仅允许读取指定范围的 AST'),{code:'DOCUMENT_SCOPE_DENIED'});
    return prepare(args, context);
  }, readOnly);
}

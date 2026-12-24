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
export const docxObjectScopes = ['charts', 'controls', 'styles', 'diagrams', 'comments', 'fields', 'bibliography'] as const;
export const docxReadScopes = ['overview', 'outline', 'body', 'section', 'paragraph', 'table', 'cell', 'search', 'package',
  ...docxObjectScopes, 'stories', 'bookmarks', 'drawings', 'equations', 'revisions', 'resources', 'fonts', 'digest', 'page', 'selection', 'readingOrder'] as const;
export const docxReviewModes = ['markup', 'original', 'final'] as const;

export const wordReadSelectorSchema = {
  type: 'object',
  description: 'DOCX 只读当前 AST。省略 word 时返回有界概览、标题和首批正文。按 continuation 续读，或用节点 ID 请求全文片段。',
  required: ['scope'],
  properties: {
    scope: { type: 'string', enum: [...docxReadScopes],
      description: 'readingOrder 按逻辑顺序读取标题、正文、表头关联、链接和注释。digest 读取当前 AST 的文本、格式、结构、关系和语义摘要。page 与 selection 读取当前桌面已排版的正文页和选区。overview 列出各节及版式，outline 列出标题，body 列出正文块。section、paragraph、table、cell 按节点 ID 读取。search 在正文和表格内查找文字。package 列出文档标准和包内各部件，可指定部件路径查看保留的未知 XML 节点。charts、controls、styles、diagrams、comments、fields、bibliography 分别列出正文图表、内容控件、命名样式、SmartArt、批注、字段和书目来源，各支持传 ID 获取细节。书目按唯一来源标签读取作者。stories 列出文本区域或按区域 ID 取内容。bookmarks、drawings、equations、revisions、resources、fonts 支持列表和单项读取。' },
    id: { type: 'string', description: '从此前读取结果取得的节点 ID。section、paragraph、table、cell 必填。package 可填写部件路径。图表、控件、样式、SmartArt、批注、字段和书目来源可填。' },
    viewId: { type:'string', minLength:1, maxLength:512, description:'page、selection、按页查询 fields 和 digest 使用的已排版视图标识。' },
    page: { type: 'integer', minimum: 1, description: 'page 读取物理页。fields 可按物理页查域的原始缓存和本页候选。均从 1 开始。' },
    nodeRef: { type: 'string', pattern: '^[0-9a-f]{64}$', description: '按 ID 读取后返回的节点引用。再次读取时可原样传回，核对是否仍为同一文档、版本、视图和节点。' },
    cursor: { type: 'string', maxLength: 96, description: '使用上次结果 nextCursor 继续读取相同版本与范围，不与 offset 同传。' },
    storyId: { type: 'string', description: '指定段落、表格、单元格或搜索所属文本区域 ID。search 可传 * 搜索全部区域。' },
    reviewMode: { type: 'string', enum: [...docxReviewModes], description: '默认含修订标记。原稿与最终稿中的位置仅用于该视图的阅读。' },
    query: { type: 'string', minLength: 1, maxLength: 512, description: 'search 按字面匹配，规范化组合字符。返回原文的 UTF-16 范围。' },
    matchCase: { type: 'boolean', description: 'search 是否区分大小写，默认忽略。' },
    exactWidth: { type: 'boolean', description: 'search 是否区分全角与半角字母、数字和标点，默认区分。' },
    offset: { type: 'integer', minimum: 0, description: '分页起点，默认 0，续读使用上次返回的 nextOffset。paragraph 的单位为 UTF-16。' },
    limit: { type: 'integer', minimum: 1, maximum: 8000, description: '本次最多返回的条数（最高 100）。paragraph 按 UTF-16 文字长度限制（最高 8000）。' },
    maxBytes: { type: 'integer', minimum: 2048, maximum: 8388608, description: '当前 AST 查询返回值的 UTF-8 字节上限，必要时按 nextCursor 继续。' },
    timeoutMs: { type: 'integer', minimum: 1, maximum: 60000, description: '查询时间上限，超时返回 docx-read-timeout，可缩小范围后重试。' },
    dependencies: { type: 'boolean', description: 'package 可列出嵌入部件与外部依赖，不访问外部地址。' },
    plotIndex: { type:'integer', minimum:0, description:'charts 指定图表 id 时，与 seriesIndex 一起使用。按返回的绘图区和系列索引分页读取当前 AST 数据点。' },
    seriesIndex: { type:'integer', minimum:0, description:'绘图区内从 0 起的系列索引。与 plotIndex 同时填写，返回类别、数值、坐标及气泡大小。' },
    commentText: { type:'boolean', description:'comments 指定批注 id 后按 UTF-16 偏移分段读取正文，按字素边界续读。' },
    explainFormat: { type: 'boolean', description: 'paragraph 可附样式继承路径、显式设置、最终属性与选段混合状态。table 和 cell 可附条纹声明、冲突、条件区域与底纹来源。' },
    column: { type: 'integer', minimum: 1, description: 'table 可选，只返回与指定网格列相交的单元格。第一列为 1。' },
  },
  additionalProperties: false,
};

import { canStopWordRestriction } from './editRestriction.js';

type Point = { paragraphId: string; offset: number };
type PermissionRange = { id: string; group?: string; editor?: string; colFirst?: number; colLast?: number; start: Point; end: Point };
type Block = { type?: string; id?: string; text?: string; rows?: Array<{ cells?: Array<{ blocks?: Block[] }> }> };
type Word = {
  blocks: Block[];
  contentControls?: Array<{ contentControlId?: string; type?: string; lock?: string }>;
  editableRanges?: PermissionRange[];
  settings?: { documentProtection?: { edit?: string; enforcement?: boolean; formatting?: boolean; hash?: string; hashValue?: string } };
};
type Command = Record<string, unknown>;

export function assertWordReadOnlyRangeEdit(word: Word, command: Command): void {
  const protection = word.settings?.documentProtection;
  if (!protection?.enforcement) return;
  const canStop = canStopWordRestriction(protection,command);
  if (!canStop && command.kind === 'word.setDocumentProtection') throw new Error('请先停止文档的编辑保护。');
  if (protection.edit === 'comments' || protection.edit === 'trackedChanges') {
    if (command.kind === 'word.setDocumentProtection' && command.protection === null && canStop) return;
    if (['word.addComment','word.updateComment','word.deleteComment','word.replyComment','word.setCommentResolved'].includes(String(command.kind))) return;
    if (protection.edit === 'comments') throw new Error('此文档仅允许添加、修改和管理批注。');
    if (command.materializeDirect !== true) {
      if (command.kind === 'word.setParagraph' && !command.paragraphFormat) return;
      if (!protection.formatting && (command.kind === 'word.setRunFormat' || command.kind === 'word.setParagraphFormat')) return;
    }
    throw new Error('此文档强制修订。请保留修订标记，或先停止保护。');
  }
  if (protection.edit === 'forms') {
    if (command.kind === 'word.setDocumentProtection' && canStop) return;
    // The planner resolves the body field against this revision and accepts only
    // a value. Generic field updates must remain unavailable under protection.
    if (command.kind === 'word.fillLegacyFormField') return;
    const control = word.contentControls?.find(item => item.contentControlId === command.contentControlId);
    const editable = control && !['both', 'content'].includes(control.lock ?? '')
      && ['plain-text', 'text', 'rich-text', 'date', 'checkbox', 'dropdown', 'combo-box'].includes(control.type ?? '');
    if (command.kind === 'word.updateContentControl' && editable) return;
    throw new Error('此 Word 文档已启用窗体保护。只能填写允许编辑的内容控件。');
  }
  if (protection.edit !== 'readOnly') return;
  if (command.kind === 'word.setDocumentProtection' && canStop) return;
  if (command.kind !== 'word.editTextSelection' && command.kind !== 'word.setRunFormat') {
    throw new Error('此 Word 文档已启用只读保护。请先停止保护，或在允许编辑的文本区间中修改。');
  }
  if (command.kind === 'word.setRunFormat' && protection.formatting) throw new Error('此 Word 文档已限制格式修改');
  const paragraphId = typeof command.paragraphId === 'string' ? command.paragraphId : '';
  const startOffset = Number(command.startOffset);
  const endOffset = Number(command.endOffset);
  if (!paragraphId || !Number.isSafeInteger(startOffset) || !Number.isSafeInteger(endOffset)
    || startOffset < 0 || endOffset < startOffset) throw new Error('请在允许编辑的区间中选择文本');
  const order = new Map<string, number>();
  function orderParagraphs(blocks: Block[]): void {
    for (const block of blocks) {
      if (block.type === 'paragraph' && block.id) order.set(block.id, order.size);
      if (block.type === 'table') for (const row of block.rows ?? []) for (const cell of row.cells ?? []) orderParagraphs(cell.blocks ?? []);
    }
  }
  orderParagraphs(word.blocks);
  const rank = (point: Point) => order.get(point.paragraphId);
  const inside = (min: Point, current: Point, max: Point) => {
    const low = rank(min), selected = rank(current), high = rank(max);
    if (low === undefined || selected === undefined || high === undefined) return false;
    return (low < selected || low === selected && min.offset <= current.offset)
      && (selected < high || selected === high && current.offset <= max.offset);
  };
  if (!(word.editableRanges ?? []).some(range => range.group === 'everyone' && !range.editor
    && range.colFirst === undefined && range.colLast === undefined
    && inside(range.start, { paragraphId, offset: startOffset }, range.end)
    && inside(range.start, { paragraphId, offset: endOffset }, range.end))) {
    throw new Error('选区超出了允许编辑的区间');
  }
}

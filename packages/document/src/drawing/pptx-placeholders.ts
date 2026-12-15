export type PptxPlaceholderContent = 'table' | 'chart' | 'diagram' | 'picture' | 'video' | 'audio';

type Fields = Readonly<Record<string, unknown>>;
const allContent: readonly PptxPlaceholderContent[] = ['table', 'chart', 'diagram', 'picture', 'video', 'audio'];
const media: readonly PptxPlaceholderContent[] = ['video', 'audio'];
const contentByType = new Map<string, readonly PptxPlaceholderContent[]>([
  ['obj', allContent], ['tbl', ['table']], ['chart', ['chart']], ['dgm', ['diagram']], ['pic', ['picture']], ['clipArt', ['picture']], ['media', media],
]);

function model(value: unknown): Fields {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Fields : {};
}
function items(value: unknown): readonly unknown[] { return Array.isArray(value) ? value : [] }

export function pptxPlaceholderContent(shape: Fields): readonly PptxPlaceholderContent[] {
  const placeholder = model(shape.placeholder);
  const locks = model(shape.locks);
  const bounds = model(shape.bounds);
  const kinds = typeof placeholder.type === 'string' ? contentByType.get(placeholder.type) : undefined;
  if (!kinds || shape.type !== 'shape' || shape.hidden === true || placeholder.index === 0xffffffff
      || locks.noSelect || locks.noTextEdit || !(Number(bounds.width) > 0) || !(Number(bounds.height) > 0)) return [];
  if (typeof shape.text === 'string' && shape.text.trim()) return [];
  const body = model(shape.textBody);
  const hasContent = items(body.paragraphs).some(value => {
    const paragraph = model(value);
    if (typeof paragraph.text === 'string' && paragraph.text.trim()) return true;
    return items(paragraph.runs).some(value => {
      const run = model(value);
      return (typeof run.text === 'string' && Boolean(run.text.trim()))
        || Boolean(run.field || run.fieldId || run.fieldType || run.math || run.href || run.hyperlink);
    });
  });
  return hasContent ? [] : kinds;
}

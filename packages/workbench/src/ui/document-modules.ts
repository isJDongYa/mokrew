// These imports describe the format packages' public client contracts only.
// The server resolves each URL against its active, permitted provider.
export interface Interfaces {
  pdf: typeof import('@mokrew/growth.document.pdf/ui');
  docx: typeof import('@mokrew/growth.document.docx/ui');
  xlsx: typeof import('@mokrew/growth.document.xlsx/ui');
  pptx: typeof import('@mokrew/growth.document.pptx/ui');
}

const editors: Readonly<Record<string, readonly string[]>> = JSON.parse(document.documentElement.dataset.documentEditors!);
const extensions = new Set(Object.values(editors).flat());

export function hasDocumentEditor(format: string): boolean {
  return Object.hasOwn(editors, format);
}

export function canOpenDocument(name: string, format?: keyof Interfaces): boolean {
  const dot = name.lastIndexOf('.');
  if (dot < 0) return false;
  const extension = name.slice(dot).toLowerCase();
  return format === undefined ? extensions.has(extension) : hasDocumentEditor(format) && editors[format]!.includes(extension);
}

export async function loadDocumentClient<F extends keyof Interfaces>(format: F): Promise<Interfaces[F]> {
  if (!hasDocumentEditor(format)) throw new Error('未安装文档编辑器 ' + format);
  const endpoint = '/_ui/document-' + format + '/index.js';
  const implementation = await import(endpoint) as Interfaces[F];
  if (implementation.uiVersion !== 1) throw new Error('文档界面版本不匹配 ' + format);
  return implementation;
}

export async function loadDocumentWorkspace() {
  if (!extensions.size) return;
  const fallback = document.documentElement.dataset.documentWorkspace;
  const entry = fallback ? '/_ui/document-' + fallback + '/workspace.js' : '/_ui/documents/index.js';
  const workspace = await import(entry) as typeof import('@mokrew/growth.documents/ui');
  if (workspace.uiVersion !== 1) throw new Error('文档工作台版本不匹配');
  return workspace;
}

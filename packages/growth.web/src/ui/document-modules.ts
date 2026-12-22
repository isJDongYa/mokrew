// These imports describe the format packages' public client contracts only.
// The server resolves each URL against its active, permitted provider.
interface Interfaces {
  docx: typeof import('@mokrew/growth.document.docx/ui');
  xlsx: typeof import('@mokrew/growth.document.xlsx/ui');
  pptx: typeof import('@mokrew/growth.document.pptx/ui');
}

type Client = Interfaces[keyof Interfaces];
const mounted = new WeakMap<Document, Map<Client, { style: HTMLStyleElement; views: number }>>();

function mountStyles(owner: Document, client: Client, format: string) {
  let styles = mounted.get(owner);
  if (!styles) mounted.set(owner, styles = new Map());
  let shared = styles.get(client);
  if (!shared) {
    if (!client.stylesheet) throw new Error('缺少文档控件样式 ' + format);
    const style = owner.createElement('style');
    style.dataset.documentUi = format;
    style.textContent = client.stylesheet;
    const base = owner.head.querySelector('link[href="/panels.css"]');
    owner.head.insertBefore(style, base?.nextSibling ?? null);
    styles.set(client, shared = { style, views: 0 });
  }
  shared.views++;
  return () => {
    if (--shared.views === 0) {
      shared.style.remove();
      styles.delete(client);
    }
  };
}

export function documentInterface(owner: Document) {
  let release: (() => void) | undefined;
  let generation = 0;
  let active: keyof Interfaces | undefined;
  let module: Interfaces[keyof Interfaces] | undefined;
  return {
    async attach(format: keyof Interfaces, signal: AbortSignal) {
      if (signal.aborted) return;
      const request = ++generation;
      if (format === active) return;
      if (!/^[a-z][a-z0-9-]+$/u.test(format)) throw new Error('无效的文档界面名称');
      const endpoint = '/_ui/document-' + format + '/index.js';
      const implementation = await import(endpoint) as Interfaces[typeof format];
      if (signal.aborted || generation !== request) return;
      if (implementation.uiVersion !== 1) throw new Error('文档界面版本不匹配 ' + format);
      const next = mountStyles(owner, implementation, format);
      release?.();
      release = next;
      active = format;
      module = implementation;
    },
    get<F extends keyof Interfaces>(format: F): Interfaces[F] {
      if (active !== format || !module) throw new Error('文档界面尚未挂载 ' + format);
      return module as Interfaces[F];
    },
    detach() {
      generation++;
      release?.();
      release = undefined;
      active = undefined;
      module = undefined;
    },
  };
}

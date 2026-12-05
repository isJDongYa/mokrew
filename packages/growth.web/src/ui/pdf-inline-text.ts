type InlineTextRun = Record<string, unknown> & { text: string; editTarget: Record<string, unknown> };
export type EditPdfInlineText = (pageNumber: number, run: InlineTextRun, replacement: string) => Promise<void>;
export type EditPdfInlineTextBlock = (pageNumber: number, block: Record<string, unknown>, replacement: string) => Promise<void>;

type SurfacePoint = { x: number; y: number };
type TextBlock = {
  text: string;
  start: SurfacePoint;
  end: SurfacePoint;
  bottom: SurfacePoint;
  edit: (replacement: string) => Promise<void>;
};

type Entry = {
  anchor: HTMLElement;
  surface: HTMLElement;
  pageNumber: number;
  run: InlineTextRun;
  start: number;
  end: number;
  block?: TextBlock;
};

type ActiveEdit = Entry & {
  frame: HTMLElement;
  input: HTMLInputElement | HTMLTextAreaElement;
  original: string;
  initialHeight: number;
  error: HTMLElement;
  events: AbortController;
  composing: boolean;
  afterComposition?: PromiseWithResolvers<void>;
  pending?: Promise<void>;
};

export function editablePdfInlineRun(run: Record<string, unknown> | undefined): InlineTextRun | undefined {
  if (!run || typeof run.text !== 'string' || !run.text.length || /[\r\n]/u.test(run.text) || run.source === 'ocr'
    || run.ocrBlock || run.glyphOutlineStatus === 'not-painted') return;
  const target = run.editTarget as InlineTextRun['editTarget'] | undefined;
  if (!target || typeof target.documentId !== 'string' || !Number.isSafeInteger(target.revision) || typeof target.nodeId !== 'string') return;
  return run as InlineTextRun;
}

export function createPdfInlineTextEditor(options: {
  signal: AbortSignal;
  label: string;
  viewport: HTMLElement;
  edit: EditPdfInlineText;
}) {
  const { signal, label, viewport, edit: apply } = options;
  let active: ActiveEdit | undefined;
  let opening = 0;

  function close(edit: ActiveEdit): void {
    if (active === edit) active = undefined;
    edit.events.abort();
    edit.afterComposition?.resolve();
    edit.frame.remove();
  }

  function cancel(): void {
    opening++;
    if (!active) return;
    const edit = active;
    const restore = document.activeElement === edit.input;
    close(edit);
    if (restore && !signal.aborted && edit.anchor.isConnected) edit.anchor.focus({ preventScroll: true });
  }

  function commit(): Promise<void> {
    const edit = active;
    if (!edit) return Promise.resolve();
    if (edit.composing) {
      const untilConfirmed = edit.afterComposition ??= Promise.withResolvers<void>();
      return untilConfirmed.promise.then(() => active === edit ? commit() : undefined);
    }
    if (edit.pending) return edit.pending;
    const replacement = edit.input.value;
    const restore = document.activeElement === edit.input;
    if (replacement === edit.original) {
      close(edit);
      if (restore && edit.anchor.isConnected) edit.anchor.focus({ preventScroll: true });
      return Promise.resolve();
    }
    edit.frame.setAttribute('aria-busy', 'true');
    edit.input.readOnly = true;
    edit.error.hidden = true;
    const block = edit.block;
    const useBlock = block && (block.text !== edit.run.text || replacement.includes('\n')
      || edit.input.scrollHeight > edit.initialHeight + 1);
    edit.pending = Promise.resolve().then(async () => {
      if (signal.aborted || active !== edit) return;
      if (restore && document.activeElement === edit.input) viewport.focus({ preventScroll: true });
      if (useBlock) await block.edit(replacement);
      else await apply(edit.pageNumber, edit.run, replacement);
    }).then(() => close(edit), error => {
      if (active === edit) {
        edit.pending = undefined;
        edit.input.readOnly = false;
        edit.frame.removeAttribute('aria-busy');
        edit.error.textContent = error instanceof Error ? error.message : String(error);
        edit.error.hidden = false;
        edit.input.setAttribute('aria-invalid', 'true');
        if (edit.frame.isConnected) edit.input.focus({ preventScroll: true });
      }
      throw error;
    });
    return edit.pending;
  }

  const receive = () => { void commit().catch(() => {}); };

  async function open(entry: Entry): Promise<void> {
    if (signal.aborted || !entry.anchor.isConnected) return;
    if (active?.anchor === entry.anchor) {
      active.input.focus({ preventScroll: true });
      return;
    }
    const requested = ++opening;
    if (active) {
      try { await commit(); }
      catch { return; }
    }
    if (signal.aborted || requested !== opening || !entry.anchor.isConnected) return;
    const frame = document.createElement('div');
    frame.className = 'pdf-inline-text';
    frame.style.left = entry.anchor.style.left;
    frame.style.top = entry.anchor.style.top;
    frame.style.fontSize = entry.anchor.style.fontSize;
    frame.style.transform = entry.anchor.style.transform;
    frame.style.inlineSize = Math.max(1, entry.anchor.offsetWidth) / Math.max(1, entry.surface.clientWidth) * 100 + '%';
    const appearance = entry.run.editorAppearance as Record<string,unknown> | undefined;
    if (appearance) {
      const family = typeof appearance.fontName==='string' ? appearance.fontName.replace(/^[A-Z]{6}\+/u,'') : '';
      if (family.startsWith('Times')) frame.style.fontFamily = '"Times New Roman",Times,serif';
      else if (family.startsWith('Courier')) frame.style.fontFamily = '"Courier New",Courier,monospace';
      else if (family.startsWith('Helvetica')) frame.style.fontFamily = 'Helvetica,Arial,sans-serif';
      else if (family) frame.style.fontFamily = JSON.stringify(family) + ',sans-serif';
      frame.style.fontWeight = appearance.bold===true ? '700' : '400';
      frame.style.fontStyle = appearance.italic===true ? 'italic' : 'normal';
      const color = appearance.color;
      if (Array.isArray(color) && color.length===3 && color.every(Number.isFinite)) {
        frame.style.color = 'rgb(' + color.map(channel=>Math.round(channel*255)).join(',') + ')';
      }
    }
    const input = entry.block ? document.createElement('textarea') : document.createElement('input');
    if (entry.block) {
      const { start, end, bottom } = entry.block;
      const width = entry.surface.clientWidth;
      const height = entry.surface.clientHeight;
      const inlineX = (end.x - start.x) * width;
      const inlineY = (end.y - start.y) * height;
      const blockSize = Math.hypot((bottom.x - start.x) * width, (bottom.y - start.y) * height);
      frame.dataset.textBlock = '';
      frame.style.left = start.x * 100 + '%';
      frame.style.top = start.y * 100 + '%';
      frame.style.transformOrigin = '0 0';
      frame.style.transform = 'rotate(' + Math.atan2(inlineY, inlineX) + 'rad)';
      frame.style.inlineSize = Math.hypot(inlineX, inlineY) / Math.max(1, width) * 100 + '%';
      frame.style.setProperty('--pdf-inline-text-height', blockSize / Math.max(1, width) * 100 + 'cqw');
    } else (input as HTMLInputElement).type = 'text';
    input.className = 'pdf-inline-text-input';
    input.setAttribute('aria-label', label);
    input.setAttribute('autocomplete', 'off');
    input.spellcheck = false;
    const original = entry.block?.text ?? entry.run.text;
    input.value = original;
    const error = document.createElement('div');
    error.className = 'pdf-inline-text-error';
    error.setAttribute('role', 'alert');
    error.hidden = true;
    const events = new AbortController();
    const listener = { signal: events.signal };
    const edit: ActiveEdit = { ...entry, frame, input, error, events, original, initialHeight: 0, composing: false };
    active = edit;
    frame.append(input, error);
    for (const name of ['pointerdown', 'pointermove', 'pointerup', 'click', 'dblclick', 'contextmenu', 'cut', 'copy', 'paste']) {
      frame.addEventListener(name, event => event.stopPropagation(), listener);
    }
    input.addEventListener('compositionstart', () => { edit.composing = true; }, listener);
    input.addEventListener('compositionend', () => {
      edit.composing = false;
      const waiting = edit.afterComposition;
      edit.afterComposition = undefined;
      waiting?.resolve();
    }, listener);
    input.addEventListener('input', () => {
      edit.error.hidden = true;
      input.removeAttribute('aria-invalid');
    }, listener);
    const keyboardTarget: HTMLElement = input;
    keyboardTarget.addEventListener('keydown', event => {
      if (event.isComposing || edit.composing || event.keyCode === 229) {
        event.stopPropagation();
        return;
      }
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        if (!edit.pending) cancel();
      } else if (event.key === 'Enter' && (!edit.block || event.ctrlKey || event.metaKey ||
        (!event.shiftKey && !edit.original.includes('\n') && !input.value.includes('\n')))) {
        event.preventDefault();
        event.stopPropagation();
        receive();
      }
    }, listener);
    input.addEventListener('blur', receive, listener);
    entry.surface.append(frame);
    edit.initialHeight = input.scrollHeight;
    input.focus({ preventScroll: true });
    input.setSelectionRange(entry.start, entry.end);
  }

  signal.addEventListener('abort', cancel, { once: true });
  return { open, commit, cancel, hasEdit: () => active !== undefined, owns: (surface: HTMLElement) => active?.surface === surface };
}

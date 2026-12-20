import { menuRect } from '@mokrew/workbench/workbench';
import type { Rect } from '@mokrew/workbench/workbench';

export function element<K extends keyof HTMLElementTagNameMap>(tag: K, name = '', text?: string): HTMLElementTagNameMap[K] {
  const value = document.createElement(tag);
  value.className = name;
  if (text !== undefined) value.textContent = text;
  return value;
}
export function icon(name: string): HTMLElement {
  const entry = element('span', 'icon');
  entry.setAttribute('aria-hidden', 'true');
  entry.style.setProperty('--icon', 'url("/vendor/icons/' + name + '.svg")');
  return entry;
}
export function resourceIcon(name: string, mime?: string): HTMLElement {
  let kind = 'other';
  let glyph = 'file';
  if (mime?.startsWith('image/') || /\.(png|jpe?g|gif|webp|svg|avif|heic|heif|bmp|tiff?)$/i.test(name)) {
    kind = 'image';
    glyph = 'file-image';
  } else if (mime?.startsWith('audio/') || /\.(wav|mp3|m4a|ogg|flac|aac|opus|aiff)$/iu.test(name)) {
    kind = 'audio';
    glyph = 'file-audio';
  } else if (mime?.startsWith('video/') || /\.(mp4|mov|mkv|webm|avi|m4v|ogv)$/iu.test(name)) {
    kind = 'video';
    glyph = 'file-video';
  } else if (mime === 'application/pdf' || /\.pdf$/i.test(name)) {
    kind = 'pdf';
    glyph = 'file-text';
  } else if (mime?.includes('spreadsheet') || mime === 'application/vnd.ms-excel' || /\.(xlsx|xls|csv|tsv)$/i.test(name)) {
    kind = 'sheet';
    glyph = 'file-spreadsheet';
  } else if (mime?.includes('presentation') || mime === 'application/vnd.ms-powerpoint' || /\.pptx?$/i.test(name)) {
    kind = 'slides';
    glyph = 'presentation';
  } else if (mime?.includes('wordprocessing') || mime === 'application/msword' || /\.(docx?|odt|rtf)$/i.test(name)) {
    kind = 'word';
    glyph = 'file-text';
  } else if (/\.(md|markdown)$/i.test(name)) {
    kind = 'markdown';
    glyph = 'file-text';
  } else if (/\.txt$/i.test(name)) glyph = 'file-text';
  else if (/\.(?:[cm]?[jt]sx?|py|html?|s?css|rs|sh|go|java|jsonc?|ya?ml|toml|xml)$/i.test(name)) {
    kind = 'code';
    glyph = 'file-code';
  } else if (/\.(zip|rar|tar|gz|7z)$/i.test(name)) {
    kind = 'archive';
    glyph = 'file-archive';
  }
  const badge = icon(glyph);
  badge.dataset.kind = kind;
  return badge;
}
export function button(label: string, callback: (event: MouseEvent) => void, glyph?: string, css?: string): HTMLButtonElement {
  const control = element('button', [glyph ? 'icon-button' : '', css ?? ''].join(' '), glyph ? undefined : label);
  control.type = 'button';
  if (glyph) control.dataset.hint = label;
  control.setAttribute('aria-label', label);
  if (glyph) control.append(icon(glyph));
  control.addEventListener('click', callback);
  return control;
}
export function textButton(label: string, callback: (event: MouseEvent) => void, glyph: string, css = ''): HTMLButtonElement {
  const control = button(label, callback, undefined, 'text-button ' + css);
  control.prepend(icon(glyph));
  return control;
}
export function updateIconButton(control: HTMLButtonElement, label: string, glyph: string): void {
  control.dataset.hint = label;
  control.setAttribute('aria-label', label);
  control.replaceChildren(icon(glyph));
}
export function input(placeholder: string, value = '', type = 'text'): HTMLInputElement {
  const entry = element('input');
  entry.type = type;
  entry.placeholder = placeholder;
  entry.setAttribute('aria-label', placeholder);
  entry.value = value;
  return entry;
}
export function field(label: string, control: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement): HTMLLabelElement {
  const wrapper = element('label', 'field');
  wrapper.append(element('span', '', label), control);
  return wrapper;
}
export type Anchor = HTMLElement | Rect;
export interface MenuAction {
  label: string;
  icon?: string;
  shortcut?: string;
  sample?: () => HTMLElement;
  swatch?: string;
  leadingSample?: () => HTMLElement;
  danger?: boolean;
  disabled?: boolean;
  disabledReason?: string;
  checked?: boolean;
  checkbox?: boolean;
  toggle?: boolean;
  checkedRole?: 'menuitemcheckbox' | 'menuitemradio';
  separated?: boolean;
  preview?: (active: boolean) => void;
  run: () => void;
  children?: MenuAction[];
  hoverOpen?: boolean;
  splitLabel?: string;
}
interface Layer {
  element: HTMLElement;
  passive: boolean;
  restore?: HTMLElement;
  owner?: HTMLElement;
  consumeOwnerEscape?: boolean;
  busy: () => boolean;
  cleanup: () => void;
}
type PopupOptions = {
  replace?: boolean;
  modal?: boolean;
  manageDialogFocus?: boolean;
  initialFocus?: HTMLElement;
  side?: 'top' | 'bottom' | 'right';
  onClose?: () => void;
  passive?: boolean;
  preserveFocus?: boolean;
  hoverMenu?: boolean;
  owner?: HTMLElement;
  boundary?: HTMLElement;
  consumeOwnerEscape?: boolean;
  heightLimit?: number;
};

export class Popups {
  private readonly layers: Layer[] = [];
  private hintAnchor?: HTMLElement;
  private hintTimer?: number;
  constructor(readonly host: HTMLElement) {
    document.addEventListener('keydown', event => {
      if (event.key !== 'Escape' || event.isComposing || event.keyCode === 229
        || event.target instanceof HTMLElement && event.target.hasAttribute('data-slide-format-input')) return;
      this.hideHint();
      const layer = this.layers.at(-1);
      if (!layer) return;
      const inOwner = event.target instanceof Node && layer.owner?.contains(event.target);
      if (!inOwner || layer.consumeOwnerEscape) {
        event.preventDefault();
        event.stopPropagation();
      }
      if (!layer.busy()) this.remove(layer, !inOwner);
    }, { capture: true });
    document.addEventListener('pointerover', event => {
      if (event.pointerType === 'mouse') this.scheduleHint(event.target, 450);
    });
    document.addEventListener('focusin', event => {
      if (event.target instanceof HTMLElement && event.target.matches(':focus-visible')) this.scheduleHint(event.target, 200);
    });
    const leave = (event: PointerEvent | FocusEvent) => {
      if (event.target instanceof Node && this.hintAnchor?.contains(event.target)
        && !(event.relatedTarget instanceof Node && this.hintAnchor.contains(event.relatedTarget))) this.hideHint();
    };
    document.addEventListener('pointerout', leave);
    document.addEventListener('focusout', leave);
    document.addEventListener('pointerdown', () => this.hideHint(), { capture: true });
  }
  private hideHint(): void {
    clearTimeout(this.hintTimer);
    this.hintAnchor = undefined;
    if (this.layers.at(-1)?.passive) this.close();
  }
  private scheduleHint(target: EventTarget | null, wait: number): void {
    const anchor = target instanceof Element ? target.closest<HTMLElement>('[data-hint]') : undefined;
    if (!anchor || anchor === this.hintAnchor || anchor.matches(':disabled')
      || this.layers.some(layer => !layer.passive)) return;
    this.hideHint();
    this.hintAnchor = anchor;
    this.hintTimer = window.setTimeout(() => {
      const label = anchor.dataset.hint;
      if (!anchor.isConnected || !label) return;
      const hint = element('div', 'workbench-hint', label);
      hint.setAttribute('role', 'tooltip');
      const observation = new MutationObserver(() => {
        if (anchor.dataset.hint !== label || anchor.matches(':disabled')) this.hideHint();
      });
      observation.observe(anchor, { attributes: true, attributeFilter: ['data-hint', 'disabled'] });
      this.open(anchor, hint, false, false, anchor.closest('#activity') ? 'right' : 'bottom',
        () => { observation.disconnect(); this.hintAnchor = undefined }, true);
    }, wait);
  }
  close(restore = false): void {
    const layer = this.layers.at(-1);
    if (layer) this.remove(layer, restore);
  }
  private remove(layer: Layer, restore = false): void {
    const index = this.layers.indexOf(layer);
    if (index < 0) return;
    for (const child of this.layers.slice(index + 1).reverse()) {
      if (child.restore && layer.element.contains(child.restore)) this.remove(child);
    }
    this.layers.splice(index, 1);
    layer.cleanup();
    layer.element.remove();
    if (restore && layer.restore?.isConnected) layer.restore.focus();
  }
  closeAll(): void { while (this.layers.length) this.close() }
  returnsFocusTo(target: Node, origin: HTMLElement): boolean {
    let focus = target;
    for (const layer of this.layers.slice().reverse()) {
      if (layer.element.contains(focus) && layer.restore) focus = layer.restore;
    }
    return origin.contains(focus);
  }
  open(anchor: Anchor, body: HTMLElement, replace = true, modal = false,
    side: 'bottom' | 'right' = 'bottom', onClose?: () => void, passive = false): () => void {
    return this.present(anchor, body, { replace, modal, side, onClose, passive });
  }
  suggestions(anchor: HTMLElement, body: HTMLElement, onClose: () => void): void {
    this.present(anchor, body, {preserveFocus:true, owner:anchor, onClose});
  }
  dialog(anchor: Anchor, body: HTMLElement, onClose: () => void): () => void {
    body.setAttribute('role', 'dialog');
    body.setAttribute('aria-modal', 'true');
    return this.present(anchor, body, { modal: true, manageDialogFocus: true, onClose });
  }
  toolbar(anchor: () => Rect | undefined, body: HTMLElement, onClose?: () => void, owner?: HTMLElement,
    constraints: HTMLElement | Pick<PopupOptions, 'consumeOwnerEscape'> = {}): () => void {
    const { boundary, consumeOwnerEscape } = constraints instanceof HTMLElement ? { boundary: constraints, consumeOwnerEscape:undefined }
      : { boundary:undefined, consumeOwnerEscape:constraints.consumeOwnerEscape };
    return this.present(anchor, body, { side: 'top', preserveFocus: true, onClose, owner, boundary, consumeOwnerEscape });
  }
  listbox(anchor: HTMLElement, body: HTMLElement, onClose: () => void): () => void {
    return this.present(anchor, body, { replace: false, preserveFocus: true, onClose, owner: anchor, heightLimit: 210 });
  }
  private present(anchor: Anchor | (() => Rect | undefined), body: HTMLElement, {
    replace = true, modal = false, manageDialogFocus = false, side = 'bottom', onClose, passive = false, preserveFocus = false, hoverMenu = false, boundary, owner, consumeOwnerEscape,
    heightLimit = Infinity, initialFocus,
  }: PopupOptions): () => void {
    if (!passive) this.hideHint();
    if (replace) this.closeAll();
    const layer = element('div', 'overlay-layer');
    const busy = () => manageDialogFocus && body.getAttribute('aria-busy') === 'true';
    if (!passive && !preserveFocus && (!hoverMenu || replace)) {
      const frame = element('div', 'backdrop' + (modal ? ' modal' : ''));
      frame.addEventListener('pointerdown', () => { if (!busy()) hoverMenu ? this.closeAll() : this.close(false) });
      layer.append(frame);
    }
    body.style.visibility = 'hidden';
    layer.append(body);
    const wordLayers = document.fullscreenElement?.querySelector<HTMLElement>(':scope > [data-word-full-overlays]');
    (wordLayers ?? this.host).append(layer);
    const restore = !passive && document.activeElement instanceof HTMLElement ? document.activeElement : undefined;
    const wordParent = side === 'right' && anchor instanceof HTMLElement && anchor.closest('[data-word-menu]')
      && anchor.matches('[aria-haspopup="menu"]') ? anchor : undefined;
    wordParent?.setAttribute('aria-expanded', 'true');
    const wordTrigger = passive ? undefined : anchor instanceof HTMLElement &&
      anchor.matches('[data-word-split-arrow], [data-word-ribbon] button[aria-haspopup]')
      ? anchor : restore?.hasAttribute('data-word-split-arrow') ? restore : undefined;
    if (wordTrigger) {
      wordTrigger.setAttribute('aria-expanded', 'true');
      wordTrigger.setAttribute('aria-haspopup', body.getAttribute('role') === 'menu' ? 'menu' : 'dialog');
    }
    const hintGroup = passive && anchor instanceof HTMLElement ? anchor.closest('[data-hint-group]') : undefined;
    const update = () => {
      if (anchor instanceof HTMLElement && (!anchor.isConnected || !anchor.getClientRects().length)) {
        if (this.layers.at(-1)?.element === layer) this.close();
        return;
      }
      let rect = typeof anchor === 'function' ? anchor() : anchor instanceof HTMLElement ? anchor.getBoundingClientRect() : anchor;
      if (hintGroup && rect) {
        // Keep the hint aligned to its button without covering another row.
        const bounds = hintGroup.getBoundingClientRect();
        rect = { x: rect.x, width: rect.width, y: bounds.y, height: bounds.height };
      }
      const view = window.visualViewport;
      let viewport = view ? { x: view.offsetLeft, y: view.offsetTop, width: view.width, height: view.height }
        : { x: 0, y: 0, width: innerWidth, height: innerHeight };
      if (boundary) {
        const bounds = boundary.getBoundingClientRect();
        const x = Math.max(viewport.x, bounds.left), y = Math.max(viewport.y, bounds.top);
        viewport = { x, y, width: Math.max(0, Math.min(viewport.x + viewport.width, bounds.right) - x),
          height: Math.max(0, Math.min(viewport.y + viewport.height, bounds.bottom) - y) };
      }
      if (!rect || rect.x > viewport.x + viewport.width || rect.y > viewport.y + viewport.height
        || rect.x + rect.width < viewport.x || rect.y + rect.height < viewport.y) {
        if (this.layers.at(-1)?.element === layer) this.close();
        return;
      }
      const area = menuRect(rect, { width: Math.max(passive || preserveFocus ? 0 : 140, body.scrollWidth + 2),
        height: Math.min(heightLimit, body.scrollHeight + 2) },
        viewport, { point: typeof anchor !== 'function' && !(anchor instanceof HTMLElement), gap: 4, padding: 6, side });
      if (wordParent) {
        wordParent.dataset.wordSubmenu = area.x < rect.x ? 'left' : 'right';
        body.style.minInlineSize = Math.min(area.width, 164) + 'px';
      }
      body.style.left = area.x + 'px';
      body.style.top = area.y + 'px';
      body.style.maxWidth = area.width + 'px';
      body.style.maxHeight = area.height + 'px';
      const x = Math.max(0, Math.min(area.width, rect.x + rect.width / 2 - area.x));
      const y = Math.max(0, Math.min(area.height, rect.y + rect.height / 2 - area.y));
      body.style.transformOrigin = x + 'px ' + y + 'px';
      body.style.visibility = 'visible';
      body.classList.add('popup-enter');
    };
    const observer = new ResizeObserver(update);
    observer.observe(body);
    if (boundary) observer.observe(boundary);
    if (body.childElementCount === 1 && body.firstElementChild) observer.observe(body.firstElementChild);
    if (anchor instanceof HTMLElement) observer.observe(anchor);
    if (hintGroup) observer.observe(hintGroup);
    window.addEventListener('resize', update);
    window.visualViewport?.addEventListener('resize', update);
    window.visualViewport?.addEventListener('scroll', update);
    document.addEventListener('scroll', update, true);
    const outside = (event: PointerEvent) => {
      if (event.target instanceof Node && !body.contains(event.target) && !owner?.contains(event.target)) this.remove(entry);
    };
    const entry: Layer = {
      element: layer, passive, restore, owner, consumeOwnerEscape, busy, cleanup: () => {
        observer.disconnect(); window.removeEventListener('resize', update); document.removeEventListener('scroll', update, true);
        window.visualViewport?.removeEventListener('resize', update);
        window.visualViewport?.removeEventListener('scroll', update);
        if (preserveFocus) document.removeEventListener('pointerdown', outside, true);
        wordTrigger?.setAttribute('aria-expanded', 'false');
        if (wordParent) {
          wordParent.setAttribute('aria-expanded', 'false');
          delete wordParent.dataset.wordSubmenu;
        }
        onClose?.();
      },
    };
    this.layers.push(entry);
    if (preserveFocus) document.addEventListener('pointerdown', outside, true);
    update();
    if (manageDialogFocus) {
      const controls = () => [...body.querySelectorAll<HTMLElement>(
        ':is(input:not([type="hidden"]), textarea, select, button, a[href], [tabindex]):not(:disabled):not([tabindex="-1"])',
      )].filter(control => control.getClientRects().length);
      body.addEventListener('keydown', event => {
        if (event.key !== 'Tab') return;
        const available = controls();
        const edge = event.shiftKey ? available[0] : available.at(-1);
        if (document.activeElement !== edge) return;
        const next = event.shiftKey ? available.at(-1) : available[0];
        event.preventDefault();
        next?.focus();
      });
      controls()[0]?.focus({ preventScroll: true });
    } else if (!passive && !preserveFocus) {
      if (initialFocus) initialFocus.focus({ preventScroll: true });
      else body.querySelector<HTMLElement>(wordTrigger
      ? 'input:not([type="hidden"]):enabled, textarea:enabled, select:enabled, button:enabled'
      : 'input:not([type="hidden"]), textarea, button:not([disabled])')?.focus();
    }
    return () => this.remove(entry);
  }
  menu(anchor: Anchor, actions: MenuAction[], options: {
    caption?: string; session?: boolean; nested?: boolean; toolbar?: HTMLElement; preserveFocus?: boolean; onClose?: () => void;
    word?: boolean; initialFocus?:number; minWidth?: number; restoreFocus?: HTMLElement; hoverMenu?: boolean;
  } = {}): () => void {
    const panel = element('div', 'menu' + (options.session ? ' menu--session' : ''));
    if (options.word || (anchor instanceof HTMLElement && anchor.closest('[data-word-menu], [data-word-ribbon], .document-pane[data-office-format="docx"]'))) {
      panel.dataset.wordMenu = '';
    }
    let previewing: MenuAction['preview'];
    let hoverTimer:number|undefined;
    let hovered:HTMLButtonElement|undefined;
    const canHover=actions.some(item=>item.hoverOpen);
    const closeHovered=()=>{
      window.clearTimeout(hoverTimer);
      if (hovered) this.close();
    };
    panel.setAttribute('role', 'menu');
    let timer: number | undefined;
    if (options.minWidth) panel.style.minInlineSize=`min(${options.minWidth}px, calc(100vw - 12px))`;
    if (options.hoverMenu) panel.classList.add('menu--quick');
    const closeChildren = () => {
      const index = this.layers.findIndex(layer => layer.element.contains(panel));
      if (index >= 0) while (this.layers.length > index + 1) this.close();
    };
    if (options.caption) panel.append(element('div', 'menu-label', options.caption));
    for (const item of actions) {
      if (item.separated) {
        const separator = element('hr', 'menu-separator');
        separator.setAttribute('role', 'separator');
        panel.append(separator);
      }
      const entry = button(item.label, () => {
        if (canHover) closeHovered();
        if (item.splitLabel || !item.children?.length) { this.closeAll(); item.run?.(); return }
        if (options.hoverMenu) {
          window.clearTimeout(timer);
          if (entry.getAttribute('aria-expanded') === 'true') return;
          closeChildren();
          entry.setAttribute('aria-expanded', 'true');
        }
        this.menu(entry, item.children, {
          nested: true, session: options.session, hoverMenu: options.hoverMenu,
          restoreFocus: options.hoverMenu ? entry : undefined,
          onClose: options.hoverMenu ? () => entry.setAttribute('aria-expanded', 'false') : undefined,
        });
      }, undefined, item.danger ? 'danger' : '');
      if (item.icon) entry.prepend(icon(item.icon));
      if (item.sample) entry.append(item.sample());
      if (item.leadingSample) entry.prepend(item.leadingSample());
      if (item.swatch) {
        entry.replaceChildren();
        entry.style.setProperty('--menu-swatch', item.swatch);
        entry.classList.add('menu-color');
        entry.dataset.hint = item.label;
      }
      entry.disabled = item.disabled === true;
      if (entry.disabled && item.disabledReason) {
        entry.title = item.disabledReason;
        const detail = element('span', 'menu-disabled-label');
        detail.append(element('span', '', item.label), element('small', '', item.disabledReason));
        detail.setAttribute('aria-hidden', 'true');
        entry.replaceChildren(detail);
        entry.setAttribute('aria-description', item.disabledReason);
      }
      if (entry.querySelector('.menu-disabled-label') && item.icon) entry.prepend(icon(item.icon));
      entry.setAttribute('role', item.checked === undefined ? 'menuitem' : item.checkedRole ?? (item.checkbox || item.toggle ? 'menuitemcheckbox' : 'menuitemradio'));
      if (item.checked !== undefined) {
        entry.setAttribute('aria-checked', String(item.checked));
        if (item.checkedRole) {
          const indicator = element('span', 'menu-check-indicator');
          indicator.setAttribute('aria-hidden', 'true');
          if (item.checked) indicator.append(icon('check'));
          entry.prepend(indicator);
        }
      }
      if (item.checkbox) {
        const check=icon('check');
        check.style.visibility=item.checked?'visible':'hidden';
        entry.prepend(check);
      }
      if (item.shortcut) entry.append(element('kbd', 'shortcut', item.shortcut));
      if (item.preview && !entry.disabled) {
        const preview = item.preview;
        const enter = () => {
          if (previewing === preview) return;
          previewing?.(false);
          previewing = preview;
          preview(true);
        };
        const leave = () => {
          if (previewing !== preview) return;
          previewing = undefined;
          preview(false);
        };
        entry.addEventListener('pointerenter', enter);
        entry.addEventListener('pointerleave', leave);
        entry.addEventListener('focus', enter);
        entry.addEventListener('blur', leave);
      }
      if (item.children?.length && item.splitLabel) {
        const pair=element('div','menu-split-action');
        const choices=item.children;
        const more=button(item.splitLabel,()=>{
          more.setAttribute('aria-expanded','true');
          this.menu(more,choices,{nested:true,session:options.session,
            onClose:()=>more.setAttribute('aria-expanded','false')});
        },'chevron-down');
        more.setAttribute('role','menuitem');
        more.setAttribute('aria-haspopup','menu');
        more.setAttribute('aria-expanded','false');
        more.disabled=choices.every(action=>action.disabled);
        entry.addEventListener('keydown',event=>{
          if (event.key!=='ArrowRight' || more.disabled) return;
          event.preventDefault();event.stopPropagation();
          more.focus();more.click();
        });
        pair.append(entry,more);
        panel.append(pair);
        continue;
      }
      if (item.children?.length) {
        entry.setAttribute('aria-haspopup', 'menu');
        if (panel.hasAttribute('data-word-menu')) entry.setAttribute('aria-expanded', 'false');
        entry.append(icon('chevron-right'));
      }
      if (canHover) {
        entry.addEventListener('pointerenter',event=>{
          if (event.pointerType!=='mouse') return;
          window.clearTimeout(hoverTimer);
          if (entry===hovered) return;
          hoverTimer=window.setTimeout(()=>{
            if (!entry.isConnected || !entry.matches(':hover')) return;
            closeHovered();
            if (!item.hoverOpen || !item.children?.length || entry.disabled) return;
            hovered=entry;
            entry.setAttribute('aria-expanded','true');
            this.menu(entry,item.children,{nested:true,preserveFocus:true,onClose:()=>{
              entry.setAttribute('aria-expanded','false');
              hovered=undefined;
            }});
          },140);
        });
        entry.addEventListener('pointerleave',()=>window.clearTimeout(hoverTimer));
      }
      if (options.hoverMenu) {
        entry.addEventListener('pointerenter', event => {
          if (event.pointerType !== 'mouse') return;
          window.clearTimeout(timer);
          timer = window.setTimeout(() => {
            if (!entry.isConnected || !entry.matches(':hover')) return;
            if (item.children?.length && !entry.disabled) entry.click();
            else closeChildren();
          }, 150);
        });
      }
      panel.append(entry);
    }
    panel.addEventListener('keydown', event => {
      if (options.initialFocus!==undefined && (event.key==='Enter' || event.key===' ')) {
        event.preventDefault();
        event.stopPropagation();
        const target=document.activeElement;
        if (target instanceof HTMLButtonElement && panel.contains(target)) target.click();
        return;
      }
      if (event.key === 'ArrowRight' && (document.activeElement as HTMLElement)?.getAttribute('aria-haspopup') === 'menu') {
        event.preventDefault();
        (document.activeElement as HTMLElement).click();
        return;
      }
      if (event.key === 'ArrowLeft' && options.nested) { event.preventDefault(); this.close(true); return }
      const letter = panel.hasAttribute('data-word-menu') && !event.isComposing && !event.altKey && !event.metaKey &&
        !event.ctrlKey && /^\p{L}$/u.test(event.key) ? event.key.toLocaleLowerCase() : '';
      if (!letter && !['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) return;
      event.preventDefault();
      const entries = [...panel.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
      const index = entries.indexOf(document.activeElement as HTMLButtonElement);
      // Search after the current item and wrap so repeated initials cycle.
      const next = letter ? [...entries.slice(index + 1), ...entries.slice(0, index + 1)]
        .find(entry => entry.ariaLabel?.trimStart().toLocaleLowerCase().startsWith(letter))
        : entries[event.key === 'Home' ? 0 : event.key === 'End' ? entries.length - 1
          : (index + (event.key === 'ArrowDown' ? 1 : -1) + entries.length) % entries.length];
      next?.focus();
      next?.scrollIntoView({ block: 'nearest' });
    });
    const body = options.toolbar ? element('div', 'menu-with-toolbar') : panel;
    if (options.toolbar) body.append(options.toolbar,panel);
    options.restoreFocus?.focus({ preventScroll: true });
    return this.present(anchor, body, { replace: !options.nested, side: options.nested ? 'right' : 'bottom',
      initialFocus: options.initialFocus !== undefined ? panel.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')[options.initialFocus]
        : options.toolbar ? panel.querySelector<HTMLElement>('button:not(:disabled)') ?? undefined : undefined,
      hoverMenu: options.hoverMenu, preserveFocus: options.preserveFocus, onClose: () => {
        window.clearTimeout(hoverTimer); window.clearTimeout(timer);
        previewing?.(false); options.onClose?.();
      } });
  }
}

export function cursor(event: MouseEvent): Rect {
  return { x: event.clientX, y: event.clientY, width: 0, height: 0 };
}

export function syncChildren(parent: HTMLElement, children: HTMLElement[]): void {
  const visible = new Set(children);
  for (const child of [...parent.children]) if (!visible.has(child as HTMLElement)) child.remove();
  let next = parent.firstElementChild;
  for (const child of children) {
    if (child === next) next = next.nextElementSibling;
    else parent.insertBefore(child, next);
  }
}

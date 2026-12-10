import { button, element, updateIconButton } from './dom.js';
import { bindMarkdownAssets } from './markdown-assets.js';
import type { MarkdownFile } from './markdown-assets.js';
import { highlightMarkdownCode, markdownHtml } from './markdown-engine.js';
import type { Workbench } from './web.js';
import { fontFamily, loadFont, readingSizeChanged } from './typography.js';

type MarkdownPlugins = Window & {
  DOMPurify?: { sanitize(text: string, options?: object): string };
  katex?: { render(text: string, host: HTMLElement, options: object): void };
};
type PreviewHeading = { title: string; slug: string; node: HTMLHeadingElement };
export interface RenderedMarkdown {
  element: HTMLElement;
  dispose: () => void;
}
interface MarkdownOptions {
  variant: 'preview' | 'chat';
  file?: MarkdownFile;
}

const plugins = window as MarkdownPlugins;
const outlineMarkers = new Set(['[toc]', '[[toc]]', '[目录]', '[[目录]]']);
const mermaidUrl = '/preview-mermaid/mermaid.esm.min.mjs';
type Mermaid = typeof import('mermaid').default;
type DiagramTheme = 'light' | 'dark';
let mermaid: Promise<Mermaid> | undefined;
let diagramStyle: { size: number; theme: DiagramTheme } | undefined;
let diagramQueue: Promise<unknown> = Promise.resolve();
const diagramColors = {
  light: {
    darkMode: false, background: '#efede8', textColor: '#362e24', primaryColor: '#e2ded6',
    primaryBorderColor: '#7a7367', primaryTextColor: '#362e24', lineColor: '#6b635a',
    secondaryColor: '#e9e4da', tertiaryColor: '#f7f4ed',
  },
  dark: {
    darkMode: true, background: '#171717', primaryColor: '#1e1e1e', primaryBorderColor: '#3a3a3a', primaryTextColor: '#e0e0e0',
    lineColor: '#555555', secondaryColor: '#252525', tertiaryColor: '#2a2a2a',
    mainBkg: '#1e1e1e', nodeBorder: '#3a3a3a', nodeTextColor: '#e0e0e0',
    clusterBkg: '#1a1a1a', clusterBorder: '#2e2e2e', clusterTitleTextColor: '#999999',
    edgeLabelBackground: '#1e1e1e', edgeLabelColor: '#bbbbbb', titleColor: '#e0e0e0',
    actorBorder: '#3a3a3a', actorBkg: '#1e1e1e', actorTextColor: '#e0e0e0',
    signalColor: '#555555', signalTextColor: '#bbbbbb', labelBoxBkgColor: '#1e1e1e',
    labelBoxBorderColor: '#3a3a3a', labelTextColor: '#bbbbbb', loopTextColor: '#999999',
    activationBorderColor: '#3a3a3a', activationBkgColor: '#252525', sequenceNumberColor: '#666666',
    classText: '#e0e0e0', stateLabelColor: '#bbbbbb', stateBkg: '#1e1e1e', stateBorder: '#3a3a3a',
    stateLabelBackground: '#1e1e1e', compositeBackground: '#1a1a1a', compositeBorder: '#2e2e2e',
    dividerColor: '#2e2e2e', edgeColor: '#555555', transitionColor: '#555555',
    sectionBkgColor: '#252525', sectionBkgColor2: '#1e1e1e', taskBorderColor: '#3a3a3a',
    taskBkgColor: '#2a2a2a', taskTextColor: '#e0e0e0', taskTextOutsideColor: '#999999',
    taskTextClickableColor: '#e0e0e0', activeTaskBorderColor: '#555555', activeTaskBkgColor: '#2e2e2e',
    gridColor: '#222222', doneTaskBorderColor: '#3a3a3a', doneTaskBkgColor: '#222222',
    critBorderColor: '#e8832f', critBkgColor: '#2a1f15', todayLineColor: '#e8832f',
    fillType0: '#3a3a3a', fillType1: '#444444', fillType2: '#4e4e4e', fillType3: '#585858',
    fillType4: '#626262', fillType5: '#6c6c6c', fillType6: '#767676', fillType7: '#808080',
    requirementBackground: '#1e1e1e', requirementBorderColor: '#3a3a3a', requirementTextColor: '#e0e0e0',
  },
};

function loadMermaid(): Promise<Mermaid> {
  mermaid ??= import(mermaidUrl).then(({ default: engine }: { default: Mermaid }) => engine).catch(error => {
    mermaid = undefined;
    throw error;
  });
  return mermaid;
}

function drawMermaid(source: string, size: number, theme: DiagramTheme, stale: () => boolean) {
  const drawing = diagramQueue.then(async () => {
    if (stale()) return;
    const engine = await loadMermaid();
    if (stale()) return;
    if (diagramStyle?.size !== size || diagramStyle.theme !== theme) {
      const family = fontFamily('reading');
      await loadFont(family, size);
      if (stale()) return;
      engine.initialize({
        startOnLoad: false, securityLevel: 'strict', suppressErrorRendering: true,
        theme: 'base', htmlLabels: true,
        themeVariables: { ...diagramColors[theme], fontFamily: family, fontSize: size + 'px' },
      });
      diagramStyle = { size, theme };
    }
    return engine.render('echo-mermaid-' + crypto.randomUUID(), source);
  });
  diagramQueue = drawing.catch(() => {});
  return drawing;
}

function headingLink(heading: PreviewHeading, css: string, text?: string): HTMLAnchorElement {
  const link = element('a', css, text);
  link.href = '#' + encodeURIComponent(heading.slug);
  return link;
}

function renderOutline(body: HTMLElement, article: HTMLElement, app: Workbench): void {
  const headingPrefix = 'mokrew-markdown-' + crypto.randomUUID() + '-';
  const footnotes = new Map<string, HTMLElement>();
  for (const node of body.querySelectorAll<HTMLElement>('[data-footnotes] [id], [data-footnote-ref][id]')) {
    if (node.id === 'footnote-label') node.textContent = app.tr('markdownFootnotes');
    footnotes.set(node.id, node);
    node.id = headingPrefix + 'note-' + node.id;
  }
  for (const link of body.querySelectorAll('[data-footnote-backref]')) link.setAttribute('aria-label', app.tr('markdownFootnoteBack'));
  const headings = new Map<string, PreviewHeading>();
  for (const node of body.querySelectorAll<HTMLHeadingElement>('h1, h2, h3, h4, h5, h6')) {
    if (node.closest('[data-footnotes]')) continue;
    const title = node.textContent?.trim() || '';
    if (!title) continue;
    const base = node.id || title.toLowerCase().replace(/[^\p{L}\p{N}\s_-]/gu, '')
      .replace(/[\s-]+/gu, '-').replace(/^-|-$/gu, '') || 'section';
    let slug = base;
    for (let count = 2; headings.has(slug); count++) slug = base + '-' + count;
    const heading = { title, slug, node };
    headings.set(slug, heading);
    node.id = headingPrefix + slug;
    node.tabIndex = -1;
    node.classList.add('markdown-heading');
    const label = element('span', 'markdown-heading-content');
    label.id = node.id + '-label';
    label.append(...node.childNodes);
    node.setAttribute('aria-labelledby', label.id);
    const link = headingLink(heading, 'markdown-heading-link', '#');
    link.setAttribute('aria-label', app.tr('markdownHeadingLink', { title }));
    node.append(label, link);
  }
  for (const paragraph of body.querySelectorAll('p')) {
    if (!outlineMarkers.has(paragraph.textContent?.trim().toLowerCase() ?? '')) continue;
    if (!headings.size) { paragraph.remove(); continue }
    const nav = element('nav', 'markdown-outline');
    const label = app.tr('markdownContents');
    const list = element('ol', 'markdown-outline-list');
    for (const heading of headings.values()) {
      const entry = element('li');
      entry.dataset.level = heading.node.tagName[1];
      entry.append(headingLink(heading, '', heading.title));
      list.append(entry);
    }
    nav.setAttribute('aria-label', label);
    nav.append(element('div', 'markdown-outline-title', label), list);
    paragraph.replaceWith(nav);
  }
  for (const link of body.querySelectorAll<HTMLAnchorElement>('a[href^="#"]')) {
    const href = link.getAttribute('href')!;
    const footnoteLabel = footnotes.get(link.getAttribute('aria-describedby') ?? '');
    if (footnoteLabel) link.setAttribute('aria-describedby', footnoteLabel.id);
    link.addEventListener('click', event => {
      event.preventDefault();
      let slug = href.slice(1);
      try { slug = decodeURIComponent(slug) } catch { /* Keep a literal fragment. */ }
      const target = headings.get(slug)?.node ?? footnotes.get(slug) ?? (slug ? body.querySelector<HTMLElement>('#' + CSS.escape(slug)) : null);
      if (!target) return;
      const viewport = article.closest('.editor-preview, .timeline') ?? article.parentElement;
      if (viewport) viewport.scrollTop += target.getBoundingClientRect().top - viewport.getBoundingClientRect().top - 16;
      if (target.tabIndex < 0) target.tabIndex = -1;
      target.focus({ preventScroll: true });
    });
  }
}

export function renderResultChart(input: unknown): HTMLElement | undefined {
  if (!input || typeof input !== 'object' || !('kind' in input) || input.kind !== 'chart' || !('points' in input)
    || !Array.isArray(input.points) || input.points.length === 0 || input.points.length > 60) return undefined;
  const points = input.points as { label?: unknown; value?: unknown }[];
  if (!points.every(point => point && typeof point.label === 'string' && typeof point.value === 'number' && Number.isFinite(point.value))) return undefined;
  const values = points.map(point => point.value as number);
  const minimum = Math.min(0, ...values);
  const maximum = Math.max(0, ...values);
  const span = maximum - minimum || 1;
  const shape = element('figure', 'result-chart');
  if ('title' in input && typeof input.title === 'string') shape.append(element('figcaption', '', input.title));
  for (const point of points) {
    const value = point.value as number;
    const row = element('div', 'chart-row');
    const track = element('span', 'chart-track');
    const bar = element('span', 'chart-bar' + (value < 0 ? ' negative' : ''));
    bar.style.left = 100 * (Math.min(0, value) - minimum) / span + '%';
    bar.style.width = 100 * Math.abs(value) / span + '%';
    track.append(bar);
    row.append(element('span', '', String(point.label)), track, element('span', '', String(value)));
    shape.append(row);
  }
  return shape;
}

export function renderMarkdown(app: Workbench, text: string, options: MarkdownOptions): RenderedMarkdown {
  const preview = options.variant === 'preview';
  const article = element('article', 'markdown-content ' + (preview ? 'markdown-preview-content' : 'chat-markdown-body'));
  const body = element('div', 'markdown-renderer');
  article.append(body);
  const urls = new Set<string>();
  const copyTimers = new Set<number>();
  const diagramRenders: (() => Promise<void>)[] = [];
  let diagramListeners: AbortController | undefined;
  let diagramThemeObserver: MutationObserver | undefined;
  let disposed = false;
  let releaseAssets: (() => void) | undefined;
  const { DOMPurify, katex } = plugins;
  if (!DOMPurify) body.textContent = text;
  else {
    const template = element('template');
    // A stylesheet inserted here could style the rest of the workbench.
    template.innerHTML = DOMPurify.sanitize(markdownHtml(text), { FORBID_TAGS: ['style'] });
    releaseAssets = bindMarkdownAssets(app, template.content, options.file);
    body.append(template.content);
    renderOutline(body, article, app);
    for (const table of body.querySelectorAll('table')) {
      const scroll = element('div', 'markdown-table');
      table.replaceWith(scroll);
      scroll.append(table);
    }
    if (katex) for (const code of body.querySelectorAll<HTMLElement>('code.math-inline, pre > code.math-display')) {
      const source = code.textContent?.trim() ?? '';
      const displayMode = code.classList.contains('math-display');
      const rendered = displayMode ? element('div', 'markdown-math-surface') : element('span', 'markdown-math-inline');
      const expression = source.replace(/^\\begin\{multline\*?\}([\s\S]*)\\end\{multline\*?\}$/u, '\\begin{gathered}$1\\end{gathered}');
      try { katex.render(expression, rendered, { displayMode, output: 'htmlAndMathml', strict: 'ignore', trust: false }) }
      catch {
        rendered.classList.add('markdown-math-invalid');
        rendered.title = app.tr('markdownMathError');
        rendered.append(element('code', '', source));
      }
      if (displayMode) {
        const math = element('div', 'markdown-math-block');
        math.append(rendered);
        rendered.tabIndex = 0;
        math.addEventListener('dblclick', () => app.act(() => navigator.clipboard.writeText(source)));
        code.parentElement!.replaceWith(math);
      } else {
        code.replaceWith(rendered);
      }
    }
    for (const code of body.querySelectorAll<HTMLElement>('pre > code')) {
      const pre = code.parentElement!;
      const source = (code.textContent ?? '').replace(/\n$/u, '');
      const declared = [...code.classList].find(name => name.startsWith('language-'))?.slice(9).toLowerCase() ?? 'text';
      const language = declared === 'plaintext' || declared === 'plain' ? 'text' : declared;
      if (language === 'chart') {
        try {
          const figure = renderResultChart(JSON.parse(source));
          if (figure) { pre.replaceWith(figure); continue }
        } catch { /* Show the source when the chart has invalid data. */ }
      }

      const diagram = language === 'mermaid';
      const block = element('div', diagram ? 'markdown-mermaid' : 'markdown-code-block');
      const meta = element('div', 'markdown-code-meta');
      let copyTimer: number | undefined;
      const copy = button(app.tr('copy'), () => app.act(async () => {
        await navigator.clipboard.writeText(source);
        if (disposed) return;
        if (copyTimer !== undefined) {
          window.clearTimeout(copyTimer);
          copyTimers.delete(copyTimer);
        }
        updateIconButton(copy, app.tr('copied'), 'check');
        const timer = window.setTimeout(() => {
          copyTimers.delete(timer);
          copyTimer = undefined;
          updateIconButton(copy, app.tr('copy'), 'copy');
        }, 1800);
        copyTimer = timer;
        copyTimers.add(timer);
      }), 'copy', 'markdown-code-copy');
      meta.append(element('span', '', language), copy);
      pre.replaceWith(block);
      block.append(meta, pre);
      if (diagram) {
        const frame = element('div', 'markdown-diagram-frame');
        const status = element('p', 'markdown-diagram-status', app.tr('markdownDiagramLoading'));
        frame.append(status);
        meta.after(frame);
        pre.hidden = true;
        let revision = 0;
        let url: string | undefined;
        const render = async () => {
          const request = ++revision;
          const stale = () => disposed || request !== revision;
          const theme = document.documentElement.dataset.theme === 'light' ? 'light' : 'dark';
          try {
            const result = await drawMermaid(source, app.fonts.conversationSize, theme, stale);
            if (!result || stale()) return;
            if (url) { URL.revokeObjectURL(url); urls.delete(url) }
            url = URL.createObjectURL(new Blob([result.svg], { type: 'image/svg+xml' }));
            urls.add(url);
            const image = element('img', 'markdown-diagram');
            image.alt = app.tr('markdownDiagram');
            const graphic = new DOMParser().parseFromString(result.svg, 'image/svg+xml').documentElement;
            const width = Number(graphic.getAttribute('viewBox')?.trim().split(/\s+/u)[2]);
            if (Number.isFinite(width) && width > 0) image.style.inlineSize = width + 'px';
            image.src = url;
            frame.replaceChildren(image);
            pre.hidden = true;
          } catch {
            if (stale()) return;
            status.textContent = app.tr('markdownDiagramFailed');
            frame.replaceChildren(status);
            pre.hidden = false;
          }
        };
        if (!diagramThemeObserver) {
          const updateDiagrams = () => { for (const redraw of diagramRenders) void redraw() };
          diagramThemeObserver = new MutationObserver(updateDiagrams);
          diagramThemeObserver.observe(document.documentElement, { attributeFilter: ['data-theme'] });
          diagramListeners = new AbortController();
          document.addEventListener(readingSizeChanged, updateDiagrams, { signal: diagramListeners.signal });
        }
        diagramRenders.push(render);
        void render();
      } else if (source) {
        const markup = highlightMarkdownCode(source, language);
        if (markup !== undefined) code.innerHTML = DOMPurify.sanitize(markup, { ALLOWED_TAGS: ['span'] });
      }
    }
  }
  return {
    element: article,
    dispose() {
      disposed = true;
      diagramListeners?.abort();
      diagramThemeObserver?.disconnect();
      releaseAssets?.();
      for (const url of urls) URL.revokeObjectURL(url);
      for (const timer of copyTimers) window.clearTimeout(timer);
    },
  };
}

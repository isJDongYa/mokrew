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
import { isObject, isList } from '@mokrew/contracts/field-values';
import { decodeJson } from '@mokrew/contracts/json-values';
import { markdownPalette, palettes } from '@mokrew/workbench/theme/theme';
import type { Theme } from '@mokrew/workbench/theme/theme';
import { codeLanguageName } from './code-languages.js';
import { button, element, icon, updateIconButton } from '@mokrew/workbench/ui/elements';
import { bindMarkdownAssets } from './markdown-assets.js';
import type { MarkdownFile } from './markdown-assets.js';
import { highlightMarkdownCode, markdownHtml } from './markdown-engine.js';
import { mathExpressionForRender } from './markdown-math.js';
import type { Workbench } from './web.js';
import { fontFamily, loadFont, readingSizeChanged } from './typography.js';

declare global {
  interface Window {
    DOMPurify?: { sanitize(text: string, options?: object): string };
    katex?: { render(text: string, host: HTMLElement, options: object): void };
  }
}
type PreviewHeading = { title: string; slug: string; node: HTMLHeadingElement };
export interface RenderedMarkdown {
  element: HTMLElement;
  dispose: () => void;
}
interface MarkdownOptions {
  variant: 'preview' | 'chat';
  file?: MarkdownFile;
}

const plugins = window;
const outlineMarkers = new Set(['[toc]', '[[toc]]', '[目录]', '[[目录]]']);
const mermaidUrl = '/preview-mermaid/mermaid.esm.min.mjs';
type Mermaid = Pick<typeof import('mermaid').default, 'initialize' | 'render'>;
let mermaid: Promise<Mermaid> | undefined;
let diagramStyle: { size: number; theme: Theme } | undefined;
let diagramQueue: Promise<unknown> = Promise.resolve();

function diagramColors(theme: Theme) {
  const { text, accent } = palettes[theme];
  const colors = markdownPalette(theme);
  const background = colors['code-bg'];
  const node = colors['table-bg'];
  const border = colors.guide;
  const line = colors.muted;
  const highlight = colors['diagram-bg'];
  const outline = colors['diagram-outline'];
  return {
    darkMode: theme === 'dark', background, textColor: text, lineColor: line, titleColor: colors.heading,
    primaryColor: node, primaryBorderColor: border, primaryTextColor: text,
    secondaryColor: highlight, secondaryBorderColor: outline, secondaryTextColor: colors.emphasis,
    tertiaryColor: colors['code-head'], tertiaryBorderColor: border, tertiaryTextColor: text,
    mainBkg: node, nodeBorder: border, nodeTextColor: text, clusterBkg: colors['code-head'],
    clusterBorder: border, clusterTitleTextColor: text, edgeLabelBackground: background, edgeLabelColor: text,
    actorBorder: border, actorBkg: node, actorTextColor: text, actorLineColor: line,
    signalColor: line, signalTextColor: text, labelBoxBkgColor: node, labelBoxBorderColor: border,
    labelTextColor: text, loopTextColor: text, activationBorderColor: outline, activationBkgColor: highlight,
    noteBkgColor: highlight, noteBorderColor: outline, noteTextColor: colors.emphasis,
    classText: text, stateLabelColor: text, stateBkg: node, stateBorder: border,
    stateLabelBackground: node, compositeBackground: background, compositeBorder: border,
    dividerColor: border, edgeColor: line, transitionColor: line,
    sectionBkgColor: colors['code-head'], sectionBkgColor2: background, taskBorderColor: border,
    taskBkgColor: node, taskTextColor: text, taskTextOutsideColor: text, taskTextClickableColor: colors.inline,
    activeTaskBorderColor: outline, activeTaskBkgColor: highlight, gridColor: border,
    doneTaskBorderColor: border, doneTaskBkgColor: colors['code-head'],
    critBorderColor: outline, critBkgColor: highlight, todayLineColor: accent,
    requirementBackground: node, requirementBorderColor: border, requirementTextColor: text,
  };
}

function isMermaid(value: unknown): value is Mermaid {
  return isObject(value) && typeof value.initialize === 'function' && typeof value.render === 'function';
}

async function importMermaid(): Promise<Mermaid> {
  const module: unknown = await import(mermaidUrl);
  if (!isObject(module) || !isMermaid(module.default)) throw new TypeError('Invalid Mermaid renderer');
  return module.default;
}

function loadMermaid(): Promise<Mermaid> {
  mermaid ??= importMermaid().catch((error: unknown) => {
    mermaid = undefined;
    throw error;
  });
  return mermaid;
}

function drawMermaid(source: string, size: number, theme: Theme, stale: () => boolean) {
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
        themeVariables: { ...diagramColors(theme), fontFamily: family, fontSize: size + 'px' },
      });
      diagramStyle = { size, theme };
    }
    return engine.render('echo-mermaid-' + crypto.randomUUID(), source);
  });
  diagramQueue = drawing.catch(() => {});
  return drawing;
}

// Only accent unstyled outputs when Mermaid supplies unambiguous directed edge IDs.
function highlightFlowchartOutputs(graphic: Element, theme: Theme): boolean {
  const prefix = graphic.id + '-flowchart-';
  const nodes = new Map<string, Element>();
  for (const node of graphic.querySelectorAll('.node')) {
    if (node.id.startsWith(prefix)) nodes.set(node.id.slice(prefix.length).replace(/-\d+$/u, ''), node);
  }
  const ids = [...nodes.keys()];
  const sources = new Set<string>();
  const targets = new Set<string>();
  for (const edge of graphic.querySelectorAll('.edgePaths .flowchart-link')) {
    const pair = /^L_(.+)_\d+$/u.exec(edge.getAttribute('data-id') ?? '')?.[1];
    if (!pair || !edge.hasAttribute('marker-end') || edge.hasAttribute('marker-start')) return false;
    // A node ID can itself contain the underscore used between source and target.
    const [source, ambiguous] = ids.filter(id => pair.startsWith(id + '_') && nodes.has(pair.slice(id.length + 1)));
    if (!source || ambiguous) return false;
    sources.add(source);
    targets.add(pair.slice(source.length + 1));
  }
  const colors = markdownPalette(theme);
  let changed = false;
  for (const id of targets) {
    const node = nodes.get(id);
    if (sources.has(id) || !node?.classList.contains('default')) continue;
    const shape = node.querySelector<SVGElement>(':scope > .label-container');
    const label = node.querySelector<HTMLElement>('.nodeLabel');
    if (!shape || !label || shape.style.cssText || label.style.cssText) continue;
    shape.style.fill = colors['diagram-bg'];
    shape.style.stroke = colors['diagram-outline'];
    label.style.color = colors.emphasis;
    const box = label.closest('foreignObject');
    if (box && label.parentElement?.style.whiteSpace === 'nowrap') {
      // Mermaid measured the label before the weight changed.
      box.setAttribute('overflow', 'visible');
      label.style.fontWeight = '700';
    }
    changed = true;
  }
  return changed;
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
    const href = link.getAttribute('href');
    if (href === null) continue;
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
    || !isList(input.points) || input.points.length === 0 || input.points.length > 60) return undefined;
  const points = input.points;
  if (!points.every((point): point is { label: string; value: number } => isObject(point) && typeof point.label === 'string' && typeof point.value === 'number' && Number.isFinite(point.value))) return undefined;
  const values = points.map(point => point.value);
  const minimum = Math.min(0, ...values);
  const maximum = Math.max(0, ...values);
  const span = maximum - minimum || 1;
  const shape = element('figure', 'result-chart');
  if ('title' in input && typeof input.title === 'string') shape.append(element('figcaption', '', input.title));
  for (const point of points) {
    const value = point.value;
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
    if (preview) {
      const subtitle = body.querySelector(':scope > h1:first-child + p');
      if (subtitle?.childNodes.length === 1 && subtitle.firstElementChild?.matches('em')) {
        subtitle.classList.add('markdown-subtitle');
      }
    }
    for (const table of body.querySelectorAll('table')) {
      const scroll = element('div', 'markdown-table');
      table.replaceWith(scroll);
      scroll.append(table);
    }
    if (katex) for (const code of body.querySelectorAll<HTMLElement>('code.math-inline, pre > code.math-display')) {
      const source = code.textContent?.trim() ?? '';
      const displayMode = code.classList.contains('math-display');
      const rendered = displayMode ? element('div', 'markdown-math-surface') : element('span', 'markdown-math-inline');
      const expression = mathExpressionForRender(source);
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
        code.parentElement?.replaceWith(math);
      } else {
        code.replaceWith(rendered);
      }
    }
    for (const code of body.querySelectorAll<HTMLElement>('pre > code')) {
      const pre = code.parentElement;
      if (!pre) continue;
      const source = (code.textContent ?? '').replace(/\n$/u, '');
      const declared = [...code.classList].find(name => name.startsWith('language-'))?.slice(9).toLowerCase() ?? 'text';
      const language = declared === 'plaintext' || declared === 'plain' ? 'text' : declared;
      if (language === 'chart') {
        try {
          const figure = decodeJson(source,renderResultChart);
          if (figure) { pre.replaceWith(figure); continue }
        } catch { /* Show the source when the chart has invalid data. */ }
      }

      const diagram = language === 'mermaid';
      const block = element('div', diagram ? 'markdown-mermaid' : 'markdown-code-block');
      const meta = element('div', 'markdown-code-meta');
      const label = element('span', 'markdown-code-label');
      const name = language === 'text' ? app.tr('text') : codeLanguageName(language);
      label.append(icon(diagram ? 'workflow' : 'code-xml'), element('span', '', name));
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
      meta.append(label, copy);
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
            const graphic = new DOMParser().parseFromString(result.svg, 'image/svg+xml').documentElement;
            const svg = result.diagramType === 'flowchart-v2' && highlightFlowchartOutputs(graphic, theme)
              ? new XMLSerializer().serializeToString(graphic) : result.svg;
            if (url) { URL.revokeObjectURL(url); urls.delete(url) }
            url = URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml' }));
            urls.add(url);
            const image = element('img', 'markdown-diagram');
            image.alt = app.tr('markdownDiagram');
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

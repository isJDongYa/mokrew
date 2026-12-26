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
import { button, element, updateIconButton } from '@mokrew/workbench/ui/elements';
import type { Tab } from '@mokrew/workbench/workbench';
import type { Workbench } from './web.js';
import { growthView, mountGrowth } from './growth-views.js';

interface Popout {
  key: string;
  active: () => boolean;
  focus: () => void;
  relabel: () => void;
  close: () => void;
}

function floatingPanel(app: Workbench, tab: Tab, close: () => void, dock: () => void, offset: number) {
  const frame = element('section', 'growth-float');
  frame.tabIndex = -1;
  frame.setAttribute('role', 'dialog');
  frame.setAttribute('aria-label', tab.name);
  const title = element('h2', 'window-title', tab.name);
  const header = element('div', 'tabrow window-header');
  const dockAction = button(app.tr('growthDock'), dock, 'panel-right-open');
  const closeAction = button(app.tr('close'), close, 'x');
  header.append(title, dockAction, closeAction);
  const body = element('div', 'view');
  frame.append(header, body);
  document.getElementById('workbench')?.append(frame);
  const position = (x: number, y: number) => {
    frame.style.left = Math.max(0, Math.min(innerWidth - frame.offsetWidth, x)) + 'px';
    frame.style.top = Math.max(0, Math.min(innerHeight - frame.offsetHeight, y)) + 'px';
  };
  position((innerWidth - frame.offsetWidth) / 2 + offset, (innerHeight - frame.offsetHeight) / 2 + offset);
  const resize = new ResizeObserver(() => position(frame.offsetLeft, frame.offsetTop));
  resize.observe(frame);
  const clamp = () => position(frame.offsetLeft, frame.offsetTop);
  window.addEventListener('resize', clamp);
  const raise = () => {
    for (const other of document.querySelectorAll('.growth-float[data-front]')) other.removeAttribute('data-front');
    frame.toggleAttribute('data-front', true);
  };
  frame.addEventListener('pointerdown', raise);
  frame.addEventListener('focusin', raise);
  let drag: { x: number; y: number; pointer: number } | undefined;
  title.onpointerdown = event => {
    if (!event.isPrimary || event.button !== 0) return;
    event.preventDefault();
    drag = { x: event.clientX - frame.offsetLeft, y: event.clientY - frame.offsetTop, pointer: event.pointerId };
    title.setPointerCapture(event.pointerId);
  };
  title.onpointermove = event => {
    if (drag?.pointer === event.pointerId) position(event.clientX - drag.x, event.clientY - drag.y);
  };
  title.onlostpointercapture = () => { drag = undefined };
  frame.addEventListener('keydown', event => {
    if (event.key === 'Escape' && !event.defaultPrevented) {
      event.stopPropagation();
      close();
    }
  });
  let dispose = mountGrowth(app, body, tab, 'floating');
  return {
    focus() { raise(); frame.focus() },
    relabel() {
      updateIconButton(dockAction, app.tr('growthDock'), 'panel-right-open');
      updateIconButton(closeAction, app.tr('close'), 'x');
      if (growthView(app, tab.resource)?.module) {
        dispose();
        dispose = mountGrowth(app, body, tab, 'floating');
      }
    },
    close() {
      window.removeEventListener('resize', clamp);
      resize.disconnect();
      dispose();
      frame.remove();
    },
  };
}

function childPanel(app: Workbench, tab: Tab, child: Window, close: () => void) {
  const doc = child.document;
  doc.title = tab.name;
  const sync = () => {
    doc.documentElement.lang = app.language;
    doc.documentElement.dataset.theme = document.documentElement.dataset.theme ?? '';
    doc.documentElement.style.cssText = document.documentElement.style.cssText;
  };
  sync();
  const observer = new MutationObserver(sync);
  observer.observe(document.documentElement, { attributes: true, attributeFilter: ['data-theme', 'style', 'lang'] });
  for (const source of document.querySelectorAll<HTMLLinkElement>('head link[rel="stylesheet"]')) {
    const style = doc.createElement('link');
    style.rel = 'stylesheet';
    style.href = source.href;
    doc.head.append(style);
  }
  doc.body.className = 'growth-child';
  const host = doc.createElement('main');
  host.className = 'view';
  doc.body.append(host);
  child.addEventListener('pagehide', close, { once: true });
  let dispose = mountGrowth(app, host, tab, 'window');
  return {
    focus() { child.focus() },
    relabel() {
      if (!child.closed && growthView(app, tab.resource)?.module) {
        dispose();
        dispose = mountGrowth(app, host, tab, 'window');
      }
    },
    close() {
      observer.disconnect();
      child.removeEventListener('pagehide', close);
      dispose();
      if (!child.closed) child.close();
    },
  };
}

export class GrowthPopouts {
  private readonly opened = new Map<string, Popout>();
  constructor(private app: Workbench, private dock: (tab: Tab) => void) {}

  reconcile(closeAll = false) {
    for (const popup of this.opened.values()) if (closeAll || !popup.active()) popup.close();
  }

  relabel() {
    for (const popup of this.opened.values()) popup.relabel();
  }

  async show(tab: Tab, surface: 'window' | 'floating') {
    const app = this.app;
    const resource = tab.resource;
    const view = growthView(app, resource);
    if (!resource || !view || view.surface === 'message') throw new Error(app.tr('resourceUnavailable'));
    const key = JSON.stringify([surface, tab.path, tab.workspaceId, tab.readOnly, view.evidence]);
    const prior = this.opened.get(resource);
    if (prior?.key === key && prior.active()) return prior.focus();
    prior?.close();
    const tree = app.state?.tree;
    const boot = app.state?.cursor.boot;
    const active = () => tree === app.state?.tree && boot === app.state?.cursor.boot
      && view.evidence === growthView(app, resource)?.evidence;
    const back = document.activeElement;
    let host: Pick<Popout, 'focus' | 'close' | 'relabel'> | undefined;
    const close = () => {
      if (this.opened.get(resource) !== popup) return;
      this.opened.delete(resource);
      host?.close();
      if (back instanceof HTMLElement && back.isConnected && document.activeElement === document.body) back.focus();
    };
    const popup: Popout = { key, active, close, focus: () => host?.focus(), relabel: () => host?.relabel() };
    this.opened.set(resource, popup);
    if (surface === 'window') {
      let child: Window | null = null;
      try {
        const token = await window.mokrew?.reserveGrowthWindow?.();
        if (this.opened.get(resource) !== popup || !active()) return close();
        if (token) child = window.open('about:blank', token);
        if (child) host = childPanel(app, tab, child, close);
      } catch { child?.close() }
      if (this.opened.get(resource) !== popup || !active()) return close();
      if (!host) app.alert(app.tr('growthWindowFallback'));
    }
    host ??= floatingPanel(app, tab, close, () => { close(); this.dock(tab) }, (this.opened.size - 1) % 6 * 18);
    host.focus();
  }
}

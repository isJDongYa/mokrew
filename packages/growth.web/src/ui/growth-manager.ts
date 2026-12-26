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
import { choice, finite, flag, isObject, list, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import { errorText } from '@mokrew/contracts/schema';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Extensions } from '@mokrew/growth.extensions/extensions';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

const trait = shape({
  id: text, version: finite, interaction: choice('stream', 'call', 'mixed'), operations: strings,
  schema: optional(text), key: optional(text), contract: optional(isObject),
});
const need = shape({
  trait: trait, optional: optional(flag), provider: optional(text),
  isolation: optional(choice('local', 'process', 'peer')), delegate: optional(flag),
});
const candidate = shape({
  needs: list(need), provides: list(trait), environment: list(need), conflict: optional(text), id: text,
  name: text, publisher: optional(text), license: optional(text), version: text, evidence: text,
  isolation: choice('local', 'process'), activation: list(choice('startup', 'dynamic')),
  access: list(choice('extensions', 'inspect', 'peers', 'storage')),
  permissions: optional(shape({
    read: optional(strings), write: optional(strings), network: optional(strings),
    commands: optional(list(shape({file: text, args: strings}))),
  })),
  source: choice('builtin', 'installed', 'development', 'remote'), location: optional(text),
  format: optional(text),
});
const reportFields = {
  revision: finite, restart: flag, errors: strings, inbox: text,
  peerExports: list(shape({growth: text, operation: text, capability: text})),
  packages: list(shape({
    live: flag, running: flag, instanceId: optional(text), selected: flag, locked: flag,
    needs: list(need), provides: list(trait), environment: list(need), children: strings,
    bonds: list(shape({consumer: text, provider: text, trait: text, operations: strings})), id: text,
    name: text, publisher: optional(text), license: optional(text), version: text, evidence: text,
    isolation: choice('local', 'process'), activation: list(choice('startup', 'dynamic')),
    access: list(choice('extensions', 'inspect', 'peers', 'storage')),
    permissions: optional(shape({
      read: optional(strings), write: optional(strings), network: optional(strings),
      commands: optional(list(shape({file: text, args: strings}))),
    })),
    source: choice('builtin', 'installed', 'development', 'remote'), location: optional(text),
    format: optional(text),
  })),
};
const readReport = reader(shape<Report>(reportFields), 'Growth report');
const readCandidate = reader(candidate, 'growth.inspect');
const readScan = reader(shape<Scan>({ ...reportFields, candidates: optional(list(candidate)) }), 'Growth scan');

type Report = ReturnType<Extensions['list']>;
type Item = Report['packages'][number];
type Candidate = Awaited<ReturnType<Extensions['inspect']>>;
type Scan = Report & { candidates?: Candidate[] };

export function createGrowthManager(app: Workbench, body: HTMLElement, dismiss: () => void): Panel {
  const t = (zh: string, en: string) => app.language === 'en' ? en : zh;
  const search = input(t('搜索名称、ID 或 Trait', 'Search by name, ID or Trait'));
  const filter = element('select');
  filter.setAttribute('aria-label', t('筛选组件', 'Filter components'));
  for (const [key, label] of [
    ['all', t('全部', 'All')], ['enabled', t('已启用', 'Enabled')], ['disabled', t('已停用', 'Disabled')],
    ['updates', t('多版本', 'Versions')], ['development', t('开发中', 'In development')],
  ]) filter.add(new Option(label, key));
  const toolbar = element('div', 'environment-controls');
  const status = element('div', 'growth-feedback');
  status.setAttribute('role', 'status');
  const changes = element('div', 'environment-actions');
  const preview = element('div', 'growth-preview');
  const items = element('div', 'growth-rows');
  const remote = input('https://…/example.growth');
  const remoteBox = element('div', 'environment-controls');
  remoteBox.hidden = true;
  let report: Scan | undefined;
  let pending = false;
  let disposed = false;
  let review: Item | Candidate | undefined;
  const controller = new AbortController();
  const action = (label: string, call: () => void, glyph?: string) => glyph ? textButton(label, call, glyph, 'flat-button') : button(label, call, undefined, 'flat-button');
  const run = async (task: () => Promise<void>) => {
    if (pending || disposed) return;
    pending = true;
    body.setAttribute('aria-busy', 'true');
    status.textContent = t('正在核对组件…', 'Checking components…');
    try {
      await task();
      if (!disposed) render();
    } catch (error) {
      if (!disposed) {
        try { report = readScan(await app.api('growth.list', {}, controller.signal)); render() } catch { /* retain the original error */ }
        status.textContent = errorText(error);
      }
    } finally { pending = false; body.removeAttribute('aria-busy') }
  };
  const inspect = (path: string, development = false) => run(async () => {
    review = readCandidate(await app.api('growth.inspect', { path, development }, controller.signal));
  });
  const load = (scan = false, path?: string) => run(async () => {
    review = undefined;
    report = readScan(await app.api(scan ? 'growth.scan' : 'growth.list', { path }, controller.signal));
    if (scan) await app.refresh();
  });
  const pick = (mode: 'development' | 'install' | 'file' | 'scan') => openPathPicker(app, {
    ...(mode === 'file' ? { kind: 'file' as const, extensions: ['growth'] } : { kind: 'directory' as const }),
    title: mode === 'scan' ? t('扫描目录', 'Scan directory') : t('选择 Growth', 'Choose Growth'),
    accept: t('检查', 'Inspect'),
    confirm: ([path]) => mode === 'scan' ? load(true, path) : inspect(path, mode === 'development'),
  });
  toolbar.append(action(t('安装包', 'Package'), () => pick('file'), 'package-plus'),
    action(t('从目录安装', 'Install folder'), () => pick('install'), 'folder-open'),
    action(t('开发目录', 'Development'), () => pick('development'), 'code'),
    action(t('从网址安装', 'Install URL'), () => { remoteBox.hidden = !remoteBox.hidden; remote.focus() }, 'link'),
    action(t('扫描目录', 'Scan folder'), () => pick('scan'), 'scan'),
    action(t('重新扫描', 'Rescan'), () => load(true), 'refresh-cw'));
  remoteBox.append(remote, action(t('检查', 'Inspect'), () => inspect(remote.value.trim())));
  const filters = element('div', 'environment-controls');
  filters.append(search, filter);
  body.append(toolbar, remoteBox, status, changes, preview, filters, items);
  const sources = { builtin: t('随包', 'Bundled'), development: t('开发', 'Development'), remote: 'HTTPS',
    installed: t('本地安装', 'Installed') };
  const mode = (pack: Candidate | Item) => [
    sources[pack.source], pack.isolation === 'process' ? t('受限进程', 'Restricted process') : t('同进程', 'In process'),
    pack.activation.includes('dynamic') ? t('支持动态装配', 'Dynamic') : t('启动装配', 'Startup'),
  ].join(' · ');
  const detail = (pack: Candidate | Item) => {
    const block = element('div', 'growth-details');
    const line = (label: string, value?: string) => {
      if (value) block.append(element('strong', '', label), element('span', '', value));
    };
    const contract = (item: Item['provides'][number]) => item.id + '@' + item.version + ' (' + item.operations.join(', ') + ')';
    line('ID', pack.id);
    line(t('声明的发布者', 'Declared publisher'), pack.publisher);
    line(t('许可', 'License'), pack.license || t('未声明', 'Not declared'));
    line(t('来源', 'Source'), pack.location);
    line('SHA-256', pack.evidence);
    line(t('提供', 'Provides'), pack.provides.map(contract).join('\n'));
    line(t('依赖', 'Needs'), pack.needs.map(n => contract(n.trait) + (n.optional ? ' ?' : '')).join('\n'));
    line(t('环境权限', 'Environment'), pack.environment.map(n => contract(n.trait)).join('\n'));
    line(t('宿主权限', 'Host access'), pack.access.join(', '));
    if (pack.permissions) line(t('授权范围', 'Permission scopes'), JSON.stringify(pack.permissions, null, 2));
    if ('bonds' in pack) {
      line(t('实例', 'Instance'), pack.instanceId);
      line(t('子项', 'Children'), pack.children.join(', '));
      line('Bond', pack.bonds.map(b => b.consumer + ' → ' + b.provider + ' · ' + b.trait + ' (' + b.operations.join(', ') + ')').join('\n'));
    }
    return block;
  };
  function confirm(pack: Candidate | Item, command: 'install' | 'enable' | 'disable' | 'uninstall') {
    review = pack;
    preview.replaceChildren();
    const previous = report?.packages.find(p => p.id === pack.id && p.selected && p.evidence !== pack.evidence);
    const title = { install: t('安装并启用', 'Install and enable'), enable: t('启用', 'Enable'),
      disable: t('停用', 'Disable'), uninstall: t('卸载此版本', 'Uninstall version') }[command];
    const trust = command === 'install' && pack.isolation === 'local';
    const grant = command === 'install' && !trust && !!pack.environment.length;
    const approval = trust || grant;
    preview.append(element('h3', '', title + ' · ' + pack.name + ' ' + pack.version),
      element('div', 'muted', mode(pack)), detail(pack));
    if (previous && (command === 'install' || command === 'enable')) {
      preview.append(element('p', '', t('将替换当前选择', 'Replaces the current selection') + ' · ' + previous.version + ' · ' + previous.evidence.slice(0, 12)));
    }
    if (grant) preview.append(element('p', 'growth-warning', t('确认后将按上方范围授予环境权限。请核对目录、网址和可运行的完整命令。', 'Review the directory, origin and command grants above before approving.')));
    if (trust) preview.append(element('p', 'growth-warning', t(
      '此组件在宿主进程中执行，可访问本机文件、网络和账户数据。发布者名称由组件自行声明。请仅信任已核实的来源和摘要。',
      'This code runs inside Mokrew and can access files, network and account data. The publisher is self-declared. Verify the source and digest first.')));
    const controls = element('div', 'environment-actions');
    const cancel = () => { review = undefined; preview.replaceChildren() };
    const commit = (enable: boolean) => run(async () => {
      report = readReport(await app.api('growth.' + command, { revision: report?.revision, path: pack.location,
        development: pack.source === 'development', evidence: pack.evidence, replace: previous?.evidence, trust, grant, enable,
        follow: app.state?.extensions.updates?.some(item => item.id === pack.id && item.path === pack.location) }, controller.signal));
      cancel();
      await app.refresh();
    });
    controls.append(action(t('取消', 'Cancel'), cancel));
    if (command === 'install') controls.append(action(approval ? t('授权并仅安装', 'Approve and install only') : t('仅安装', 'Install only'), () => commit(false)));
    controls.append(textButton(approval ? t('授权并启用', 'Approve and enable') : title, () => commit(true), 'check', 'primary-button'));
    preview.append(controls);
    body.scrollTop = 0;
  }
  let changeKey = '';
  function renderChanges() {
    const state = app.state?.extensions;
    const key = JSON.stringify([state?.restart?.key, state?.updates]);
    if (changeKey === key) return;
    changeKey = key;
    changes.replaceChildren();
    if (state?.restart?.ids.length && app.localRuntime && !app.officeWindow && window.mokrew?.restartGrowth) {
      changes.append(action(app.tr('growthRestartNow'), () => app.offerGrowthRestart(true), 'refresh-cw'));
    }
    for (const item of state?.updates ?? []) {
      if (item.error) changes.append(element('span', 'growth-warning', item.id + ' · ' + item.error));
      else changes.append(action(item.id + ' · ' + t('核对开发目录更新', 'Review development update'),
        () => inspect(item.path, item.development), 'package'));
    }
  }
  function render() {
    if (!report) return;
    renderChanges();
    const notices = [...report.errors];
    if (report.restart) notices.unshift(t('变更已保存，重启运行端后生效。可稍后从启动它的入口重启。', 'Changes saved. Restart the runtime now or later from the client that started it.'));
    if (report.candidates) notices.push(t('发现新包或更新', 'New packages or updates') + ' · ' + report.candidates.length);
    status.textContent = notices.join('\n');
    preview.replaceChildren();
    if (review && !('live' in review)) confirm(review, 'install');
    renderList();
  }
  function renderList() {
    if (!report) return;
    items.replaceChildren();
    for (const candidate of report.candidates ?? []) {
      items.append(action(candidate.name + ' · ' + candidate.version + ' · ' + t('核对安装', 'Review'), () => confirm(candidate, 'install'), 'package'));
    }
    const query = search.value.trim().toLowerCase();
    for (const p of [...report.packages].sort((a, b) => Number(a.source === 'builtin') - Number(b.source === 'builtin') || a.id.localeCompare(b.id))) {
      if (filter.value === 'enabled' && !p.selected || filter.value === 'disabled' && p.selected ||
          filter.value === 'development' && p.source !== 'development' ||
          filter.value === 'updates' && !report.packages.some(other => other.id === p.id && other !== p)) continue;
      if (![p.name, p.id, ...p.provides.map(t => t.id), ...p.needs.map(n => n.trait.id)].some(s => s.toLowerCase().includes(query))) continue;
      const row = element('section', 'environment-row');
      row.dataset.growth = p.id;
      const main = element('div', 'environment-heading');
      const details = element('details');
      const summary = element('summary', '', p.name + '  ·  ' + p.version);
      details.append(summary);
      details.ontoggle = () => { if (details.open && details.childElementCount === 1) details.append(detail(p)) };
      const state = p.live !== p.selected ? p.selected ? t('待启用', 'Pending enable') : t('待停用', 'Pending disable')
        : p.running ? t('运行中', 'Running') : p.live ? t('已启用', 'Enabled') : t('已停用', 'Disabled');
      const info = element('div', 'environment-details');
      info.append(details, element('div', 'muted environment-path-meta', mode(p) + ' · ' + state));
      const actions = element('div', 'environment-actions');
      if (p.live) for (const view of app.state?.extensions.entries.find(item => item.id === p.id)?.views ?? []) {
        if (view.surface === 'message') continue;
        actions.append(action(view.label, () => { dismiss(); app.open({ type: 'growth', resource: p.id + '/' + view.id, name: view.label }) }, 'panel-right-open'));
      }
      if (!p.locked) {
        const location = p.location;
      if (location) actions.append(button(t('检查更新', 'Check update'), () => inspect(location, p.source === 'development'), 'refresh-cw'));
        actions.append(action(p.selected ? t('停用', 'Disable') : t('启用', 'Enable'), () => confirm(p, p.selected ? 'disable' : 'enable')));
        if (!p.selected && !p.live && p.source !== 'builtin') actions.append(action(t('卸载', 'Uninstall'), () => confirm(p, 'uninstall')));
      }
      main.append(info, actions);
      row.append(main);
      items.append(row);
    }
    if (!items.childElementCount) items.append(element('p', 'muted', t('没有匹配的组件', 'No matching components')));
  }
  search.oninput = filter.onchange = renderList;
  void load();
  return {
    key: 'growths',
    update() {
      renderChanges();
      if (!pending && !review && report && app.state && report.revision < app.state.extensions.revision) void load();
    },
    dispose() { disposed = true; controller.abort() },
  };
}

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
import { optionalField } from '@mokrew/contracts/field-values';
import { flag, isObject, list, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { Snapshot } from '@mokrew/workbench/workbench-ui';
import { errorText } from '@mokrew/contracts/schema';
import { array, obj, str, parseJson, type Obj } from '@mokrew/contracts/json-values';
import { eventElement, button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { invoke } from '@mokrew/workbench/ui/panel-tools';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

const readImportedServers = reader(list(shape({id: text, transport: text, existing: flag})), 'mcp.import');
const readAuthorizationUrl = reader(shape({url: text}), 'mcp.oauth.start');
const readTools = reader(list(shape({
  name: text, tool: text, description: text, inputSchema: isObject, enabled: flag, readOnly: flag,
  readOnlyHint: flag,
})), 'mcp.tools');

type Server = Snapshot['mcpServers'][number];
type ToolRow = { name: string; tool: string; description: string; inputSchema: Obj; enabled: boolean; readOnly: boolean; readOnlyHint: boolean };
export const mcpCopy = (app: Workbench, zh: string, en: string) => app.language === 'zh-CN' ? zh : en;
const choices = (entries: Record<string, string>, selected?: string) => {
  const control = element('select');
  control.append(...Object.entries(entries).map(([value, label]) => new Option(label, value, false, value === selected)));
  return control;
};
const lines = (value: string) => value.split(/\n|,/u).map(name => name.trim()).filter(Boolean);
const textarea = (value = '') => Object.assign(element('textarea'), { value, rows: 4 });

export function mcpDialog(app: Workbench, title: string, accept?: string, run?: () => unknown | Promise<unknown>) {
  const panel = element('dialog', 'mcp-dialog');
  const header = element('header');
  const heading = element('h2', '', title);
  header.append(heading, button(app.tr('close'), () => panel.close(), 'x'));
  panel.setAttribute('aria-label', title);
  const content = element('div', 'mcp-dialog-content');
  const form = element('form');
  const feedback = element('p', 'setting-feedback');
  feedback.setAttribute('role', 'alert');
  const actions = element('footer');
  actions.append(button(app.tr('cancel'), () => panel.close(), undefined, 'flat-button'));
  if (accept && run) {
    const submit = element('button', 'primary-button', accept);
    submit.type = 'submit';
    actions.append(submit);
    form.addEventListener('submit', event => {
      event.preventDefault();
      if (submit.disabled) return;
      submit.disabled = true;
      feedback.textContent = '';
      void Promise.resolve().then(run).then(() => panel.close(), (error: unknown) => { feedback.textContent = errorText(error) })
        .finally(() => { submit.disabled = false });
    });
  }
  form.append(content, feedback, actions);
  panel.append(header, form);
  panel.addEventListener('close', () => panel.remove(), { once: true });
  return { content, close: () => panel.close(), open: () => { document.body.append(panel); panel.showModal() } };
}

export function createMcpSettings(app: Workbench, parent: HTMLElement, revealConversation: () => void): Panel {
  const copy = (zh: string, en: string) => mcpCopy(app, zh, en);
  const rows = element('div', 'management-list');
  const controls = element('div', 'mcp-toolbar');
  parent.append(controls, rows);
  const status = (entry: Server) => {
    const values: Record<Server['status'], string> = {
      disabled: copy('已停用', 'Disabled'), 'approval-required': copy('待允许启动', 'Launch approval required'),
      disconnected: copy('未连接', 'Disconnected'), connecting: copy('连接中', 'Connecting'), ready: copy('已连接', 'Connected'),
      'needs-authentication': copy('需要登录', 'Sign-in required'), failed: copy('连接失败', 'Connection failed'),
    };
    return values[entry.status];
  };
  let current = '';
  const update = () => {
    const items = app.state?.mcpServers ?? [];
    const snapshot = JSON.stringify(items);
    if (snapshot === current) return;
    current = snapshot;
    rows.replaceChildren(...(items.length ? items.map(row) : [element('p', 'setting-empty', app.tr('none'))]));
  };
  controls.append(textButton(app.tr('addMcpServer'), () => edit(), 'plus', 'flat-button'),
    textButton(copy('导入配置', 'Import configuration'), () => importConfig(), 'file-json', 'flat-button'));

  function edit(entry?: Server) {
    const id = input('ID', entry?.id, 'text');
    id.required = true;
    id.pattern = '[a-zA-Z0-9_\\-]{1,64}';
    id.readOnly = Boolean(entry);
    const title = input(app.tr('name'), entry?.title);
    const transport = choices({ http: 'Streamable HTTP', stdio: 'stdio', sse: 'HTTP + SSE' }, entry?.transport ?? 'http');
    const url = input(app.tr('url'), entry?.url, 'url');
    const token = input(app.tr('token'), '', 'password');
    const command = input(copy('程序', 'Command'), entry?.command);
    const args = textarea(JSON.stringify(entry?.args ?? [], null, 2));
    const cwd = input(copy('启动目录', 'Working directory'), entry?.cwd);
    const env = textarea();
    const headers = textarea();
    const version = choices({ auto: copy('自动协商', 'Automatic'), '2026-07-28': '2026-07-28', '2025-11-25': '2025-11-25',
      '2025-06-18': '2025-06-18', '2025-03-26': '2025-03-26', '2024-11-05': '2024-11-05' }, entry?.version ?? 'auto');
    const timeout = input(copy('超时（毫秒）', 'Timeout (ms)'), entry?.timeout?.toString(), 'number');
    const oauth = choices({ yes: copy('可用', 'Available'), no: copy('停用', 'Disabled') }, entry?.oauth === false ? 'no' : 'yes');
    const clientId = input('OAuth Client ID', entry?.oauthClientId);
    const approval = element('input');
    approval.type = 'checkbox';
    const clear = element('input');
    clear.type = 'checkbox';
    const allowed = textarea(entry?.includeTools?.join('\n'));
    const exclude = textarea(entry?.excludeTools?.join('\n'));
    const trusted = textarea(entry?.readOnlyTools?.join('\n'));
    const dial = mcpDialog(app, entry?.title ?? entry?.id ?? app.tr('addMcpServer'), app.tr('save'), async () => {
      const local = transport.value === 'stdio';
      if (!local && token.value && clear.checked) throw new Error(copy('请选择替换或清除凭据', 'Choose replacement or removal of credentials'));
      await app.api('mcp.configure', { id: id.value.trim(), title: title.value, createOnly: !entry, revision: entry?.revision,
        transport: transport.value, version: version.value, timeout: timeout.value ? Number(timeout.value) : undefined,
        includeTools: allowed.value.trim() ? lines(allowed.value) : null,
        excludeTools: lines(exclude.value), readOnlyTools: lines(trusted.value),
        ...(local ? { command: command.value, args: parseJson(args.value || '[]'), cwd: cwd.value, confirmStart: approval.checked,
          env: env.value.trim() ? parseJson(env.value) : undefined }
          : { url: url.value, token: token.value || undefined, clearCredential: clear.checked, oauth: oauth.value === 'yes',
            oauthClientId: clientId.value, headers: headers.value.trim() ? parseJson(headers.value) : undefined }),
      });
      await app.refresh();
      update();
    });
    const localFields = element('div', 'mcp-form-fields');
    const remoteFields = element('div', 'mcp-form-fields');
    const advanced = element('details');
    advanced.append(element('summary', '', copy('高级设置', 'Advanced')), field(app.tr('protocolVersion'), version),
      field(copy('超时（毫秒）', 'Timeout (ms)'), timeout), field(copy('仅启用的工具（留空为全部）', 'Include tools (blank for all)'), allowed),
      field(copy('停用的工具', 'Excluded tools'), exclude), field(copy('已核实的只读工具', 'Verified read-only tools'), trusted));
    localFields.append(field(copy('程序', 'Command'), command), field(copy('参数（JSON 数组）', 'Arguments (JSON array)'), args),
      field(copy('启动目录（默认用户主目录）', 'Working directory (home by default)'), cwd),
      field(copy('环境变量（JSON 对象）', 'Environment (JSON object)') + (entry?.envNames.length ? ' · ' + entry.envNames.join(', ') : ''), env),
      field(copy('允许在本机运行当前程序和参数', 'Allow this command and arguments to run on this computer'), approval));
    remoteFields.append(field(app.tr('url'), url),
      field(app.tr('token') + (entry?.hasCredential ? ' · ••••' : ''), token),
      ...(entry?.hasCredential ? [field(copy('清除已保存的凭据', 'Clear stored credentials'), clear)] : []),
      field(copy('自定义请求头（JSON 对象）', 'Custom headers (JSON object)') + (entry?.headerNames.length ? ' · ' + entry.headerNames.join(', ') : ''), headers),
      field('OAuth', oauth), field('OAuth Client ID', clientId));
    const sync = () => {
      const local = transport.value === 'stdio';
      localFields.hidden = !local;
      remoteFields.hidden = local;
      command.required = local;
      url.required = !local;
    };
    transport.addEventListener('change', sync);
    sync();
    dial.content.append(field('ID', id), field(app.tr('name'), title),
      field(copy('连接方式', 'Transport'), transport), localFields, remoteFields, advanced);
    dial.open();
  }

  function importConfig() {
    const source = textarea();
    const file = element('input');
    file.type = 'file';
    file.accept = '.json,application/json';
    file.addEventListener('change', () => app.act(async () => {
      if (file.files?.[0]) {
        if (file.files[0].size > 512 * 1024) throw new Error(copy('配置文件超过 512 KiB', 'Configuration exceeds 512 KiB'));
        source.value = await file.files[0].text();
      }
    }));
    const preview = mcpDialog(app, copy('导入 MCP 配置', 'Import MCP configuration'), copy('预览', 'Preview'), async () => {
      const args = { config: source.value };
      const items = readImportedServers(await app.api('mcp.import', args));
      const replacement = items.some(item => item.existing);
      const confirmation = mcpDialog(app, copy('确认导入', 'Confirm import'),
        replacement ? copy('导入并替换同名项', 'Import and replace matching entries') : copy('导入', 'Import'), async () => {
          await app.api('mcp.import', { ...args, apply: true, replace: replacement });
          await app.refresh();
          update();
        });
      const list = element('ul');
      list.append(...items.map(item => element('li', '', item.id + ' · ' + item.transport + (item.existing ? ' · ' + copy('替换', 'Replace') : ''))));
      confirmation.content.append(list);
      if (items.some(item => item.transport === 'stdio')) {
        confirmation.content.append(element('p', 'setting-detail', copy('导入的本机命令需在设置中确认后启动。', 'Confirm local commands in settings before they can start.')));
      }
      confirmation.open();
    });
    preview.content.append(field(copy('选择 JSON 文件', 'Choose a JSON file'), file),
      field(copy('配置 JSON', 'Configuration JSON'), source));
    preview.open();
  }

  async function inspect(entry: Server) {
    const items = readTools(await app.api('mcp.tools', { id: entry.id }));
    const selection = new Map<ToolRow, { use: HTMLInputElement; read: HTMLInputElement }>();
    const dialog = mcpDialog(app, entry.id + ' · ' + copy('工具', 'Tools'), app.tr('save'), async () => {
      await app.api('mcp.configure', { id: entry.id, revision: entry.revision, excludeTools: [...selection].filter(([, flags]) => !flags.use.checked).map(([tool]) => tool.name),
        includeTools: null, readOnlyTools: [...selection].filter(([, flags]) => flags.read.checked).map(([tool]) => tool.name) });
      await app.refresh();
      update();
    });
    const search = input(app.tr('search'), '', 'search');
    dialog.content.append(search);
    const list = element('div', 'mcp-form-fields');
    for (const tool of items) {
      const details = element('details');
      const use = Object.assign(element('input'), { type: 'checkbox', checked: tool.enabled });
      const read = Object.assign(element('input'), { type: 'checkbox', checked: tool.readOnly });
      selection.set(tool, { use, read });
      details.dataset.search = (tool.name + ' ' + tool.description).toLowerCase();
      details.append(element('summary', '', tool.name), element('p', 'setting-detail', tool.description),
        field(copy('启用', 'Enabled'), use),
        field(copy('我已核实此工具只读', 'I verified this tool is read-only')
          + (tool.readOnlyHint ? ' · ' + copy('服务声明只读', 'Server marks as read-only') : ''), read),
        element('pre', 'tool-output', JSON.stringify(tool.inputSchema, null, 2)));
      list.append(details);
    }
    if (!items.length) list.append(element('p', 'setting-empty', app.tr('none')));
    for (const item of entry.unavailableTools) list.append(element('p', 'setting-detail', item.name + ' · ' + item.error));
    search.addEventListener('input', () => {
      for (const item of list.querySelectorAll<HTMLElement>('[data-search]')) {
        item.hidden = !item.dataset.search?.includes(search.value.trim().toLowerCase());
      }
    });
    dialog.content.append(list);
    dialog.open();
  }

  function material(entry: Server, kind: 'resources' | 'templates' | 'prompts') {
    const owner = app.toolOwner;
    const workspace = owner.sessionId ? app.session(owner.sessionId)?.workspaceId : owner.homeWorkspaceId;
    const name = kind === 'prompts' ? copy('提示词', 'Prompts') : kind === 'templates' ? copy('资源模板', 'Resource templates') : copy('资源', 'Resources');
    const dialog = mcpDialog(app, entry.id + ' · ' + name);
    const list = element('div', 'mcp-form-fields');
    dialog.content.append(list);
    async function load(cursor?: string) {
      const result = await invoke(app, kind === 'prompts' ? 'mcp_prompts_list' : 'mcp_resource_list',
        { server: entry.id, templates: kind === 'templates', cursor }, workspace);
      const page = obj(result.value);
      const definitions = array(page[kind === 'templates' ? 'resourceTemplates' : kind]);
      const more = list.querySelector('.mcp-more');
      more?.remove();
      for (const definition of definitions) {
        const item = obj(definition);
        list.append(button(str(item.title ?? item.name ?? item.uri) ?? name, () => openMaterial(item), undefined, 'flat-button'));
      }
      if (typeof page.nextCursor === 'string') {
        const next = page.nextCursor;
        list.append(button(copy('加载下一页', 'Load next page'), () => app.act(() => load(next)), undefined, 'flat-button mcp-more'));
      }
      if (!list.childElementCount) list.append(element('p', 'setting-empty', app.tr('none')));
    }
    function openMaterial(item: Obj) {
      const argumentFields = Object.fromEntries(array(item.arguments).map(obj).flatMap(argument => {
        if (typeof argument.name !== 'string') return [];
        const control = input(str(argument.description) ?? argument.name);
        control.required = argument.required === true;
        return [[argument.name, control] as const];
      }));
      const uri = input('URI', str(item.uri ?? item.uriTemplate));
      uri.required = true;
      const action = async (attach: boolean) => {
        const result = await invoke(app, kind === 'prompts' ? 'mcp_prompt_render' : 'mcp_resource_read', {
          server: entry.id, asReference: attach,
          ...(kind === 'prompts' ? { name: item.name, arguments: Object.fromEntries(Object.entries(argumentFields).map(([key, control]) => [key, control.value])) }
            : { uri: uri.value }),
        }, workspace);
        if (attach) {
          await app.addConversationReferences((result.resources ?? []).map(id => ({ kind: 'resource', id, ...optionalField('name', str(item.title ?? item.name)) })));
          dialog.close();
          revealConversation();
        } else {
          const rendered = mcpDialog(app, str(item.title ?? item.name) ?? name);
          rendered.content.append(element('pre', 'tool-output', result.text));
          for (const id of result.resources ?? []) rendered.content.append(button(id, () => app.act(() => app.openResource(id)), undefined, 'flat-button'));
          rendered.open();
        }
      };
      const request = mcpDialog(app, str(item.title ?? item.name) ?? name, copy('预览', 'Preview'), () => action(false));
      request.content.append(...(kind === 'prompts' ? Object.entries(argumentFields).map(([key, control]) => field(key, control)) : [field('URI', uri)]));
      request.content.append(button(copy('加入会话引用', 'Add to conversation'), event => {
        if (eventElement(event).closest('form')?.reportValidity()) app.act(async () => { await action(true); request.close() });
      }, undefined, 'flat-button'));
      request.open();
    }
    dialog.open();
    app.act(() => load());
  }

  function row(entry: Server) {
    const node = element('div', 'setting-row setting-entry mcp-service');
    const info = element('div', 'setting-text');
    info.append(element('span', '', entry.title || entry.id),
      element('span', 'setting-detail', [entry.title && entry.id, entry.transport, entry.protocol, entry.url ?? entry.command].filter(Boolean).join(' · ')),
      element('span', 'setting-detail', status(entry) + (entry.status === 'ready' ? ' · ' + app.tr('mcpTools', { count: entry.tools }) : '')));
    if (entry.error) info.append(element('span', 'setting-detail', entry.error));
    const actions = element('div', 'setting-actions');
    const configure = (change: Obj) => app.act(async () => {
      await app.api('mcp.configure', { id: entry.id, revision: entry.revision, ...change });
      await app.refresh();
      update();
    });
    if (entry.status === 'needs-authentication' && entry.oauth !== false) {
      actions.append(textButton(copy('登录', 'Sign in'), () => app.act(async () => {
        const login = readAuthorizationUrl(await app.api('mcp.oauth.start', { id: entry.id }));
        const panel = mcpDialog(app, copy('登录 MCP 服务', 'Sign in to MCP service'));
        const link = element('a', 'flat-button', copy('在浏览器继续', 'Continue in browser'));
        link.href = login.url;
        link.target = '_blank';
        link.rel = 'noopener noreferrer';
        panel.content.append(link);
        panel.open();
      }), 'log-in', 'flat-button'));
    }
    if (entry.status === 'ready') {
      actions.append(button(copy('工具和权限', 'Tools and permissions'), () => app.act(() => inspect(entry)), 'list-checks'));
    }
    actions.append(button(app.tr('edit'), () => edit(entry), 'pencil-line'),
      button(copy('更多操作', 'More actions'), event => {
        app.popups.menu(eventElement(event), [
          ...(entry.status !== 'approval-required' && entry.enabled ? [{
            label: app.tr('testMcp'), run: () => app.act(async () => {
              await app.api('mcp.test', { id: entry.id }); await app.refresh(); update();
            }),
          }, {
            label: copy('重新连接', 'Reconnect'), run: () => app.act(async () => {
              await app.api('mcp.test', { id: entry.id, reconnect: true }); await app.refresh(); update();
            }),
          }] : []),
          ...(entry.capabilities?.resources ? [
            { label: copy('资源', 'Resources'), run: () => material(entry, 'resources') },
            { label: copy('资源模板', 'Resource templates'), run: () => material(entry, 'templates') },
          ] : []),
          ...(entry.capabilities?.prompts ? [{ label: copy('提示词', 'Prompts'), run: () => material(entry, 'prompts') }] : []),
          { label: entry.enabled ? copy('停用', 'Disable') : copy('启用', 'Enable'), run: () => configure({ enabled: !entry.enabled }) },
          { label: app.tr('delete'), danger: true, separated: true, run: () => {
            const confirm = mcpDialog(app, app.tr('delete') + ' ' + entry.id, app.tr('delete'), async () => {
              await app.api('mcp.configure', { id: entry.id, revision: entry.revision, remove: true }); await app.refresh(); update();
            });
            confirm.open();
          } },
        ]);
      }, 'ellipsis'));
    node.append(info, actions);
    return node;
  }
  return { key: 'mcp', update };
}

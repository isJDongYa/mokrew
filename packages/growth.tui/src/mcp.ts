import { array, obj, str, type Obj } from '@mokrew/contracts/json-values';
import type { ToolResult } from '@mokrew/contracts/schema';
import type { ConversationReference } from '@mokrew/contracts/references';
import type { Snapshot } from '@mokrew/workbench/workbench-ui';
import type { Field, SettingsHost } from './settings.js';
import type { Choice } from './view.js';

type Server = Snapshot['mcpServers'][number];
type Interaction = Snapshot['mcpInputs'][number];

export class McpPage {
  constructor(private readonly host: SettingsHost) {}
  private copy(zh: string, en: string) { return this.host.appearance().language === 'zh-CN' ? zh : en }

  rows(): Choice[] {
    return [
      { id: 'mcp:servers', label: this.host.tr('mcpServer'), use: async () => {
        const servers = await this.host.call<Server[]>('mcp.list');
        this.host.menu(this.host.tr('mcpServer'), servers.map(server => ({
          id: server.id,
          label: [server.title ?? server.id, server.status, server.protocol].filter(Boolean).join(' · '),
          use: () => this.server(server),
        })));
      } },
      { id: 'mcp:new', label: this.host.tr('addMcpServer'), use: () => this.host.menu(this.copy('连接方式', 'Transport'),
        ['http', 'stdio', 'sse'].map(transport => ({ id: transport, label: transport, use: () => this.edit(transport) }))) },
      { id: 'mcp:import', label: this.copy('导入配置', 'Import configuration'), use: () => this.host.form({
        title: this.copy('导入 MCP JSON', 'Import MCP JSON'),
        fields: [{ id: 'config', label: 'JSON', multiline: true, secret: true }],
        save: async values => {
          const args = { config: values.config };
          const items = await this.host.call<{ id: string; transport: string; existing: boolean }[]>('mcp.import', args);
          this.host.menu(this.copy('确认导入', 'Confirm import'), [
            ...items.map(item => ({ id: item.id, label: item.id + ' · ' + item.transport + (item.existing ? ' · ' + this.copy('替换', 'Replace') : ''),
              disabled: true, use() {} })),
            { id: 'apply', label: this.host.tr('confirm'), use: () => this.host.call('mcp.import', { ...args, apply: true,
              replace: items.some(item => item.existing) }) },
          ]);
        },
      }) },
      ...this.host.snapshot().mcpInputs.map(request => ({
        id: request.id, label: [request.server, this.host.snapshot().sessions.find(session => session.id === request.sessionId)?.name,
          this.copy('需要输入', 'Input required')].filter(Boolean).join(' · '), use: () => this.input(request),
      })),
    ];
  }

  private server(server: Server) {
    const args = { id: server.id };
    const save = (change: Obj) => this.host.call('mcp.configure', { ...args, revision: server.revision, ...change });
    const test = async (reconnect = false) => {
      const result = await this.host.call<Server>('mcp.test', { ...args, reconnect });
      this.host.notify(result.status + ' · ' + result.tools);
    };
    const info = [server.url ?? [server.command, ...(server.args ?? [])].join(' '), server.error].filter(Boolean);
    this.host.menu(server.title ?? server.id, [
      ...info.map((label, index) => ({ id: 'info:' + index, label: label!, disabled: true, use() {} })),
      { id: 'edit', label: this.host.tr('edit'), use: () => this.edit(server.transport, server) },
      { id: 'enable', label: server.enabled ? this.copy('停用', 'Disable') : this.copy('启用', 'Enable'), use: () => save({ enabled: !server.enabled }) },
      ...(server.enabled && server.status !== 'approval-required' ? [
        { id: 'test', label: this.host.tr('testMcp'), use: () => test() },
        { id: 'reconnect', label: this.copy('重连', 'Reconnect'), use: () => test(true) },
      ] : []),
      ...(server.status === 'needs-authentication' && server.oauth !== false ? [{
        id: 'login', label: this.copy('登录', 'Sign in'), use: async () => {
          const login = await this.host.call<{ url: string }>('mcp.oauth.start', args);
          this.host.showText(this.copy('在浏览器打开授权链接', 'Open the authorization link in a browser'), [login.url]);
        },
      }] : []),
      ...(server.status === 'ready' ? [
        { id: 'tools', label: this.copy('查看工具', 'View tools'), use: async () => {
          const tools = await this.host.call<{ name: string; description: string; inputSchema: Obj }[]>('mcp.tools', args);
          this.host.menu(this.copy('工具', 'Tools'), tools.map(item => ({
            id: item.name, label: item.name, use: () => this.host.showText(item.name, [item.description, ...JSON.stringify(item.inputSchema, null, 2).split('\n')]),
          })));
        } },
        ...(server.capabilities?.resources ? [
          { id: 'resources', label: this.copy('资源', 'Resources'), use: () => this.browse(server, 'resources') },
          { id: 'templates', label: this.copy('资源模板', 'Resource templates'), use: () => this.browse(server, 'resourceTemplates') },
        ] : []),
        ...(server.capabilities?.prompts ? [{ id: 'prompts', label: this.copy('提示词', 'Prompts'), use: () => this.browse(server, 'prompts') }] : []),
      ] : []),
      { id: 'remove', label: this.host.tr('delete'), use: () => this.host.menu(this.host.tr('delete') + ' ' + server.id, [
        { id: 'confirm', label: this.host.tr('confirm'), use: () => save({ remove: true }) },
      ]) },
    ]);
  }

  private edit(transport: string, entry?: Server) {
    const local = transport === 'stdio';
    const yesNo = [{ value: 'no', label: this.copy('否', 'No') }, { value: 'yes', label: this.copy('是', 'Yes') }];
    const fields: Field[] = [
      ...(!entry ? [{ id: 'id', label: 'ID' }] : []),
      { id: 'title', label: this.host.tr('name'), value: entry?.title },
      ...(local ? [
        { id: 'command', label: this.copy('程序', 'Command'), value: entry?.command },
        { id: 'args', label: this.copy('参数（JSON 数组）', 'Arguments (JSON array)'), value: JSON.stringify(entry?.args ?? []) },
        { id: 'cwd', label: this.copy('启动目录（默认用户主目录）', 'Working directory (home by default)'), value: entry?.cwd },
        { id: 'env', label: this.copy('环境变量（JSON 对象）', 'Environment (JSON object)'), secret: true },
        { id: 'approve', label: this.copy('允许在本机运行此命令', 'Allow this local command'), options: yesNo },
      ] : [
        { id: 'url', label: this.host.tr('url'), value: entry?.url },
        { id: 'token', label: this.host.tr('token'), secret: true },
        { id: 'headers', label: this.copy('请求头（JSON 对象）', 'Headers (JSON object)'), secret: true },
        { id: 'clear', label: this.copy('清除凭据', 'Clear credentials'), options: yesNo },
        { id: 'clientId', label: 'OAuth Client ID', value: entry?.oauthClientId },
      ]),
      { id: 'version', label: this.host.tr('protocolVersion'), value: entry?.version ?? 'auto' },
      { id: 'timeout', label: this.copy('超时（毫秒）', 'Timeout (ms)'), value: entry?.timeout?.toString() },
      { id: 'include', label: this.copy('仅启用的工具', 'Include tools'), value: entry?.includeTools?.join(', ') },
      { id: 'exclude', label: this.copy('停用的工具', 'Exclude tools'), value: entry?.excludeTools?.join(', ') },
      { id: 'trusted', label: this.copy('已核实的只读工具', 'Verified read-only tools'), value: entry?.readOnlyTools?.join(', ') },
    ];
    const names = (value?: string) => (value ?? '').split(',').map(item => item.trim()).filter(Boolean);
    this.host.form({ title: entry?.id ?? this.host.tr('addMcpServer'), fields, save: values => this.host.call('mcp.configure', {
      id: entry?.id ?? values.id, title: values.title, createOnly: !entry,
      transport, revision: entry?.revision, version: values.version, timeout: values.timeout ? Number(values.timeout) : undefined,
      includeTools: values.include?.trim() ? names(values.include) : null, excludeTools: names(values.exclude), readOnlyTools: names(values.trusted),
      ...(local ? { command: values.command, args: JSON.parse(values.args || '[]'), cwd: values.cwd, confirmStart: values.approve === 'yes',
        env: values.env ? JSON.parse(values.env) : undefined }
        : { url: values.url, token: values.token || undefined, clearCredential: values.clear === 'yes', oauthClientId: values.clientId,
          headers: values.headers ? JSON.parse(values.headers) : undefined }),
    }) });
  }

  private async browse(server: Server, kind: 'resources' | 'resourceTemplates' | 'prompts', cursor?: string) {
    const workspace = this.host.workspaceId();
    const prompts = kind === 'prompts';
    const result = await this.invoke(prompts ? 'mcp_prompts_list' : 'mcp_resource_list', workspace,
      { server: server.id, templates: kind === 'resourceTemplates', cursor });
    const page = obj(result.value);
    this.host.menu(server.id + ' · ' + kind, [
      ...array(page[kind]).map(obj).map((item, index) => ({ id: String(index), label: str(item.title ?? item.name) ?? kind,
        use: () => this.material(server.id, workspace, item, prompts) })),
      ...(typeof page.nextCursor === 'string' ? [{ id: 'more', label: this.copy('下一页', 'Next page'),
        use: () => this.browse(server, kind, String(page.nextCursor)) }] : []),
    ]);
  }

  private async invoke(name: string, workspace: string | undefined, input: Obj) {
    let report = await this.host.call<ToolResult>('tool.invoke', { workspace, name, input });
    if (!report.ok) throw new Error(report.text);
    if (report.detailResource && !input.asReference) {
      const chunks: string[] = [];
      let cursor: string | null | undefined;
      do {
        const result: ToolResult = await this.host.call('tool.invoke', { workspace, name: 'file_read',
          input: { resource: report.detailResource, cursor: cursor ?? undefined, maxBytes: 16_384 } });
        if (!result.ok || !result.page || cursor && cursor === result.page.nextCursor) throw new Error(result.text);
        chunks.push(result.text);
        cursor = result.page.nextCursor;
      } while (cursor);
      report = JSON.parse(chunks.join('')) as ToolResult;
    }
    return report;
  }

  private material(server: string, workspace: string | undefined, item: Obj, prompt: boolean) {
    const title = str(item.title ?? item.name) ?? server;
    const fields: Field[] = prompt ? array(item.arguments).map(obj).flatMap(argument =>
      typeof argument.name === 'string' ? [{ id: argument.name, label: argument.name + (argument.required ? ' *' : '') }] : [])
      : [{ id: 'uri', label: 'URI', value: str(item.uri ?? item.uriTemplate) }];
    const action = (label: string, attach: boolean) => ({
      id: attach ? 'attach' : 'read', label, use: () => {
        const execute = async (values: Record<string, string>) => {
          const result = await this.invoke(prompt ? 'mcp_prompt_render' : 'mcp_resource_read', workspace, {
            server, asReference: attach, ...(prompt ? { name: item.name, arguments: values } : { uri: values.uri }),
          });
          if (attach) {
            for (const id of result.resources ?? []) this.host.addMcpReference({ kind: 'resource', id, name: title });
            this.host.notify(this.copy('资料已加入会话草稿', 'Added to the conversation draft'));
          } else this.host.showText(title, [...result.text.split('\n'), ...(result.resources ?? [])]);
        };
        if (fields.length) this.host.form({ title, fields, save: execute });
        else return execute({});
      },
    });
    this.host.menu(title, [action(this.copy('预览', 'Preview'), false), action(this.copy('加入会话引用', 'Add to conversation'), true)]);
  }

  input(request: Interaction) {
    const resolve = (action: string, content?: Obj) => this.host.call('mcp.input.resolve', { id: request.id, action, content });
    this.host.menu(request.server + ' · ' + this.copy('需要输入', 'Input required'), [
      ...[request.message, request.url].filter(Boolean).map((label, index) => ({ id: 'description:' + index, label: label!, disabled: true, use() {} })),
      { id: 'accept', label: this.host.tr('confirm'), use: () => {
        if (request.kind === 'url') return resolve('accept');
        this.host.form({ title: request.server, fields: [{ id: 'content',
          label: this.copy('表单 JSON', 'Form JSON'), multiline: true, secret: true }],
        save: values => resolve('accept', JSON.parse(values.content || '{}')) });
      } },
      ...(request.schema ? [{ id: 'schema', label: this.copy('表单字段', 'Form fields'), use: () =>
        this.host.showText(request.server, JSON.stringify(request.schema, null, 2).split('\n')) }] : []),
      { id: 'decline', label: this.copy('拒绝', 'Decline'), use: () => resolve('decline') },
    ]);
  }
}

import { browserSearchEngine, browserSearchEngines } from '@mokrew/contracts/browser-search';
import { defaultAppearance } from '@mokrew/contracts/appearance';
import type { Appearance } from '@mokrew/contracts/appearance';
import { obj } from '@mokrew/contracts/json-values';
import { providerModels, selectedProviderId } from '@mokrew/contracts/schema';
import type { ProviderCatalog, ProviderPreset } from '@mokrew/contracts/model-providers';
import { languages } from '@mokrew/workbench/workbench-ui';
import type { Label, Snapshot } from '@mokrew/workbench/workbench-ui';
import type { Choice } from './view.js';
import type { ConversationReference } from '@mokrew/contracts/references';
import { McpPage } from './mcp.js';

export interface Field {
  id: string;
  label: string;
  value?: string;
  secret?: boolean;
  multiline?: boolean;
  options?: { value: string; label: string }[];
}
export interface Form {
  title: string;
  fields: Field[];
  submit?: Label;
  save(values: Record<string, string>): unknown | Promise<unknown>;
  test?(values: Record<string, string>): Promise<string>;
  reset?: Record<string, string>;
}
type Provider = Snapshot['providers'][number];
export interface SettingsHost {
  tr(key: Label, values?: Record<string, string | number>): string;
  snapshot(): Snapshot;
  workspaceId(): string | undefined;
  showText(title: string, lines: string[]): void;
  addMcpReference(reference: ConversationReference): void;
  appearance(): Appearance;
  updateAppearance(value: Partial<Appearance>): Promise<void>;
  call<T>(action: string, args?: Record<string, unknown>): Promise<T>;
  menu(title: string, choices: Choice[]): void;
  form(form: Form): void;
  notify(text: string): void;
}

export class SettingsPage {
  section: 'general' | 'browser' | 'providers' | 'mcp' = 'general';
  providerId?: string;
  private catalog?: ProviderCatalog;
  readonly mcp: McpPage;
  constructor(private readonly host: SettingsHost) { this.mcp = new McpPage(host) }

  sections(): Choice[] {
    return ([
      ['general', 'general'], ['browser', 'browser'], ['providers', 'modelProviders'], ['mcp', 'mcpServer'],
    ] as const).map(([id, label]) => ({ id: 'settings:' + id, label: this.host.tr(label), use: () => {
      this.section = id;
      this.providerId = undefined;
    } }));
  }

  rows(): Choice[] {
    if (this.section === 'browser') return this.browser();
    if (this.section === 'providers') return this.providers();
    if (this.section === 'mcp') return this.mcp.rows();
    return this.general();
  }

  private general(): Choice[] {
    const { theme, language, conversationSize } = this.host.appearance();
    const tr = (label: Label) => this.host.tr(label);
    const values = [tr('language') + ' · ' + (languages().find(item => item.code === language)?.name ?? language),
      tr('theme') + ' · ' + tr(theme), tr('conversationFont') + ' (Desktop / Web) · ' + conversationSize];
    return values.map((label, index) => ({ id: 'appearance:' + index, label, use: () => this.host.form({
      title: tr('appearance'),
      fields: [
        { id: 'language', label: tr('language'), value: language, options: languages().map(item => ({ value: item.code, label: item.name })) },
        { id: 'theme', label: tr('theme'), value: theme, options: (['dark', 'light'] as const).map(value => ({ value, label: tr(value) })) },
        { id: 'size', label: tr('conversationFont') + ' (Desktop / Web)', value: String(conversationSize),
          options: Array.from({ length: 9 }, (_, i) => ({ value: String(i + 12), label: (i + 12) + ' px' })) },
      ],
      reset: { language: defaultAppearance.language, theme: defaultAppearance.theme, size: String(defaultAppearance.conversationSize) },
      save: async values => {
        const patch: Partial<Appearance> = {};
        if (values.language && values.language !== language) patch.language = values.language;
        if (values.theme && values.theme !== theme) patch.theme = values.theme as Appearance['theme'];
        if (Number(values.size) !== conversationSize) patch.conversationSize = Number(values.size);
        if (Object.keys(patch).length) await this.host.updateAppearance(patch);
      },
    }) }));
  }

  private browser(): Choice[] {
    const engine = browserSearchEngine(obj(obj(this.host.snapshot().settings).runtime).browserSearchEngine);
    return [{ id: 'browser:search', label: this.host.tr('browserSearchEngine') + ' · ' + browserSearchEngines[engine].name,
      use: () => this.host.menu(this.host.tr('browserSearchEngine'), Object.entries(browserSearchEngines)
        .map(([value, option]) => ({ id: value, label: option.name, use: () => this.host.call('settings.set', { values: { browserSearchEngine: value } }) }))) }];
  }

  private providers(): Choice[] {
    const snap = this.host.snapshot();
    const active = selectedProviderId(snap);
    const current = snap.providers.find(item => item.id === this.providerId);
    if (current) return this.providerDetail(current, current.id === active);
    return [
      { id: 'provider:builtin', label: this.host.tr('unconnectedProviders'), use: async () => {
        const catalog = await this.providerCatalog();
        const used = new Set(this.host.snapshot().providers.map(item => item.presetId));
        this.host.menu(this.host.tr('unconnectedProviders'), catalog.presets.filter(preset => !used.has(preset.id))
          .map(preset => ({ id: preset.id, label: preset.name, use: () => this.connect(preset, catalog) })));
      } },
      { id: 'provider:add', label: this.host.tr('addCustomProvider'), use: async () => this.connect(undefined, await this.providerCatalog()) },
      ...snap.providers.map(item => ({ id: 'provider:' + item.id,
        label: item.name + ' · ' + (item.id === active ? this.host.tr('activeProvider') + ' · ' : '') + item.protocol,
        use: () => { this.providerId = item.id } })),
    ];
  }

  private async providerCatalog(): Promise<ProviderCatalog> {
    return this.catalog ??= await this.host.call<ProviderCatalog>('provider.catalog');
  }

  private connect(preset: ProviderPreset | undefined, catalog: ProviderCatalog, initial?: Provider): void {
    const tr = (label: Label) => this.host.tr(label);
    let fields: Field[];
    if (preset) {
      fields = [
        ...(!preset.url ? [{ id: 'url', label: tr('apiUrl') }] : []),
        { id: 'key', label: tr('apiKey'), secret: true },
        ...(!preset.models.length ? [{ id: 'model', label: tr('modelId') }] : []),
      ];
    } else fields = [
      { id: 'name', label: tr('name'), value: initial?.name },
      { id: 'protocol', label: tr('protocol'), value: initial?.protocol ?? catalog.protocols[0]?.id,
        options: catalog.protocols.map(item => ({ value: item.id, label: item.name })) },
      { id: 'url', label: tr('apiUrl'), value: initial?.url },
      { id: 'key', label: tr('apiKey'), secret: true },
      ...(!initial ? [{ id: 'models', label: tr('providerModels') + ' · ID / effort', multiline: true }] : []),
    ];
    const args = (values: Record<string, string>) => {
      if (preset) return { presetId: preset.id, url: values.url || undefined, modelId: values.model || undefined, key: values.key };
      return {
        id: initial?.id, name: values.name, url: values.url, protocol: values.protocol,
        key: initial?.url === values.url && initial?.protocol === values.protocol && !values.key ? undefined : values.key,
        customModels: !initial ? this.models(values.models ?? '') : undefined,
      };
    };
    this.providerForm(preset?.name ?? initial?.name ?? tr('addCustomProvider'), fields, args);
  }

  private models(lines: string) {
    return lines.split('\n').map(line => {
      const [id, levels = ''] = line.split(' / ');
      return { id: id?.trim() ?? '', levels: levels.split(',').map(value => value.trim()).filter(Boolean) };
    }).filter(item => item.id);
  }

  private providerForm(title: string, fields: Field[], args: (values: Record<string, string>) => Record<string, unknown>): void {
    this.host.form({
      title, fields,
      save: async values => { this.providerId = (await this.host.call<Provider>('provider.set', args(values))).id },
      test: async values => this.host.tr('connectionTested') + ' · '
        + (await this.host.call<{ modelId: string }>('provider.check', args(values))).modelId,
    });
  }

  private providerDetail(provider: Provider, active: boolean): Choice[] {
    const tr = (label: Label) => this.host.tr(label);
    const current = this.host.snapshot().defaultModel;
    return [
      { id: 'provider:back', label: tr('backToProviders'), use: () => { this.providerId = undefined } },
      { id: 'provider:protocol', label: tr('protocol') + ' · ' + provider.protocol + ' · ' + provider.url, disabled: true, use() {} },
      { id: 'provider:key', label: tr('replaceKey') + (('hasKey' in provider && provider.hasKey) ? ' · ••••••••' : ''), use: () =>
        this.providerForm(tr('replaceKey'), [{ id: 'key', label: tr('apiKey'), secret: true }], values => ({ id: provider.id, key: values.key })) },
      { id: 'provider:edit', label: tr('edit'), use: async () => this.connect(undefined, await this.providerCatalog(), provider) },
      { id: 'provider:test', label: tr('testConnection'), use: async () => {
        const result = await this.host.call<{ modelId: string }>('provider.check', { id: provider.id });
        this.host.notify(tr('connectionTested') + ' · ' + result.modelId);
      } },
      { id: 'provider:use', label: active ? tr('activeProvider') : tr('use'), disabled: active, use: () => this.host.call('provider.use', { id: provider.id }) },
      ...(provider.presetId ? [{
        id: 'provider:model:add', label: tr('manualModel'), use: () => this.host.form({
          title: tr('manualModel'), fields: [{ id: 'model', label: tr('modelId') }],
          save: values => this.host.call('model.add', { provider: provider.id, modelId: values.model }),
        }),
      }] : [{
        id: 'provider:model:edit', label: tr('editProviderModels'), use: () => this.providerForm(tr('editProviderModels'), [{
          id: 'models', label: tr('providerModels') + ' · ID / effort', multiline: true,
          value: providerModels(provider).map(model => model.id + ' / ' + (model.thinking.levels ?? []).join(', ')).join('\n'),
        }], values => ({ id: provider.id, customModels: this.models(values.models ?? '') })),
      }]),
      ...providerModels(provider).map(model => ({
        id: 'model:' + model.id,
        label: model.label + (current?.modelId === model.id && current?.providerId === provider.id ? ' · ' + tr('globalDefaultModel') : ''),
        disabled: !active, use: () => this.host.call('model.use', { provider: provider.id, modelId: model.id, currentProvider: true }),
      })),
    ];
  }
}

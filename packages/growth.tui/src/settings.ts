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
import type { JsonValue } from '@mokrew/contracts/json-values';
import { readProvider, readProviderCatalog } from '@mokrew/contracts/action-results';
import { reader, shape, text } from '@mokrew/contracts/response-checks';
import { contextWindowLimits, readContextWindowLimit } from '@mokrew/contracts/context-window';
import { providerModels, selectedProviderId } from '@mokrew/contracts/schema';
import type { ProviderCatalog, ProviderPreset } from '@mokrew/contracts/model-providers';
import { languages } from '@mokrew/workbench/workbench-ui';
import type { Label, Snapshot } from '@mokrew/workbench/workbench-ui';
import type { Choice } from './view.js';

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
}
type Provider = Snapshot['providers'][number];
export type MenuSearch = 'field' | 'typing';
export interface SettingsHost {
  tr(key: Label, values?: Record<string, string | number>): string;
  snapshot(): Snapshot;
  language(): string;
  runtimeChoices(): Choice[];
  setLanguage(language: string): Promise<void>;
  call(action: string, args?: Record<string, unknown>): Promise<JsonValue | undefined>;
  menu(title: string, choices: Choice[], preferred?: string, anchor?: string, search?: MenuSearch): void;
  form(form: Form): void;
  notify(text: string): void;
}

export class SettingsPage {
  section: 'general' | 'providers' = 'general';
  providerId: string | undefined;
  private catalog?: ProviderCatalog;
  constructor(private readonly host: SettingsHost) {}

  sections(): Choice[] {
    return ([
      ['general', 'general'], ['providers', 'modelProviders'],
    ] as const).map(([id, label]) => ({ id: 'settings:' + id, label: this.host.tr(label), use: () => {
      this.section = id;
      this.providerId = undefined;
    } }));
  }

  rows(): Choice[] {
    if (this.section === 'providers') return this.providers();
    return this.general();
  }

  private general(): Choice[] {
    const language = this.host.language();
    const options = languages();
    const title = this.host.tr('language');
    const current = options.find(item => item.code === language)?.name ?? language;
    const id = 'settings:language';
    return [{ id, label: title + ' · ' + current + ' ▾', use: () => this.host.menu(title,
      options.map(({ code, name }) => ({ id: code, label: name, use: () => this.host.setLanguage(code) })), language, id) }, ...this.host.runtimeChoices()];
  }

  private providers(): Choice[] {
    const snap = this.host.snapshot();
    const active = selectedProviderId(snap);
    const current = snap.providers.find(item => item.id === this.providerId);
    if (current) return this.providerDetail(current, current.id === active);
    const windowLimit = readContextWindowLimit(snap.settings);
    const windowLabel = (id: string) => id === 'model-default' ? this.host.tr('modelDefaultWindow') : id;
    const windowTitle = this.host.tr('contextWindowLimit');
    const windowId = 'provider:context-window';
    return [
      { id: windowId, label: windowTitle + ' · ' + windowLabel(windowLimit) + ' ▾', use: () => this.host.menu(windowTitle,
        Object.keys(contextWindowLimits).map(id => ({ id, label: windowLabel(id),
          use: () => this.host.call('settings.set', { values: { contextWindowLimit: id } }) })), windowLimit, windowId) },
      { id: 'provider:builtin', label: this.host.tr('unconnectedProviders'), use: async () => {
        const catalog = await this.providerCatalog();
        const used = new Set(this.host.snapshot().providers.map(item => item.presetId));
        this.host.menu(this.host.tr('unconnectedProviders'), catalog.presets.filter(preset => !used.has(preset.id))
          .map(preset => ({ id: preset.id, label: preset.name, use: () => this.connect(preset, catalog) })), undefined, 'provider:builtin', 'field');
      } },
      { id: 'provider:add', label: this.host.tr('addCustomProvider'), use: async () => this.connect(undefined, await this.providerCatalog()) },
      ...snap.providers.map(item => ({ id: 'provider:' + item.id,
        label: item.name + ' · ' + (item.id === active ? this.host.tr('activeProvider') + ' · ' : '') + item.protocol,
        use: () => { this.providerId = item.id } })),
    ];
  }

  private async providerCatalog(): Promise<ProviderCatalog> {
    return this.catalog ??= await this.host.call('provider.catalog').then(readProviderCatalog);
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
      { id: 'name', label: tr('name'), ...optionalField('value', initial?.name) },
      { id: 'protocol', label: tr('protocol'), ...optionalField('value', initial?.protocol ?? catalog.protocols[0]?.id),
        options: catalog.protocols.map(item => ({ value: item.id, label: item.name })) },
      { id: 'url', label: tr('apiUrl'), ...optionalField('value', initial?.url) },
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
      save: async values => { this.providerId = (await this.host.call('provider.set', args(values)).then(readProvider)).id },
      test: async values => this.host.tr('connectionTested') + ' · '
        + (await this.host.call('provider.check', args(values)).then(reader(shape({ modelId: text })))).modelId,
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
        const result = await this.host.call('provider.check', { id: provider.id }).then(reader(shape({ modelId: text })));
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

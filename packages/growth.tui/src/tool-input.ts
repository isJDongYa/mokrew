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
import { optionalField, finite, isList } from '@mokrew/contracts/field-values';
import { obj, type Obj } from '@mokrew/contracts/json-values';
import type { Snapshot } from '@mokrew/workbench/workbench-ui';
import type { Field, SettingsHost } from './settings.js';

type Interaction = Snapshot['mcpInputs'][number];

export function showToolInput(host: SettingsHost & { showText(title: string, lines: string[]): void }, request: Interaction) {
  const zh = host.language() === 'zh-CN';
  const resolve = (action: string, content?: Obj) => host.call('mcp.input.resolve', { id: request.id, action, content });
  const title = request.server + ' · ' + (zh ? '需要输入' : 'Input required');
  const accept = () => {
    if (request.kind === 'url') return resolve('accept');
    const schema = obj(request.schema);
    const fields: Field[] = [];
    const required = new Set(isList(schema.required) ? schema.required : []);
    const properties = Object.entries(obj(schema.properties));
    if (!properties.length) return resolve('accept', {});
    for (const [id, value] of properties) {
      const field = obj(value);
      const choices = isList(field.enum) ? field.enum : field.type === 'boolean' ? [true, false] : undefined;
      fields.push({ id, label: String(field.title ?? id) + (required.has(id) ? ' *' : '') + (field.type === 'array' ? ' (JSON)' : ''),
        value: field.default === undefined ? '' : isList(field.default) ? JSON.stringify(field.default) : String(field.default),
        ...optionalField('options', choices?.map(option => ({ value: String(option), label: String(option) }))) });
    }
    host.form({ title, fields, save: values => {
      const content = Object.fromEntries(properties.flatMap<[string, string | number | boolean | unknown[]]>(([key, value]) => {
        const raw = values[key] ?? '';
        if (!raw && !required.has(key)) return [];
        const type = obj(value).type;
        if (!raw && type !== 'string') throw new Error((zh ? '请填写 ' : 'Required field ') + key);
        if (type!=='integer' && type!=='number' && type!=='array' && type!=='boolean')return [[key,raw]];
        const candidate:unknown=JSON.parse(raw);
        if (type === 'array' && isList(candidate) || type === 'boolean' && typeof candidate === 'boolean'
          || (type === 'number' || type === 'integer') && finite(candidate) && (type !== 'integer' || Number.isInteger(candidate))) {
          return [[key,candidate]];
        }
        throw new Error((zh?'输入类型无效 ':'Invalid input type ')+key);
      }));
      return resolve('accept', content);
    } });
    return undefined;
  };
  host.menu(title, [
    ...[request.message, request.url].filter((label): label is string => !!label).map((label, index) => ({ id: 'description:' + index, label, disabled: true, use() {} })),
    { id: 'accept', label: host.tr('confirm'), use: accept },
    { id: 'details', label: zh ? '查看请求详情' : 'Request details', use: () =>
      host.showText(title, [request.message, request.url ?? JSON.stringify(request.schema, null, 2)].join('\n').split('\n')) },
    { id: 'decline', label: zh ? '拒绝' : 'Decline', use: () => resolve('decline') },
  ]);
}

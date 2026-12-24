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
import type { Snapshot } from '@mokrew/workbench/workbench-ui';
import { array, obj, str } from '@mokrew/contracts/json-values';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { mcpCopy, mcpDialog } from './mcp-settings.js';
import type { Workbench } from './web.js';

type Interaction = Snapshot['mcpInputs'][number];

export function createMcpInputCard(app: Workbench) {
  const card = element('div', 'mcp-input-card');
  card.hidden = true;
  let stamp = '';
  const copy = (zh: string, en: string) => mcpCopy(app, zh, en);

  function show(request: Interaction) {
    const schema = obj(request.schema);
    const required = array(schema.required);
    const read = new Map<string, () => unknown>();
    const resolve = (action: string) => app.api('mcp.input.resolve', { id: request.id, action,
      content: action === 'accept' && request.kind === 'form'
        ? Object.fromEntries([...read].map(([name, value]): [string,unknown] => [name, value()]).filter(([, value]) => value !== undefined)) : undefined });
    const dialog = mcpDialog(app, request.server + ' · ' + copy('需要输入', 'Input required'),
      request.kind === 'url' ? copy('已完成', 'Done') : app.tr('confirm'), () => resolve('accept'));
    dialog.content.append(element('p', '', request.message));
    if (request.url) {
      const link = element('a', 'flat-button', request.url);
      link.href = request.url;
      link.target = '_blank';
      link.rel = 'noopener noreferrer';
      dialog.content.append(link);
    }
    for (const [name, raw] of Object.entries(obj(schema.properties))) {
      const spec = obj(raw);
      const label = str(spec.title) ?? name;
      const options = array(spec.enum ?? spec.oneOf ?? obj(spec.items).enum ?? obj(spec.items).anyOf)
        .map(value => typeof value === 'object' ? { value: obj(value).const, label: str(obj(value).title) } : { value, label: undefined });
      const reader = options.length || spec.type === 'boolean'
        ? (() => {
          const select = element('select');
          const items = options.length ? options : [{ value: true, label: copy('是', 'Yes') }, { value: false, label: copy('否', 'No') }];
          select.multiple = spec.type === 'array';
          if (!select.multiple) select.append(new Option('', ''));
          select.append(...items.map((item, index) => new Option(item.label ?? String(item.value), String(index),
            item.value === spec.default, item.value === spec.default)));
          if (select.multiple) return { control: select, value: () => [...select.selectedOptions].map(option => items[Number(option.value)]?.value) };
          return { control: select, value: () => select.value === '' ? undefined : items[Number(select.value)]?.value };
        })()
        : (() => {
          const number = spec.type === 'integer' || spec.type === 'number';
          const control = input('', spec.default === undefined ? '' : String(spec.default), number ? 'number' : 'text');
          if (number) {
            control.step = spec.type === 'integer' ? '1' : 'any';
            if (typeof spec.minimum === 'number') control.min = String(spec.minimum);
            if (typeof spec.maximum === 'number') control.max = String(spec.maximum);
          }
          return { control, value: () => control.value === '' && !required.includes(name) ? undefined
            : number ? Number(control.value) : control.value };
        })();
      reader.control.required = required.includes(name);
      read.set(name, reader.value);
      const row = field(label, reader.control);
      if (typeof spec.description === 'string') row.append(element('small', '', spec.description));
      dialog.content.append(row);
    }
    dialog.content.append(button(copy('拒绝', 'Decline'), () => app.act(async () => {
      await resolve('decline'); dialog.close();
    }), undefined, 'flat-button'));
    dialog.open();
  }

  return { element: card, update(session?: string) {
    const requests = (app.state?.mcpInputs ?? []).filter(request => {
      if (!session) return false;
      for (let current: string | undefined = request.sessionId; current; current = app.session(current)?.parentId) {
        if (current === session) return true;
      }
      return false;
    });
    const next = requests.map(request => request.id).join('/');
    if (next === stamp) return;
    stamp = next;
    card.hidden = !requests.length;
    card.replaceChildren(...requests.map(request => textButton(
      request.server + ' · ' + copy('需要输入', 'Input required'), () => show(request), 'circle-help', 'flat-button')));
  } };
}

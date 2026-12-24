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
import { cpSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const quote = value => '`' + value + '`';
const link = (label, path) => '[' + label + '](' + path + ')';

// Keep each lookup small, even for contracts with hundreds of command variants.
// Split between whole fields so a nested object never loses its parent.
function reference(directory, name, title, intro, entries) {
  const pages = [];
  let page = [];
  let size = 0;
  for (const entry of entries) {
    const bytes = Buffer.byteLength(entry.body);
    if (page.length && size + bytes > 4800) {
      pages.push(page);
      page = [];
      size = 0;
    }
    size += bytes;
    page.push(entry);
  }
  pages.push(page);
  const heading = '# ' + title + '\n\n' + intro + '\n\n';
  const body = group => group.map(item => item.body).join('\n') + '\n';
  const index = pages.length === 1 ? body(page) : pages.map((group, i) => {
    const file = name + '-' + (i + 1) + '.md';
    writeFileSync(join(directory, file), heading + body(group));
    const label = group[0].key + ' … ' + group.at(-1).key;
    return '- ' + link(label, file) + '　' + group.map(item => item.key).join(' ');
  }).join('\n') + '\n';
  writeFileSync(join(directory, name + '.md'), heading + index);
}

function fieldLine(key, field, required, indent = '') {
  const { description, properties, items, required: nested, type, enum: choices, ...constraints } = field;
  const limits = Object.entries(constraints).map(([name, value]) => name + '=' + JSON.stringify(value));
  const details = [type, choices?.join(' | '), ...limits].filter(Boolean).join(' ');
  const row = indent + '- ' + quote(key + (required ? '*' : '')) +
    (details ? ' ' + quote(details) : '') + (description ? '　' + description : '');
  const children = Object.entries(properties ?? {}).map(([name, child]) =>
    fieldLine(name, child, nested?.includes(name), indent + '  '));
  if (items) children.push(fieldLine('[]', items, false, indent + '  '));
  return [row, ...children].join('\n');
}

function fields(directory, name, title, schema) {
  const intro = (schema.description ?? '') + '　* 表示该层级必填，[] 是数组成员。不同 scope 和操作还有各自的条件。';
  reference(directory, name, title, intro, Object.entries(schema.properties).map(([key, field]) =>
    ({ key, body: fieldLine(key, field, schema.required?.includes(key)) })));
}

async function published(owner, name) {
  const entry = owner.manifest.exports?.[name]?.default;
  if (!entry || !/^\.\/dist\/(?:[a-z-]+\/)*[a-z-]+\.js$/u.test(entry)) throw new Error('文档技能缺少已发布的入口 ' + name);
  return import(pathToFileURL(join(owner.directory, entry)).href);
}

export async function bundleDocumentSkill(destination, packages, installed) {
  if (!installed.has('@mokrew/growth.documents')) return;
  const contributors = [...installed].map(name => packages.get(name)).filter(owner => owner.manifest.mokrew?.document);
  if (!contributors.length) return;
  const service = packages.get('@mokrew/growth.documents');
  const documents = service.directory;
  const { documentContracts: tools, selectedProperties } = await published(service, './document-tools');
  const root = join(destination, 'skills', 'document');
  const common = join(root, 'common');
  mkdirSync(common, { recursive: true });
  cpSync(join(documents, 'skill', 'common'), common, { recursive: true });
  const guides = [];
  const formats = new Set();
  const selectors = new Set();
  for (const owner of contributors) {
    const { format, selector: key } = owner.manifest.mokrew.document;
    const schema = tools.document_read.properties[key];
    if (!/^[a-z][a-z0-9]+$/u.test(format) || !schema?.properties?.scope || formats.has(format) || selectors.has(key)) {
      throw new Error('文档技能身份或选择器冲突 ' + owner.manifest.name);
    }
    formats.add(format);
    selectors.add(key);
    const target = join(root, format);
    cpSync(join(owner.directory, 'skill'), target, { recursive: true });
    guides.push('- ' + link(format.toUpperCase(), format + '/guide.md') + '　' + quote(key + '.scope'));
    fields(target, 'fields', 'document_read · ' + key, schema);
    if (owner.manifest.exports['./document-commands']) {
      const { commands } = await published(owner, './document-commands');
      const seen = new Set();
      const entries = commands.groups.map(({ name, items }) => {
        if (!name || !items.length) throw new Error('文档命令分组为空 ' + format);
        for (const item of items) {
          if (seen.has(item.kind) || !item.kind) throw new Error('重复或无效的文档命令 ' + format);
          seen.add(item.kind);
        }
        const body = items.map(item => item.profiles
          ? item.profiles.map(line => '- ' + quote(line)).join('\n') : quote(item.kind)).join(' ');
        return { key: name, body: '## ' + name + '\n\n' + body + '\n' };
      });
      reference(target, 'commands', format.toUpperCase() + ' · command.kind', commands.intro, entries);
    }
  }
  const entry = readFileSync(join(documents, 'skill', 'SKILL.md'), 'utf8');
  writeFileSync(join(root, 'SKILL.md'), entry.replace('<!-- formats -->', guides.join('\n'))
    .replaceAll('{{formats}}', [...formats].map(value => value.toUpperCase()).join('、'))
    .replaceAll('{{first}}', [...formats][0]));
  const top = Object.entries(tools).map(([key, schema]) => {
    const lines = Object.entries(selectedProperties(key, [...formats])).map(([name, field]) =>
      fieldLine(name, field.properties && (key === 'document_read' || key === 'document_edit')
        ? { type: 'object' } : field, schema.required.includes(name)));
    return { key, body: '## ' + key + '\n\n' + schema.description + '\n\n' + lines.join('\n') + '\n' };
  });
  reference(common, 'tools', '文档工具参数', '* 表示必填。选择器字段见各格式 fields.md，编辑对象见 command.md 和 edit.md。', top);
  for (const name of ['command', 'edit']) {
    fields(common, name, 'document_edit · ' + name, tools.document_edit.properties[name]);
  }
}

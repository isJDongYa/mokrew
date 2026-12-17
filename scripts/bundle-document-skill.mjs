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

const formats = { docx: 'word', xlsx: 'xlsx', pptx: 'pptx', pdf: 'pdf' };
const load = (directory, module) => import(pathToFileURL(join(directory, 'dist', module)).href);

// Assembly is the only point where the per-format guides meet. No Growth
// imports another Growth at runtime. All output becomes part of the Tree lock.
export async function bundleDocumentSkill(destination, packages, installed) {
  if (!installed.has('@mokrew/growth.documents')) return;
  const documents = packages.get('@mokrew/growth.documents').directory;
  const { documentContracts: tools } = await load(documents, 'document-tools.js');
  const root = join(destination, 'skills', 'document');
  const common = join(root, 'common');
  mkdirSync(common, { recursive: true });
  cpSync(join(documents, 'skill', 'common'), common, { recursive: true });
  const guides = [];
  for (const [format, key] of Object.entries(formats)) {
    const name = '@mokrew/growth.document.' + format;
    if (!installed.has(name)) continue;
    const source = packages.get(name).directory;
    const target = join(root, format);
    cpSync(join(source, 'skill'), target, { recursive: true });
    guides.push('- ' + link(format.toUpperCase(), format + '/guide.md') + '　' + quote(key + '.scope'));
    fields(target, 'fields', 'document_read · ' + key, tools.document_read.properties[key]);
    if (format === 'xlsx') {
      const { xlsxCommands } = await load(source, 'engine/xlsxRuntime/ast/contract.js');
      reference(target, 'commands', 'XLSX · command.kind',
        '以下为 Agent 可请求的命令。使用 commandVersion=1 时选一行作为 argumentProfile 原文，另传其中所有字段的实际值。default 表示无业务字段。使用前核对 availability 和目标权限。',
        xlsxCommands.filter(item => item.agent).map(({ kind, profiles }) => ({
          key: kind, body: '## ' + kind + '\n\n' + profiles.map(line => '- ' + quote(line)).join('\n') + '\n',
        })));
    }
    if (format === 'pptx') {
      const { PPTX_COMMAND_CATALOG } = await load(source, 'engine/pptxRuntime/presentation/commandProtocol.js');
      const groups = Object.groupBy(PPTX_COMMAND_CATALOG, item => item.scope);
      reference(target, 'commands', 'PPTX · command.kind',
        '按对象查找命令。先从 capabilities 或 plan 获取适用的目标与参数，再用 dryRun 预检。签名移除必须获得明确授权。',
        Object.entries(groups).map(([key, group]) => ({
          key, body: '## ' + key + '\n\n' + group.map(item => quote(item.kind)).join(' ') + '\n',
        })));
    }
  }
  const entry = readFileSync(join(documents, 'skill', 'SKILL.md'), 'utf8');
  writeFileSync(join(root, 'SKILL.md'), entry.replace('<!-- formats -->', guides.join('\n')));
  const top = Object.entries(tools).map(([key, schema]) => {
    const lines = Object.entries(schema.properties).map(([name, field]) =>
      fieldLine(name, field.properties && (key === 'document_read' || key === 'document_edit')
        ? { type: 'object' } : field, schema.required.includes(name)));
    return { key, body: '## ' + key + '\n\n' + schema.description + '\n\n' + lines.join('\n') + '\n' };
  });
  reference(common, 'tools', '文档工具参数', '* 表示必填。选择器字段见各格式 fields.md，编辑对象见 command.md 和 edit.md。', top);
  for (const name of ['command', 'edit']) {
    fields(common, name, 'document_edit · ' + name, tools.document_edit.properties[name]);
  }
}

import { createHash, randomUUID } from 'node:crypto';
import { basename, dirname, join } from 'node:path';
import { parseDocument, stringify } from 'yaml';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { Template, TemplateSummary } from '@mokrew/contracts/schema';
import { named, record, string, strings } from '@mokrew/contracts/schema';
import type { Operations } from '@mokrew/contracts/operations';

export const defaultTemplateCategory = '未分类';

const filename = 'PROMPT.md';
const invalidSegment = /[<>:"/\\|?*\u0000-\u001f]/u;
const deviceName = /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/iu;

function categoryName(input: unknown): string {
  const name = string(input, '模板分类').trim().normalize('NFC');
  if (name.startsWith('.') || name.endsWith('.') || deviceName.test(name) || invalidSegment.test(name) || Buffer.byteLength(name) > 240) {
    throw new Error('模板分类必须是有效的目录名称');
  }
  return name;
}

function tagsOf(input: unknown): string[] {
  const tags = strings(input, '模板标签').map(tag => tag.trim().normalize('NFC'));
  return tags.filter((tag, index) => tags.findIndex(item => item.toLowerCase() === tag.toLowerCase()) === index);
}

function parseTemplate(text: string, category: string): Template {
  const header = /^\uFEFF?---[ \t]*\r?\n([\s\S]*?)\r?\n---[ \t]*(?:\r?\n|$)/u.exec(text);
  if (!header) throw new Error('缺少模板元数据');
  const yaml = parseDocument(header[1]!, { schema: 'failsafe' });
  if (yaml.errors.length) throw new Error('模板元数据无效');
  const meta = record(yaml.toJS({ maxAliasCount: 0 }), '模板元数据');
  return {
    id: string(meta.id, '模板 ID'),
    name: string(meta.name, '模板名称'),
    purpose: typeof meta.purpose === 'string' ? meta.purpose : '',
    category, tags: tagsOf(meta.tags),
    body: string(text.slice(header[0].length), '模板正文'),
  };
}

function summary({ body: _body, ...item }: Template): TemplateSummary { return item }

interface Entry { directory: string; template: Template }
interface Cached { signature: string; entry?: Entry }

export class Templates {
  private readonly cache = new Map<string, Cached>();

  constructor(private readonly root: string, private readonly files: FileEnvironment, private readonly changed: () => void) {
    this.files.mkdirSync(root, { recursive: true, mode: 0o700 });
  }

  private directory(path: string): boolean {
    return this.files.existsSync(path) && this.files.realpathSync(path) === path && this.files.statSync(path).isDirectory();
  }

  private catalog(): Entry[] {
    if (!this.directory(this.root)) return [];
    const catalog: Entry[] = [];
    const present = new Set<string>();
    for (const category of this.files.readdirSync(this.root, { withFileTypes: true })) {
      if (!category.isDirectory() || category.name.startsWith('.')) continue;
      const parent = join(this.root, category.name);
      for (const item of this.files.readdirSync(parent, { withFileTypes: true })) {
        if (!item.isDirectory() || item.name.startsWith('.')) continue;
        const directory = join(parent, item.name);
        const path = join(directory, filename);
        if (!this.files.existsSync(path) || this.files.realpathSync(path) !== path) continue;
        const info = this.files.statSync(path);
        if (!info.isFile()) continue;
        present.add(path);
        const signature = [info.dev, info.ino, info.size, info.mtimeMs, info.ctimeMs].join(':');
        let cached = this.cache.get(path);
        if (cached?.signature !== signature) {
          cached = { signature };
          try { cached.entry = { directory, template: parseTemplate(this.files.readFileSync(path, 'utf8'), category.name) } }
          catch { /* An incomplete package stays out of the catalog until its file is valid. */ }
          this.cache.set(path, cached);
        }
        if (cached.entry) catalog.push(cached.entry);
      }
    }
    for (const path of this.cache.keys()) if (!present.has(path)) this.cache.delete(path);
    return catalog.sort((a, b) => a.template.category.localeCompare(b.template.category)
      || a.template.name.localeCompare(b.template.name) || a.template.id.localeCompare(b.template.id));
  }

  templates(): TemplateSummary[] {
    return this.catalog().map(({ template }) => summary(template));
  }

  private entry(reference: string, catalog = this.catalog()): Entry {
    const found = named(catalog.map(item => item.template), reference, '模板');
    const matches = catalog.filter(item => item.template.id === found.id);
    if (matches.length !== 1) throw new Error('模板 ID 重复，请检查模板目录');
    return matches[0]!;
  }

  template(reference: string): Template { return this.entry(reference).template }

  private category(name: string): string {
    if (!this.directory(this.root)) throw new Error('模板目录不可用');
    const directory = join(this.root, name);
    this.files.mkdirSync(directory, { recursive: true, mode: 0o700 });
    if (!this.directory(directory)) throw new Error('模板分类目录不可用');
    return directory;
  }

  private destination(parent: string, id: string, name: string, previous?: Entry): string {
    if (previous && dirname(previous.directory) === parent) return previous.directory;
    const cleaned = name.normalize('NFC').replace(/[<>:"/\\|?*\u0000-\u001f]/gu, '-').replace(/^[. ]+|[. ]+$/gu, '');
    const short = Array.from(cleaned).slice(0, 40).join('');
    const folder = !short || deviceName.test(short) ? 'template' : short;
    let directory = join(parent, folder);
    const suffix = createHash('sha256').update(id).digest('hex').slice(0, 8);
    for (let i = 1; this.files.existsSync(directory); i++) {
      directory = join(parent, folder + '-' + suffix + (i === 1 ? '' : '-' + i));
    }
    return directory;
  }

  saveTemplate(args: unknown): Template {
    const data = record(args);
    const id = string(data.id, '模板 ID');
    const matches = this.catalog().filter(item => item.template.id === id);
    if (matches.length > 1) throw new Error('模板 ID 重复，请检查模板目录');
    const previous = matches[0];
    const prior = previous?.template;
    const template: Template = {
      id,
      name: string(data.name ?? prior?.name ?? id, '模板名称').trim(),
      purpose: typeof data.purpose === 'string' ? data.purpose.trim() : prior?.purpose ?? '',
      category: categoryName(data.category ?? prior?.category ?? defaultTemplateCategory),
      tags: data.tags === undefined ? prior?.tags ?? [] : tagsOf(data.tags),
      body: string(data.body ?? prior?.body, '模板正文'),
    };
    const parent = this.category(template.category);
    const destination = this.destination(parent, id, template.name, previous);
    const { body, category: _category, ...meta } = template;
    const contents = '---\n' + stringify(meta) + '---\n' + body;
    if (previous) {
      const moved = previous.directory !== destination;
      if (moved) this.files.renameSync(previous.directory, destination);
      try { this.files.atomicWrite(join(destination, filename), contents) }
      catch (error) {
        if (moved) this.files.renameSync(destination, previous.directory);
        throw error;
      }
    } else {
      const temporary = join(parent, '.template-' + randomUUID());
      this.files.mkdirSync(temporary, { mode: 0o700 });
      try {
        this.files.atomicWrite(join(temporary, filename), contents);
        this.files.renameSync(temporary, destination);
      } finally { this.files.rmSync(temporary, { recursive: true, force: true }) }
    }
    this.changed();
    return template;
  }

  removeTemplate(reference: string): Template {
    const item = this.entry(reference);
    this.files.rmSync(item.directory, { recursive: true });
    this.changed();
    return item.template;
  }
}

export const templateOperations = {
  'template.list': owner => owner.templates(),
  'template.show': (owner, args) => owner.template(string(args.id, '模板')),
  'template.save': (owner, args) => owner.saveTemplate(args),
  'template.remove': (owner, args) => owner.removeTemplate(string(args.id, '模板')),
} satisfies Operations<Templates>;

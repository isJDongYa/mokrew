import { createHash, randomUUID } from 'node:crypto';
import { release } from 'node:os';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseDocument, stringify } from 'yaml';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { PromptVariant, Session, Template, TemplateSummary, Workspace } from '@mokrew/contracts/schema';
import { defaultPromptId, errorText, named, optionalString, record, string, strings } from '@mokrew/contracts/schema';
import { versionOf } from '@mokrew/contracts/file-text';
import { inside } from '@mokrew/contracts/tool';
import type { Operations } from '@mokrew/contracts/operations';
import { compilePrompt, promptVariables } from './prompt-template.js';

export const defaultTemplateCategory = '未分类';

const untaggedName = 'PROMPT.md';
const metaName = 'prompt.yaml';
const promptName = /^PROMPT(?:\.(.+))?\.md$/u;
const invalidSegment = /[<>:"/\\|?*\u0000-\u001f]/u;
const deviceName = /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/iu;
const languageNames = new Intl.DisplayNames(['en'], { type: 'language', fallback: 'none' });

type Metadata = Pick<TemplateSummary, 'id' | 'name' | 'purpose' | 'tags'>;
type Source = 'bundled' | 'user';
interface Entry { directory: string; source: Source; template: TemplateSummary; variants: PromptVariant[] }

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

function languageOf(suffix?: string): string | undefined {
  if (!suffix) return;
  try {
    const locale = new Intl.Locale(suffix);
    if (locale.baseName === locale.toString() && locale.language !== 'und' && languageNames.of(locale.language)) return locale.baseName;
  } catch { return }
}

function requestedLanguage(value: unknown): string | undefined {
  const input = optionalString(value, '提示词语言');
  const language = languageOf(input);
  if (input && !language) throw new Error('无法识别提示词语言 ' + input);
  return language;
}

function metadata(text: string): Metadata {
  const yaml = parseDocument(text, { schema: 'failsafe' });
  if (yaml.errors.length) throw new Error('模板元数据无效');
  const meta = record(yaml.toJS({ maxAliasCount: 0 }), '模板元数据');
  return {
    id: string(meta.id, '模板 ID'), name: string(meta.name, '模板名称'),
    purpose: typeof meta.purpose === 'string' ? meta.purpose : '', tags: tagsOf(meta.tags),
  };
}

function isEnglish(variant: PromptVariant): boolean {
  return variant.language === 'en' || variant.language?.startsWith('en-') === true;
}

function choose(variants: PromptVariant[], language?: string): PromptVariant | undefined {
  const base = language?.split('-')[0];
  return (language ? variants.find(item => item.language === language) : undefined)
    ?? (base ? variants.find(item => item.language === base)
      ?? variants.find(item => item.language?.startsWith(base + '-')) : undefined)
    ?? variants.find(item => item.language === 'en')
    ?? variants.find(isEnglish)
    ?? (!language ? variants.find(item => item.language) : undefined);
}

export class Templates {
  private readonly bundled = resolve(fileURLToPath(new URL('../assets/prompts', import.meta.url)));
  private readonly cache = new Map<string, { signature: string; entry?: Entry }>();

  constructor(private readonly root: string, private readonly files: FileEnvironment, private readonly changed: () => void) {
    this.files.mkdirSync(root, { recursive: true, mode: 0o700 });
  }

  private directory(path: string): boolean {
    return this.files.existsSync(path) && this.files.realpathSync(path) === path && this.files.statSync(path).isDirectory();
  }

  private inspect(directory: string, category: string, source: Source): Entry | undefined {
    if (!this.directory(directory)) return;
    const accepted = this.files.readdirSync(directory, { withFileTypes: true })
      .filter(item => item.isFile() && (item.name === metaName || promptName.test(item.name)))
      .map(item => ({ name: item.name, path: join(directory, item.name) }))
      .sort((a, b) => a.name.localeCompare(b.name));
    const signature = accepted.map(item => {
      const info = this.files.statSync(item.path, { bigint: true });
      return [item.name, info.ino, info.size, info.mtimeNs, info.ctimeNs].join(':');
    }).join('\n');
    const prior = this.cache.get(directory);
    if (prior?.signature === signature) return prior.entry;
    let entry: Entry | undefined;
    try {
      const meta = accepted.find(item => item.name === metaName);
      if (!meta) throw new Error('缺少模板元数据');
      const variants = accepted.filter(item => item.name !== metaName).map((item): PromptVariant =>
        ({ ...item, language: languageOf(promptName.exec(item.name)?.[1]) }));
      if (!variants.some(isEnglish)) {
        const undecided = variants.filter(item => !item.language);
        const fallback = undecided.find(item => item.name === untaggedName) ?? (undecided.length === 1 ? undecided[0] : undefined);
        if (fallback) { fallback.language = 'en'; fallback.fallback = true }
      }
      const template = { ...metadata(this.files.readFileSync(meta.path, 'utf8')), directoryName: basename(directory),
        category, source, variants, entryVersion: versionOf(Buffer.from(signature)) };
      entry = { directory, source, template, variants };
    } catch { /* A partially authored directory can be picked up after its files become valid. */ }
    this.cache.set(directory, { signature, entry });
    return entry;
  }

  private catalog(): Entry[] {
    const catalog: Entry[] = [];
    const present = new Set<string>();
    const add = (path: string, category: string, source: Source) => {
      present.add(path);
      const entry = this.inspect(path, category, source);
      if (entry) catalog.push(entry);
    };
    if (this.directory(this.bundled)) {
      for (const item of this.files.readdirSync(this.bundled, { withFileTypes: true })) {
        if (item.isDirectory() && !item.name.startsWith('.')) add(join(this.bundled, item.name), '内置', 'bundled');
      }
    }
    if (this.directory(this.root)) {
      for (const category of this.files.readdirSync(this.root, { withFileTypes: true })) {
        if (!category.isDirectory() || category.name.startsWith('.')) continue;
        const parent = join(this.root, category.name);
        for (const item of this.files.readdirSync(parent, { withFileTypes: true })) {
          if (item.isDirectory() && !item.name.startsWith('.')) add(join(parent, item.name), category.name, 'user');
        }
      }
    }
    for (const path of this.cache.keys()) if (!present.has(path)) this.cache.delete(path);
    return catalog.sort((a, b) => a.source.localeCompare(b.source) || a.template.category.localeCompare(b.template.category)
      || a.template.name.localeCompare(b.template.name) || a.template.id.localeCompare(b.template.id));
  }

  templates(): TemplateSummary[] { return this.catalog().map(entry => entry.template) }

  variables(language?: string) { return promptVariables(language) }

  private entry(reference: string, catalog = this.catalog()): Entry {
    if (reference === defaultPromptId) {
      const bundled = catalog.find(item => item.source === 'bundled' && item.template.id === defaultPromptId);
      if (bundled) return bundled;
    }
    const found = named(catalog.map(item => item.template), reference, '模板');
    const matches = catalog.filter(item => item.template.id === found.id);
    if (matches.length !== 1) throw new Error('模板 ID 重复，请检查模板目录');
    return matches[0]!;
  }

  template(reference: string, locale?: string, exact = false): Template {
    const entry = this.entry(reference);
    const language = requestedLanguage(locale);
    const variant = exact && language ? entry.variants.find(item => item.language === language) : choose(entry.variants, language);
    if (!variant) throw new Error('提示词没有可用的语言版本 ' + (language ?? '') + ' · ' + entry.template.name);
    return this.read(entry, variant);
  }

  renderPrompt(session: Pick<Session, 'id' | 'template' | 'promptLanguage' | 'systemPrompt'>,
    workspace: Pick<Workspace, 'id' | 'name' | 'path'> | undefined, version: string): string {
    const locale = session.promptLanguage ?? 'zh-CN';
    const binding = session.template;
    const entry = this.entry(binding?.id ?? defaultPromptId);
    if (binding && entry.template.id !== binding.id) throw new Error('找不到系统提示词 ' + binding.id);
    const variant = binding?.language
      ? entry.variants.find(item => item.language === binding.language)
      : choose(entry.variants, locale);
    if (!variant) throw new Error('找不到系统提示词的语言版本 ' + entry.template.name + ' · ' + (binding?.language ?? locale));
    const document = this.read(entry, variant);
    const path = workspace?.path ?? null;
    try {
      const { locale: runtimeLocale, timeZone } = new Intl.DateTimeFormat().resolvedOptions();
      return compilePrompt(document.body)({
        'workspace.id': workspace?.id ?? null,
        'workspace.name': workspace?.name ?? null,
        'workspace.path': path,
        'workspace.defaultCwd': path,
        'workspace.virtual': Boolean(workspace && path === null),
        'session.id': session.id,
        'session.language': locale,
        'session.instructions': binding ? null : session.systemPrompt || null,
        'app.version': version,
        'runtime.platform': process.platform,
        'runtime.arch': process.arch,
        'runtime.kernelRelease': release(),
        'runtime.locale': runtimeLocale,
        'runtime.timeZone': timeZone ?? null,
      });
    } catch (error) {
      throw new Error('系统提示词 ' + document.name + ' · ' + errorText(error));
    }
  }

  private read(entry: Entry, variant: PromptVariant): Template {
    const bytes = this.files.readFileSync(variant.path);
    return { ...entry.template, body: string(bytes.toString('utf8'), '模板正文'),
      path: variant.path, language: variant.language, version: versionOf(bytes) };
  }

  editorRoot(path: string, recursive = false): { root: string; readOnly: boolean } | undefined {
    if (inside(this.bundled, path) || (recursive && inside(path, this.bundled))) return { root: this.bundled, readOnly: true };
    if (!inside(this.root, path)) return;
    const entry = this.catalog().find(item => item.source === 'user' && item.variants.some(variant => variant.path === path));
    return entry ? { root: entry.directory, readOnly: false } : undefined;
  }

  private category(name: string): string {
    if (!this.directory(this.root)) throw new Error('模板目录不可用');
    const directory = join(this.root, name);
    this.files.mkdirSync(directory, { recursive: true, mode: 0o700 });
    if (!this.directory(directory)) throw new Error('模板分类目录不可用');
    return directory;
  }

  private destination(parent: string, id: string, name: string, previous?: Entry): string {
    const originalName = previous?.template.name === name ? previous.template.directoryName : undefined;
    if (previous && originalName && dirname(previous.directory) === parent) return previous.directory;
    const cleaned = name.normalize('NFC').replace(/[<>:"/\\|?*\u0000-\u001f]/gu, '-').replace(/^[. ]+|[. ]+$/gu, '');
    const short = Array.from(cleaned).slice(0, 40).join('');
    const folder = originalName ?? (!short || deviceName.test(short) ? 'template' : short);
    let directory = join(parent, folder);
    const suffix = createHash('sha256').update(id).digest('hex').slice(0, 8);
    for (let i = 1; directory !== previous?.directory && this.files.existsSync(directory); i++) {
      directory = join(parent, folder + '-' + suffix + (i === 1 ? '' : '-' + i));
    }
    return directory;
  }

  saveTemplate(args: unknown, intent?: 'create' | 'edit'): Template {
    const data = record(args);
    const id = string(data.id, '模板 ID');
    const matches = this.catalog().filter(item => item.template.id === id);
    if (id === defaultPromptId || matches.some(item => item.source === 'bundled')) throw new Error('内置提示词为只读');
    if (matches.length > 1) throw new Error('模板 ID 重复，请检查模板目录');
    const previous = matches[0];
    if (intent === 'create' && previous) throw new Error('提示词 ID 已存在');
    if (intent === 'edit' && !previous) throw new Error('找不到提示词 ' + id);
    const prior = previous?.template;
    const entryVersion = optionalString(data.entryVersion, '提示词条目版本');
    if (entryVersion && entryVersion !== prior?.entryVersion) throw new Error('提示词条目已变化，请重新读取');
    const language = requestedLanguage(data.language) ?? choose(previous?.variants ?? [])?.language ?? 'en';
    const variant = previous?.variants.find(item => item.language === language);
    if (variant && data.createLanguageOnly === true) throw new Error('提示词语言版本已存在 ' + language);
    const saved = previous && variant ? this.read(previous, variant) : undefined;
    const expected = optionalString(data.version, '提示词版本');
    if ((intent === 'edit' && saved && !expected) || (expected && saved?.version !== expected)) {
      throw new Error('请使用当前提示词版本重新编辑');
    }
    const body = string(data.body ?? saved?.body, '模板正文');
    const writeBody = body !== saved?.body;
    if (writeBody) compilePrompt(body);
    const template: Metadata = {
      id, name: string(data.name ?? prior?.name ?? id, '模板名称').trim(),
      purpose: typeof data.purpose === 'string' ? data.purpose.trim() : prior?.purpose ?? '',
      tags: data.tags === undefined ? prior?.tags ?? [] : tagsOf(data.tags),
    };
    const parent = this.category(categoryName(data.category ?? prior?.category ?? defaultTemplateCategory));
    const destination = this.destination(parent, id, template.name, previous);
    const filename = variant?.name ?? ('PROMPT.' + language + '.md');
    if (previous) {
      const moved = previous.directory !== destination;
      const original = writeBody && variant ? this.files.readFileSync(variant.path) : undefined;
      if (moved) this.files.renameSync(previous.directory, destination);
      const path = join(destination, filename);
      let wrote = false;
      try {
        if (writeBody) {
          this.files.atomicWrite(path, body);
          wrote = true;
        }
        this.files.atomicWrite(join(destination, metaName), stringify(template));
      } catch (error) {
        if (wrote) {
          if (original) this.files.atomicWrite(path, original);
          else this.files.unlinkSync(path);
        }
        if (moved) this.files.renameSync(destination, previous.directory);
        throw error;
      }
    } else {
      const temporary = join(parent, '.template-' + randomUUID());
      this.files.mkdirSync(temporary, { recursive: true, mode: 0o700 });
      try {
        this.files.atomicWrite(join(temporary, metaName), stringify(template));
        this.files.atomicWrite(join(temporary, filename), body);
        this.files.renameSync(temporary, destination);
      } finally { this.files.rmSync(temporary, { recursive: true, force: true }) }
    }
    this.cache.delete(previous?.directory ?? destination);
    this.changed();
    return this.template(id, language, true);
  }

  removeTemplate(reference: string, locale?: string, version?: string): TemplateSummary {
    const entry = this.entry(reference);
    if (entry.source === 'bundled') throw new Error('内置提示词为只读');
    const language = requestedLanguage(locale);
    if (language) {
      const variant = entry.variants.find(item => item.language === language);
      if (!variant) throw new Error('找不到提示词语言版本 ' + language);
      if (version && this.read(entry, variant).version !== version) throw new Error('提示词已变化，请重新读取');
      this.files.unlinkSync(variant.path);
    } else {
      if (version && entry.template.entryVersion !== version) throw new Error('提示词已变化，请重新读取');
      this.files.rmSync(entry.directory, { recursive: true });
    }
    this.cache.delete(entry.directory);
    this.changed();
    return entry.template;
  }
}

export const templateOperations = {
  'template.list': owner => owner.templates(),
  'template.show': (owner, args) => owner.template(string(args.id, '模板'), optionalString(args.language, '提示词语言')),
  'template.variables': (owner, args) => owner.variables(optionalString(args.language, '语言')),
  'template.save': (owner, args) => owner.saveTemplate(args),
  'template.remove': (owner, args) => owner.removeTemplate(string(args.id, '模板'),
    optionalString(args.language, '提示词语言'), optionalString(args.version, '提示词版本')),
} satisfies Operations<Templates>;

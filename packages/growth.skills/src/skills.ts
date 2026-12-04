import { dirname, isAbsolute, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseDocument } from 'yaml';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { named, optionalString, string } from '@mokrew/contracts/schema';
import { inside } from '@mokrew/contracts/tool';
import type { Operations } from '@mokrew/contracts/operations';

export interface Skill {
  id: string;
  name: string;
  description: string;
  scope: 'bundled' | 'user';
  path: string;
}
export interface SkillEntry {
  name: string;
  path: string;
  relativePath: string;
  kind: 'directory' | 'file';
}
function metadata(body: string): { name?: string; description?: string } {
  const header = body.match(/^\uFEFF?---[ \t]*\r?\n([\s\S]*?)\r?\n---[ \t]*(?:\r?\n|$)/u)?.[1];
  if (!header) return {};
  try {
    const yaml = parseDocument(header, { schema: 'failsafe' });
    if (yaml.errors.length) return {};
    const fields: unknown = yaml.toJS({ maxAliasCount: 0 });
    if (!fields || typeof fields !== 'object' || Array.isArray(fields)) return {};
    const { name, description } = fields as Record<string, unknown>;
    return { name: typeof name === 'string' ? name.trim() || undefined : undefined,
      description: typeof description === 'string' ? description.trim() : undefined };
  } catch { return {} }
}

export class Skills {
  constructor(private readonly directory: string, private readonly files: FileEnvironment) {
    this.files.mkdirSync(directory, { recursive: true, mode: 0o700 });
  }
  private globalSources(): [Skill['scope'], string][] {
    return [
      ['bundled', fileURLToPath(new URL('../skills', import.meta.url))],
      ['user', this.directory],
    ];
  }
  private packageFile(root: string, file: string): string | undefined {
    const path = this.files.realpathSync(file);
    return inside(root, path) && this.files.statSync(path).isFile() ? path : undefined;
  }
  private skillSources(): Skill[] {
    const sources = this.globalSources();
    const result: Skill[] = [];
    for (const [scope, directory] of sources) {
      if (!directory || !this.files.existsSync(directory) || this.files.realpathSync(directory) !== directory
        || !this.files.statSync(directory).isDirectory()) continue;
      for (const entry of this.files.readdirSync(directory, { withFileTypes: true })) {
        if (!entry.isDirectory() || entry.name.startsWith('.')) continue;
        const root = join(directory, entry.name);
        try {
          const path = this.packageFile(root, join(root, 'SKILL.md'));
          if (path !== join(root, 'SKILL.md')) continue;
          const description = metadata(this.files.readFileSync(path, 'utf8'));
          result.push({ id: entry.name, name: description.name ?? entry.name, description: description.description ?? '', scope, path });
        } catch { /* A missing or unreadable package does not hide the rest of the catalog. */ }
      }
    }
    return result;
  }
  skills(): Skill[] {
    return [...new Map(this.skillSources().map(item => [item.id, item])).values()].sort((a, b) => a.id.localeCompare(b.id));
  }
  readSkill(reference: string): Skill & { body: string } {
    const skill = (isAbsolute(reference) ? this.skillSources().find(item => item.path === reference) : undefined)
      ?? named(this.skills(), reference, '技能');
    return { ...skill, body: this.files.readFileSync(skill.path, 'utf8') };
  }
  readSkillFile(reference: string, target: string): { path: string; bytes: Buffer } {
    const { path } = this.readSkill(reference);
    if (isAbsolute(target)) throw new Error('技能资料路径须相对于该技能目录');
    const root = dirname(path);
    const file = this.files.realpathSync(resolve(root, target));
    const part = relative(root, file);
    if (part === '..' || part.startsWith('..' + sep) || isAbsolute(part) || !this.files.statSync(file).isFile()) {
      throw new Error('技能资料不在技能目录中');
    }
    return { path: file, bytes: this.files.readFileSync(file) };
  }
  editorRoot(path: string): { root: string; readOnly: boolean } | undefined {
    for (const [scope, directory] of this.globalSources()) {
      if (!inside(directory, path) || path === directory) continue;
      const [id, ...file] = relative(directory, path).split(sep);
      if (!id || id.startsWith('.') || !file.length) return;
      const root = join(directory, id);
      const main = join(root, 'SKILL.md');
      if (this.files.realpathSync(root) !== root || this.packageFile(root, main) !== main
        || !this.files.statSync(path).isFile()) return;
      return { root, readOnly: scope === 'bundled' };
    }
  }
  entries(reference: string, nested?: string): SkillEntry[] {
    const skill = named(this.skills(), reference, '技能');
    const source = this.globalSources().find(([scope]) => scope === skill.scope)?.[1];
    if (!source) throw new Error('找不到全局技能目录');
    const root = join(source, skill.id);
    if (nested && isAbsolute(nested)) throw new Error('技能资料路径须相对于该技能目录');
    const path = this.files.realpathSync(resolve(root, nested ?? '.'));
    if (!inside(root, path)) throw new Error('技能资料不在技能目录中');
    return this.files.readdirSync(path, { withFileTypes: true }).flatMap((entry): SkillEntry[] => {
      if (entry.name.startsWith('.') || (!entry.isDirectory() && !entry.isFile())) return [];
      const child = join(path, entry.name);
      return [{ path: child, name: entry.name, relativePath: relative(root, child).split(sep).join('/'),
        kind: entry.isDirectory() ? 'directory' : 'file' }];
    }).sort((left, right) => (left.kind === right.kind ? left.name.localeCompare(right.name) : left.kind === 'directory' ? -1 : 1));
  }
}

export const skillOperations = {
  'skill.list': owner => owner.skills(),
  'skill.show': (owner, args) => owner.readSkill(string(args.id, '技能')),
  'skill.files': (owner, args) => owner.entries(string(args.id, '技能'), optionalString(args.directory, '技能资料目录')),
} satisfies Operations<Skills>;

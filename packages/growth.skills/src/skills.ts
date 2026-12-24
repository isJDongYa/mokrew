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
import { omitUndefined, isObject, itemAt } from '@mokrew/contracts/field-values';
import { dirname, isAbsolute, join, relative, resolve, sep } from 'node:path';
import { randomUUID } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { parseDocument, stringify } from 'yaml';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { versionOf } from '@mokrew/contracts/file-text';
import { named, optionalString, record, string } from '@mokrew/contracts/schema';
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
    if (!isObject(fields)) return {};
    const { name, description } = fields;
    return omitUndefined({ name: typeof name === 'string' ? name.trim() || undefined : undefined,
      description: typeof description === 'string' ? description.trim() : undefined });
  } catch { return {} }
}

export class Skills {
  private readonly bundled = resolve(fileURLToPath(new URL('../skills', import.meta.url)));
  constructor(private readonly directory: string, private readonly files: FileEnvironment, private readonly changed: () => void,
    private readonly growthRoots: () => string[] = () => [], private readonly projectedDocuments?: string) {
    this.files.mkdirSync(directory, { recursive: true, mode: 0o700 });
  }
  private globalSources(): [Skill['scope'], string][] {
    return [
      ['bundled', this.bundled],
      ...this.growthRoots().map((root): [Skill['scope'], string] => ['bundled', root]),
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
        if (this.projectedDocuments && entry.name === 'document' && scope === 'bundled' && directory !== this.projectedDocuments) continue;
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
  readSkill(reference: string): Skill & { body: string; version: string } {
    const skill = (isAbsolute(reference) ? this.skillSources().find(item => item.path === reference) : undefined)
      ?? named(this.skills(), reference, '技能');
    const bytes = this.files.readFileSync(skill.path);
    return { ...skill, body: bytes.toString('utf8'), version: versionOf(bytes) };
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
  editorRoot(path: string, recursive = false): { root: string; readOnly: boolean } | undefined {
    if (recursive && inside(path, this.bundled)) return { root: this.bundled, readOnly: true };
    if (inside(this.bundled, path)) {
      return { root: join(this.bundled, itemAt(relative(this.bundled, path).split(sep), 0)), readOnly: true };
    }
    for (const [scope, directory] of this.globalSources()) {
      if (!inside(directory, path) || path === directory) continue;
      const [id, ...file] = relative(directory, path).split(sep);
      if (!id || id.startsWith('.') || !file.length) return;
      const root = join(directory, id);
      const main = join(root, 'SKILL.md');
      if (!this.files.existsSync(main) || !this.files.existsSync(path) || this.files.realpathSync(root) !== root
        || this.packageFile(root, main) !== main || !this.files.statSync(path).isFile()) return;
      return { root, readOnly: scope === 'bundled' };
    }
    return undefined;
  }
  createSkill(input: unknown): ReturnType<Skills['readSkill']> {
    const args = record(input);
    const id = string(args.id, '技能 ID');
    if (!/^[a-z\d][a-z\d_-]{0,79}$/iu.test(id) || /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])$/iu.test(id)) throw new Error('无效的技能目录名');
    if (this.skillSources().some(skill => skill.id === id)) throw new Error('技能 ID 已存在');
    if (this.files.realpathSync(this.directory) !== this.directory) throw new Error('自定义技能目录不可用');
    const target = join(this.directory, id);
    if (this.files.existsSync(target)) throw new Error('技能目录已存在');
    const name = optionalString(args.name, '技能名称') ?? id;
    const description = optionalString(args.description, '技能描述') ?? '';
    const body = string(args.body, '技能正文');
    const staging = join(this.directory, '.skill-' + randomUUID());
    this.files.mkdirSync(staging, { mode: 0o700 });
    try {
      this.files.atomicWrite(join(staging, 'SKILL.md'), '---\n' + stringify({ name, description }) + '---\n' + body);
      this.files.renameSync(staging, target);
    } finally { this.files.rmSync(staging, { recursive: true, force: true }) }
    this.changed();
    return this.readSkill(id);
  }
  editSkill(input: unknown): { id: string; path: string; version: string } {
    const args = record(input);
    const skill = this.writable(string(args.id, '技能 ID'));
    const root = dirname(skill.path);
    const path = this.writablePath(root, optionalString(args.path, '技能文件') ?? 'SKILL.md');
    const expected = optionalString(args.version, '技能文件版本');
    const existing = this.files.existsSync(path) ? this.files.readFileSync(path) : undefined;
    if (existing && (!expected || versionOf(existing) !== expected) || !existing && expected) {
      throw new Error('请使用当前技能文件版本重新编辑');
    }
    let body = typeof args.body === 'string' ? args.body : existing?.toString('utf8');
    if (body === undefined) throw new Error('技能文件需要正文');
    if (path === skill.path && (args.name !== undefined || args.description !== undefined)) {
      const current = metadata(body);
      const name = optionalString(args.name, '技能名称') ?? current.name ?? skill.name;
      const description = typeof args.description === 'string' ? args.description : current.description ?? skill.description;
      body = '---\n' + stringify({ name, description }) + '---\n' + body.replace(/^\uFEFF?---[ \t]*\r?\n[\s\S]*?\r?\n---[ \t]*(?:\r?\n|$)/u, '');
    }
    const bytes = Buffer.from(body);
    this.files.mkdirSync(dirname(path), { recursive: true, mode: 0o700 });
    this.files.atomicWrite(path, bytes);
    this.changed();
    return { id: skill.id, path, version: versionOf(bytes) };
  }
  deleteSkill(input: unknown): { id: string; path: string } {
    const args = record(input);
    const skill = this.writable(string(args.id, '技能 ID'));
    const root = dirname(skill.path);
    const relativePath = optionalString(args.path, '技能文件');
    const path = relativePath ? this.writablePath(root, relativePath) : root;
    if (relativePath && path === skill.path) throw new Error('请选择删除整个技能');
    const expected = optionalString(args.version, '技能文件版本');
    if (expected && versionOf(this.files.readFileSync(relativePath ? path : skill.path)) !== expected) throw new Error('技能已变更，请重新读取');
    if (relativePath) this.files.unlinkSync(path);
    else this.files.rmSync(path, { recursive: true });
    this.changed();
    return { id: skill.id, path };
  }
  private writable(reference: string): Skill {
    const skill = named(this.skills(), reference, '技能');
    if (skill.scope === 'bundled') throw new Error('内置技能以只读方式打开');
    return skill;
  }
  private writablePath(root: string, name: string): string {
    const target = resolve(root, name);
    if (isAbsolute(name) || !inside(root, target) || target === root) throw new Error('技能文件须位于技能目录中');
    let path = root;
    for (const part of relative(root, target).split(sep)) {
      path = join(path, part);
      if (this.files.existsSync(path) && this.files.realpathSync(path) !== path) throw new Error('技能文件不能通过链接写入');
    }
    return target;
  }
  entries(reference: string, nested?: string): SkillEntry[] {
    const skill = named(this.skills(), reference, '技能');
    const root = dirname(skill.path);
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

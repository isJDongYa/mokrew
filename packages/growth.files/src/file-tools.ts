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
import { byteChunks } from '@mokrew/contracts/streams';
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path';
import { createHash } from 'node:crypto';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { decoded, encoded, positive, TextFileReader, versionOf } from '@mokrew/contracts/file-text';
import { mimeOf } from '@mokrew/contracts/mime';
import { fileKind } from '@mokrew/contracts/file-format';
import type { Resources } from '@mokrew/growth.resources/resources';
import { optionalString, string } from '@mokrew/contracts/schema';
import { tool } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import type { FileChanges } from './file-changes.js';
import { workspaceSearch, workspaceReplace } from './workspace-search.js';

const text = { type: 'string' };
const number = { type: 'integer' };
const boolean = { type: 'boolean' };
function listOffset(cursor: unknown, version: string): number {
  const value = optionalString(cursor, '分页游标');
  if (!value) return 0;
  const [source, offset] = Buffer.from(value, 'base64url').toString('utf8').split(':');
  if (source !== version || !offset || !/^\d+$/u.test(offset) || !Number.isSafeInteger(Number(offset))) {
    throw new Error('结果已变化或游标无效，请重新读取第一页');
  }
  return Number(offset);
}
const listCursor = (version: string, offset: number, total: number) =>
  offset < total ? Buffer.from(version + ':' + offset).toString('base64url') : null;
function referencePath(reference: string): string {
  const pathname = decodeURIComponent(reference.split(/[?#]/u, 1)[0] ?? '');
  if (!pathname || pathname.includes('\0') || /^(?:[/\\]|[a-z][a-z\d+.-]*:)/iu.test(pathname)) {
    throw new Error('资源链接必须是相对于文档的文件路径');
  }
  return pathname;
}

function checkTextFormat(path: string, sample: Buffer): void {
  const kind = fileKind(path, sample);
  if (kind.kind === 'document' && kind.format === 'docx') throw new Error('此文件格式不支持作为文本打开，请用 document_read 读取 Word AST。');
  if (kind.kind !== 'text') throw new Error('此文件格式不支持作为文本打开');
}
function readText(path: string, bytes: Buffer, encoding?: string): ReturnType<typeof decoded> {
  checkTextFormat(path, bytes.subarray(0, 8192));
  return decoded(bytes, encoding);
}

export class FileTools {
  constructor(directory: string, tools: Pick<ToolKit, 'path' | 'plan' | 'register' | 'prepare' | 'scope'>,
    files: FileEnvironment, resources: Pick<Resources, 'create' | 'prepareRead' | 'get' | 'bytes'>,
    changes: Pick<FileChanges, 'trackSearch'>,
    moved: (from: string, to: string, project: (path?: string) => string | undefined) => void) {
    const reader = new TextFileReader(files, checkTextFormat);
    tools.register(tool('file_list', '按稳定顺序列出本地目录的直接子项。通过 nextCursor 续读。', {
      path: text, limit: number, cursor: text,
    }, ['path'], (args, context) => {
      const path = tools.path(context, args.path, { mode: 'read' });
      const limit = Math.min(1000, positive(args.limit, 200, '目录项数'));
      return tools.plan(context, true, () => {
        const entries = files.readdirSync(path, { withFileTypes: true }).map(entry => ({
          name: entry.name, path: join(path, entry.name), kind: entry.isDirectory() ? 'directory' : entry.isFile() ? 'file' : 'link',
        })).sort((left, right) => left.name < right.name ? -1 : left.name > right.name ? 1 : 0);
        const version = versionOf(Buffer.from(JSON.stringify([path, entries])));
        const offset = listOffset(args.cursor, version);
        const items = entries.slice(offset, offset + limit);
        const nextCursor = listCursor(version, offset + items.length, entries.length);
        const summary = { total: entries.length, nextCursor };
        return { ok: true, text: items.map(entry => entry.kind + ' ' + entry.name).join('\n'), summary, value: items };
      });
    }, true));
    tools.register(tool('file_inspect', '识别文件格式，并可读取用于预览的图片或文档相对媒体。', {
      path: text,
      preview: boolean,
      relativeTo: text,
      workspaceOnly: boolean,
      sha256: boolean,
      textStats: boolean,
    }, ['path'], (args, context) => {
      const source = optionalString(args.relativeTo, '文档路径');
      const origin = source ? tools.path(context, source, { mode: 'read' }) : undefined;
      const target = origin
        ? resolve(dirname(origin), referencePath(string(args.path, '资源链接')))
        : args.path;
      const path = tools.path(context, target, { mode: 'read', ...optionalField('source', origin), workspaceOnly: args.workspaceOnly === true });
      const preview = context.callId === undefined && args.preview === true;
      return tools.plan(context, true, async () => {
        const stat = files.statSync(path);
        const metadata = { path, name: basename(path), size: stat.size, modifiedAt: stat.mtime.toISOString(),
          readOnly: (stat.mode & 0o222) === 0 || undefined };
        if (stat.isDirectory()) return { ok: true, text: metadata.name, value: { ...metadata, kind: 'directory' } };
        if (!stat.isFile()) throw new Error('请选择普通文件或目录');
        const chunks: Buffer[] = [];
        for await (const chunk of byteChunks(files.createReadStream(path, { end: 8191, signal: context.signal }))) chunks.push(chunk);
        context.signal.throwIfAborted();
        const suffix = extname(path).toLowerCase();
        const detected=fileKind(path,Buffer.concat(chunks));
        const pdf=detected.kind==='document' && detected.format==='pdf';
        const mime = mimeOf(path);
        const av = !pdf && (source || preview) && /^(audio|video)\//u.test(mime);
        if (preview && av && stat.size > 64 * 1024 * 1024) throw new Error('此媒体超过本地预览上限，可在会话中按时间段读取');
        const kind = pdf ? detected : av ? { kind: mime.startsWith('video/') ? 'video' : 'audio', mime }
          : source && suffix === '.svg' ? { kind: 'image' as const, mime: 'image/svg+xml' }
          : detected;
        const value: Record<string, unknown> = { ...kind, ...metadata };
        if (args.sha256 === true) {
          const hash = createHash('sha256');
          for await (const chunk of byteChunks(files.createReadStream(path, { signal: context.signal }))) hash.update(chunk);
          value.sha256 = hash.digest('hex');
        }
        if (args.textStats === true && kind.kind === 'text') {
          const source = decoded(files.readFileSync(path));
          value.encoding = source.encoding;
          value.lines = source.text ? source.text.replace(/(?:\r\n|[\r\n])$/u, '').split(/\r\n|[\r\n]/u).length : 0;
          value.words = source.text.trim() ? source.text.trim().split(/\s+/u).length : 0;
        }
        return {
          ok: true, text: metadata.name, value: preview && (kind.kind === 'image' || av)
            ? { ...value, base64: files.readFileSync(path).toString('base64') } : value,
        };
      });
    }, true));
    tools.register(tool('file_read', '分页读取工作区文本文件、附件或工具的完整输出。提供 path 或 resource，续读使用返回的 page.nextCursor。', {
      path: text, resource: text, from: number, lines: number, maxBytes: number, cursor: text, encoding: text,
    }, [], (args, context) => {
      const resource = optionalString(args.resource, '资源 ID');
      if (resource) {
        if (args.path !== undefined) throw new Error('请选择文件路径或资源 ID');
        return resources.prepareRead(args, context);
      }
      const path = tools.path(context, args.path, { mode: 'read' });
      return tools.plan(context, true, async () => {
        const { text, page, ...info } = await reader.read(path, args, optionalString(args.encoding, '编码'), context.signal);
        return { ok: true, text, page, value: { path, ...info },
          views: [{ type: 'file', resource: path, name: basename(path) }] };
      });
    }, true));
    tools.register(tool('file_write', '用 create 新建文本或从 resource 保存已生成的图片、音频，用 replace 和版本替换原文本。', {
      path: text, content: text, resource: text, version: text, encoding: text,
      mode: { type: 'string', enum: ['create', 'replace'] },
    }, ['path', 'mode'], (args, context) => {
      const path = tools.path(context, args.path, { mode: 'write' });
      const mode = args.mode;
      if (mode !== 'create' && mode !== 'replace') throw new Error('请选择创建或替换文件');
      if (args.resource !== undefined) {
        if (mode !== 'create' || args.content !== undefined) throw new Error('请使用 create 单独保存资源');
        const scope = tools.scope(context);
        const asset = resources.get(string(args.resource, '资源 ID'), scope);
        if (asset.mediaOrigin !== 'generated') throw new Error('请选择已生成的图片或音频');
        if (files.existsSync(path)) throw new Error('目标文件已经存在');
        return tools.plan(context, false, () => {
          files.atomicWriteNew(path, resources.bytes(asset.id, scope), 0o644);
          return { ok: true, text: path, value: { path }, views: [{ type: 'file', resource: path, name: basename(path) }] };
        }, [{ kind: 'file', value: path }]);
      }
      if (typeof args.content !== 'string') throw new Error('文件正文必须是文本');
      const content = args.content;
      const version = optionalString(args.version, '文件版本');
      const encoding = optionalString(args.encoding, '编码');
      if (mode === 'create' && files.existsSync(path)) throw new Error('目标文件已经存在');
      if (mode === 'replace' && (!version || !files.existsSync(path))) throw new Error('替换文件需要现有文件及其读取版本');
      return tools.plan(context, false, () => {
        const latest = mode === 'replace' && files.existsSync(path) ? files.readFileSync(path) : undefined;
        if (mode === 'replace' && (!latest || versionOf(latest) !== version)) throw new Error('文件已被外部修改，请重新读取');
        if (latest && fileKind(path, latest.subarray(0, 8192)).kind !== 'text') throw new Error('此文件格式不支持作为文本保存');
        const bytes = encoded(content, latest, encoding);
        if (latest) files.atomicWrite(path, bytes, files.statSync(path).mode & 0o777);
        else files.atomicWriteNew(path, bytes, 0o644);
        return { ok: true, text: path, value: { path, version: versionOf(bytes) },
          views: [{ type: 'file', resource: path, name: basename(path) }] };
      }, [{ kind: 'file', value: path }]);
    }));
    tools.register(tool('file_replace', '在实际文本文件中替换匹配文本，可以指定全部替换及读取版本。', {
      path: text, search: text, replacement: text, all: boolean, version: text,
    }, ['path', 'search', 'replacement'], (args, context) => {
      const path = tools.path(context, args.path);
      const search = string(args.search, '查找文本');
      if (typeof args.replacement !== 'string') throw new Error('替换文本无效');
      const replacement = args.replacement;
      return tools.plan(context, false, async () => {
        const original = files.readFileSync(path);
        const content = readText(path, original).text;
        if (!content.includes(search)) throw new Error('文件中没有匹配文本');
        const updated = args.all === true ? content.split(search).join(replacement) : content.replace(search, () => replacement);
        const write = await tools.prepare('file_write', { path, mode: 'replace', content: updated, version: args.version ?? versionOf(original) }, context);
        return write.execute();
      }, [{ kind: 'file', value: path }]);
    }));
    const searchFields = { path: text, query: text, include: text, exclude: text, caseSensitive: boolean };
    tools.register(tool('file_search', '按同一工作区规则搜索本地路径名称或文本内容，返回命中位置、版本和续页游标。',
      { ...searchFields, kind: { type: 'string', enum: ['name', 'content'] }, limit: number, cursor: text },
      ['path', 'query'], (args, context) => {
      const root = tools.path(context, args.path, { mode: 'read' });
      const query = string(args.query, '搜索内容');
      const limit = Math.min(2000, positive(args.limit, 200, '匹配数量'));
      return tools.plan(context, true, () => {
        const expected = optionalString(args.cursor, '分页游标');
        const priorVersion = expected && Buffer.from(expected, 'base64url').toString('utf8').split(':')[0];
        const offset = priorVersion ? listOffset(expected, priorVersion) : 0;
        const tracking = changes.trackSearch(root);
        const report = workspaceSearch(files, directory, root, query, args, offset + limit, context.signal, tracking?.visit);
        tracking?.finish();
        listOffset(args.cursor, report.value.version);
        const hits = report.value.hits.slice(offset);
        const nextCursor = listCursor(report.value.version, offset + hits.length, report.value.rows);
        const summary = { nextCursor, version: report.value.version, count: report.value.count, rows: report.value.rows, skipped: report.skipped };
        const value = { ...report.value, ...summary, hits };
        return { ok: true, text: hits.map(hit => hit.path + ':' + hit.line + ' ' + hit.text).join('\n'), value, summary };
      });
    }, true));
    tools.register(tool('file_replace_all', '在搜索范围内替换全部匹配。需提供详细搜索结果的 version 以校验预览。',
      { ...searchFields, replacement: text, version: text }, ['path', 'query', 'replacement', 'version'], (args, context) => {
        const root = tools.path(context, args.path, { mode: 'write' });
        const query = string(args.query, '搜索内容');
        const version = string(args.version, '搜索结果版本');
        if (typeof args.replacement !== 'string') throw new Error('替换文本无效');
        const replacement = args.replacement;
        const kind = files.statSync(root).isDirectory() ? 'directory' : 'file';
        return tools.plan(context, false, () => {
          const preview = workspaceSearch(files, directory, root, query, args, 0, context.signal);
          if (preview.value.version !== version) throw new Error('搜索结果已变化，请重新搜索后替换');
          for (const path of preview.versions.keys()) tools.path(context, path, { mode: 'write' });
          const value = workspaceReplace(files, root, query, replacement, preview, context.signal);
          return { ok: true, text: '已在 ' + value.paths.length + ' 个文件中替换 ' + value.count + ' 处', value };
        }, [{ kind, value: root }]);
    }));
    tools.register(tool('file_mkdir', '在指定位置新建目录。', { path: text }, ['path'], (args, context) => {
      const path = tools.path(context, args.path, { mode: 'write' });
      return tools.plan(context, false, () => { files.mkdirSync(path); return { ok: true, text: path } }, [{ kind: 'directory', value: path }]);
    }));
    tools.register(tool('file_move', '移动或重命名文件或目录，保留已有目标。', { path: text, to: text }, ['path', 'to'], (args, context) => {
      const from = tools.path(context, args.path, { mode: 'write', recursive: true });
      const to = tools.path(context, args.to, { mode: 'write', recursive: true });
      const kind = files.statSync(from).isDirectory() ? 'directory' : 'file';
      return tools.plan(context, false, () => {
        if (files.existsSync(to)) throw new Error('目标路径已存在');
        files.renameSync(from, to);
        try {
          moved(from, to, path => {
            if (!path) return undefined;
            const difference = relative(from, path);
            return difference === '..' || difference.startsWith('..' + sep) || isAbsolute(difference) ? path : join(to, difference);
          });
        }
        catch (error) {
          if (!files.existsSync(from)) files.renameSync(to, from);
          throw error;
        }
        return { ok: true, text: to, value: { from, to, kind } };
      }, [{ kind, value: from }, { kind, value: to }]);
    }));
    tools.register(tool('file_delete', '将文件或空目录移到系统垃圾桶。非空目录需设置 recursive 为 true，整目录一并移入。', {
      path: text, recursive: boolean,
    }, ['path'], (args, context) => {
      const recursive = args.recursive === true;
      const access = { mode: 'write' as const, recursive, followTargetSymlink: false };
      const path = tools.path(context, args.path, access);
      const kind = files.lstatSync(path).isDirectory() ? 'directory' : 'file';
      return tools.plan(context, false, async () => {
        if (tools.path(context, args.path, access) !== path) throw new Error('路径已变化，请重新发起移到垃圾桶的操作');
        if (!recursive && files.lstatSync(path).isDirectory() && files.readdirSync(path).length) {
          throw Object.assign(new Error('目录非空，请使用 recursive 将整目录移到垃圾桶'), { code: 'ENOTEMPTY' });
        }
        await files.trashItem(path, context.signal);
        return { ok: true, text: '已移到垃圾桶 ' + path, value: { path } };
      }, [{ kind, value: path }]);
    }));
  }
}

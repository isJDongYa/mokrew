import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { decoded, encoded, positive, TextFileReader, versionOf } from '@mokrew/contracts/file-text';
import { fileKind } from '@mokrew/contracts/file-format';
import type { Resources } from '@mokrew/growth.resources/resources';
import { optionalString, string } from '@mokrew/contracts/schema';
import { inside, tool } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { workspaceSearch, workspaceReplace } from './workspace-search.js';

const text = { type: 'string' };
const number = { type: 'integer' };
const boolean = { type: 'boolean' };
const videoMimes: Readonly<Record<string, string>> = {
  '.mp4': 'video/mp4', '.m4v': 'video/mp4', '.webm': 'video/webm', '.ogv': 'video/ogg',
};

function referencePath(reference: string): string {
  const pathname = decodeURIComponent(reference.split(/[?#]/u, 1)[0] ?? '');
  if (!pathname || pathname.includes('\0') || /^(?:[/\\]|[a-z][a-z\d+.-]*:)/iu.test(pathname)) {
    throw new Error('资源链接必须是相对于文档的文件路径');
  }
  return pathname;
}

function checkTextFormat(path: string, sample: Buffer): void {
  if (fileKind(path, sample).kind !== 'text') throw new Error('此文件格式不支持作为文本打开');
}
function readText(path: string, bytes: Buffer, encoding?: string): ReturnType<typeof decoded> {
  checkTextFormat(path, bytes.subarray(0, 8192));
  return decoded(bytes, encoding);
}

export class FileTools {
  constructor(directory: string, tools: Pick<ToolKit, 'path' | 'plan' | 'register' | 'prepare' | 'scope'>,
    files: FileEnvironment, resources: Pick<Resources, 'addPath' | 'prepareRead'>,
    moved: (from: string, to: string, project: (path?: string) => string | undefined) => void) {
    const reader = new TextFileReader(files, checkTextFormat);
    tools.register(tool('file_list', '列出目录中的文件和子目录。', { path: text }, ['path'], (args, context) => {
      const path = tools.path(context, args.path);
      return tools.plan(context, true, () => {
        const entries = files.readdirSync(path, { withFileTypes: true }).map(entry => ({
          name: entry.name, path: join(path, entry.name), kind: entry.isDirectory() ? 'directory' : entry.isFile() ? 'file' : 'link',
        }));
        return { ok: true, text: entries.map(entry => entry.kind + ' ' + entry.name).join('\n'), value: entries };
      });
    }, true));
    tools.register(tool('file_inspect', '识别文件格式，并可读取用于预览的图片或文档相对媒体。', {
      path: text,
      preview: boolean,
      relativeTo: text,
      workspaceOnly: boolean,
    }, ['path'], (args, context) => {
      const source = optionalString(args.relativeTo, '文档路径');
      const origin = source ? tools.path(context, source, { mode: 'read' }) : undefined;
      const target = origin
        ? resolve(dirname(origin), referencePath(string(args.path, '资源链接')))
        : args.path;
      const path = tools.path(context, target, { mode: 'read', source: origin, workspaceOnly: args.workspaceOnly === true });
      const preview = args.preview === true;
      return tools.plan(context, true, async () => {
        const stat = files.statSync(path);
        if (!stat.isFile()) throw new Error('只能打开文件');
        const chunks: Buffer[] = [];
        for await (const chunk of files.createReadStream(path, { end: 8191, signal: context.signal })) chunks.push(chunk as Buffer);
        context.signal.throwIfAborted();
        const suffix = extname(path).toLowerCase();
        const video = source ? videoMimes[suffix] : undefined;
        const kind = video ? { kind: 'video' as const, mime: video }
          : source && suffix === '.svg' ? { kind: 'image' as const, mime: 'image/svg+xml' }
          : fileKind(path, Buffer.concat(chunks));
        const value = { ...kind, path, name: basename(path), size: stat.size };
        return {
          ok: true, text: value.name, value: preview && (kind.kind === 'image' || kind.kind === 'video')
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
    tools.register(tool('file_write', '创建或替换实际文本文件。提供读取时的 version 可检查外部变化。', {
      path: text, content: text, version: text, encoding: text, createOnly: boolean,
    }, ['path', 'content'], (args, context) => {
      const path = tools.path(context, args.path, { mode: 'write' });
      if (typeof args.content !== 'string') throw new Error('文件正文必须是文本');
      const content = args.content;
      const version = optionalString(args.version, '文件版本');
      const encoding = optionalString(args.encoding, '编码');
      const old = files.existsSync(path) ? files.readFileSync(path) : undefined;
      if (old && args.createOnly === true) throw new Error('目标文件已经存在');
      return tools.plan(context, false, () => {
        const latest = files.existsSync(path) ? files.readFileSync(path) : undefined;
        if (version && (!latest || versionOf(latest) !== version) || Boolean(old) !== Boolean(latest)
          || (old && latest && !old.equals(latest))) throw new Error('文件已被外部修改，请重新读取');
        if (latest && fileKind(path, latest.subarray(0, 8192)).kind !== 'text') throw new Error('此文件格式不支持作为文本保存');
        const bytes = encoded(content, latest, encoding);
        files.atomicWrite(path, bytes, latest ? files.statSync(path).mode & 0o777 : 0o644);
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
      return tools.plan(context, false, () => {
        const original = files.readFileSync(path);
        const content = readText(path, original).text;
        if (!content.includes(search)) throw new Error('文件中没有匹配文本');
        const updated = args.all === true ? content.split(search).join(replacement) : content.replace(search, () => replacement);
        return tools.prepare('file_write', { path, content: updated, version: args.version ?? versionOf(original) }, context).execute();
      }, [{ kind: 'file', value: path }]);
    }));
    const searchFields = { path: text, query: text, include: text, exclude: text };
    tools.register(tool('file_search', '递归搜索文本。details 返回工作区搜索、路径过滤和替换预览版本。',
      { ...searchFields, limit: number, details: boolean }, ['path', 'query'], (args, context) => {
      const root = tools.path(context, args.path);
      const query = string(args.query, '搜索内容');
      const limit = positive(args.limit, 200, '匹配数量');
      return tools.plan(context, true, () => {
        if (args.details === true) {
          const report = workspaceSearch(files, directory, root, query, args, limit, context.signal);
          return { ok: true, text: report.value.hits.map(hit => hit.path + ':' + hit.line + ' ' + hit.text).join('\n'), value: report.value };
        }
        const hits: { path: string; line: number; text: string }[] = [];
        const pending = [root];
        while (pending.length && hits.length < limit) {
          context.signal.throwIfAborted();
          const path = pending.pop()!;
          if (inside(directory, path)) continue;
          try {
            if (files.statSync(path).isDirectory()) {
              for (const entry of files.readdirSync(path, { withFileTypes: true })) {
                if (entry.isFile() || entry.isDirectory()) pending.push(join(path, entry.name));
              }
              continue;
            }
          const lines = readText(path, files.readFileSync(path)).text.split(/\r?\n/);
            for (const [index, line] of lines.entries()) {
              if (line.includes(query)) hits.push({ path, line: index + 1, text: line });
              if (hits.length >= limit) break;
            }
          } catch (error) {
            if (path === root) throw error;
          }
        }
        return { ok: true, text: hits.map(hit => hit.path + ':' + hit.line + ' ' + hit.text).join('\n'), value: hits };
      });
    }, true));
    tools.register(tool('file_replace_all', '在搜索范围内替换全部匹配。需提供详细搜索结果的 version 以校验预览。',
      { ...searchFields, replacement: text, version: text }, ['path', 'query', 'replacement', 'version'], (args, context) => {
        const root = tools.path(context, args.path);
        const query = string(args.query, '搜索内容');
        const version = string(args.version, '搜索结果版本');
        if (typeof args.replacement !== 'string') throw new Error('替换文本无效');
        const replacement = args.replacement;
      const kind = files.statSync(root).isDirectory() ? 'directory' : 'file';
        return tools.plan(context, false, () => {
          const preview = workspaceSearch(files, directory, root, query, args, 0, context.signal);
          if (preview.value.version !== version) throw new Error('搜索结果已变化，请重新搜索后替换');
          const value = workspaceReplace(files, root, query, replacement, preview, context.signal);
          return { ok: true, text: '已在 ' + value.paths.length + ' 个文件中替换 ' + value.count + ' 处', value };
      }, [{ kind, value: root }]);
      }));
    tools.register(tool('file_mkdir', '在指定位置新建目录。', { path: text }, ['path'], (args, context) => {
      const path = tools.path(context, args.path);
      return tools.plan(context, false, () => { files.mkdirSync(path); return { ok: true, text: path } }, [{ kind: 'directory', value: path }]);
    }));
    tools.register(tool('file_move', '移动或重命名文件或目录，保留已有目标。', { path: text, to: text }, ['path', 'to'], (args, context) => {
      const from = tools.path(context, args.path);
      const to = tools.path(context, args.to);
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
        return { ok: true, text: to, value: { from, to } };
      }, [{ kind, value: from }, { kind, value: to }]);
    }));
    tools.register(tool('file_delete', '删除指定文件或空目录，recursive 为 true 时删除整个目录。', {
      path: text, recursive: boolean,
    }, ['path'], (args, context) => {
      const path = tools.path(context, args.path);
      const kind = files.statSync(path).isDirectory() ? 'directory' : 'file';
      return tools.plan(context, false, () => {
        files.rmSync(path, { recursive: args.recursive === true });
        return { ok: true, text: path };
      }, [{ kind, value: path }]);
    }));
    tools.register(tool('file_attach', '将文件保存为可发送或查看的资源引用。', { path: text }, ['path'], (args, context) => {
      const path = tools.path(context, args.path);
      return tools.plan(context, true, () => {
        const asset = resources.addPath(path, tools.scope(context));
        return { ok: true, text: asset.name, resources: [asset.id], value: { id: asset.id, mime: asset.mime } };
      });
    }, true));
  }
}

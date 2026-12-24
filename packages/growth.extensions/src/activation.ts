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
import { resolve } from 'node:path';
import { inside, tool } from '@mokrew/contracts/tool';
import { string } from '@mokrew/contracts/schema';
import type { ExtensionContext } from '@mokrew/growth/module';
import type { Extensions } from './extensions.js';

export function activationTools(owner: Extensions, { store, catalogue }: ExtensionContext) {
  const status = (id: string) => {
    const selected = catalogue.selected(id);
    const live = catalogue.live.get(id);
    const describe = (pack: typeof live) => pack && { version: pack.version, evidence: pack.evidence };
    return { id, selected: describe(selected), live: describe(live), restart: selected !== live,
      tools: live?.declaration.tools, views: live?.declaration.views, errors: catalogue.errors };
  };
  return [
    tool('growth_status', '按 Growth ID 核对已选择和实际加载的版本、工具、界面及启动错误。',
      { id: { type: 'string' } }, ['id'], args => ({
        canRetry: true,
        execute() {
          const value = status(string(args.id, 'Growth ID'));
          return { ok: true, text: JSON.stringify(value), value };
        },
      }), true),
    tool('growth_apply', '开发或更新完成后，核对并经用户单次授权安装工作区内的 Growth。自动启用，等待重启时由原会话恢复。请单独调用，随后验证。',
      { path: { type: 'string', description: '当前工作区内包含 growth.json 的目录' } }, ['path'], async (args, context) => {
        const { workspaceId } = context.session;
        const workspace = store.read().workspaces.find(item => item.id === workspaceId);
        if (!workspace?.path || !context.callId) throw new Error('请在关联本地目录的工作区会话中安装扩展');
        const root = owner.files.realpathSync(workspace.path);
        const path = owner.files.realpathSync(resolve(root, string(args.path, 'Growth 目录')));
        if (!inside(root, path) || inside(store.directory, path) || !owner.files.statSync(path).isDirectory()) {
          throw new Error('请选择当前工作区内的 Growth 目录');
        }
        const revision = catalogue.revision;
        const pack = await owner.inspect({ path }, context.signal);
        const { id, evidence, conflict } = pack;
        if (catalogue.protected(id)) throw new Error('不能替换引导组件 ' + id);
        const trust = pack.isolation === 'local';
        const grant = !trust && pack.environment.length > 0;
        const label = [
          id + ' · ' + pack.version, path, 'SHA-256 ' + evidence,
          conflict && conflict !== evidence && '替换 / Replace ' + conflict,
          trust ? '授信宿主代码，可访问本机文件、网络及账户数据 / Host code with full local access'
            : '独立进程 / Isolated process',
          grant && JSON.stringify({ environment: pack.environment, permissions: pack.permissions }),
          '安装、启用并监测此目录的后续更新 / Install, enable and watch for updates',
        ].filter(Boolean).join('\n');
        return {
          canRetry: false, confirmOnce: true,
          approvalTargets: [{ kind: 'operation', value: JSON.stringify([path, id, evidence, conflict]), label }],
          async execute() {
            await owner.manage('install', { path, evidence, replace: conflict, trust, grant, follow: true, revision }, context.signal);
            const value = status(id);
            if (value.selected?.evidence !== evidence) throw new Error('Growth 选择已变化，请重新核对');
            return { ok: true, value, text: JSON.stringify(value),
              summary: value.restart ? { growthRestart: id, evidence } : undefined };
          },
        };
      }),
  ];
}

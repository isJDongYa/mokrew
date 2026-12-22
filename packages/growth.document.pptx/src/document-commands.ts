import { PPTX_COMMAND_CATALOG } from './engine/pptxRuntime/presentation/commandProtocol.js';

const groups = new Map<string, { kind: string }[]>();
for (const { scope, kind } of PPTX_COMMAND_CATALOG) {
  const commands = groups.get(scope) ?? [];
  commands.push({ kind });
  groups.set(scope, commands);
}

export const commands = {
  intro: '按对象查找命令。先从 capabilities 或 plan 获取适用的目标与参数，再用 dryRun 预检。签名移除必须获得明确授权。',
  groups: [...groups].map(([name, items]) => ({ name, items })),
};

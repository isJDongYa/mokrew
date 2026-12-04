import { declarationCheck, digest } from '@mokrew/trait';
import type { Declaration } from '@mokrew/trait';

type Exports = string | Readonly<Record<string, string | { default?: string }>>;
export type PackageIdentity = { name: string; version: string; exports?: Exports; dependencies?: Record<string, string> };

export function componentDeclaration(metadata: PackageIdentity, declaration: Declaration): Declaration {
  const exported = typeof metadata.exports === 'string' ? metadata.exports : metadata.exports?.['.'];
  const entry = typeof exported === 'string' ? exported : exported?.default;
  if (!metadata.name || metadata.version !== declaration.version || entry !== declaration.entry
    || !/^\.\/[a-z\d_.-]+(?:\/[a-z\d_.-]+)*\.m?js$/iu.test(declaration.entry)
    || declaration.entry.split('/').slice(1).some(part => part === '.' || part === '..')) {
    throw new Error('组件包身份、版本或公开入口与声明不符 ' + declaration.id);
  }
  declarationCheck(declaration);
  for (const list of [declaration.dependencies, declaration.optionalDependencies]) {
    if (!Array.isArray(list) || list.some(id => typeof id !== 'string' || !/^[a-z][a-z\d.-]+$/u.test(id))
      || new Set(list).size !== list.length) throw new Error('组件包依赖声明无效 ' + declaration.id);
  }
  return declaration;
}

export function packageEvidence(files: Iterable<readonly [string, string]>): string {
  return digest([...files].sort(([first], [second]) => first.localeCompare(second)));
}

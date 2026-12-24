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
const languages: Record<string, [string, string]> = {
  ts: ['typescript', 'TypeScript'], tsx: ['typescript', 'TypeScript JSX'], js: ['javascript', 'JavaScript'],
  jsx: ['javascript', 'JavaScript JSX'], mjs: ['javascript', 'JavaScript'], cjs: ['javascript', 'JavaScript'],
  py: ['python', 'Python'], rs: ['rust', 'Rust'], json: ['json', 'JSON'], jsonc: ['json', 'JSON with Comments'],
  md: ['markdown', 'Markdown'], markdown: ['markdown', 'Markdown'], html: ['html', 'HTML'], css: ['css', 'CSS'],
  scss: ['scss', 'SCSS'], sh: ['shell', 'Shell'], bash: ['shell', 'Shell'], yaml: ['yaml', 'YAML'], yml: ['yaml', 'YAML'],
  toml: ['ini', 'TOML'], ini: ['ini', 'INI'], go: ['go', 'Go'], java: ['java', 'Java'], xml: ['xml', 'XML'], svg: ['xml', 'SVG'],
  sql: ['sql', 'SQL'], swift: ['swift', 'Swift'], c: ['c', 'C'], cpp: ['cpp', 'C++'],
};

export function languageForExtension(extension: string): [string, string] | undefined {
  return Object.hasOwn(languages, extension) ? languages[extension] : undefined;
}

export function codeLanguageName(language: string): string {
  if (language === 'mermaid') return 'Mermaid';
  const entry = languageForExtension(language) ?? Object.values(languages).find(([id]) => id === language);
  return entry?.[1] ?? language;
}

export type PrintablePage = { node: HTMLElement; width: number; height: number };
export type Caption = readonly [chinese: string, english: string];

export const officeLabel = (app: { readonly language: string }, caption: Caption): string => caption[app.language.startsWith('zh') ? 0 : 1];

export const officePoints = (value: unknown): string => typeof value === 'number' && Number.isFinite(value) ? value + 'pt' : '';

export function officeLinkTarget(value: string): string | undefined {
  try {
    const url = new URL(value);
    if (['http:', 'https:', 'mailto:'].includes(url.protocol)) return url.href;
  } catch { /* Only absolute links can be opened. */ }
}

export function decodeBase64(base64: string): Uint8Array<ArrayBuffer> {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; ++i) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

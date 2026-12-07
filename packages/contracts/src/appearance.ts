import { obj } from './json-values.js';

export interface Appearance {
  theme: 'dark' | 'light';
  language: string;
  conversationSize: number;
}

export const defaultAppearance: Appearance = { theme: 'dark', language: 'zh-CN', conversationSize: 13 };

export function readAppearance(settings: unknown, fallback = defaultAppearance): Appearance {
  const values = obj(obj(obj(settings).runtime).appearance);
  return {
    theme: values.theme === 'dark' || values.theme === 'light' ? values.theme : fallback.theme,
    language: typeof values.language === 'string' ? values.language : fallback.language,
    conversationSize: typeof values.conversationSize === 'number' ? values.conversationSize : fallback.conversationSize,
  };
}

export function appearancePatch(value: unknown): Partial<Appearance> {
  const patch = obj(value);
  if (!value || Array.isArray(value) || typeof value !== 'object') throw new Error('界面设置无效');
  const { theme, language, conversationSize } = patch;
  if (theme !== undefined && theme !== 'dark' && theme !== 'light') throw new Error('主题无效');
  if (language !== undefined && (typeof language !== 'string' || !/^[a-z]{2,8}(?:-[a-z0-9]{1,8})*$/i.test(language))) throw new Error('语言无效');
  if (conversationSize !== undefined && (typeof conversationSize !== 'number' || !Number.isInteger(conversationSize)
    || conversationSize < 12 || conversationSize > 20)) throw new Error('会话字号无效');
  return { ...(theme === undefined ? {} : { theme }), ...(language === undefined ? {} : { language }),
    ...(conversationSize === undefined ? {} : { conversationSize }) };
}

declare module 'opencc-js' {
  type LocaleCode = 'cn' | 't' | 'tw' | 'twp' | 'hk' | 'jp';
  type Conversion = { from: LocaleCode; to: LocaleCode };
  type Dictionary = string | readonly (readonly string[])[];
  export function Converter(options: Conversion): (text: string) => string;
  export const Locale: {
    from: { cn: Dictionary[]; twp: Dictionary[] };
    to: { cn: Dictionary[]; twp: Dictionary[] };
  };
}

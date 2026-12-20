type FieldToken = { value: string; quoted: boolean };
const valueSwitches = new Set(['*', '@', '#']);

export function wordFieldTokens(source: string): FieldToken[] | undefined {
  const tokens: FieldToken[] = [];
  const matcher = /\s*("(?:\\[\s\S]|[^"\\])*"|[^\s"]+)/gyu;
  const input = source.trim();
  while (matcher.lastIndex < input.length) {
    const match = matcher.exec(input);
    if (!match) return undefined;
    const value = match[1]!;
    const quoted = value.startsWith('"');
    tokens.push({ value: quoted ? value.slice(1, -1).replace(/\\(["\\])/gu, '$1') : value, quoted });
  }
  return tokens;
}

export function wordFieldSwitchName(token?: FieldToken): string | undefined {
  return token && !token.quoted && /^\\[a-z*#@!]$/iu.test(token.value) ? token.value.slice(1).toLowerCase() : undefined;
}

export function parseWordFieldInstruction(
  source: string, switchesWithValues: readonly string[] = [], switchesWithOptionalValues: readonly string[] = [],
) {
  const tokens = wordFieldTokens(source);
  if (!tokens?.length || tokens[0]?.quoted) return undefined;
  const command = tokens[0]!.value.toUpperCase();
  const args: string[] = [];
  const switches = new Map<string, Array<string | true>>();
  const orderedSwitches: Array<{ key: string; value: string | true }> = [];
  for (let index = 1; index < tokens.length; index++) {
    const token = tokens[index]!;
    const key = wordFieldSwitchName(token);
    if (key) {
      let value: string | true = true;
      const required = valueSwitches.has(key) || switchesWithValues.includes(key);
      if (required || switchesWithOptionalValues.includes(key)) {
        const next = tokens[index + 1];
        if (next && !wordFieldSwitchName(next)) {
          value = next.value;
          index++;
        } else if (required) return undefined;
      }
      const previous = switches.get(key);
      if (previous) previous.push(value);
      else switches.set(key, [value]);
      orderedSwitches.push({ key, value });
    } else args.push(token.value);
  }
  return { command, args, switches, orderedSwitches };
}

export function hyperlinkFieldMetadata(source: string) {
  const field = parseWordFieldInstruction(source, ['l', 'o', 't']);
  if (field?.command === 'GOTOBUTTON' || field && ['REF', 'PAGEREF', 'NOTEREF'].includes(field.command) && field.switches.has('h')) return field.args[0] ? {href:'#' + field.args[0]} : undefined;
  if (field?.command !== 'HYPERLINK') return undefined;
  const anchor = field.switches.get('l')?.at(-1);
  const address = field.args[0];
  const href = typeof anchor === 'string' ? (address?.split('#',1)[0] ?? '') + '#' + anchor : address;
  const tip = field.switches.get('o')?.at(-1);
  return href ? {href,...(typeof tip === 'string' ? {linkTip:tip} : {})} : undefined;
}

export function hyperlinkFieldTarget(source: string): string | undefined {
  return hyperlinkFieldMetadata(source)?.href;
}

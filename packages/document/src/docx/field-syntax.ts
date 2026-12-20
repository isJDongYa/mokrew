type FieldToken = { value: string; quoted: boolean; start: number; end: number };
const valueSwitches = new Set(['*', '@', '#']);

export function wordFieldTokens(source: string): FieldToken[] | undefined {
  const tokens: FieldToken[] = [];
  const matcher = /\s*("(?:\\[\s\S]|[^"\\])*"|[^\s"]+)/gyu;
  const input = source.trimEnd();
  while (matcher.lastIndex < input.length) {
    const match = matcher.exec(input);
    if (!match) return undefined;
    const value = match[1]!;
    const quoted = value.startsWith('"');
    const start=matcher.lastIndex-value.length+(quoted?1:0), end=matcher.lastIndex-(quoted?1:0);
    tokens.push({ start, end, value: quoted ? value.slice(1, -1).replace(/\\(["\\])/gu, '$1') : value, quoted });
  }
  return tokens;
}

export function wordFieldSwitchName(token?: FieldToken): string | undefined {
  return token && !token.quoted && /^\\[a-z*#@!]$/iu.test(token.value) ? token.value.slice(1).toLowerCase() : undefined;
}

// A bookmark name occupies a specific operand. The same switch can mean a
// range in XE and a numeric restart in SEQ, or be plain text inside a quote.
export function wordFieldBookmark(source:string) {
  const tokens=wordFieldTokens(source);
  const head=tokens?.[0];
  if (!tokens || !head || head.quoted) return;
  const command=head.value.toUpperCase();
  let target:FieldToken|undefined;
  if (['REF','PAGEREF','NOTEREF','GOTOBUTTON'].includes(command)) target=tokens[1];
  else {
    const key=command==='XE'||command==='TA'?'r':['TOC','TOA','INDEX'].includes(command)?'b':
      command==='HYPERLINK'?'l':undefined;
    if (!key) return;
    if (command==='HYPERLINK' && parseWordFieldInstruction(source,['l','o','t'])?.args[0]) return;
    const at=tokens.findIndex(item=>wordFieldSwitchName(item)===key);
    if (at<1) return;
    target=tokens[at+1];
  }
  if (!target || !/^[\p{L}_][\p{L}\p{N}_]*$/u.test(target.value)) return;
  return {name:target.value,start:target.start,end:target.end};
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

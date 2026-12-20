// Preserve the spelling, quotation and switches of the original instruction.
// The editor replaces the argument only, never a label or a URL containing it.
export function wordFieldTarget(instruction: unknown) {
  if (typeof instruction !== 'string') return;
  const tokens = instruction.matchAll(/"(?:\\.|[^"\\])*"|[^\s"]+/gu);
  const first = tokens.next().value;
  if (!first || first[0].startsWith('"')) return;
  const command = first[0].toUpperCase();
  const variable = command === 'ASK' || command === 'SET';
  if (command === 'HYPERLINK' || command === 'TOC' || command === 'INDEX' || command === 'TOA') {
    const flag = command === 'HYPERLINK' ? '\\l' : '\\b';
    let found = false;
    for (const token of tokens) {
      if (token[0].toLowerCase() === flag) { found = true; break }
    }
    if (!found) return;
  } else if (!variable && !['REF', 'PAGEREF', 'NOTEREF', 'GOTOBUTTON'].includes(command)) return;
  const arg = tokens.next().value;
  if (!arg) return;
  const quoted = arg[0].startsWith('"');
  const name = quoted ? arg[0].slice(1, -1) : arg[0].split('\\', 1)[0]!;
  if (!name) return;
  const start = arg.index + Number(quoted);
  return { command, variable, name, start, end: start + name.length };
}

export function targetsBookmark(instruction: unknown, name: string) {
  const target = wordFieldTarget(instruction);
  return !!target && !target.variable && target.name.toLowerCase() === name.toLowerCase();
}

export function replaceBookmarkTarget(instruction: string, resolve: (name: string) => string | undefined) {
  const target = wordFieldTarget(instruction);
  if (!target || target.variable) return instruction;
  const next = resolve(target.name);
  return next ? instruction.slice(0, target.start) + next + instruction.slice(target.end) : instruction;
}

// Run any existing PPTX suite with node --import ./scripts/pptx-ast-guard.mjs.
// This guard lives in the test process. It never alters the installed build.
import { registerHooks } from 'node:module';
import { appendFileSync } from 'node:fs';

let working;
const observed = new Set();
const preflight = new Set();
const violations = new Set();
const exportsSeen = new Set();
const forbidden = new Set(['pptxClipboardParts', 'compilePptxSlideFragment', 'materializePptxPresentationAst', 'compilePptxArchive', 'applyPptxCommand', 'parsePptxPresentationAst']);
globalThis.__mokrewPptxEditGuard = {
  run(transaction, args) {
    const [snapshot, command, options] = args;
    const commands = command?.kind === 'document.batch' && Array.isArray(command.commands) ? command.commands : [command];
    const previous = working;
    working = { source: snapshot.sourceEntries, donor: commands.some(item => item?.kind === 'presentation.importSlides') };
    try {
      const result = transaction(...args);
      const destination = options?.dryRun ? preflight : observed;
      for (const nested of [command, ...commands]) destination.add(nested.kind);
      return result;
    } finally { working = previous; }
  },
  inspect(name, source) {
    if (!working) return;
    if (name === 'parsePptxPresentationAst' && working.donor && source !== working.source) return;
    violations.add(name);
    throw new Error('PPTX Editor invoked ' + name);
  },
};
registerHooks({
  load(url, context, next) {
    const result = next(url, context);
    if (!url.includes('/pptxRuntime/') || !result.source) return result;
    const source = Buffer.from(result.source).toString().replace(/export function (\w+)\([^\n]*\) \{/gu, (signature, name) => {
      if (name === 'applyPptxTransaction') {
        exportsSeen.add(name);
        return 'export function applyPptxTransaction(...args) { return globalThis.__mokrewPptxEditGuard.run(guardedTransaction, args); }\n'
          + signature.replace('export function applyPptxTransaction', 'function guardedTransaction');
      }
      if (!forbidden.has(name)) return signature;
      exportsSeen.add(name);
      return signature + 'globalThis.__mokrewPptxEditGuard.inspect("' + name + '", arguments[0]);';
    });
    return { ...result, source };
  },
});
process.on('exit', () => {
  if (observed.size || preflight.size) {
    for (const name of forbidden) if (name !== 'applyPptxCommand' && !exportsSeen.has(name)) violations.add('missing probe ' + name);
    if (process.env.MOKREW_PPTX_GUARD_REPORT) appendFileSync(process.env.MOKREW_PPTX_GUARD_REPORT,
      JSON.stringify({ script: process.argv[1], commands: [...observed].sort(), preflight: [...preflight].sort() }) + '\n');
  }
  if (violations.size) {
    console.error('PPTX Editor boundary violations', [...violations]);
    process.exitCode = 1;
  }
});

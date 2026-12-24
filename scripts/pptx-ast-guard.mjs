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
// Run any existing PPTX suite with node --import ./scripts/pptx-ast-guard.mjs.
// This guard lives in the test process. It never alters the installed build.
import { registerHooks, syncBuiltinESMExports } from 'node:module';
import fs, { appendFileSync } from 'node:fs';
import promises from 'node:fs/promises';

let working;
const observed = new Set();
const preflight = new Set();
const violations = new Set();
const exportsSeen = new Set();
const traces = [];
// Keep names and dependency categories only. No body text, property values,
// embedded bytes, IDs or clipboard payloads belong in coverage records.
function trace(command, result, handlers) {
  const markers = new Set();
  for (const change of result.structuralChanges ?? []) {
    const field = command.kind === 'presentation.setCustomProperty' ? 'customProperty'
      : change.field ?? change.property ?? change.collection;
    markers.add([change.kind, typeof field === 'string' && /^[A-Za-z][A-Za-z0-9_-]*$/u.test(field) ? field : undefined]
      .filter(Boolean).join('.'));
  }
  const targets = (result.changedNodeIds ?? []).map(id => /^pptx:([a-zA-Z-]+)/u.exec(id)?.[1] ?? 'node');
  const parts = (result.changedParts ?? []).map(path => path.startsWith('ppt/') ? path.split('/').slice(0, 2).join('/') : path.split('/')[0]);
  return {
    kind: command.kind, handlers: [...new Set(handlers)], inputs: Object.keys(command).filter(key => key !== 'kind').sort(),
    changed: !!result.changed, nodes: [...new Set(targets)], fields: [...markers], parts: [...new Set(parts)],
    inverse: result.inverse?.kind,
  };
}

const phases = { transactions: 0, batches: 0, changed: 0, unchanged: 0, rejected: 0, dryRuns: 0, donorParses: 0 };
const forbidden = new Set(['writeArchiveText', 'writeOoxmlArchive', 'writeOoxmlArchiveReusingParts', 'pptxClipboardParts', 'selectedPptxSlideParts', 'compilePptxSlideFragment', 'materializePptxPresentationAst', 'compilePptxArchive', 'applyPptxCommand', 'parsePptxPresentationAst']);
globalThis.__mokrewPptxEditGuard = {
  enter(command) {
    working.handlers = [];
    working.command = command;
  },
  handler(command, result, source) {
    if (working && working.command === command && result?.ast) working.handlers.push(source);
    return result;
  },
  record(result) {
    working.steps.push(trace(working.command, result, working.handlers));
  },
  run(transaction, args) {
    const [snapshot, command, options] = args;
    phases.transactions++;
    if (command?.kind === 'document.batch') phases.batches++;
    if (options?.dryRun) phases.dryRuns++;
    const commands = command?.kind === 'document.batch' && Array.isArray(command.commands) ? command.commands : [command];
    const previous = working;
    working = { steps: [], source: snapshot.sourceEntries, donor: commands.some(item => item?.kind === 'presentation.importSlides') };
    try {
      const result = transaction(...args);
      if (result.result.changed) phases.changed++;
      else phases.unchanged++;
      if (!options?.dryRun) {
        traces.push(...working.steps);
        if (command.kind === 'document.batch') traces.push(trace(command, result.result, ['editor/transaction.ts#applyPptxTransaction']));
      }
      const destination = options?.dryRun ? preflight : observed;
      for (const nested of [command, ...commands]) destination.add(nested.kind);
      return result;
    } catch (error) {
      phases.rejected++;
      throw error;
    } finally { working = previous; }
  },
  inspect(name, source) {
    if (!working) return;
    if (name === 'parsePptxPresentationAst' && working.donor && source !== working.source) {
      phases.donorParses++;
      return;
    }
    violations.add(name);
    throw new Error('PPTX Editor invoked ' + name);
  },
};
// In a test worker the synchronous Editor call must never reach disk writes.
// Cover CJS, ESM, callbacks and promises. Files used by fixtures and explicit
// saves stay available before/after the transaction.
for (const target of [fs, promises]) {
  for (const name of ['writeFile','appendFile','write','writev','truncate','ftruncate','rename','copyFile','cp',
    'symlink','link','unlink','rm','rmdir','mkdir','createWriteStream','open'].flatMap(op => [op, op + 'Sync'])) {
    const invoke = target[name];
    if (typeof invoke !== 'function') continue;
    target[name] = function (...args) {
      if (working) {
        const flags = args[1] ?? 'r';
        const reading = name.startsWith('open') && (typeof flags === 'string' ? ['r', 'rs', 'sr'].includes(flags)
          : !(flags & (fs.constants.O_WRONLY | fs.constants.O_RDWR | fs.constants.O_CREAT | fs.constants.O_TRUNC | fs.constants.O_APPEND)));
        if (!reading) globalThis.__mokrewPptxEditGuard.inspect('fs.' + name);
      }
      return Reflect.apply(invoke, this, args);
    };
  }
}
syncBuiltinESMExports();

registerHooks({
  load(url, context, next) {
    const result = next(url, context);
    if ((!url.includes('/pptxRuntime/') && !url.endsWith('/opc/opc/package.js')) || !result.source) return result;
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
    if (!/\/pptxRuntime\/(?:ast|editor)\//u.test(url)) return { ...result, source };
    // Instrument the emitted code only. Record handlers that returned an AST
    // for this exact input. Discard failed batches and preflight-only routes.
    const file = url.split('/pptxRuntime/').at(-1).replace(/\.js$/u, '.ts');
    const instrumented = source.replace(/^(export )?function (\w+)\(([^()\n]*)\) \{/gmu, (signature, prefix, name, parameters) => {
      if (name === 'guardedTransaction' || name === 'applyPptxTransaction') return signature;
      const index = parameters.split(',').findIndex(p => p.trim() === 'command');
      if (index < 0) return signature;
      const label = JSON.stringify(file + '#' + name);
      return (prefix ?? '') + 'function ' + name + '(...args) { return globalThis.__mokrewPptxEditGuard.handler(args['
        + index + '], traced_' + name + '(...args), ' + label + '); }\nfunction traced_' + name + '(' + parameters + ') {';
    });
    if (file !== 'editor/transaction.ts') return { ...result, source: instrumented };
    // Observe only the outer command. Keep every emitted option, including
    // the affected-slide flag, and fail here if the call site changes.
    const resolve = 'resolveCellKeys(working.ast, nested)';
    const calls = instrumented.split('\n').map(line => line.trim())
      .filter(line => line.startsWith('const next = applyOne(working, ' + resolve + ', ') && line.endsWith(');'));
    if (calls.length !== 1) throw new Error('Expected one PPTX transaction step probe, got ' + calls.length);
    const call = calls[0];
    return { ...result, source: instrumented.replace(call, () =>
      'const stepCommand = ' + resolve + '; globalThis.__mokrewPptxEditGuard.enter(stepCommand); '
      + call.replace(resolve, 'stepCommand') + ' globalThis.__mokrewPptxEditGuard.record(next.result);') };
  },
});
process.on('exit', () => {
  if (observed.size || preflight.size) {
    for (const name of forbidden) if (name !== 'applyPptxCommand' && !exportsSeen.has(name)) violations.add('missing probe ' + name);
    if (process.env.MOKREW_PPTX_GUARD_REPORT) appendFileSync(process.env.MOKREW_PPTX_GUARD_REPORT,
      JSON.stringify({ script: process.argv[1], commands: [...observed].sort(), preflight: [...preflight].sort(), phases, traces, violations: [...violations] }) + '\n');
  }
  if (violations.size) {
    console.error('PPTX Editor boundary violations', [...violations]);
    process.exitCode = 1;
  }
});

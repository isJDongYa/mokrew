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
// Usage: set MOKREW_DOCX_TRACE_DIR and preload with node --import ./scripts/docx-command-trace.mjs.
import { AsyncLocalStorage } from 'node:async_hooks';
import { channel } from 'node:diagnostics_channel';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { registerHooks } from 'node:module';
import { threadId } from 'node:worker_threads';

const folder = process.env.MOKREW_DOCX_TRACE_DIR;
if (folder) {
  const commands = Object.create(null);
  const reads = Object.create(null);
  // Preserve the origin of a queued callback after its synchronous caller returns.
  const context = new AsyncLocalStorage();
  const totals = Object.create(null);
  const native = Object.create(null);
  const stack = [];
  let external = 0;
  let child = 0;
  const violations = [];
  const instrumented = new Set();
  const names = [];
  // Check the actual OPC boundary as well as the engine counters. In particular,
  // raw XML/ZIP imports must not silently evade a higher-level diagnostic span.
  globalThis[Symbol.for('mokrew.docx.opc-probe')] = operation => {
    const span = context.getStore();
    if (!span) return;
    const input = operation === 'parseOoxmlXml' || operation === 'readOoxmlArchive';
    const { row } = span;
    const category = input && (external || child) ? (external ? 'donor' : 'resource') : 'target';
    count(row, category + '-' + operation);
    if (category !== 'target') return;
    const error = new Error('DOCX AST boundary: ' + span.name + ' called ' + operation);
    violations.push(error.stack);
    if (process.env.MOKREW_DOCX_VERIFY_AST === '1') throw error;
  };
  registerHooks({load(url, context, next) {
    const result = next(url,context);
    if (!/\/(?:@mokrew\/document|packages\/document)\/dist\/opc\/(?:ooxml\/xmlAst|opc\/package)\.js$/u.test(url)) return result;
    const source = Buffer.from(result.source).toString().replace(
      /export function (parseOoxmlXml|serializeOoxmlXml|writeOoxmlArchive|readOoxmlArchive|writeOoxmlArchiveFromParts|writeOoxmlArchiveReusingParts)\([^\n]+\) \{/gu,
      (declaration,name) => {
        instrumented.add(name);
        return declaration + " globalThis[Symbol.for('mokrew.docx.opc-probe')]('" + name + "'); ";
      });
    return {...result,source};
  }});
  function count(row, name) { row[name] = (row[name] ?? 0) + 1 }
  channel('mokrew.docx.engine').subscribe(({ stage, detail }) => {
    count(totals, stage);
    if (stage === 'external-source-start') { ++external; return }
    if (stage === 'external-source-end') { --external; return }
    if (stage === 'native-operation') {
      const callers = native[detail] ??= Object.create(null);
      count(callers,names.at(-1) ?? 'derived');
      return;
    }
    if (stage === 'resource-input-start') { ++child; return }
    if (stage === 'resource-input-end') { --child; return }
    if (stage === 'command-start' || stage === 'read-start') {
      const table = stage === 'read-start' ? reads : commands;
      const name = stage === 'read-start' ? 'read.' + detail : detail;
      const row = table[detail] ??= Object.create(null);
      count(row, 'calls');
      const span = { name, row, previous:context.getStore() };
      stack.push(span);
      names.push(name);
      context.enterWith(span);
    } else if (stage === 'command-end' || stage === 'read-end') {
      const span = stack.pop();
      const expected = stage === 'read-end' ? 'read.' + detail : detail;
      if (names.pop() !== expected || !span) violations.push('Unbalanced DOCX trace at ' + expected);
      context.enterWith(span?.previous);
    } else if (stack.length) count(stack.at(-1).row, external ? 'linked-' + stage : stage);
  });
  process.on('exit', () => {
    if (!Object.keys(totals).length) return;
    mkdirSync(folder, { recursive:true });
    const unbalanced = stack.length !== 0 || external !== 0 || child !== 0;
    const missingProbe = (Object.keys(commands).length + Object.keys(reads).length) > 0 && instrumented.size !== 6;
    const report = {totals, commands, reads, native, instrumented:[...instrumented].sort(), unbalanced, missingProbe, violations};
    writeFileSync(join(folder, process.pid + '-' + threadId + '.json'), JSON.stringify(report, null, 2));
    if (process.env.MOKREW_DOCX_VERIFY_AST === '1' && (violations.length || unbalanced || missingProbe)) {
      console.error(violations[0] ?? 'DOCX incomplete trace: ' + JSON.stringify({unbalanced,missingProbe}));
      process.exitCode = 1;
    }
  });
}

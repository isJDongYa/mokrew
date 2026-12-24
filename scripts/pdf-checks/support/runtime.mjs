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
import { mkdirSync, writeFileSync } from 'node:fs';
import { basename, dirname, join } from 'node:path';
import { createHash } from 'node:crypto';
import { documentSamples, installed } from '../../document-check.mjs';
import { withAgentWorkspace, readToolResult } from '../../document-agent-fixture.mjs';

export const { fixtures, output: out, sample } = documentSamples('pdf', basename(process.argv[1], '.mjs'));
export const verifier = process.env.MOKREW_PDF_VERIFY_PYTHON ?? 'python3';
export const engine = path => installed('growth.document.pdf/dist/engine/pdfRuntime/' + path + '.js');
export const { parsePdfDocumentAst: parse, compilePdfDocumentAst: compile } = await engine('document/pdfDocumentAst');
export const { readPdfAgentAst: read } = await engine('document/pdfAgentAst');
export const sha = data => createHash('sha256').update(data).digest('hex');
export const save = (name, value) => writeFileSync(join(out, name + '.json'), JSON.stringify(value, null, 2));

export function setup(check) {
  return withAgentWorkspace(out, async (project, runtime) => {
    const { id: workspace } = await runtime.dispatch('workspace.add', { path:project, name:'PDF' });
    const send = (action, args) => runtime.dispatch(action, { workspace, ...args });
    const open = async (name, bytes = sample(name)) => {
      const path = join(project, name);
      mkdirSync(dirname(path), { recursive: true });
      writeFileSync(path, bytes);
      const { id } = await send('document.open', { path, editor:true });
      await send('document.mode', { id, edit:true });
      return { id, path };
    };
    const tool = (name, input) => readToolResult(runtime, workspace, name, input);
    const query = async (id, scope, options = {}) =>
      (await tool('document_read', { id, pdf:{ scope, ...options } })).content;
    return check({ root:dirname(project), project, runtime, workspace, send, open, tool, query });
  });
}

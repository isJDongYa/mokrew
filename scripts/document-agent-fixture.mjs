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
import { mkdirSync, mkdtempSync, realpathSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from './document-check.mjs';

const { RunningTree } = await installed('tree/dist/startup.js');

export function createAgentWorkspace(output, retainedProject) {
  const base = realpathSync(mkdtempSync(join(output, 'run-')));
  const project = retainedProject ?? join(base, 'Project');
  const runtime = join(base, 'runtime');
  const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  let tree;
  const restart = async () => {
    await tree?.close();
    tree = new RunningTree(runtime);
    return tree;
  };
  const close = async () => {
    try {
      await tree?.close();
    } finally {
      if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
      else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
      rmSync(base, { recursive: true, force: true });
    }
  };
  mkdirSync(project, { recursive: true });
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(base, 'Home');
  return { project, restart, close };
}

export async function withAgentWorkspace(output, check) {
  const fixture = createAgentWorkspace(output);
  try {
    await check(fixture.project, await fixture.restart(), fixture.restart);
  } finally {
    await fixture.close();
  }
}

// Use the public dispatcher for both the workspace and its document actions.
// Restarting the same data directory must recover that workspace's identity.
export async function withDocumentWorkspace(output, name, check) {
  await withAgentWorkspace(output, async (project, runtime, restart) => {
    const { id } = await runtime.dispatch('workspace.add', { path:project, name });
    const call = (action, args) => runtime.dispatch(action, { workspace:id, homeWorkspace:id, ...args });
    await check(project, call, async () => { runtime = await restart() });
  });
}

export async function invokeDocumentTool(runtime, workspace, name, input, session) {
  const reply = await runtime.dispatch('tool.invoke', { workspace, name, input, ...(session === undefined ? {} : {session}) });
  return expandToolReply(runtime, reply);
}

// Keep the actual turn, document references and session permissions when
// exercising a tool as part of an Agent call.
export async function invokeInTurn(runtime, context, name, input) {
  const plan = await runtime.tools.prepare(name, input, context);
  return expandToolReply(runtime, await plan.execute());
}

function expandToolReply(runtime, reply) {
  if (reply.detailResource) reply = JSON.parse(runtime.resources.bytes(reply.detailResource).toString('utf8'));
  if (!reply.ok) throw new Error(reply.text);
  return reply;
}

// Compare the serialized response received by the Agent. Optional keys whose
// value is undefined disappear at this boundary even for in-process calls.
export async function readToolResult(runtime, workspace, name, input) {
  const reply = await invokeDocumentTool(runtime, workspace, name, input);
  return JSON.parse(reply.text);
}

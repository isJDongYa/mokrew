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
import { choice, either, finite, flag, isObject, list, nullable, optional, reader, shape, strings, text, valuesOf } from '@mokrew/contracts/response-checks';
import { isAccountStatus, isApprovalRule, isModelSelection, isProvider, isSession, isWorkspace } from '@mokrew/contracts/action-results';
import { isJsonValue, isToolResult } from '@mokrew/contracts/json-values';
import type { Snapshot } from './workbench-ui.js';

function isGrowthQuery(value: unknown): value is Extract<Snapshot['peers']['peers'][number]['capabilities'][number], `growth.${string}`> {
  return text(value) && value.startsWith('growth.');
}

function isTerminalId(value: unknown): value is Snapshot['terminals'][number]['id'] {
  return text(value) && /^(?:[^-]+-){4}[^-]+$/u.test(value);
}

const terminalApp = shape({id: text, name: text, placements: list(choice('tab', 'window', 'pane'))});

export const isResource = shape({
  size: optional(finite), mediaOrigin: optional(choice('generated', 'observation', 'reference')),
  duration: optional(finite), sourcePath: optional(text), id: text, name: text, mime: text, file: text,
  workspaceId: optional(text), sessionId: optional(text),
});

export const isTemplateSummary = shape({
  id: text, name: text, directoryName: text, purpose: text, category: text, tags: strings,
  source: optional(choice('user', 'bundled')),
  variants: optional(list(shape({name: text, path: text, language: optional(text), fallback: optional(flag)}))),
  entryVersion: optional(text),
});

export const isFileRevisions = shape({skills: finite, templates: finite, paths: valuesOf(finite)});

export const isBrowserPage = shape({
  id: text, title: text, url: text, backend: text, externalBrowser: optional(text), managed: flag,
  sessionId: optional(text), homeWorkspaceId: optional(text),
});

const isMcpServer = shape({
  id: text, title: optional(text), transport: choice('stdio', 'http', 'sse'),
  version: choice('auto', '2026-07-28', '2025-11-25', '2025-06-18', '2025-03-26', '2024-11-05'),
  url: optional(text), command: optional(text), args: optional(strings), cwd: optional(text),
  revision: text, enabled: flag, timeout: optional(finite), oauth: optional(flag),
  oauthClientId: optional(text), includeTools: optional(strings), excludeTools: optional(strings),
  readOnlyTools: optional(strings), headerNames: strings, envNames: strings, hasCredential: flag,
  status: choice('disconnected', 'connecting', 'failed', 'ready', 'disabled', 'approval-required', 'needs-authentication'),
  protocol: optional(text),
  capabilities: optional(shape({
    experimental: optional(valuesOf(valuesOf(isJsonValue))), logging: optional(valuesOf(isJsonValue)),
    completions: optional(valuesOf(isJsonValue)), prompts: optional(shape({listChanged: optional(flag)})),
    resources: optional(shape({subscribe: optional(flag), listChanged: optional(flag)})),
    tools: optional(shape({listChanged: optional(flag)})),
    tasks: optional(shape({
      list: optional(valuesOf(isJsonValue)), cancel: optional(valuesOf(isJsonValue)),
      requests: optional(shape({tools: optional(shape({call: optional(valuesOf(isJsonValue))}))})),
    })),
    extensions: optional(valuesOf(valuesOf(isJsonValue))),
  })),
  tools: finite, unavailableTools: list(shape({name: text, error: text})), error: optional(text),
});

const snapshotFields = {
  peers: shape({
    invitations: list(shape({
      id: text, tree: text, issuedTo: text,
      capabilities: list(either(choice('status', 'sessions'), isGrowthQuery)), expires: finite,
    })),
    peers: list(shape({
      id: text, tree: text, url: text,
      capabilities: list(either(choice('status', 'sessions'), isGrowthQuery)), expires: finite,
      key: optional(text),
    })),
  }),
  extensions: shape({
    revision: finite,
    restart: optional(shape({ key: text, ids: strings })),
    updates: optional(list(shape({ id: text, path: text, evidence: text, development: flag, update: optional(text), error: optional(text) }))),
    errors: strings,
    entries: list(shape({
      id: text, version: text, actions: optional(strings), evidence: text,
      views: list(shape({
        id: text, operation: text, label: text, module: optional(text), shortcut: optional(text),
        placement: optional(text), extensions: optional(strings),
        surface: optional(choice('panel', 'sidebar', 'bottom', 'editor', 'floating', 'window', 'message')),
      })),
    })),
  }),
  environment: shape({revision: finite, generation: finite}),
  diagnostics: shape({
    observedAt: finite, sequence: finite,
    notices: list(shape({
      sequence: finite, expiresAt: optional(finite),
      scope: shape({sessionId: text, turnId: optional(text), requestId: optional(text)}),
      level: choice('error', 'warning', 'info'), code: text, message: text,
      action: optional(choice('retry-generation', 'configure-model')),
      untilCleared: optional(choice(true)),
    })),
  }),
  account: optional(isAccountStatus),
  fileRevisions: isFileRevisions,
  available: shape({actions: strings, views: strings, tools: strings, homeDraftSlots: flag}),
  terminals: list(shape({
    host: text, attached: flag, show: optional(finite), title: optional(text), pid: finite, shell: text,
    active: flag, exit: optional(shape({code: nullable(finite), signal: nullable(either(text, finite))})),
    status: text, runId: optional(text), columns: finite, rows: finite, offset: finite,
    presentation: choice('background', 'external', 'dock', 'window'), connectionId: optional(text),
    applicationId: optional(text), windowId: optional(text), number: finite, workspaceId: optional(text),
    cwd: text, sessionId: optional(text), homeWorkspaceId: optional(text), id: isTerminalId,
  })),
  externalTerminal: shape({
    host: text, candidates: list(terminalApp),
    connection: optional(shape({id: text, application: terminalApp})),
    pending: optional(shape({
      id: text, application: terminalApp, source: choice('agent', 'user'), sessionId: optional(text),
      homeWorkspaceId: optional(text),
    })),
  }),
  mcpServers: list(isMcpServer),
  mcpInputs: list(shape({
    id: text, server: text, sessionId: text, callId: optional(text), kind: choice('form', 'url'),
    message: text, schema: optional(isObject), url: optional(text),
  })),
  browser: list(isBrowserPage),
  externalBrowsers: list(shape({
    id: text, name: text, settingsUrl: text, minimumVersion: finite, address: optional(text),
    status: choice('connected', 'disconnected', 'connecting'), available: flag, extension: flag,
  })),
  settings: isJsonValue,
  providers: list(isProvider),
  activeProviderId: optional(text),
  mediaModels: optional(shape({audio: optional(isModelSelection), image: optional(isModelSelection)})),
  defaultModel: optional(isModelSelection),
  resources: list(isResource),
  fileMoves: list(shape({revision: finite, from: text, to: text})),
  templates: list(isTemplateSummary),
  effects: list(shape({sessionId: text, turnId: text, callId: text, tool: text, input: isObject, result: optional(isToolResult)})),
  approvals: list(isApprovalRule),
  resumedGrowthSession: optional(text),
  streams: valuesOf(shape({
    turnId: text, text: text, reasoning: optional(text), reasoningDurationMs: optional(finite),
    media: optional(shape({
      type: choice('audio', 'image'), phase: choice('generating', 'receiving', 'saving'),
      preview: optional(text), mime: optional(text),
    })),
  })),
  terminalStreams: valuesOf(shape({turnId: text, callId: optional(text), text: text})),
  workspaces: list(isWorkspace),
  selectedWorkspaceId: optional(text),
  defaultWorkspaceId: optional(text),
  tree: text,
  version: text,
  revision: finite,
  cursor: shape({tree: text, boot: text, sequence: finite}),
};

const sessions = list(isSession);
type PartialSnapshot = Omit<Snapshot, 'sessions'> & { sessions?: Snapshot['sessions'] };

export const readPartialSnapshot = reader(shape<PartialSnapshot>({ ...snapshotFields, sessions: optional(sessions) }), 'runtime snapshot');
export const readSnapshot = reader(shape<Snapshot>({ ...snapshotFields, sessions }), 'runtime snapshot');

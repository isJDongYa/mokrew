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
import { channel } from 'node:diagnostics_channel';

// Opt-in local instrumentation. Never emit content, file paths, credentials or resource bytes.
const events = channel('mokrew.docx.engine');
type Stage = 'failure' | 'nested-archive' | 'inflate-media' | 'reuse-media' | 'parse-input' | 'read-xml' | 'project-document' | 'project-paragraph'
  | 'read-start' | 'read-end' | 'resource-input-start' | 'resource-input-end' | 'external-source-start' | 'external-source-end' | 'object-allocated' | 'native-operation' | 'command-changed' | 'command-noop' | 'command-rejected' | 'command-start' | 'command-end' | 'reuse-parts' | 'encode-xml' | 'compile-binding' | 'compile-parts' | 'compile-archive' | 'publish' | 'read-resource' | 'read-query' | 'index-nodes' | 'query-hit';
export function docxStage(stage: Stage, detail?: string | number) {
  if (events.hasSubscribers) events.publish({ stage, detail });
}

export function docxRead<T>(kind: string, read: () => T): T {
  docxStage('read-start', kind);
  try { return read() } finally { docxStage('read-end', kind) }
}

// Decoding an embedded child document or validating an incoming SVG is a
// separate input boundary. No package or XML output is allowed in this span.
export function readDocxResourceInput<T>(kind: 'embedded-workbook' | 'svg', read: () => T): T {
  docxStage('resource-input-start', kind);
  try { return read() } finally { docxStage('resource-input-end', kind) }
}

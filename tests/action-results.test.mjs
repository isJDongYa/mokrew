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
import test from 'node:test'
import assert from 'node:assert/strict'
import {
  readActionReply, readAccountStatus, readConversationReferences, readMessageQueue, readMessageReceipt,
  readProvider, readRuntimeConnection, readSession, readToolResult, readWorkbenchRecord,
} from '../dist/tree/node_modules/@mokrew/contracts/dist/action-results.js'

test('action decoders distinguish protocol errors, missing values, and nested payloads', () => {
  const reply = { result: { entries: [null, true, 3, 'text'] } }
  assert.equal(readActionReply(reply), reply)
  assert.equal(readActionReply({}).result, undefined)
  for (const value of [false, { result: [Infinity] }, { error: 10 }, { fileName: [] }]) assert.throws(() => readActionReply(value))
  assert.throws(() => readAccountStatus({ state: 'signed-in', website: 'x', profile: { id: 1, name: 'x' } }))
  assert.throws(() => readRuntimeConnection({ available: true, hosts: ['x'], target: { route: 'a', online: true } }))
  assert.throws(() => readWorkbenchRecord({ kind: 'tools', key: 'x', slot: 'tools', revision: 1, value: Symbol() }))
  assert.throws(() => readMessageQueue({ restored: { revision: 1 } }))
  assert.throws(() => readToolResult({ ok: true, text: '', resources: [3] }))
})

test('resolved reference data and optional response extensions survive validation', () => {
  const references = [
    { kind: 'skill', id: 's', content: 'body', readOnly: true },
    { kind: 'document', documentId: 'd', revision: 1, anchor: { format: 'xlsx', sheet: 's', ranges: ['A1'] }, excerpt: 'a' },
  ]
  assert.equal(readConversationReferences(references), references)
  assert.throws(() => readConversationReferences([{ ...references[1], anchor: { format: 'xlsx', ranges: [0] } }]))
  const provider = { name: 'p', id: 'id', url: '', protocol: 'openai-chat', hasKey: true, manualModels: [],
    models: [{ id: 'm', label: 'M', thinking: { modes: ['off'] } }], futureOption: 1 }
  assert.equal(readProvider(provider), provider)
  provider.models[0].thinking.modes = ['unknown']
  assert.throws(() => readProvider(provider))
})

test('session and receipt checks reject malformed turns instead of trusting generic return types', () => {
  const session = { id: 's', name: 'name', createdAt: 'date', updatedAt: 'date', systemPrompt: '', queue: [], turns: [] }
  const receipt = { sessionId: 's', requestId: 'r', state: 'complete' }
  assert.equal(readSession(session), session)
  assert.equal(readMessageReceipt(null), null)
  assert.equal(readMessageReceipt({ receipt, sessionId: 's' }).receipt, receipt)
  const turn = { id: 't', status: 'complete', steps: [], startedAt: 'date' }
  assert.throws(() => readSession({ ...session, turns: [turn] }))
  assert.throws(() => readMessageReceipt({ receipt, sessionId: 's', turn }))
})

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
import assert from 'node:assert/strict'
import test from 'node:test'
import { localCalendarDay, turnEndTime } from '../dist/tree/node_modules/@mokrew/workbench/dist/session-ui.js'
import { terminalTurnText, waitForReply } from '../dist/tree/node_modules/@mokrew/growth.cli/dist/conversation.js'

const end = new Date(2026, 11, 23, 0, 5, 9, 123)
const endedAt = end.toISOString()

test('the turn footer uses the stored local end time, with the date for history', () => {
  assert.equal(localCalendarDay(end), '2026-12-23')
  for (const status of ['complete', 'failed', 'stopped']) {
    const turn = { status, endedAt }
    assert.deepEqual(turnEndTime(turn, '2026-12-23'), { iso: endedAt, short: '00:05', full: '2026-12-23 00:05:09' })
    assert.equal(turnEndTime(turn, '2026-12-24').short, '2026-12-23 00:05')
  }
})

test('an unfinished, retried or undated turn has no completion clock', () => {
  for (const status of ['running', 'waiting', 'stopping']) assert.equal(turnEndTime({ status, endedAt }), undefined)
  for (const at of [undefined, '', 'invalid']) assert.equal(turnEndTime({ status: 'complete', endedAt: at }), undefined)
})

test('CLI returns the original reply for JSON and redirected output', async () => {
  const turn = { id: 't', status: 'complete', startedAt: endedAt, endedAt, stage: 'model',
    input: { requestId: 'r', text: 'test', prompt: 'test', source: { kind: 'user' }, references: [], at: endedAt },
    supplements: [], cancelledSupplements: [], children: [], steps: [{ kind: 'assistant', text: 'fixture reply', tools: [] }] }
  assert.equal(terminalTurnText('fixture reply', turn, true), 'fixture reply')
  const receipt = { requestId: 'r', sessionId: 's', state: 'complete' }
  const client = { call(action) {
    if (action === 'message.observe') return { receipt, status: 'complete' }
    assert.equal(action, 'message.receipt')
    return { receipt, sessionId: receipt.sessionId, turn }
  } }
  for (const json of [true, false]) {
    const result = await waitForReply(client, receipt, json, new AbortController().signal)
    assert.equal(result.data.reply, 'fixture reply')
    if (json || !process.stdout.isTTY) assert.equal(result.text, 'fixture reply')
  }
})

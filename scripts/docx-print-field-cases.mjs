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
export const printFieldFixtures = ['docx-101-riverside-printer-directives.docx', 'docx-101-riverside-ordinary-layout.docx'];
export const printInstructions = [
  { raw: "  PRINT  \\p page \"(proof-page \\\"tag\\\" <i>sample</i>) pop\n% continuation\"  \\p \"row\" \"(proof-row \\\\order) pop\"  ", result: 'stale-page-output', operands: [
    { kind: 'postscript', rectangle: 'page', value: "(proof-page \"tag\" <i>sample</i>) pop\n% continuation" },
    { kind: 'postscript', rectangle: 'row', value: "(proof-row \\order) pop" },
  ] },
  { raw: "  PRINT \"profile\\\\desk & sample\" ", result: 'stale-printer-control',
    operands: [{ kind: 'printer-control', value: "profile\\desk & sample" }] },
  { raw: "PRINT \\p \"cell\" \"(proof-cell) pop\" ", result: 'stale-cell-output',
    operands: [{ kind: 'postscript', rectangle: 'cell', value: '(proof-cell) pop' }] },
  { raw: " PRINT \\p pic \"(proof-picture) pop\"", result: '',
    operands: [{ kind: 'postscript', rectangle: 'pic', value: '(proof-picture) pop' }] },
  { raw: " PRINT \\p para ", result: 'stale-dynamic-output',
    code: "PRINT \\p para { QUOTE \"(proof-computed) pop\" }" },
];
export const editText = 'Shift signoff recorded by A. Chen.';
export const visibleProse = [
  'Riverside Calibration Desk',
  'EQUIPMENT HANDOFF · 16 NOV 2026',
  'Run the morning calibration sequence, verify both gauges, and enter the shift number in the intake register.',
  'Output station: East platform.',
  'Paper route: Records desk.',
  'Archive control: Logbook verified.',
  'Supervisor: A. Chen',
];

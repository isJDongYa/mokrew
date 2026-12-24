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
// This observer is for isolated test processes only. It records the value
// returned by the evaluator and never runs an expression a second time.
import assert from 'node:assert/strict';
import {registerHooks} from 'node:module';

export function observeXlsxCalls(observe) {
  assert.equal(globalThis.reportXlsxEvaluation, undefined, 'Use one formula observer per process');
  globalThis.reportXlsxEvaluation = (evaluate, args) => {
    const value = evaluate(...args);
    observe(args[0], value, args[2]);
    return value;
  };
  registerHooks({load(url, context, next) {
    const loaded = next(url, context);
    if (!url.endsWith('/engine/xlsxRuntime/spreadsheet/formulaCalculation.js')) return loaded;
    assert.equal(loaded.format, 'module');
    const source = Buffer.from(loaded.source).toString();
    const entry = 'function evaluateCall(';
    assert.equal(source.split(entry).length, 2, 'Expected exactly one formula evaluator');
    return {...loaded, source: source.replace(entry,
      'function evaluateCall(...args) { return globalThis.reportXlsxEvaluation(evaluateObservedCall,args) }\nfunction evaluateObservedCall(')};
  }});
}

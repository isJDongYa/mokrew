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
import test from 'node:test';
import {exercisePdfEdit,resolvePdfFixture} from '../../pdf-edit-cycle.mjs';
import {readdirSync} from 'node:fs';
import {fixtures,out,parse,sample,save,setup} from './runtime.mjs';

const corpus=readdirSync(fixtures);
export const fixture=id=>resolvePdfFixture(corpus,id);

export function commands(title,specs) {
  test(title,group=>setup(async env=>{
    for(const spec of specs) {
      await group.test(spec.id,()=>exercisePdfEdit(env,spec,{fixture,sample,out,parse,save}));
    }
  }));
}

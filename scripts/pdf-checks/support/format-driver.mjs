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
import {existsSync, readFileSync} from 'node:fs';
import {spawn} from 'node:child_process';
import {installed} from '../../document-check.mjs';
import {canvas} from './raster.mjs';

const {create} = await installed('growth.document.pdf/dist/format.js');

export function pdfDriver(processes = {spawn}, validator) {
  return create({context:async () => canvas}, {existsSync, readFileSync}, processes, undefined, validator);
}

export function documentSource(id, name, bytes) {
  return {id, name, bytes, history:[], cursor:0, cleanCursor:0};
}
export function protectedSource(id, bytes, password) {
  return {...documentSource(id,id,bytes),password};
}

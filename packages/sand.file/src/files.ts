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
import { accessSync, appendFileSync, createReadStream, existsSync, lstatSync, mkdirSync, readFileSync, readdirSync, realpathSync, renameSync, rmdirSync, rmSync, statSync, unlinkSync, watch } from 'node:fs';
import { atomicWrite, atomicWriteNew } from '@mokrew/storage';
import { trashItem } from './trash.js';

export const files = Object.freeze({
  accessSync, appendFileSync, createReadStream, existsSync, lstatSync, mkdirSync, readFileSync, readdirSync, realpathSync: realpathSync.native, renameSync,
  rmdirSync, rmSync, statSync, unlinkSync, watch, atomicWrite, atomicWriteNew, trashItem,
});
export type FileEnvironment = typeof files;

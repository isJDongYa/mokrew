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
import { installed } from '../scripts/document-check.mjs';

const { Tree } = await installed('growth/dist/index.js');
const { Seed } = await installed('seed/dist/index.js');
const { receiptIssuer } = await installed('trait/dist/index.js');

export function fixtureTree({ id, evidence, root, storage, revision, soil, choices }) {
  const issuer = receiptIssuer();
  const seed = new Seed(id, evidence, issuer, storage, revision, root);
  return new Tree({ seed, issuer, root, soil, choices });
}

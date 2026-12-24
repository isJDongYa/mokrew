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
// Both AST mutation helpers and editor transactions report these changes.
type StructuralValue = object | string | number | boolean | null;
export type StructuralChange = {
  kind: string;
  nodeId: string;
  property?: string;
  before?: StructuralValue;
  after?: StructuralValue;
};

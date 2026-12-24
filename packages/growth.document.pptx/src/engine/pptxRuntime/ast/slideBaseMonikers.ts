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
type Target = {
  slideId?: string;
  masterId?: string;
  masterCreationId?: number;
  slideLayoutId?: string;
  creationId?: number;
};
export type SlideBaseRecord = {
  host: string;
  sequence: readonly string[];
  kind: 'slide' | 'master' | 'layout' | 'invalid';
  issue?: 'invalid-order' | 'invalid-id' | 'invalid-content';
  target?: Target;
};

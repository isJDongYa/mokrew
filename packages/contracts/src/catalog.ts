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
import type { Workspaces } from '@mokrew/growth.workspaces/workspaces';
import type { Templates } from '@mokrew/growth.templates/templates';
import type { Skills } from '@mokrew/growth.skills/skills';
export type Catalog = Pick<Workspaces, keyof Workspaces> & Pick<Templates, keyof Templates> & Pick<Skills, keyof Skills>;
export type { Workspaces, Templates, Skills };

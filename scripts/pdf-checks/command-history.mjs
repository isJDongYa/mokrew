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
import { commands } from './support/commands.mjs';
import { cases as actions } from '../pdf-field-action-cases.mjs';
import { cases as attachments } from '../pdf-attachment-cases.mjs';
import { cases as graphics } from '../pdf-graphic-cases.mjs';
import { cases as media } from '../pdf-media-cases.mjs';
import { cases as navigation } from '../pdf-navigation-cases.mjs';
import { cases as review } from '../pdf-review-cases.mjs';
import { cases as structure } from '../pdf-structure-cases.mjs';

commands('PDF independent field copies and declared calculation actions', actions);
commands('PDF attachments, associations, collections and folder thumbnails', attachments);
commands('PDF image, vector and shared form occurrences', graphics);
commands('PDF media, print and requirements command dispatch', media);
commands('PDF native text, page identity and navigation edits', navigation);
commands('PDF annotation edits, appearance ownership and review threads', review);
commands('PDF structure, document parts and layer edits', structure);

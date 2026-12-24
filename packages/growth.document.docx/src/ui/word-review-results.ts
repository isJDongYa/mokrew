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
import { choice, either, finite, flag, list, optional, reader, shape, strings, text, type Check } from '@mokrew/contracts/response-checks';
import { isJsonValue } from '@mokrew/contracts/json-values';
import type { WordConversion, WordSourceAttribute, WordSourceAttributes } from '@mokrew/contracts/word-conformance';
import type { WordComparison } from './word-compare-dialog.js';

const label = optional(text);
const span = optional(shape({ start:finite, end:finite }));
const side = optional(shape({ id:label, text }));
const revision = { name:text, revision:finite };
export const readComparison = reader(shape<WordComparison>({
  document:shape(revision), reference:shape({ ...revision, version:label }),
  content:shape({
    hasRevisions:optional(flag), rows:list(shape({ left:side, right:side, kind:text })),
    changes:list(shape({
      id:text, kind:text, row:finite, left:span, right:span, before:text, after:text, mergeable:flag, areas:optional(strings),
      properties:optional(list(shape({ name:text, before:optional(isJsonValue), after:optional(isJsonValue) }))),
    })),
  }),
}), 'DOCX comparison');

const conformance = choice('strict', 'transitional');
const conversion = shape<WordConversion>({
  source:conformance, target:conformance, ready:flag,
  parts:optional(list(shape({
    part:text, contentType:label, disposition:choice('preserve','convert','blocked'), normalizedValues:finite,
  }))),
  changes:list(shape({ part:text, namespaces:finite, relationships:finite, onOff:finite })),
  issues:list(shape({
    part:text, detail:text, line:optional(finite),
    reason:choice('legacy-markup','relationship','signature','macro','invalid-part','target-schema','source-schema','identity'),
  })),
  issueCount:finite,
});
export const readConversion = reader(shape({ content:conversion }), 'DOCX conformance preview');

const part = shape({ path:text, contentType:label });
const attribute = shape<WordSourceAttribute>({
  origin:optional(choice('ast')), element:text, attribute:text, authoredName:text, elementPath:text, occurrence:finite,
  line:finite, column:finite, position:finite, preview:text, quote:text, length:finite,
});
const source: Check<WordSourceAttributes> = either(
  shape({ kind:choice('parts'), parts:list(part), mainPart:text, working:flag }),
  shape({ kind:choice('attributes'), part, version:text, rows:list(attribute), total:finite, offset:finite, pageSize:finite, working:flag }),
  shape({ kind:choice('value'), text, offset:finite, nextOffset:optional(finite), length:finite }),
);
export const readSource = reader(shape({ content:source }), 'DOCX source attributes');

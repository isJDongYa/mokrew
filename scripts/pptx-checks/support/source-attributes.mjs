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
// Match the paged listing, exact AST query, original XML token and encoded offsets.
import assert from 'node:assert/strict';
import { installed } from '../../document-check.mjs';

const { decodeOoxmlXmlSource } = await installed('document/dist/opc/ooxml/xmlAst.js');

function exactValue(session, request, detail) {
  let { raw, value } = detail, page = detail;
  let chunks = 1;
  while (page.rawNextOffset !== undefined || page.valueNextOffset !== undefined) {
    const next = session.inspectPackage({ ...request,
      sourceRawOffset: page.rawNextOffset ?? page.rawLength, sourceValueOffset: page.valueNextOffset ?? page.valueLength });
    assert.equal(next.total, 1);
    page = next.rows[0].detail;
    assert.equal(page.rawOffset, raw.length);
    assert.equal(page.valueOffset, value.length);
    assert.ok(page.raw.length + page.value.length);
    raw += page.raw;
    value += page.value;
    chunks++;
  }
  if (chunks > 1) {
    assert.equal(raw.length, detail.rawLength);
    assert.equal(value.length, detail.valueLength);
  }
  return { raw, value, chunks };
}

export function sourceAttributes(session, expected) {
  const sources = new Map(), groups = new Map();
  return expected.map(({ part, owner, attribute, path, value, key }) => {
    const query = 'name=' + attribute + ' parent=' + owner;
    const request = { section: 'source-attributes', part, query, pageSize: 7 };
    const group = part + '\n' + query;
    if (!groups.has(group)) {
      const records = [];
      let total;
      do {
        const page = session.inspectPackage({ ...request, offset: records.length });
        total ??= page.total;
        assert.equal(total, page.total);
        assert.ok(page.rows.length);
        records.push(...page.rows);
      } while (records.length < total);
      assert.equal(records.length, total);
      groups.set(group, records);
    }
    const matches = groups.get(group).filter(({ detail }) => detail.name === attribute && detail.path === path);
    assert.equal(matches.length, 1, query);
    const precise = { ...request, query: query + ' path=' + path };
    const result = session.inspectPackage(precise);
    assert.equal(result.total, 1);
    const { detail } = result.rows[0];
    const preview = matches[0].detail;
    for (const prop of ['part', 'parent', 'name', 'path', 'position', 'end', 'quote', 'line', 'column', 'length']) {
      assert.equal(detail[prop], preview[prop]);
    }
    assert.deepEqual([detail.part, detail.parent, detail.name, detail.path], [part, owner, attribute, path]);
    const resolved = exactValue(session, precise, detail);
    assert.equal(resolved.value, value);
    assert.equal(detail.valueLength, resolved.value.length);
    assert.equal(detail.rawLength, resolved.raw.length);
    const first = text => text.slice(0, 768).replace(/[\uD800-\uDBFF]$/, '');
    assert.equal(preview.raw, first(resolved.raw));
    assert.equal(preview.value, first(resolved.value));
    assert.equal(!!preview.truncated, preview.raw !== resolved.raw || preview.value !== resolved.value);
    assert.match(detail.quote, /^['"]$/);
    if (!sources.has(part)) sources.set(part, decodeOoxmlXmlSource(session.readPart(part)));
    const text = sources.get(part);
    const lexical = text.slice(detail.position, detail.end);
    assert.ok(lexical.endsWith(detail.quote + resolved.raw + detail.quote));
    const prior = text.slice(0, detail.position).split(/\r\n|[\r\n]/);
    assert.deepEqual([detail.line, detail.column], [prior.length, prior.at(-1).length + 1]);
    return { key, part, owner, attribute, path, ...resolved, quote: detail.quote, lexical,
      line: detail.line, column: detail.column, position: detail.position, end: detail.end,
      queryLength: precise.query.length, candidates: groups.get(group).length };
  });
}

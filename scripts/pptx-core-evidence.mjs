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
import { createHash } from 'node:crypto';
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const categories = ['mixed-language', 'teaching', 'brand-template', 'data-report', 'geometry', 'charts', 'multimedia', 'large'];
function* fixtures(root, prefix = '') {
  for (const item of readdirSync(join(root, prefix), { withFileTypes: true }).sort((a,b) => a.name.localeCompare(b.name))) {
    const name = prefix + item.name;
    // Do not follow symlinks or scan arbitrary user folders.
    if (item.isDirectory() && (prefix || name === 'regressions')) yield* fixtures(root, name + '/');
    else if (item.isFile() && /\.(?:ppt[xm]|pot[xm]|pps[xm])$/iu.test(name)) yield name;
  }
}

function inventory(ast) {
  const p = ast.presentation;
  const properties = p.package?.properties;
  const info = properties?.extended;
  const kinds = {}, scripts = new Set(), fonts = new Set(), languages = new Set();
  const font = value => { if (typeof value === 'string' && value && !value.startsWith('+')) fonts.add(value) };
  function body(owner) {
    for (const paragraph of owner?.textBody?.paragraphs ?? []) {
      if (/\p{Script=Han}/u.test(paragraph.text)) scripts.add('Han');
      if (/\p{Script=Latin}/u.test(paragraph.text)) scripts.add('Latin');
      for (const style of [paragraph.defaultRunProperties, ...paragraph.runs]) {
        if (!style) continue;
        if (style.language) languages.add(style.language);
        font(style.fontFamily);
        font(style.resolvedFontFamily);
        Object.values(style.fontRoles ?? {}).forEach(font);
      }
    }
  }
  function visit(shapes, count) {
    for (const item of shapes ?? []) {
      if (count) kinds[item.type] = (kinds[item.type] ?? 0) + 1;
      body(item);
      for (const row of item.rows ?? []) for (const cell of row.cells) body(cell);
      if (item.children) visit(item.children, count);
    }
  }
  for (const s of p.slides) {
    visit(s.elements, true);
    visit(s.notes?.elements, false);
  }
  for (const owner of [...p.masters, ...p.layouts, ...p.notesMasters, ...p.handoutMasters]) visit(owner.elements, false);
  for (const theme of p.themes ?? []) Object.values(theme.fonts ?? {}).forEach(font);
  const tags = [];
  if (scripts.size === 2) tags.push('mixed-language');
  if (p.masters.length > 1 || /template/iu.test(ast.source.contentType)) tags.push('brand-template');
  if (kinds.chart || kinds.table) tags.push('data-report');
  if (kinds.chart) tags.push('charts');
  if (kinds.group || kinds.diagram || kinds.ink || kinds.shape > 20) tags.push('geometry');
  if (kinds.audio || kinds.video || kinds.media || p.slides.some(s => s.transition?.sound)) tags.push('multimedia');
  if (p.slides.length >= 100) tags.push('large');
  return { slides: p.slides.length, kinds, languages: [...languages].sort(), scripts: [...scripts].sort(), fonts: [...fonts].sort(),
    producer: info?.Application ?? null, version: info?.AppVersion ?? null, platform: null, tags,
    preservedExtensions: ast.source.opaqueMarkup?.length ?? 0 };
}

export function authorizedPptxSample(entry) {
  if (entry.allowLocalRead !== true || !/^[0-9a-f]{64}$/u.test(entry.sha256) || !entry.permissionReference ||
    !Array.isArray(entry.tags) || !entry.tags.length || entry.tags.some(t => !categories.includes(t))) {
    throw new Error('Missing local sample authorization, hash or category');
  }
  const bytes = readFileSync(entry.path);
  if (digest(bytes) !== entry.sha256) throw new Error('Local sample no longer matches the authorized digest');
  const format = entry.path.match(/\.(ppt[xm]|pot[xm]|pps[xm])$/iu)?.[1];
  if (!format) throw new Error('Expected a native local presentation');
  return {bytes,format};
}

// Only corpus fixtures are scanned automatically. Real, authorized samples
// are individual local opt-ins. Pin the consent to the exact input hash.
// The returned inventory contains neither file paths nor author/text values for local material.
export async function collectPptxCorpus(tree, directory, output, build, manifestFile) {
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const rows = [];
  function inspect(bytes, row) {
    let session;
    try {
      session = createPptxDocumentSession('sample.' + row.format, bytes);
      const model = inventory(session.ast());
      rows.push({ ...model, ...row, status: 'opened', sha256: digest(bytes), size: bytes.byteLength });
    } catch (error) {
      rows.push({ ...row, sha256: digest(bytes), size: bytes.byteLength, status: 'unreadable', error: error.code ?? error.name });
    } finally { session?.close() }
  }
  for (const name of fixtures(directory)) {
    inspect(readFileSync(join(directory, name)), { name, format: name.split('.').at(-1),
      category: name.startsWith('regressions/') ? 'regression' : 'synthetic',
      access: 'local-test-only', distribution: false, source: 'test1', knownIssues: [] });
  }
  if (manifestFile) {
    const manifest = JSON.parse(readFileSync(manifestFile, 'utf8'));
    for (const entry of manifest) {
      const {bytes,format} = authorizedPptxSample(entry);
      if (rows.some(r => r.sha256 === entry.sha256)) throw new Error('Cannot promote or count an existing sample twice');
      inspect(bytes, { category: 'real', tags: entry.tags, format,
        access: entry.allowCopy === true ? 'local-copy-allowed' : 'read-only', distribution: false,
        permissionReferenceHash: digest(entry.permissionReference), source: 'authorized-local',
        platform: entry.platform ?? null, knownIssues: entry.issueIds ?? [] });
    }
  }
  const coverage = {};
  for (const tag of categories) {
    const ids = kind => rows.filter(row => row.status === 'opened' && row.category === kind && row.tags.includes(tag)).map(row => row.sha256);
    const real = ids('real');
    coverage[tag] = { synthetic: ids('synthetic'), regression: ids('regression'), real, missingReal: real.length === 0 };
  }
  const report = { build, coverage, samples: rows };
  writeFileSync(join(output, 'corpus.json'), JSON.stringify(report, null, 2) + '\n');
  if (!rows.some(row => row.status === 'opened') || !rows.some(row => row.kinds?.chart)) {
    throw new Error('PPTX corpus inventory is incomplete');
  }
  return report;
}

// A checklist decision and an observed execution are different facts. An
// explicit case in a combined test (K001/003) can be linked, but a range
// label (K100–120) is not evidence for its nineteen intermediate items.
export function loggedPptxCases(log) {
  const byItem = new Map();
  for (const [i,line] of log.entries()) {
    if (!line.startsWith('✔')) continue;
    // Index explicit range endpoints and later slash-separated cases. Never
    // manufacture a passing record for unnamed intermediate identifiers.
    for (const [,group] of line.matchAll(/\bK(\d{3}(?:[\/–-]\d{3})*)(?!\d)/gu)) {
      for (const id of new Set(group.split(/[\/–-]/u))) {
        const matches = byItem.get(id) ?? [];
        matches.push({ entry: 'core-ast.log#L' + (i + 1), result: line });
        byItem.set(id,matches);
      }
    }
  }
  return byItem;
}

const categoriesOfFailure = ['content-loss','incorrect-revision','source-damage','ast-bypass','local-display','technical'];
export function classifyRelease(items, missingReal, blockers, findings) {
  const risks = Object.fromEntries(categoriesOfFailure.map(k=>[k,[]]));
  risks.technical.push(...blockers);
  for (const finding of findings) {
    if (!categoriesOfFailure.includes(finding.kind) || !items.some(row => row.id===finding.id)
        || !finding.detail?.trim()) throw new Error('Invalid or unscoped PPTX finding');
    risks[finding.kind].push(finding);
  }
  const pending = items.filter(i=>i.state!=='reviewed').map(i=>i.id);
  const notReverified = items.filter(i=>i.state==='reviewed' && !i.freshExecution).map(i=>i.id);
  const blocked = pending.length || notReverified.length || missingReal.length || findings.length || blockers.length;
  return {pending, notReverified, risks, release:blocked?'blocked':'requires-review'};
}

export function writePptxReleaseEvidence(file, output, build, corpus, blockers, options={}) {
  const source = readFileSync(file, 'utf8');
  const raw = readFileSync(join(output, 'core-ast.log'), 'utf8');
  const logged = loggedPptxCases(raw.split('\n'));
  const refs = new Map([...source.matchAll(/^\[fixture-([^\]]+)\]: (.+)$/gmu)].map(([,k,path])=>[k,path.split('/').at(-1)]));
  const samples = new Map(corpus.samples.filter(r=>r.name).map(r=>[r.name.split('/').at(-1),r.sha256]));
  const entries = [...source.matchAll(/^- \[([ x])\] \*\*PPTX-K-(\d+) · (P[012]) · (.+?)\*\*<a id="k-\d+"><\/a>\n((?:  - [^\n]*\n)*)/gmu)];
  const items = entries.map(match => {
    const [,mark,id,priority,title,body] = match;
    const fields = [...body.matchAll(/^  - \*\*(.+?)\*\*　(.+)$/gmu)];
    const field = key => fields.find(m => m[1]===key)?.[2];
    const expected = field('通过条件');
    const actual = field('第五轮实测') ?? field('第四轮实测') ?? field('第三轮实测') ?? fields.find(m => /实测|复验|验收证据/u.test(m[1]))?.[2];
    const evidencePeriod = fields.find(m=>m[2]===actual)?.[1];
    const module = source.slice(source.lastIndexOf('<a id="module-',match.index),match.index).split('- [')[0];
    const inputs = [...module.matchAll(/\[fixture-([^\]]+)\]/gu)].map(([,key])=>({fixture:key,sha256:samples.get(refs.get(key)) ?? null}));
    const suiteRefs = [...module.matchAll(/\[test-([^\]]+)\]/gu)].map(([,suite])=>suite);
    const observations = logged.get(id) ?? [];
    const state = mark !== 'x' ? 'pending' : !actual || !expected ? 'missing-evidence' : 'reviewed';
    const issues = (options.findings ?? []).filter(f=>f.id===id);
    return {id,priority,title,build,scope:field('实现'),state,expected,observation:actual ?? null,evidencePeriod:evidencePeriod ?? null,
      moduleInputs:inputs, relatedSuites:suiteRefs, checklistAnchor:'k-'+id, observations,
      entry:observations.length?'check-pptx-core-ast.mjs':null, freshExecution:observations.length!==0,
      reviewer:observations.length ? options.reviewer ?? 'node:test (automated)' : null,
      limitations:[...(state!=='reviewed' ? [actual ?? 'Acceptance pending'] : []),
        ...(!observations.length?['No item-specific result for this build']:[]), ...issues.map(i=>i.detail)],
      eligibleForReview:!!(state==='reviewed' && observations.length && !issues.length && !blockers.length)};
  });
  if (items.length!==280 || items.some(({id},i)=>Number(id)!==i+1)) throw new Error('PPTX evidence inventory lost checklist items');
  const missingReal = Object.keys(corpus.coverage).filter(k => corpus.coverage[k].missingReal);
  const verdict = classifyRelease(items,missingReal,blockers,options.findings??[]);
  const status = {build,checklistSha256:digest(source),logSha256:digest(raw),title:'PPTX core',corpus:'corpus.json',
    technicalBlockers:blockers, missingReal, items,...verdict};
  writeFileSync(join(output,'release.json'),JSON.stringify(status,null,2)+'\n');
  return {release:status.release,pending:status.pending.length,notReverified:status.notReverified.length,missingReal,rows:corpus.samples.length};
}

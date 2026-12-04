import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { existsSync,mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';

const [baseline, audit, output, ...roundtripReports] = process.argv.slice(2).map(path=>resolve(path));
if (!roundtripReports.length) {
  throw new Error('Usage: node check-pdf-arlington-witness-join.mjs BASELINE_AUDIT NEW_AUDIT REPORT_DIRECTORY ROUNDTRIP_JSON ...');
}
const read = (dir,name)=>JSON.parse(readFileSync(join(dir,name+'.json'),'utf8'));
const save = (name,data)=>writeFileSync(join(output,name+'.json'),JSON.stringify(data,null,2)+'\n');
const keyName = ({schema,key})=>schema+'.'+key;
const isNamed = ({key})=>key!=='*' && !/^\d/u.test(key);
const isDeferred = record=>record.result==='basic-checks-pass-with-unevaluated-rules';
const isPassing = record=>record.result==='basic-checks-pass';
const occurrence = record=>[record.sample,record.path,record.version].join('\0');

const baselineSummary = read(baseline,'summary');
const auditSummary = read(audit,'summary');
assert.equal(auditSummary.arlingtonRevision,baselineSummary.arlingtonRevision,'compare the same Arlington revision');
assert.equal(auditSummary.arlingtonSchemaSha256,baselineSummary.arlingtonSchemaSha256,'compare the same grammar');
const sampleDigests = new Map(read(audit,'samples').filter(item=>item.parsed).map(item=>[item.path,item.sha256]));
const verified = new Map();
const unresolvedFiles = [];
const fileDigests = new Map();
function sha256(path) {
  if (!fileDigests.has(path)) fileDigests.set(path,createHash('sha256').update(readFileSync(path)).digest('hex'));
  return fileDigests.get(path);
}
let roundtripBundle;
for (const path of roundtripReports) {
  const roundtrip=JSON.parse(readFileSync(path,'utf8'));
  assert.ok(roundtrip.summary.treeLock,'an app tree lock is required for release acceptance');
  if (roundtripBundle) assert.equal(roundtripBundle,roundtrip.summary.treeLock);
  roundtripBundle=roundtrip.summary.treeLock;
  assert.equal(roundtripBundle,auditSummary.bundleLockSha256,'native rendering and the grammar audit must use the same packaged tree');
  for (const entry of roundtrip.results) {
    if (entry.status==='verified') {
      assert.ok(entry.reopenedSha256 && entry.pages>0);
      assert.equal(sha256(entry.source),entry.sourceSha256,'source PDF changed since verification');
      assert.equal(sha256(entry.reopened),entry.reopenedSha256,'saved PDF changed since verification');
      verified.set(entry.sourceSha256,entry);
    } else {
      unresolvedFiles.push({source:entry.source,sourceSha256:entry.sourceSha256,phase:entry.phase,reason:entry.reason});
    }
  }
}

function proof(witness) {
  const sourceSha256=sampleDigests.get(witness.sample);
  const roundtrip=verified.get(sourceSha256);
  const references=[witness.object,witness.container].filter(Boolean).map(ref=>ref.replace(':',' '));
  if (roundtrip?.retiredObjects?.some(ref=>references.includes(ref))) return;
  if (roundtrip) return {...witness,sourceSha256,reopenedSha256:roundtrip.reopenedSha256,roundtripPages:roundtrip.pages};
}

const baselineRows = new Map(read(baseline,'key-witnesses').filter(isNamed).map(row=>[keyName(row),row]));
const baselineCases = new Map(read(baseline,'dictionary-samples')
  .filter(row=>row.kind==='dictionary-or-stream').map(row=>[row.schema,row]));
const newRows = read(audit,'key-witnesses');
const applicability=existsSync(join(audit,'standards-applicability.json')) ? read(audit,'standards-applicability') : [];
const nonApplicableScopes=new Set(['outside-page-pdf-corpus','unreachable-in-conforming-pdf','unpublished-extension','no-defined-behavior']);
const entirelyExcluded=record=>nonApplicableScopes.has(record.scope);
const results=[];
for (const row of newRows.filter(isNamed)) {
  const accepted = row.witnesses.filter(isPassing).map(proof).filter(Boolean);
  const deferred = row.witnesses.filter(isDeferred);
  const structurePass = row.witnesses.some(isPassing);
  const initiallyMissing = !baselineRows.get(keyName(row))?.witnesses.length;
  const originallyDeferred = baselineRows.get(keyName(row))?.witnesses.some(isDeferred)===true;
  const unresolvedRules = row.ruleResults.filter(item=>item.result==='unresolved');
  const positiveOccurrences = new Set(accepted.map(occurrence));
  const rulesProven = row.ruleResults.filter(item=>item.result==='pass'
    && (item.column==='date-format' || item.column==='values' || item.expression.includes('fn:')
      || item.column==='link' && item.expression==='[ArrayOfActions]')
    && positiveOccurrences.has(occurrence(item)));
  const remainingRuleIdentities = new Set(unresolvedRules.map(item=>item.column+'\0'+item.expression));
  const stillDeferred = unresolvedRules.length>0;
  results.push({schema:row.schema,key:row.key,initiallyMissing,originallyDeferred,structurallyObserved:row.witnesses.length>0,
    structurePass,stillDeferred,accepted:accepted[0],acceptedOccurrences:accepted.length,
    ruleProof:originallyDeferred ? rulesProven[0] : undefined,
    applicability:applicability.filter(rule=>rule.schema===row.schema && (!rule.keys || rule.keys.includes(row.key))
      || rule.parentRows?.includes(keyName(row))),
    unresolvedRules:[...remainingRuleIdentities].map(rule=>rule.split('\0')),
    otherStatuses:[...new Set(row.witnesses.map(witness=>witness.result))],deferredOccurrences:deferred.length});
}

const fieldVerdicts = new Map();
for (const row of newRows) for (const witness of row.witnesses) {
  const path=witness.path.replace(row.key==='*' || /^\d+\*?$/u.test(row.key) ? /(?:\[[^\]]*\]|\/[^/]+)$/u : /\/[^/]+$/u,'');
  const id=[row.schema,witness.sample,path,witness.version].join('\0');
  const set=fieldVerdicts.get(id) ?? new Set();
  set.add(witness.result);
  fieldVerdicts.set(id,set);
}
const requiredMisses = new Set(read(audit,'required-key-absences').map(item=>[item.schema,item.sample,item.path,item.version].join('\0')));
const cases=read(audit,'dictionary-samples').filter(row=>row.kind==='dictionary-or-stream').map(row=>{
  const pairedOnly = row.witnesses.map(proof).filter(Boolean);
  const accepted = pairedOnly.find(witness=>{
    const id=[row.schema,witness.sample,witness.path,witness.version].join('\0');
    const verdicts=fieldVerdicts.get(id);
    return !requiredMisses.has(id) && verdicts?.size===1 && verdicts.has('basic-checks-pass');
  });
  return {schema:row.schema,initiallyMissing:!baselineCases.get(row.schema)?.witnesses.length,
    structurallyObserved:row.witnesses.length>0,pairedWitness:pairedOnly[0],accepted,
    applicability:applicability.filter(rule=>rule.schema===row.schema && !rule.keys)};
});

const missingAtStart=results.filter(row=>row.initiallyMissing);
const priorRules=results.filter(row=>row.originallyDeferred);
const classGaps=cases.filter(row=>row.initiallyMissing);
const pendingApplicable=row=>!row.accepted && !row.applicability.some(entirelyExcluded);
const summary={
  bundleLock:roundtripBundle,arlingtonRevision:auditSummary.arlingtonRevision,
  verifiedFileDigests:verified.size,unverifiedFileEntries:unresolvedFiles.filter(item=>!verified.has(item.sourceSha256)).length,
  observedDictionaryOrStreamDefinitions:cases.filter(row=>row.structurallyObserved).length,
  observedNamedKeyRows:results.filter(row=>row.structurallyObserved).length,
  acceptedDictionaryOrStreamDefinitions:cases.filter(row=>row.accepted).length,
  acceptedNamedKeyRows:results.filter(row=>row.accepted).length,
  initiallyMissingDictionaryOrStreamDefinitions:classGaps.length,
  newlyObservedDictionaryOrStreamDefinitions:classGaps.filter(row=>row.structurallyObserved).length,
  newlyAcceptedDictionaryOrStreamDefinitions:classGaps.filter(row=>row.accepted).length,
  initiallyMissingDefinitionsWithNoConformingPagePdfWitness:classGaps.filter(row=>!row.accepted && row.applicability.some(entirelyExcluded)).length,
  remainingInitiallyMissingApplicableDefinitions:classGaps.filter(pendingApplicable).length,
  initiallyMissingNamedKeyRows:missingAtStart.length,
  newlyObservedNamedKeyRows:missingAtStart.filter(row=>row.structurallyObserved).length,
  newlyAcceptedNamedKeyRows:missingAtStart.filter(row=>row.accepted).length,
  initiallyMissingNamedKeyRowsWithNoConformingPagePdfWitness:missingAtStart.filter(row=>!row.accepted && row.applicability.some(entirelyExcluded)).length,
  remainingInitiallyMissingApplicableNamedKeyRows:missingAtStart.filter(pendingApplicable).length,
  originallyDeferredNamedKeyRows:priorRules.length,
  originallyDeferredNamedKeyRowsWithAcceptedWitness:priorRules.filter(row=>row.ruleProof).length,
  originallyDeferredNamedKeyRowsWithAcceptedWitnessAndNoCurrentDeferral:priorRules.filter(row=>row.ruleProof && !row.stillDeferred).length,
  namedRowsWithAnyDeferredOccurrence:results.filter(row=>row.stillDeferred).length,
  remainingObservedOnlyDictionaryOrStreamDefinitions:cases.filter(row=>row.structurallyObserved && !row.accepted).length,
  remainingObservedOnlyNamedKeyRows:results.filter(row=>row.structurallyObserved && !row.accepted).length,
};
mkdirSync(output,{recursive:true});
save('summary',summary);
save('key-acceptance',results);
save('class-acceptance',cases);
save('unverified-files',unresolvedFiles.filter(item=>!verified.has(item.sourceSha256)));
console.log(JSON.stringify(summary,null,2));

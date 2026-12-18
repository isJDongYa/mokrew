import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {save,sha,sample} from './pdf-core-runtime.mjs';

const tree=process.env.MOKREW_DOCUMENT_TREE;
const build=sha(readFileSync(join(tree,'tree-lock.json')));
const root=process.env.MOKREW_PDF_QUALITY_PROOFS;
const receipts={};
function proof(suite,name){
    const folder=join(root,suite);
    assert.equal(readFileSync(join(folder,'build.sha256'),'utf8').trim(),build,suite);
    assert.equal(readFileSync(join(folder,'status'),'utf8').trim(),'0',suite);
    if(suite.startsWith('ui-')){
        const data=JSON.parse(readFileSync(join(folder,'inputs.json')));
        assert.equal(data.build,build);
        assert.ok(data.verified);
    }
    const bytes=readFileSync(join(folder,'saved',name+'.json'));
    receipts[suite+'/'+name]=sha(bytes);
    return JSON.parse(bytes);
}
const load=file=>JSON.parse(readFileSync(new URL(file,import.meta.url)));
// Emit both the full denominator and the identifiers of every non-pass.
// A missing stage, timeout or an unavailable feature cannot count as success.
const metric=(rows,ok)=>{
    const samples=rows.map(r=>r.id);
    assert.equal(new Set(samples).size,samples.length);
    const failed=rows.filter(r=>ok(r)!==true).map(r=>r.id);
    return {denominator:samples.length,passed:samples.length-failed.length,samples,failed};
};
const realRisks={
    'office-export':'分页、字体子集和标签',
    publication:'双栏论文、字形顺序和多次保存边界',
    'sample-document':'多种内容、字体与资源',
    'translated-report':'译文位置和分栏',
    chart:'图形、轴标和图例',
};
test('PDF-K-W-002/009 report distinct controlled, constructed and public denominators under the frozen policy',()=>{
    const publicFiles=load('pdf-core-public.json');
    const controlled=JSON.parse(readFileSync(join(process.env.MOKREW_PDF_CORPUS,'corpus/manifest.json')));
    const raw=proof('core-core-holdout','checked');
    const ordinary=proof('core-core-quality','cohort');
    const measured=proof('core-core-quality','metrics');
    const oracle=proof('core-core-quality','oracle');
    const sources=load('pdf-core-baseline.json');
    const frozen=proof('core-core-manifest','identity');
    assert.equal(frozen.corpus,raw.manifest);
    assert.equal(frozen.build,build);
    assert.equal(raw.manifest,sha(readFileSync(join(process.env.MOKREW_PDF_CORPUS,'corpus/manifest.json'))));
    const independent=controlled.samples.filter(s=>s.group==='unseen');
    const holdout=raw.rows.map(r=>{
        const source=independent.find(s=>s.id.startsWith(r.id));
        assert.equal(r.sha256,source.sha256);
        assert.ok(source.oracle&&r.bytesValid&&r.sourceIntact&&realRisks[r.source]);
        return {...r,risk:realRisks[r.source],task:'核首页内容、文字和像素，尝试变更标题后核每页与结构。',oracle:source.oracle};
    });
    assert.equal(holdout.length,independent.length);
    assert.equal(holdout.length,26);
    const real={};
    for(const [key,expected] of Object.entries(raw.metrics)){
        const rows=key==='exact'?holdout.filter(r=>r.refChars>0):holdout;
        real[key]=metric(rows,r=>r.process===0&&r[key]);
        const {samples,...counts}=real[key];
        assert.deepEqual(counts,expected);
    }
    const baseline=sources.cases.map(spec=>{
        const row=ordinary.find(r=>r.name===spec.name);
        assert.equal(sha(sample(spec.name)),spec.sha256);
        assert.equal(row.expected,spec.expected);
        return {...row,id:spec.name,sha256:spec.sha256,independent:oracle[spec.name]};
    });
    assert.equal(baseline.length,80);
    const synthetic={};
    const tasks=sources.sampled.map(t=>baseline.find(b=>b.name===t.name));
    const judgments={
        normalOpen:r=>r.open==='opened',render:r=>r.independent?.render?.ok,extract:r=>r.extract,
        nativeEdit:r=>Boolean(r.writable&&r.written),write:r=>r.reopened&&r.independent?.write?.written,
        untouched:r=>r.reopened&&r.independent?.write?.untouched,
        interoperability:r=>r.reopened&&r.independent?.write?.ok&&r.independent.write.written&&r.independent.write.untouched,
    };
    for(const [key,ok] of Object.entries(judgments)){
        const rows=key==='normalOpen'?baseline.filter(r=>r.expected==='open'):tasks;
        synthetic[key]=metric(rows,ok);
        const {samples,...counts}=synthetic[key];
        assert.deepEqual(counts,measured.metrics[key]);
    }
    const outputs={};
    for(const [group,suite,ui,n] of [['public','core-core-public','ui-pdfCorePublic',8],
        ['holdout','core-core-public-holdout','ui-pdfCorePublicHoldout',4]]){
        const desktop=proof(ui,'desktop-public');
        const entries=publicFiles.filter(item=>item.group===group).map(item=>{
            const actual=proof(suite,item.key);
            const dom=desktop.find(data=>data.name===item.name);
            assert.ok(item.source&&item.category&&item.risk&&item.task&&item.expected);
            assert.deepEqual(actual.errors,{});
            assert.equal(actual.sha256,item.sha256);
            assert.equal(dom.sha256,item.sha256);
            assert.equal(sha(sample(item.name)),item.sha256);
            return {...item,id:item.key,actual,desktop:dom};
        });
        assert.equal(entries.length,n);
        assert.equal(entries.length,desktop.length);
        outputs[group]={files:entries,open:metric(entries,e=>e.actual.pages===e.expected.pages&&e.desktop.pageCount===e.expected.pages),
            firstPaint:metric(entries,e=>e.actual.comparison?.ink>100&&e.desktop.first?.dark>8)};
    }
    const hashes=[...baseline,...holdout,...publicFiles].map(r=>r.sha256);
    assert.equal(new Set(hashes).size,hashes.length);
    save('report',{build,receipts,policy:{real:controlled.policy,baseline:sources.pixelPolicy,deadlineMs:30000,
        peakBytes:768*1024*1024,blankExcludedFromExact:holdout.filter(r=>!r.refChars).map(r=>r.id)},
        baseline:{metrics:synthetic,rejected:measured.rejected,files:baseline},controlled:{metrics:real,files:holdout},outputs});
});
test('partial, missing, error and timeout outcomes stay in the failure set',()=>{
    const v=metric([true,null,undefined,'partial','error','timeout',false].map((ok,id)=>({id,ok})),r=>r.ok);
    assert.deepEqual(v.failed,[1,2,3,4,5,6]);
    assert.equal(v.passed,1);
    assert.throws(()=>metric([{id:'one'},{id:'one'}],()=>true));
});

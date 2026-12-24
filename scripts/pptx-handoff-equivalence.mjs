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
// Compare every part, including diagram caches. Fresh IDs must form a
// bijection spanning all references, without changing any original ID.
import assert from 'node:assert/strict';
import {unzipSync} from 'fflate';
import {sha256,changedParts} from './pptx-external-agent-roundtrip.mjs';

export function equivalentHandoff(code,step,input,saved,native,observed){
  const delta=changedParts(saved,native);
  const thread=code==='P099'||code==='P144';
  const copies=code==='P065';
  const fields=code==='P103';
  const convert=code==='P117';
  if(thread||copies||fields||convert||code==='P106'&&step!=='A'){
    const paths=convert?['data','drawing'].map(slot=>'ppt/diagrams/mokrew-diagram-256-71-'+slot+'.xml')
      :fields&&step==='C'?['ppt/slides/slide1.xml','ppt/slides/slide2.xml']:copies||fields?['ppt/slides/slide1.xml']:thread?['ppt/authors/review-roster.xml','ppt/comments/thread2.xml']
      :['ppt/diagrams/data2.xml','ppt/diagrams/drawing2.xml'];
    assert.deepEqual(delta,paths);
    const parts=bytes=>paths.map(p=>Buffer.from(unzipSync(bytes,{filter:entry=>entry.name===p})[p]).toString('utf8'));
    const initial=convert?Object.entries(unzipSync(input)).filter(([p])=>p.endsWith('.xml'))
      .map(([,data])=>Buffer.from(data).toString('utf8')).join('\n'):parts(input).join('\n');
    const actual=parts(saved),expected=parts(native);
    const uuid=/\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}/gu;
    const fresh=list=>[...new Set(list.join('\n').match(uuid))].filter(v=>!initial.includes(v));
    const left=fresh(actual),right=fresh(expected);
    const count=convert?32:fields?paths.length:copies?(step==='C'?4:2):thread?(step==='C'?3:2):18;
    assert.equal(left.length,count);assert.equal(right.length,count);
    const map=new Map(left.map((v,i)=>[v,right[i]]));
    if(convert)for(const [semantic,drawing] of [actual,expected]){
      const ids=new Set(semantic.match(uuid));
      assert.equal(ids.size,32);assert.equal(new Set(drawing.match(uuid)).size,4);
      for(const id of drawing.match(uuid))assert.ok(ids.has(id));
    }
    if(fields)for(const [i,id] of left.entries())assert.ok(actual[i].includes('<a:fld id="'+id+'" type="slidenum"'));
    if(copies)for(const id of left){
      const nodes=actual[0].split('>').filter(node=>node.includes(id));
      assert.equal(nodes.length,1);assert.ok(nodes[0].startsWith('<a16:creationId '));
    }
    if(thread){
      const pattern=/name="mokrew" initials="M" userId="([a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12})" providerId="mokrew"/u;
      assert.ok(pattern.test(actual[0]),'one author in this isolated UI profile');
      actual[0]=actual[0].replace(pattern,'name="Erin Lock" initials="EL" userId="erin-lock" providerId="fictional-local"');
      for(let i=1;i<count;i++){
        const [name,created,text]=observed.replies.at(i-count);
        assert.equal(name,'mokrew');assert.equal(text,'Follow up '+i);
        assert.equal(new Date(created).toISOString(),created);
        assert.ok(actual[1].includes('authorId="'+left[0]+'" status="active" created="'+created+'"'));
        actual[1]=actual[1].replace('created="'+created+'"','created="2026-03-18T10:3'+i+':00.000Z"');
      }
    }
    assert.deepEqual(actual.map(s=>s.replace(uuid,key=>map.get(key)??key)),expected);
    return {delta,freshIds:map.size,bindings:sha256(JSON.stringify([...map]))};
  }
  assert.deepEqual(delta,[]);
  return {delta};
}

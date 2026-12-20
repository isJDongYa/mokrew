import assert from 'node:assert/strict';

const labels=s=>s.pages.map(row=>row.label);
const text=async query=>(await query('text',{page:1,order:'drawing'})).items;
const captureText=async query=>({runs:(await text(query)).map(({text,x,y,fontName,style})=>({text,x,y,fontName,style}))});
const target=async(query,word)=>(await text(query)).find(row=>row.text===word).editTarget;
const captureOutline=async query=>({outline:(await query('outline')).items});
const add=(title,pageNumber,parentOutlineId=null)=>({operation:'addOutlineItem',title,pageNumber,parentOutlineId});
const root=s=>s.outline.find(row=>row.title==='Root');
const leaf=s=>root(s).items.find(row=>row.title==='Leaf') ?? s.outline.find(row=>row.title==='Leaf');
async function prepareOutline({apply,query}) {
  await apply(add('Root',1));
  await apply(add('Leaf',2,root(await captureOutline(query)).id));
  await apply(add('Sibling',3));
}
const checkSibling=(a,b)=>assert.deepEqual(a.outline.find(row=>row.title==='Sibling'),b.outline.find(row=>row.title==='Sibling'));
const outline={file:50,prepare:prepareOutline,capture:captureOutline};
const name='Gate';
const captureNames=async(_,ctx)=>({names:(await ctx.view()).namedDestinations});
const dest={operation:'addNamedDestination',name,pageNumber:2,fit:'XYZ',parameters:[41,170,1.25]};
const unlink={operation:'updateLinkAnnotation',pageNumber:1,annotationId:'annot:11:0',target:{kind:'page',pageNumber:3}};
const remove={operation:'deleteNamedDestination',destinationName:name};
async function prepareNamed({apply}) {
  await apply(dest);
  await apply({...unlink,target:{kind:'named',name}});
}
const named={file:50,prepare:prepareNamed,capture:captureNames};
const tabs=async(_,ctx)=>({tabs:(await ctx.view()).annotationTabOrders});
const widgets=s=>s.tabs[0].entries.filter(x=>x.subtype==='Widget').map(x=>x.id);
const artwork=ctx=>({dataBase64:ctx.sample('surface-49-canal-blueprint.png').toString('base64'),mimeType:'image/png'});
const capturePage=async(query,ctx)=>{
  const {pageId}=await query('page',{page:1});
  const [, ,n,g]=pageId.split(':');
  const {value}=await query('object',{objectNumber:Number(n),generationNumber:Number(g)});
  return {entries:value.entries};
};
const captureReader=async(_,ctx)=>{
  const {openDestination,viewerPreferences}=await ctx.view();
  return {openDestination,viewerPreferences};
};
export const cases=[
  {id:'KM1-005',file:'K095',capture:captureText,
    edit:async(_,ctx)=>({operation:'setTextBlockGeometry',pageNumber:1,target:await target(ctx.query,'AA B'),dx:12,dy:-9}),
    verify(a,b){
      assert.deepEqual(a.runs[0],{...b.runs[0],x:60,y:646});
      assert.deepEqual(a.runs.slice(1),b.runs.slice(1));
    }},
  {id:'KM1-007',file:'A',capture:captureText,
    async prepare(ctx) {
      await ctx.apply({operation:'setTextStyle',pageNumber:1,target:await target(ctx.query,'Italic'),start:0,end:6,style:{color:[.2,.4,.6],underline:true,strike:true}});
    },
    edit:async(_,ctx)=>({operation:'clearTextStyle',pageNumber:1,target:await target(ctx.query,'Italic'),start:1,end:4}),
    verify(a,b) {
      assert.deepEqual(a.runs.slice(3,6).map(r=>r.text),['I','tal','ic']);
      const prior=b.runs[3].style.color;
      assert.deepEqual(a.runs[3].style.color,prior);
      assert.deepEqual(a.runs[5].style.color,prior);
      assert.deepEqual(a.runs[4].style.color,[.12,.29,.58]);
      assert.deepEqual(a.runs.slice(6),b.runs.slice(4));
    }},
  {id:'KM1-021',file:9,edit:{operation:'setPageLabelRange',pageNumber:3,style:'D',prefix:'Gate-',start:7},
    verify(a,b){
      assert.deepEqual(labels(a),['i','ii','Gate-7','CAL-8','CAL-9','CAL-10']);
      assert.deepEqual(a.pages.map(({label,...row})=>row),b.pages.map(({label,...row})=>row));
    }},
  {id:'KM1-022',file:9,edit:{operation:'deletePageLabelRange',pageNumber:3},
    verify(a,b){
      assert.deepEqual(labels(a),['i','ii','iii','CAL-8','CAL-9','CAL-10']);
      assert.deepEqual(a.pages.slice(3),b.pages.slice(3));
    }},
  {id:'KM1-023',file:49,edit:(_,ctx)=>({operation:'setPageBackground',pageNumber:1,...artwork(ctx)}),
    verify(a,b) {
      assert.equal(a.pages[0].operations[0].ops.filter(op=>op[1]==='Do').length,1);
      assert.deepEqual(a.pages[0].operations.slice(1),b.pages[0].operations);
      assert.deepEqual(a.pages.slice(1),b.pages.slice(1));
    }},
  {id:'KM1-024',file:10,capture:capturePage,edit:{operation:'setPagePresentation',pageNumber:1,duration:3,transition:{style:'Dissolve',duration:1.5}},
    verify(a,b) {
      assert.equal(a.entries.Dur,3);
      assert.equal(a.entries.Trans.entries.S.value,'Dissolve');
      assert.equal(a.entries.Trans.entries.D,1.5);
      assert.deepEqual(a.pages,b.pages);
    }},
  {id:'KM1-025',file:15,capture:tabs,edit:b=>({operation:'setPageTabOrder',pageNumber:1,mode:'W',widgetIds:widgets(b).reverse()}),
    verify(a,b) {
      assert.equal(a.tabs[0].mode,'W');
      assert.deepEqual(widgets(a),widgets(b).reverse());
      const links=s=>s.pages[0].notes.filter(n=>n.subtype==='Link');
      assert.ok(links(b).length);
      assert.deepEqual(links(a),links(b));
      // PDF 1.3 declares W, R, C and S on pages 2–5, but only the
      // promoted catalog can activate them. The declarations do not change.
      assert.deepEqual(a.tabs.slice(1).map(row=>row.mode),['W','R','C','S']);
      assert.deepEqual(a.tabs.slice(1).map(row=>row.declaredMode),b.tabs.slice(1).map(row=>row.declaredMode));
      assert.deepEqual(a.pages.slice(1),b.pages.slice(1));
    }},
  {id:'KM1-026',file:50,capture:captureNames,edit:dest,
    verify(a,b) {
      assert.equal(a.names.length,1);
      assert.equal(a.names[0].name,name);
      assert.equal(a.names[0].pageNumber,2);
      assert.deepEqual(a.names[0].parameters,dest.parameters);
      assert.deepEqual(a.pages,b.pages);
    }},
  {id:'KM1-027',...named,reject:()=>[[remove,/referenced/]],edit:{operation:'batch',edits:[unlink,remove]},
    verify(a) {
      assert.deepEqual(a.names,[]);
      assert.equal(a.pages[0].notes[0].destination.pageNumber,3);
    }},
  {id:'KM1-028',...named,edit:{operation:'updateNamedDestination',destinationName:name,pageNumber:3,fit:'XYZ',parameters:[50,115,1.5]},
    verify(a) {
      assert.equal(a.names[0].name,name);
      assert.equal(a.pages[0].notes[0].destination.destinationName,name);
      assert.equal(a.pages[0].notes[0].destination.pageNumber,3);
      assert.deepEqual(a.pages[0].notes[0].destination.parameters,[50,115,1.5]);
    }},
  {id:'KM1-030',...outline,edit:b=>({operation:'deleteOutlineItem',outlineId:root(b).id}),verify(a,b) {
    assert.deepEqual(a.outline.map(row=>row.title),['Sibling']);
    checkSibling(a,b);
  }},
  {id:'KM1-031',...outline,edit:b=>({operation:'updateOutlineItem',outlineId:leaf(b).id,title:'Updated',pageNumber:3}),verify(a,b) {
    assert.deepEqual(a.outline.map(row=>row.title),['Root','Sibling']);
    assert.deepEqual(root(a).items.map(row=>row.title),['Updated']);
    assert.equal(root(a).items[0].pageNumber,3);
    assert.equal(root(a).items[0].ref,leaf(b).ref);
    checkSibling(a,b);
  }},
  {id:'KM1-032',...outline,edit:b=>({operation:'setOutlineItemOpen',outlineId:root(b).id,open:false}),verify(a,b) {
    assert.equal(root(a).count,-1);
    assert.equal(root(b).count,1);
    assert.deepEqual(leaf(a),leaf(b));
    checkSibling(a,b);
  }},
  {id:'KM1-033',...outline,reject:b=>[[{operation:'moveOutlineItem',outlineId:root(b).id,parentOutlineId:leaf(b).id},/descendant/]],
    edit:b=>({operation:'moveOutlineItem',outlineId:leaf(b).id,parentOutlineId:null,position:1}),
    verify(a,b) {
      assert.deepEqual(a.outline.map(row=>row.title),['Leaf','Root','Sibling']);
      assert.deepEqual(root(a).items,[]);
      assert.equal(leaf(a).pageNumber,2);
      checkSibling(a,b);
    }},
  {id:'KM4-026',file:9,capture:captureReader,edit:{operation:'setOpenView',pageNumber:3,zoom:1.6},verify(a,b) {
    assert.equal(a.openDestination.pageNumber,3);
    assert.equal(a.openDestination.parameters[2],1.6);
    assert.deepEqual(a.pages,b.pages);
  }},
  {id:'KM4-029',file:59,capture:captureReader,edit:{operation:'setViewerPreferences',printScaling:'None',centerWindow:true},verify(a,b) {
    assert.deepEqual(a.viewerPreferences,{...b.viewerPreferences,centerWindow:true,printScaling:'None'});
    assert.deepEqual(a.pages,b.pages);
  }},
];

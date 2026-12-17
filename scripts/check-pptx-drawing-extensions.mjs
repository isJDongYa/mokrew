import { Socket } from "node:net";
import { sourceFile, photo, display, crop, addHighResolutionPreview, inspectPixels } from "./pptx-picture-edit-data-fixture.mjs";
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync, readFileSync, writeFileSync} from 'node:fs';
import {basename,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync,zipSync} from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output=resolve(process.argv[3]??'dist/test-results/pptx-drawing-extensions');
const {createPptxDocumentSession}=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const hash=data=>createHash('sha256').update(data).digest('hex');
const evidence={build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),files:[]};
mkdirSync(output,{recursive:true});
const utf8=bytes=>Buffer.from(bytes).toString('utf8');
const slide=(doc,page=1)=>doc.ast().presentation.slides[page-1];
const detail=(doc,shapeId,page=1)=>doc.preview({view:'pptx-agent-ast',selector:{scope:'shape',page,shapeId,detail:true}}).pptx.shape;
const xml1='ppt/slides/slide1.xml',rel1='ppt/slides/_rels/slide1.xml.rels';
const fixture=(file,amend)=>{
  const data=readFileSync(join(fixtures,file));
  if(!amend)return data;
  const pkg=unzipSync(data);amend(pkg);
  return zipSync(pkg);
};
function exercise({file,amend,code,name,prepare,verify,check,onlySlide=false}) {
  const bytes=fixture(file,amend);
  if(amend)writeFileSync(join(output,name+'.pptx'),bytes);
  const source=unzipSync(bytes),doc=createPptxDocumentSession(name+'.pptx',bytes);
  const data=prepare(doc,source);
  const report={code,file,name,synthesized:!!amend,sha256:hash(bytes),data,outputs:[]};
  verify(doc,data);
  for(const archiveMode of ['full','incremental']) {
    const changed=doc.serialize({archiveMode});
    const destination=join(output,archiveMode+'-'+name+'.pptx');
    writeFileSync(destination,changed);
    const actual=readFileSync(destination),result=unzipSync(actual);
    const changedParts=[...new Set([...Object.keys(source),...Object.keys(result)])].filter(key=>
      !key.endsWith('/')&&(!source[key]||!result[key]||!Buffer.from(source[key]).equals(result[key])));
    if(onlySlide)assert.deepEqual(changedParts,[slide(doc).partPath]);
    check(result,source,data);
    const reopened=createPptxDocumentSession(destination,actual);
    try {verify(reopened,data)}finally{reopened.close()}
    report.outputs.push({archiveMode,file:basename(destination),sha256:hash(actual),changedParts});
  }
  doc.close();evidence.files.push(report);
  console.log(code,name);
}
const apply=(doc,cmd,before,after)=>{
  before();assert(doc.apply(cmd).changed);after();
  assert(doc.undo());before();assert(doc.redo());after();
};
const move=(doc,shapeId,bounds,rotation)=>({kind:'presentation.setShapeTransform',slideId:slide(doc).id,shapeId,bounds,rotation});
const mediaExt=xml=>xml.match(/<p14:media(?:\s[^>]*)?><p14:extLst>[^]*?<\/p14:extLst><\/p14:media>/u)?.[0];
exercise({code:'MX-008',file:'powerpoint-interop/V015-h264-color-card-poster.pptx',name:'caption-siblings',onlySlide:true,
  prepare(doc,source) {
    const ext=mediaExt(utf8(source[xml1]));assert.match(ext,/p173:tracksInfo/u);
    const title=()=>slide(doc).elements.find(item=>item.id==='2').text;
    const initial=title(),final='Review '+initial;
    apply(doc,{kind:'presentation.replaceText',slideId:slide(doc).id,search:initial,replacement:final,matchCase:true},
      ()=>assert.equal(title(),initial),()=>assert.equal(title(),final));
    return {ext:hash(ext),final};
  },
  verify(doc,{final}) {assert.equal(slide(doc).elements.find(item=>item.id==='2').text,final)},
  check(pkg,original,{ext}) {assert.equal(hash(mediaExt(utf8(pkg[xml1]))),ext)}
});
const ink='pptx-68-editable-ink-and-show-annotations.pptx';
const extA='<p14:extLst><p:ext uri="urn:preserve:one"><t:a xmlns:t="urn:content"/></p:ext><p:ext uri="urn:preserve:two"><t:b xmlns:t="urn:content"/></p:ext></p14:extLst>';
const local={x:145000,y:255000,width:660000,height:880000};
const authored={x:5900000,y:4400000,width:3900000,height:1420000};
const groupGeometry='<a:xfrm rot="900000"><a:off x="2200000" y="1800000"/><a:ext cx="3200000" cy="2800000"/><a:chOff x="100000" y="200000"/><a:chExt cx="1600000" cy="1400000"/></a:xfrm>';
function contentFixture(pkg) {
  const xml=utf8(pkg[xml1]),fallback=xml.match(/<mc:AlternateContent(?:(?!<\/mc:AlternateContent>)[^])*?<p:contentPart r:id="rIdAuthoredInk"[^]*?<\/mc:AlternateContent>/u)?.[0];
  assert(fallback);
  const placement='<a:off x="145000" y="255000"/><a:ext cx="660000" cy="880000"/>';
  const second=fallback.replace('rIdAuthoredInk','rIdOrdinary').replace('id="70"','id="71"').replace('Archived gate markings','Local XML')
    .replace('bwMode="auto"','bwMode="gray"').replace(/<p14:xfrm>[^]*?<\/p14:xfrm>/u,'<p14:xfrm rot="600000">'+placement+'</p14:xfrm>'+extA)
    .replace(/<mc:Fallback>[^]*?<\/mc:Fallback>/u,'<mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="71" name="XML fallback"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="600000">'+placement+'</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp></mc:Fallback>');
  const group='<p:grpSp xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:nvGrpSpPr><p:cNvPr id="72" name="Rotated group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>'+groupGeometry+'</p:grpSpPr>'+second+'</p:grpSp>';
  pkg[xml1]=Buffer.from(xml.replace(fallback,fallback+group));
  pkg[rel1]=Buffer.from(utf8(pkg[rel1]).replace('</Relationships>','<Relationship Id="rIdOrdinary" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../../customXml/item94.xml"/></Relationships>'));
  pkg['customXml/item94.xml']=Buffer.from('<t:source xmlns:t="urn:content">inline content</t:source>');
}
for(const shapeId of ['70','71'])exercise({code:'HX-09 MX-008 MX-020 MX-034 MX-036',file:ink,name:'content-'+shapeId,amend:contentFixture,onlySlide:true,
  prepare(doc) {
    const before=shapeId==='70'?authored:local;
    const after={...before,x:before.x+33000,y:before.y+55000};
    apply(doc,move(doc,shapeId,after,36),()=>assert.deepEqual(detail(doc,shapeId).bounds,before),()=>assert.deepEqual(detail(doc,shapeId).bounds,after));
    return {shapeId,before,after,center:[after.x+after.width/2,after.y+after.height/2],angle:36};
  },
  verify(doc,{after,angle}) {
    for(const id of ['70','71']) {
      const a=detail(doc,id),isInk=id==='70';
      assert.equal(a.type,isInk?'ink':'content-part');
      assert.equal(a.contentPart.nonVisualId,id);
      assert.equal(a.contentPart.bwMode,isInk?'auto':'gray');
      assert.equal(a.relationshipId,isInk?'rIdAuthoredInk':'rIdOrdinary');
      assert.equal(a.contentPart.targetMode,'Internal');
      assert.match(a.contentPart.relationshipType,/\/customXml$/u);
      if(!isInk) {
        assert.equal(a.partPath,'customXml/item94.xml');
        assert.deepEqual(a.contentPart.extensionUris,['urn:preserve:one','urn:preserve:two']);
      }else assert.equal(a.contentPart.contentType,'application/inkml+xml');
      assert.deepEqual(a.bounds,id===shapeId?after:isInk?authored:local);
      assert.equal(a.rotation??0,id===shapeId?angle:isInk?0:10);
    }
  },
  check(pkg,original,{after,angle}) {
    const xml=utf8(pkg[xml1]);assert(xml.includes(groupGeometry));assert(xml.includes(extA));
    const [ink,ordinary]=[...xml.matchAll(/<p:contentPart [^]*?<\/mc:Fallback>/gu)].map(match=>match[0]);
    assert(ink.includes('rIdAuthoredInkPreview'));assert(ordinary.includes('XML fallback'));
    for(const [id,fragment] of [['70',ink],['71',ordinary]]) {
      const choice=fragment.split('</p:contentPart>')[0];
      assert(!choice.includes('p:spPr'));assert.equal(choice.match(/<p14:xfrm/gu)?.length,1);
      if(id===shapeId)for(const tag of ['a','p14']) {
        const geom='<a:off x="'+after.x+'" y="'+after.y+'"/><a:ext cx="'+after.width+'" cy="'+after.height+'"/>';
        assert(fragment.includes('<'+tag+':xfrm rot="'+angle*60000+'">'+geom));
      }else assert(utf8(original[xml1]).includes(fragment));
    }
  }
});
const identities='comparison-36-opaque-mce-lexicals.pptx';
const originalId='{43E915BD-D56F-4FFC-92E9-DCEE75F6A4EF}';
for(const action of ['duplicateShape','pasteShapes','duplicateSlide'])exercise({
  code:'OX-072',file:identities,name:'creation-'+action,
  prepare(doc) {
    const get=()=>detail(doc,'2');
    assert.equal(get().drawingCreationId,originalId);
    const before=get().bounds,after={...before,x:before.x+20000};
    apply(doc,move(doc,'2',after),()=>assert.deepEqual(get().bounds,before),()=>{
      assert.deepEqual(get().bounds,after);assert.equal(get().drawingCreationId,originalId);
    });
    const slideId=slide(doc).id,ids=()=>slide(doc).elements.map(item=>item.id),orig=ids();
    const copy=action==='pasteShapes'?{sameDocument:true,dataBase64:doc.preview({view:'shape-clipboard',slideId,shapeIds:['2']}).dataBase64}
      :action==='duplicateShape'?{shapeId:'2'}:{position:1};
    let created;
    const page=action==='duplicateSlide'?2:1;
    const count=doc.ast().presentation.slides.length;
    const absent=()=>{assert.deepEqual(ids(),orig);assert.equal(doc.ast().presentation.slides.length,count)};
    const present=()=>{
      const id=page===2?'2':ids().find(value=>!orig.includes(value));assert(id);
      const guid=detail(doc,id,page).drawingCreationId;
      assert.match(guid,/^\{[A-F0-9-]{36}\}$/u);assert.notEqual(guid,originalId);
      assert.equal(get().drawingCreationId,originalId);
      created??={id,guid};assert.deepEqual(created,{id,guid});
    };
    apply(doc,{kind:'presentation.'+action,slideId,...copy},absent,present);
    return {created,page,after,originalId};
  },
  verify(doc,{after,created,page}) {
    assert.deepEqual(detail(doc,'2').bounds,after);
    assert.equal(detail(doc,'2').drawingCreationId,originalId);
    assert.equal(detail(doc,created.id,page).drawingCreationId,created.guid);
    const ids=doc.ast().presentation.slides.flatMap(s=>s.elements.map(item=>item.drawingCreationId).filter(Boolean));
    assert.equal(new Set(ids).size,ids.length);
  },
  check(pkg,original,{created}) {
    const xml=Object.keys(pkg).filter(k=>k.endsWith('.xml')).map(k=>utf8(pkg[k])).join('');
    const count=(contents,id)=>contents.split('id="'+id+'"').length-1;
    const authored=count(utf8(original['package/hall/inspection.xml']),originalId);
    // P022 also carries parallel inactive choices of the title.
    assert.equal(count(xml,originalId),authored);
    assert.equal(count(xml,created.guid),action==='duplicateSlide'?authored:1);
  }
});
const order='pptx-27-decorative-reading-order-and-group-layers.pptx';
exercise({code:'OX-091',file:order,name:'decorative-and-alt',
  prepare(doc) {
    const alt='On the path at gate A';
    const a=()=>detail(doc,'23'),b=()=>detail(doc,'58',2),description=b().description;
    assert.equal(a().decorative,true);assert.equal(a().description,undefined);
    assert.equal(b().decorative,false);assert.match(description,/Gate A/u);
    apply(doc,{kind:'presentation.setShapeAltText',slideId:slide(doc).id,shapeId:'23',description:alt},
      ()=>assert.equal(a().description,undefined),()=>{assert.equal(a().description,alt);assert.equal(a().decorative,true)});
    apply(doc,{kind:'presentation.setShapeDecorative',slideId:slide(doc,2).id,shapeId:'58',decorative:true},
      ()=>assert.equal(b().decorative,false),()=>{assert.equal(b().decorative,true);assert.equal(b().description,description)});
    return {alt,description};
  },
  verify(doc,{alt,description}) {
    for(const [id,page,value] of [['23',1,alt],['58',2,description]]) {
      const e=detail(doc,id,page);
      assert.equal(e.description,value);assert.equal(e.decorative,true);
    }
  },
  check(pkg,original,{alt,description}) {
    for(const [page,descriptionValue] of [[1,alt],[2,description]]) {
      const xml=utf8(pkg['ppt/slides/slide'+page+'.xml']);
      const identity=xml.match(/<p:cNvPr [^>]*descr="[^>]*?[^]*?<\/p:cNvPr>/gu)?.find(match=>match.includes(descriptionValue));
      assert.match(identity,/decorative[^>]*val="(?:1|true)"/u);
    }
  }
});
const imageSettings=doc=>doc.preview({view:'pptx-agent-ast',selector:{scope:'overview',detail:true}}).pptx.imageSettings;
const nudge=(doc,id)=>{
  const current=()=>detail(doc,id).bounds;
  const start=current(),after={...start,x:start.x+12000};
  apply(doc,move(doc,id,after),()=>assert.deepEqual(current(),start),()=>assert.deepEqual(current(),after));
  return {shapeId:id,bounds:after};
};
const unchangedProperties=(pkg,source)=>assert.deepEqual(pkg['ppt/presProps.xml'],source['ppt/presProps.xml']);
exercise({code:'MX-005 MX-006',file:'comparison-32-e240.pptx',name:'disabled-autocompression',onlySlide:true,
  prepare(doc) {return {...nudge(doc,'2'),settings:imageSettings(doc)}},
  verify(doc,{bounds}) {
    assert.deepEqual(detail(doc,'2').bounds,bounds);
    assert.deepEqual(imageSettings(doc),{autoCompressPictures:false,defaultImageDpi:0,discardImageEditData:false});
  },check:unchangedProperties
});
const icon='pptx-26-icon-paint-and-shared-vector-resources.pptx';
exercise({code:'OX-012',file:icon,name:'vector-default-dpi',onlySlide:true,
  prepare(doc) {return {...nudge(doc,'6'),settings:detail(doc,'6').imageSettings}},
  verify(doc,{bounds}) {
    const target=detail(doc,'6'),{useLocalDpi,compressionDpi,compressionSource}=target.imageSettings;
    assert.deepEqual(target.bounds,bounds);
    assert.deepEqual([useLocalDpi,compressionSource,compressionDpi],[false,'document',32767]);
    assert(target.pictureSources.vector.resourceId.endsWith('.svg'));
    assert.equal(detail(doc,'9').imageSettings.useLocalDpi,undefined);
  },
  check(pkg,source) {
    unchangedProperties(pkg,source);
    assert.equal(utf8(pkg[xml1]).match(/<a14:useLocalDpi val="0"/gu).length,1);
  }
});

const xml2='ppt/slides/slide2.xml',rel2='ppt/slides/_rels/slide2.xml.rels';
const srcId='rIdOriginalBitmap',imgProps=xml=>xml.match(/<a14:imgProps>[^]*?<\/a14:imgProps>/u)?.[0].replaceAll(' />','/>');
const blank={left:0,right:0,top:0,bottom:0};
const rend=doc=>detail(doc,'5',2);
const resolution=shape=>{
  const {sourceDpi}=shape.imageSettings;
  assert.equal(Math.round(sourceDpi.x),300);
  assert.equal(Math.round(sourceDpi.y),250);
  assert.deepEqual(shape.naturalSize,{width:2011684,height:1609265});
};
for(const op of ['crop','replace'])exercise({code:'HX-13 OX-008',file:sourceFile,name:'rendition-'+op,
  prepare(doc,source) {
    const before=()=>{
      const shape=rend(doc),{embedded,original}=shape.pictureSources;
      assert.equal(shape.resourceId,display);
      assert.deepEqual([embedded.resourceId,original.resourceId],[display,photo]);
      for(const file of [display,photo])assert.equal(hash(doc.readPreviewResource(file).bytes),hash(source[file]));
      assert.notEqual(hash(source[display]),hash(source[photo]));
      assert.deepEqual(shape.crop,blank);
      resolution(shape);
    };
    const target={slideId:'257',shapeId:'5'};
    const replacement='ppt/media/route-fallback.png';
    const cmd=op==='crop'?{kind:'presentation.setImageCrop',...target,crop}:
      {kind:'presentation.replaceImage',...target,imageResourceId:replacement};
    apply(doc,cmd,before,()=>{
      const shape=rend(doc);
      if(op==='crop')assert.deepEqual(shape.crop,crop);
      else assert.equal(shape.pictureSources.original,undefined);
    });
    return {display:hash(source[display]),photo:hash(source[photo]),replacement:hash(source[replacement]),effect:imgProps(utf8(source[xml2]))};
  },
  verify(doc,data) {
    const a=rend(doc);
    assert.equal(hash(doc.readPreviewResource(a.resourceId).bytes),op==='crop'?data.display:data.replacement);
    if(op==='crop') {
      assert.equal(a.pictureSources.original.resourceId,photo);
      assert.equal(hash(doc.readPreviewResource(photo).bytes),data.photo);
      assert.deepEqual(a.crop,crop);resolution(a);
    }else assert.equal(a.pictureSources.original,undefined);
  },
  check(pkg,source,{effect}) {
    assert.match(effect,/saturation sat="75000"/u);
    assert.equal(imgProps(utf8(pkg[xml2])),op==='crop'?effect:undefined);
    assert.equal(utf8(pkg[rel2]).includes(srcId),op==='crop');
    for(const k of [display,photo])assert.deepEqual(pkg[k],op==='crop'?source[k]:undefined);
    if(op==='crop')assert.deepEqual(pkg[rel2],source[rel2]);
    unchangedProperties(pkg,source);
  }
});

for(const [choice,automatic] of [['0',true],['1',true],['default',true],['0',false]])exercise({
  code:'MX-005 OX-012',file:sourceFile,name:'dpi-'+choice+'-'+automatic,
  amend(pkg) {
    const props='ppt/presProps.xml',pr='ppt/presentation.xml';
    pkg[props]=Buffer.from(utf8(pkg[props]).replace('defaultImageDpi val="32767"','defaultImageDpi val="150"'));
    pkg[pr]=Buffer.from(utf8(pkg[pr]).replace(/(<p:presentation\b[^>]*?)>/u,match=>match.replace(/ autoCompressPictures="[^"]*"/u,'').slice(0,-1)+' autoCompressPictures="'+Number(automatic)+'">'));
    const ext='<a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"><a14:useLocalDpi'+(choice==='default'?'':' val="'+choice+'"')+'/></a:ext>';
    pkg[xml2]=Buffer.from(utf8(pkg[xml2]).replace('<a:blip r:embed="R08ea54865ce7408f">','<a:blip cstate="print" r:embed="R08ea54865ce7408f">')
      .replace('</a14:imgProps></a:ext>','</a14:imgProps></a:ext>'+ext));
  },
  prepare(doc) {
    apply(doc,{kind:'presentation.setImageCrop',slideId:'257',shapeId:'5',crop},
      ()=>assert.deepEqual(rend(doc).crop,blank),()=>assert.deepEqual(rend(doc).crop,crop));
    return {settings:rend(doc).imageSettings};
  },
  verify(doc,{settings}) {
    const a=rend(doc);
    resolution(a);assert.deepEqual(a.imageSettings,settings);
    const fromDocument=automatic&&choice==='0';
    assert.deepEqual([settings.useLocalDpi,settings.autoCompressPictures,settings.defaultImageDpi,settings.compressionState],
      [choice!=='0',automatic,150,'print']);
    assert.equal(settings.compressionSource,fromDocument?'document':'local');
    assert.equal(settings.compressionDpi,fromDocument?150:undefined);
  },
  check(pkg,source) {
    unchangedProperties(pkg,source);
    assert.deepEqual(pkg[photo],source[photo]);assert.deepEqual(pkg[display],source[display]);
  }
});
const url='https://source.invalid/slides/harbor';
const originalConnect=Socket.prototype.connect, originalFetch=globalThis.fetch;
let networkAttempts=0;
try {
  const offline=()=>{networkAttempts++;throw new Error('Unexpected network request during an offline picture operation')};
  Socket.prototype.connect=offline;globalThis.fetch=offline;
  for(const mode of ['Internal','External'])exercise({
    code:'OX-077',file:icon,name:'attribution-'+mode,onlySlide:true,
    amend(pkg) {
      const ext='<a:ext uri="urn:fixture:attribution"><a1611:picAttrSrcUrl xmlns:a1611="http://schemas.microsoft.com/office/drawing/2016/11/main" r:id="rIdAttribution"/></a:ext>';
      pkg[xml1]=Buffer.from(utf8(pkg[xml1]).replace('<a:blip r:embed="rIdGateBitmap"><a:extLst>','<a:blip r:embed="rIdGateBitmap"><a:extLst>'+ext));
      const internal=mode==='Internal';
      const type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'+(internal?'customXml':'hyperlink');
      const target=internal?'../../customXml/item98.xml':url;
      if(internal)pkg['customXml/item98.xml']=Buffer.from('<source xmlns="urn:fixture:attribution">'+url+'</source>');
      pkg[rel1]=Buffer.from(utf8(pkg[rel1]).replace('</Relationships>','<Relationship Id="rIdAttribution" Type="'+type+'" Target="'+target+'" TargetMode="'+mode+'"/></Relationships>'));
    },
    prepare(doc) {
      const attribution=detail(doc,'6').pictureAttribution;
      doc.preview({view:'pptx-agent-page',selector:{page:1,width:320}});
      return {...nudge(doc,'6'),attribution};
    },
    verify(doc,{bounds,attribution}) {
      const p=detail(doc,'6');assert.deepEqual(p.bounds,bounds);
      assert.deepEqual(p.pictureAttribution,attribution);
      assert.equal(attribution.address,url);assert.equal(attribution.targetMode,mode);
      assert.equal(attribution.partPath,mode==='Internal'?'customXml/item98.xml':undefined);
      assert.equal(attribution.relationshipId,'rIdAttribution');
      assert.equal(detail(doc,'9').pictureAttribution,undefined);
      assert.equal(networkAttempts,0);
    },
    check(pkg,source) {
      assert.match(utf8(pkg[xml1]),/<a1611:picAttrSrcUrl [^>]+r:id="rIdAttribution"/u);
      assert.deepEqual(pkg[rel1],source[rel1]);
    }
  });
} finally {Socket.prototype.connect=originalConnect;globalThis.fetch=originalFetch}
evidence.offlineNetworkAttempts=networkAttempts;
for(const [flag,override] of [[true,undefined],[false,undefined],[true,false],[false,true]]) {
  const discard=override??flag;
  exercise({
    code:'MX-006 HX-13 OX-008',file:sourceFile,name:'compression-'+flag+'-'+(override??'default'),
    amend(pkg) {addHighResolutionPreview(pkg,flag)},
    prepare(doc,source) {
      const settings={mode:'quality',quality:65,ppi:150,...(override===undefined?{}:{discardImageEditData:override})};
      const options={view:'presentation-compression',settings};
      const result=doc.preview(options);
      assert.equal(imageSettings(doc).discardImageEditData,flag);
      assert.equal(result.state,'ready');assert.equal(result.images.length,1);
      const [image]=result.images;
      assert.equal(image.discardOriginal,discard);assert.equal(image.removeCrop,discard);
      assert.throws(()=>doc.preview({...options,output:'apply',confirmation:'stale'}),/重新试算/u);
      const {commands}=doc.preview({...options,output:'apply',confirmation:result.confirmation});
      assert.deepEqual(commands.map(c=>c.kind),discard?['presentation.replaceImage','presentation.setImageCrop']:['presentation.replaceImage']);
      const initial=()=>{
        const a=rend(doc);assert.equal(a.resourceId,display);assert.deepEqual(a.crop,crop);assert.equal(a.pictureSources.original.resourceId,photo);
      };
      apply(doc,{kind:'document.batch',commands},initial,()=>{
        const a=rend(doc);assert.notEqual(a.resourceId,display);
        assert.equal(!!a.pictureSources.original,!discard);assert.deepEqual(a.crop,discard?blank:crop);
      });
      return {settings,flag,discard,image,oldSource:hash(source[photo]),resourceId:rend(doc).resourceId,before:result.before,after:result.after};
    },
    verify(doc,{resourceId,flag}) {
      const a=rend(doc);assert.equal(a.resourceId,resourceId);
      assert.equal(imageSettings(doc).discardImageEditData,flag);
      assert.equal(a.pictureSources.original?.resourceId,discard?undefined:photo);
      assert.deepEqual(a.crop,discard?blank:crop);
    },
    check(pkg,source) {
      unchangedProperties(pkg,source);
      assert.equal(imgProps(utf8(pkg[xml2])),discard?undefined:imgProps(utf8(source[xml2])));
      assert.equal(utf8(pkg[rel2]).includes(srcId),!discard);
      assert.deepEqual(pkg[photo],discard?undefined:source[photo]);
      assert.equal(pkg[display],undefined);
      assert.equal(Object.values(pkg).some(bytes=>hash(bytes)===hash(source[photo])),!discard);
    }
  });
  const record=evidence.files.at(-1);
  for(const result of record.outputs) {
    const bytes=readFileSync(join(output,result.file));
    result.pixels=await inspectPixels(bytes,record.data.resourceId,discard);
    assert.equal(result.pixels.width,record.data.image.width);
    assert.equal(result.pixels.height,record.data.image.height);
  }
}
writeFileSync(join(output,'drawing-extensions.json'),JSON.stringify(evidence,null,2)+'\n');
console.log(evidence.files.length+' drawing extension cases passed, two saves and reopens each.');

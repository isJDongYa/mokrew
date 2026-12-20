import {element} from './dom.js';
import {officeLabel,object,records,stringValue,type Fields} from './office-ribbon.js';
import {prepareSheetOutput} from './sheet-print-output.js';
import {exportSlideObjectImage} from './slide-picture-resources.js';
import type {Workbench} from './web.js';
import type {OfficeFile} from './office-workbench.js';

type Source={id:string;format:string;revision:number;name:string};
type RenderWord=(word:Fields,viewport:HTMLElement)=>HTMLElement[];
async function base64(data:Blob) {
  const bytes=new Uint8Array(await data.arrayBuffer());
  let binary='';
  for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.subarray(i,i+8192));
  return btoa(binary);
}

// This print-only viewport is detached from the target document's paper,
// history, selection and resource cache. Resolve media against the source ID.
async function wordPages(word:Fields,renderWord:RenderWord,resource:(id:string)=>Promise<string>,signal:AbortSignal) {
  const host=element('div','document-body');
  host.setAttribute('aria-hidden','true');
  host.inert=true;
  Object.assign(host.style,{position:'fixed',left:'-30000px',top:'0',width:'1400px',height:'1600px',pointerEvents:'none'});
  document.body.append(host);
  const files=[];
  try {
    const pages=renderWord(word,host);
    if(!pages.length||pages.length>64)throw new RangeError('Word 打印页数量应为 1 至 64。');
    const tray=element('div','document-pages');
    tray.dataset.wordPages='';
    host.append(tray);
    for(const [index,paper] of pages.entries()){
      signal.throwIfAborted();
      paper.dataset.documentPage=String(index+1);
      tray.append(paper);
      for(const image of paper.querySelectorAll<HTMLImageElement>('img[data-word-page-image]')){
        try { image.src=await resource(image.dataset.wordPageImage!) }
        catch(error) {
          if(!image.dataset.wordPageImageFallback)throw error;
          image.src=await resource(image.dataset.wordPageImageFallback);
        }
        await image.decode();
      }
      paper.style.blockSize=paper.style.minBlockSize;
      paper.style.margin='0';
      paper.style.boxShadow='none';
      paper.style.overflow='hidden';
      await document.fonts.ready;
      const blob=await exportSlideObjectImage(paper,paper,2);
      files.push({base64:await base64(blob),width:parseFloat(paper.style.inlineSize)*.75,height:parseFloat(paper.style.minBlockSize)*.75});
      paper.remove();
    }
  } finally {host.remove()}
  return files;
}

export async function projectOfficePages(app:Workbench,scope:Fields,file:OfficeFile,editor:boolean,renderWord:RenderWord,signal:AbortSignal){
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const source=await app.api<Source>('document.open',{...scope,path:file.path,editor},signal);
  if(!['docx','xlsx','pptx'].includes(source.format))throw new Error(t('请选择 Word、Excel 或 PowerPoint 文件。','Choose a Word, Excel or PowerPoint file.'));
  const context={...scope,id:source.id};
  const review=(current:Source)=>{
    if (current.id!==source.id||current.revision!==source.revision)throw new Error(t('来源已修改，请重新选择。','The source changed. Select it again.'));
  };
  const read=async(fields:Fields)=>{
    const result=await app.api<{document:Source;content:Fields}>('document.preview',{...context,...fields},signal);
    review(result.document);
    return result.content;
  };
  const resource=async(id:string)=>{
    const asset=await app.api<{mime:string;base64:string}>('document.resource',{...context,resource:id.replace(/^echo-resource:/u,''),revision:source.revision},signal);
    return 'data:'+asset.mime+';base64,'+asset.base64;
  };
  const projection=await read({view:'workbench',...(source.format==='docx'?{reviewMode:'final'}:{})});
  const files:{base64:string;width:number;height:number}[]=[];
  const details:string[]=[];
  if(source.format==='docx'){
    files.push(...await wordPages(object(projection.word),renderWord,resource,signal));
    details.push(t('Word 打印分页','Word print pages'));
  } else if(source.format==='xlsx') {
    const visible=records(object(projection.workbook).sheets).filter(s=>s.state!=='hidden'&&s.state!=='veryHidden'&&(!s.kind||s.kind==='worksheet'));
    if(!visible.length)throw new Error(t('没有可打印的工作表。','No printable sheets.'));
    const pages=await prepareSheetOutput({name:file.name,pages:[],scope:'workbook',current:visible[0]!,visible,
      read:async fields=>{
        const page=await read(fields);
        if(Number(page.count)>64||details.length>=64)throw new Error(t('每份最多导入 64 页。','Import up to 64 pages per file.'));
        const sheet=visible.find(s=>s.id===fields.sheet);
        const first=object(page.gridStart),last=object(page.gridEnd);
        const range=first.row===undefined?'':' · R'+first.row+'C'+first.column+'–R'+last.row+'C'+last.column;
        details.push(stringValue(sheet?.name)+' '+page.index+'/'+page.count+range+' · '+Math.round(Number(page.scale)*100)+'%');
        return page;
      },resource,t,signal},{scope:'workbook',format:'scan',color:'color',scale:2},signal);
    for(const page of pages)files.push({base64:page.image!.split(',')[1]!,width:page.width*.75,height:page.height*.75});
  } else {
    const presentation=object(projection.presentation),size=object(presentation.slideSize);
    const slides=records(presentation.slides);
    const width=Number(size.width)/12700,height=Number(size.height)/12700;
    if(!slides.length||slides.length>64)throw new RangeError(t('每份选择 1 至 64 张幻灯片。','Use a presentation with 1–64 slides.'));
    const limitations=new Set<string>();
    for(const slide of slides) {
      const output=await read({view:'presentation-print-page',snapshot:projection.snapshot,slideId:slide.id});
      if(output.snapshot!==projection.snapshot||output.slideId!==slide.id||!output.base64)throw new Error(t('幻灯片打印快照已变化。','Slide print snapshot changed.'));
      files.push({base64:stringValue(output.base64),width,height});
      if(Array.isArray(output.limitations))for(const item of output.limitations)limitations.add(String(item));
    }
    details.push(t('幻灯片静态打印画面','Static slide print pages'),...limitations);
  }
  review(await app.api<Source>('document.status',context,signal));
  return {input:{kind:'office',name:file.name,files},details:details.join(' · ')};
}

import {basename,dirname,extname,join} from 'node:path';
import type {FileEnvironment} from '@mokrew/contracts/environment';
import {record,string} from '@mokrew/contracts/schema';

type Resource={mime:string;base64:string};
const supported=new Map([
  ['image/png',['.png']],['image/jpeg',['.jpg','.jpeg']],['image/gif',['.gif']],
  ['image/tiff',['.tif','.tiff']],['image/webp',['.webp']],['image/bmp',['.bmp']],['image/svg+xml',['.svg']],
]);

function imageBytes(item:Record<string,unknown>,asset:Resource,extension:string) {
  if(!supported.has(asset.mime))throw new Error('只可导出正文中的图片资源。');
  if(item.raster===undefined){
    if(!supported.get(asset.mime)?.includes(extension))throw new Error('图片原格式与扩展名不一致。');
    return Buffer.from(asset.base64,'base64');
  }
  const bytes=Buffer.from(string(item.raster,'图片像素'),'base64');
  const png=extension==='.png'&&bytes.length>32&&bytes.subarray(0,8).toString('hex')==='89504e470d0a1a0a'
    &&bytes.subarray(-8).toString('hex')==='49454e44ae426082';
  const jpeg=['.jpg','.jpeg'].includes(extension)&&bytes.subarray(0,3).toString('hex')==='ffd8ff'
    &&bytes.subarray(-2).toString('hex')==='ffd9';
  if(!png&&!jpeg)throw new Error('导出图片格式应为 PNG 或 JPEG，且与扩展名相符。');
  return bytes;
}

// The document session remains read-only throughout export. Resolve the original
// media against that revision, including when a raster preview was supplied.
export async function saveWordPictures(files:FileEnvironment,target:string,request:Record<string,unknown>,
  authorize:(path:string)=>string,read:(id:string)=>Promise<Resource>,verify:()=>void){
  verify();
  const directory=request.directory===true,items=request.pictures;
  if(!Array.isArray(items)||!items.length||!directory&&items.length!==1)throw new Error('请选择要导出的图片。');
  const folder=directory?target:dirname(target);
  if(!files.statSync(folder).isDirectory())throw new Error('请选择输出目录。');
  const resources=new Map<string,Resource>(),destinations=new Set<string>();
  const plan:{path:string;bytes:Buffer}[]=[];
  for(const value of items){
    verify();
    const item=record(value),source=string(item.resource,'图片资源');
    const name=directory?string(item.name,'图片名称'):basename(target);
    if(!name||name!==basename(name)||/[\\/:\x00-\x1f\x7f]/u.test(name)||name==='.'||name==='..')throw new Error('请使用有效的图片名称。');
    const ext=extname(name);
    const image=resources.get(source)??await read(source);
    resources.set(source,image);
    const bytes=imageBytes(item,image,ext.toLowerCase());
    let index=1;
    for(;;){
      const next=index===1?name:name.slice(0,-ext.length)+'-'+index+ext;
      const path=authorize(join(folder,next));
      const key=path.normalize('NFC').toLowerCase();
      if(!destinations.has(key)&&!files.existsSync(path)){
        destinations.add(key);plan.push({path,bytes});break;
      }
      ++index;
    }
  }
  verify();
  const created:typeof plan=[];
  try{
    for(const item of plan){
      verify();
      files.atomicWriteNew(item.path,item.bytes);
      created.push(item);
    }
  }catch(error){
    for(const item of created.reverse())try{
      if(item.bytes.equals(files.readFileSync(item.path)))files.unlinkSync(item.path);
    }catch{}
    throw error;
  }
  return {paths:plan.map(item=>item.path)};
}

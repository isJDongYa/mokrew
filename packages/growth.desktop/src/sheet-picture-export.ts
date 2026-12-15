import {readdir,writeFile} from 'node:fs/promises';
import {join,extname} from 'node:path';

type ExportFile={name:string;bytes:Uint8Array};
const prefixes:Record<string,string>={
  pdf:'255044462d',png:'89504e470d0a1a0a',gif:'47494638',jpg:'ffd8ff',jpeg:'ffd8ff',bmp:'424d',ico:'00000100',
  xbm:'23646566696e6520',xpm:'2f2a2058504d202a2f',webp:'52494646',
};
const canonical=(name:string)=>name.normalize('NFC').toLowerCase();

export function checkPictureExport(input:unknown):ExportFile[]{
  if(!Array.isArray(input)||!input.length||input.length>500)throw Error('请选择 1 到 500 个文件');
  const names=new Set<string>();
  let size=0;
  for(const {name,bytes} of input){
    if(typeof name!=='string'||name.startsWith('.')||name.trim()!==name||Buffer.byteLength(name)>240||
      /[\\/:?*"<>|\x00-\x1f]/u.test(name)||/^(?:con|prn|nul|aux|lpt\d|com\d)\./iu.test(name))
      throw Error('无效的图片文件名');
    if(names.has(canonical(name)))throw Error('文件名重复 · '+name);
    names.add(canonical(name));
    if(!(bytes instanceof Uint8Array)||(size+=bytes.byteLength)>128*1024*1024)throw Error('请分批导出，每批最多 128 MiB');
    const extension=extname(name).slice(1).toLowerCase();
    const prefix=prefixes[extension];
    if(!Object.hasOwn(prefixes,extension)||!prefix||!Buffer.from(bytes.subarray(0,12)).toString('hex').startsWith(prefix)||
      (extension==='webp'&&Buffer.from(bytes.subarray(8,12)).toString()!=='WEBP'))
      throw Error('格式与后缀不符 · '+name);
  }
  return input;
}

// The renderer supplies no directory. Only a user-picked native folder reaches here.
export async function savePictureFiles(directory:string,files:ExportFile[]){
  const existing=new Set((await readdir(directory)).map(canonical));
  const conflicts=files.filter(file=>existing.has(canonical(file.name))).map(file=>file.name);
  if(conflicts.length)return {directory,conflicts,saved:[]};
  const saved:string[]=[];
  for(const {name,bytes} of files){
    try{
      await writeFile(join(directory,name),bytes,{flag:'wx'});
      saved.push(name);
    }catch(error){
      return {directory,saved,conflicts:[],error:name+' · '+(error as NodeJS.ErrnoException).code};
    }
  }
  return {directory,saved,conflicts};
}

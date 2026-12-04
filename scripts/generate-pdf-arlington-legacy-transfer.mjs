import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const output=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-legacy-transfer');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const writer=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {writePdfWithFullCrossReference}=await import(pathToFileURL(writer).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const sha=data=>createHash('sha256').update(data).digest('hex');
const fill=[.2,.4,.6],stroke=[.4,.2,.8],textColor=[.66,.12,.52];

function chart(version) {
    const objects=[];
    const add=value=>{
        const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value});
        return ref;
    };
    const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
    const stream=(data,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
    const catalog=add(null),pages=add(null),page=add(null);
    const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name('Courier'),FontBBox:[-23,-250,715,805],
        Flags:33,ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51}));
    const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),Encoding:name('WinAnsiEncoding'),
        FontDescriptor:descriptor,FirstChar:32,LastChar:126,Widths:Array(95).fill(600)}));
    const transferTable=Buffer.from(Array.from({length:256},(_,index)=>255-index));
    const inverse=stream(transferTable,{FunctionType:0,Domain:[0,1],Range:[0,1],Size:[256],BitsPerSample:8,Order:1});
    const invert=add(dict({Type:name('ExtGState'),TR:inverse}));
    const reset=add(dict({Type:name('ExtGState'),TR:name('Identity')}));
    const graphics={Invert:invert,Reset:reset};
    const cases=[
        {label:'Baseline',transfer:'none'},
        {label:'TR sample',transfer:'invert'},
        {label:'After Q',transfer:'none'},
        {label:'Inner Identity',transfer:'none'},
        {label:'Nested Q',transfer:'invert'},
        {label:'Final Q',transfer:'none'},
    ];
    if (version==='1.3') {
        const curve=dict({FunctionType:2,Domain:[0,1],Range:[0,1],C0:[0],C1:[1],N:2});
        const square=add(curve);
        const dark=add(dict({FunctionType:2,Domain:[0,1],Range:[0,1],C0:[0],C1:[0],N:1}));
        const calculator=stream('{ dup mul }',{FunctionType:4,Domain:[0,1],Range:[0,1]});
        graphics.Priority=add(dict({Type:name('ExtGState'),TR:inverse,TR2:square}));
        graphics.Platform=add(dict({Type:name('ExtGState'),TR:inverse,TR2:name('Default')}));
        graphics.Channels=add(dict({Type:name('ExtGState'),TR2:add([square,name('Identity'),inverse,dark])}));
        graphics.Power=add(dict({Type:name('ExtGState'),TR:curve}));
        graphics.Calculator=add(dict({Type:name('ExtGState'),TR:calculator}));
        cases.push({label:'TR2 priority',transfer:'square'},{label:'TR2 default',transfer:'none'},
            {label:'RGB components',transfer:'channels'},{label:'Exponential TR',transfer:'square'},
            {label:'Calculator TR',transfer:'square'});
    }
    const words=(text,x,y,size)=>`BT /F ${size} Tf ${x} ${y} Td (${text}) Tj ET\n`;
    const panel=(index,name)=>{
        const x=22+135*(index%3),y=243-68*Math.floor(index/3);
        const escapeIndex=index===1 || index===4;
        const instructions=`${x} ${y} 110 39 re B\n`+
            (escapeIndex?'q '+textColor.join(' ')+' rg '+words('Calibrate',x+14,y+15,14)+'Q\n':'');
        return {x,y,label:name,instructions};
    };
    const panels=cases.map((item,index)=>({...item,...panel(index,item.label)}));
    const instructions=panels.map(item=>item.instructions);
    const mediaBox=[0,0,418,344];
    let paint='1 g 0 0 418 344 re f .14 .23 .31 rg '+words('Press transfer curve chart',22,314,18)+
        fill.join(' ')+' rg '+stroke.join(' ')+' RG 4 w\n';
    paint+=instructions[0]+'q /Invert gs\n'+instructions[1]+'Q\n'+instructions[2]+
        'q /Invert gs q /Reset gs\n'+instructions[3]+'Q\n'+instructions[4]+'Q\n'+instructions[5];
    if (version==='1.3') {
        paint+='q /Priority gs\n'+instructions[6]+'Q\nq /Platform gs\n'+instructions[7]+
            'Q\nq /Channels gs\n'+instructions[8]+'Q\nq /Power gs\n'+instructions[9]+
            'Q\nq /Calculator gs\n'+instructions[10]+'Q\n';
    }
    paint+='.14 .23 .31 rg\n'+panels.map(item=>words(item.label,item.x,item.y-16,10)).join('');
    set(catalog,dict({Type:name('Catalog'),Pages:pages}));
    set(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
    set(page,dict({Type:name('Page'),Parent:pages,MediaBox:mediaBox,Resources:dict({Font:dict({F:font}),ExtGState:dict(graphics)}),
        Contents:stream(paint)}));
    const title='Press transfer curve chart '+version;
    const info=add(dict({Title:title,Creator:'mokrew test1'}));
    const id={kind:'hex-bytes',data:Buffer.from(sha(title).slice(0,32),'hex')};
    const bytes=writePdfWithFullCrossReference(objects,{Root:catalog,Info:info,ID:[id,id]},version);
    const filename='pdf'+version.replace('.','')+'-press-transfer-curve-chart.pdf';
    writeFileSync(join(output,filename),bytes);
    return {filename,version,sha256:sha(bytes),transferTableSha256:sha(transferTable),fill,stroke,textColor,
        panels:panels.map(({instructions,...item})=>item),source:'ISO 32000-1:2008, Table 58 and 10.4'};
}

mkdirSync(output,{recursive:true});
writeFileSync(join(output,'manifest.json'),JSON.stringify([chart('1.2'),chart('1.3')],null,2)+'\n');

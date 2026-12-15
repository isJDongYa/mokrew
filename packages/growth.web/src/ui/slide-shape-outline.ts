import { isSlideLineShape } from './slide-connector-controls.js';
import { numeric, object, type Fields, type Caption, type OfficeTools } from './office-ribbon.js';

const arrows: readonly [string,Caption][] = [
  ['none',['无箭头','No arrow']],['triangle',['三角形','Triangle']],['stealth',['燕尾形','Stealth']],
  ['diamond',['菱形','Diamond']],['oval',['椭圆','Oval']],['arrow',['开放箭头','Open arrow']],
];
const dashes: readonly [string,Caption][] = [
  ['solid',['实线','Solid']],['dot',['点线','Dot']],['dash',['短划线','Dash']],['lgDash',['长划线','Long dash']],
  ['dashDot',['点划线','Dash dot']],['lgDashDotDot',['长划双点线','Long dash dot dot']],
];

export function slideShapeOutline(tools:OfficeTools, shapes:readonly Fields[], apply:(line:Fields)=>Fields|undefined) {
  const enabled = shapes.length>0 && shapes.every(shape=>isSlideLineShape(shape) && !object(shape.locks).noChangeArrowheads);
  const line = object(shapes[0]?.line);
  const visible = shapes.length===1 && (line.kind==='none' || !shapes[0]?.line)
    ? {color:'#203864',kind:'solid', width:numeric(line.width)||1} : {};
  const end = (key:'headEnd'|'tailEnd',caption:Caption) => ({
    label:tools.label(caption), disabled:!enabled, run:()=>{},
    children:arrows.map(([type,label])=>tools.item(label,enabled ? apply({...visible,[key]:{type}}) : undefined)),
  });
  return tools.menu(['轮廓样式','Outline style'],'pen-line',[
    tools.item(['无线条','No line'],apply({noFill:true})),
    {label:tools.label(['粗细','Weight']),run:()=>{},children:[.25,.5,.75,1,1.5,2,3,4.5,6].map(width=>
      tools.item([width+' 磅',width+' pt'],apply({...visible,width})))},
    {label:tools.label(['虚线','Dashes']),run:()=>{},children:dashes.map(([dash,label])=>tools.item(label,apply({...visible,dash})))},
    end('headEnd',['起点箭头','Start arrow']),end('tailEnd',['终点箭头','End arrow']),
  ], false, 'position');
}

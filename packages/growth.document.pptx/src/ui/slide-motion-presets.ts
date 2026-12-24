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
import { itemAt } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';

type Point=[number,number];
export type MotionGroup='basic'|'lines'|'special';
export interface MotionSample { id:string; label:Caption; group:MotionGroup; closed:boolean; points:Point[] }
const {sin,cos,PI}=Math;
const turn=PI*2;
function sample(count:number,fn:(u:number,t:number)=>Point) {
  return Array.from({length:count+1},(_,i)=>fn(i/count,i/count*turn));
}
function polygon(count:number,inner=1,angle=-PI/2) {
  const n=inner===1?count:count*2;
  return sample(n,(_,t)=>[cos(t+angle),sin(t+angle)]).slice(0,-1).map(([x,y],i):Point=>i%2?[x*inner,y*inner]:[x,y]);
}
const all:MotionSample[]=[];
function add(group:MotionGroup,id:string,label:Caption,points:Point[],closed:boolean) {
  const xs=points.map(p=>p[0]),ys=points.map(p=>p[1]);
  const span=Math.max(Math.max(...xs)-Math.min(...xs),Math.max(...ys)-Math.min(...ys));
  const [left,top]=itemAt(points, 0);
  const normalized=points.map(([x,y]):Point=>[(x-left)/span,(y-top)/span]);
  const [lastX,lastY]=itemAt(normalized, normalized.length - 1);
  if(closed&&Math.hypot(lastX,lastY)<1e-6)normalized.pop();
  all.push({id,label,group,closed,points:normalized});
}
const basic=(id:string,label:Caption,points:Point[])=>add('basic',id,label,points,true);
const line=(id:string,label:Caption,points:Point[])=>add('lines',id,label,points,false);
const special=(id:string,label:Caption,points:Point[])=>add('special',id,label,points,true);
basic('octagon',['八边形','Octagon'],polygon(8,1,-5*PI/8));
basic('star8',['八角星','8-point star'],polygon(8,.69,PI));
basic('triangle',['等边三角形','Equilateral triangle'],polygon(3));
basic('oval',['橄榄球形','Oval'],sample(72,(_,t)=>[-cos(t),-.66*sin(t)]));
basic('teardrop',['泪滴形','Teardrop'],sample(84,(_,t)=>[.62*sin(t)*(1-cos(t)),-cos(t)]));
basic('diamond',['菱形','Diamond'],polygon(4,1,PI));
basic('hexagon',['六边形','Hexagon'],polygon(6,1,PI*4/3));
basic('star6',['六角星','6-point star'],polygon(6,.63,PI));
basic('parallelogram',['平行四边形','Parallelogram'],[[0,0],[3,0],[4,3],[1,3]]);
basic('star4',['四角星','4-point star'],polygon(4,.29,PI));
basic('trapezoid',['梯形','Trapezoid'],[[0,0],[2,0],[3,3],[-1,3]]);
basic('pentagon',['五边形','Pentagon'],polygon(5));
basic('star5',['五角星','5-point star'],polygon(5,.43));
basic('heart',['心形','Heart'],sample(96,(_,t)=>[16*sin(t)**3,-13*cos(t)+5*cos(2*t)+2*cos(3*t)+cos(4*t)]));
basic('crescent',['新月形','Crescent'],[
  ...sample(48,u=>[cos(-1.1-u*(turn-2.2)),sin(-1.1-u*(turn-2.2))]),
  ...sample(48,u=>[.454-.57*sin(PI*u),.891*cos(PI*u)])]);
basic('circle',['圆形扩展','Circle'],sample(72,(_,t)=>[sin(t),-cos(t)]));
basic('square',['正方形','Square'],[[0,0],[1,0],[1,1],[0,1]]);
basic('triangle-right',['直角三角形','Right triangle'],[[0,1],[0,0],[1,1]]);

line('wave',['波浪型','Wave'],sample(72,(u,t)=>[u,.4*(1-cos(t*2))]));
line('spring',['弹簧','Spring'],sample(128,(u,t)=>[-.42*sin(4*t),u-.15*cos(4*t)]));
line('diagonal-up',['对角线向右上','Diagonal up right'],[[0,0],[1,-1]]);
line('diagonal-down',['对角线向右下','Diagonal down right'],[[0,0],[1,1]]);
line('funnel',['漏斗','Funnel'],sample(160,(u,t)=>[-(1-.8*u)*cos(4.5*t),2*u-.3*sin(4.5*t)]));
for(const sign of [1,-1])line(sign>0?'spiral-right':'spiral-left',sign>0?['螺旋向右','Spiral right']:['螺旋向左','Spiral left'],
  sample(130,(u,t)=>[-sign*(1-u)*cos(2.7*t),-(1-u)*sin(2.7*t)]));
line('damped',['衰减波','Decaying wave'],sample(128,(u,t)=>[u,(1-u)*.55*cos(2.5*t+PI)]));
line('zigzag',['弯弯曲曲','Zigzag'],Array.from({length:6},(_,i)=>[i/5,i%2*.75]));
line('up',['向上','Up'],[[0,0],[0,-1]]);
line('arc-up',['向上弧线','Arc up'],sample(40,u=>[-cos(PI*u),-sin(PI*u)]));
line('turn-up',['向上转','Turn up'],[[0,0],...sample(30,u=>[1+sin(PI*u/2),cos(PI*u/2)-1]),[2,-2]]);
line('down',['向下','Down'],[[0,0],[0,1]]);
line('arc-down',['向下弧线','Arc down'],sample(40,u=>[-cos(PI*u),sin(PI*u)]));
line('stair-down',['向下阶梯','Stairs down'],Array.from({length:8},(_,i)=>[Math.ceil(i/2),Math.floor(i/2)]));
line('turn-down',['向下转','Turn down'],[[0,0],...sample(30,u=>[1+sin(PI*u/2),1-cos(PI*u/2)]),[2,2]]);
line('right',['向右','Right'],[[0,0],[1,0]]);
const bounce=(dir:number)=>sample(120,u=>[dir*u,.8*u-(1-.7*u)*.58*Math.abs(sin(PI*u*3))]);
line('bounce-right',['向右弹跳','Bounce right'],bounce(1));
line('arc-right',['向右弧线','Arc right'],sample(40,u=>[sin(PI*u),-cos(PI*u)]));
line('turn-right-up',['向右上转','Turn right up'],[[0,0],...sample(30,u=>[1-cos(PI*u/2),-1-sin(PI*u/2)]),[2,-2]]);
line('curvy-right',['向右弯曲','Curvy right'],sample(100,(u,t)=>[u+.38*sin(t*1.5),-.49*cos(t)]));
line('turn-right-down',['向右下转','Turn right down'],[[0,0],...sample(30,u=>[1-cos(PI*u/2),1+sin(PI*u/2)]),[2,2]]);
line('left',['向左','Left'],[[0,0],[-1,0]]);
line('bounce-left',['向左弹跳','Bounce left'],bounce(-1));
line('arc-left',['向左弧线','Arc left'],sample(40,u=>[-sin(PI*u),-cos(PI*u)]));
line('curvy-left',['向左弯曲','Curvy left'],sample(100,(u,t)=>[-u-.38*sin(t*1.5),-.49*cos(t)]));
line('heartbeat',['心跳','Heartbeat'],[[0,0],[.15,0],[.23,.15],[.4,-.5],[.59,.5],[.72,0],[1,0]]);
line('sine',['正弦波','Sine wave'],sample(88,(u,t)=>[u,.34*sin(2*t)]));
line('s-up',['S 型曲线上弯','S curve up'],sample(64,(u,t)=>[u,-.37*sin(t)]));
line('s-down',['S 型曲线下弯','S curve down'],sample(64,(u,t)=>[u,.37*sin(t)]));

special('eight-v',['垂直数字 8','Vertical figure 8'],sample(100,(_,t)=>[.54*sin(2*t),-cos(t)]));
special('bean',['豆荚','Bean'],sample(100,(_,t)=>[-cos(t),.54*sin(t)+.37*sin(2*t+.7)]));
special('peanut',['花生','Peanut'],sample(100,(_,t)=>[.8*sin(t)*(1+.56*cos(2*t)),-cos(t)]));
special('point-star',['尖角星','Pointed star'],polygon(4,.3,PI));
special('flutter',['飘扬形','Flutter'],sample(110,(_,t)=>[-cos(t),.4*sin(t)+.18*cos(3*t+.7)+.26*cos(t)]));
special('triple',['三环回路','Three loops'],sample(180,(_,t)=>[.86*sin(t)+.38*sin(3*t),.3*cos(t)+.38*cos(3*t)]));
special('triangle-knot',['三角结','Triangle knot'],sample(144,(_,t)=>[sin(t)+2*sin(2*t),-cos(t)+2*cos(2*t)]));
special('clover',['十字形回路','Clover'],sample(144,(_,t)=>[(1+.46*cos(4*t))*sin(t),-(1+.46*cos(4*t))*cos(t)]));
special('double-eight',['双八串接','Double figure 8'],sample(152,(_,t)=>[.38*sin(4*t),-cos(t)]));
special('eight-h',['水平数字 8','Horizontal figure 8'],sample(100,(_,t)=>[-cos(t),.54*sin(2*t)]));
special('curved-x',['弯曲的 X','Curved X'],sample(128,(_,t)=>[(1-.47*cos(4*t))*sin(t),-(1-.47*cos(4*t))*cos(t)]));
special('cross-star',['弯曲的星形','Crossing star'],sample(5,(_,t)=>[sin(2*t),-cos(2*t)]));
special('round-square',['圆角正方形','Rounded square'],sample(76,(_,t)=>[Math.sign(sin(t))*Math.sqrt(Math.abs(sin(t))),-Math.sign(cos(t))*Math.sqrt(Math.abs(cos(t)))]));
special('saw',['圆锯','Buzz saw'],Array.from({length:18},(_,i)=>{const radius=i%2?.68:1,angle=i*PI/9+(i%2?.2:0);return [radius*sin(angle),-radius*cos(angle)]}));
special('square-knot',['正方形结','Square knot'],sample(144,(_,t)=>[sin(3*t)+1.7*sin(t),cos(3*t)-1.7*cos(t)]));
special('neutron',['中子','Neutron'],sample(200,(_,t)=>[sin(3*t)+.68*sin(5*t),cos(3*t)-.68*cos(5*t)]));

export const motionPresets:readonly MotionSample[]=all;
export function motionPresetPath(preset:MotionSample,width:number,height:number) {
  const unit=.26*Math.min(width,height);
  const points=preset.points.map(([x,y])=>[Number((x*unit/width).toFixed(6)),Number((y*unit/height).toFixed(6))].join(' '));
  return 'M '+points.join(' L ')+(preset.closed?' Z E':' E');
}

export type Flag = 'isCanvas' | 'shadowObscured';
export type Part = {kind:'contentPart'; relationshipId:string; bwMode?:string; name?:string};
export type Member = {kind:'lineSketchStyleProps'|'classification'|'hlinkClr'; memberId:string; uri:string;
  value?:string; relationshipId?:string; preset?:string; seed?:string; sd?:string};
export type Extension = {kind:Flag;value:boolean}|Part|Member|{
  kind:'animPr';uri:string;name:string;length:string;offset:string;count:number|string;auto:boolean;extensions:number;
};

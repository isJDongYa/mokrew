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
// Closed value sets for DrawingML diagrams (dml-diagram.xsd). The parameter
// table in wordDiagramOptions resolves the overlapping members of ParameterVal.
export const diagramTokens: ReadonlyMap<string,ReadonlySet<string>> = new Map([
  ['ClrAppMethod',new Set('span cycle repeat'.split(' '))],
  ['HueDir',new Set('cw ccw'.split(' '))],
  ['PtType',new Set('node asst doc pres parTrans sibTrans'.split(' '))],
  ['CxnType',new Set('parOf presOf presParOf unknownRelationship'.split(' '))],
  ['Direction',new Set('norm rev'.split(' '))],
  ['HierBranchStyle',new Set('l r hang std init'.split(' '))],
  ['AnimOneStr',new Set('none one branch'.split(' '))],
  ['AnimLvlStr',new Set('none lvl ctr'.split(' '))],
  ['ResizeHandlesStr',new Set('exact rel'.split(' '))],
  ['AlgorithmType',new Set('composite conn cycle hierChild hierRoot pyra lin sp tx snake'.split(' '))],
  ['AxisType',new Set('self ch des desOrSelf par ancst ancstOrSelf followSib precedSib follow preced root none'.split(' '))],
  ['BoolOperator',new Set('none equ gte lte'.split(' '))],
  ['ChildOrderType',new Set('b t'.split(' '))],
  ['ConstraintType',new Set('none alignOff begMarg bendDist begPad b bMarg bOff ctrX ctrXOff ctrY ctrYOff connDist diam endMarg endPad h hArH hOff l lMarg lOff r rMarg rOff primFontSz pyraAcctRatio secFontSz sibSp secSibSp sp stemThick t tMarg tOff userA userB userC userD userE userF userG userH userI userJ userK userL userM userN userO userP userQ userR userS userT userU userV userW userX userY userZ w wArH wOff'.split(' '))],
  ['ConstraintRelationship',new Set('self ch des'.split(' '))],
  ['ElementType',new Set('all doc node norm nonNorm asst nonAsst parTrans pres sibTrans'.split(' '))],
  ['ParameterId',new Set('horzAlign vertAlign chDir chAlign secChAlign linDir secLinDir stElem bendPt connRout begSty endSty dim rotPath ctrShpMap nodeHorzAlign nodeVertAlign fallback txDir pyraAcctPos pyraAcctTxMar txBlDir txAnchorHorz txAnchorVert txAnchorHorzCh txAnchorVertCh parTxLTRAlign parTxRTLAlign shpTxLTRAlignCh shpTxRTLAlignCh autoTxRot grDir flowDir contDir bkpt off hierAlign bkPtFixedVal stBulletLvl stAng spanAng ar lnSpPar lnSpAfParP lnSpCh lnSpAfChP rtShortDist alignTx pyraLvlNode pyraAcctBkgdNode pyraAcctTxNode srcNode dstNode begPts endPts'.split(' '))],
  ['FunctionType',new Set('cnt pos revPos posEven posOdd var depth maxDepth'.split(' '))],
  ['FunctionOperator',new Set('equ neq gt lt gte lte'.split(' '))],
  ['DiagramHorizontalAlignment',new Set('l ctr r none'.split(' '))],
  ['VerticalAlignment',new Set('t mid b none'.split(' '))],
  ['ChildDirection',new Set('horz vert'.split(' '))],
  ['ChildAlignment',new Set('t b l r'.split(' '))],
  ['SecondaryChildAlignment',new Set('none t b l r'.split(' '))],
  ['LinearDirection',new Set('fromL fromR fromT fromB'.split(' '))],
  ['SecondaryLinearDirection',new Set('none fromL fromR fromT fromB'.split(' '))],
  ['StartingElement',new Set('node trans'.split(' '))],
  ['RotationPath',new Set('none alongPath'.split(' '))],
  ['CenterShapeMapping',new Set('none fNode'.split(' '))],
  ['BendPoint',new Set('beg def end'.split(' '))],
  ['ConnectorRouting',new Set('stra bend curve longCurve'.split(' '))],
  ['ArrowheadStyle',new Set('auto arr noArr'.split(' '))],
  ['ConnectorDimension',new Set('1D 2D cust'.split(' '))],
  ['ConnectorPoint',new Set('auto bCtr ctr midL midR tCtr bL bR tL tR radial'.split(' '))],
  ['NodeHorizontalAlignment',new Set('l ctr r'.split(' '))],
  ['NodeVerticalAlignment',new Set('t mid b'.split(' '))],
  ['FallbackDimension',new Set('1D 2D'.split(' '))],
  ['TextDirection',new Set('fromT fromB'.split(' '))],
  ['PyramidAccentPosition',new Set('bef aft'.split(' '))],
  ['PyramidAccentTextMargin',new Set('step stack'.split(' '))],
  ['TextBlockDirection',new Set('horz vert'.split(' '))],
  ['TextAnchorHorizontal',new Set('none ctr'.split(' '))],
  ['TextAnchorVertical',new Set('t mid b'.split(' '))],
  ['DiagramTextAlignment',new Set('l ctr r'.split(' '))],
  ['AutoTextRotation',new Set('none upr grav'.split(' '))],
  ['GrowDirection',new Set('tL tR bL bR'.split(' '))],
  ['FlowDirection',new Set('row col'.split(' '))],
  ['ContinueDirection',new Set('revDir sameDir'.split(' '))],
  ['Breakpoint',new Set('endCnv bal fixed'.split(' '))],
  ['Offset',new Set('ctr off'.split(' '))],
  ['HierarchyAlignment',new Set('tL tR tCtrCh tCtrDes bL bR bCtrCh bCtrDes lT lB lCtrCh lCtrDes rT rB rCtrCh rCtrDes'.split(' '))],
  ['VariableType',new Set('none orgChart chMax chPref bulEnabled dir hierBranch animOne animLvl resizeHandles'.split(' '))],
  ['OutputShapeType',new Set('none conn'.split(' '))],
]);

export type DiagramField = {type:string; initial?:string; required?:boolean; readOnly?:boolean};
type Table = Readonly<Record<string,DiagramField>>;
const fields = new Map<string,Table>();
const IteratorAttributes: Table = {
  axis:{type:'AxisTypes',initial:'none'},
  ptType:{type:'ElementTypes',initial:'all'},
  hideLastTrans:{type:'Booleans',initial:'true'},
  st:{type:'Ints',initial:'1'},
  cnt:{type:'UnsignedInts',initial:'0'},
  step:{type:'Ints',initial:'1'}
};
const ConstraintAttributes: Table = {
  type:{type:'ConstraintType',required:true},
  for:{type:'ConstraintRelationship',initial:'self'},
  forName:{type:'string',initial:''},
  ptType:{type:'ElementType',initial:'all'}
};
const ConstraintRefAttributes: Table = {
  refType:{type:'ConstraintType',initial:'none'},
  refFor:{type:'ConstraintRelationship',initial:'self'},
  refForName:{type:'string',initial:''},
  refPtType:{type:'ElementType',initial:'all'}
};
fields.set('cat',{type:{type:'anyURI',required:true}, pri:{type:'unsignedInt',required:true}});
for (const name of 'effectClrLst fillClrLst linClrLst txEffectClrLst txFillClrLst txLinClrLst'.split(' ')) fields.set(name,{meth:{type:'ClrAppMethod',initial:'span'}, hueDir:{type:'HueDir',initial:'cw'}});
for (const name of 'desc title'.split(' ')) fields.set(name,{lang:{type:'string',initial:''}, val:{type:'string',required:true}});
fields.set('styleLbl',{name:{type:'string',required:true}});
for (const name of 'colorsDef styleDef'.split(' ')) fields.set(name,{uniqueId:{type:'string',initial:'',readOnly:true}, minVer:{type:'string'}});
fields.set('prSet',{
  presAssocID:{type:'ModelId',readOnly:true},
  presName:{type:'string'},
  presStyleLbl:{type:'string'},
  presStyleIdx:{type:'int'},
  presStyleCnt:{type:'int'},
  loTypeId:{type:'string'},
  loCatId:{type:'string'},
  qsTypeId:{type:'string'},
  qsCatId:{type:'string'},
  csTypeId:{type:'string'},
  csCatId:{type:'string'},
  coherent3DOff:{type:'boolean'},
  phldrT:{type:'string'},
  phldr:{type:'boolean'},
  custAng:{type:'int'},
  custFlipVert:{type:'boolean'},
  custFlipHor:{type:'boolean'},
  custSzX:{type:'int'},
  custSzY:{type:'int'},
  custScaleX:{type:'PrSetCustVal'},
  custScaleY:{type:'PrSetCustVal'},
  custT:{type:'boolean'},
  custLinFactX:{type:'PrSetCustVal'},
  custLinFactY:{type:'PrSetCustVal'},
  custLinFactNeighborX:{type:'PrSetCustVal'},
  custLinFactNeighborY:{type:'PrSetCustVal'},
  custRadScaleRad:{type:'PrSetCustVal'},
  custRadScaleInc:{type:'PrSetCustVal'}
});
fields.set('pt',{
  modelId:{type:'ModelId',required:true,readOnly:true},
  type:{type:'PtType',initial:'node'},
  cxnId:{type:'ModelId',initial:'0',readOnly:true}
});
fields.set('cxn',{
  modelId:{type:'ModelId',required:true,readOnly:true},
  type:{type:'CxnType',initial:'parOf'},
  srcId:{type:'ModelId',required:true,readOnly:true},
  destId:{type:'ModelId',required:true,readOnly:true},
  srcOrd:{type:'unsignedInt',required:true},
  destOrd:{type:'unsignedInt',required:true},
  parTransId:{type:'ModelId',initial:'0',readOnly:true},
  sibTransId:{type:'ModelId',initial:'0',readOnly:true},
  presId:{type:'string',initial:'',readOnly:true}
});
fields.set('constr',{
  ...ConstraintAttributes,
  ...ConstraintRefAttributes,
  op:{type:'BoolOperator',initial:'none'},
  val:{type:'double',initial:'0'},
  fact:{type:'double',initial:'1'}
});
fields.set('rule',{
  ...ConstraintAttributes,
  val:{type:'double',initial:'NaN'},
  fact:{type:'double',initial:'NaN'},
  max:{type:'double',initial:'NaN'}
});
fields.set('adj',{idx:{type:'Index1',required:true}, val:{type:'double',required:true}});
fields.set('param',{type:{type:'ParameterId',required:true}, val:{type:'ParameterVal',required:true}});
fields.set('alg',{type:{type:'AlgorithmType',required:true}, rev:{type:'unsignedInt',initial:'0'}});
fields.set('shape',{
  rot:{type:'double',initial:'0'},
  type:{type:'LayoutShapeType',initial:'none'},
  zOrderOff:{type:'int',initial:'0'},
  hideGeom:{type:'boolean',initial:'false'},
  lkTxEntry:{type:'boolean',initial:'false'},
  blipPhldr:{type:'boolean',initial:'false'}
});
fields.set('presOf',{...IteratorAttributes});
fields.set('forEach',{...IteratorAttributes, name:{type:'string',initial:''}, ref:{type:'string',initial:''}});
fields.set('layoutNode',{
  name:{type:'string',initial:''},
  styleLbl:{type:'string',initial:''},
  chOrder:{type:'ChildOrderType',initial:'b'},
  moveWith:{type:'string',initial:''}
});
for (const name of 'choose else'.split(' ')) fields.set(name,{name:{type:'string',initial:''}});
fields.set('if',{
  ...IteratorAttributes,
  name:{type:'string',initial:''},
  func:{type:'FunctionType',required:true},
  arg:{type:'FunctionArgument',initial:'none'},
  op:{type:'FunctionOperator',required:true},
  val:{type:'FunctionValue',required:true}
});
for (const name of 'clrData sampData styleData'.split(' ')) fields.set(name,{useDef:{type:'boolean',initial:'false'}});
fields.set('layoutDef',{
  uniqueId:{type:'string',initial:'',readOnly:true},
  minVer:{type:'string'},
  defStyle:{type:'string',initial:''}
});
for (const name of 'bulletEnabled orgChart'.split(' ')) fields.set(name,{val:{type:'boolean',initial:'false'}});
for (const name of 'chMax chPref'.split(' ')) fields.set(name,{val:{type:'NodeCount',initial:'-1'}});
fields.set('dir',{val:{type:'Direction',initial:'norm'}});
fields.set('hierBranch',{val:{type:'HierBranchStyle',initial:'std'}});
fields.set('animOne',{val:{type:'AnimOneStr',initial:'one'}});
fields.set('animLvl',{val:{type:'AnimLvlStr',initial:'none'}});
fields.set('resizeHandles',{val:{type:'ResizeHandlesStr',initial:'rel'}});
// Part 1 (2016) includes optional definition headers. Later schema
// editions no longer declare them as global elements.
const header = {uniqueId:{type:'string',required:true,readOnly:true}, minVer:{type:'string'}, resId:{type:'int',initial:'0'}};
fields.set('colorsDefHdr',header);
fields.set('styleDefHdr',header);
fields.set('layoutDefHdr',{...header,defStyle:{type:'string',initial:''}});
fields.set('a:flatTx',{z:{type:'coordinate',initial:'0'}});
export const diagramFields: ReadonlyMap<string,Table> = fields;

// Ignore extensions and lookalike elements outside a permitted parent.
export const diagramContainers: ReadonlyMap<string,ReadonlySet<string>> = new Map([
  ['catLst',new Set('cat'.split(' '))],
  ['styleLbl',new Set('effectClrLst fillClrLst linClrLst txEffectClrLst txFillClrLst txLinClrLst txPr'.split(' '))],
  ['colorsDef',new Set('catLst desc styleLbl title'.split(' '))],
  ['prSet',new Set('presLayoutVars'.split(' '))],
  ['pt',new Set('prSet'.split(' '))],
  ['ptLst',new Set('pt'.split(' '))],
  ['cxnLst',new Set('cxn'.split(' '))],
  ['dataModel',new Set('cxnLst ptLst'.split(' '))],
  ['adjLst',new Set('adj'.split(' '))],
  ['alg',new Set('param'.split(' '))],
  ['shape',new Set('adjLst'.split(' '))],
  ['constrLst',new Set('constr'.split(' '))],
  ['ruleLst',new Set('rule'.split(' '))],
  ['varLst',new Set('animLvl animOne bulletEnabled chMax chPref dir hierBranch orgChart resizeHandles'.split(' '))],
  ['forEach',new Set('alg choose constrLst forEach layoutNode presOf ruleLst shape'.split(' '))],
  ['layoutNode',new Set('alg choose constrLst forEach layoutNode presOf ruleLst shape varLst'.split(' '))],
  ['choose',new Set('else if'.split(' '))],
  ['if',new Set('alg choose constrLst forEach layoutNode presOf ruleLst shape'.split(' '))],
  ['else',new Set('alg choose constrLst forEach layoutNode presOf ruleLst shape'.split(' '))],
  ['sampData',new Set('dataModel'.split(' '))],
  ['styleData',new Set('dataModel'.split(' '))],
  ['clrData',new Set('dataModel'.split(' '))],
  ['layoutDef',new Set('catLst clrData desc layoutNode sampData styleData title'.split(' '))],
  ['presLayoutVars',new Set('animLvl animOne bulletEnabled chMax chPref dir hierBranch orgChart resizeHandles'.split(' '))],
  ['styleDef',new Set('catLst desc styleLbl title'.split(' '))],
  ['layoutDefHdrLst',new Set(['layoutDefHdr'])],
  ['styleDefHdrLst',new Set(['styleDefHdr'])],
  ['colorsDefHdrLst',new Set(['colorsDefHdr'])],
  ['layoutDefHdr',new Set(['title','desc','catLst'])],
  ['styleDefHdr',new Set(['title','desc','catLst'])],
  ['colorsDefHdr',new Set(['title','desc','catLst'])],
  ['txPr',new Set('a:flatTx'.split(' '))],
]);

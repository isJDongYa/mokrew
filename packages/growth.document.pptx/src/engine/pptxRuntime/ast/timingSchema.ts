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
// PresentationML child declarations in ECMA-376 Part 1 Annex A.3.
// Strict and Transitional use the same child types for these two roots.
export const pptxTimingChildTypes: Readonly<Record<string, Readonly<Record<string, string>>>> = {
  CT_SlideTransition: {
    blinds: 'CT_OrientationTransition',
    checker: 'CT_OrientationTransition',
    circle: 'CT_Empty',
    dissolve: 'CT_Empty',
    comb: 'CT_OrientationTransition',
    cover: 'CT_EightDirectionTransition',
    cut: 'CT_OptionalBlackTransition',
    diamond: 'CT_Empty',
    fade: 'CT_OptionalBlackTransition',
    newsflash: 'CT_Empty',
    plus: 'CT_Empty',
    pull: 'CT_EightDirectionTransition',
    push: 'CT_SideDirectionTransition',
    random: 'CT_Empty',
    randomBar: 'CT_OrientationTransition',
    split: 'CT_SplitTransition',
    strips: 'CT_CornerDirectionTransition',
    wedge: 'CT_Empty',
    wheel: 'CT_WheelTransition',
    wipe: 'CT_SideDirectionTransition',
    zoom: 'CT_InOutTransition',
    sndAc: 'CT_TransitionSoundAction',
    extLst: 'CT_ExtensionListModify',
  },
  CT_SlideTiming: {
    tnLst: 'CT_TimeNodeList',
    bldLst: 'CT_BuildList',
    extLst: 'CT_ExtensionListModify',
  },
  CT_TransitionSoundAction: {
    stSnd: 'CT_TransitionStartSoundAction',
    endSnd: 'CT_Empty',
  },
  CT_TimeNodeList: {
    par: 'CT_TLTimeNodeParallel',
    seq: 'CT_TLTimeNodeSequence',
    excl: 'CT_TLTimeNodeExclusive',
    anim: 'CT_TLAnimateBehavior',
    animClr: 'CT_TLAnimateColorBehavior',
    animEffect: 'CT_TLAnimateEffectBehavior',
    animMotion: 'CT_TLAnimateMotionBehavior',
    animRot: 'CT_TLAnimateRotationBehavior',
    animScale: 'CT_TLAnimateScaleBehavior',
    cmd: 'CT_TLCommandBehavior',
    set: 'CT_TLSetBehavior',
    audio: 'CT_TLMediaNodeAudio',
    video: 'CT_TLMediaNodeVideo',
  },
  CT_BuildList: {
    bldP: 'CT_TLBuildParagraph',
    bldDgm: 'CT_TLBuildDiagram',
    bldOleChart: 'CT_TLOleBuildChart',
    bldGraphic: 'CT_TLGraphicalObjectBuild',
  },
  CT_TransitionStartSoundAction: {
    snd: 'a:CT_EmbeddedWAVAudioFile',
  },
  CT_TLTimeNodeParallel: {
    cTn: 'CT_TLCommonTimeNodeData',
  },
  CT_TLTimeNodeSequence: {
    cTn: 'CT_TLCommonTimeNodeData',
    prevCondLst: 'CT_TLTimeConditionList',
    nextCondLst: 'CT_TLTimeConditionList',
  },
  CT_TLTimeNodeExclusive: {
    cTn: 'CT_TLCommonTimeNodeData',
  },
  CT_TLAnimateBehavior: {
    cBhvr: 'CT_TLCommonBehaviorData',
    tavLst: 'CT_TLTimeAnimateValueList',
  },
  CT_TLAnimateColorBehavior: {
    cBhvr: 'CT_TLCommonBehaviorData',
    by: 'CT_TLByAnimateColorTransform',
    from: 'a:CT_Color',
    to: 'a:CT_Color',
  },
  CT_TLAnimateEffectBehavior: {
    cBhvr: 'CT_TLCommonBehaviorData',
    progress: 'CT_TLAnimVariant',
  },
  CT_TLAnimateMotionBehavior: {
    cBhvr: 'CT_TLCommonBehaviorData',
    by: 'CT_TLPoint',
    from: 'CT_TLPoint',
    to: 'CT_TLPoint',
    rCtr: 'CT_TLPoint',
  },
  CT_TLAnimateRotationBehavior: {
    cBhvr: 'CT_TLCommonBehaviorData',
  },
  CT_TLAnimateScaleBehavior: {
    cBhvr: 'CT_TLCommonBehaviorData',
    by: 'CT_TLPoint',
    from: 'CT_TLPoint',
    to: 'CT_TLPoint',
  },
  CT_TLCommandBehavior: {
    cBhvr: 'CT_TLCommonBehaviorData',
  },
  CT_TLSetBehavior: {
    cBhvr: 'CT_TLCommonBehaviorData',
    to: 'CT_TLAnimVariant',
  },
  CT_TLMediaNodeAudio: {
    cMediaNode: 'CT_TLCommonMediaNodeData',
  },
  CT_TLMediaNodeVideo: {
    cMediaNode: 'CT_TLCommonMediaNodeData',
  },
  CT_TLBuildParagraph: {
    tmplLst: 'CT_TLTemplateList',
  },
  CT_TLGraphicalObjectBuild: {
    bldAsOne: 'CT_Empty',
    bldSub: 'a:CT_AnimationGraphicalObjectBuildProperties',
  },
  CT_TLCommonTimeNodeData: {
    stCondLst: 'CT_TLTimeConditionList',
    endCondLst: 'CT_TLTimeConditionList',
    endSync: 'CT_TLTimeCondition',
    iterate: 'CT_TLIterateData',
    childTnLst: 'CT_TimeNodeList',
    subTnLst: 'CT_TimeNodeList',
  },
  CT_TLTimeConditionList: {
    cond: 'CT_TLTimeCondition',
  },
  CT_TLCommonBehaviorData: {
    cTn: 'CT_TLCommonTimeNodeData',
    tgtEl: 'CT_TLTimeTargetElement',
    attrNameLst: 'CT_TLBehaviorAttributeNameList',
  },
  CT_TLTimeAnimateValueList: {
    tav: 'CT_TLTimeAnimateValue',
  },
  CT_TLByAnimateColorTransform: {
    rgb: 'CT_TLByRgbColorTransform',
    hsl: 'CT_TLByHslColorTransform',
  },
  CT_TLAnimVariant: {
    boolVal: 'CT_TLAnimVariantBooleanVal',
    intVal: 'CT_TLAnimVariantIntegerVal',
    fltVal: 'CT_TLAnimVariantFloatVal',
    strVal: 'CT_TLAnimVariantStringVal',
    clrVal: 'a:CT_Color',
  },
  CT_TLCommonMediaNodeData: {
    cTn: 'CT_TLCommonTimeNodeData',
    tgtEl: 'CT_TLTimeTargetElement',
  },
  CT_TLTemplateList: {
    tmpl: 'CT_TLTemplate',
  },
  CT_TLTimeCondition: {
    tgtEl: 'CT_TLTimeTargetElement',
    tn: 'CT_TLTriggerTimeNodeID',
    rtn: 'CT_TLTriggerRuntimeNode',
  },
  CT_TLIterateData: {
    tmAbs: 'CT_TLIterateIntervalTime',
    tmPct: 'CT_TLIterateIntervalPercentage',
  },
  CT_TLTimeTargetElement: {
    sldTgt: 'CT_Empty',
    sndTgt: 'a:CT_EmbeddedWAVAudioFile',
    spTgt: 'CT_TLShapeTargetElement',
    inkTgt: 'CT_TLSubShapeId',
  },
  CT_TLBehaviorAttributeNameList: {
    attrName: 'xsd:string',
  },
  CT_TLTimeAnimateValue: {
    val: 'CT_TLAnimVariant',
  },
  CT_TLTemplate: {
    tnLst: 'CT_TimeNodeList',
  },
  CT_TLShapeTargetElement: {
    bg: 'CT_Empty',
    subSp: 'CT_TLSubShapeId',
    oleChartEl: 'CT_TLOleChartTargetElement',
    txEl: 'CT_TLTextTargetElement',
    graphicEl: 'a:CT_AnimationElementChoice',
  },
  CT_TLTextTargetElement: {
    charRg: 'CT_IndexRange',
    pRg: 'CT_IndexRange',
  },
};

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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import {attr,children,text,type Element} from './linkedExtension.js';
import {inspectXlsxPartTree} from '../opc/partTrees.js';
import {xmlDateTime} from './xmlDateTime.js';

// ECMA-376 P1 §§18.10, 18.18, Annex A.2 and P4 §§15.6, 15.8.
// Enter this grammar at a cache definition, record set, report or pivotSelection.
// autoFilter and extLst have separate handlers, including MCE processing.
const enums = {
    SourceType: ['worksheet','external','consolidation','scenario'],
    GroupBy: ['range','seconds','minutes','hours','days','months','quarters','years'],
    SortType: ['none','ascending','descending','ascendingAlpha','descendingAlpha','ascendingNatural',
        'descendingNatural'],
    PivotAreaType: ['none','normal','data','all','origin','button','topEnd','topRight'],
    Axis: ['axisRow','axisCol','axisPage','axisValues'],
    Pane: ['bottomRight','topRight','bottomLeft','topLeft'],
    FieldSortType: ['manual','ascending','descending'],
    ItemType: ['data','default','sum','countA','avg','max','min','product','count','stdDev','stdDevP','var','varP',
        'grand','blank'],
    DataConsolidateFunction: ['average','count','countNums','max','min','product','stdDev','stdDevp','sum','var',
        'varp'],
    ShowDataAs: ['normal','difference','percent','percentDiff','runTotal','percentOfRow','percentOfCol',
        'percentOfTotal','index'],
    FormatAction: ['blank','formatting','drill','formula'],
    Scope: ['selection','data','field'],
    Type: ['none','all','row','column'],
    PivotFilterType: ['unknown','count','percent','sum','captionEqual','captionNotEqual','captionBeginsWith',
        'captionNotBeginsWith','captionEndsWith','captionNotEndsWith','captionContains','captionNotContains',
        'captionGreaterThan','captionGreaterThanOrEqual','captionLessThan','captionLessThanOrEqual',
        'captionBetween','captionNotBetween','valueEqual','valueNotEqual','valueGreaterThan',
        'valueGreaterThanOrEqual','valueLessThan','valueLessThanOrEqual','valueBetween','valueNotBetween',
        'dateEqual','dateNotEqual','dateOlderThan','dateOlderThanOrEqual','dateNewerThan','dateNewerThanOrEqual',
        'dateBetween','dateNotBetween','tomorrow','today','yesterday','nextWeek','thisWeek','lastWeek','nextMonth',
        'thisMonth','lastMonth','nextQuarter','thisQuarter','lastQuarter','nextYear','thisYear','lastYear',
        'yearToDate','Q1','Q2','Q3','Q4','M1','M2','M3','M4','M5','M6','M7','M8','M9','M10','M11','M12'],
};
type Scalar = keyof typeof enums | 'string' | 'int' | 'uint' | 'byte' | 'ushort' | 'hex' | 'boolean' | 'double' | 'dateTime';
type Value = string | boolean | number;
type Particle = {names:string[];min:number;max:number};
type Rule = {
    sequence?:Particle[];
    attributes?:Record<string,Scalar>;
    required?:string[];
    defaults?:Record<string,Value>;
};
const one=(name:string):Particle=>({names:[name],min:1,max:1});
const optional=(name:string):Particle=>({names:[name],min:0,max:1});
const list=(name:string,min=0,max=Infinity):Particle=>({names:[name],min,max});
const choice=(names:string[],min=0,max=Infinity):Particle=>({names,min,max});

const rules:Record<string,Rule> = {
    pivotSelection:{
        sequence:[one('pivotArea')],
        attributes:{pane:'Pane',showHeader:'boolean',label:'boolean',data:'boolean',extendable:'boolean',count:'uint',
            axis:'Axis',dimension:'uint',start:'uint',min:'uint',max:'uint',activeRow:'uint',activeCol:'uint',
            previousRow:'uint',previousCol:'uint',click:'uint'},
        defaults:{pane:'topLeft',showHeader:false,label:false,data:false,extendable:false,count:0,
            dimension:0,start:0,min:0,max:0,activeRow:0,activeCol:0,previousRow:0,previousCol:0,click:0},
    },
    pivotCacheDefinition:{
        sequence:[one('cacheSource'),one('cacheFields'),optional('cacheHierarchies'),optional('kpis'),
            optional('tupleCache'),optional('calculatedItems'),optional('calculatedMembers'),
            optional('dimensions'),optional('measureGroups'),optional('maps'),optional('extLst')],
        attributes:{invalid:'boolean',saveData:'boolean',refreshOnLoad:'boolean',optimizeMemory:'boolean',
            enableRefresh:'boolean',refreshedBy:'string',refreshedDate:'double',refreshedDateIso:'dateTime',
            backgroundQuery:'boolean',missingItemsLimit:'uint',createdVersion:'byte',refreshedVersion:'byte',
            minRefreshableVersion:'byte',recordCount:'uint',upgradeOnRefresh:'boolean',tupleCache:'boolean',
            supportSubquery:'boolean',supportAdvancedDrill:'boolean'},
        defaults:{invalid:false,saveData:true,refreshOnLoad:false,optimizeMemory:false,enableRefresh:true,
            backgroundQuery:false,createdVersion:0,refreshedVersion:0,minRefreshableVersion:0,
            upgradeOnRefresh:false,tupleCache:false,supportSubquery:false,supportAdvancedDrill:false},
    },
    cacheSource:{
        sequence:[choice(['worksheetSource','consolidation','extLst'],0,1)],
        attributes:{type:'SourceType',connectionId:'uint'},
        required:['type'],
        defaults:{connectionId:0},
    },
    worksheetSource:{attributes:{ref:'string',name:'string',sheet:'string'}},
    consolidation:{
        sequence:[optional('pages'),one('rangeSets')],
        attributes:{autoPage:'boolean'},
        defaults:{autoPage:true},
    },
    pages:{sequence:[list('page',1,4)],attributes:{count:'uint'}},
    page:{sequence:[list('pageItem')],attributes:{count:'uint'}},
    pageItem:{attributes:{name:'string'},required:['name']},
    rangeSets:{sequence:[list('rangeSet',1)],attributes:{count:'uint'}},
    rangeSet:{attributes:{i1:'uint',i2:'uint',i3:'uint',i4:'uint',ref:'string',name:'string',sheet:'string'}},
    cacheFields:{sequence:[list('cacheField')],attributes:{count:'uint'}},
    cacheField:{
        sequence:[optional('sharedItems'),optional('fieldGroup'),list('mpMap'),optional('extLst')],
        attributes:{name:'string',caption:'string',propertyName:'string',serverField:'boolean',
            uniqueList:'boolean',numFmtId:'uint',formula:'string',sqlType:'int',hierarchy:'int',level:'uint',
            databaseField:'boolean',mappingCount:'uint',memberPropertyField:'boolean'},
        required:['name'],
        defaults:{serverField:false,uniqueList:true,sqlType:0,hierarchy:0,level:0,databaseField:true,
            memberPropertyField:false},
    },
    sharedItems:{
        sequence:[choice(['m','n','b','e','s','d'],0)],
        attributes:{containsSemiMixedTypes:'boolean',containsNonDate:'boolean',containsDate:'boolean',
            containsString:'boolean',containsBlank:'boolean',containsMixedTypes:'boolean',
            containsNumber:'boolean',containsInteger:'boolean',minValue:'double',maxValue:'double',
            minDate:'dateTime',maxDate:'dateTime',count:'uint',longText:'boolean'},
        defaults:{containsSemiMixedTypes:true,containsNonDate:true,containsDate:false,containsString:true,
            containsBlank:false,containsMixedTypes:false,containsNumber:false,containsInteger:false,
            longText:false},
    },
    m:{
        sequence:[list('tpls'),list('x')],
        attributes:{u:'boolean',f:'boolean',c:'string',cp:'uint',in:'uint',bc:'hex',fc:'hex',i:'boolean',
            un:'boolean',st:'boolean',b:'boolean'},
        defaults:{i:false,un:false,st:false,b:false},
    },
    tpls:{sequence:[list('tpl',1)],attributes:{c:'uint'}},
    tpl:{attributes:{fld:'uint',hier:'uint',item:'uint'},required:['item']},
    x:{attributes:{v:'int'},defaults:{v:0}},
    n:{
        sequence:[list('tpls'),list('x')],
        attributes:{v:'double',u:'boolean',f:'boolean',c:'string',cp:'uint',in:'uint',bc:'hex',fc:'hex',
            i:'boolean',un:'boolean',st:'boolean',b:'boolean'},
        required:['v'],
        defaults:{i:false,un:false,st:false,b:false},
    },
    b:{sequence:[list('x')],attributes:{v:'boolean',u:'boolean',f:'boolean',c:'string',cp:'uint'},required:['v']},
    e:{
        sequence:[optional('tpls'),list('x')],
        attributes:{v:'string',u:'boolean',f:'boolean',c:'string',cp:'uint',in:'uint',bc:'hex',fc:'hex',
            i:'boolean',un:'boolean',st:'boolean',b:'boolean'},
        required:['v'],
        defaults:{i:false,un:false,st:false,b:false},
    },
    s:{
        sequence:[list('tpls'),list('x')],
        attributes:{v:'string',u:'boolean',f:'boolean',c:'string',cp:'uint',in:'uint',bc:'hex',fc:'hex',
            i:'boolean',un:'boolean',st:'boolean',b:'boolean'},
        required:['v'],
        defaults:{i:false,un:false,st:false,b:false},
    },
    d:{sequence:[list('x')],attributes:{v:'dateTime',u:'boolean',f:'boolean',c:'string',cp:'uint'},required:['v']},
    fieldGroup:{
        sequence:[optional('rangePr'),optional('discretePr'),optional('groupItems')],
        attributes:{par:'uint',base:'uint'},
    },
    rangePr:{
        attributes:{autoStart:'boolean',autoEnd:'boolean',groupBy:'GroupBy',startNum:'double',endNum:'double',
            startDate:'dateTime',endDate:'dateTime',groupInterval:'double'},
        defaults:{autoStart:true,autoEnd:true,groupBy:'range',groupInterval:1},
    },
    discretePr:{sequence:[list('x',1)],attributes:{count:'uint'}},
    sharedIndex:{attributes:{v:'uint'},required:['v']},
    groupItems:{sequence:[choice(['m','n','b','e','s','d'],1)],attributes:{count:'uint'}},
    mpMap:{attributes:{v:'int'},defaults:{v:0}},

    cacheHierarchies:{sequence:[list('cacheHierarchy')],attributes:{count:'uint'}},
    cacheHierarchy:{
        sequence:[optional('fieldsUsage'),optional('groupLevels'),optional('extLst')],
        attributes:{uniqueName:'string',caption:'string',measure:'boolean',set:'boolean',parentSet:'uint',
            iconSet:'int',attribute:'boolean',time:'boolean',keyAttribute:'boolean',
            defaultMemberUniqueName:'string',allUniqueName:'string',allCaption:'string',
            dimensionUniqueName:'string',displayFolder:'string',measureGroup:'string',measures:'boolean',
            count:'uint',oneField:'boolean',memberValueDatatype:'ushort',unbalanced:'boolean',
            unbalancedGroup:'boolean',hidden:'boolean'},
        required:['uniqueName','count'],
        defaults:{measure:false,set:false,iconSet:0,attribute:false,time:false,keyAttribute:false,measures:false,
            oneField:false,hidden:false},
    },
    fieldsUsage:{sequence:[list('fieldUsage')],attributes:{count:'uint'}},
    fieldUsage:{attributes:{x:'int'},required:['x']},
    groupLevels:{sequence:[list('groupLevel',1)],attributes:{count:'uint'}},
    groupLevel:{
        sequence:[optional('groups'),optional('extLst')],
        attributes:{uniqueName:'string',caption:'string',user:'boolean',customRollUp:'boolean'},
        required:['uniqueName','caption'],
        defaults:{user:false,customRollUp:false},
    },
    groups:{sequence:[list('group',1)],attributes:{count:'uint'}},
    group:{
        sequence:[one('groupMembers')],
        attributes:{name:'string',uniqueName:'string',caption:'string',uniqueParent:'string',id:'int'},
        required:['name','uniqueName','caption'],
    },
    groupMembers:{sequence:[list('groupMember',1)],attributes:{count:'uint'}},
    groupMember:{attributes:{uniqueName:'string',group:'boolean'},required:['uniqueName'],defaults:{group:false}},
    kpis:{sequence:[list('kpi')],attributes:{count:'uint'}},
    kpi:{
        attributes:{uniqueName:'string',caption:'string',displayFolder:'string',measureGroup:'string',
            parent:'string',value:'string',goal:'string',status:'string',trend:'string',weight:'string',
            time:'string'},
        required:['uniqueName','value'],
    },

    tupleCache:{
        sequence:[optional('entries'),optional('sets'),optional('queryCache'),optional('serverFormats'),
            optional('extLst')],
    },
    entries:{sequence:[choice(['m','n','e','s'],1)],attributes:{count:'uint'}},
    sets:{sequence:[list('set',1)],attributes:{count:'uint'}},
    set:{
        sequence:[list('tpls'),optional('sortByTuple')],
        attributes:{count:'uint',maxRank:'int',setDefinition:'string',sortType:'SortType',queryFailed:'boolean'},
        required:['maxRank','setDefinition'],
        defaults:{sortType:'none',queryFailed:false},
    },
    sortByTuple:{sequence:[list('tpl',1)],attributes:{c:'uint'}},
    queryCache:{sequence:[list('query',1)],attributes:{count:'uint'}},
    query:{sequence:[optional('tpls')],attributes:{mdx:'string'},required:['mdx']},
    serverFormats:{sequence:[list('serverFormat')],attributes:{count:'uint'}},
    serverFormat:{attributes:{culture:'string',format:'string'}},

    calculatedItems:{sequence:[list('calculatedItem',1)],attributes:{count:'uint'}},
    calculatedItem:{sequence:[one('pivotArea'),optional('extLst')],attributes:{field:'uint',formula:'string'}},
    pivotArea:{
        sequence:[optional('references'),optional('extLst')],
        attributes:{field:'int',type:'PivotAreaType',dataOnly:'boolean',labelOnly:'boolean',grandRow:'boolean',
            grandCol:'boolean',cacheIndex:'boolean',outline:'boolean',offset:'string',
            collapsedLevelsAreSubtotals:'boolean',axis:'Axis',fieldPosition:'uint'},
        defaults:{type:'normal',dataOnly:true,labelOnly:false,grandRow:false,grandCol:false,cacheIndex:false,
            outline:true,collapsedLevelsAreSubtotals:false},
    },
    references:{sequence:[list('reference',1)],attributes:{count:'uint'}},
    reference:{
        sequence:[list('x'),optional('extLst')],
        attributes:{field:'uint',count:'uint',selected:'boolean',byPosition:'boolean',relative:'boolean',
            defaultSubtotal:'boolean',sumSubtotal:'boolean',countASubtotal:'boolean',avgSubtotal:'boolean',
            maxSubtotal:'boolean',minSubtotal:'boolean',productSubtotal:'boolean',countSubtotal:'boolean',
            stdDevSubtotal:'boolean',stdDevPSubtotal:'boolean',varSubtotal:'boolean',varPSubtotal:'boolean'},
        defaults:{selected:true,byPosition:false,relative:false,defaultSubtotal:false,sumSubtotal:false,
            countASubtotal:false,avgSubtotal:false,maxSubtotal:false,minSubtotal:false,productSubtotal:false,
            countSubtotal:false,stdDevSubtotal:false,stdDevPSubtotal:false,varSubtotal:false,varPSubtotal:false},
    },
    calculatedMembers:{sequence:[list('calculatedMember',1)],attributes:{count:'uint'}},
    calculatedMember:{
        sequence:[optional('extLst')],
        attributes:{name:'string',mdx:'string',memberName:'string',hierarchy:'string',parent:'string',
            solveOrder:'int',set:'boolean'},
        required:['name','mdx'],
        defaults:{solveOrder:0,set:false},
    },
    dimensions:{sequence:[list('dimension')],attributes:{count:'uint'}},
    dimension:{
        attributes:{measure:'boolean',name:'string',uniqueName:'string',caption:'string'},
        required:['name','uniqueName','caption'],
        defaults:{measure:false},
    },
    measureGroups:{sequence:[list('measureGroup')],attributes:{count:'uint'}},
    measureGroup:{attributes:{name:'string',caption:'string'},required:['name','caption']},
    maps:{sequence:[list('map')],attributes:{count:'uint'}},
    map:{attributes:{measureGroup:'uint',dimension:'uint'}},

    pivotCacheRecords:{sequence:[list('r'),optional('extLst')],attributes:{count:'uint'}},
    r:{sequence:[choice(['m','n','b','e','s','d','x'],1)]},

    pivotTableDefinition:{
        sequence:[one('location'),optional('pivotFields'),optional('rowFields'),optional('rowItems'),
            optional('colFields'),optional('colItems'),optional('pageFields'),optional('dataFields'),
            optional('formats'),optional('conditionalFormats'),optional('chartFormats'),
            optional('pivotHierarchies'),optional('pivotTableStyleInfo'),optional('filters'),
            optional('rowHierarchiesUsage'),optional('colHierarchiesUsage'),optional('extLst')],
        attributes:{name:'string',cacheId:'uint',dataOnRows:'boolean',dataPosition:'uint',autoFormatId:'uint',
            applyNumberFormats:'boolean',applyBorderFormats:'boolean',applyFontFormats:'boolean',
            applyPatternFormats:'boolean',applyAlignmentFormats:'boolean',applyWidthHeightFormats:'boolean',
            dataCaption:'string',grandTotalCaption:'string',errorCaption:'string',showError:'boolean',
            missingCaption:'string',showMissing:'boolean',pageStyle:'string',pivotTableStyle:'string',
            vacatedStyle:'string',tag:'string',updatedVersion:'byte',minRefreshableVersion:'byte',
            asteriskTotals:'boolean',showItems:'boolean',editData:'boolean',disableFieldList:'boolean',
            showCalcMbrs:'boolean',visualTotals:'boolean',showMultipleLabel:'boolean',showDataDropDown:'boolean',
            showDrill:'boolean',printDrill:'boolean',showMemberPropertyTips:'boolean',showDataTips:'boolean',
            enableWizard:'boolean',enableDrill:'boolean',enableFieldProperties:'boolean',
            preserveFormatting:'boolean',useAutoFormatting:'boolean',pageWrap:'uint',pageOverThenDown:'boolean',
            subtotalHiddenItems:'boolean',rowGrandTotals:'boolean',colGrandTotals:'boolean',
            fieldPrintTitles:'boolean',itemPrintTitles:'boolean',mergeItem:'boolean',showDropZones:'boolean',
            createdVersion:'byte',indent:'uint',showEmptyRow:'boolean',showEmptyCol:'boolean',
            showHeaders:'boolean',compact:'boolean',outline:'boolean',outlineData:'boolean',
            compactData:'boolean',published:'boolean',gridDropZones:'boolean',immersive:'boolean',
            multipleFieldFilters:'boolean',chartFormat:'uint',rowHeaderCaption:'string',
            colHeaderCaption:'string',fieldListSortAscending:'boolean',mdxSubqueries:'boolean',
            customListSort:'boolean'},
        required:['name','cacheId','dataCaption'],
        defaults:{dataOnRows:false,showError:false,showMissing:true,updatedVersion:0,minRefreshableVersion:0,
            asteriskTotals:false,showItems:true,editData:false,disableFieldList:false,showCalcMbrs:true,
            visualTotals:true,showMultipleLabel:true,showDataDropDown:true,showDrill:true,printDrill:false,
            showMemberPropertyTips:true,showDataTips:true,enableWizard:true,enableDrill:true,
            enableFieldProperties:true,preserveFormatting:true,useAutoFormatting:false,pageWrap:0,
            pageOverThenDown:false,subtotalHiddenItems:false,rowGrandTotals:true,colGrandTotals:true,
            fieldPrintTitles:false,itemPrintTitles:false,mergeItem:false,showDropZones:true,createdVersion:0,
            indent:1,showEmptyRow:false,showEmptyCol:false,showHeaders:true,compact:true,outline:false,
            outlineData:false,compactData:true,published:false,gridDropZones:false,immersive:true,
            multipleFieldFilters:true,chartFormat:0,fieldListSortAscending:false,mdxSubqueries:false,
            customListSort:true},
    },
    location:{
        attributes:{ref:'string',firstHeaderRow:'uint',firstDataRow:'uint',firstDataCol:'uint',
            rowPageCount:'uint',colPageCount:'uint'},
        required:['ref','firstHeaderRow','firstDataRow','firstDataCol'],
        defaults:{rowPageCount:0,colPageCount:0},
    },
    pivotFields:{sequence:[list('pivotField',1)],attributes:{count:'uint'}},
    pivotField:{
        sequence:[optional('items'),optional('autoSortScope'),optional('extLst')],
        attributes:{name:'string',axis:'Axis',dataField:'boolean',subtotalCaption:'string',
            showDropDowns:'boolean',hiddenLevel:'boolean',uniqueMemberProperty:'string',compact:'boolean',
            allDrilled:'boolean',numFmtId:'uint',outline:'boolean',subtotalTop:'boolean',dragToRow:'boolean',
            dragToCol:'boolean',multipleItemSelectionAllowed:'boolean',dragToPage:'boolean',dragToData:'boolean',
            dragOff:'boolean',showAll:'boolean',insertBlankRow:'boolean',serverField:'boolean',
            insertPageBreak:'boolean',autoShow:'boolean',topAutoShow:'boolean',hideNewItems:'boolean',
            measureFilter:'boolean',includeNewItemsInFilter:'boolean',itemPageCount:'uint',
            sortType:'FieldSortType',dataSourceSort:'boolean',nonAutoSortDefault:'boolean',rankBy:'uint',
            defaultSubtotal:'boolean',sumSubtotal:'boolean',countASubtotal:'boolean',avgSubtotal:'boolean',
            maxSubtotal:'boolean',minSubtotal:'boolean',productSubtotal:'boolean',countSubtotal:'boolean',
            stdDevSubtotal:'boolean',stdDevPSubtotal:'boolean',varSubtotal:'boolean',varPSubtotal:'boolean',
            showPropCell:'boolean',showPropTip:'boolean',showPropAsCaption:'boolean',
            defaultAttributeDrillState:'boolean'},
        defaults:{dataField:false,showDropDowns:true,hiddenLevel:false,compact:true,allDrilled:false,
            outline:true,subtotalTop:true,dragToRow:true,dragToCol:true,multipleItemSelectionAllowed:false,
            dragToPage:true,dragToData:true,dragOff:true,showAll:true,insertBlankRow:false,serverField:false,
            insertPageBreak:false,autoShow:false,topAutoShow:true,hideNewItems:false,measureFilter:false,
            includeNewItemsInFilter:false,itemPageCount:10,sortType:'manual',nonAutoSortDefault:false,
            defaultSubtotal:true,sumSubtotal:false,countASubtotal:false,avgSubtotal:false,maxSubtotal:false,
            minSubtotal:false,productSubtotal:false,countSubtotal:false,stdDevSubtotal:false,
            stdDevPSubtotal:false,varSubtotal:false,varPSubtotal:false,showPropCell:false,showPropTip:false,
            showPropAsCaption:false,defaultAttributeDrillState:false},
    },
    items:{sequence:[list('item',1)],attributes:{count:'uint'}},
    item:{
        attributes:{n:'string',t:'ItemType',h:'boolean',s:'boolean',sd:'boolean',f:'boolean',m:'boolean',
            c:'boolean',x:'uint',d:'boolean',e:'boolean'},
        defaults:{t:'data',h:false,s:false,sd:true,f:false,m:false,c:false,d:false,e:true},
    },
    autoSortScope:{sequence:[one('pivotArea')]},
    rowFields:{sequence:[list('field',1)],attributes:{count:'uint'},defaults:{count:0}},
    field:{attributes:{x:'int'},required:['x']},
    rowItems:{sequence:[list('i',1)],attributes:{count:'uint'}},
    i:{sequence:[list('x')],attributes:{t:'ItemType',r:'uint',i:'uint'},defaults:{t:'data',r:0,i:0}},
    colFields:{sequence:[list('field',1)],attributes:{count:'uint'},defaults:{count:0}},
    colItems:{sequence:[list('i',1)],attributes:{count:'uint'}},
    pageFields:{sequence:[list('pageField',1)],attributes:{count:'uint'}},
    pageField:{
        sequence:[optional('extLst')],
        attributes:{fld:'int',item:'uint',hier:'int',name:'string',cap:'string'},
        required:['fld'],
    },
    dataFields:{sequence:[list('dataField',1)],attributes:{count:'uint'}},
    dataField:{
        sequence:[optional('extLst')],
        attributes:{name:'string',fld:'uint',subtotal:'DataConsolidateFunction',showDataAs:'ShowDataAs',
            baseField:'int',baseItem:'uint',numFmtId:'uint'},
        required:['fld'],
        defaults:{subtotal:'sum',showDataAs:'normal',baseField:-1,baseItem:1048832},
    },
    formats:{sequence:[list('format',1)],attributes:{count:'uint'},defaults:{count:0}},
    format:{
        sequence:[one('pivotArea'),optional('extLst')],
        attributes:{action:'FormatAction',dxfId:'uint'},
        defaults:{action:'formatting'},
    },
    conditionalFormats:{sequence:[list('conditionalFormat',1)],attributes:{count:'uint'},defaults:{count:0}},
    conditionalFormat:{
        sequence:[one('pivotAreas'),optional('extLst')],
        attributes:{scope:'Scope',type:'Type',priority:'uint'},
        required:['priority'],
        defaults:{scope:'selection',type:'none'},
    },
    pivotAreas:{sequence:[list('pivotArea')],attributes:{count:'uint'}},
    chartFormats:{sequence:[list('chartFormat',1)],attributes:{count:'uint'},defaults:{count:0}},
    chartFormat:{
        sequence:[one('pivotArea')],
        attributes:{chart:'uint',format:'uint',series:'boolean'},
        required:['chart','format'],
        defaults:{series:false},
    },
    pivotHierarchies:{sequence:[list('pivotHierarchy',1)],attributes:{count:'uint'}},
    pivotHierarchy:{
        sequence:[optional('mps'),list('members'),optional('extLst')],
        attributes:{outline:'boolean',multipleItemSelectionAllowed:'boolean',subtotalTop:'boolean',
            showInFieldList:'boolean',dragToRow:'boolean',dragToCol:'boolean',dragToPage:'boolean',
            dragToData:'boolean',dragOff:'boolean',includeNewItemsInFilter:'boolean',caption:'string'},
        defaults:{outline:false,multipleItemSelectionAllowed:false,subtotalTop:false,showInFieldList:true,
            dragToRow:true,dragToCol:true,dragToPage:true,dragToData:false,dragOff:true,
            includeNewItemsInFilter:false},
    },
    mps:{sequence:[list('mp',1)],attributes:{count:'uint'}},
    mp:{
        attributes:{name:'string',showCell:'boolean',showTip:'boolean',showAsCaption:'boolean',nameLen:'uint',
            pPos:'uint',pLen:'uint',level:'uint',field:'uint'},
        required:['field'],
        defaults:{showCell:false,showTip:false,showAsCaption:false},
    },
    members:{sequence:[list('member',1)],attributes:{count:'uint',level:'uint'}},
    member:{attributes:{name:'string'},required:['name']},
    pivotTableStyleInfo:{
        attributes:{name:'string',showRowHeaders:'boolean',showColHeaders:'boolean',showRowStripes:'boolean',
            showColStripes:'boolean',showLastColumn:'boolean'},
    },
    filters:{sequence:[list('filter')],attributes:{count:'uint'},defaults:{count:0}},
    filter:{
        sequence:[one('autoFilter'),optional('extLst')],
        attributes:{fld:'uint',mpFld:'uint',type:'PivotFilterType',evalOrder:'int',id:'uint',iMeasureHier:'uint',
            iMeasureFld:'uint',name:'string',description:'string',stringValue1:'string',stringValue2:'string'},
        required:['fld','type','id'],
        defaults:{evalOrder:0},
    },
    rowHierarchiesUsage:{sequence:[list('rowHierarchyUsage',1)],attributes:{count:'uint'}},
    rowHierarchyUsage:{attributes:{hierarchyUsage:'int'},required:['hierarchyUsage']},
    colHierarchiesUsage:{sequence:[list('colHierarchyUsage',1)],attributes:{count:'uint'}},
    colHierarchyUsage:{attributes:{hierarchyUsage:'int'},required:['hierarchyUsage']},
};

function scalar(type:Scalar,raw:string,strict:boolean):Value|undefined {
    if(type==='string')return raw;
    const value=raw.trim();
    switch(type){
        case 'boolean':
            if(value==='1'||value==='true')return true;
            if(value==='0'||value==='false')return false;
            return;
        case 'dateTime':return xmlDateTime(value);
        case 'hex':return /^[\da-fA-F]{8}$/u.test(value)?value:undefined;
        case 'double':
            if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(value))return;
            return Number.isFinite(Number(value))?Number(value):undefined;
        case 'uint':case 'int':case 'ushort':case 'byte':{
            if(!/^[+-]?\d+$/u.test(value))return;
            const n=Number(value);
            const max=type==='uint'?0xffffffff:type==='int'?0x7fffffff:type==='ushort'?65535:255;
            return n>=(type==='int'?-0x80000000:0)&&n<=max?n:undefined;
        }
        default:
            if(strict&&type==='PivotAreaType'&&raw==='topRight')return;
            return enums[type].includes(raw)?raw:undefined;
    }
}

// Only the view gets defaults. Keep the original XML, including absent
// attributes, for any later save or conformance conversion.
export function pivotAttributes(node:Element) {
    const rule=rules[node.name.localName];
    if (!rule) throw new Error('Unknown XLSX pivot element');
    const values:Record<string,Value>={...rule.defaults};
    for(const {name,value} of node.attributes){
        const type=rule.attributes?.[name.localName];
    if(name.namespaceUri||type===undefined||!Object.hasOwn(rule.attributes??{},name.localName))continue;
        const v=scalar(type,value,node.name.namespaceUri.startsWith('http://purl.oclc.org/'));
        if(v!==undefined)values[name.localName]=v;
    }
    return Object.freeze(values);
}

// P1 §18.10 and P4 §15.6.1.1. A numeric date is a workbook serial, not a
// JavaScript epoch. Expose both source attributes and the effective value.
export function cacheProperties(root:Element) {
    const properties=pivotAttributes(root);
    const lastRefresh=properties.refreshedDateIso??properties.refreshedDate;
    const source=children(root,root.name.namespaceUri,'cacheSource')[0];
    const consolidation=source&&children(source,root.name.namespaceUri,'consolidation')[0];
    return {
        properties,...(lastRefresh!==undefined&&{lastRefresh}),
        ...(consolidation&&{consolidation:declaration(consolidation)}),
        ...section(root,['cacheHierarchies','kpis','tupleCache','calculatedMembers']),
    };
}

// Read-only metadata for sections that should not be evaluated by the local
// calculation engine (MDX, OLAP hierarchies, server formats and view rules).
// Follow only declared children, never opaque extensions or another host.
type Declaration = Readonly<{name:string;attributes:Readonly<Record<string,Value>>;children:readonly Declaration[]}>;
function declaration(node:Element):Declaration {
    const name=node.name.localName;
    const nested=children(node,node.name.namespaceUri).filter(child=>
        child.name.localName!=='extLst'&&child.name.localName!=='autoFilter'&&
        rules[name]?.sequence?.some(slot=>slot.names.includes(child.name.localName)));
    return Object.freeze({name,attributes:pivotAttributes(node),children:Object.freeze(nested.map(declaration))});
}
function section(root:Element,names:string[]) {
    const items=children(root,root.name.namespaceUri).filter(child=>names.includes(child.name.localName));
    return items.length?{declarations:Object.freeze(items.map(declaration))}:{};
}
export function reportProperties(root:Element) {
    return {properties:pivotAttributes(root),...section(root,[
        'formats','conditionalFormats','chartFormats','pivotHierarchies','filters','rowHierarchiesUsage','colHierarchiesUsage',
    ])};
}

export function cacheFieldProperties(element:Element) {
    const map=children(element,element.name.namespaceUri,'mpMap');
    const shared=children(element,element.name.namespaceUri,'sharedItems')[0];
    return {
        properties:pivotAttributes(element),
        ...(shared&&{sharedItemProperties:pivotAttributes(shared)}),
        ...(map.length&&{propertyMappings:Object.freeze(map.map(m=>Number(attr(m,'v')??0)))}),
    };
}

function fail(path:string,element:string,reason:string):never {
    throw new Error('XLSX pivot '+path+' <'+element+'> '+reason);
}

// x in a record, a discrete group or an area reference is CT_Index.
// x on an axis or a member property and mpMap are CT_X (signed, default 0).
const indexParents=new Set(['r','reference','discretePr']);
const valueElements=new Set(['m','n','s','d','e','b']);
const fieldReferences:Record<string,string[]>={
    calculatedItem:['field'],fieldUsage:['x'],tpl:['fld'],mp:['field'],filter:['fld','mpFld'],
};
export function validatePivotContent(root:Element,path:string,fieldCount:number) {
    const ns=root.name.namespaceUri,strict=ns.startsWith('http://purl.oclc.org/');
    const relationships=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const check=(node:Element,parent:string)=>{
        const tag=node.name.localName;
        if(tag==='extLst'||tag==='autoFilter')return;
        const key=tag==='x'&&indexParents.has(parent)?'sharedIndex':tag;
        const rule=rules[key];
        if(!rule)fail(path,tag,'unknown element');
        if(text(node).trim())fail(path,tag,'unexpected text');
        for(const {name,value} of node.attributes){
            // Extension and relationship attributes have separate bindings.
            if(name.namespaceUri){
                if(name.localName==='id'&&name.namespaceUri.endsWith('/relationships')&&
                    (name.namespaceUri!==relationships||!['pivotSelection','worksheetSource','rangeSet','pivotCacheDefinition'].includes(tag)))
                    fail(path,tag,'misplaced relationship id');
                continue;
            }
            const nameKey=name.localName;
            const type=rule.attributes?.[nameKey];
            if(type===undefined||!rule.attributes||!Object.hasOwn(rule.attributes,nameKey)||
                (strict&&tag==='pivotCacheDefinition'&&nameKey==='refreshedDate'))fail(path,tag,'unexpected @'+nameKey);
            const parsed=scalar(type,value,strict);
            if(parsed===undefined)fail(path,tag,'invalid @'+nameKey);
            if(fieldReferences[tag]?.includes(nameKey)&&Number(parsed)>=fieldCount)fail(path,tag,'@'+nameKey+' field index outside cache');
        }
        if(rule.required)for(const k of rule.required)if(attr(node,k)===undefined)fail(path,tag,'missing @'+k);
        const parts=children(node);
        let index=0;
        if(rule.sequence)for(const step of rule.sequence){
            const start=index;
            while(index<parts.length&&index-start<step.max){
                const part=itemAt(parts, index);
                if(part.name.namespaceUri!==ns||!step.names.includes(part.name.localName))break;
                index++;
            }
            if(index-start<step.min)fail(path,tag,'expected '+step.names.join('|')+' in order');
        }
        if(index<parts.length)fail(path,tag,'unexpected or misplaced '+itemAt(parts, index).name.qualifiedName);

        // @count on cacheHierarchy measures OLAP levels and on pivotSelection
        // counts selections. Neither is the number of XML children.
        // sortByTuple is a sort key, not an additional tuple in a named set.
        const count=(key:string,member?:string)=>{
            const raw=attr(node,key);
            if(raw===undefined)return;
            let actual=0;
            for(const item of parts)if(member?item.name.localName===member:item.name.localName!=='extLst')actual++;
            if(Number(raw)!==actual)fail(path,tag,'@'+key+' does not match '+actual+' members');
        };
        if(rule.attributes?.count&&tag!=='cacheHierarchy'&&tag!=='pivotSelection')count('count',tag==='set'?'tpls':undefined);
        if(valueElements.has(tag))count('cp','x');
        if(tag==='cacheField')count('mappingCount','mpMap');
        if(tag==='tpls'||tag==='sortByTuple')count('c');
        if(tag==='filters'){
            const ids=new Set<number>();
            for(const item of parts){
                const id=Number(attr(item,'id'));
                if(ids.has(id))fail(path,tag,'duplicate filter id');
                ids.add(id);
            }
        }
        if(tag==='cacheSource'){
            const source=attr(node,'type'),input=parts[0]?.name.localName;
            if((source==='consolidation')!==(input==='consolidation')||input==='worksheetSource'&&source!=='worksheet')
                fail(path,tag,'source does not match '+source);
        }
        if(tag==='consolidation'){
            const pages=children(node,ns,'pages')[0];
            const lengths=pages?children(pages,ns,'page').map(p=>children(p,ns,'pageItem').length):[];
            for(const range of children(itemAt(parts,parts.length-1),ns,'rangeSet')){
                for(let i=0;i<4;i++){
                    const value=attr(range,'i'+(i+1));
                    if(value!==undefined&&Number(value)>=(lengths[i]??0))fail(path,'rangeSet','i'+(i+1)+' outside page');
                }
            }
        }
        for(const part of parts)check(part,tag);
    };
    check(root,'');
}

// P1 §18.3.1.69, P4 §15.10.16. Relationship IDs are sheet-local. A
// selection with no r:id remains unbound even on a single-report sheet.
type Report={sourcePart:string;partPath:string;relationshipId:string;fields:readonly unknown[]};
type Inspection={profile:{spreadsheetml:string;relationshipAttributes:string};parts:{workbook:string}};
export function pivotSelections(entries:ReadonlyMap<string,Uint8Array>,inspection:Inspection,reports:Report[]){
    const ns=inspection.profile.spreadsheetml;
    const owners=new Map<string,Map<string,Report>>();
    for(const report of reports){
        if(report.sourcePart===inspection.parts.workbook)continue;
        if(!owners.has(report.sourcePart))owners.set(report.sourcePart,new Map<string, Report>());
        owners.get(report.sourcePart)?.set(report.relationshipId,report);
    }
    const result: Array<{sourcePart:string;workbookViewId:number;relationshipId?:string;report?:string;properties:Declaration['attributes'];area?:Declaration}>=[];
    for(const [path,targets] of owners){
        const root=inspectXlsxPartTree(entries,path).children.find(n => n.kind === 'element');
        if(root?.name.localName!=='worksheet')continue;
        for(const group of children(root,ns,'sheetViews'))for(const view of children(group,ns,'sheetView')){
            let count=0,ended=false;
            for(const item of children(view,ns)){
                const key=item.name.localName;
                if(key==='extLst')ended=true;
                if(key!=='pivotSelection'){
                    if(count&&(key==='pane'||key==='selection'))fail(path,'sheetView','misplaced '+key);
                    continue;
                }
                if(ended||++count>4)fail(path,'sheetView','misplaced or excess pivotSelection');
                const relationshipId=attr(item,'id',inspection.profile.relationshipAttributes);
                const report=relationshipId===undefined?undefined:targets.get(relationshipId);
                if(relationshipId!==undefined&&!report)fail(path,key,'unbound relationship '+relationshipId);
                validatePivotContent(item,path,report?.fields.length??0);
                const selection=declaration(item),values=selection.attributes;
                if(Number(values.activeRow)>=1048576||Number(values.activeCol)>=16384||
                    Number(values.previousRow)>1048576||Number(values.previousCol)>16384)
                    fail(path,key,'selection outside worksheet');
                result.push(Object.freeze({
                    sourcePart:path,workbookViewId:Number(attr(view,'workbookViewId')),...optionalField('relationshipId', relationshipId),
                    ...optionalField('report', report?.partPath),properties:selection.attributes,...optionalField('area', selection.children[0]),
                }));
            }
        }
    }
    return result.length?{pivotSelections:Object.freeze(result)}:{};
}

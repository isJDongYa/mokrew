// A named profile is a closed, versioned argument shape for callers that
// need fail-closed validation. The unprofiled local history remains readable.
// Each variant lists *all* non-envelope fields. Missing or extra fields,
// including a mixture of two variants, fail before a transaction is opened.
const declarations:Readonly<Record<string,readonly [string,...string[]]>>={
  'document.batch': ['source,transaction','commands=arrayN'],
  'document.removeDigitalSignatures': ['source','default'],
  'document.setConformance': ['source','conformance=string'],
  'sheet.addCamera': ['source','anchor=oneCell,dataBase64=string,name=string,sheetId=string,source=string'],
  'sheet.addChart': ['source','anchor=oneCell,categoriesFormula=string,chartType=area,legend=false,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=bar,legend=true,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=bar,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=combo,extraSeries=array1,legend=true,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=horizontalBar,legend=false,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=line,legend=false,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=pie,legend=false,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=radar,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=scatter,legend=false,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=stock,extraSeries=arrayN,name=string,seriesName=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=bar,legend=true,manualLayout=object,name=string,seriesNameFormula=string,sheetId=string,title=string,valuesFormula=string','anchor=oneCell,categoriesFormula=string,chartType=scatter,legend=true,manualLayout=object,name=string,seriesNameFormula=string,sheetId=string,title=string,valuesFormula=string'],
  'sheet.addFileAttachment': ['source','cell=string,dataBase64=string,fileName=string,previewBase64=string,sheetId=string'],
  'sheet.setCellCheckbox': ['source','cell=string,checked=true,sheetId=string','cell=string,checked=false,sheetId=string','cell=string,checked=null,sheetId=string','cell=string,remove=true,sheetId=string'],
  'sheet.deleteFormControl': ['source','controlId=string,sheetId=string'],
  'sheet.addFormControl': ['source','cell=string,controlType=string,name=string,sheetId=string'],
  'sheet.setFormControlProperties': ['source','controlId=string,name=string,sheetId=string','controlId=string,inputRange=string,sheetId=string','controlId=string,disabled=true,sheetId=string','controlId=string,disabled=false,sheetId=string'],
  'sheet.setFormControlValue': ['source','controlId=string,sheetId=string,value=number'],
  'sheet.addFormCheckbox': ['source','cell=string,name=string,sheetId=string'],
  'sheet.addImage': ['source','anchor=oneCell,dataBase64=string,mimeType=string,name=string,sheetId=string'],
  'sheet.addShape': ['source','anchor=oneCell,fill=string,geometry=string,name=string,sheetId=string','anchor=oneCell,geometry=string,name=string,sheetId=string,text=string'],
  'sheet.addTable': ['source','columns=arrayN,name=string,range=area,sheetId=string','columns=arrayN,localQuery=object,name=string,range=area,sheetId=string','columns=arrayN,localQuery=object,range=area,sheetId=string'],
  'sheet.addTextBox': ['source','anchor=oneCell,name=string,sheetId=string,text=string'],
  'sheet.addThreadedComment': ['source','author=object,cell=string,createdAt=string,parentId=string,sheetId=string,text=string','author=object,cell=string,createdAt=string,parentId=undefined,sheetId=string,text=string','author=object,cell=string,createdAt=string,sheetId=string,text=string'],
  'sheet.addWordArt': ['source','anchor=oneCell,color=string,name=string,preset=string,sheetId=string,text=string'],
  'sheet.appendRecord': ['domain','destination=string,range=area,sheet=string,sheetId=string,values=arrayN','destination=string,range=area,sheetId=string,values=arrayN','destination=string,range=cell,sheetId=string,values=arrayN'],
  'sheet.applyGoalSeek': ['source','goal=number,input=string,maximum=number,minimum=number,proposed=number,sheetId=string,target=string'],
  'sheet.applyWhatIfScenario': ['source','name=string,sheetId=string'],
  'sheet.autoFitColumns': ['domain','max=number,min=number,sheetId=string'],
  'sheet.autoFitRows': ['domain','max=number,min=number,sheetId=string'],
  'sheet.autoSumSelection': ['domain','range=area,sheetId=string','range=cell,sheetId=string'],
  'sheet.categorizedSubtotal': ['domain','columns=arrayN,destination=string,groupColumn=number,operation=AVERAGE,range=area,sheetId=string'],
  'sheet.consolidateRanges': ['domain','allowOverwrite=true,destination=string,operation=SUM,sheetId=string,sources=arrayN,useLeftColumn=true,useTopRow=true','destination=string,operation=SUM,sheet=string,sheetId=string,sources=arrayN','destination=string,operation=SUM,sheetId=string,sources=arrayN,useLeftColumn=false,useTopRow=false','destination=string,operation=SUM,sheetId=string,sources=arrayN,useLeftColumn=true,useTopRow=true'],
  'sheet.copyCell': ['source','destinationCell=string,destinationSheetId=string,paste=all,sourceCell=string,sourceSheetId=string','destinationCell=string,destinationSheetId=string,paste=formulas,sourceCell=string,sourceSheetId=string','destinationCell=string,destinationSheetId=string,paste=values,sourceCell=string,sourceSheetId=string'],
  'sheet.copyChart': ['source','anchor=twoCell,drawingId=string,sheetId=string,sourceSheetId=string'],
  'sheet.copyRange': ['source','destinationCell=string,destinationSheetId=string,paste=values,range=area,sourceSheetId=string','destinationCell=string,destinationSheetId=string,range=area,sourceSheetId=string'],
  'sheet.createPivotChart': ['source','anchor=oneCell,cell=string,chartType=bar,name=string,sheetId=string,title=string'],
  'sheet.createPivotTable': ['domain','columnField=number,destination=string,name=string,range=area,rowField=number,sheetId=string,sourceSheetId=string,subtotal=string,valueField=number'],
  'sheet.createWhatIfTable': ['source','input1=string,input2=string,orientation=string,range=area,sheetId=string','input1=string,orientation=string,range=area,sheetId=string'],
  'sheet.deleteCells': ['source','direction=left,range=cell,sheetId=string','direction=up,range=area,sheetId=string'],
  'sheet.deleteColumns': ['source','count=one,sheetId=string,startColumn=number'],
  'sheet.deleteComment': ['source','cell=string,noteId=string,sheetId=string'],
  'sheet.deleteConditionalFormattingRule': ['domain','ruleId=string,sheetId=string'],
  'sheet.deleteDataValidation': ['domain','sheetId=string,validationId=string'],
  'sheet.deleteDrawing': ['source','drawingId=string,sheetId=string','deleteAttachment=true,drawingId=string,sheetId=string'],
  'sheet.deleteHyperlink': ['domain','range=cell,sheetId=string'],
  'sheet.deleteRows': ['source','count=many,sheetId=string,startRow=number','count=one,sheetId=string,startRow=number'],
  'sheet.deleteSparklineGroup': ['source','groupId=string,sheetId=string'],
  'sheet.deleteTable': ['source','sheetId=string,tableId=string'],
  'sheet.deleteThreadedComment': ['source','commentId=string,sheetId=string'],
  'sheet.editFormulaGroup': ['source','expression=string,groupKind=string,master=string,range=area,sheetId=string'],
  'sheet.filterPivotField': ['source','filters=array1,pivotId=string,sheetId=string'],
  'sheet.filterPivotSlicer': ['source','cachePart=string,items=array1,name=string,sheetId=string','cachePart=string,items=arrayN,name=string,sheetId=string'],
  'sheet.filterPivotTimeline': ['source','cachePart=string,end=string,name=string,sheetId=string,start=string'],
  'sheet.filterRange': ['domain','acceptedValues=array1,column=number,hasHeader=true,range=area,sheetId=string'],
  'sheet.insertCellImage': ['source','alt=string,cell=string,dataBase64=string,mimeType=string,sheetId=string','cell=string,dataBase64=string,mimeType=string,sheetId=string','alt=string,cell=string,dataBase64=string,mimeType=string,sheetId=string,storage=string','cell=string,dataBase64=string,mimeType=string,sheetId=string,storage=string'],
  'sheet.insertCells': ['source','direction=down,range=area,sheetId=string','direction=right,range=area,sheetId=string'],
  'sheet.insertColumns': ['domain,source','beforeColumn=number,count=many,sheetId=string','beforeColumn=number,count=one,sheetId=string'],
  'sheet.insertTableSlicer': ['source','caption=string,cell=string,field=number,sheetId=string,tableId=string'],
  'sheet.editSlicer': ['source','cachePart=string,caption=string,columns=number,height=number,missingMode=string,name=string,sheetId=string','buttonWidth=number,cachePart=string,caption=string,columns=number,descending=true,height=number,missingMode=string,name=string,sheetId=string,showCaption=true,style=string','buttonWidth=number,cachePart=string,caption=string,columns=number,descending=true,height=number,missingMode=string,name=string,sheetId=string,showCaption=false,style=string','buttonWidth=number,cachePart=string,caption=string,columns=number,descending=false,height=number,missingMode=string,name=string,sheetId=string,showCaption=true,style=string','buttonWidth=number,cachePart=string,caption=string,columns=number,descending=false,height=number,missingMode=string,name=string,sheetId=string,showCaption=false,style=string'],
  'sheet.insertPivotSlicer': ['source','caption=string,cell=string,field=number,pivotId=string,sheetId=string'],
  'sheet.insertRows': ['domain,source','beforeRow=number,count=many,sheetId=string','beforeRow=number,count=one,sheetId=string'],
  'sheet.insertSparkline': ['source','destination=string,sheetId=string,source=string,type=line'],
  'sheet.manageStructuredTable': ['source','action=create,header=true,name=string,range=area,sheetId=string'],
  'sheet.mergeCells': ['domain','discardCoveredContent=true,range=area,sheetId=string','range=area,sheetId=string'],
  'sheet.moveCell': ['source','destinationCell=string,destinationSheetId=string,sheetId=string,sourceCell=string,sourceSheetId=string'],
  'sheet.moveChartToSheet': ['source','drawingId=string,name=string,sheetId=string'],
  'sheet.moveColumns': ['source','before=number,count=one,sheetId=string,startColumn=number'],
  'sheet.moveRange': ['source','destinationCell=string,destinationSheetId=string,range=area,sourceSheetId=string'],
  'sheet.moveRows': ['source','before=number,count=one,sheetId=string,startRow=number'],
  'sheet.recalculate': ['domain','sheetId=string'],
  'sheet.refreshChartCaches': ['source','drawingId=string,sheetId=string'],
  'sheet.refreshPivotCache': ['source','pivotId=string,sheetId=string','pivotId=string,sheetId=string,sourceRange=string'],
  'sheet.refreshWorksheetCharts': ['source','sheetId=string'],
  'sheet.removeDuplicates': ['domain','columns=arrayN,hasHeader=true,range=area,sheetId=string'],
  'sheet.replaceDrawingImage': ['source','dataBase64=string,drawingId=string,mimeType=string,sheetId=string'],
  'sheet.revisePivotFields': ['source','columnField=null,pivotId=string,presentation=object,rowField=number,sheetId=string,subtotal=string,valueField=number','columnField=number,pivotId=string,presentation=object,rowField=number,sheetId=string,subtotal=string,valueField=number','columnField=null,grouping=null,pivotId=string,rowField=number,sheetId=string,subtotal=string,valueField=number','columnField=null,grouping=object,pivotId=string,rowField=number,sheetId=string,subtotal=string,valueField=number','columnField=number,pivotId=string,rowField=number,sheetId=string,subtotal=string,valueField=number'],
  'sheet.saveWhatIfScenario': ['source','inputs=arrayN,name=string,sheetId=string'],
  'sheet.setAutoFilter': ['source','filter=object,sheetId=string'],
  'sheet.setAutoFilterColumn': ['domain','color=string,columnId=number,criteria=color,reference=area,sheetId=string','columnId=number,criteria=custom,reference=area,sheetId=string','columnId=number,criteria=custom,sheetId=string','columnId=number,criteria=null,reference=area,sheetId=string','columnId=number,criteria=null,sheetId=string','columnId=number,criteria=values,reference=area,sheetId=string','columnId=number,criteria=values,sheetId=string'],
  'sheet.setBackgroundImage': ['source','image=null,sheetId=string','image=object,sheetId=string'],
  'sheet.setCell': ['domain,source','cell=string,formula=normal,sheet=string,value=null','cell=string,formula=normal,sheet=string,value=number','cell=string,sheet=string,value=false','cell=string,sheet=string,value=null','cell=string,sheet=string,value=number','cell=string,sheet=string,value=string','cell=string,sheet=string,value=true'],
  'sheet.setCellProperties': ['source','cell=string,phonetic=true,sheetId=string'],
  'sheet.setCellWatches': ['source','sheetId=string,watches=array1'],
  'sheet.setChartAxisScale': ['source','axisId=string,drawingId=string,logarithmicBase=null,maximum=null,minimum=null,sheetId=string','axisId=string,drawingId=string,logarithmicBase=null,maximum=null,minimum=number,sheetId=string','axisId=string,drawingId=string,logarithmicBase=null,maximum=number,minimum=null,sheetId=string','axisId=string,drawingId=string,logarithmicBase=null,maximum=number,minimum=number,sheetId=string','axisId=string,drawingId=string,logarithmicBase=null,sheetId=string','axisId=string,drawingId=string,logarithmicBase=number,maximum=null,minimum=null,sheetId=string','axisId=string,drawingId=string,logarithmicBase=number,maximum=null,minimum=number,sheetId=string','axisId=string,drawingId=string,logarithmicBase=number,maximum=number,minimum=null,sheetId=string','axisId=string,drawingId=string,logarithmicBase=number,maximum=number,minimum=number,sheetId=string','axisId=string,drawingId=string,logarithmicBase=number,sheetId=string','axisId=string,drawingId=string,maximum=number,minimum=number,sheetId=string'],
  'sheet.setChartCategoryAxis': ['source','categoryAxis=string,drawingId=string,sheetId=string'],
  'sheet.setChartDataLabels': ['source','drawingId=string,position=string,seriesIndex=number,sheetId=string,showCategory=true,showValue=true'],
  'sheet.setChartErrorBars': ['source','amount=number,drawingId=string,endCaps=false,seriesIndex=number,sheetId=string','amount=number,drawingId=string,endCaps=true,seriesIndex=number,sheetId=string'],
  'sheet.setChartSource': ['source','drawingId=string,rows=false,sheetId=string,source=string'],
  'sheet.setChartSelection': ['source','categories=array0,drawingId=string,series=array0,sheetId=string','categories=array0,drawingId=string,series=array1,sheetId=string','categories=array0,drawingId=string,series=arrayN,sheetId=string','categories=array1,drawingId=string,series=array0,sheetId=string','categories=array1,drawingId=string,series=array1,sheetId=string','categories=array1,drawingId=string,series=arrayN,sheetId=string','categories=arrayN,drawingId=string,series=array0,sheetId=string','categories=arrayN,drawingId=string,series=array1,sheetId=string','categories=arrayN,drawingId=string,series=arrayN,sheetId=string','categories=array0,drawingId=string,series=array0,seriesOrder=arrayN,sheetId=string','categories=array0,drawingId=string,series=array1,seriesOrder=arrayN,sheetId=string','categories=array0,drawingId=string,series=arrayN,seriesOrder=arrayN,sheetId=string','categories=array1,drawingId=string,series=array0,seriesOrder=arrayN,sheetId=string','categories=array1,drawingId=string,series=array1,seriesOrder=arrayN,sheetId=string','categories=array1,drawingId=string,series=arrayN,seriesOrder=arrayN,sheetId=string','categories=arrayN,drawingId=string,series=array0,seriesOrder=arrayN,sheetId=string','categories=arrayN,drawingId=string,series=array1,seriesOrder=arrayN,sheetId=string','categories=arrayN,drawingId=string,series=arrayN,seriesOrder=arrayN,sheetId=string'],
  'sheet.setChartElements':['source','builtInStyle=number,drawingId=string,sheetId=string','drawingId=string,dropLines=true,sheetId=string','drawingId=string,manualLayout=null,sheetId=string','drawingId=string,manualLayout=object,sheetId=string','drawingId=string,remove=string,seriesIndex=number,sheetId=string'],
  'sheet.setChartAppearance': ['source','color=string,drawingId=string,element=string,sheetId=string','color=string,drawingId=string,pointIndex=number,seriesIndex=number,sheetId=string','color=string,drawingId=string,seriesIndex=number,sheetId=string'],
  'sheet.setChartDisplay': ['source','blanks=string,drawingId=string,sheetId=string,visibleOnly=false','blanks=string,drawingId=string,sheetId=string,visibleOnly=true'],
  'sheet.setChartTitle': ['source','drawingId=string,sheetId=string,title=string'],
  'sheet.setChartLegend': ['source','drawingId=string,position=string,sheetId=string'],
  'sheet.setChartSecondaryAxis': ['source','drawingId=string,secondary=false,seriesIndex=number,sheetId=string','drawingId=string,secondary=true,seriesIndex=number,sheetId=string'],
  'sheet.setChartTrendline': ['source','displayEquation=false,drawingId=string,seriesIndex=number,sheetId=string','displayEquation=true,drawingId=string,seriesIndex=number,sheetId=string'],
  'sheet.setChartType': ['source','chartType=line,drawingId=string,sheetId=string'],
  'sheet.setColumnProperties': ['domain','bestFit=false,max=number,min=number,sheetId=string,width=number','customWidth=true,max=number,min=number,sheetId=string,width=number','hidden=false,max=number,min=number,sheetId=string','hidden=true,max=number,min=number,sheetId=string'],
  'sheet.setComment': ['source','author=string,cell=string,sheetId=string,text=plain'],
  'sheet.setCommentLayout': ['source','cell=string,sheetId=string,visible=true','cell=string,sheetId=string,visible=false','cell=string,reset=true,sheetId=string'],
  'sheet.setConditionalFormattingRule': ['domain','aboveAverage=true,bottom=false,differentialStyle=object,dxfId=number,equalAverage=false,formattingId=string,formattingIndex=number,formulas=array1,id=string,index=number,operator=string,percent=false,pivot=false,priority=number,ranges=array1,ruleId=string,sheetId=string,stopIfTrue=false,type=cellIs,uid=string','aboveAverage=true,bottom=false,differentialStyle=object,dxfId=number,equalAverage=false,formattingId=string,formattingIndex=number,formulas=array1,id=string,index=number,percent=false,pivot=false,priority=number,ranges=arrayN,ruleId=string,sheetId=string,stopIfTrue=true,type=expression,uid=string','format=object,formulas=array1,priority=number,ranges=array1,sheetId=string,type=expression','format=object,formulas=array1,priority=number,ranges=arrayN,ruleId=undefined,sheetId=string,stopIfTrue=true,type=expression','formulas=array1,priority=number,ranges=array1,sheetId=string,type=expression'],
  'sheet.setCustomProperties': ['source','properties=array1,sheetId=string'],
  'sheet.setCustomViews': ['source','sheetId=string,views=array1'],
  'sheet.setDataValidation': ['domain','allowBlank=false,error=string,errorStyle=string,errorTitle=string,formula1=string,id=string,imeMode=string,index=number,operator=string,prompt=string,promptTitle=string,ranges=arrayN,sheetId=string,showDropDown=false,showErrorMessage=true,showInputMessage=true,source=string,type=custom,uid=string,validationId=string','allowBlank=false,error=string,errorStyle=string,errorTitle=string,formula1=string,id=string,imeMode=string,index=number,operator=string,prompt=string,promptTitle=string,ranges=arrayN,sheetId=string,showDropDown=false,showErrorMessage=true,showInputMessage=true,source=string,type=list,uid=string,validationId=string','allowBlank=true,error=string,errorStyle=string,errorTitle=string,formula1=string,id=string,imeMode=string,index=number,operator=string,prompt=string,promptTitle=string,ranges=arrayN,sheetId=string,showDropDown=false,showErrorMessage=true,showInputMessage=true,source=string,type=list,uid=string,validationId=string','formula1=string,ranges=array1,sheetId=string,source=string,type=list','formula1=string,ranges=arrayN,sheetId=string,showErrorMessage=true,source=string,type=custom,validationId=undefined','formula1=string,ranges=arrayN,sheetId=string,showErrorMessage=true,source=string,type=list,validationId=undefined'],
  'sheet.setDrawingAlternativeText': ['source','alt=string,drawingId=string,sheetId=string'],
  'sheet.setDrawingAnchor': ['source','anchor=oneCell,drawingId=string,sheetId=string'],
  'sheet.setDrawingCrop': ['source','crop=object,drawingId=string,sheetId=string'],
  'sheet.setShapeText': ['source','drawingId=string,sheetId=string,text=string'],
  'sheet.groupDrawings': ['source','drawingIds=array1,sheetId=string','drawingIds=arrayN,sheetId=string'],
  'sheet.setDrawingAppearance': ['source','appearance=object,drawingId=string,sheetId=string'],
  'sheet.setDrawingRotation': ['source','drawingId=string,rotation=number,sheetId=string'],
  'sheet.setFormCheckboxState': ['source','checked=false,controlId=string,sheetId=string','checked=true,controlId=string,sheetId=string'],
  'sheet.setFormControlLink': ['source','controlId=string,linkedCell=string,sheetId=string'],
  'sheet.setFormatProperties': ['domain','customHeight=true,defaultRowHeight=number,sheetId=string'],
  'sheet.setHyperlink': ['domain','location=string,range=cell,sheetId=string,target=string','location=string,range=cell,sheetId=string,tooltip=string','range=cell,sheetId=string,target=string','range=cell,sheetId=string,target=string,tooltip=string'],
  'sheet.setIgnoredErrors': ['source','errors=array1,sheetId=string'],
  'sheet.setOutline': ['source','action=collapse,axis=string,first=number,last=number,level=number,sheetId=string','action=expand,axis=string,first=number,last=number,level=number,sheetId=string','action=group,axis=string,first=number,last=number,sheetId=string','action=clear,axis=string,sheetId=string','action=ungroup,axis=string,first=number,last=number,sheetId=string','action=showLevel,axis=string,level=number,sheetId=string'],
  'sheet.setPhoneticProperties': ['source','properties=object,sheetId=string'],
  'sheet.setPivotConnections':['source','connections=array1,pivotId=string,sheetId=string'],
  'sheet.setPivotCalculation':['source','formula=string,mode=field,name=string,pivotId=string,sheetId=string','formula=string,mode=item,name=string,pivotId=string,sheetId=string','mode=order,order=arrayN,pivotId=string,sheetId=string','mode=order,order=array1,pivotId=string,sheetId=string'],
  'sheet.setPivotOptions':['source','name=string,pivotId=string,sheetId=string','pivotId=string,sheetId=string,showDrill=false'],
  'sheet.setPivotGroupCollapsed': ['source','collapsed=true,pivotId=string,rowIndex=number,sheetId=string'],
  'sheet.setPrintSettings': ['source','printOptions=object,sheetId=string'],
  'sheet.setProperties': ['domain','codeName=string,sheetId=string'],
  'sheet.setProtectedRanges': ['source','ranges=array1,sheetId=string'],
  'sheet.setProtection': ['source','protection=null,sheetId=string','protection=object,sheetId=string'],
  'sheet.setQueryTableRange': ['source','part=string,range=area,sheetId=string'],
  'sheet.setRange': ['domain','sheet=string,startCell=string,values=array1','sheet=string,startCell=string,values=arrayN','queryRefresh=object,sheet=string,startCell=string,values=array1','queryRefresh=object,sheet=string,startCell=string,values=arrayN'],
  'sheet.setRangeStyle': ['domain,source','range=area,sheetId=string,style=object','range=cell,replace=true,sheetId=string,style=object','range=cell,sheetId=string,style=object'],
  'sheet.setRichValue': ['source','cell=string,richValue=null,sheetId=string','cell=string,richValue=object,sheetId=string'],
  'sheet.setRowProperties': ['domain','height=number,row=number,sheetId=string','hidden=false,row=number,sheetId=string','hidden=true,row=number,sheetId=string'],
  'sheet.setScenarios': ['source','scenarios=object,sheetId=string'],
  'sheet.setSharedString': ['source','cell=string,item=plain,sheetId=string'],
  'sheet.setSmartTags': ['source','cells=array1,sheetId=string'],
  'sheet.setSortState': ['source','sheetId=string,sortState=object'],
  'sheet.setSparklineGroup': ['source','sheetId=string,sparklines=array1'],
  'sheet.setSparklineType': ['source','groupId=string,sheetId=string,type=column','groupId=string,sheetId=string,type=line','groupId=string,sheetId=string,type=stacked'],
  'sheet.setTabColor': ['source','rgb=string,sheetId=string'],
  'sheet.setThreadedCommentText': ['source','commentId=string,sheetId=string,text=string'],
  'sheet.setThreadedCommentDone': ['source','commentId=string,done=false,sheetId=string','commentId=string,done=true,sheetId=string'],
  'sheet.setTypedCell': ['domain,source','cell=string,content=blank,sheetId=string','cell=string,content=date,sheetId=string','cell=string,content=error,sheetId=string','cell=string,content=inlineString,sheetId=string','cell=string,content=number,formula=dataTable,sheetId=string','cell=string,content=number,formula=normal,sheetId=string','cell=string,content=number,sheetId=string'],
  'sheet.setViewState': ['domain,source','pane=null,sheetId=string,workbookViewId=number','pane=object,sheetId=string,workbookViewId=number','sheetId=string,showGridLines=false,workbookViewId=number','sheetId=string,showRowColumnHeaders=false,workbookViewId=number'],
  'sheet.setWebPublishItems': ['source','items=array1,sheetId=string'],
  'sheet.sortRange': ['domain,source','hasHeader=true,keys=array1,range=area,sheetId=string','hasHeader=true,keys=arrayN,range=area,sheetId=string','keys=array1,range=area,sheetId=string'],
  'sheet.textToColumns': ['domain','breaks=arrayN,destination=string,range=area,sheetId=string','columns=arrayN,delimiter=string,destination=string,range=area,sheetId=string'],
  'sheet.unmergeCells': ['domain','range=area,sheetId=string'],
  'sheet.updateChartSeries': ['source','categoriesFormula=string,drawingId=string,seriesIndex=number,seriesName=string,sheetId=string,valuesFormula=string','drawingId=string,remove=true,seriesIndex=number,sheetId=string','categoriesFormula=string,drawingId=string,seriesIndex=number,seriesNameFormula=string,sheetId=string,valuesFormula=string','drawingId=string,seriesIndex=number,seriesNameFormula=string,sheetId=string'],
  'sheet.updateTable': ['source','sheetId=string,style=object,tableId=string','autoFilter=false,sheetId=string,tableId=string','autoFilter=true,sheetId=string,tableId=string','name=string,sheetId=string,tableId=string'],
  'workbook.addSheet': ['source','name=string','name=string,position=number'],
  'workbook.captureRtd': ['domain','payload=string'],
  'workbook.compactSharedStrings': ['source','default'],
  'workbook.copySheet': ['source','name=string,sheetId=string'],
  'workbook.copyWorksheetFrom': ['service','sheetId=string,sourceId=string,sourceRevision=number'],
  'workbook.createChartDashboard': ['source','name=string,range=area,sheetId=string'],
  'workbook.deleteCalculationChain': ['source','default'],
  'workbook.deleteCustomView': ['source','guid=string'],
  'workbook.deleteDefinedName': ['source','name=string','name=string,scopeSheetId=string'],
  'workbook.deleteSheet': ['source','sheetId=string'],
  'workbook.disableExternalRefresh': ['source','default'],
  'workbook.importDelimitedSheet': ['source','expectedColumns=number,name=string,sourceSha256=string,values=arrayN','expectedColumns=number,name=string,values=arrayN','name=string,values=arrayN','expectedColumns=number,localQuery=object,name=string,sourceSha256=string,values=arrayN','expectedColumns=number,localQuery=object,name=string,values=arrayN','localQuery=object,name=string,values=arrayN'],
  'workbook.importWorksheet': ['source','transfer=object'],
  'workbook.moveDefinedNameScope': ['source','destinationScopeSheetId=string,name=string','destinationScopeSheetId=string,name=string,scopeSheetId=string','name=string,scopeSheetId=string'],
  'workbook.moveSheet': ['domain,source','position=number,sheetId=string'],
  'workbook.rebuildCalculationChain': ['source','default'],
  'workbook.recalculate': ['domain','default','formulaViewport=object'],
  'workbook.refreshLinkedWorkbook': ['source','base64=string,part=string,path=string'],
  'workbook.removeConnection': ['source','connectionId=number'],
  'workbook.removeExternalReference': ['source','externalReferenceId=string','externalReferenceId=string,keepValues=true,part=string'],
  'workbook.removePivotCache': ['source','cacheId=number'],
  'workbook.renameDefinedName': ['source','name=string,newName=string','name=string,newName=string,scopeSheetId=string'],
  'workbook.renameSheet': ['domain,source','name=string,sheetId=string'],
  'workbook.replaceLinkedWorkbook': ['source','base64=string,part=string,path=string'],
  'workbook.setCalculation': ['domain','iterate=true,iterationCount=number,iterationDelta=number','mode=auto','mode=autoNoTable','mode=manual','referenceMode=string'],
  'workbook.setConnection': ['source','background=false,connectionId=number'],
  'workbook.setPivotCache': ['source','cacheId=number,refreshOnLoad=true'],
  'workbook.setProperties': ['domain,source','codeName=string','dateSystem=1900','dateSystem=1904'],
  'workbook.setSecurity': ['source','lockStructure=false','lockStructure=true'],
  'workbook.setSheetState': ['domain','sheetId=string,state=hidden','sheetId=string,state=visible'],
  'workbook.setSmartTagRegistry': ['source','registry=object'],
  'workbook.setFinal': ['source','final=true','final=false'],
  'workbook.setThemeColors': ['source','colors=object'],
  'workbook.setView': ['domain','showSheetTabs=false,viewId=string'],
  'workbook.setWebPublishing': ['source','allowPng=true,dpi=number'],
  'workbook.upsertCustomView': ['source','activeSheet=number,guid=string,name=string'],
  'workbook.upsertDefinedName': ['source','formula=string,hidden=true,name=string','formula=string,name=string','formula=string,name=string,scopeSheetId=string'],
};

const envelope=new Set(['kind','commandVersion','requires','preconditions','revisionIdentity','argumentProfile']);
const enums=new Set(['mode','operation','paste','pasteMode','direction','type','order','action','chartType','state']);
function tag(value:unknown,key:string){
  if(value===null)return 'null';
  if(Array.isArray(value))return value.length===0?'array0':value.length===1?'array1':'arrayN';
  if(typeof value==='boolean')return String(value);
  if(typeof value==='number'){
    if(!Number.isFinite(value))return 'invalid';
    if(key==='count')return value===1?'one':'many';
  }
  if(typeof value==='string'){
    if(key==='dateSystem')return value==='1900'||value==='1904'?value:'invalid';
    if(enums.has(key)&&/^[a-zA-Z-]{1,30}$/u.test(value))return value;
    if(key==='range'||key==='reference')return value.includes(':')?'area':'cell';
  }
  if(value&&typeof value==='object'&&'kind' in value&&typeof value.kind==='string'&&/^[a-zA-Z-]{1,32}$/u.test(value.kind))
    return value.kind;
  return typeof value;
}

export function commandProfiles(kind:string){
  if(!Object.hasOwn(declarations,kind))throw new TypeError('Missing XLSX argument profiles for '+kind);
  const [routes,...profiles]=declarations[kind]!;
  return {routes:Object.freeze(routes.split(',')),profiles:Object.freeze(profiles)};
}

export function checkArgumentProfile(command:Record<string,unknown>,fail:(field:string)=>never){
  const kind=String(command.kind);
  if(!Object.hasOwn(declarations,kind))return fail('kind');
  const profile=command.argumentProfile;
  if(typeof profile!=='string'||!declarations[kind]!.slice(1).includes(profile))return fail('argumentProfile');
  const required=new Set<string>();
  if(profile!=='default')for(const pair of profile.split(',')){
    const [field,expected]=pair.split('=');
    if(!field||!Object.hasOwn(command,field)||tag(command[field],field)!==expected) return fail(field??'argumentProfile');
    required.add(field);
  }
  for(const key of Object.keys(command))if(!envelope.has(key)&&!required.has(key))return fail(key);
}

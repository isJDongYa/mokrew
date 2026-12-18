const field=(name,x)=>({operation:'addFormField',fieldType:'text',name,pageNumber:1,x,y:165,width:145,height:25});
export const value=(fieldName,value)=>({operation:'setFormFieldValue',fieldName,value});
export const approvalEdits=[field('Released',52),field('Further notes',285),value('Released','FINAL 31'),value('Further notes','review later'),
  {operation:'addShapeAnnotation',pageNumber:1,shapeType:'Square',geometry:[52,181,190,210],fillColor:[.77,.92,.84]},
  {operation:'addTextAnnotation',pageNumber:2,text:'Retain note',x:240,y:170,width:22,height:22}];

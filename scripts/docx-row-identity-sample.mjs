export const files=['docx-73-south-reach-cell-border-priorities.docx'];
export const source='00007313';
export function identitySample(collision){
  return xml=>{
    let i=0;
    return xml.replace(/<w:tr>/gu,()=>{
      const n=++i;
      const id=collision&&n===1?source:'7060000'+n;
      return '<w:tr w14:paraId="'+id+'" w14:textId="2540000'+n+'">';
    }).replace(/<w:p w14:paraId="0000731(\d)">/gu,'<w:p w14:paraId="0000731$1" w14:textId="0020731$1">');
  };
}

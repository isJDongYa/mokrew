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
// Activate the same command in full, compact and overflow ribbon states.
export async function chooseTextTool({hit,evaluate,ui,until},label){
  const ribbon='.document-ribbon:not([hidden])';
  const button=' button[aria-label='+JSON.stringify(label)+']:enabled';
  const group=await until(()=>evaluate(`(()=>{
    const node=${ui(ribbon+button)} || ${ui('.office-group-popup'+button)};
    const group=node?.closest('.office-tool-group');
    return group && {name:group.getAttribute('aria-label'),mode:group.closest('.office-group-slot')?.dataset.officeGroup};
  })()`),'tool '+label);
  if(group.mode==='compact')await hit('compact '+group.name,ribbon+' .office-group-trigger[aria-label='+JSON.stringify(group.name)+']');
  else if(group.mode==='hidden'){
    await hit('more ribbon controls',ribbon+' button[aria-label="更多功能组"]:not([hidden])');
    await hit('choose '+group.name,'[role=menuitem][aria-label='+JSON.stringify(group.name)+']');
  }
  const target=await until(async()=>{
    for(const base of ['.office-group-popup',ribbon])
      if(await evaluate(ui(base+button)+'?.offsetWidth'))return base+button;
  },'visible '+label);
  await evaluate(ui(target)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
  await hit(label,target);
}

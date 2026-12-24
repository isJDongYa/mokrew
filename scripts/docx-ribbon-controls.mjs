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
// Follow the active DOCX group's real layout. A button inside an inert group
// can still be found by querySelector but cannot be clicked on the paper.
export async function clickWordRibbon({evaluate,mouseClick,until}, selector) {
  await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const root='.document-ribbon:not([hidden]) ';
  const popup='.office-group-popup ';
  const visible=query=>evaluate('(()=>{const b=document.querySelector('+JSON.stringify(query)+');'+
    'return !!b && !!b.getClientRects().length && !b.closest("[inert]") && getComputedStyle(b).visibility==="visible"})()');
  const click=async query=>{
    await until(()=>visible(query),'visible DOCX control '+query);
    await mouseClick(query);
  };
  if(await visible(popup+selector))return click(popup+selector);
  if(await visible(root+selector))return click(root+selector);
  const group=await until(()=>evaluate('(()=>{const b=document.querySelector('+JSON.stringify(root+selector)+');'+
    'const p=b?.closest(".office-group-slot");return p&&{mode:p.dataset.officeGroup,condensed:p.hasAttribute("data-word-condensed"),name:p.querySelector(".office-group-trigger").ariaLabel}})()'),
    'ribbon group for '+selector);
  // A reflow can finish while querying the two candidates.
  if(group.mode==='inline'&&!group.condensed)return click(root+selector);
  const label='[aria-label='+JSON.stringify(group.name)+']';
  if(group.mode==='compact')await click(root+'.office-group-trigger'+label);
  else{
    await click(root+'.office-group-overflow');
    await click('[role=menuitem]'+label);
  }
  await click(popup+selector);
}

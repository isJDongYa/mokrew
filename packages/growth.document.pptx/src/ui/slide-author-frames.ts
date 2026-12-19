type Line = { start:number; end:number; paragraph:number; x:number; y:number; width:number };
export type SlideFrame = {scale:number;displayScale?:number;clipped:boolean;exhausted:boolean;lines:Line[]};

// Keep a single logical run for editing and lookup. Visual line fragments are
// not paragraph breaks and add no characters to the selection or clipboard.
export function slideFramePainter(box:HTMLElement, shape:HTMLElement, frame:SlideFrame, source:string) {
  const width=shape.style.width, height=shape.style.height;
  let current: {part:HTMLElement; line:Line}[]=[];
  let original: {parent:HTMLElement; run:HTMLElement; parts:HTMLElement[]}[]=[];
  const clear=()=>{
    for (const {parent,run,parts} of original)
      if (parent.parentNode===box && parts.every(n=>n.parentElement===parent)) parent.replaceChildren(run);
    current=[];original=[];
    delete box.dataset.slideTextOwner;
  };
  const build=()=>{
    const paragraphs=[...box.querySelectorAll<HTMLElement>(':scope > .slide-text-paragraph')];
    if (paragraphs.map(p=>p.textContent).join('\n')!==source || box.querySelector('[data-slide-font-missing]')) return false;
    let offset=0;
    const jobs:{run:HTMLElement; text:string; lines:Line[]}[]=[];
    for(const [i,p] of paragraphs.entries()){
      const lines=frame.lines.filter(l=>l.paragraph===i);
      const run=p.firstElementChild;
      if (!(run instanceof HTMLSpanElement) || p.childElementCount!==1 || run.childElementCount || !run.textContent ||
          lines[0]?.start!==offset || lines.at(-1)?.end!==offset+run.textContent.length ||
          lines.some((l,i)=>l.end<=l.start || i>0 && l.start!==lines[i-1]!.end)) return false;
      jobs.push({run,text:run.textContent,lines});
      offset+=run.textContent.length+1;
    }
    if (!jobs.length) return false;
    for (const {run,lines} of jobs) {
      const parent=run.parentElement!,parts:HTMLElement[]=[];
      original.push({parent,run,parts});
      for (const line of lines) {
        const part=run.cloneNode(false) as HTMLElement;
        if (part.dataset.slideTextOffset!==undefined) {
          part.dataset.slideTextOffset=String(line.start);
          part.dataset.slideTextLength=String(line.end-line.start);
        }
        part.dataset.slideLine=String(line.start);
        part.style.left=line.x*100+'%';
        part.style.top=line.y*100+'%';
        part.textContent=source.slice(line.start,line.end);
        parts.push(part);
        current.push({part,line});
      }
      parent.replaceChildren(...parts);
    }
    return true;
  };
  const paint=()=>{
    if (shape.style.width!==width || shape.style.height!==height) {
      if (current.length) clear();
      return false;
    }
    if (current.length && !box.contains(current[0]!.part)) clear();
    if (!current.length && !build()) return false;
    box.dataset.slideTextOwner='engine';
    box.style.setProperty('--slide-text-scale',String(frame.displayScale??frame.scale));
    // Measure only the device's baseline and advance. The engine has already
    // chosen the line ends and font size, including in small thumbnails.
    const probes=current.map(({part,line})=>{
      const marker=box.ownerDocument.createElement('span');
      marker.style.cssText='display:inline-block;width:0;height:0;vertical-align:baseline';
      part.append(marker);
      return {part,line,marker};
    });
    const extent=parseFloat(getComputedStyle(box).width);
    const metrics=probes.map(({part,marker})=>[marker.offsetTop,parseFloat(getComputedStyle(part).width)] as const);
    for (const [i,{part,marker,line}] of probes.entries()) {
      const [ascent,advance]=metrics[i]!;
      marker.remove();
      part.style.marginTop=-ascent+'px';
      if (advance>0 && extent>0) part.style.transform='scaleX('+line.width*extent/advance+')';
    }
    return true;
  };
  return {paint,clear};
}

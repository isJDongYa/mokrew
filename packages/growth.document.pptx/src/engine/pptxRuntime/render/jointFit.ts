// Scale and leading are one decision. Measure each candidate at its display
// size, retaining the exact ratio for serialization. Candidate order applies
// only to the measured profile in fitPolicy.
type Metrics = { maxWidth:number; usedHeight:number; scale:number; reduction:number };
type Candidate = readonly [scale:number, reduction:number];
const ladder: readonly Candidate[] = [
  [1,0], [1,10], [.925,0], [.925,10],
  ...Array.from({length:10},(_,i):Candidate=>[(92500-i*7500)/100000,20]),
];

export function solveJointFit<T extends Metrics>(measure:(scale:number,reduction:number)=>T,
    fits:(layout:T)=>boolean) {
  const probes:{scale:number;reduction:number;fits:boolean}[]=[];
  let layout:T | undefined;
  for (const [scale,reduction] of ladder) {
    layout=measure(scale,reduction);
    const ok=fits(layout);
    probes.push({scale,reduction,fits:ok});
    // Every preferred candidate, including same-scale alternatives, gets a
    // full reflow. No monotonicity assumption at a column or line boundary.
    if (ok) break;
  }
  return {layout:layout!,scale:layout!.scale,probes,exhausted:!probes.at(-1)!.fits};
}

// This profile snaps the measured monospaced advance to eighths of a point.
// The last line retains one quarter of the leading removed between lines.
// A growing shape reserves a slightly larger line box than its text occupies.
export function jointAdvance(width:number) {
  return Math.round(width*8)/8;
}
export function jointLineHeight(size:number, reduction:number, last=false) {
  return size*1.2*(1-reduction*(last?.75:1)/100);
}
export function jointGrowthHeight(size:number, count:number) {
  return count*Math.round(size*1.21171875*12700)/12700;
}

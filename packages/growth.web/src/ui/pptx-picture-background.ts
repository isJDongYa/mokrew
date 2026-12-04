import { button, element, input, textButton } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import { decodePictureData, encodedPicture, pictureBitmap, pictureSurface } from './pptx-picture-batch.js';
import type { Workbench } from './web.js';

type Frame = { mime: string; base64: string };
type Result = ReturnType<typeof encodedPicture>;

function findBackground(image: ImageData, tolerance: number) {
  const { width,height,data } = image;
  const bins = new Map<number,{ count:number; red:number; green:number; blue:number }>();
  const perimeter = (visit: (index: number) => void) => {
    for (let x=0; x<width; x++) { visit(x); visit((height-1)*width+x) }
    for (let y=1; y<height-1; y++) { visit(y*width); visit(y*width+width-1) }
  };
  perimeter(index => {
    const i=index*4;
    if (data[i+3]! < 12) return;
    const red=data[i]!,green=data[i+1]!,blue=data[i+2]!;
    const bin = (red>>4)<<8 | (green>>4)<<4 | (blue>>4);
    const row = bins.get(bin) ?? { count:0,red:0,green:0,blue:0 };
    row.count++; row.red+=red; row.green+=green; row.blue+=blue;
    bins.set(bin,row);
  });
  const ordered = [...bins.values()].sort((a,b) => b.count-a.count);
  const largest = ordered[0]?.count ?? 1;
  const palette = ordered.slice(0,6).filter(bin => bin.count > largest*.16)
    .map(bin => [bin.red/bin.count,bin.green/bin.count,bin.blue/bin.count] as const);
  const maximum = tolerance*tolerance*3;
  const states = new Uint8Array(width*height);
  const queue = new Uint32Array(states.length);
  let read=0,write=0,removed=0;
  function add(index: number) {
    if (states[index]) return;
    const i=index*4;
    const r=data[i]!,g=data[i+1]!,b=data[i+2]!,a=data[i+3]!;
    const similar = a<12 || palette.some(([red,green,blue]) =>
      (r-red)**2+(g-green)**2+(b-blue)**2 <= maximum);
    states[index] = similar ? 1 : 2;
    if (!similar) return;
    queue[write++] = index;
    if (a>=12) removed++;
  }
  perimeter(add);
  while (read<write) {
    const index=queue[read++]!;
    const column=index%width;
    if (column) add(index-1);
    if (column<width-1) add(index+1);
    if (index>=width) add(index-width);
    if (index+width<states.length) add(index+width);
  }
  return { mask:states,remaining:states.length-write,removed };
}

function paintMask(image: ImageData, mask: Uint8Array, boundary: boolean): void {
  const { width,data } = image;
  for (let index=0; index<mask.length; index++) {
    if (mask[index]!==1) continue;
    const i=index*4;
    if (!boundary) { data[i+3]=0; continue }
    const column=index%width;
    const edge = (column>0 && mask[index-1]!==1) || (column<width-1 && mask[index+1]!==1)
      || (index>=width && mask[index-width]!==1) || (index+width<mask.length && mask[index+width]!==1);
    if (edge) {
      data[i]=230; data[i+1]=25; data[i+2]=127; data[i+3]=255;
    } else {
      data[i] = Math.round(data[i]!*.54+224*.46);
      data[i+1] = Math.round(data[i+1]!*.54+58*.46);
      data[i+2] = Math.round(data[i+2]!*.54+151*.46);
    }
  }
}

export async function openPptxPictureBackgroundPreview(app: Workbench, asset: Frame,
  signal: AbortSignal, apply: (picture: Result) => Promise<void>,
): Promise<void> {
  const decoded = await pictureBitmap(decodePictureData(asset.base64),asset.mime);
  if (signal.aborted) { decoded.close(); return }
  const label = (zh: string,en: string) => officeLabel(app,[zh,en]);
  const dialog = element('dialog','office-picture-background');
  const title = label('预览移除图片背景','Preview picture background removal');
  dialog.setAttribute('aria-label',title);
  const finish = () => dialog.close();
  const header = element('header');
  header.append(element('strong','',title),button(app.tr('close'),finish,'x'));
  const scale = Math.min(1,720/Math.max(decoded.width,decoded.height));
  const preview = pictureSurface(Math.max(1,Math.round(decoded.width*scale)),Math.max(1,Math.round(decoded.height*scale)));
  preview.drawImage(decoded,0,0,preview.canvas.width,preview.canvas.height);
  const source = preview.getImageData(0,0,preview.canvas.width,preview.canvas.height);
  const viewport = element('div','office-picture-background-canvas');
  viewport.append(preview.canvas);
  const threshold = input('','','range');
  threshold.setAttribute('aria-label',label('背景色容差','Background color tolerance'));
  threshold.min='4'; threshold.max='85'; threshold.value='22';
  const boundary = input('','','checkbox');
  boundary.setAttribute('aria-label',label('显示移除边界','Show removal boundary'));
  boundary.checked=true;
  const controls = element('div','office-picture-background-tools');
  const toleranceLabel = element('label');
  toleranceLabel.append(label('背景色容差','Background color tolerance'),threshold);
  const boundaryLabel = element('label');
  boundaryLabel.append(boundary,label('显示移除边界','Show removal boundary'));
  controls.append(toleranceLabel,boundaryLabel);
  const status = element('span','');
  status.setAttribute('role','status');
  const confirm = textButton(label('应用到图片','Apply to picture'),() => app.act(async () => {
    confirm.disabled=true;
    try {
      const target = pictureSurface(decoded.width,decoded.height);
      target.drawImage(decoded,0,0);
      const image=target.getImageData(0,0,decoded.width,decoded.height);
      const { mask,removed,remaining } = findBackground(image,Number(threshold.value));
      if (!removed || !remaining) throw new Error(label('当前容差没有分离背景和主体','This tolerance did not separate background from subject'));
      paintMask(image,mask,false);
      target.putImageData(image,0,0);
      signal.throwIfAborted();
      await apply(encodedPicture(target));
      finish();
    } finally { confirm.disabled=false }
  }),'check');
  const redraw = () => {
    const image = new ImageData(source.data.slice(),source.width,source.height);
    const { mask,removed,remaining } = findBackground(image,Number(threshold.value));
    paintMask(image,mask,boundary.checked);
    preview.putImageData(image,0,0);
    confirm.disabled=!removed || !remaining;
    status.textContent = removed && remaining ? label('预计移除背景','Estimated background removed') + ' ' +
      Math.round(removed/mask.length*100) + '%' : label('调整容差以分离主体','Adjust the tolerance to isolate the subject');
  };
  let pending=0;
  const queue = () => {
    cancelAnimationFrame(pending);
    pending=requestAnimationFrame(redraw);
  };
  threshold.addEventListener('input',queue);
  boundary.addEventListener('change',queue);
  signal.addEventListener('abort',finish,{once:true});
  dialog.addEventListener('close',() => {
    signal.removeEventListener('abort',finish);
    cancelAnimationFrame(pending);
    decoded.close();
    dialog.remove();
  },{ once:true });
  const footer = element('footer');
  footer.append(status,confirm);
  dialog.append(header,controls,viewport,footer);
  document.body.append(dialog);
  dialog.showModal();
  redraw();
}

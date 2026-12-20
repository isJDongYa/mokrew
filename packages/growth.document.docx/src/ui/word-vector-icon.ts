import type { WordWorkbench } from './word-workbench.js';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { maxSvgBytes, staticSvgSource, staticSvgElement, staticSvgAttribute } from '@mokrew/docx-shared/static-svg';
import { rasterizeOfficeSvg } from '@mokrew/document/ui/office-svg-file';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

const library: Array<[string, Caption]> = [
  ['circle-check', ['勾选', 'Checked']], ['triangle-alert', ['警告', 'Warning']],
  ['map-pin', ['位置', 'Location']], ['calendar-days', ['日历', 'Calendar']],
  ['shield-check', ['安全', 'Safety']], ['camera', ['相机', 'Camera']],
  ['gauge', ['仪表', 'Gauge']], ['file-text', ['文档', 'Document']],
];
const pickFile: Caption = ['从 SVG 文件插入', 'Insert from SVG file'];

// Validate before Image.decode or preview creation. Never add parsed nodes to the live document.
export async function rasterizeWordSvg(view:WordWorkbench,base64:string) {
  const error=()=>new Error(view.tools.label(['仅可使用不含外部引用或脚本的静态 SVG。','Choose a static SVG with only local references.']));
  if (base64.length>Math.ceil(maxSvgBytes/3)*4)
    throw new Error(view.tools.label(['矢量图标不能超过 2 MiB','SVG icons must be at most 2 MiB']));
  const bytes=decodeBase64(base64);
  const source=new TextDecoder('utf-8',{fatal:true}).decode(bytes);
  if (bytes.length>maxSvgBytes || !staticSvgSource(source)) throw error();
  const root=new DOMParser().parseFromString(source,'image/svg+xml').documentElement;
  let count=0;
  function validate(node:Element,depth:number):void {
    if (depth>64 || ++count>8000 || !staticSvgElement(node.namespaceURI,node.localName)) throw error();
    for(const attr of node.attributes)
      if (!staticSvgAttribute(attr.namespaceURI,attr.localName,attr.value)) throw error();
    for(const child of node.children) validate(child,depth+1);
  }
  if (root.localName!=='svg') throw error();
  validate(root,1);
  return rasterizeOfficeSvg(base64);
}

export function wordVectorIconTool(view: WordWorkbench, target: Fields, editable: boolean): HTMLButtonElement {
  const tools = view.tools;
  const insert = async (fileName: string, alt: string, svgBase64: string, limit: number) => {
    const { width, height, pngBase64 } = await rasterizeWordSvg(view,svgBase64);
    const scale = limit / Math.max(width, height);
    await tools.dispatch({ kind: 'word.insertImage', ...target, fileName, alt, svgBase64, mimeType: 'image/png',
      base64: pngBase64, width: width * scale, height: height * scale });
  };
  return tools.action(['矢量图标', 'Vector icon'], 'shapes', anchor => {
    tools.app.popups.menu(anchor.getBoundingClientRect(), [
      ...library.map(([name, caption]) => ({
        label: tools.label(caption), icon: name, run: () => tools.app.act(async () => {
          const answer = await fetch('/vendor/icons/' + name + '.svg');
          if (!answer.ok) throw new Error(tools.label(['图标不可用', 'The icon is unavailable']));
          const bytes = new Uint8Array(await answer.arrayBuffer());
          const svgBase64 = btoa(String.fromCharCode(...bytes));
          await insert(name + '.svg', tools.label(caption), svgBase64, 42);
        }),
      })),
      { label: tools.label(pickFile), icon: 'file-image', separated: true,
        run: () => view.file(pickFile, anchor, ['svg'], data => insert(data.name, data.name, data.base64, 96)) },
    ]);
  }, { disabled: !editable });
}

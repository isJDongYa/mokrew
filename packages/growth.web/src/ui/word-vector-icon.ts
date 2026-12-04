import { rasterizeOfficeSvg } from './office-svg-file.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

const library: Array<[string, Caption]> = [
  ['circle-check', ['勾选', 'Checked']], ['triangle-alert', ['警告', 'Warning']],
  ['map-pin', ['位置', 'Location']], ['calendar-days', ['日历', 'Calendar']],
  ['shield-check', ['安全', 'Safety']], ['camera', ['相机', 'Camera']],
  ['gauge', ['仪表', 'Gauge']], ['file-text', ['文档', 'Document']],
];
const pickFile: Caption = ['从 SVG 文件插入', 'Insert from SVG file'];

export function wordVectorIconTool(view: OfficeView, target: Fields, editable: boolean): HTMLButtonElement {
  const tools = view.tools;
  const insert = async (fileName: string, alt: string, svgBase64: string, limit: number) => {
    if (svgBase64.length > Math.ceil(2 * 1024 * 1024 / 3) * 4) {
      throw new Error(tools.label(['矢量图标不能超过 2 MiB', 'SVG icons must be at most 2 MiB']));
    }
    const { width, height, pngBase64 } = await rasterizeOfficeSvg(svgBase64);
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

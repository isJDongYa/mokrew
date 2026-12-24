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
import type { SlideCommand } from './slide-command.js';
import { itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';

export function slideDesignMenu(view: OfficeView<SlideCommand>, presentation: Fields, slide?: Fields) {
  const { tools } = view;
  const masters = records(presentation.masters);
  const slides = records(presentation.slides);
  const layouts = records(presentation.layouts);
  const active = object(slide?.master).partPath;
  const part = stringValue(active);
  const master = masters.find(item => item.partPath === active);
  const initial = object(master?.theme);
  const fonts = object(initial.fonts);
  const label = tools.label.bind(tools);
  const masterName = (target: Fields, i: number) => stringValue(target.name)
    || stringValue(object(target.theme).name) || label(['母版 ', 'Master ']) + (i + 1);
  const scope = (anchor: DOMRect, template?: Fields) => {
    const reset = !template;
    tools.app.form(anchor, [
      { id: 'range', label: label(['应用范围', 'Apply to']), value: 'page', options: [
        { value: 'page', label: label(['当前幻灯片', 'Current slide']) },
        { value: 'same', label: label(['使用当前母版的页面', 'Slides using this master']) },
        { value: 'all', label: label(['整份文稿', 'All slides']) },
      ] },
    ], async values => {
      const commands: SlideCommand[] = [];
      for (const item of slides) {
        if (values.range === 'page' && item.id !== slide?.id) continue;
        if (values.range === 'same' && object(item.master).partPath !== active) continue;
        const slideId = stringValue(item.id);
        if (reset) {
          if (item.backgroundOrigin === 'slide') commands.push({ kind: 'presentation.setSlideBackground', slideId, background: null });
          if (item.showMasterShapes === false) commands.push({ kind: 'presentation.setSlideMasterShapes', slideId, showMasterShapes: true });
          continue;
        }
        if (object(item.master).partPath === template.partPath) continue;
        const previous = layouts.find(l => l.partPath === object(item.layout).partPath);
        const options = layouts.filter(l => object(l.master).partPath === template.partPath);
        const destination = options.find(l => previous?.name && l.name === previous.name && l.type === previous.type)
          ?? options.find(l => l.type === previous?.type) ?? options.find(l => l.type === 'blank') ?? options[0];
        if (destination) commands.push({ kind: 'presentation.setSlideLayout', slideId, layoutPartPath: stringValue(destination.partPath) });
      }
      if (commands.length) await tools.dispatch(commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands });
    }, label(['应用', 'Apply']), undefined, {
      label: reset ? label(['重置为版式背景并显示母版图形', 'Restore layout background and master graphics'])
        : label(['应用本文模板', 'Apply document template']) + ' · ' + masterName(template, masters.indexOf(template)),
    });
  };
  const control = tools.action(['母版', 'Master'], 'layers', anchor => {
    const point = anchor.getBoundingClientRect();
    tools.app.popups.menu(anchor, [
      { label: label(['导入模板', 'Import template']), icon: 'folder-open',
        run: () => view.file(['导入母版和版式（不插入页面）', 'Import masters and layouts without slides'],
          anchor, ['potx', 'pptx'], file => tools.dispatch({
            kind: 'presentation.importSlides', theme: 'source', mastersOnly: true, dataBase64: file.base64,
          })) },
      { label: label(['本文模板', 'Document templates']), disabled: !masters.length || !slide?.id, run() {},
        children: masters.map((target, index) => {
          const count = slides.filter(s => object(s.master).partPath === target.partPath).length;
          return { label: masterName(target, index), checked: active === target.partPath, checkedRole: 'menuitemradio' as const,
            shortcut: label([count + ' 页', count + ' slides']), disabled: !layouts.some(l => object(l.master).partPath === target.partPath),
            run: () => scope(point, target) };
        }) },
      { label: label(['重置', 'Reset']), icon: 'rotate-ccw', disabled: !slide?.id, run: () => scope(point) },
      { label: label(['自定义母版字体', 'Customize master fonts']), icon: 'type', disabled: !part || !initial.partPath,
        run: () => tools.app.form(point, [
          { id: 'name', label: label(['方案名称', 'Scheme name']), value: stringValue(initial.fontSchemeName || initial.name) },
          { id: 'majorLatin', label: label(['标题西文字体', 'Heading Latin font']), value: stringValue(fonts.majorLatin) },
          { id: 'minorLatin', label: label(['正文西文字体', 'Body Latin font']), value: stringValue(fonts.minorLatin) },
          { id: 'majorEastAsian', label: label(['标题东亚文字体', 'Heading East Asian font']), value: stringValue(fonts.majorEastAsian) },
          { id: 'minorEastAsian', label: label(['正文东亚文字体', 'Body East Asian font']), value: stringValue(fonts.minorEastAsian) },
        ], ({name, ...values}) => tools.dispatch({kind: 'presentation.setSlideMasterFonts', masterPartPath: part, name: name ?? '', fonts: values}),
        label(['应用','Apply']), undefined, { label: label(['自定义母版字体','Customize master fonts']) }) },
    ]);
  });
  control.setAttribute('aria-haspopup', 'menu');
  return control;
}

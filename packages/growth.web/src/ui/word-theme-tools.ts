import { object, solidColor, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeField, OfficeTools } from './office-ribbon.js';

const colorRoles: readonly (readonly [string, Caption])[] = [
  ['dk1',['深色 1','Dark 1']], ['lt1',['浅色 1','Light 1']], ['dk2',['深色 2','Dark 2']], ['lt2',['浅色 2','Light 2']],
  ['accent1',['强调色 1','Accent 1']], ['accent2',['强调色 2','Accent 2']], ['accent3',['强调色 3','Accent 3']],
  ['accent4',['强调色 4','Accent 4']], ['accent5',['强调色 5','Accent 5']], ['accent6',['强调色 6','Accent 6']],
  ['hlink',['超链接','Hyperlink']], ['folHlink',['已访问链接','Followed hyperlink']],
];
const fontRoles = [
  {key:'latin', id:'latin', model:'latin', major:['标题西文字体','Heading Latin font'], minor:['正文西文字体','Body Latin font']},
  {key:'ea', id:'eastAsia', model:'eastAsia', major:['标题东亚字体','Heading East Asian font'], minor:['正文东亚字体','Body East Asian font']},
  {key:'cs', id:'bidi', model:'complexScript', major:['标题复杂文字字体','Heading complex-script font'], minor:['正文复杂文字字体','Body complex-script font']},
] as const;
const schemes = ['major','minor'] as const;

export function wordThemeTools(tools: OfficeTools, source: Fields, editable: boolean): HTMLElement[] {
  const model = object(source.themePalette);
  const palette = object(model.palette);
  const colorName = stringValue(model.colorName) || 'mokrew';
  const fontName = stringValue(model.fontName) || 'mokrew';
  const fonts = object(source.themeFonts);
  const colors = colorRoles.map(([id, label]) => ({id,label,type:'color',value:solidColor(palette[id]) || '#000000'}));
  const availableFonts: OfficeField[] = schemes.flatMap(group => fontRoles.map(role => ({
    id:group + '-' + role.id, label:role[group], value:stringValue(object(fonts[group])[role.model]),
  })));
  return [
    tools.form(['主题颜色','Theme colors'],'palette',[
      {id:'scheme',label:['颜色方案名称','Color scheme name'],value:colorName},
      ...colors,
    ],editable ? values => ({
      kind:'word.setDocumentTheme',
      ...(values.scheme !== colorName ? {colorName:values.scheme} : {}),
      colors:Object.fromEntries(colors.filter(color => values[color.id]?.toUpperCase() !== color.value.toUpperCase())
        .map(({id})=>[id,values[id]])),
    }) : undefined),
    tools.form(['主题字体','Theme fonts'],'type',[
      {id:'scheme',label:['字体方案名称','Font scheme name'],value:fontName},
      ...availableFonts,
    ],editable ? values => ({
      kind:'word.setDocumentTheme', ...(values.scheme !== fontName ? {fontName:values.scheme} : {}),
      fonts:Object.fromEntries(schemes.flatMap(group => {
        const changes=fontRoles.flatMap(role => {
          const input=values[group+'-'+role.id]?.trim() ?? '';
          return input === stringValue(object(fonts[group])[role.model]) ? [] : [[role.key,input]];
        });
        return changes.length ? [[group,Object.fromEntries(changes)]] : [];
      })),
    }) : undefined),
  ];
}

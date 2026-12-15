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
  const presets=[
    {name:['海港','Harbor'],accents:['14637D','D57630','537857','73578F','2F90AF','B64855'],heading:'Cambria',body:'Calibri',east:'宋体'},
    {name:['山林','Forest'],accents:['266847','B87C22','415B72','6C8D4A','9C4B60','82739B'],heading:'Georgia',body:'Arial',east:'微软雅黑'},
    {name:['墨蓝','Ink blue'],accents:['28427C','4C8CC3','73529C','36867F','AB6845','C24560'],heading:'Arial',body:'Times New Roman',east:'宋体'},
  ] as const;
  const themeMenu=tools.menu(['文档主题','Document theme'],'palette',editable?presets.map(preset=>{
    const colors={dk1:'000000',lt1:'FFFFFF',dk2:'263244',lt2:'E9EDF1',hlink:preset.accents[0],folHlink:preset.accents[3],
      ...Object.fromEntries(preset.accents.map((color,i)=>['accent'+(i+1),color]))};
    return {
      ...tools.item(preset.name,{kind:'word.setDocumentTheme',colorName:preset.name[1],fontName:preset.name[1],colors,
        fonts:{major:{latin:preset.heading,ea:preset.east},minor:{latin:preset.body,ea:preset.east}}}),
      shortcut:preset.heading+' / '+preset.body,
      checked:colorName===preset.name[1] && fontName===preset.name[1] &&
        Object.entries(colors).every(([slot,color])=>stringValue(palette[slot]).toUpperCase()===color),
      sample:()=>{
        const chip=document.createElement('span');
        chip.style.display='inline-flex';
        for (const color of preset.accents) {
          const swatch=document.createElement('span');
          Object.assign(swatch.style,{width:'9px',height:'18px',backgroundColor:'#'+color});
          chip.append(swatch);
        }
        return chip;
      },
    };
  }):[]);
  return [
    themeMenu,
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

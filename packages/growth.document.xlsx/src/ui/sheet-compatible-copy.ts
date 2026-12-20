import { button, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { downloadSheetCopy } from './sheet-copy-download.js';

type Read = (request:Fields) => Promise<Fields>;
const view = 'sheet-compatible-copy';

export function sheetCompatibleCopy(tools:OfficeTools, read:Read):MenuAction {
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const label=t('另存为兼容副本','Save a compatible copy');
  return {label,run:()=>{
    const dialog=element('dialog','sheet-settings sheet-local-dialog');
    dialog.setAttribute('aria-label',label);
    dialog.style.inlineSize='min(480px,94vw)';
    const body=element('div','sheet-local-body');
    const info=element('div'), examples=element('div','muted'), status=element('div','muted');
    status.setAttribute('role','status');
    examples.style.overflowWrap='anywhere';
    const allow=element('input');
    allow.type='checkbox';
    const confirm=element('label');
    confirm.append(allow,document.createTextNode(t('仅在副本中应用上述转换','Apply these changes to the copy only')));
    let version=0,plan:Fields|undefined;
    const save=button(t('保存副本','Save copy'),()=>{
      if(!plan || save.disabled)return;
      const current=++version;
      const {expected,images,formulas}=plan;
      save.disabled=true;
      refresh.disabled=true;
      allow.disabled=true;
      status.textContent=t('正在核对并生成副本…','Checking and creating the copy…');
      void read({view,expected,export:true,acceptCellImageConversion:!!images && allow.checked,
        acceptSheetDataProjection:!!plan.worksheetData && allow.checked,
        acceptFormulaTextChange:!!formulas && allow.checked}).then(output=>{
        if(!dialog.open||current!==version)return;
        if(!output.base64)throw new Error(t('未能生成副本','Could not create the copy'));
        downloadSheetCopy(String(output.filename),String(output.base64));
        dialog.close();
      }).catch(e=>{
        if(current!==version)return;
        status.textContent=String(e);
        refresh.disabled=false;
        plan=undefined;
      });
    },undefined,'primary-button');
    const enable=()=>{save.disabled=!plan||(!confirm.hidden&&!allow.checked)};
    allow.onchange=enable;
    const preview=()=>{
      const current=++version;
      plan=undefined;
      allow.checked=false;
      allow.disabled=false;
      confirm.hidden=true;
      enable();
      info.textContent=examples.textContent='';
      status.textContent=t('正在检查当前工作簿…','Checking the current workbook…');
      void read({view,inspect:true}).then(result=>{
        if(!dialog.open||current!==version)return;
        const images=Number(result.images), formulas=Number(result.formulas);
        const loss=result.threadLoss as {threads:number;messages:number;authors:number}|undefined;
        const pivots=result.pivotLoss as {reports:number;slicers:number;charts:number}|undefined;
        const grid=result.worksheetData as {sheets:number;cells:number;unsafe:number;protectedSheets:number}|undefined;
        const changes=images+formulas+(grid?.sheets??0);
        const summary=[];
        if(grid)summary.push(grid.unsafe?t('存在无法安全展开的工作表数据分支。','Worksheet data cannot be expanded safely.'):
          t('目标软件可能忽略 '+grid.sheets+' 张工作表中的 '+grid.cells+' 个单元格。副本将直接写入当前有效数据，原件保留所有分支。',
            'The target application may skip '+grid.cells+' cells in '+grid.sheets+' worksheets. The copy will use the active data. The original retains all branches.'));
        if(grid?.protectedSheets)summary.push(t('目标软件再次保存时可能改写保护区域名称并移除访问权限信息。请保留原件并复核权限。',
          'Saving again in the target application may rename protected ranges and remove access information. Keep the original and check permissions.'));
        if(pivots){
          summary.push(t(`目标软件保存时可能丢失时间线和透视缓存。关联 ${pivots.reports} 张透视表。`,
            `Saving in the target application may lose timelines and pivot caches. Linked PivotTables: ${pivots.reports}.`));
          if(pivots.slicers||pivots.charts)summary.push(t(`请同时核对 ${pivots.slicers} 个切片器和 ${pivots.charts} 张透视图。`,
            `Also check ${pivots.slicers} slicers and ${pivots.charts} PivotCharts.`));
        }
        if(loss)summary.push(t(`目标软件保存时可能丢失 ${loss.threads} 组批注对话，共 ${loss.messages} 条消息，涉及 ${loss.authors} 位作者。`,
          `Saving in the target application may lose ${loss.threads} comment threads with ${loss.messages} messages from ${loss.authors} authors.`));
        if(images)summary.push(t(`${images} 张单元格图片将转为 DISPIMG 公式。`,`${images} in-cell images will use DISPIMG formulas.`));
        if(formulas)summary.push(t(`将改写 ${formulas} 个公式。`,`${formulas} formulas will be rewritten.`));
        info.textContent=summary.join(' ') || t('无需改写公式或图片。','No formula or image changes are proposed.');
        const places=Array.isArray(result.examples)?result.examples.slice():[];
        if(Array.isArray(result.worksheetOrigins)){
          for(const grid of result.worksheetOrigins.slice(0,6)){
            for(const origin of grid.origins){
              if(!origin.cells.length&&!origin.incomplete)continue;
              const kind=origin.branch==='fallback'?t('回退分支','Fallback'):
                origin.active?t('当前分支','Active branch'):t('其他分支','Other branch');
              places.push(kind+' '+grid.name+'!'+origin.cells.join(', ')+(origin.incomplete?' …':''));
            }
          }
        }
        examples.textContent=places.join(' · ');
        const blocked=!!result.incomplete||Number(result.blocked)>0;
        status.textContent=pivots?t('无法安全生成兼容副本。请正常保存并保留原件。',
          'A compatible copy would be unsafe. Save normally and keep the original workbook.'):loss?t('普通备注无法保留回复关系。已停用兼容副本，请正常保存并保留原件。',
          'Notes cannot preserve replies. Export is disabled. Save normally and keep the original workbook.'):blocked?t('检查不完整或有无法安全转换的内容。请保留原件。','Incomplete checks or unsafe changes. Keep the original workbook.'):
          Number(result.total)>changes?t('还有无法自动处理的兼容性提示。请在目标软件中复核生成的副本。','Some compatibility warnings remain. Review the copy in the target application.'):'';
        if(!blocked){
          plan=result;
          confirm.hidden=changes===0;
          enable();
        }
      }).catch(e=>{if(current===version)status.textContent=String(e)});
    };
    const refresh=button(t('重新检查','Check again'),preview);
    const footer=element('div','sheet-settings-actions');
    footer.append(button(t('取消','Cancel'),()=>dialog.close()),refresh,save);
    body.append(element('div','muted',t('使用当前内容生成本机副本，原文件及编辑记录保持不变。',
      'Create a local copy of the current workbook. The original file and edit history stay unchanged.')),
      info,examples,confirm,status);
    dialog.append(element('h3','',label),body,footer);
    dialog.onclose=()=>{version++;dialog.remove()};
    document.body.append(dialog);
    dialog.showModal();
    preview();
  }};
}

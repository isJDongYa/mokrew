import { element } from './dom.js';
import { stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

export function pdfFlattenControl(view: OfficeView, targets: Fields[], kind: 'fields' | 'annotations', pageNumber: number) {
  const { tools } = view;
  const fields = kind === 'fields';
  const title = tools.label(fields ? ['展平字段', 'Flatten fields'] : ['展平批注', 'Flatten annotations']);
  return tools.action([title, title], 'layers', anchor => {
    const panel = element('div', 'menu form-popover');
    const form = element('form');
    const choices = element('fieldset');
    choices.append(element('legend', '', title));
    const inputs = targets.map((target, index) => {
      const caption = stringValue(fields ? target.name : target.contents ?? target.title ?? target.subtype) || String(index + 1);
      const label = element('label', 'office-flatten-option');
      const input = element('input');
      input.type = 'checkbox';
      input.value = stringValue(target.id);
      label.append(input, element('span', '', caption));
      choices.append(label);
      return input;
    });
    const submit = element('button', 'primary-button', tools.label(['展平', 'Flatten']));
    submit.type = 'submit';
    submit.disabled = true;
    form.append(choices, submit);
    form.addEventListener('change', () => { submit.disabled = !inputs.some(input => input.checked) });
    form.addEventListener('submit', event => {
      event.preventDefault();
      const picked = inputs.filter(input => input.checked).map(input => input.value);
      if (!picked.length || submit.disabled) return;
      submit.disabled = true;
      tools.app.act(async () => {
        try {
          await tools.dispatch(fields ? { operation: 'flattenFields', fieldIds: picked }
            : { operation: 'flattenAnnotations', pageNumber, annotationIds: picked });
          if (panel.isConnected) tools.app.popups.close();
        } finally { submit.disabled = false }
      });
    });
    panel.append(form);
    tools.app.popups.open(anchor, panel);
  }, { disabled: targets.length === 0 });
}

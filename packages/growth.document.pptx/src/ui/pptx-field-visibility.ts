// Each dialog field wraps its control and caption in one label.
export function setFieldsHidden(hidden: boolean, ...controls: HTMLElement[]): void {
  for (const control of controls) {
    if (control.parentElement) control.parentElement.hidden = hidden;
  }
}

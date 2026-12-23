import { contextWindowLimits } from '@mokrew/contracts/context-window';

export function contextWindowOptions(modelDefaultLabel: string): HTMLOptionElement[] {
  return Object.keys(contextWindowLimits).map(id => new Option(id === 'model-default' ? modelDefaultLabel : id, id));
}

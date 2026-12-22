import { invoke, output } from './panels.js';
import { openPathPicker, type PathPickerOptions } from './path-picker.js';
import type { Workbench } from './web.js';

// The picker and the active connection belong to this workbench window.
export function documentFiles(app: Workbench) {
  return {
    pick: (options: PathPickerOptions) => openPathPicker(app, options),
    async create(options: { path: string; pptxInitialSlides?: number }, workspace?: string) {
      const result = await invoke(app, 'document_create', options, workspace);
      return output<{ path: string }>(result).path;
    },
  };
}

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
import { input } from '@mokrew/workbench/ui/elements';

export type WordEquationAddress = { paragraphId: string; ordinal: number };
type EquationDraft = { address: WordEquationAddress; original: string; value: string };
type EquationCommand = {
  kind: 'word.writeMathLinear'; paragraphId: string; ordinal: number; expected: string; text: string;
};
const keyOf = ({ paragraphId, ordinal }: WordEquationAddress) => paragraphId + ':' + ordinal;

export function wordEquationModes(label: string) {
  const drafts = new Map<string, EquationDraft>();
  const draftOf = (address: WordEquationAddress) => drafts.get(keyOf(address));
  const command = (draft: EquationDraft): EquationCommand => ({
    kind: 'word.writeMathLinear', ...draft.address, expected: draft.original, text: draft.value,
  });
  return {
    get changed() { return [...drafts.values()].some(draft=>draft.value!==draft.original) },
    discard: (address: WordEquationAddress) => drafts.delete(keyOf(address)),
    linear: (address: WordEquationAddress) => drafts.has(keyOf(address)),
    showLinear(address: WordEquationAddress, original: string): void {
      if (!draftOf(address)) drafts.set(keyOf(address), { address, original, value: original });
    },
    edit(address: WordEquationAddress): HTMLInputElement | undefined {
      const draft = draftOf(address);
      if (!draft) return undefined;
      const field = input(label, draft.value);
      const resize = () => { field.size = Math.min(60, Math.max(5, [...field.value].length + 2)) };
      field.className = 'word-equation-linear';
      field.spellcheck = false;
      field.autocomplete = 'off';
      field.addEventListener('input', () => {
        draft.value = field.value;
        field.removeAttribute('aria-invalid');
        resize();
      });
      resize();
      return field;
    },
    async showProfessional(address: WordEquationAddress, apply: (data: EquationCommand) => Promise<void>): Promise<boolean> {
      const key = keyOf(address);
      const draft = drafts.get(key);
      if (!draft) return false;
      drafts.delete(key);
      if (draft.value === draft.original) return false;
      try { await apply(command(draft)) }
      catch (error) { drafts.set(key, draft); throw error }
      return true;
    },
    async commitAll(apply: (commands: EquationCommand[]) => Promise<void>): Promise<void> {
      const changed = [...drafts.values()].filter(draft => draft.value !== draft.original);
      if (!changed.length) return;
      for (const draft of changed) drafts.delete(keyOf(draft.address));
      try { await apply(changed.map(command)) }
      catch (error) { for (const draft of changed) drafts.set(keyOf(draft.address), draft); throw error }
    },
  };
}

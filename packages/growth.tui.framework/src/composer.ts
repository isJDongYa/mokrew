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
import { TextareaModel } from './textarea.js';

export interface ComposerSuggestion {
  id: string;
  label: string;
  value: string;
  detail?: string;
}

export interface ComposerTrigger {
  symbol: '@' | '@@' | '#' | '/' | '^';
  query: string;
  start: number;
  end: number;
}

export class ComposerState extends TextareaModel {
  private suggestions: ComposerSuggestion[] = [];
  private suggestionIndex = 0;

  setSuggestions(suggestions: ComposerSuggestion[]): void {
    this.suggestions = suggestions.map((suggestion) => ({ ...suggestion }));
    this.suggestionIndex = 0;
  }

  selectedSuggestion(): ComposerSuggestion | null {
    const suggestion = this.suggestions[this.suggestionIndex];
    return suggestion ? { ...suggestion } : null;
  }

  selectNextSuggestion(): ComposerSuggestion | null {
    if (this.suggestions.length === 0) return null;
    this.suggestionIndex = (this.suggestionIndex + 1) % this.suggestions.length;
    return this.selectedSuggestion();
  }

  selectPreviousSuggestion(): ComposerSuggestion | null {
    if (this.suggestions.length === 0) return null;
    this.suggestionIndex = (this.suggestionIndex - 1 + this.suggestions.length) % this.suggestions.length;
    return this.selectedSuggestion();
  }

  currentTrigger(): ComposerTrigger | null {
    return findComposerTrigger(this.value, this.cursor);
  }

  acceptSuggestion(): boolean {
    const trigger = this.currentTrigger();
    const suggestion = this.selectedSuggestion();
    if (!trigger || !suggestion) return false;

    this.value = `${this.value.slice(0, trigger.start)}${suggestion.value}${this.value.slice(trigger.end)}`;
    this.cursor = trigger.start + suggestion.value.length;
    this.suggestions = [];
    this.suggestionIndex = 0;
    return true;
  }
}

export function findComposerTrigger(value: string, cursor = value.length): ComposerTrigger | null {
  const prefix = value.slice(0, cursor);
  const match = /(^|\s)(@@|@|#|\/|\^)([^\s]*)$/.exec(prefix);
  if (!match) return null;
  const symbol = match[2];
  if (symbol !== '@' && symbol !== '@@' && symbol !== '#' && symbol !== '/' && symbol !== '^') return null;
  const query = match[3] ?? '';
  const start = prefix.length - symbol.length - query.length;
  return {
    symbol,
    query,
    start,
    end: cursor,
  };
}

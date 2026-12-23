// The title of a new table of contents is in the language of the host.

import { expect, spyOn, test } from 'bun:test';
import { createDocxEditorHostConfigState } from '../docx-editor-host-config.ts';
import { DEFAULT_TOC_TITLE, TOC_TITLE_LABELS } from '../toc-title-labels.ts';

const titleIn = (locale: string) => createDocxEditorHostConfigState({ locale }).tocLabels().title;

test('a catalogue with the name of the language or its region is found without asking for kin', () => {
  const maximize = spyOn(Intl.Locale.prototype, 'maximize');
  try {
    const [named] = Object.keys(TOC_TITLE_LABELS).filter((name) => /^[a-z]{2}$/.test(name));
    expect(titleIn(named!)).toBe(TOC_TITLE_LABELS[named!]!);
    expect(titleIn(`${named}-US`)).toBe(TOC_TITLE_LABELS[named!]!);
    // No catalogue has this language.
    expect(titleIn('is-IS')).toBe(DEFAULT_TOC_TITLE);
    expect(maximize).not.toHaveBeenCalled();
  } finally {
    maximize.mockRestore();
  }
});

test('a language that only a region names gets that catalogue, and another script does not', () => {
  expect(titleIn('pt')).toBe(TOC_TITLE_LABELS['pt-BR']!);
  expect(titleIn('zh-Hant-TW')).toBe(TOC_TITLE_LABELS.en ?? DEFAULT_TOC_TITLE);
});

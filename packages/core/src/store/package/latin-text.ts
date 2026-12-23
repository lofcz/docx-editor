// Whether a text can hold a character of another script.
//
// Line breaking, spacing, text direction and shaping each have rules for characters of some
// scripts, and ask each text whether it holds one. Those characters stand behind the Latin
// blocks: the combining marks, the right-to-left, the complex and the East Asian scripts. So
// one scan answers all of them for most text.

/** Up to the end of Latin Extended-B. */
const LATIN = /^[\u0000-\u024f]*$/;

// The rules ask about the same text one after another.
let latest = '';
let latestIsLatin = true;

/** Whether all characters stand in the Latin blocks, with the digits and signs in them. */
export function isLatinText(text: string): boolean {
  if (text === latest) return latestIsLatin;
  latest = text;
  latestIsLatin = LATIN.test(text);
  return latestIsLatin;
}

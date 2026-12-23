// Random documents where words have a phonetic guide (`w:ruby`, ECMA-376 Part 1, 17.3.3.25).

import { randomFrom } from './toy-story.ts';

const ALIGNS = ['center', 'left', 'right', 'distributeLetter', 'distributeSpace'] as const;
const run = (text: string, properties = ''): string =>
  text && `<w:r>${properties}<w:t xml:space="preserve">${text}</w:t></w:r>`;

/** `body` with a guide of its own over some of its words. Some are wider than their word. */
export function withGuides(body: string, seed: number): string {
  const random = randomFrom(seed * 17);
  let count = 0;
  const guided = (word: string): string => {
    const guide = `g${(count += 1)}${'x'.repeat(random(3) * 5)}`;
    return (
      `<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="${ALIGNS[random(ALIGNS.length)]}"/><w:hps w:val="10"/>` +
      `<w:hpsRaise w:val="${8 + random(3) * 8}"/><w:hpsBaseText w:val="20"/></w:rubyPr>` +
      `<w:rt>${run(guide, '<w:rPr><w:sz w:val="10"/></w:rPr>')}</w:rt><w:rubyBase>${run(word)}</w:rubyBase></w:ruby></w:r>`
    );
  };
  return body.replace(
    /<w:r><w:t xml:space="preserve">([^<]*)<\/w:t><\/w:r>/g,
    (_, text: string) => {
      let [out, plain] = ['', ''];
      for (const part of text.split(/( )/))
        if (part.trim() && random(5) === 0) {
          out += run(plain) + guided(part);
          plain = '';
        } else plain += part;
      return out + run(plain);
    }
  );
}

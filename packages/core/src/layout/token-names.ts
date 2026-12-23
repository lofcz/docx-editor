// Short names for the long texts in cache keys.
//
// The key of a paragraph's lines holds the text of its properties, of its drawings and links, and
// the name of the measurer. Written out, a key is several thousand characters. A name stands for
// one text and is never given again, so two keys are equal only when their texts are.

/** Texts, and characters in them, that a table keeps before it lets the ones go nobody asked for. */
const MOST_TEXTS = 8_192;
const MOST_CHARACTERS = 4 * 1024 * 1024;

export class TokenNames {
  private recent = new Map<string, string>();
  private earlier: ReadonlyMap<string, string> = new Map();
  private characters = 0;
  private count = 0;

  /** The name of `text`. A text that was let go gets a new one: its lines are broken once more. */
  of(text: string): string {
    if (text.length === 0) return '';
    const known = this.recent.get(text);
    if (known !== undefined) return known;
    const name = this.earlier.get(text) ?? (this.count += 1).toString(36);
    this.recent.set(text, name);
    this.characters += text.length;
    if (this.recent.size > MOST_TEXTS || this.characters > MOST_CHARACTERS) {
      this.earlier = this.recent;
      this.recent = new Map();
      this.characters = 0;
    }
    return name;
  }
}

/** The names in the keys of all layout caches of this process. */
export const layoutTokenNames = new TokenNames();

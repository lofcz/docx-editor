// Pages that a test expects, stored beside it in `stored/`.
//
// They were compared page by page with the layout engine before this one. A document whose pages
// differ from it on purpose is stored with the reason. `STORE_PAGES=1 bun test <file>` writes the
// pages that the flow makes now: only for a change that is meant, and read the difference first.

import { afterAll, expect } from 'bun:test';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { gunzipSync, gzipSync, strFromU8, strToU8 } from 'fflate';

interface Stored {
  readonly pages: unknown;
  /** Why the pages are not those of the engine before. */
  readonly differs?: string;
}

const places = (_key: string, value: unknown): unknown =>
  typeof value === 'number' ? Math.round(value * 100) / 100 : value;
const plain = (value: unknown): unknown => JSON.parse(JSON.stringify(value, places));

export interface StoredPages {
  /** The pages of one document. Numbers count to two places. */
  expect(name: string | number, pages: unknown, differs?: string): void;
}

/** `file` is a path without its ending, from `import.meta.dir` of the test. */
export function storedPages(directory: string, file: string): StoredPages {
  const path = join(directory, 'stored', `${file}.json.gz`);
  const writes = process.env['STORE_PAGES'] === '1';
  const stored: Record<string, Stored> = writes
    ? {}
    : (JSON.parse(strFromU8(gunzipSync(readFileSync(path)))) as Record<string, Stored>);
  if (writes)
    afterAll(() => {
      mkdirSync(dirname(path), { recursive: true });
      writeFileSync(path, gzipSync(strToU8(JSON.stringify(stored)), { level: 9, mtime: 0 }));
    });
  return {
    expect(name, pages, differs) {
      const own = { pages: plain(pages), ...(differs === undefined ? {} : { differs }) };
      if (writes) stored[name] = own;
      else expect({ name, ...own }).toEqual({ name, ...stored[name]! });
    },
  };
}

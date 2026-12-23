// Work of one typed key in documents of different lengths, as exact call and loop counts.

import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

export interface KeyWork {
  readonly pages: number;
  /** For each function, its calls for one key and the runs of its busiest block. */
  readonly functions: Readonly<Record<string, { readonly calls: number; readonly work: number }>>;
}

/** The source file of each part of the bundle: the bundler writes its path in a comment line. */
function sourceFiles(bundle: string): (offset: number) => string {
  const parts = [...bundle.matchAll(/^\/\/ (\S+\.(?:ts|js|mjs|cjs))$/gm)];
  return (offset) => {
    let low = 0;
    let high = parts.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (parts[middle]!.index <= offset) low = middle + 1;
      else high = middle;
    }
    return parts[low - 1]?.[1]?.replace(/^.*packages\/core\/src\//, '') ?? 'bundle';
  };
}

/** Bundles the page once and measures each length in a process of its own. */
export async function measureKeyWork(lengths: readonly number[]): Promise<KeyWork[]> {
  const outdir = mkdtempSync(join(tmpdir(), 'key-work-'));
  try {
    const built = await Bun.build({
      entrypoints: [join(import.meta.dir, 'key-work-page.ts')],
      outdir,
      target: 'node',
      naming: '[name].mjs',
    });
    if (!built.success) throw new AggregateError(built.logs, 'The page did not build');
    const bundle = join(outdir, 'key-work-page.mjs');
    const fileAt = sourceFiles(readFileSync(bundle, 'utf8'));
    return lengths.map((pages) => {
      const run = spawnSync('node', [bundle, String(pages)], {
        encoding: 'utf8',
        maxBuffer: 2 ** 28,
      });
      if (run.status !== 0) throw new Error(`${pages} pages: ${run.stderr.slice(-2000)}`);
      const read = JSON.parse(run.stdout.trim().split('\n').at(-1)!) as KeyWork;
      return {
        pages: read.pages,
        functions: Object.fromEntries(
          Object.entries(read.functions).map(([name, counts]) => {
            const [, own, offset] = /^(.*)@(\d+)$/.exec(name)!;
            return [`${own} ${fileAt(Number(offset))}@${offset}`, counts];
          })
        ),
      };
    });
  } finally {
    rmSync(outdir, { recursive: true, force: true });
  }
}

/** The runs of the busiest block of every function, added up. */
export const totalWork = ({ functions }: KeyWork): number =>
  Object.values(functions).reduce((sum, { work }) => sum + work, 0);

/** Our own functions whose work grew with the document, the largest growth first. */
export function growingWork(short: KeyWork, long: KeyWork): { name: string; growth: number }[] {
  return Object.entries(long.functions)
    .filter(([name]) => !name.includes('node_modules/'))
    .map(([name, { work }]) => ({ name, growth: work - (short.functions[name]?.work ?? 0) }))
    .filter(({ growth }) => growth >= 1)
    .sort((a, b) => b.growth - a.growth);
}

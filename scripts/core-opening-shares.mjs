// How much of each file in packages/core/dist runs when a document opens.
//
// V8 compiles a function when it is called first, on the page's main thread. Chrome 136 and later
// compile a whole file on a background thread while it loads, when its first line is
// `//# allFunctionsCalledOnLoad` (https://v8.dev/blog/explicit-compile-hints). That pays for a file
// that an opening runs, and wastes work for one that it does not. A bundler of the host drops
// comments, so the host's build has to write the line. It reads here for which files.
//
// `packages/core/opening-record.json` has the share per module, from `record-core-opening.mjs`.
// The build knows from esbuild's metafile what each file holds.

/** A module's name in the record: its path in packages/core, the workspace, or its dependency. */
export function moduleName(path) {
  const forward = path.replaceAll('\\', '/');
  const dependency = forward.lastIndexOf('node_modules/');
  if (dependency >= 0) return forward.slice(dependency + 'node_modules/'.length);
  if (/(^|\/)packages\/core\//.test(forward)) return forward.replace(/^.*packages\/core\//, '');
  // Another package of the workspace: `../i18n/src/…` from packages/core, a full path elsewhere.
  return forward.replace(/^(\.\.\/)+/, 'packages/').replace(/^.*\/(?=packages\/)/, '');
}

/**
 * The share of the code of each JavaScript file that runs in an opening, by its path in `dist`.
 * `outputs` is that of the metafile. A module that the record does not name does not run.
 */
export function openingShares(outputs, record) {
  const files = {};
  for (const [output, { inputs, bytes }] of Object.entries(outputs)) {
    if (!output.endsWith('.js')) continue;
    let ran = 0;
    for (const [path, { bytesInOutput }] of Object.entries(inputs))
      ran += bytesInOutput * (record.modules[moduleName(path)] ?? 0);
    const share = bytes > 0 ? Math.min(1, ran / bytes) : 0;
    files[output.replaceAll('\\', '/').replace(/^(.*\/)?dist\//, '')] =
      Math.round(share * 1000) / 1000;
  }
  return { version: 1, files };
}

/** The part of the recorded code, by share, whose modules `exists` still finds. */
export function recordStillFits(record, exists) {
  let all = 0;
  let found = 0;
  for (const [name, share] of Object.entries(record.modules)) {
    all += share;
    if (!name.startsWith('src/') || exists(name)) found += share;
  }
  return all > 0 ? found / all : 0;
}

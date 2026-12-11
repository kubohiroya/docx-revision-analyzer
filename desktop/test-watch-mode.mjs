import assert from "node:assert/strict";
import * as fs from "node:fs";
import { createRequire } from "node:module";
import * as os from "node:os";
import * as path from "node:path";
import { fileURLToPath } from "node:url";
import * as esbuild from "esbuild";

const here = path.dirname(fileURLToPath(import.meta.url));
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "dra-watch-mode-"));
const require = createRequire(import.meta.url);
let app;

try {
  const bundle = path.join(tmp, "watch.cjs");
  await esbuild.build({
    entryPoints: [path.join(here, "src/watchMain.ts")],
    bundle: true,
    platform: "node",
    format: "cjs",
    outfile: bundle,
    plugins: [{
      name: "watch-ipc-test",
      setup(build) {
        build.onResolve({ filter: /^electron$/ }, () => ({ path: "electron", namespace: "watch-ipc-test" }));
        build.onLoad({ filter: /.*/, namespace: "watch-ipc-test" }, () => ({
          contents: 'export const ipcMain = globalThis.watchIpcTest; export const app = {}; export const dialog = {}; export const shell = {}; export const safeStorage = {};',
        }));
      },
    }],
  });

  const doc = path.join(tmp, "manuscript.docx");
  const bytes = fs.readFileSync(path.join(here, "../fixtures/flow-demo.docx"));
  fs.writeFileSync(doc, bytes);
  let saved = JSON.stringify({ watchRecordsDir: path.join(tmp, "records") });
  let handlers;
  const loadSettings = () => JSON.parse(saved);
  const newApp = () => {
    handlers = new Map();
    globalThis.watchIpcTest = { handle: (name, fn) => handlers.set(name, fn) };
    delete require.cache[bundle];
    const main = require(bundle);
    main.registerWatchIpc({
      window: () => undefined,
      loadSettings,
      saveSettings: (settings) => (saved = JSON.stringify(settings)),
    });
    return main;
  };
  const call = (name, ...args) => handlers.get(`watch:${name}`)(null, ...args);

  app = newApp();
  const first = await call("start", { kind: "local", path: doc });
  assert.equal(first.status.canWrite, false);
  assert.deepEqual(loadSettings().watchTarget, { kind: "local", path: doc, archiveOnly: true });
  await app.stopWatching();

  // Change the next-start preference but retain the active target saved before restarting.
  saved = JSON.stringify({ ...loadSettings(), watchArchiveOnly: false });
  app = newApp();
  const resumed = await call("start", loadSettings().watchTarget);
  assert.equal(resumed.status.canWrite, false);
  assert.equal(resumed.status.dir, first.status.dir);
  assert.deepEqual(fs.readFileSync(doc), bytes);
  await call("stop");
  assert.equal(loadSettings().watchTarget, undefined);

  // With the preference off, a new watch or a legacy target without a mode is writable.
  const writable = await call("start", { kind: "local", path: doc });
  assert.equal(writable.status.canWrite, true);
  assert.deepEqual(loadSettings().watchTarget, { kind: "local", path: doc, archiveOnly: false });
  await app.stopWatching();

  saved = JSON.stringify({ ...loadSettings(), watchArchiveOnly: true });
  app = newApp();
  const resumedWritable = await call("start", loadSettings().watchTarget);
  assert.equal(resumedWritable.status.canWrite, true);
  console.log("ok desktop watch defaults to archive-only and both saved modes survive restart");
} finally {
  await app?.stopWatching();
  delete globalThis.watchIpcTest;
  fs.rmSync(tmp, { recursive: true, force: true });
}

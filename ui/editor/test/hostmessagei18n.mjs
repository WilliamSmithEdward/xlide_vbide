import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-hostmsg-"));
const compiled = path.join(scratch, "hostmessagei18n.mjs");
await build({
  entryPoints: [path.join(root, "src/hostmessagei18n.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

try {
  const { localizeHostMessage } = await import(pathToFileURL(compiled).href);
  const t = (key, params) => `${key}${params ? ":" + JSON.stringify(params) : ""}`;

  assert.equal(
    localizeHostMessage("The debugger is no longer paused; the line was not executed.", t),
    "ui.vbide.host.immediate.notPaused",
  );
  assert.equal(
    localizeHostMessage("ignored", t, "immediate.unavailable"),
    "ui.vbide.host.immediate.unavailable",
  );
  assert.equal(
    localizeHostMessage("Book1 has never been saved; save it first", t),
    'ui.vbide.host.scm.neverSaved:{"file":"Book1"}',
  );
  assert.equal(
    localizeHostMessage("Native Immediate evaluation failed: COM 0x80004005", t),
    'ui.vbide.host.immediate.evalFailed:{"error":"COM 0x80004005"}',
  );
  assert.equal(
    localizeHostMessage("Compile error: Syntax error", t),
    "Compile error: Syntax error",
  );
  console.log("ok   localizeHostMessage maps structured codes and C# host messages cleanly");
} finally {
  await rm(scratch, { recursive: true, force: true });
}

import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";

const root = resolve(import.meta.dirname, "..");
const outDir = mkdtempSync(join(tmpdir(), "xlide-refs-dialog-"));

try {
  const outFile = join(outDir, "referencesdialog.mjs");
  await build({
    entryPoints: [join(root, "src/referencesdialog.ts")],
    outfile: outFile,
    bundle: true,
    format: "esm",
    platform: "node",
  });

  const {
    clampReferencesScale,
    clampReferencesSize,
    REFERENCES_MIN_SCALE,
    REFERENCES_MAX_SCALE,
    REFERENCES_MIN_WIDTH,
    REFERENCES_MIN_HEIGHT,
  } = await import(pathToFileURL(outFile).href);

  assert.equal(clampReferencesScale(1), 1);
  assert.equal(clampReferencesScale(1.54), 1.5);
  assert.equal(clampReferencesScale(0.2), REFERENCES_MIN_SCALE);
  assert.equal(clampReferencesScale(3.5), REFERENCES_MAX_SCALE);
  assert.equal(clampReferencesScale(Number.NaN), 1);

  assert.deepEqual(clampReferencesSize(900, 600, 1280, 800), { width: 900, height: 600 });
  assert.deepEqual(clampReferencesSize(2000, 1500, 1000, 700), { width: 976, height: 676 });
  assert.deepEqual(clampReferencesSize(100, 100, 1000, 700), {
    width: REFERENCES_MIN_WIDTH,
    height: REFERENCES_MIN_HEIGHT,
  });

  console.log("references-dialog: 2/2 passed");
} finally {
  rmSync(outDir, { recursive: true, force: true });
}

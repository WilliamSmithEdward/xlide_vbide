import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";

const root = resolve(import.meta.dirname, "..");
const outDir = mkdtempSync(join(tmpdir(), "xlide-visualcol-"));

try {
  const outFile = join(outDir, "visualcolumn.mjs");
  await build({
    entryPoints: [join(root, "src/visualcolumn.ts")],
    outfile: outFile,
    bundle: true,
    format: "esm",
    platform: "node",
  });

  const { isFullWidthCodePoint, visualColumnAt } = await import(pathToFileURL(outFile).href);

  // ASCII matches 1:1
  assert.equal(visualColumnAt("Dim x As Long", 1), 1);
  assert.equal(visualColumnAt("Dim x As Long", 14), 14);

  // Japanese Hiragana / Katakana / Kanji + fullwidth space (U+3000) count as 2 columns each
  // "' 日本語" -> "'" (1) + " " (1) + "日" (2) + "本" (2) + "語" (2) = 8 -> caret at end is col 9
  assert.equal(visualColumnAt("' 日本語", 6), 9);
  assert.equal(visualColumnAt("　A", 3), 4); // fullwidth space (2) + 'A' (1) + 1 = 4

  // Fullwidth ASCII (Ａ) counts as 2; halfwidth Katakana (ｱ) counts as 1
  assert.equal(isFullWidthCodePoint("Ａ".codePointAt(0)), true);
  assert.equal(isFullWidthCodePoint("ｱ".codePointAt(0)), false);
  assert.equal(visualColumnAt("Ａｱ", 3), 4);

  // Surrogate-pair CJK Extension B ideograph (𠀋, U+2000B) is 2 UTF-16 code units, 2 visual columns
  assert.equal(visualColumnAt("𠀋a", 3), 3); // after 𠀋 (utf16 idx 2 -> col 3) -> visual col 3
  assert.equal(visualColumnAt("𠀋a", 4), 4); // after 𠀋a -> visual col 4

  console.log("visualcolumn: 4/4 passed");
} finally {
  rmSync(outDir, { recursive: true, force: true });
}

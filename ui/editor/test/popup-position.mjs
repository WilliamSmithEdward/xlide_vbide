import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";

const root = resolve(import.meta.dirname, "..");
const outDir = mkdtempSync(join(tmpdir(), "xlide-popup-pos-"));

try {
  const outFile = join(outDir, "popupPosition.mjs");
  await build({
    entryPoints: [join(root, "src/popupPosition.ts")],
    outfile: outFile,
    bundle: true,
    format: "esm",
    platform: "node",
  });

  const { positionAnchoredPopup, positionPointerPopup } = await import(pathToFileURL(outFile).href);

  // 1. Pointer popup opens with cursor clearance offset (never at 0px under cursor).
  {
    const pos = positionPointerPopup(
      200,
      150,
      { width: 180, height: 120 },
      { width: 1000, height: 800 },
    );
    assert.equal(pos.left, 204, "LTR pointer popup offsets +4px right of cursor");
    assert.equal(pos.top, 154, "pointer popup offsets +4px below cursor");
    assert.equal(pos.placement, "below");
  }

  // 2. Pointer popup near right & bottom edges FLIPS left and above instead of sliding under cursor.
  {
    const pos = positionPointerPopup(
      950,
      760,
      { width: 180, height: 140 },
      { width: 1000, height: 800 },
    );
    assert.equal(pos.left, 950 - 4 - 180, "flips left of cursor near right edge");
    assert.equal(pos.top, 760 - 4 - 140, "flips above cursor near bottom edge");
    assert.equal(pos.placement, "above");
    assert.ok(pos.left + 180 <= 950 - 4, "menu right edge stays clear of cursor X");
    assert.ok(pos.top + 140 <= 760 - 4, "menu bottom edge stays clear of cursor Y");
  }

  // 3. Pointer popup in RTL opens to the left of the cursor by default and flips right near left edge.
  {
    const normal = positionPointerPopup(
      500,
      200,
      { width: 160, height: 100 },
      { width: 1000, height: 800 },
      { rtl: true },
    );
    assert.equal(normal.left, 500 - 4 - 160, "RTL opens left of cursor");
    const nearLeft = positionPointerPopup(
      40,
      200,
      { width: 160, height: 100 },
      { width: 1000, height: 800 },
      { rtl: true },
    );
    assert.equal(nearLeft.left, 44, "RTL flips right of cursor near left edge");
  }

  // 4. Anchored popup opens below with gap, flips above when below is tight, and never goes negative.
  {
    const below = positionAnchoredPopup(
      { left: 100, right: 130, top: 8, bottom: 34 },
      { width: 200, height: 150 },
      { width: 1000, height: 800 },
    );
    assert.equal(below.left, 100);
    assert.equal(below.top, 38);
    assert.equal(below.placement, "below");

    const flipped = positionAnchoredPopup(
      { left: 100, right: 130, top: 720, bottom: 746 },
      { width: 200, height: 150 },
      { width: 1000, height: 800 },
    );
    assert.equal(flipped.placement, "above");
    assert.equal(flipped.top, 720 - 4 - 150);

    // Very short viewport: top must stay >= margin (never negative) and constrain maxHeight.
    const tight = positionAnchoredPopup(
      { left: 900, right: 930, top: 8, bottom: 34 },
      { width: 260, height: 420 },
      { width: 1000, height: 220 },
      { align: "end" },
    );
    assert.ok(tight.top >= 4, "top never goes negative");
    assert.ok(tight.left >= 4 && tight.left + 260 <= 996, "clamped horizontally");
    assert.equal(tight.maxHeight, 220 - 34 - 4 - 4);
  }

  console.log("popup-position: 4/4 passed");
} finally {
  rmSync(outDir, { recursive: true, force: true });
}

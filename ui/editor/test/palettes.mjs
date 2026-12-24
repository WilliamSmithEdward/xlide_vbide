// The colour themes (#265), held to what was asked of them: not too bright, well contrasted,
// colourful - measured here, on the colours each theme comes to.
//
// palettes.ts makes its colours readable by lightening them until they hold a ratio. This
// does not ask it whether it did. It takes the finished variables and the finished editor
// theme and measures each pair with its own arithmetic, so a mistake in the lightening, or a
// colour that never went through it, is seen here.

import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-palettes-"));
const compiled = path.join(scratch, "palettes.mjs");

await build({
  entryPoints: [path.join(root, "src", "palettes.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

const { PALETTES, paletteById, paletteVariables, paletteEditorColours, paletteEditorTheme } =
  await import(pathToFileURL(compiled).href);

const channel = (value) => {
  const unit = value / 255;
  return unit <= 0.03928 ? unit / 12.92 : ((unit + 0.055) / 1.055) ** 2.4;
};
const luminance = (hex) => {
  assert.match(hex, /^#[0-9a-f]{6}$/, `${hex} is not a six-digit colour`);
  const value = Number.parseInt(hex.slice(1), 16);
  return (
    0.2126 * channel((value >> 16) & 255) +
    0.7152 * channel((value >> 8) & 255) +
    0.0722 * channel(value & 255)
  );
};
const ratio = (a, b) => {
  const [light, dark] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (light + 0.05) / (dark + 0.05);
};

let checks = 0;
const holds = (theme, what, colour, ground, least) => {
  checks++;
  const measured = ratio(colour, ground);
  assert.ok(
    measured >= least,
    `${theme}: ${what} is ${colour} on ${ground}, ${measured.toFixed(2)}:1 where ${least}:1 is needed`,
  );
};

try {
  assert.ok(PALETTES.length >= 10, "there are themes to choose from");
  assert.equal(
    new Set(PALETTES.map((p) => p.id)).size,
    PALETTES.length,
    "no two themes share a setting value",
  );
  assert.equal(
    new Set(PALETTES.map((p) => p.label)).size,
    PALETTES.length,
    "no two themes share a name",
  );
  for (const group of ["color", "community", "pair", "contrast"]) {
    const labels = PALETTES.filter((p) => p.group === group).map((p) => p.label);
    const sorted = [...labels].sort((a, b) => a.localeCompare(b, "en", { sensitivity: "base" }));
    assert.deepEqual(labels, sorted, `themes in '${group}' category must be sorted A-Z by label`);
  }

  for (const palette of PALETTES) {
    const name = palette.id;
    assert.match(name, /^[a-z][a-z-]{1,30}$/, `${name}: a setting value the host will keep`);
    assert.ok(
      !["system", "light", "dark"].includes(name),
      `${name} is one of the three that were there`,
    );
    assert.equal(paletteById(name), palette);
    assert.equal(paletteEditorTheme(palette), `xlide-${name}`);

    const v = paletteVariables(palette);
    const editor = paletteEditorColours(palette);
    const ground = v["--vscode-editor-background"];

    // Not too bright: the ground is as dark as the dark surface's own, or darker than its
    // lightest pane. The one light theme is held the other way.
    if (palette.light) {
      assert.ok(
        luminance(ground) >= 0.9,
        `${name}: the ground ${ground} is too dark for a light theme`,
      );
      assert.equal(editor.base, "vs", `${name}: a light theme stands on the editor's light base`);
    } else {
      assert.ok(luminance(ground) <= 0.03, `${name}: the ground ${ground} is too light`);
      assert.equal(editor.base, "vs-dark");
    }

    // A high contrast theme holds text and code to 7:1, and an edge to 4.5:1.
    const stark = palette.group === "contrast";
    const textLeast = stark ? 7 : 4.5;
    const edgeLeast = stark ? 4.5 : 3;

    // Everything text is drawn on.
    const grounds = {
      "the editor": ground,
      "a pane": v["--vscode-panel-background"],
      "the tab strip": v["--vscode-editorGroupHeader-tabsBackground"],
      "a dialog": v["--vscode-editorWidget-background"],
      "a hovered row": v["--vscode-list-hoverBackground"],
      "a picked row": v["--vscode-list-activeSelectionBackground"],
    };
    const texts = {
      text: v["--vscode-foreground"],
      "quiet text": v["--vscode-descriptionForeground"],
      "a link": v["--vscode-textLink-foreground"],
      "an error": v["--vscode-errorForeground"],
      "a warning": v["--vscode-editorWarning-foreground"],
      "a note": v["--vscode-editorInfo-foreground"],
      "a passed test": v["--vscode-testing-iconPassed"],
      "an added file": v["--vscode-gitDecoration-addedResourceForeground"],
      "a changed file": v["--vscode-gitDecoration-modifiedResourceForeground"],
      "a deleted file": v["--vscode-gitDecoration-deletedResourceForeground"],
      "the purple": v["--vscode-charts-purple"],
    };
    for (const [where, under] of Object.entries(grounds)) {
      for (const [what, colour] of Object.entries(texts)) {
        holds(name, `${what} on ${where}`, colour, under, textLeast);
      }
    }

    holds(
      name,
      "a picked row's text",
      v["--vscode-list-activeSelectionForeground"],
      v["--vscode-list-activeSelectionBackground"],
      4.5,
    );
    holds(
      name,
      "a picked menu row's text",
      v["--vscode-menu-selectionForeground"],
      v["--vscode-menu-selectionBackground"],
      4.5,
    );
    holds(
      name,
      "a Quick Fix row's text",
      editor.colors["editorActionList.focusForeground"],
      editor.colors["editorActionList.focusBackground"],
      4.5,
    );
    holds(
      name,
      "a Quick Fix row's focus border",
      editor.colors["menu.selectionBorder"],
      v["--vscode-editorWidget-background"],
      edgeLeast,
    );
    assert.equal(
      editor.colors["editorActionList.focusBackground"],
      editor.colors["menu.selectionBackground"],
      `${name}: Quick Fix focus uses menu selection background`,
    );
    assert.equal(
      editor.colors["list.focusBackground"],
      editor.colors["menu.selectionBackground"],
      `${name}: list focus uses menu selection background`,
    );
    holds(name, "a menu's text", v["--vscode-menu-foreground"], v["--vscode-menu-background"], 4.5);
    holds(
      name,
      "an input's text",
      v["--vscode-input-foreground"],
      v["--vscode-input-background"],
      4.5,
    );
    holds(
      name,
      "a button's text",
      v["--vscode-button-foreground"],
      v["--vscode-button-background"],
      4.5,
    );
    holds(
      name,
      "a hovered button's text",
      v["--vscode-button-foreground"],
      v["--vscode-button-hoverBackground"],
      4.5,
    );
    holds(
      name,
      "a second button's text",
      v["--vscode-button-secondaryForeground"],
      v["--vscode-button-secondaryBackground"],
      4.5,
    );
    holds(
      name,
      "a hovered second button's text",
      v["--vscode-button-secondaryForeground"],
      v["--vscode-button-secondaryHoverBackground"],
      4.5,
    );

    // Edges that are the control, and the ring that says where the keyboard is.
    for (const where of ["the editor", "a pane", "a dialog"]) {
      holds(
        name,
        `an input's edge on ${where}`,
        v["--vscode-input-border"],
        grounds[where],
        edgeLeast,
      );
      holds(
        name,
        `the focus ring on ${where}`,
        v["--vscode-focusBorder"],
        grounds[where],
        edgeLeast,
      );
      if (stark) {
        holds(name, `a pane's edge on ${where}`, v["--vscode-panel-border"], grounds[where], 3);
      }
    }

    // The code, on the editor's ground and on the band under the caret's line.
    const band = editor.colors["editor.lineHighlightBackground"];
    assert.equal(
      editor.colors["editor.background"],
      ground,
      `${name}: the editor and the page share a ground`,
    );
    for (const rule of editor.rules) {
      holds(name, `code (${rule.token})`, `#${rule.foreground}`, ground, textLeast);
      holds(
        name,
        `code (${rule.token}) on the caret's line`,
        `#${rule.foreground}`,
        band,
        textLeast,
      );
    }
    holds(name, "a line number", editor.colors["editorLineNumber.foreground"], ground, textLeast);
    holds(
      name,
      "a line number on the caret's line",
      editor.colors["editorLineNumber.foreground"],
      band,
      textLeast,
    );
    holds(name, "a lens", editor.colors["editorCodeLens.foreground"], ground, textLeast);

    // Colourful: the three voices a module is read by are three colours, and none of them is
    // the plain text's.
    const voice = (token) => editor.rules.find((rule) => rule.token === token).foreground;
    const voices = [voice("keyword"), voice("function"), voice("type"), voice("identifier")];
    assert.equal(
      new Set(voices).size,
      voices.length,
      `${name}: keywords, procedures, types and names are told apart (${voices.join(", ")})`,
    );
  }

  // The host keeps a theme's name only if it is on its own list, so the two lists are one.
  const host = await readFile(
    path.join(root, "..", "..", "src", "Xlide.Vbe.Core", "Editor", "ProductSettings.cs"),
    "utf8",
  );
  const listed = /ColorThemes =\s*\[([^\]]*)\]/.exec(host);
  assert.ok(listed, "ProductSettings.cs lists the color themes");
  assert.deepEqual(
    [...listed[1].matchAll(/"([^"]+)"/g)].map((match) => match[1]),
    PALETTES.map((palette) => palette.id),
    "the host keeps exactly the themes the page has, in the page's order",
  );

  const listedLight = /LightColorThemes =\s*\[([^\]]*)\]/.exec(host);
  assert.ok(listedLight, "ProductSettings.cs lists the light color themes");
  const lightIds = listedLight[1]
    .split(",")
    .map((part) => part.trim())
    .filter(Boolean)
    .map((part) =>
      part === "LightColorTheme" ? "high-contrast-light" : part.replace(/^"|"$/g, ""),
    );
  assert.deepEqual(
    lightIds,
    PALETTES.filter((palette) => palette.light === true).map((palette) => palette.id),
    "the host light theme list matches every light palette in order",
  );

  // THE INSTRUMENT CAN FAIL. A theme whose quiet text is its ground is refused by the same
  // measure that passed the real ones.
  assert.throws(() => holds("broken", "text", "#202020", "#1e1e1e", 4.5), /where 4.5:1 is needed/);

  console.log(`palettes: ${PALETTES.length} themes, ${checks} pairs hold their contrast`);
} finally {
  await rm(scratch, { recursive: true, force: true });
}

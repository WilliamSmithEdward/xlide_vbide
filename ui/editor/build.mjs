// Bundles the editor surface into dist/ with only relative asset references, so the output can
// be served from a WebView2 virtual host mapping, a static server, or a subdirectory without
// any rewriting.

import { build } from "esbuild";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";
import path from "node:path";
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { access, copyFile, mkdir, readdir, readFile, rm, stat, writeFile } from "node:fs/promises";
import { starfallEsbuild } from "starfallcss/esbuild";

const require = createRequire(import.meta.url);
const root = path.dirname(fileURLToPath(import.meta.url));
const dist = path.join(root, "dist");

// The product version, read from where the C# build reads it. The page shows it in the corner and
// in its help dialog, and a second copy of the number in a JSON file somewhere is a second thing to
// forget at release time.
const VERSION = (() => {
  const props = readFileSync(path.resolve(root, "../../Directory.Build.props"), "utf8");
  const match = props.match(/<Version>([^<]+)<\/Version>/);
  if (!match)
    throw new Error(
      "No <Version> in Directory.Build.props, so the page cannot say which build it is.",
    );
  return match[1].trim();
})();

// A number that goes up by one every build, so "which build are you on" has a one-word answer
// rather than a timestamp to compare digit by digit. Local to the machine and not in source
// control: it counts what this machine has built, which is exactly the question being asked
// during a dev session.
const BUILD_NUMBER = (() => {
  const file = path.join(root, ".build-number");
  let previous = 0;
  try {
    previous = Number.parseInt(readFileSync(file, "utf8").trim(), 10) || 0;
  } catch {
    // First build on this machine.
  }
  const next = previous + 1;
  writeFileSync(file, `${next}\n`);
  return next;
})();

/*
 * THE PAGE'S BLACK BOX, written by hand and kept out of the bundle on purpose.
 *
 * The console ring used to be installed by the host once the page reported itself ready. That is
 * too late to be worth much: a bundle that throws while its modules initialise never reaches
 * ready, so the ring was never created, so the one route built to say what went wrong answered
 * `{"installed": false, "lines": []}` at exactly the moment it was needed. That happened on
 * 2026-08-09 and the cause - a const read during its own temporal dead zone - was found by
 * reading source instead.
 *
 * So it lives here, ahead of everything, and catches three things the bundle cannot report about
 * itself: a synchronous throw during load, a rejected promise nobody handled, and console output
 * from before the surface existed. The JavaScript context survives a module that throws, so the
 * host can still read this ring out of a page that never finished booting.
 *
 * Deliberately plain ES5 with no imports: it must not be able to fail for any of the reasons the
 * thing it is watching can fail.
 */
const BOOT_JS = `(function () {
  if (window.__xlideConsoleInstalled) { return; }
  window.__xlideConsoleInstalled = true;

  var ring = [];
  window.__xlideConsole = ring;

  function push(line) {
    try {
      ring.push(line);
      if (ring.length > 500) { ring.shift(); }
    } catch (ignored) { /* a ring that throws would take the page with it */ }
  }

  function describe(one) {
    if (typeof one === "string") { return one; }
    if (one && one.stack) { return String(one.stack); }
    if (one && one.message) { return String(one.message); }
    try { return JSON.stringify(one); } catch (e) { return String(one); }
  }

  ["log", "info", "warn", "error", "debug"].forEach(function (level) {
    var original = console[level];
    console[level] = function () {
      try {
        var parts = [];
        for (var i = 0; i < arguments.length; i++) { parts.push(describe(arguments[i])); }
        push(level + ": " + parts.join(" "));
      } catch (ignored) { /* as above */ }
      return original.apply(console, arguments);
    };
  });

  /*
   * TOLD TO THE HOST, not left to be fetched.
   *
   * The host could read the ring above with a script call, and that is a poor way to learn a page
   * is dead: it costs a round trip inside a route that has a deadline, and the first attempt spent
   * the entire budget of the one route that most needed to answer. Pushing costs nothing and
   * arrives before anybody asks.
   *
   * chrome.webview is the WebView2 host channel. It exists from the first line of the first
   * script, independent of the bundle, which is exactly the property needed here: the bundle is
   * the thing that may never run.
   */
  function tell(text) {
    try {
      window.chrome.webview.postMessage(JSON.stringify({ type: "pageError", text: text }));
    } catch (ignored) { /* no host, or none listening yet: the ring still has it */ }
  }

  // The two that matter. A bundle that dies on load dies here, with the file and line.
  window.addEventListener("error", function (event) {
    var line = "UNCAUGHT: " + describe(event.error || event.message)
      + (event.filename ? "  at " + event.filename + ":" + event.lineno + ":" + event.colno : "");
    push(line);
    tell(line);
  });

  window.addEventListener("unhandledrejection", function (event) {
    var line = "UNHANDLED REJECTION: " + describe(event.reason);
    push(line);
    tell(line);
  });
})();
`;

// The static page is copied from index.html; no template evaluation is needed.

async function exists(file) {
  try {
    await access(file);
    return true;
  } catch {
    return false;
  }
}

async function ensureCodicon() {
  // The font normally lands in dist via the css url() rewrite. If the codicon feature import
  // is ever dropped the deliverable would silently vanish, so fall back to a direct copy.
  const target = path.join(dist, "codicon.ttf");
  if (await exists(target)) {
    return;
  }
  const api = require.resolve("monaco-editor/editor/editor.api.js");
  const source = path.resolve(path.dirname(api), "../base/browser/ui/codicons/codicon/codicon.ttf");
  await copyFile(source, target);
}

// MONACO'S OWN COPY OF DOMPURIFY IS REPLACED BY THE PACKAGE'S.
//
// monaco-editor vendors DOMPurify into its ESM tree (vs/base/browser/dompurify/dompurify.js) and
// imports that file, not the `dompurify` package it also declares. So the override in
// package.json, added to fix GHSA-p98j-92pf-mc4p (#46), only quieted npm audit: the page kept
// shipping the vendored 3.4.15 (found 2026-10-23, reading DOMPurify.version out of dist). The
// import is sent to the package here instead, and the build fails unless the bundle reports the
// package's version, so a Monaco that moves or renames its copy cannot bring the old one back
// unnoticed.
// By folder: the package's exports map does not expose its package.json.
const DOMPURIFY_ROOT = path.join(root, "node_modules", "dompurify");
const DOMPURIFY = path.join(DOMPURIFY_ROOT, "dist", "purify.es.mjs");
const DOMPURIFY_VERSION = JSON.parse(
  readFileSync(path.join(DOMPURIFY_ROOT, "package.json"), "utf8"),
).version;
let dompurifyRedirects = 0;
const dompurifyFromPackage = {
  name: "dompurify-from-package",
  setup(builder) {
    builder.onResolve({ filter: /(^|[\\/])dompurify[\\/]dompurify\.js$/ }, (args) => {
      if (!args.importer.includes(`${path.sep}monaco-editor${path.sep}`)) return undefined;
      dompurifyRedirects++;
      return { path: DOMPURIFY };
    });
  },
};

// Redirect Monaco's internal `esm/vs/nls.js` to XLIDE's live NLS bridge so Monaco's built-in
// context menu, Command Palette, Peek View, Quick Fix, Rename, and Go-to-Line chrome localize
// dynamically across all 24 XLIDE UI languages.
const MONACO_NLS_BRIDGE = path.join(root, "src", "monacoNls.ts");
let monacoNlsRedirects = 0;
const monacoNlsPlugin = {
  name: "monaco-nls-bridge",
  setup(builder) {
    builder.onResolve({ filter: /(^|[\\/])nls\.js$/ }, (args) => {
      if (!args.importer.includes(`${path.sep}monaco-editor${path.sep}`)) return undefined;
      const resolved = path.resolve(path.dirname(args.importer), args.path);
      if (
        !resolved.endsWith(`${path.sep}monaco-editor${path.sep}esm${path.sep}vs${path.sep}nls.js`)
      ) {
        return undefined;
      }
      monacoNlsRedirects++;
      return { path: MONACO_NLS_BRIDGE };
    });
  },
};

// Wrap Monaco's base codicon rule inside @layer sf.reset so StarfallCSS layered rules
// (such as .tab .tab-dirty { display: none; font-size: 9px }, .tab-close { font-size: 13px },
// and workbench icon sizes) beat Monaco's default 16px/inline-block rule, while keeping
// @font-face top-level and leaving Monaco's own scoped unlayered widget rules untouched (#658).
let codiconCssWrapped = 0;
const monacoCodiconLayerPlugin = {
  name: "monaco-codicon-layer",
  setup(builder) {
    builder.onLoad({ filter: /[\\/]monaco-editor[\\/].*[\\/]codicon\.css$/ }, async (args) => {
      const source = await readFile(args.path, "utf8");
      const fontFaces = [];
      const remainder = source.replace(/@font-face\s*\{[\s\S]*?\}/g, (block) => {
        fontFaces.push(block);
        return "";
      });
      if (!remainder.includes(".codicon[class*=")) {
        throw new Error(
          `Expected base .codicon rule in ${args.path}, but none was found; update monacoCodiconLayerPlugin.`,
        );
      }
      codiconCssWrapped++;
      const contents = `${fontFaces.join("\n")}\n@layer sf.reset {\n${remainder}\n}\n`;
      return { contents, loader: "css", resolveDir: path.dirname(args.path) };
    });
  },
};

// Official StarfallCSS 1.8 esbuild plugin: reads starfall.config.json (single-source
// @theme bridge, compile-time @interface contracts, native hidden/focus resets, semantic $z.*
// tokens, RTL attr selectors, tree-shaken stdlib) and compiles src/starfall/index.sf.css into
// static layered CSS (0 KB runtime).
const starfallCssPlugin = starfallEsbuild({ root });

async function main() {
  await rm(dist, { recursive: true, force: true });
  await mkdir(dist, { recursive: true });

  const common = {
    absWorkingDir: root,
    outdir: "dist",
    bundle: true,
    // Stamped into the bundle and reported in the ready message, so the host log always proves
    // WHICH build the page is running: a cached stale bundle is otherwise invisible.
    define: {
      __XLIDE_BUILD__: JSON.stringify(new Date().toISOString().slice(0, 19)),
      __XLIDE_VERSION__: JSON.stringify(VERSION),
      __XLIDE_BUILD_NUMBER__: JSON.stringify(BUILD_NUMBER),
    },
    target: ["chrome120"],
    platform: "browser",
    minify: true,
    sourcemap: false,
    legalComments: "none",
    // Flat names so index.html can reference ./editor.js, ./editor.css and ./codicon.ttf.
    entryNames: "[name]",
    assetNames: "[name]",
    // The spec repo's smart-editing helpers, bundled from a vendored copy of their real sources so
    // that this build needs nothing outside the repository. tsc resolves the same specifier to
    // local declarations instead (tsconfig paths): behaviour from the spec, types from here, and
    // the two cannot disagree about what runs. tools/sync-spec.mjs refreshes the copy and checks it
    // against the spec repo whenever a neighbouring checkout is there to check against.
    //
    // monaco-vim (#173) is sent to its ESM build and its two Monaco imports to this Monaco. Its
    // package offers a browser bundle first, which carries its own copy of what it takes from
    // Monaco; and it names Monaco's files by the `esm/vs` paths the package no longer exports.
    // Either way the page would hold two Monacos, and an editor made by one is not an editor to
    // the other. The check below fails the build if a second copy arrives.
    alias: {
      "xlide-spec": path.resolve(root, "vendor/xlide-spec"),
      "monaco-vim": path.join(root, "node_modules", "monaco-vim", "dist", "index.mjs"),
      "monaco-editor/esm/vs/editor/editor.api": "monaco-editor/editor/editor.api.js",
      "monaco-editor/esm/vs/editor/common/commands/shiftCommand":
        "monaco-editor/editor/common/commands/shiftCommand.js",
    },
    loader: {
      ".ttf": "file",
      ".svg": "file",
    },
    logLevel: "warning",
    plugins: [dompurifyFromPackage, monacoNlsPlugin, monacoCodiconLayerPlugin, starfallCssPlugin],
  };

  const results = await Promise.all([
    // The page bundle is a classic script: no module loader, no import.meta, so index.html can
    // load it with a plain relative <script src>.
    build({ ...common, entryPoints: { editor: "src/main.ts" }, format: "iife", metafile: true }),
    // The worker bundle is a module worker, matching how Monaco constructs its own workers.
    // Monaco lazily dynamic-imports an optional diff package inside the worker; a module
    // worker parses that unconditionally, a classic worker would not be guaranteed to.
    build({ ...common, entryPoints: { "editor.worker": "src/editor.worker.ts" }, format: "esm" }),
  ]);

  const shipped = [
    ...readFileSync(path.join(dist, "editor.js"), "utf8").matchAll(
      /version\s*=\s*"(3\.\d+\.\d+)"/g,
    ),
  ].map((match) => match[1]);
  if (dompurifyRedirects === 0 || shipped.length !== 1 || shipped[0] !== DOMPURIFY_VERSION) {
    throw new Error(
      `The page must carry DOMPurify ${DOMPURIFY_VERSION} from the package, but the build ` +
        `redirected ${dompurifyRedirects} import(s) and editor.js reports ${shipped.join(", ") || "no version"}.`,
    );
  }
  console.log(`DOMPurify ${DOMPURIFY_VERSION}, from the package`);
  if (monacoNlsRedirects === 0) {
    throw new Error(
      "The build must redirect Monaco's vs/nls.js through src/monacoNls.ts, but 0 imports matched.",
    );
  }
  console.log(`Monaco NLS bridge active (${monacoNlsRedirects} redirected import(s))`);
  if (codiconCssWrapped === 0) {
    throw new Error(
      "The build must wrap Monaco's codicon.css base rule into @layer sf.reset, but 0 files matched.",
    );
  }
  console.log(`Monaco codicon.css layered into sf.reset (${codiconCssWrapped} file(s))`);

  // By what the build READ, not by what the alias asked for: of monaco-vim exactly its ESM
  // build, and of Monaco's editor.api exactly one file.
  const read = Object.keys(results[0].metafile.inputs);
  const vimFiles = read.filter((file) => file.includes("node_modules/monaco-vim/"));
  const editorApis = read.filter((file) => /(^|\/)editor\.api(\.js)?$/.test(file));
  if (
    vimFiles.length !== 1 ||
    !vimFiles[0].endsWith("monaco-vim/dist/index.mjs") ||
    editorApis.length !== 1
  ) {
    throw new Error(
      "The page must carry monaco-vim's ESM build over one Monaco, but the build read " +
        `${vimFiles.join(", ") || "no monaco-vim file"} and ${editorApis.length} editor.api file(s): ${editorApis.join(", ")}.`,
    );
  }
  console.log("monaco-vim, over the page's own Monaco");

  await copyFile(path.join(root, "index.html"), path.join(dist, "index.html"));
  await writeFile(path.join(dist, "boot.js"), BOOT_JS, "utf8");
  await ensureCodicon();

  const codeStyleNamesSrc = path.join(root, "assets", "codestyle-names.json.gz");
  if (!(await exists(codeStyleNamesSrc))) {
    throw new Error(`Missing Code Style names asset at ${codeStyleNamesSrc}.`);
  }
  await copyFile(codeStyleNamesSrc, path.join(dist, "codestyle-names.json.gz"));

  const localesSrc = path.resolve(root, "../../locales");
  if (!(await exists(localesSrc))) {
    throw new Error(`Bundled locale directory is missing at ${localesSrc}.`);
  }
  const localesDst = path.join(dist, "locales");
  await mkdir(localesDst, { recursive: true });
  const localeEntries = (await readdir(localesSrc)).filter((name) => name.endsWith(".json")).sort();
  if (localeEntries.length !== 46) {
    throw new Error(
      `Expected 46 locale JSON catalogs in ${localesSrc}, found ${localeEntries.length}.`,
    );
  }
  for (const file of localeEntries) {
    await copyFile(path.join(localesSrc, file), path.join(localesDst, file));
  }

  async function entryBytes(fullPath) {
    const info = await stat(fullPath);
    if (!info.isDirectory()) {
      return info.size;
    }
    let sum = 0;
    for (const child of await readdir(fullPath)) {
      sum += await entryBytes(path.join(fullPath, child));
    }
    return sum;
  }

  const names = (await readdir(dist)).sort();
  const rows = [];
  for (const name of names) {
    rows.push({ name, bytes: await entryBytes(path.join(dist, name)) });
  }

  const width = Math.max(...rows.map((row) => row.name.length));
  console.log(`xlide ${VERSION}, build ${BUILD_NUMBER}`);
  console.log("dist:");
  for (const row of rows) {
    console.log(`  ${row.name.padEnd(width)}  ${String(row.bytes).padStart(9)} bytes`);
  }
  console.log(
    `  total${" ".repeat(Math.max(0, width - 5))}  ${String(rows.reduce((sum, row) => sum + row.bytes, 0)).padStart(9)} bytes`,
  );

  const warnings = results.flatMap((result) => result.warnings);
  console.log(`warnings: ${warnings.length}`);

  // Keep repo-root llms.txt automatically refreshed on local builds without touching CI checks.
  if (!process.env.CI) {
    const { execFileSync } = await import("node:child_process");
    const generator = path.resolve(root, "../../tools/generate-llms-index.mjs");
    if (existsSync(generator)) {
      execFileSync(process.execPath, [generator, "--if-changed"], { stdio: "inherit" });
    }
  }
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});

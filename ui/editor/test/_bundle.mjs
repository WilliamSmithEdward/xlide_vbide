import { build } from "esbuild";
import path from "node:path";
import { fileURLToPath } from "node:url";

export const editorRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
export const xlideSpecAlias = { "xlide-spec": path.join(editorRoot, "vendor", "xlide-spec") };
export const monacoMonarchDir = path.join(
  editorRoot,
  "node_modules",
  "monaco-editor",
  "esm",
  "vs",
  "editor",
  "standalone",
  "common",
  "monarch",
);

function toDataUrl(code, tag) {
  const src = tag ? `${code}\n// ${tag}\n` : code;
  return `data:text/javascript;base64,${Buffer.from(src, "utf8").toString("base64")}`;
}

/** Bundles a TypeScript source file in memory and returns a reusable fresh-instance loader. */
export async function compileTsModule(relPath, options = {}) {
  const built = await build({
    entryPoints: [path.resolve(editorRoot, relPath)],
    bundle: true,
    write: false,
    format: "esm",
    platform: "node",
    logLevel: "silent",
    ...options,
  });
  const code = built.outputFiles[0].text;
  return {
    code,
    load: (tag) => import(toDataUrl(code, tag)),
  };
}

/** Bundles a TypeScript source file in memory and imports it directly. */
export async function importTsModule(relPath, options = {}) {
  const { load } = await compileTsModule(relPath, options);
  return load();
}

/** Bundles inline TypeScript source (`stdin`) in memory and imports it directly. */
export async function importTsSource(contents, options = {}) {
  const { resolveDir = editorRoot, sourcefile = "test-entry.ts", loader = "ts", ...rest } = options;
  const built = await build({
    stdin: { contents, resolveDir, sourcefile, loader },
    bundle: true,
    write: false,
    format: "esm",
    platform: "node",
    logLevel: "silent",
    ...rest,
  });
  return import(toDataUrl(built.outputFiles[0].text));
}

const DEFAULT_MONACO_STUB = [
  "const handler = { get: (t, k) => k === Symbol.toPrimitive ? () => 0 : stub(), apply: () => stub(), construct: () => stub() };",
  "function stub() { return new Proxy(function () {}, handler); }",
  "export const languages = stub(); export const editor = stub(); export const Range = stub();",
  "export const KeyCode = stub(); export const KeyMod = stub(); export const Uri = stub();",
].join("\n");

/** Shared esbuild plugin that stubs `monaco-editor/*` imports with a recursive no-op proxy. */
export function stubMonacoPlugin({
  filter = /^monaco-editor\//,
  contents = DEFAULT_MONACO_STUB,
} = {}) {
  return {
    name: "stub-monaco",
    setup(on) {
      on.onResolve({ filter }, (args) => ({
        path: args.path,
        namespace: "stub-monaco",
      }));
      on.onLoad({ filter: /.*/, namespace: "stub-monaco" }, () => ({
        loader: "js",
        contents,
      }));
    },
  };
}

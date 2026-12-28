// The one place the analyzer pin is honoured.
//
// The analyzer is imported from the editor extension's source by literal relative paths into
// `xlide_vscode/src`. XLIDE_ANALYZER_ROOT names a pinned copy of that source (tools\Pin-Analyzer.ps1),
// and every step that reads the analyzer - the build, the typecheck, a test that bundles analyzer
// code - resolves those imports through here. A pin is only real in the readers it reaches: the
// build was pinned and the typecheck was not, and the 0.20.0 gate failed on a half-written line in
// the checkout that the release could never have contained (lessons.md 97).

import { existsSync, statSync } from 'node:fs';
import { dirname, join, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const marker = /(?:^|[\\/])xlide_vscode[\\/]src[\\/]/i;

/** The pinned analyzer's root, or null when nothing is pinned and the checkout next door is read. */
export const analyzerPin = () =>
    process.env.XLIDE_ANALYZER_ROOT ? resolve(process.env.XLIDE_ANALYZER_ROOT) : null;

/** Whether `file` resolves inside the `pin` directory (with a strict path-separator boundary). */
export function isInsidePin(file, pin) {
    const resolvedFile = resolve(file);
    const resolvedPin = resolve(pin);
    const fileKey = process.platform === 'win32' ? resolvedFile.toLowerCase() : resolvedFile;
    const pinKey = process.platform === 'win32' ? resolvedPin.toLowerCase() : resolvedPin;
    if (fileKey === pinKey) {
        return true;
    }
    const prefix = pinKey.endsWith(sep) ? pinKey : `${pinKey}${sep}`;
    return fileKey.startsWith(prefix);
}

/**
 * Where a resolved relative import goes under the pin. `moved: false` when the path is not inside
 * an `xlide_vscode/src`, and nothing moves. `target: null` when the pin has no such file: a broken
 * pin is an error, never a silent fallback to the checkout.
 */
export function pinnedTarget(full, pin) {
    if (isInsidePin(full, pin)) {
        return { moved: false };
    }
    const found = marker.exec(full);
    if (!found) {
        return { moved: false };
    }

    const tail = full
        .slice(found.index + found[0].length)
        .split('\\')
        .join('/');
    for (const candidate of [
        join(pin, tail),
        join(pin, `${tail}.ts`),
        join(pin, tail, 'index.ts'),
    ]) {
        if (existsSync(candidate) && statSync(candidate).isFile()) {
            return { moved: true, target: candidate, tail };
        }
    }

    return { moved: true, target: null, tail };
}

/** An esbuild plugin sending every relative import that lands in `xlide_vscode/src` to the pin. */
export function pinnedAnalyzerPlugin(pin) {
    return {
        name: 'pinned-analyzer',
        setup(build) {
            build.onResolve({ filter: /^\.{1,2}\// }, (args) => {
                const redirect = pinnedTarget(resolve(args.resolveDir, args.path), pin);
                if (!redirect.moved) {
                    return null;
                }

                return redirect.target
                    ? { path: redirect.target }
                    : {
                          errors: [
                              { text: `the pinned analyzer at ${pin} has no ${redirect.tail}` },
                          ],
                      };
            });

            // A pinned analyzer clone carries committed sources only and no node_modules, so bare
            // package imports inside the pin (such as starfallcss/helper via localizationCore.ts)
            // resolve through this repository's ui/editor or the sibling xlide_vscode node_modules,
            // matching check-types.mjs without reading any analyzer source from the working tree.
            build.onResolve({ filter: /^[^./]/ }, async (args) => {
                if (!isInsidePin(args.resolveDir, pin)) {
                    return null;
                }
                for (const dir of [
                    resolve(here, '..', 'ui', 'editor'),
                    resolve(here, '..', '..', 'xlide_vscode'),
                ]) {
                    if (!existsSync(join(dir, 'node_modules'))) {
                        continue;
                    }
                    const resolved = await build.resolve(args.path, {
                        kind: args.kind,
                        resolveDir: dir,
                    });
                    if (resolved.errors.length === 0 && !resolved.external && resolved.path) {
                        return { path: resolved.path };
                    }
                }
                return null;
            });
        },
    };
}

/**
 * What a pinned read actually read, from the paths it loaded: the files that came from the
 * checkout next door (there must be none) and how many came from the pin.
 */
export function readFromPin(paths, pin) {
    const sibling = [];
    let pinned = 0;
    for (const one of paths) {
        if (isInsidePin(one, pin)) {
            pinned += 1;
            continue;
        }
        if (marker.test(one)) {
            sibling.push(one);
        }
    }
    return { sibling, pinned };
}

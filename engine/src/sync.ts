/*
 * Import and export, decided by the COMPANION EDITOR'S OWN CODE.
 *
 * `moduleSyncPlan.ts` is imported straight out of the xlide_vscode checkout, exactly the way the
 * analyzer is. That is the whole point of this file: the decisions that have to agree between the
 * two products, namely what a module's file is called, what kind of module a .cls holds, what counts as
 * a change, which files are stale, are made ONCE, by one implementation, and a fix to it fixes
 * both. Anything in here that reimplemented those decisions would be a second opinion waiting to
 * drift.
 *
 * What it needed to be handed instead of a workbook:
 *
 * Their planner reads modules through a bridge, `bridge.call('readModules', { path, full: true })`,
 * which in the extension opens the .xlsm on disk. Here the workbook is OPEN IN EXCEL and the file
 * on disk is stale by definition, so the shim reads the live project over COM and sends the
 * modules with the request. The stand-in below answers that one call from what arrived. Nothing
 * else about their planner changes, and nothing here touches the workbook file.
 */

import { statSync } from 'node:fs';
import { join } from 'node:path';
import {
    buildExportModuleSyncPlan,
    buildImportModuleSyncPlan,
    type ModuleSyncPlan,
} from '../../../xlide_vscode/src/moduleSyncPlan';
import { engineUiT } from './engineI18n';
import { hostCarriesMsForms } from './hostApp';

/** One module as the shim read it out of the live project. */
export interface SyncLiveModule {
    name: string;
    /** standard, class, document or userform - their planner's own vocabulary. */
    type: string;
    /** The full text INCLUDING the attribute header, so a written file round-trips. */
    source: string;
    documentType?: string;
}

export interface SyncPlanParams {
    direction: 'export' | 'import';
    /** Only ever used as a label and as a lock key; nothing opens it. */
    workbookPath: string;
    folder: string;
    /** exportAll | trueUp, or updateOnly | trueUpStandardClass. */
    mode?: string;
    /** folders (default) or flat. */
    folderLayout?: string;
    modules: SyncLiveModule[];
}

/**
 * The bridge their planner expects, with one call answered from what the shim sent.
 *
 * Deliberately narrow: `readModules` and `readModule` are the only two things the planning path
 * asks for, and answering anything else would be inventing a workbook this process cannot see. An
 * unexpected call throws rather than returning something plausible, so a future version of their
 * code that needs more fails loudly here instead of quietly planning against nothing.
 */
function bridgeOver(modules: SyncLiveModule[]): {
    call: <T>(method: string, params: unknown) => Promise<T>;
} {
    const byName = new Map(modules.map((mod) => [mod.name.toLowerCase(), mod]));

    return {
        call: async <T>(method: string, params: unknown): Promise<T> => {
            if (method === 'readModules') {
                return modules.map((mod) => ({
                    name: mod.name,
                    type: mod.type,
                    documentType: mod.documentType,
                    source: mod.source,
                })) as T;
            }

            if (method === 'readModule') {
                const wanted = String((params as { module?: string })?.module ?? '').toLowerCase();
                const found = byName.get(wanted);
                if (!found) {
                    throw new Error(
                        engineUiT('ui.engine.sync.liveModuleNotFound', { module: wanted }),
                    );
                }

                return { source: found.source } as T;
            }

            throw new Error(
                `module sync asked the project for '${method}', which this host cannot answer: ` +
                    'the project is open in the host application and is read over COM, not from the file.',
            );
        },
    };
}

/**
 * A row whose two sides are the same does not send its comparison down the pipe.
 *
 * The planner draws every row line by line, both texts, both line numbers, with the headers and
 * again without: for a project of 81,795 lines that is some 163,000 comparison entries, and the
 * pipe and the two JSON passes either side of it cost 1,417ms of a 1,710ms plan. Measured 2026-08-09
 * by returning the plan with the comparisons stripped: 1,710ms became 293ms.
 *
 * Only where there is NOTHING TO SHOW. An unchanged row is unchanged because the two texts are
 * equal, and drawing equality line by line produces a screenful that the dialog collapses back to
 * "N identical lines" anyway - which the shim writes from the row's own text, exactly as its
 * built-in planner already does. Every row with a real difference keeps its comparison, drawn by
 * this planner, because that is a picture of a decision and the decisions are theirs.
 */
function withoutPointlessComparisons(plan: ModuleSyncPlan): ModuleSyncPlan {
    const rows = plan as unknown as { items?: { status?: string }[] };
    if (!Array.isArray(rows.items)) {
        return plan;
    }

    return {
        ...plan,
        items: rows.items.map((item) =>
            item.status === 'unchanged' ? { ...item, diff: [], diffWithHeaders: [] } : item,
        ),
    } as ModuleSyncPlan;
}

/**
 * A DELIBERATE FORK from the shared planner (the owner's decision, 2026-08-19 - decision 15 in
 * docs/decisions.md): a .frm whose .frx sits beside it is a CREATE here, not a refusal.
 *
 * Their planner refuses to create a userform from a file because THEIR applier cannot -
 * `moduleSyncPlan.ts` encodes the capabilities of the extension's own import path. The
 * difference is architectural, not a version gap: their applier writes the CLOSED file's
 * container directly (CFB writes), which can never work here - the workbook is open in the
 * host and the file is locked - while this product's applier hands the pair to
 * `VBComponents.Import` on the OPEN project and gets the whole form back - controls, fonts,
 * pictures - a path the designer suite has pinned since 2026-08-16. The one-brain design is
 * for what a sync MEANS; what an applier can DO was never rightly the planner's to decide.
 * (The refusal reached us when the engine was rebuilt against xlide_vscode 4.0.0, whose #21
 * classifies .frm as userform; the older engine binary predated that. Caught by the suite
 * going 431/6 - 2026-08-19, hunt round three.)
 *
 * The fork is deliberately narrow: import direction, a `skipping-import` row, a `.frm` file,
 * and the sidecar PRESENT in the folder. A .frm alone stays refused - the VBE would fail it
 * with less to say than the planner's warning already says - and document modules stay refused
 * everywhere, because no applier can conjure ThisWorkbook from a file. If upstream ships a
 * caller-declared capability (asked as xlide_vscode#27), the MECHANISM switches to it and this
 * shape-coupled layer goes away; the behavior stays either way. The suite's form-sync rows are
 * the drift tripwire, and they have fired within a day both times the row shape moved.
 */
function withFormPairsCreatable(plan: ModuleSyncPlan, folder: string): ModuleSyncPlan {
    // And narrower still than the shape below: only where the host's VBE carries MSForms at
    // all. In Access there are no UserForms - `VBComponents.Import` of a .frm can only fail -
    // so the planner's refusal is the truth there and the promotion would offer a create that
    // cannot happen (the owner, 2026-08-19: no surface offers adding a userform in Access).
    if (!hostCarriesMsForms()) {
        return plan;
    }

    const rows = plan as unknown as {
        items?: {
            status?: string;
            /** The planner's own field for the file inside the folder. */
            relativeName?: string;
            moduleName?: string;
            checked?: boolean;
            warning?: string;
            detail?: string;
            unsupportedDirectCreation?: boolean;
            rightTitle?: string;
            leftRawCode?: string;
            folderMismatch?: boolean;
            diskFolder?: string;
            annotatedFolder?: string;
        }[];
        warnings?: string[];
    };
    if (!Array.isArray(rows.items)) {
        return plan;
    }

    const promotedWarnings = new Set<string>();
    const promotedModules = new Set<string>();
    const items = rows.items.map((item) => {
        const file = (item.relativeName ?? '').replace(/\\/g, '/');
        if (item.status !== 'skipping-import' || !/\.frm$/i.test(file)) {
            return item;
        }

        const isExistingFile = (path: string): boolean => {
            try {
                return statSync(path).isFile();
            } catch {
                return false;
            }
        };

        const raw = item.leftRawCode ?? '';
        const firstAttr = /^[ \t]*Attribute[ \t]+VB_/im.exec(raw);
        const designerHeader = firstAttr ? raw.slice(0, firstAttr.index) : raw;
        const blobMatch = /OleObjectBlob\s*=\s*"([^"]+)"/i.exec(designerHeader);
        if (blobMatch) {
            const named = blobMatch[1]!.replace(/\\/g, '/').split('/').pop() ?? '';
            if (!named || named === '.' || named === '..') {
                return item;
            }
            const dir = file.includes('/') ? file.slice(0, file.lastIndexOf('/')) : '';
            const sidecarPath = dir ? join(folder, dir, named) : join(folder, named);
            if (!isExistingFile(sidecarPath)) {
                return item;
            }
        } else if (!raw) {
            const sidecar = `${file.slice(0, -'.frm'.length)}.frx`;
            if (!isExistingFile(join(folder, sidecar))) {
                return item;
            }
        }

        if (item.warning) {
            promotedWarnings.add(item.warning);
        }
        if (item.moduleName) {
            promotedModules.add(item.moduleName.toLowerCase());
        }

        const preservedWarning = item.folderMismatch
            ? engineUiT('ui.engine.sync.folderMismatch', {
                  diskFolder: item.diskFolder || engineUiT('ui.engine.sync.rootFolder'),
                  annotatedFolder: item.annotatedFolder || engineUiT('ui.engine.sync.noneFolder'),
              })
            : undefined;

        return {
            ...item,
            status: 'will-create',
            checked: true,
            warning: preservedWarning,
            detail: engineUiT('ui.engine.sync.willCreate'),
            unsupportedDirectCreation: false,
            rightTitle: engineUiT('ui.engine.sync.fileWillCreateTitle', {
                name: item.moduleName ?? file,
            }),
        };
    });

    const warnings =
        Array.isArray(rows.warnings) && (promotedWarnings.size > 0 || promotedModules.size > 0)
            ? rows.warnings.filter((warning) => {
                  if (promotedWarnings.has(warning)) {
                      return false;
                  }
                  const colon = warning.indexOf(':');
                  if (
                      colon > 0 &&
                      promotedModules.has(warning.slice(0, colon).trim().toLowerCase())
                  ) {
                      return false;
                  }
                  return true;
              })
            : rows.warnings;

    return {
        ...plan,
        items,
        ...(warnings !== undefined ? { warnings } : {}),
    } as ModuleSyncPlan;
}

/** Works out what an import or export would do, using the companion editor's own planner. */
export async function syncPlan(params: SyncPlanParams): Promise<ModuleSyncPlan> {
    const bridge = bridgeOver(params.modules) as never;

    // `projectPath` is the planner's name for it since the analyzer's 6.0.0 rename (a VB6
    // project is not a workbook); `workbookPath` stays ours, because it is the name on this
    // engine's own wire and the shim sends it.
    const folderLayout = params.folderLayout === 'flat' ? 'flat' : 'folders';
    const plan =
        params.direction === 'import'
            ? withFormPairsCreatable(
                  await buildImportModuleSyncPlan(bridge, {
                      projectPath: params.workbookPath,
                      importFolder: params.folder,
                      importMode:
                          params.mode === 'trueUpStandardClass'
                              ? 'trueUpStandardClass'
                              : 'updateOnly',
                      folderPathSource: 'session',
                      importModeSource: 'session',
                      folderLayout,
                  } as Parameters<typeof buildImportModuleSyncPlan>[1]),
                  params.folder,
              )
            : await buildExportModuleSyncPlan(bridge, {
                  projectPath: params.workbookPath,
                  exportFolder: params.folder,
                  exportMode: params.mode === 'trueUp' ? 'trueUp' : 'exportAll',
                  folderPathSource: 'session',
                  exportModeSource: 'session',
                  folderLayout,
              } as Parameters<typeof buildExportModuleSyncPlan>[1]);

    return withoutPointlessComparisons(plan);
}

/*
 * Isolated live Excel test runner with an invariant CLI command shape (`node tools\harness\run-live.mjs`).
 *
 * Copies `artifacts\fixtures\DebugFixture.xlsm` into a disposable temp folder, sets an isolated
 * `XLIDE_TEST_PREFERENCES_ROOT`, snapshots existing `EXCEL` PIDs so user-opened Excel windows are
 * never touched, launches a separate Excel instance via `Start-Excel.ps1 -Separate`, runs each
 * target suite with `XLIDE_PID` aimed strictly at the newly spawned PID, and cleans up only that
 * spawned PID and temp folder on exit.
 *
 * Target suites come from CLI arguments (`node tools\harness\run-live.mjs locals-hidden-rows.mjs`)
 * or, when omitted, from `artifacts\live-suites.txt` (one suite filename per line) so automated
 * runs keep an identical prefix-matchable command across sessions.
 */

import { execFileSync, spawnSync } from "node:child_process";
import {
  copyFileSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { basename } from "node:path";
import { fileURLToPath } from "node:url";

const harnessUrl = new URL("./", import.meta.url);
const repoUrl = new URL("../../", import.meta.url);
const harnessDir = fileURLToPath(harnessUrl);
const repoRoot = fileURLToPath(repoUrl);
const defaultSuitesFile = fileURLToPath(
  new URL("../../artifacts/live-suites.txt", import.meta.url),
);
const fixtureSrc = fileURLToPath(
  new URL("../../artifacts/fixtures/DebugFixture.xlsm", import.meta.url),
);
const startExcelScript = fileURLToPath(
  new URL("./Start-Excel.ps1", import.meta.url),
);

const knownHarnessScripts = new Map(
  readdirSync(harnessDir)
    .filter((file) => file.endsWith(".mjs") && file !== "run-live.mjs")
    .map((file) => [
      file.toLowerCase(),
      fileURLToPath(new URL(`./${file}`, import.meta.url)),
    ]),
);

let rawEntries = process.argv
  .slice(2)
  .map((s) => s.trim())
  .filter(Boolean);
if (rawEntries.length === 0) {
  if (!existsSync(defaultSuitesFile)) {
    console.error(
      `No suite arguments given and ${defaultSuitesFile} does not exist.`,
    );
    process.exit(2);
  }
  rawEntries = readFileSync(defaultSuitesFile, "utf8")
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0 && !line.startsWith("#"));
}
if (rawEntries.length === 0) {
  console.error("No live suites specified.");
  process.exit(2);
}

if (!existsSync(fixtureSrc)) {
  console.error(`Missing fixture: ${fixtureSrc}`);
  process.exit(2);
}

function resolveKnownSuite(token) {
  const key = basename(token).toLowerCase();
  const resolved = knownHarnessScripts.get(key);
  if (!resolved) {
    throw new Error(
      `Unknown harness suite '${token}' (must be an .mjs file in tools/harness).`,
    );
  }
  return resolved;
}

function listExcelPids() {
  const out = execFileSync(
    "powershell.exe",
    [
      "-NoProfile",
      "-NonInteractive",
      "-Command",
      "@(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id) -join ','",
    ],
    { encoding: "utf8" },
  ).trim();
  if (!out) return [];
  return out
    .split(",")
    .map((s) => Number(s.trim()))
    .filter((n) => Number.isInteger(n) && n > 0);
}

function stopSpawnedExcelPids(pids) {
  const safePids = pids.filter((n) => Number.isInteger(n) && n > 0);
  if (safePids.length === 0) return;
  const pidList = safePids.join(",");
  execFileSync(
    "powershell.exe",
    [
      "-NoProfile",
      "-NonInteractive",
      "-Command",
      `foreach ($p in @(${pidList})) { $proc = Get-Process -Id $p -ErrorAction SilentlyContinue; if ($proc) { try { $proc.CloseMainWindow() | Out-Null } catch {}; Start-Sleep -Milliseconds 500; Stop-Process -Id $p -Force -ErrorAction SilentlyContinue } }`,
    ],
    { stdio: "inherit" },
  );
}

const tempDirUrl = new URL(
  `file:///${mkdtempSync(`${tmpdir()}\\xlide-live-`).replace(/\\/g, "/")}/`,
);
const tempDir = fileURLToPath(tempDirUrl);
const prefsDir = fileURLToPath(new URL("./prefs", tempDirUrl));
const tempBook = fileURLToPath(new URL("./DebugFixture.xlsm", tempDirUrl));
mkdirSync(prefsDir, { recursive: true });
copyFileSync(fixtureSrc, tempBook);

const beforePids = new Set(listExcelPids());
let spawnedPids = [];
let failed = false;

try {
  const childEnv = {
    ...process.env,
    XLIDE_TEST_PREFERENCES_ROOT: prefsDir,
  };

  console.log(
    `Starting disposable Excel on ${tempBook} (isolated prefs: ${prefsDir})...`,
  );
  const startRes = spawnSync(
    "powershell.exe",
    [
      "-NoProfile",
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      startExcelScript,
      "-Workbook",
      tempBook,
      "-Separate",
    ],
    { cwd: repoRoot, env: childEnv, stdio: "inherit" },
  );
  if (startRes.status !== 0) {
    throw new Error(`Start-Excel.ps1 exited with ${startRes.status}`);
  }

  spawnedPids = listExcelPids().filter((pid) => !beforePids.has(pid));
  if (spawnedPids.length === 0) {
    throw new Error("Could not identify newly spawned Excel PID.");
  }
  const targetPid = String(spawnedPids[0]);
  childEnv.XLIDE_PID = targetPid;
  console.log(
    `Aimed XLIDE_PID=${targetPid} (spawned PIDs: ${spawnedPids.join(", ")})`,
  );

  for (const entry of rawEntries) {
    const tokens = entry.split(/\s+/).filter(Boolean);
    const scriptPath = resolveKnownSuite(tokens[0]);
    const scriptArgs = tokens.slice(1).filter((arg) => /^[\w.-]+$/.test(arg));
    console.log(`\n==================== RUNNING ${entry} ====================`);
    const res = spawnSync(process.execPath, [scriptPath, ...scriptArgs], {
      cwd: repoRoot,
      env: childEnv,
      stdio: "inherit",
    });
    if (res.status !== 0) {
      console.log(`FAILED (${res.status}): ${entry}`);
      failed = true;
    } else {
      console.log(`PASSED: ${entry}`);
    }
  }
} finally {
  if (spawnedPids.length > 0) {
    console.log(`Stopping harness Excel PID(s): ${spawnedPids.join(", ")}...`);
    try {
      stopSpawnedExcelPids(spawnedPids);
    } catch {}
  }
  try {
    rmSync(tempDir, { recursive: true, force: true });
  } catch {}
}

process.exit(failed ? 1 : 0);

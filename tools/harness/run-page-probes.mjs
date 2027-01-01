/*
 * Runs headless browser probe suites under tools/harness/ in a bounded parallel pool.
 * Used by CI (sharded page-probes job) and local verification so new headless probes run automatically.
 *
 * Options:
 *   --include-audits       Also include `i18n-completeness-probe.mjs` and `starfall-ui-audit.mjs`.
 *   --shard <index>/<total>  Run deterministic 1-indexed shard (e.g. `--shard 1/3`).
 */
import { spawn } from "node:child_process";
import { existsSync, readdirSync } from "node:fs";
import { availableParallelism } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const EXTRA_AUDIT_PROBES = ["i18n-completeness-probe.mjs", "starfall-ui-audit.mjs"];

// Place slower Chromium probes first so round-robin sharding spreads them evenly across runners.
const HEAVY_PROBES_FIRST = [
  "custom-hotkeys-page-probe.mjs",
  "i18n-completeness-probe.mjs",
  "folders-page-probe.mjs",
  "starfall-ui-audit.mjs",
  "hover-popup-page-probe.mjs",
  "select-case-indent-page-probe.mjs",
  "line-continuation-completion-page-probe.mjs",
  "wrapped-params-indent-page-probe.mjs",
  "localization-page-probe.mjs",
  "word-navigation-page-probe.mjs",
];

let includeAudits = false;
let shardIndex = 1;
let shardTotal = 1;

const args = process.argv.slice(2);
for (let i = 0; i < args.length; i++) {
  if (args[i] === "--include-audits") {
    includeAudits = true;
  } else if (args[i] === "--shard") {
    const raw = args[++i] ?? "";
    const match = /^(\d+)\/(\d+)$/.exec(raw);
    if (!match) {
      console.error(`Invalid --shard value "${raw}". Expected "<index>/<total>" (e.g. "1/3").`);
      process.exit(2);
    }
    shardIndex = Number(match[1]);
    shardTotal = Number(match[2]);
    if (shardTotal < 1 || shardIndex < 1 || shardIndex > shardTotal) {
      console.error(`Shard out of range: ${shardIndex}/${shardTotal}.`);
      process.exit(2);
    }
  } else {
    console.error(`Unknown argument: ${args[i]}`);
    process.exit(2);
  }
}

const discovered = new Set(
  readdirSync(here)
    .filter((name) => name.endsWith("-page-probe.mjs"))
    .sort(),
);

if (includeAudits) {
  for (const auditProbe of EXTRA_AUDIT_PROBES) {
    if (!existsSync(path.join(here, auditProbe))) {
      console.error(`Missing expected audit probe: ${auditProbe}`);
      process.exit(1);
    }
    discovered.add(auditProbe);
  }
}

if (discovered.size === 0) {
  console.error("No *-page-probe.mjs suites found in tools/harness.");
  process.exit(1);
}

const orderedAll = [
  ...HEAVY_PROBES_FIRST.filter((name) => discovered.has(name)),
  ...[...discovered].filter((name) => !HEAVY_PROBES_FIRST.includes(name)).sort(),
];

const probes =
  shardTotal === 1
    ? orderedAll
    : orderedAll.filter((_, idx) => idx % shardTotal === shardIndex - 1);

if (probes.length === 0) {
  console.log(`Headless page probe shard ${shardIndex}/${shardTotal}: 0 probes assigned.`);
  process.exit(0);
}

console.log(
  `Running headless page probe shard ${shardIndex}/${shardTotal}: ${probes.length}/${orderedAll.length} probe(s): ${probes.join(", ")}`,
);

const concurrency = Math.max(1, Math.min(3, availableParallelism()));
const queue = [...probes];
const failures = [];

function runProbe(fileName) {
  return new Promise((resolve) => {
    const started = Date.now();
    const child = spawn(process.execPath, [path.join(here, fileName)], {
      stdio: ["ignore", "pipe", "pipe"],
    });

    let output = "";
    child.stdout.on("data", (chunk) => {
      output += chunk;
    });
    child.stderr.on("data", (chunk) => {
      output += chunk;
    });

    child.on("error", (err) => {
      const elapsed = ((Date.now() - started) / 1000).toFixed(1);
      console.error(`FAIL ${fileName} (${elapsed}s): ${err.message}`);
      failures.push(fileName);
      resolve();
    });

    child.on("close", (code) => {
      const elapsed = ((Date.now() - started) / 1000).toFixed(1);
      if (code === 0) {
        console.log(`PASS ${fileName} (${elapsed}s)`);
      } else {
        console.error(`FAIL ${fileName} (exit ${code}, ${elapsed}s)\n${output}`);
        failures.push(fileName);
      }
      resolve();
    });
  });
}

async function worker() {
  while (queue.length > 0) {
    const next = queue.shift();
    if (next) {
      await runProbe(next);
    }
  }
}

await Promise.all(Array.from({ length: Math.min(concurrency, probes.length) }, () => worker()));

if (failures.length > 0) {
  console.error(
    `Headless page probe shard ${shardIndex}/${shardTotal} failed: ${failures.join(", ")}`,
  );
  process.exit(1);
}

console.log(
  `Headless page probe shard ${shardIndex}/${shardTotal} passed (${probes.length}/${orderedAll.length} probes).`,
);

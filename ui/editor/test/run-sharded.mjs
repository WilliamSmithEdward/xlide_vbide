/*
 * Sharded parallel runner for ui/editor unit test suites (`test/*.mjs`).
 * Reads the exact ordered suite list from `package.json` `scripts.test` so
 * `npm test` remains the single source of truth, and runs either all suites or
 * one deterministic round-robin shard (`--shard <index>/<total>`, 1-indexed).
 */

import { spawn } from "node:child_process";
import { readFileSync } from "node:fs";
import { availableParallelism } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const editorRoot = path.resolve(here, "..");
const pkg = JSON.parse(readFileSync(path.join(editorRoot, "package.json"), "utf8"));
const testScript = String(pkg?.scripts?.test ?? "");

const allSuites = [...testScript.matchAll(/\bnode\s+(test\/[A-Za-z0-9._-]+\.mjs)\b/g)].map(
  (m) => m[1],
);

if (allSuites.length === 0) {
  console.error("Could not parse any test/*.mjs suites from package.json scripts.test.");
  process.exit(1);
}

let shardIndex = 1;
let shardTotal = 1;
const args = process.argv.slice(2);
for (let i = 0; i < args.length; i++) {
  if (args[i] === "--shard") {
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

const suites =
  shardTotal === 1 ? allSuites : allSuites.filter((_, idx) => idx % shardTotal === shardIndex - 1);

if (suites.length === 0) {
  console.log(`Shard ${shardIndex}/${shardTotal}: 0 suites assigned.`);
  process.exit(0);
}

console.log(
  `Running editor test shard ${shardIndex}/${shardTotal}: ${suites.length}/${allSuites.length} suite(s).`,
);

const concurrency = Math.max(1, Math.min(4, availableParallelism()));
const queue = [...suites];
const failures = [];

function runSuite(relPath) {
  return new Promise((resolve) => {
    const started = Date.now();
    const child = spawn(process.execPath, [relPath], {
      cwd: editorRoot,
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
      console.error(`FAIL ${relPath} (${elapsed}s): ${err.message}`);
      failures.push(relPath);
      resolve();
    });

    child.on("close", (code) => {
      const elapsed = ((Date.now() - started) / 1000).toFixed(1);
      if (code === 0) {
        console.log(`PASS ${relPath} (${elapsed}s)`);
      } else {
        console.error(`FAIL ${relPath} (exit ${code}, ${elapsed}s)\n${output}`);
        failures.push(relPath);
      }
      resolve();
    });
  });
}

async function worker() {
  while (queue.length > 0) {
    const next = queue.shift();
    if (next) {
      await runSuite(next);
    }
  }
}

await Promise.all(Array.from({ length: Math.min(concurrency, suites.length) }, () => worker()));

if (failures.length > 0) {
  console.error(
    `Editor test shard ${shardIndex}/${shardTotal} failed (${failures.length}): ${failures.join(", ")}`,
  );
  process.exit(1);
}

console.log(
  `Editor test shard ${shardIndex}/${shardTotal} passed (${suites.length}/${allSuites.length} suites).`,
);

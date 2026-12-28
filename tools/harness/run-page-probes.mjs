/*
 * Runs every headless *-page-probe.mjs suite under tools/harness/ in a bounded parallel pool.
 * Used by CI (page-probes job) and local verification so new headless probes run automatically.
 */
import { spawn } from "node:child_process";
import { readdirSync } from "node:fs";
import { availableParallelism } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const probes = readdirSync(here)
  .filter((name) => name.endsWith("-page-probe.mjs"))
  .sort();

if (probes.length === 0) {
  console.error("No *-page-probe.mjs suites found in tools/harness.");
  process.exit(1);
}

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
  console.error(`Headless page probe(s) failed: ${failures.join(", ")}`);
  process.exit(1);
}

console.log(`All ${probes.length} headless page probes passed.`);

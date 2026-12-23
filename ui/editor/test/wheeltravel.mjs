// Ctrl+wheel zoom steps by travel, not by event - tested by calling the rule.
//
// A step for every wheel event was right for a mouse, one event a notch, and wrong for a
// touchpad: a pinch arrives as dozens of events a few pixels each, and the zoom ran from 100% to
// an end of its range in one gesture. These pin that a notch is still a step, that a pinch
// steps by how far the fingers moved, and that turning round or pausing starts over.

import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

const scratch = await mkdtemp(path.join(tmpdir(), "xlide-wheeltravel-"));
const compiled = path.join(scratch, "wheeltravel.mjs");

await build({
  entryPoints: [path.join(root, "src", "wheeltravel.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

const { wheelStepper, TRAVEL_FOR_STEP, GESTURE_GAP_MS } = await import(
  pathToFileURL(compiled).href
);

const checks = [];
function check(name, fn) {
  checks.push({ name, fn });
}

/** The steps a run of pixel deltas makes, each event `every` milliseconds after the last. */
function stepsOf(deltas, { every = 8, mode = 0, stepper = wheelStepper(), from = 1000 } = {}) {
  return deltas.map((deltaY, index) =>
    stepper({ deltaY, deltaMode: mode, timeStamp: from + index * every }),
  );
}

const sum = (steps) => steps.reduce((total, one) => total + one, 0);

check("a mouse wheel steps once on every notch, up and down", () => {
  assert.deepEqual(stepsOf([-100, -100, -100], { every: 150 }), [-1, -1, -1]);
  assert.deepEqual(stepsOf([100, 100], { every: 150 }), [1, 1]);
});

check("a notch at 120, and a slow one a second apart, are still a step each", () => {
  assert.deepEqual(stepsOf([-120, -120], { every: 1000 }), [-1, -1]);
});

check("a pinch of sixty small events is a few steps, not sixty", () => {
  const steps = stepsOf(Array.from({ length: 60 }, () => -4));
  assert.equal(sum(steps), -Math.floor((60 * 4) / TRAVEL_FOR_STEP));
  assert.ok(steps.filter((one) => one !== 0).length <= 4, JSON.stringify(steps));
});

check("travel short of a step does nothing", () => {
  assert.equal(sum(stepsOf([-10, -10, -10])), 0);
});

check("turning round starts the count again", () => {
  const stepper = wheelStepper();
  assert.equal(sum(stepsOf([-50], { stepper })), 0);
  // Fifty the other way: not a step down, and the fifty up is forgotten.
  assert.equal(sum(stepsOf([50], { stepper, from: 1010 })), 0);
  assert.equal(sum(stepsOf([20], { stepper, from: 1020 })), 1);
});

check("a pause starts the count again", () => {
  const stepper = wheelStepper();
  assert.equal(sum(stepsOf([-50], { stepper })), 0);
  assert.equal(sum(stepsOf([-50], { stepper, from: 1000 + GESTURE_GAP_MS + 1 })), 0);
});

check("a line or a page of delta is a whole step, whatever its size", () => {
  assert.deepEqual(stepsOf([-3, 3, 1], { mode: 1, every: 150 }), [-1, 1, 1]);
  assert.deepEqual(stepsOf([-1], { mode: 2 }), [-1]);
});

check("no delta, or one that is not a number, is no step and does not throw", () => {
  assert.deepEqual(stepsOf([0, Number.NaN, Number.POSITIVE_INFINITY]), [0, 0, 0]);
});

let passed = 0;
for (const { name, fn } of checks) {
  try {
    fn();
    passed += 1;
    console.log(`  ok    ${name}`);
  } catch (error) {
    console.log(`  FAIL  ${name}\n        ${error.message}`);
  }
}

await rm(scratch, { recursive: true, force: true });

console.log(`\nwheeltravel: ${passed}/${checks.length} passed`);
process.exit(passed === checks.length ? 0 : 1);

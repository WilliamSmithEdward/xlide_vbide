import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const wq = await importTsModule("src/welcomequeue.ts");

const tick = () => new Promise((resolve) => setTimeout(resolve, 10));

// 1. Empty queue completes immediately without staying active.
{
  let completed = 0;
  const q = wq.createStartupWelcomeQueue([], {
    onComplete: () => {
      completed += 1;
    },
  });
  q.start();
  assert.equal(completed, 1);
  assert.equal(q.active(), false);
  assert.equal(q.pendingCount(), 0);
}
console.log("ok   empty startup welcome queue completes cleanly");

// 2. Single popup omits the step indicator badge.
{
  const seen = [];
  let completed = 0;
  let closeStep = null;
  const q = wq.createStartupWelcomeQueue(
    [
      {
        id: "codeStyle",
        open: (ctx) => {
          seen.push({ id: "codeStyle", step: ctx.step });
          closeStep = ctx.done;
        },
      },
    ],
    { onComplete: () => (completed += 1) },
  );
  q.start();
  assert.deepEqual(seen, [{ id: "codeStyle", step: undefined }]);
  assert.equal(q.active(), true);
  assert.equal(q.pendingCount(), 0);
  closeStep();
  // Calling done() twice is a safe no-op.
  closeStep();
  assert.equal(completed, 1);
  assert.equal(q.active(), false);
}
console.log("ok   single startup popup omits step counter and guards duplicate done()");

// 3. Two popups run strictly sequentially with 1/2 -> 2/2 and wait for async language load between steps.
{
  const events = [];
  let closeFirst = null;
  let closeSecond = null;
  let resolveLang = null;
  const langLoad = new Promise((resolve) => {
    resolveLang = resolve;
  });

  const q = wq.createStartupWelcomeQueue(
    [
      {
        id: "language",
        open: (ctx) => {
          events.push({ open: "language", step: ctx.step });
          closeFirst = () => ctx.done({ waitBeforeNext: langLoad });
        },
      },
      {
        id: "codeStyle",
        open: (ctx) => {
          events.push({ open: "codeStyle", step: ctx.step });
          closeSecond = () => ctx.done();
        },
      },
    ],
    { onComplete: () => events.push({ complete: true }) },
  );

  q.start();
  assert.equal(events.length, 1);
  assert.deepEqual(events[0], { open: "language", step: { current: 1, total: 2 } });
  assert.equal(q.pendingCount(), 1);

  // Close Language popup while locale fetch is still pending: Code Style must NOT open yet.
  closeFirst();
  await tick();
  assert.equal(events.length, 1);

  // Resolve locale fetch: Code Style now opens as 2/2.
  resolveLang("ja");
  await tick();
  assert.equal(events.length, 2);
  assert.deepEqual(events[1], { open: "codeStyle", step: { current: 2, total: 2 } });
  assert.equal(q.pendingCount(), 0);

  closeSecond();
  assert.deepEqual(events[2], { complete: true });
  assert.equal(q.active(), false);
}
console.log("ok   two popups sequence 1/2 -> 2/2 and wait for async language load between steps");

// 4. waitBeforeFirst delays opening step 1 until initial locale pack resolves.
{
  let opened = false;
  let releaseInit = null;
  const initPromise = new Promise((resolve) => {
    releaseInit = resolve;
  });
  const q = wq.createStartupWelcomeQueue(
    [
      {
        id: "codeStyle",
        open: (ctx) => {
          opened = true;
          ctx.done();
        },
      },
    ],
    { waitBeforeFirst: initPromise },
  );
  q.start();
  await tick();
  assert.equal(opened, false);
  releaseInit("ar");
  await tick();
  assert.equal(opened, true);
}
console.log("ok   waitBeforeFirst delays first startup popup until initial locale load finishes");

// 5. hasBlockingModal prevents stacking a queued popup on top of a user-opened modal.
{
  let secondOpened = false;
  let modalBlocking = false;
  let closeFirst = null;
  const q = wq.createStartupWelcomeQueue(
    [
      {
        id: "language",
        open: (ctx) => {
          closeFirst = () => ctx.done();
        },
      },
      {
        id: "codeStyle",
        open: () => {
          secondOpened = true;
        },
      },
    ],
    { hasBlockingModal: () => modalBlocking },
  );
  q.start();
  modalBlocking = true;
  closeFirst();
  await tick();
  assert.equal(secondOpened, false);
  assert.equal(q.active(), false);
}
console.log("ok   hasBlockingModal prevents clobbering another open modal");

// 6. cancelActiveWelcomeQueue aborts pending steps (used when harness calls closeDialogs).
{
  let secondOpened = false;
  let completed = 0;
  let closeFirst = null;
  const q = wq.createStartupWelcomeQueue(
    [
      {
        id: "language",
        open: (ctx) => {
          closeFirst = () => ctx.done();
        },
      },
      {
        id: "codeStyle",
        open: () => {
          secondOpened = true;
        },
      },
    ],
    { onComplete: () => (completed += 1) },
  );
  q.start();
  wq.cancelActiveWelcomeQueue();
  closeFirst();
  await tick();
  assert.equal(secondOpened, false);
  assert.equal(completed, 0);
  assert.equal(q.active(), false);
  assert.equal(q.pendingCount(), 0);
}
console.log("ok   cancelActiveWelcomeQueue cancels remaining queued popups cleanly");

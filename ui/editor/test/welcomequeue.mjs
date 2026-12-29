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

// Helper: minimal fake modal stack mirroring modal.ts microtask idle notifications.
function createFakeModalStack() {
  const stack = [];
  const idleListeners = new Set();
  let idleScheduled = false;
  let maxConcurrent = 0;

  const scheduleIdle = () => {
    if (idleScheduled || idleListeners.size === 0) return;
    idleScheduled = true;
    queueMicrotask(() => {
      idleScheduled = false;
      if (stack.length > 0) return;
      for (const cb of [...idleListeners]) {
        if (stack.length > 0) break;
        cb();
      }
    });
  };

  return {
    open(id, closed) {
      const entry = { id, closed, open: true };
      stack.push(entry);
      if (stack.length > maxConcurrent) maxConcurrent = stack.length;
      return () => {
        if (!entry.open) return;
        entry.open = false;
        const idx = stack.lastIndexOf(entry);
        if (idx >= 0) stack.splice(idx, 1);
        entry.closed?.();
        if (stack.length === 0) scheduleIdle();
      };
    },
    hasOpenModal: () => stack.length > 0,
    isOpen: (id) => stack.some((e) => e.id === id),
    ids: () => stack.map((e) => e.id),
    maxConcurrent: () => maxConcurrent,
    onAllModalsClosed: (cb) => {
      idleListeners.add(cb);
      return () => idleListeners.delete(cb);
    },
  };
}

const ud = await importTsModule("src/updatedialog.ts");

function createTestHarness() {
  const modals = createFakeModalStack();
  let phase = "idle";
  let updateOpens = 0;
  let closeUpdate = null;
  let redraws = 0;
  const openLog = [];

  const coordinator = ud.createUpdateNotificationCoordinator({
    getPhase: () => phase,
    isCardOpen: () => modals.isOpen("update-card"),
    isQueueActive: () => wq.isStartupWelcomeQueueActive(),
    enqueueStep: (step) => wq.enqueueActiveWelcomeStep(step),
    hasOpenModal: () => modals.hasOpenModal(),
    onAllModalsClosed: (cb) => modals.onAllModalsClosed(cb),
    openDialog: (closed) => {
      updateOpens += 1;
      openLog.push("update-card");
      closeUpdate = modals.open("update-card", () => {
        closeUpdate = null;
        closed?.();
      });
    },
  });
  const disposeCancel = wq.registerWelcomeQueueCancelListener(() => coordinator.clearDeferred());

  return {
    modals,
    coordinator,
    openLog,
    get updateOpens() {
      return updateOpens;
    },
    get redraws() {
      return redraws;
    },
    closeUpdate() {
      closeUpdate?.();
    },
    sendUpdate(nextPhase, open, manual = false) {
      phase = nextPhase;
      coordinator.onHostUpdate({ phase: nextPhase, manual }, open, () => {
        redraws += 1;
      });
    },
    cleanup() {
      wq.cancelActiveWelcomeQueue();
      disposeCancel();
    },
  };
}

// 7. Delayed auto-update arriving during Step 1 queues at tail, preserves 1/2 -> 2/2, never stacks.
{
  const h = createTestHarness();
  try {
    const stepsSeen = [];
    let closeLang = null;
    let closeStyle = null;
    let completed = 0;

    const q = wq.createStartupWelcomeQueue(
      [
        {
          id: "language",
          open: (ctx) => {
            stepsSeen.push({ id: "language", step: ctx.step });
            closeLang = h.modals.open("language-welcome-card", () => ctx.done());
          },
        },
        {
          id: "codeStyle",
          open: (ctx) => {
            stepsSeen.push({ id: "codeStyle", step: ctx.step });
            closeStyle = h.modals.open("codestyle-welcome-card", () => ctx.done());
          },
        },
      ],
      {
        hasBlockingModal: () => h.modals.hasOpenModal(),
        waitForModalsClosed: (cb) => h.modals.onAllModalsClosed(cb),
        onComplete: () => (completed += 1),
      },
    );

    q.start();
    assert.deepEqual(h.modals.ids(), ["language-welcome-card"]);
    assert.deepEqual(stepsSeen[0], { id: "language", step: { current: 1, total: 2 } });

    // Network update check resolves while Language welcome is standing.
    h.sendUpdate("available", true, false);
    assert.equal(h.updateOpens, 0);
    assert.equal(h.coordinator.hasDeferred(), true);
    assert.deepEqual(h.modals.ids(), ["language-welcome-card"]);

    // Duplicate automatic notification while still queued is deduplicated.
    h.sendUpdate("available", true, false);
    assert.equal(q.pendingCount(), 2); // codeStyle + update-available

    closeLang();
    await tick();
    assert.deepEqual(stepsSeen[1], { id: "codeStyle", step: { current: 2, total: 2 } });
    assert.deepEqual(h.modals.ids(), ["codestyle-welcome-card"]);
    assert.equal(h.updateOpens, 0);

    closeStyle();
    await tick();
    assert.equal(h.updateOpens, 1);
    assert.deepEqual(h.modals.ids(), ["update-card"]);
    assert.equal(h.coordinator.hasDeferred(), false);
    assert.equal(completed, 0);

    h.closeUpdate();
    await tick();
    assert.equal(completed, 1);
    assert.equal(h.modals.maxConcurrent(), 1);
    assert.equal(q.active(), false);
  } finally {
    h.cleanup();
  }
}
console.log(
  "ok   delayed auto-update during Step 1 preserves 1/2 -> 2/2 and opens at tail without stacking",
);

// 8. Delayed auto-update arriving mid-locale-load between Step 1 and Step 2 never drops Step 2.
{
  const h = createTestHarness();
  try {
    let closeLang = null;
    let closeStyle = null;
    let resolveLocale = null;
    const localeLoad = new Promise((r) => {
      resolveLocale = r;
    });
    const order = [];

    const q = wq.createStartupWelcomeQueue(
      [
        {
          id: "language",
          open: (ctx) => {
            order.push("language");
            closeLang = h.modals.open("language-welcome-card", () =>
              ctx.done({ waitBeforeNext: localeLoad }),
            );
          },
        },
        {
          id: "codeStyle",
          open: (ctx) => {
            order.push("codeStyle");
            closeStyle = h.modals.open("codestyle-welcome-card", () => ctx.done());
          },
        },
      ],
      {
        hasBlockingModal: () => h.modals.hasOpenModal(),
        waitForModalsClosed: (cb) => h.modals.onAllModalsClosed(cb),
      },
    );

    q.start();
    closeLang();
    await tick();
    assert.equal(h.modals.hasOpenModal(), false);
    assert.equal(wq.isStartupWelcomeQueueActive(), true);

    // Update check arrives in the exact window while locale pack is fetching.
    h.sendUpdate("available", true, false);
    assert.equal(h.updateOpens, 0);
    assert.equal(h.modals.hasOpenModal(), false);

    resolveLocale("ja");
    await tick();
    assert.deepEqual(order, ["language", "codeStyle"]);
    assert.deepEqual(h.modals.ids(), ["codestyle-welcome-card"]);

    closeStyle();
    await tick();
    assert.equal(h.updateOpens, 1);
    assert.deepEqual(h.modals.ids(), ["update-card"]);
    assert.equal(h.modals.maxConcurrent(), 1);
    h.closeUpdate();
  } finally {
    h.cleanup();
  }
}
console.log("ok   delayed auto-update mid-locale-load does not drop Step 2 or stack");

// 9. Delayed auto-update arriving while Code Style Studio (launched from welcome) is open waits until it closes.
{
  const h = createTestHarness();
  try {
    let closeWelcome = null;
    let closeStudio = null;

    const q = wq.createStartupWelcomeQueue(
      [
        {
          id: "codeStyle",
          open: (ctx) => {
            closeWelcome = h.modals.open("codestyle-welcome-card", () => {
              // Synchronous handoff to Code Style Studio; ctx.done() deferred until studio closes.
              closeStudio = h.modals.open("codestyle-card", () => ctx.done());
            });
          },
        },
      ],
      {
        hasBlockingModal: () => h.modals.hasOpenModal(),
        waitForModalsClosed: (cb) => h.modals.onAllModalsClosed(cb),
      },
    );

    q.start();
    closeWelcome();
    assert.deepEqual(h.modals.ids(), ["codestyle-card"]);

    h.sendUpdate("available", true, false);
    await tick();
    assert.equal(h.updateOpens, 0);
    assert.deepEqual(h.modals.ids(), ["codestyle-card"]);

    closeStudio();
    await tick();
    assert.equal(h.updateOpens, 1);
    assert.deepEqual(h.modals.ids(), ["update-card"]);
    assert.equal(h.modals.maxConcurrent(), 1);
    h.closeUpdate();
  } finally {
    h.cleanup();
  }
}
console.log("ok   delayed auto-update waits for child modal launched from Code Style welcome");

// 10. Standalone deferral behind user modal survives synchronous modal handoff and opens once all close.
{
  const h = createTestHarness();
  try {
    let closeSettings = null;
    let closeThemes = null;
    closeSettings = h.modals.open("settings-card");

    // Delayed auto-update arrives while queue is idle and Settings is standing.
    h.sendUpdate("available", true, false);
    h.sendUpdate("available", true, false); // duplicate
    assert.equal(h.updateOpens, 0);
    assert.equal(h.coordinator.hasDeferred(), true);

    // Synchronous handoff (dismiss Settings; immediately open Themes): update must NOT jump in.
    closeSettings();
    closeThemes = h.modals.open("theme-card");
    await tick();
    assert.equal(h.updateOpens, 0);
    assert.deepEqual(h.modals.ids(), ["theme-card"]);

    // Closing Themes drains modal stack: deferred update opens cleanly once.
    closeThemes();
    await tick();
    assert.equal(h.updateOpens, 1);
    assert.deepEqual(h.modals.ids(), ["update-card"]);
    assert.equal(h.modals.maxConcurrent(), 1);

    // Closing update does NOT reopen it even though phase is still "available".
    h.closeUpdate();
    await tick();
    assert.equal(h.updateOpens, 1);
    assert.equal(h.modals.hasOpenModal(), false);
  } finally {
    h.cleanup();
  }
}
console.log(
  "ok   standalone deferred auto-update survives modal handoff and opens once when modals drain",
);

// 11. Reverse race: fast auto-update opens before waitBeforeFirst resolves; welcome steps wait and still run.
{
  const h = createTestHarness();
  try {
    let releaseInit = null;
    const initLocale = new Promise((r) => {
      releaseInit = r;
    });
    const openedSteps = [];
    let closeLang = null;
    let closeStyle = null;

    // Fast update arrives BEFORE welcome queue is even created.
    h.sendUpdate("available", true, false);
    assert.equal(h.updateOpens, 1);
    assert.deepEqual(h.modals.ids(), ["update-card"]);

    const q = wq.createStartupWelcomeQueue(
      [
        {
          id: "language",
          open: (ctx) => {
            openedSteps.push({ id: "language", step: ctx.step });
            closeLang = h.modals.open("language-welcome-card", () => ctx.done());
          },
        },
        {
          id: "codeStyle",
          open: (ctx) => {
            openedSteps.push({ id: "codeStyle", step: ctx.step });
            closeStyle = h.modals.open("codestyle-welcome-card", () => ctx.done());
          },
        },
      ],
      {
        waitBeforeFirst: initLocale,
        hasBlockingModal: () => h.modals.hasOpenModal(),
        waitForModalsClosed: (cb) => h.modals.onAllModalsClosed(cb),
      },
    );

    q.start();
    releaseInit("en");
    await tick();
    // Welcome queue must wait for update-card to close rather than stacking or dropping steps.
    assert.equal(openedSteps.length, 0);
    assert.equal(q.active(), true);
    assert.deepEqual(h.modals.ids(), ["update-card"]);

    h.closeUpdate();
    await tick();
    assert.deepEqual(openedSteps, [{ id: "language", step: { current: 1, total: 2 } }]);
    assert.deepEqual(h.modals.ids(), ["language-welcome-card"]);

    closeLang();
    await tick();
    assert.deepEqual(openedSteps[1], { id: "codeStyle", step: { current: 2, total: 2 } });
    closeStyle();
    await tick();
    assert.equal(q.active(), false);
    assert.equal(h.modals.maxConcurrent(), 1);
  } finally {
    h.cleanup();
  }
}
console.log(
  "ok   reverse race: fast auto-update before waitBeforeFirst waits instead of dropping welcome queue",
);

// 12. Manual Check for updates and post-install outcomes (ready/failed) open immediately and clear deferred state.
{
  const h = createTestHarness();
  try {
    const closeSettings = h.modals.open("settings-card");
    h.sendUpdate("available", true, false);
    assert.equal(h.coordinator.hasDeferred(), true);
    assert.equal(h.updateOpens, 0);

    // Manual check opens immediately and clears deferred flag.
    h.sendUpdate("available", true, true);
    assert.equal(h.updateOpens, 1);
    assert.equal(h.coordinator.hasDeferred(), false);
    h.closeUpdate();
    closeSettings();
    await tick();
    assert.equal(h.updateOpens, 1);

    // Active download finishing ("ready", manual: false) opens immediately.
    const closeSettings2 = h.modals.open("settings-card");
    h.sendUpdate("ready", true, false);
    assert.equal(h.updateOpens, 2);
    h.closeUpdate();
    closeSettings2();
    await tick();
    assert.equal(h.updateOpens, 2);
  } finally {
    h.cleanup();
  }
}
console.log(
  "ok   manual checks and post-install outcomes open immediately and clear deferred state",
);

// 13. Stale-state safety: skipped/upToDate clears deferred open, and flapping available->skipped->available works.
{
  const h = createTestHarness();
  try {
    // Case A: deferred behind Settings, then user/host skips before Settings closes.
    const closeSettings = h.modals.open("settings-card");
    h.sendUpdate("available", true, false);
    assert.equal(h.coordinator.hasDeferred(), true);
    h.sendUpdate("skipped", false, false);
    assert.equal(h.coordinator.hasDeferred(), false);
    closeSettings();
    await tick();
    assert.equal(h.updateOpens, 0);

    // Case B: inside welcome queue, available -> skipped -> available before tail step runs.
    let closeLang = null;
    const q = wq.createStartupWelcomeQueue(
      [
        {
          id: "language",
          open: (ctx) => {
            closeLang = h.modals.open("language-welcome-card", () => ctx.done());
          },
        },
      ],
      {
        hasBlockingModal: () => h.modals.hasOpenModal(),
        waitForModalsClosed: (cb) => h.modals.onAllModalsClosed(cb),
      },
    );
    q.start();
    h.sendUpdate("available", true, false);
    h.sendUpdate("skipped", false, false);
    h.sendUpdate("available", true, false);
    closeLang();
    await tick();
    assert.equal(h.updateOpens, 1);
    h.closeUpdate();
  } finally {
    h.cleanup();
  }
}
console.log(
  "ok   stale phase transitions clear deferred auto-open and recover cleanly on re-offer",
);

// 14. cancelActiveWelcomeQueue clears standalone deferred auto-update and modal-wait queue (closeDialogs safety).
{
  const h = createTestHarness();
  try {
    // Standalone deferred auto-update behind Settings.
    const closeSettings = h.modals.open("settings-card");
    h.sendUpdate("available", true, false);
    assert.equal(h.coordinator.hasDeferred(), true);
    wq.cancelActiveWelcomeQueue();
    assert.equal(h.coordinator.hasDeferred(), false);
    closeSettings();
    await tick();
    assert.equal(h.updateOpens, 0);

    // Welcome queue waiting on waitForModalsClosed is also cancelled cleanly.
    const closeOther = h.modals.open("other-card");
    let welcomeOpened = false;
    const q = wq.createStartupWelcomeQueue(
      [
        {
          id: "language",
          open: (ctx) => {
            welcomeOpened = true;
            ctx.done();
          },
        },
      ],
      {
        hasBlockingModal: () => h.modals.hasOpenModal(),
        waitForModalsClosed: (cb) => h.modals.onAllModalsClosed(cb),
      },
    );
    q.start();
    assert.equal(q.active(), true);
    wq.cancelActiveWelcomeQueue();
    closeOther();
    await tick();
    assert.equal(welcomeOpened, false);
    assert.equal(q.active(), false);
  } finally {
    h.cleanup();
  }
}
console.log(
  "ok   cancelActiveWelcomeQueue clears deferred auto-update and modal-wait subscriptions cleanly",
);

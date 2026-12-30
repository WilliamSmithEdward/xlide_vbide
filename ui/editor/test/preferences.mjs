import assert from "node:assert/strict";
import { compileTsModule } from "./_bundle.mjs";

const prefMod = await compileTsModule("src/preferences.ts");
const cache = new Map();
const previousStorage = globalThis.localStorage;
globalThis.localStorage = {
  getItem: (key) => cache.get(key) ?? null,
  setItem: (key, value) => cache.set(key, value),
};
try {
  const fresh = await prefMod.load("fresh");
  const writes = [];
  assert.equal(fresh.readUiPreference("paneLayout"), null);
  fresh.writeUiPreference("paneLayout", "default");
  fresh.watchUiPreference("paneLayout", (value) => fresh.writeUiPreference("paneLayout", value));
  fresh.restoreUiPreferences({ paneLayout: "saved by Excel" }, (key, value) =>
    writes.push([key, value]),
  );
  assert.deepEqual(writes, [["paneLayout", "saved by Excel"]]);
  console.log("ok   fresh-process defaults cannot overwrite the shared layout before hydration");

  const reload = await prefMod.load("reload");
  assert.equal(reload.readUiPreference("paneLayout"), "saved by Excel");
  reload.writeUiPreference("paneLayout", "new drag");
  reload.watchUiPreference("paneLayout", (value) => reload.writeUiPreference("paneLayout", value));
  const migrated = [];
  reload.restoreUiPreferences(
    { paneLayout: "older host snapshot" },
    (key, value) => migrated.push([key, value]),
    false,
  );
  assert.deepEqual(migrated, [["paneLayout", "new drag"]]);
  console.log("ok   a page reload and legacy cache preserve the latest in-session arrangement");

  reload.writeUiPreference("sourceControl", "divider");
  assert.deepEqual(migrated.at(-1), ["sourceControl", "divider"]);
  assert.equal(reload.readUiPreference("paneLayout"), "new drag");
  console.log("ok   later geometry updates travel separately from the pane layout");

  const reused = await prefMod.load("reused-process");
  reused.readUiPreference("paneLayout");
  reused.watchUiPreference("paneLayout", (value) => reused.writeUiPreference("paneLayout", value));
  const shared = [];
  reused.restoreUiPreferences({ paneLayout: "newer shared value from Word" }, (key, value) =>
    shared.push([key, value]),
  );
  assert.deepEqual(shared, [["paneLayout", "newer shared value from Word"]]);
  console.log("ok   a reused process profile cannot overwrite a newer shared preference");

  const live = await prefMod.load("live-notify");
  const seen = [];
  live.watchUiPreference("debugInlineValues", (value) => {
    seen.push(value);
    // Re-entrant write inside a listener must not loop.
    live.writeUiPreference("debugInlineValues", value, { notify: true });
  });
  live.restoreUiPreferences({}, () => {});
  live.writeUiPreference("debugInlineValues", "false");
  assert.deepEqual(seen, []);
  live.writeUiPreference("debugInlineValues", "false", { notify: true });
  assert.deepEqual(seen, ["false"]);
  live.writeUiPreference("debugInlineValues", "true", { notify: true });
  assert.deepEqual(seen, ["false", "true"]);
  console.log("ok   writeUiPreference notifies watchers only when opt-in notify:true is passed");
} finally {
  if (previousStorage === undefined) delete globalThis.localStorage;
  else globalThis.localStorage = previousStorage;
}

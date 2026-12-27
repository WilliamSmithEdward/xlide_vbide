import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const badges = await importTsModule("src/badges.ts");
const customThemes = await importTsModule("src/customthemes.ts");

// 1. Canonical badge-capable panes and semantic defaults (Bookmarks/Regions/Tags are info, not error)
assert.deepEqual(
  [...badges.BADGE_CAPABLE_PANES],
  ["problems", "tags", "bookmarks", "regions", "breakpoints", "callstack"],
);
assert.equal(badges.isBadgeCapablePane("regions"), true);
assert.equal(badges.isBadgeCapablePane("outline"), false);
assert.equal(badges.defaultBadgeTypeForPane("problems"), "error");
assert.equal(badges.defaultBadgeTypeForPane("bookmarks"), "info");
assert.equal(badges.defaultBadgeTypeForPane("regions"), "info");
assert.equal(badges.defaultBadgeTypeForPane("tags"), "info");
assert.equal(badges.defaultBadgeTypeForPane("breakpoints"), "debug");
assert.equal(badges.defaultBadgeTypeForPane("callstack"), "debug");
console.log("ok   defaultBadgeTypeForPane maps non-error panes away from error red");

// 2. Severity rollup precedence: error > warn > info
assert.equal(badges.badgeTypeForSeverity("error"), "error");
assert.equal(badges.badgeTypeForSeverity("warning"), "warn");
assert.equal(badges.badgeTypeForSeverity("info"), "info");
assert.equal(badges.badgeTypeForSeverity("hint"), "info");
assert.equal(badges.highestProblemBadgeType([{ severity: "hint" }, { severity: "info" }]), "info");
assert.equal(
  badges.highestProblemBadgeType([{ severity: "info" }, { severity: "warning" }]),
  "warn",
);
assert.equal(
  badges.highestProblemBadgeType([
    { severity: "info" },
    { severity: "warning" },
    { severity: "error" },
  ]),
  "error",
);
console.log("ok   highestProblemBadgeType rolls up error > warn > info cleanly");

// 3. readableBadgeForeground guarantees legible contrast on any custom badge color
assert.equal(customThemes.readableBadgeForeground("#be1100"), "#ffffff");
assert.equal(customThemes.readableBadgeForeground("#007acc"), "#ffffff");
assert.equal(customThemes.readableBadgeForeground("#e5c028"), "#1b1b1f");
assert.equal(customThemes.readableBadgeForeground("#d9b000"), "#1b1b1f");
assert.equal(customThemes.readableBadgeForeground("#ffe066"), "#1b1b1f");
assert.equal(customThemes.readableBadgeForeground("#2e7d32"), "#ffffff");
assert.equal(customThemes.readableBadgeForeground("#99ffaa"), "#1b1b1f");
console.log("ok   readableBadgeForeground picks high-contrast foreground for any badge fill");

// 4. formatBadgeCount caps at 99+ while preserving 0..99 verbatim
assert.equal(badges.MAX_BADGE_DISPLAY_COUNT, 99);
assert.equal(badges.formatBadgeCount(0), "0");
assert.equal(badges.formatBadgeCount(1), "1");
assert.equal(badges.formatBadgeCount(99), "99");
assert.equal(badges.formatBadgeCount(100), "99+");
assert.equal(badges.formatBadgeCount(1450), "99+");
assert.equal(badges.formatBadgeCount(-5), "0");
console.log("ok   formatBadgeCount displays 0..99 verbatim and caps 100+ at 99+");

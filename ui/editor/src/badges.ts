/**
 * Shared semantic badge types, badge-capable pane identifiers, and severity rollup helpers.
 * Kept zero-dependency so both UI surfaces and Node unit tests can import it cleanly.
 */

export type BadgeType = "error" | "warn" | "info" | "debug" | "success";

export type ProblemBadgeType = "error" | "warn" | "info";

/** The tool panes that display live item/problem count badges on their tab headers. */
export const BADGE_CAPABLE_PANES = [
  "problems",
  "tags",
  "bookmarks",
  "regions",
  "breakpoints",
  "callstack",
] as const;

export type BadgeCapablePane = (typeof BADGE_CAPABLE_PANES)[number];

const BADGE_CAPABLE_PANE_SET = new Set<string>(BADGE_CAPABLE_PANES);

/** Default semantic badge color role for each badge-capable tool pane. */
export const DEFAULT_PANE_BADGE_TYPE: Readonly<Record<BadgeCapablePane, BadgeType>> = {
  problems: "error",
  tags: "info",
  bookmarks: "info",
  regions: "info",
  breakpoints: "debug",
  callstack: "debug",
};

/** Localization title key for each badge-capable tool pane. */
export const PANE_TITLE_KEY: Readonly<Record<BadgeCapablePane, string>> = {
  problems: "ui.vbide.pane.problems",
  tags: "ui.vbide.pane.tags",
  bookmarks: "ui.vbide.pane.bookmarks",
  regions: "ui.vbide.pane.regions",
  breakpoints: "ui.vbide.pane.breakpoints",
  callstack: "ui.vbide.pane.callstack",
};

export function isBadgeCapablePane(panel: string): panel is BadgeCapablePane {
  return BADGE_CAPABLE_PANE_SET.has(panel);
}

export function defaultBadgeTypeForPane(panel: string): BadgeType {
  return isBadgeCapablePane(panel) ? DEFAULT_PANE_BADGE_TYPE[panel] : "info";
}

export interface ProblemBadgeSummary {
  count: number;
  badgeType: ProblemBadgeType;
}

const PROBLEM_BADGE_RANK: Readonly<Record<ProblemBadgeType, number>> = {
  error: 0,
  warn: 1,
  info: 2,
};

export function badgeTypeForSeverity(
  severity: "error" | "warning" | "info" | "hint" | undefined,
): ProblemBadgeType {
  if (severity === "warning") {
    return "warn";
  }
  if (severity === "info" || severity === "hint") {
    return "info";
  }
  return "error";
}

export function mergeProblemBadgeType(
  current: ProblemBadgeType | undefined,
  next: ProblemBadgeType,
): ProblemBadgeType {
  if (!current) {
    return next;
  }
  return PROBLEM_BADGE_RANK[next] < PROBLEM_BADGE_RANK[current] ? next : current;
}

export function highestProblemBadgeType(
  findings: readonly { severity?: "error" | "warning" | "info" | "hint" }[],
): ProblemBadgeType {
  let highest: ProblemBadgeType | undefined;
  for (const finding of findings) {
    highest = mergeProblemBadgeType(highest, badgeTypeForSeverity(finding.severity));
    if (highest === "error") {
      return "error";
    }
  }
  return highest ?? "info";
}

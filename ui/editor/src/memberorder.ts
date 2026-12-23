/**
 * The order an unfolded module or Outline pane lists its members (#92).
 *
 * Four orders: "code" as written, "name" alphabetically, "kind" by kind and then by name, and
 * "visibility" (Public, Friend, Private, then kind and name). Under every order, a property's
 * Get, Let and Set sit together, in that order, where the first of them would have sat.
 */

export type MemberSort = "code" | "name" | "kind" | "visibility";

export interface Member {
  name: string;
  kind: string;
  line: number;
  endLine?: number;
  visibility?: string;
  detail?: string;
  children?: Member[];
}

/** Where each kind falls under "kind": declarations first, then procedures and properties. */
const KIND_RANK: Record<string, number> = {
  Enum: 0,
  Type: 1,
  Const: 2,
  Variable: 3,
  Event: 4,
  Declare: 5,
  Sub: 6,
  Function: 7,
  "Property Get": 8,
  "Property Let": 8,
  "Property Set": 8,
};

/** Visibility order under "visibility": Public -> Friend -> Private -> other. */
const VISIBILITY_RANK: Record<string, number> = {
  Public: 0,
  Friend: 1,
  Private: 2,
};

/** A property's legs in the order they are read: Get, then Let, then Set. */
const LEG_RANK: Record<string, number> = {
  "Property Get": 0,
  "Property Let": 1,
  "Property Set": 2,
};

const NAME_COLLATOR = new Intl.Collator(undefined, { sensitivity: "base" });

const isProperty = (member: Member): boolean => member.kind.startsWith("Property ");

/** The members in the chosen order, a property's legs together. Never mutates its input. */
export function orderMembers<T extends Member>(members: readonly T[], sort: MemberSort): T[] {
  const entries: { first: T; rows: T[] }[] = [];
  const properties = new Map<string, { first: T; rows: T[] }>();
  for (const member of members) {
    if (!isProperty(member)) {
      entries.push({ first: member, rows: [member] });
      continue;
    }

    const key = member.name.toLowerCase();
    const held = properties.get(key);
    if (held) {
      held.rows.push(member);
      continue;
    }

    const entry = { first: member, rows: [member] };
    properties.set(key, entry);
    entries.push(entry);
  }

  for (const entry of properties.values()) {
    entry.rows.sort((a, b) => (LEG_RANK[a.kind] ?? 9) - (LEG_RANK[b.kind] ?? 9) || a.line - b.line);
  }

  const byName = (a: T, b: T): number => NAME_COLLATOR.compare(a.name, b.name) || a.line - b.line;

  const byKind = (a: T, b: T): number =>
    (KIND_RANK[a.kind] ?? 9) - (KIND_RANK[b.kind] ?? 9) || byName(a, b);

  const groupVisibilityRank = (rows: readonly T[]): number => {
    let best = 3;
    for (const row of rows) {
      const rank = VISIBILITY_RANK[row.visibility ?? ""] ?? 3;
      if (rank < best) {
        best = rank;
      }
    }
    return best;
  };

  if (sort === "name") {
    entries.sort((a, b) => byName(a.first, b.first));
  } else if (sort === "kind") {
    entries.sort((a, b) => byKind(a.first, b.first));
  } else if (sort === "visibility") {
    entries.sort(
      (a, b) =>
        groupVisibilityRank(a.rows) - groupVisibilityRank(b.rows) || byKind(a.first, b.first),
    );
  }

  return entries.flatMap((entry) => entry.rows);
}

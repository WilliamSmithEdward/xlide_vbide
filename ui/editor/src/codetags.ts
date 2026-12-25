/*
 * Pure grouping, sorting, and filtering helpers for the Tags pane (#352).
 *
 * Kept free of DOM dependencies so the hierarchy rules (Tag -> Category -> Subcategory,
 * By Module, Flat List, and search/tag filtering) can be unit-tested directly in Node.
 */

export interface CodeTagItem {
  project: string;
  module: string;
  line: number;
  column: number;
  tag: string;
  category: string | null;
  subcategory: string | null;
  text: string;
}

export type TagsGroupMode = "tag" | "module" | "flat";

export interface TagTreeNode {
  /** Stable collapse key unique across the tree. */
  key: string;
  /** Visible heading text for this group node. */
  label: string;
  kind: "tag" | "category" | "subcategory" | "module";
  /** Base tag keyword when this node represents a tag or sits under one. */
  tag?: string;
  /** 0 for top-level groups, 1 for categories, 2 for subcategories. */
  depth: number;
  /** Total count of items in this node and all descendants. */
  count: number;
  /** Items directly attached to this node (no deeper category/subcategory). */
  items: CodeTagItem[];
  /** Nested child groups (categories under a tag, subcategories under a category). */
  children: TagTreeNode[];
}

import { compareLocaleStrings } from "./i18n.js";

export const CANONICAL_TAG_ORDER = ["TODO", "FIXME", "BUG", "HACK", "NOTE", "TAG"] as const;

/** Rank of a base tag in canonical display order. Unknown tags sort alphabetically after known ones. */
export function tagRank(tag: string): number {
  const upper = tag.toUpperCase();
  const index = (CANONICAL_TAG_ORDER as readonly string[]).indexOf(upper);
  return index >= 0 ? index : CANONICAL_TAG_ORDER.length;
}

/** Lowercase tone key used for styling tag badges (`todo`, `bug`, `fixme`, `hack`, `note`, `tag`). */
export function tagTone(tag: string): string {
  switch (tag.toUpperCase()) {
    case "BUG":
      return "bug";
    case "FIXME":
      return "fixme";
    case "HACK":
      return "hack";
    case "NOTE":
      return "note";
    case "TAG":
      return "tag";
    default:
      return "todo";
  }
}

/** Formats the full structured tag label: `TAG`, `TAG|Category`, or `TAG|Category|Subcategory`. */
export function formatTagBadge(
  item: Pick<CodeTagItem, "tag" | "category" | "subcategory">,
): string {
  if (item.category && item.subcategory) {
    return `${item.tag}|${item.category}|${item.subcategory}`;
  }
  if (item.category) {
    return `${item.tag}|${item.category}`;
  }
  return item.tag;
}

/** Stable comparison by project, module, line, and column. */
export function compareCodeTags(left: CodeTagItem, right: CodeTagItem): number {
  return (
    compareLocaleStrings(left.project, right.project) ||
    compareLocaleStrings(left.module, right.module) ||
    left.line - right.line ||
    left.column - right.column
  );
}

/** Counts occurrences of each base tag present in `items`, in canonical display order. */
export function countByTag(items: readonly CodeTagItem[]): { tag: string; count: number }[] {
  const counts = new Map<string, number>();
  for (const item of items) {
    const upper = item.tag.toUpperCase();
    counts.set(upper, (counts.get(upper) ?? 0) + 1);
  }

  return [...counts.entries()]
    .map(([tag, count]) => ({ tag, count }))
    .sort((a, b) => tagRank(a.tag) - tagRank(b.tag) || compareLocaleStrings(a.tag, b.tag));
}

/** Filters items by optional base tag and case-insensitive substring query. */
export function filterCodeTags(
  items: readonly CodeTagItem[],
  options: { tag: string | null; query: string },
): CodeTagItem[] {
  const wantTag = options.tag ? options.tag.toUpperCase() : null;
  const query = options.query.trim().toLowerCase();

  return items.filter((item) => {
    if (wantTag && item.tag.toUpperCase() !== wantTag) {
      return false;
    }

    if (query.length === 0) {
      return true;
    }

    return (
      formatTagBadge(item).toLowerCase().includes(query) ||
      item.text.toLowerCase().includes(query) ||
      item.module.toLowerCase().includes(query) ||
      item.project.toLowerCase().includes(query)
    );
  });
}

/**
 * Groups filtered items according to the selected view mode:
 * - `"tag"`: Tag -> Category -> Subcategory hierarchy.
 * - `"module"`: Grouped by `(project, module)`.
 * - `"flat"`: Returns an empty tree (caller renders sorted flat list directly).
 */
export function groupCodeTags(
  items: readonly CodeTagItem[],
  mode: TagsGroupMode,
  includeProjectInModule: boolean,
): TagTreeNode[] {
  if (mode === "flat" || items.length === 0) {
    return [];
  }

  const sorted = [...items].sort(compareCodeTags);

  if (mode === "module") {
    const groups = new Map<string, TagTreeNode>();
    for (const item of sorted) {
      const key = `mod:${item.project.toLowerCase()}/${item.module.toLowerCase()}`;
      let group = groups.get(key);
      if (!group) {
        group = {
          key,
          label:
            includeProjectInModule && item.project.length > 0
              ? `${item.module} (${item.project})`
              : item.module,
          kind: "module",
          depth: 0,
          count: 0,
          items: [],
          children: [],
        };
        groups.set(key, group);
      }
      group.items.push(item);
      group.count++;
    }
    return [...groups.values()];
  }

  // mode === "tag": Tag -> Category -> Subcategory.
  interface SubBucket {
    label: string;
    items: CodeTagItem[];
  }
  interface CatBucket {
    label: string;
    direct: CodeTagItem[];
    subs: Map<string, SubBucket>;
  }
  interface TagBucket {
    tag: string;
    direct: CodeTagItem[];
    cats: Map<string, CatBucket>;
  }

  const byTag = new Map<string, TagBucket>();
  for (const item of sorted) {
    const tagUpper = item.tag.toUpperCase();
    let tagBucket = byTag.get(tagUpper);
    if (!tagBucket) {
      tagBucket = { tag: tagUpper, direct: [], cats: new Map() };
      byTag.set(tagUpper, tagBucket);
    }

    if (!item.category) {
      tagBucket.direct.push(item);
      continue;
    }

    const catKey = item.category.toLowerCase();
    let catBucket = tagBucket.cats.get(catKey);
    if (!catBucket) {
      catBucket = { label: item.category, direct: [], subs: new Map() };
      tagBucket.cats.set(catKey, catBucket);
    }

    if (!item.subcategory) {
      catBucket.direct.push(item);
      continue;
    }

    const subKey = item.subcategory.toLowerCase();
    let subBucket = catBucket.subs.get(subKey);
    if (!subBucket) {
      subBucket = { label: item.subcategory, items: [] };
      catBucket.subs.set(subKey, subBucket);
    }
    subBucket.items.push(item);
  }

  const tagBuckets = [...byTag.values()].sort(
    (a, b) => tagRank(a.tag) - tagRank(b.tag) || compareLocaleStrings(a.tag, b.tag),
  );

  return tagBuckets.map((tagBucket): TagTreeNode => {
    const catNodes = [...tagBucket.cats.values()]
      .sort((a, b) => compareLocaleStrings(a.label, b.label))
      .map((catBucket): TagTreeNode => {
        const subNodes = [...catBucket.subs.values()]
          .sort((a, b) => compareLocaleStrings(a.label, b.label))
          .map((subBucket): TagTreeNode => ({
            key: `tag:${tagBucket.tag.toLowerCase()}|${catBucket.label.toLowerCase()}|${subBucket.label.toLowerCase()}`,
            label: subBucket.label,
            kind: "subcategory",
            tag: tagBucket.tag,
            depth: 2,
            count: subBucket.items.length,
            items: subBucket.items,
            children: [],
          }));

        const catCount =
          catBucket.direct.length + subNodes.reduce((sum, node) => sum + node.count, 0);
        return {
          key: `tag:${tagBucket.tag.toLowerCase()}|${catBucket.label.toLowerCase()}`,
          label: catBucket.label,
          kind: "category",
          tag: tagBucket.tag,
          depth: 1,
          count: catCount,
          items: catBucket.direct,
          children: subNodes,
        };
      });

    const tagCount = tagBucket.direct.length + catNodes.reduce((sum, node) => sum + node.count, 0);
    return {
      key: `tag:${tagBucket.tag.toLowerCase()}`,
      label: tagBucket.tag,
      kind: "tag",
      tag: tagBucket.tag,
      depth: 0,
      count: tagCount,
      items: tagBucket.direct,
      children: catNodes,
    };
  });
}

import type { SfSlotFor, SfTemplateName, SfVariantFor } from "./starfall/types.js";

/**
 * Composes a compile-time checked StarfallCSS `data-sf` value from a registered template name
 * and zero or more variants declared on that template (`src/starfall/types.d.ts`).
 */
export function sf<T extends SfTemplateName>(
  template: T,
  ...variants: readonly SfVariantFor<T>[]
): string {
  return variants.length > 0 ? `${template} ${variants.join(" ")}` : template;
}

/**
 * Returns a compile-time checked StarfallCSS `@slot` token belonging to template `T`.
 * The first argument anchors TypeScript inference to the owning template so typos or
 * mismatched slot names fail `tsc --noEmit`.
 */
export function sfSlot<T extends SfTemplateName>(_owner: T, slot: SfSlotFor<T>): SfSlotFor<T> {
  return slot;
}

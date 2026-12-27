/*
 * Shared member kind/visibility icons and lookahead auto-scroll for Explorer and Outline.
 *
 * Mirrors xlide_vscode's Outline Codicons with color-coded visibility padlocks:
 *   - Public: green open padlock
 *   - Private: red closed padlock
 *   - Friend: amber/gold padlock
 */

const SVG_NS = "http://www.w3.org/2000/svg";

export type MemberVisibility = "Public" | "Private" | "Friend";

/** Codicon name (without the `codicon-` prefix) for a VBA symbol kind. */
export function codiconForMemberKind(kind: string): string {
  switch (kind) {
    case "Region":
      return "fold";
    case "Enum":
      return "symbol-enum";
    case "EnumMember":
      return "symbol-enum-member";
    case "Type":
      return "symbol-structure";
    case "Field":
      return "symbol-field";
    case "Const":
      return "symbol-constant";
    case "Variable":
    case "Local":
    case "Parameter":
      return "symbol-variable";
    case "Event":
      return "symbol-event";
    case "Declare":
      return "symbol-method";
    case "Sub":
    case "Function":
      return "symbol-method";
    case "Table":
    case "Query":
      return "table";
    case "List":
      return "symbol-array";
    case "Record":
      return "symbol-object";
    case "Step":
      return "symbol-variable";
    case "Value":
      return "symbol-constant";
    default:
      if (kind.startsWith("Property ")) {
        return "symbol-property";
      }
      return "symbol-method";
  }
}

/** Shared Codicon + semantic tone class for a Power Query item across Explorer, Modal, Lineage, Code Bar, and Quick Open. */
export function pqQueryGlyphClass(isParameterQuery: boolean, queryKind: string): string {
  if (isParameterQuery || queryKind === "parameter") {
    return "codicon-symbol-parameter member-tone-param";
  }
  if (queryKind === "function") {
    return "codicon-symbol-method member-tone-method";
  }
  if (queryKind === "value") {
    return "codicon-symbol-constant member-tone-constant";
  }
  return "codicon-table member-tone-struct";
}

/** Semantic colour class for the base Codicon, matching VS Code Outline symbol colours. */
export function toneClassForMemberKind(kind: string): string {
  switch (kind) {
    case "Region":
      return "member-tone-region";
    case "Enum":
      return "member-tone-enum";
    case "EnumMember":
      return "member-tone-enum-member";
    case "Type":
      return "member-tone-struct";
    case "Field":
      return "member-tone-field";
    case "Const":
      return "member-tone-constant";
    case "Variable":
    case "Local":
      return "member-tone-variable";
    case "Parameter":
      return "member-tone-param";
    case "Event":
      return "member-tone-event";
    case "Declare":
      return "member-tone-declare";
    case "Sub":
    case "Function":
      return "member-tone-method";
    case "Table":
    case "Query":
      return "member-tone-struct";
    case "List":
      return "member-tone-enum";
    case "Record":
      return "member-tone-property";
    case "Step":
      return "member-tone-variable";
    case "Value":
      return "member-tone-constant";
    default:
      if (kind.startsWith("Property ")) {
        return "member-tone-property";
      }
      return "member-tone-method";
  }
}

const PADLOCK_TEMPLATES = new Map<MemberVisibility, SVGSVGElement>();

function buildPadlockSvg(visibility: MemberVisibility): SVGSVGElement {
  let template = PADLOCK_TEMPLATES.get(visibility);
  if (template) {
    return template.cloneNode(true) as SVGSVGElement;
  }

  template = document.createElementNS(SVG_NS, "svg");
  template.setAttribute("viewBox", "0 0 10 10");
  template.setAttribute("width", "10");
  template.setAttribute("height", "10");
  template.setAttribute("aria-hidden", "true");
  template.classList.add("member-vis-lock", `member-vis-${visibility.toLowerCase()}`);

  // Subtle backdrop plate so the padlock reads cleanly over any Codicon stroke.
  const plate = document.createElementNS(SVG_NS, "rect");
  plate.setAttribute("x", "0.5");
  plate.setAttribute("y", "0.5");
  plate.setAttribute("width", "9");
  plate.setAttribute("height", "9");
  plate.setAttribute("rx", "2");
  plate.classList.add("member-vis-plate");
  template.appendChild(plate);

  const shackle = document.createElementNS(SVG_NS, "path");
  if (visibility === "Public") {
    // Open shackle (unlocked) on the right.
    shackle.setAttribute("d", "M5.3 4.8V3.1a1.7 1.7 0 0 1 3.4 0v.7");
  } else {
    // Closed shackle (locked) centered over body.
    shackle.setAttribute("d", "M3.2 4.8V3.2a1.8 1.8 0 0 1 3.6 0v1.6");
  }
  shackle.setAttribute("fill", "none");
  shackle.setAttribute("stroke", "currentColor");
  shackle.setAttribute("stroke-width", "1.25");
  shackle.setAttribute("stroke-linecap", "round");
  template.appendChild(shackle);

  const body = document.createElementNS(SVG_NS, "rect");
  body.setAttribute("x", visibility === "Public" ? "1.6" : "2.1");
  body.setAttribute("y", "4.8");
  body.setAttribute("width", "5.8");
  body.setAttribute("height", "4.1");
  body.setAttribute("rx", "0.9");
  body.setAttribute("fill", "none");
  body.setAttribute("stroke", "currentColor");
  body.setAttribute("stroke-width", "1.2");
  template.appendChild(body);

  const dot = document.createElementNS(SVG_NS, "circle");
  dot.setAttribute("cx", visibility === "Public" ? "4.5" : "5");
  dot.setAttribute("cy", "6.85");
  dot.setAttribute("r", "0.7");
  dot.setAttribute("fill", "currentColor");
  template.appendChild(dot);

  PADLOCK_TEMPLATES.set(visibility, template);
  return template.cloneNode(true) as SVGSVGElement;
}

/**
 * Builds a member glyph wrapper containing the matching Codicon and, when `visibility` is
 * present, a color-coded visibility padlock badge in the bottom-right corner.
 */
export function memberGlyphElement(kind: string, visibility?: string): HTMLSpanElement {
  const wrap = document.createElement("span");
  wrap.className = "member-glyph";
  wrap.setAttribute("aria-hidden", "true");

  const icon = document.createElement("span");
  icon.className = `codicon codicon-${codiconForMemberKind(kind)} ${toneClassForMemberKind(kind)}`;
  icon.setAttribute("aria-hidden", "true");
  wrap.appendChild(icon);

  if (visibility === "Public" || visibility === "Private" || visibility === "Friend") {
    wrap.appendChild(buildPadlockSvg(visibility));
  }
  return wrap;
}

/**
 * Scrolls `container` so `target` and up to `lookahead` following sibling rows (or expanded
 * children plus upcoming siblings) remain comfortably visible inside the viewport.
 */
export function scrollRowWithLookahead(
  container: HTMLElement,
  target: HTMLElement,
  extraBottomElement?: HTMLElement | null,
  lookaheadRows = 2,
): void {
  if (!container.isConnected || !target.isConnected) {
    return;
  }
  const viewRect = container.getBoundingClientRect();
  if (viewRect.height <= 0) {
    return;
  }
  const targetRect = target.getBoundingClientRect();
  const rowHeight = Math.max(18, targetRect.height || 22);
  const paddingTop = rowHeight;
  const lookaheadPx = lookaheadRows * rowHeight;

  // Determine the lowest element we want visible: either `extraBottomElement` (e.g. last
  // expanded child) or `target`, plus lookahead siblings below it, capped so `target` never
  // scrolls off the top of the viewport.
  const tailRect =
    extraBottomElement && extraBottomElement.isConnected
      ? extraBottomElement.getBoundingClientRect()
      : targetRect;

  const targetTopInScroll = targetRect.top - viewRect.top + container.scrollTop;
  const tailBottomInScroll = tailRect.bottom - viewRect.top + container.scrollTop;
  const desiredBottom = Math.min(
    tailBottomInScroll + lookaheadPx,
    targetTopInScroll + viewRect.height - paddingTop,
  );

  if (targetRect.top < viewRect.top + 4) {
    container.scrollTop = Math.max(0, targetTopInScroll - paddingTop);
  } else if (desiredBottom > container.scrollTop + viewRect.height) {
    const nextTop = Math.min(
      Math.max(0, desiredBottom - viewRect.height),
      Math.max(0, targetTopInScroll - paddingTop),
    );
    if (nextTop > container.scrollTop) {
      container.scrollTop = nextTop;
    }
  }
}

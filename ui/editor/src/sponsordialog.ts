/*
 * Where to support the work, if it has been useful.
 *
 * Three addresses, opened by the HOST rather than followed here: the surface runs under a policy
 * that forbids navigating anywhere, so an anchor on this page would look like a link and do
 * nothing when pressed (the same reason the About dialog prints its repository as text). The host
 * opens them, and it will only open these three.
 *
 * Each row also copies, because a browser that is slow to come up, or a machine where the default
 * is something unexpected, should not leave anyone with no way to reach the page.
 */

import { uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { openModal } from "./modal.js";

interface SponsorLink {
  label: string;
  detailKey?: string;
  detail?: string;
  url: string;
  /** A codicon name, or an emoji when the icon set has nothing for it. */
  icon: string;
}

const LINKS: SponsorLink[] = [
  {
    label: "GitHub Sponsors",
    detailKey: "ui.vbide.sponsor.githubDetail",
    icon: "github",
    url: "https://github.com/sponsors/WilliamSmithEdward",
  },
  {
    label: "PayPal",
    detailKey: "ui.vbide.sponsor.paypalDetail",
    icon: "credit-card",
    url: "https://www.paypal.com/donate/?business=ML855BRLNR838&no_recurring=0&item_name=VBA+has+always+treated+me+well.+It+was+how+I+first+grew+professional+as+a+programmer%2C+I%27m+happy+to+show+it+some+love+%E2%9D%A4%EF%B8%8F&currency_code=USD",
  },
  {
    // An emoji, because the icon set has no note and no dollar: this row was drawing a codicon
    // that does not exist, which is not a broken glyph but nothing at all - the label simply sat
    // further left than the two above it (the developer, 2026-08-07).
    label: "Cash App",
    detail: "$williamesmithjcil",
    icon: "💵",
    url: "https://cash.app/$williamesmithjcil",
  },
];

/** True for an icon that is a character to print rather than a name to look up. */
function isEmoji(icon: string): boolean {
  return !/^[a-z0-9-]+$/.test(icon);
}

/** What the dialog needs of the world: somewhere outside the page to open an address. */
export interface SponsorHandlers {
  openExternal(url: string): void;
}

/**
 * Opens the dialog. One at a time, like the others: opening while open focuses what is there
 * rather than stacking a second card nobody asked for.
 */
export function openSponsorDialog(handlers: SponsorHandlers, closed?: () => void): void {
  const existing = document.getElementById("sponsor-card");
  if (existing) {
    existing.querySelector<HTMLElement>("#sponsor-close")?.focus();
    return;
  }

  const { card, dismiss } = openModal({
    backdropId: "sponsor-backdrop",
    cardId: "sponsor-card",
    label: uiT("ui.vbide.toolbar.cmd.openSponsor"),
    closed,
  });

  const head = document.createElement("div");
  head.id = "sponsor-head";
  head.className = "modal-head";

  const title = document.createElement("div");
  title.id = "sponsor-title";
  title.textContent = uiT("ui.vbide.toolbar.cmd.openSponsor");

  const close = document.createElement("button");
  close.type = "button";
  close.id = "sponsor-close";
  close.title = uiT("ui.vbide.settings.closeEsc");
  close.setAttribute("aria-label", uiT("ui.vbide.settings.closeEsc"));
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';

  head.append(title, close);

  const blurb = document.createElement("p");
  blurb.className = "sponsor-blurb";
  blurb.textContent = uiT("ui.vbide.sponsor.blurb");

  const list = document.createElement("div");
  list.id = "sponsor-list";

  for (const link of LINKS) {
    const row = document.createElement("div");
    row.className = "sponsor-row";

    const open = document.createElement("button");
    open.type = "button";
    open.className = "sponsor-open";
    open.title = link.url;

    // Same box either way, so the three labels start on one line whichever kind of mark is above
    // them. An emoji is set in the box rather than beside it for exactly that reason.
    const icon = document.createElement("span");
    icon.setAttribute("aria-hidden", "true");
    if (isEmoji(link.icon)) {
      icon.className = "sponsor-emoji";
      icon.textContent = link.icon;
    } else {
      icon.className = `codicon codicon-${link.icon}`;
    }

    const words = document.createElement("span");
    words.className = "sponsor-words";

    const label = document.createElement("span");
    label.className = "sponsor-label";
    label.textContent = link.label;

    const detail = document.createElement("span");
    detail.className = "sponsor-detail";
    detail.textContent = link.detailKey ? uiT(link.detailKey) : (link.detail ?? "");

    words.append(label, detail);

    const away = document.createElement("span");
    away.className = "codicon codicon-link-external sponsor-away";
    away.setAttribute("aria-hidden", "true");

    open.append(icon, words, away);
    open.addEventListener("click", () => handlers.openExternal(link.url));

    const copy = document.createElement("button");
    copy.type = "button";
    copy.className = "sponsor-copy";
    copy.textContent = uiT("ui.vbide.sponsor.copy");
    copy.addEventListener("click", () => {
      void navigator.clipboard?.writeText(link.url).then(
        () => {
          copy.textContent = uiT("ui.vbide.sponsor.copied");
          window.setTimeout(() => (copy.textContent = uiT("ui.vbide.sponsor.copy")), 1200);
        },
        () => {
          copy.textContent = uiT("ui.vbide.sponsor.pressCtrlC");
        },
      );
    });

    row.append(open, copy);
    list.appendChild(row);
  }

  const thanks = document.createElement("p");
  thanks.className = "sponsor-thanks";
  thanks.textContent = uiT("ui.vbide.sponsor.thanks");

  card.append(head, blurb, list, thanks);
  close.addEventListener("click", () => dismiss());
  card.querySelector<HTMLElement>(".sponsor-open")?.focus();
}

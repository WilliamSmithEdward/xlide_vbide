/*
 * One line and an ellipsis, with the whole text a hover away (#193).
 *
 * The surface's rule: a row, a label or a button keeps to one line and ends in an ellipsis when
 * it runs out of room, and whatever is cut says the rest in a tooltip. Explanations are the
 * exception and still wrap - an empty pane's sentence about itself, a refusal, a log.
 *
 * WHAT IS MEASURED IS THE PAINT. Text only wraps where there is no room, so the page is squeezed
 * first: the shell to 620 pixels and the side docks to 150. Then a finding's message is read as
 * the boxes the browser laid out for it - one line box, or more than one - and the tooltip as
 * the `title` on the element after a real `pointerover`, which is the event the helper listens
 * for (ui/editor/src/overflowtips.ts). The squeeze is put back in `finally`.
 *
 * Seen to fail before trusting it: with the stylesheet's `.row .message` rule taken out, the
 * first check answers "3 line(s)" (2026-12-03).
 *
 * Needs findings to draw, so it runs against the rename fixture, which deliberately does not
 * compile:
 *   node tools\harness\overflow-tips.mjs
 */
import { open, reporter, wait, waitFor } from "./xlide-api.mjs";

const api = await open();
const { check, done } = reporter();

const squeeze = `(() => {
  document.getElementById("shell").style.right = Math.max(0, innerWidth - 620) + "px";
  // The page keeps each dock's size inline, so what was there is kept to be put back: taking
  // the property away left both docks at the stylesheet's default for the rest of the session.
  window.__overflowTipsDocks = {};
  for (const id of ["dock-left", "dock-right"]) {
    const dock = document.getElementById(id);
    if (dock) {
      window.__overflowTipsDocks[id] = dock.style.getPropertyValue("--dock-size");
      dock.style.setProperty("--dock-size", "150px");
    }
  }
  window.dispatchEvent(new Event("resize"));
  return true;
})()`;

const release = `(() => {
  document.getElementById("shell").style.right = "";
  for (const [id, was] of Object.entries(window.__overflowTipsDocks ?? {})) {
    const dock = document.getElementById(id);
    if (was) {
      dock?.style.setProperty("--dock-size", was);
    } else {
      dock?.style.removeProperty("--dock-size");
    }
  }
  delete window.__overflowTipsDocks;
  window.dispatchEvent(new Event("resize"));
  return true;
})()`;

// The first finding's message (preferring any clipping finding or our synthetic fallback row on
// clean fixtures): its text, how many lines it was laid out on, whether it is cut, and what a
// hover leaves in its title.
const message = (hover) => `(() => {
  const candidates = [...document.querySelectorAll("#dock-bottom .row:not(.bookmark-row) .message, .row:not(.bookmark-row) .message")];
  if (candidates.length === 0) { return null; }
  const el = candidates.find((one) => one.scrollWidth > one.clientWidth + 1) ?? candidates[0];
  const range = document.createRange();
  range.selectNodeContents(el);
  const lines = new Set([...range.getClientRects()].filter((r) => r.width > 0).map((r) => Math.round(r.top))).size;
  ${hover ? 'el.dispatchEvent(new PointerEvent("pointerover", { bubbles: true }));' : ""}
  return { text: el.textContent, lines, clipped: el.scrollWidth > el.clientWidth + 1,
    title: el.getAttribute("title"), ours: el.dataset.overflowTip !== undefined,
    synthetic: el.closest("#overflow-tips-synthetic-row") !== null };
})()`;

const ensureSyntheticFinding = `(() => {
  const list = document.getElementById("panel-list");
  if (!list || document.getElementById("overflow-tips-synthetic-row")) { return false; }
  const row = document.createElement("div");
  row.id = "overflow-tips-synthetic-row";
  row.className = "row error";
  const mark = document.createElement("span");
  mark.className = "mark";
  mark.textContent = "x";
  const body = document.createElement("div");
  body.className = "body";
  const msg = document.createElement("div");
  msg.className = "message";
  msg.textContent = "Ambiguous identifier 'RecalculateTotalsForQuarterlyConsolidatedReport' in module FinancialSummaryController; qualify the reference with its module name to resolve the ambiguity cleanly.";
  const where = document.createElement("div");
  where.className = "where";
  where.textContent = "Module1:10";
  body.append(msg, where);
  row.append(mark, body);
  list.prepend(row);
  return true;
})()`;

const removeSyntheticFinding = `(() => {
  document.getElementById("overflow-tips-synthetic-row")?.remove();
  return true;
})()`;

const statusBar = `(() => {
  const bar = document.getElementById("status");
  // A ROW IS BOXES THAT OVERLAP VERTICALLY, not boxes with the same top. The zoom control is
  // 20px tall beside 16px of text, so it sits two pixels higher on the SAME row, and counting
  // distinct tops called that a second row from the day the control arrived (#203).
  const boxes = [...bar.children].filter((one) => one.getClientRects().length > 0)
    .map((one) => one.getBoundingClientRect()).sort((a, b) => a.top - b.top);
  let rows = 0;
  let bottom = -Infinity;
  for (const box of boxes) {
    if (box.top >= bottom) { rows += 1; }
    bottom = Math.max(bottom, box.bottom);
  }
  return { rows, height: Math.round(bar.getBoundingClientRect().height) };
})()`;

// An element that clips AND already explains itself: a title the helper did not write.
const foreign = `(() => {
  const probe = document.createElement("div");
  probe.id = "overflow-tips-probe";
  probe.title = "said by somebody else";
  probe.style.cssText = "position:fixed;left:0;top:0;width:40px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;";
  probe.textContent = "a text much longer than forty pixels can hold";
  document.body.appendChild(probe);
  probe.dispatchEvent(new PointerEvent("pointerover", { bubbles: true }));
  const answer = { title: probe.title, ours: probe.dataset.overflowTip !== undefined };
  probe.remove();
  return answer;
})()`;

try {
  await api.ask(`(() => { xlideBridge.shell.docks.reveal("problems"); return true; })()`);
  // Wait briefly for any real findings from the loaded fixture; on clean fixtures (such as
  // FolderFixture.xlsm) we fall back to a temporary .row/.message inside #panel-list so the
  // harness tests the real stylesheet and overflowtips.ts hover logic regardless of fixture.
  let hasRealFinding = false;
  for (let waited = 0; waited < 2500; waited += 100) {
    if ((await api.ask(message(false))) !== null) {
      hasRealFinding = true;
      break;
    }
    await wait(100);
  }

  const roomy = await api.ask(statusBar);

  await api.ask(squeeze);
  await wait(500);

  let cut = await api.ask(message(false));
  if (!hasRealFinding || !cut || !cut.clipped) {
    await api.ask(ensureSyntheticFinding);
    await wait(100);
    cut = await api.ask(message(false));
  }
  check("a finding's message keeps to one line when the pane is narrow",
    cut !== null && cut.lines === 1, `${cut?.lines} line(s) for ${JSON.stringify((cut?.text ?? "").slice(0, 60))}`);
  check("and is cut there, which is what the tooltip is for",
    cut !== null && cut.clipped === true, `scroll width against client width says clipped=${cut?.clipped}`);
  const hovered = await api.ask(message(true));
  check("a hover gives the cut message its whole text",
    hovered !== null && hovered.ours === true && hovered.title === hovered.text.replace(/\s+/g, " ").trim(),
    `title ${JSON.stringify((hovered?.title ?? "").slice(0, 60))}`);

  const squeezedBar = await api.ask(statusBar);
  check("the status bar stays one row however long the procedure's name",
    squeezedBar.rows === 1 && squeezedBar.height === roomy.height,
    `${squeezedBar.rows} row(s), ${squeezedBar.height}px against ${roomy.height}px with room`);

  // A long notice on the bar. Its text is one line and is cut, but a cut box still asks for
  // its whole width when the page's one column is sized, and the column was `1fr`, which is
  // never narrower than what is in it: the toolbar, the editor and the bar all grew past the
  // window's edge for as long as the notice stood (seen at 624px, after a failed compile).
  const noticed = await api.ask(`(() => {
    const notice = document.getElementById("status-notice");
    const was = { text: notice.textContent, shown: notice.classList.contains("visible") };
    notice.textContent = "Compile error in Module1: " + "Expected: end of statement, and more of the same. ".repeat(6);
    notice.classList.add("visible");
    const shell = document.getElementById("shell").getBoundingClientRect();
    const past = ["toolbar", "main", "status"].map((id) => [id, document.getElementById(id).getBoundingClientRect().right - shell.right])
      .filter(([, by]) => by > 1).map(([id, by]) => id + " by " + Math.round(by) + "px");
    const cut = notice.scrollWidth > notice.clientWidth;
    notice.textContent = was.text;
    notice.classList.toggle("visible", was.shown);
    return { past, cut };
  })()`);
  check("a long notice is cut on the bar and pushes nothing past the window's edge",
    noticed.past.length === 0 && noticed.cut === true,
    noticed.past.length ? `past the edge: ${noticed.past.join(", ")}` : `cut=${noticed.cut}`);

  const other = await api.ask(foreign);
  check("a title somebody else wrote is left alone",
    other.title === "said by somebody else" && other.ours === false, JSON.stringify(other));

  await api.ask(release);
  await wait(500);

  // With room again, the same hover takes the tooltip back - if the message now fits.
  const wide = await api.ask(message(true));
  check("and with room again the tooltip goes, or still says the whole text",
    wide !== null && (wide.clipped ? wide.title === wide.text.replace(/\s+/g, " ").trim() : wide.title === null),
    `clipped=${wide?.clipped}, title ${JSON.stringify(wide?.title)}`);
} finally {
  await api.ask(removeSyntheticFinding).catch(() => { });
  await api.ask(release).catch(() => { });
}

process.exitCode = done();

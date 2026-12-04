/*
 * The interface text size (#202): everything outside the code scales, the code does not.
 *
 * The host applies the setting as the browser's own zoom factor, so what is measured is what
 * the SCREEN gets: a CSS pixel count times devicePixelRatio. Every reading is a ratio against
 * the same reading at the default size, 12, which keeps the display's own scaling out of it.
 *
 *   - the page's zoom follows the setting, from the host's route and from the dialog's path;
 *   - the interface's text grows and shrinks on screen with it;
 *   - the code text stays the size its own zoom gives it;
 *   - a form on the designer's canvas stays the size it will run at;
 *   - nothing spills: the page never needs a scroll bar of its own, and the status bar stays
 *     inside the window, at the smallest size and the largest;
 *   - the Object Browser, a page of its own, follows too.
 *
 * Run against the debug fixture:
 *   node tools\harness\ui-text-size.mjs
 */

import { open, reporter, wait, waitFor } from "./xlide-api.mjs";

const api = await open();
const project = await api.project();
const { check, done } = reporter();
const FORM = `Size${process.pid % 10000}`;

const restore = await api.settings();

const READ = `(() => {
  const dpr = devicePixelRatio;
  const px = (selector) => {
    const element = document.querySelector(selector);
    return element ? parseFloat(getComputedStyle(element).fontSize) * dpr : null;
  };
  const form = document.querySelector(".dc-form");
  const status = document.getElementById("status").getBoundingClientRect();
  return JSON.stringify({
    dpr,
    tree: px("#sidebar-tree"),
    status: px("#status"),
    code: px(".designer-markup .monaco-editor .view-lines") ?? px(".editor-group .monaco-editor .view-lines"),
    form: form ? form.getBoundingClientRect().width * dpr : null,
    spillsWide: document.documentElement.scrollWidth > innerWidth,
    spillsTall: document.documentElement.scrollHeight > innerHeight,
    // Against the visual viewport, which keeps its fraction. innerHeight is a whole number,
    // and at a zoom that does not divide the window evenly it rounds down: a window 1126
    // pixels tall is 675.6 at 20px and innerHeight says 675, so a status bar that ends
    // exactly at the window's edge read as 0.6 outside it.
    statusInside: status.bottom <= visualViewport.height + 0.5 && status.right <= visualViewport.width + 0.5,
  });
})()`;

// `ask` unwraps one layer; a script that stringifies its own answer may arrive as text or parsed.
const read = async (surface) => {
  const answer = await api.ask(surface ? "JSON.stringify({ dpr: devicePixelRatio })" : READ, surface);
  return typeof answer === "string" ? JSON.parse(answer) : answer;
};

/** Sets the size and waits for the page's zoom to be the base's times size / 12. */
const sized = async (size, base, how = "route") => {
  if (how === "dialog") {
    await api.act("settings", { key: "uiFontSize", value: size });
  } else {
    await api.settings({ uiFontSize: size });
  }

  const wanted = base.dpr * size / 12;
  return waitFor(`the page to be zoomed for ${size}px`, async () => {
    const now = await read();
    // The code is re-asked by the page when the setting arrives, a beat after the zoom does.
    return Math.abs(now.dpr - wanted) < 0.01 && Math.abs(now.code - base.code) < 0.6 ? now : null;
  }, { budgetMs: 8000 }).catch(async () => read());
};

const near = (value, wanted, slack) => value !== null && Math.abs(value - wanted) <= slack;

try {
  await api.settings({ uiFontSize: 12, editorZoom: 100 });
  await api.component("remove", { name: FORM, project: project.projectId }).catch(() => { });
  await api.component("add", { kind: "form", name: FORM, project: project.projectId });
  await api.pane("open", { module: FORM, project: project.projectId, face: "design" });
  await waitFor("the form to be drawn on the canvas", async () => ((await read()).form ? true : null), { budgetMs: 15000 });
  await wait(500);

  const base = await read();
  check("at 12 the page is as it was before there was a setting",
    base.tree !== null && base.code !== null && !base.spillsWide && !base.spillsTall,
    JSON.stringify(base));

  for (const size of [9, 16, 20]) {
    const now = await sized(size, base);
    const ratio = size / 12;
    check(`${size}px: the page's zoom follows the setting`, near(now.dpr, base.dpr * ratio, 0.01),
      `devicePixelRatio ${now.dpr}, wanted ${(base.dpr * ratio).toFixed(3)}`);
    check(`${size}px: the interface's text is that much ${ratio > 1 ? "larger" : "smaller"} on screen`,
      near(now.tree, base.tree * ratio, 0.3) && near(now.status, base.status * ratio, 0.3),
      `tree ${now.tree?.toFixed(2)} (was ${base.tree.toFixed(2)}), status bar ${now.status?.toFixed(2)} (was ${base.status.toFixed(2)})`);
    check(`${size}px: the code text keeps its size`, near(now.code, base.code, 0.1),
      `${now.code?.toFixed(3)} screen pixels, was ${base.code.toFixed(3)}`);
    check(`${size}px: the form on the canvas keeps its size`, near(now.form, base.form, 1.5),
      `${now.form?.toFixed(1)} screen pixels wide, was ${base.form.toFixed(1)}`);
    check(`${size}px: nothing spills out of the window`,
      !now.spillsWide && !now.spillsTall && now.statusInside,
      `wide ${now.spillsWide}, tall ${now.spillsTall}, status bar inside ${now.statusInside}`);
  }

  const dialled = await sized(14, base, "dialog");
  check("the dialog's own change reaches the zoom and the store",
    near(dialled.dpr, base.dpr * 14 / 12, 0.01) && (await api.settings()).uiFontSize === 14,
    `devicePixelRatio ${dialled.dpr}, stored ${(await api.settings()).uiFontSize}`);

  /* ---- the Object Browser, a page of its own ---------------------------------------------- */

  await api.command("objectBrowser");
  const palette = await waitFor("the Object Browser's page to answer", async () => {
    const state = await api.state();
    return state.paletteOpen && state.paletteVisible ? read("palette").catch(() => null) : null;
  }, { budgetMs: 20000 }).catch(() => null);
  check("the Object Browser opens at the same size", palette !== null && near(palette.dpr, base.dpr * 14 / 12, 0.01),
    `devicePixelRatio ${palette?.dpr}, wanted ${(base.dpr * 14 / 12).toFixed(3)}`);

  await api.settings({ uiFontSize: 18 });
  const followed = await waitFor("the Object Browser to follow a change", async () => {
    const now = await read("palette");
    return near(now.dpr, base.dpr * 18 / 12, 0.01) ? now : null;
  }, { budgetMs: 8000 }).catch(() => read("palette"));
  check("and follows a change made while it is open", near(followed.dpr, base.dpr * 18 / 12, 0.01),
    `devicePixelRatio ${followed.dpr}, wanted ${(base.dpr * 18 / 12).toFixed(3)}`);
  await api.paletteHide();

  /* ---- the range --------------------------------------------------------------------------- */

  await api.settings({ uiFontSize: 400 });
  check("a size above the range is held to 20", (await api.settings()).uiFontSize === 20, String((await api.settings()).uiFontSize));
  await api.settings({ uiFontSize: 2 });
  check("a size below it is held to 9", (await api.settings()).uiFontSize === 9, String((await api.settings()).uiFontSize));
} finally {
  await api.settings({ uiFontSize: restore.uiFontSize ?? 12, editorZoom: restore.editorZoom ?? 100 }).catch(() => { });
  await api.paletteHide().catch(() => { });
  await api.pane("close", { module: FORM, project: project.projectId, face: "design", answer: "discard" }).catch(() => { });
  await api.pane("close", { module: FORM, project: project.projectId, answer: "discard" }).catch(() => { });
  await api.component("remove", { name: FORM, project: project.projectId }).catch(() => { });
}

done();

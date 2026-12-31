// Verifies breakpoint gutter hover, click toggle, computed brightness/opacity, tooltip activation,
// non-breakable refused cross + tooltip, C# breakability parity (Else and _ continuation),
// margin context menu + Shift+Click conditional/logpoint glyphs, bookmark co-existence,
// and split-editor cross-module gutter clicks under a stationary hardware pointer (#637).
//
// Uses real CDP Input.dispatchMouseEvent at fixed (x, y) coordinates with zero 1-pixel movement
// between clicks so both BridgeDebugger's preview collection and Monaco's GlyphHoverController
// are exercised end-to-end against the built editor bundle.
//
// NO BACKTICKS inside DRIVE (runPageProbe evaluates it directly).
import { runPageProbe } from "./page-probe.mjs";

const DRIVE = `(async () => {
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  for (let waited = 0; waited < 10000; waited += 100) {
    const hasMargin = Boolean(document.querySelector(".editor-group .monaco-editor .glyph-margin"));
    const hasLines = document.querySelectorAll(".editor-group .monaco-editor .view-line").length > 5;
    const badge = document.querySelector('.panel-tab[data-panel="breakpoints"] .tab-badge')?.textContent?.trim();
    // Wait for boot-time CodeLens view zones to mount so StableEditorScrollState.restore()
    // does not fire onDidScrollChange mid-hover and dismiss an active glyph tooltip.
    const lensesReady = (window.xlideUi?.state?.()?.lenses?.planned?.length ?? 0) > 0;
    if (hasMargin && hasLines && badge === "2" && (lensesReady || waited >= 2500)) {
      break;
    }
    await sleep(100);
  }
  if (document.fonts && document.fonts.ready) {
    await Promise.race([document.fonts.ready, sleep(2000)]);
  }
  await sleep(50);
  await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
  const checks = [];
  checks.push({
    name: "editor glyph margin rendered",
    ok: Boolean(document.querySelector(".editor-group .monaco-editor .glyph-margin")),
    detail: null,
  });
  return { pass: checks.every((c) => c.ok), checks };
})()`;

const wait = (ms) => new Promise((r) => setTimeout(r, ms));

await runPageProbe({
  label: "xlide-breakpoint-gutter",
  drive: DRIVE,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const check = (name, ok, detail) => {
      verdict.checks.push({ name, ok: Boolean(ok), detail: detail ?? null });
    };

    const waitUntil = async (fn, budgetMs = 5000) => {
      const deadline = Date.now() + budgetMs;
      while (Date.now() < deadline) {
        const res = await fn();
        if (res) return res;
        await wait(60);
      }
      return null;
    };

    const coords = await inPage(`(() => {
      const ed = document.querySelector(".editor-group .monaco-editor");
      const margin = ed?.querySelector(".glyph-margin");
      const lines = [...(ed?.querySelectorAll(".view-lines .view-line") ?? [])]
        .map((el) => ({
          el,
          text: (el.textContent ?? "").replace(/\\u00a0/g, " ").trim(),
          rect: el.getBoundingClientRect(),
        }))
        .sort((a, b) => a.rect.top - b.rect.top);
      if (!ed || !margin || lines.length === 0) return null;
      const mRect = margin.getBoundingClientRect();
      const x = Math.round(mRect.left + Math.min(10, mRect.width / 2));
      const execRow = lines.find((row) => row.text.includes("Exit Sub"));
      const elseRow = lines.find((row) => row.text === "Else");
      const contRow = lines.find((row) => row.text.includes("rowIndex * 2"));
      const endIfIdx = lines.findIndex((row) => row.text === "End If");
      const blankRow =
        (endIfIdx >= 0 && lines[endIfIdx + 1]?.text === "" ? lines[endIfIdx + 1] : null) ??
        lines.find((row) => row.text === "" && row.rect.top > mRect.top + 40 && row.rect.bottom < mRect.bottom - 40);
      const midY = (row) => (row ? Math.round(row.rect.top + row.rect.height / 2) : null);
      return {
        x,
        execY: midY(execRow),
        elseY: midY(elseRow),
        contY: midY(contRow),
        nonBreakableY: midY(blankRow),
      };
    })()`);

    check(
      "located viewport coordinates for executable, Else, continuation, and blank glyph-margin rows",
      Boolean(
        coords &&
        coords.execY &&
        coords.elseY &&
        coords.contY &&
        coords.nonBreakableY,
      ),
      JSON.stringify(coords),
    );
    if (!coords || !coords.execY || !coords.nonBreakableY) {
      return;
    }

    const readGutterAtY = (y, groupIndex = 0) =>
      inPage(`(() => {
        const groups = [...document.querySelectorAll(".editor-group")];
        const group = groups[${groupIndex}];
        const ed = group?.querySelector(".monaco-editor");
        const glyphs = [...(ed?.querySelectorAll(".glyph-margin-widgets .cgmr, .margin-view-overlays .cgmr") ?? [])];
        const hit = glyphs.find((el) => {
          const r = el.getBoundingClientRect();
          return r.height > 0 && ${y} >= r.top - 2 && ${y} <= r.bottom + 2;
        });
        const bpBadge = document.querySelector('.panel-tab[data-panel="breakpoints"] .tab-badge')?.textContent?.trim() ?? "0";
        const hoverWidgets = [...(ed?.querySelectorAll(".monaco-hover:not(.hidden)") ?? [])];
        const hoverText = hoverWidgets.map((el) => el.textContent?.trim() ?? "").filter(Boolean).join(" | ");
        const focusModel = window.xlideUi?.state?.()?.focus?.model ?? "";
        if (!hit) {
          return { present: false, classes: "", afterOpacity: null, afterLeft: null, bpBadge, hoverText, focusModel };
        }
        const afterStyle = getComputedStyle(hit, "::after");
        return {
          present: true,
          classes: hit.className,
          hasHover: hit.classList.contains("xlide-breakpoint-hover"),
          hasBright: hit.classList.contains("xlide-breakpoint-glyph"),
          hasDisabled: hit.classList.contains("xlide-breakpoint-disabled"),
          hasConditional: hit.classList.contains("xlide-breakpoint-conditional"),
          hasLogpoint: hit.classList.contains("xlide-breakpoint-logpoint"),
          hasBookmark: hit.classList.contains("xlide-bookmark"),
          hasRefused: hit.classList.contains("xlide-breakpoint-refused"),
          afterOpacity: afterStyle.opacity,
          afterLeft: afterStyle.left,
          bpBadge,
          hoverText,
          focusModel,
        };
      })()`);

    const moveMouse = async (x, y) => {
      await send(
        "Input.dispatchMouseEvent",
        { type: "mouseMoved", x, y, button: "none", buttons: 0 },
        sessionId,
      );
    };

    const clickStationary = async (x, y, modifiers = 0) => {
      await send(
        "Input.dispatchMouseEvent",
        {
          type: "mousePressed",
          x,
          y,
          button: "left",
          buttons: 1,
          clickCount: 1,
          modifiers,
        },
        sessionId,
      );
      await wait(30);
      await send(
        "Input.dispatchMouseEvent",
        {
          type: "mouseReleased",
          x,
          y,
          button: "left",
          buttons: 0,
          clickCount: 1,
          modifiers,
        },
        sessionId,
      );
    };

    const rightClick = async (x, y) => {
      await send(
        "Input.dispatchMouseEvent",
        {
          type: "mousePressed",
          x,
          y,
          button: "right",
          buttons: 2,
          clickCount: 1,
        },
        sessionId,
      );
      await wait(30);
      await send(
        "Input.dispatchMouseEvent",
        {
          type: "mouseReleased",
          x,
          y,
          button: "right",
          buttons: 0,
          clickCount: 1,
        },
        sessionId,
      );
    };

    const readContextMenu = () =>
      inPage(`(() => {
        const menu = document.querySelector('.menu-dropdown[role="menu"]');
        if (!menu) return null;
        return [...menu.querySelectorAll('.menu-item')].map((el) => {
          const r = el.getBoundingClientRect();
          return {
            label: el.querySelector('.menu-caption')?.textContent?.trim() ?? '',
            disabled: el.classList.contains('disabled') || el.getAttribute('aria-disabled') === 'true',
            x: Math.round(r.left + r.width / 2),
            y: Math.round(r.top + r.height / 2),
          };
        });
      })()`);

    // Baseline: demo starts with 2 breakpoints (lines 17 and 30); "Exit Sub" has none.
    const beforeHover = await readGutterAtY(coords.execY);
    check(
      "executable line starts with no glyph and Breakpoints badge = 2",
      !beforeHover.present && beforeHover.bpBadge === "2",
      JSON.stringify(beforeHover),
    );

    // Step 1: Move cursor onto executable line's glyph margin -> dimmed hover dot (opacity 0.4).
    await moveMouse(coords.x, coords.execY);
    const step1 = await waitUntil(async () => {
      const s = await readGutterAtY(coords.execY);
      return s.hasHover && !s.hasBright ? s : null;
    });
    check(
      "Step 1: hovering breakable margin displays dimmed preview icon (opacity 0.4)",
      Boolean(step1 && step1.afterOpacity === "0.4"),
      JSON.stringify(step1),
    );

    // Step 2: Click WITHOUT moving cursor 1 pixel -> immediately bright (opacity 1), badge +1, tooltip activates.
    await clickStationary(coords.x, coords.execY);
    const step2Immediate = await waitUntil(async () => {
      const s = await readGutterAtY(coords.execY);
      return s.hasBright && !s.hasHover && s.bpBadge === "3" ? s : null;
    });
    check(
      "Step 2a: clicking dim icon immediately updates to bright (opacity 1) and Breakpoints +1 without moving cursor",
      Boolean(step2Immediate && step2Immediate.afterOpacity === "1"),
      JSON.stringify(step2Immediate),
    );

    const step2Tooltip = await waitUntil(async () => {
      const s = await readGutterAtY(coords.execY);
      return s.hoverText.includes("Breakpoint") ? s : null;
    }, 3000);
    check(
      "Step 2b: Breakpoint glyph tooltip activates under stationary cursor after click",
      Boolean(step2Tooltip),
      JSON.stringify(step2Tooltip),
    );

    // Step 4: Click AGAIN WITHOUT moving cursor 1 pixel -> breakpoint removed (-1), tooltip dismissed,
    // and dimmed hover preview icon is immediately restored (never blank!).
    await clickStationary(coords.x, coords.execY);
    const step4 = await waitUntil(async () => {
      const s = await readGutterAtY(coords.execY);
      return s.hasHover &&
        !s.hasBright &&
        s.bpBadge === "2" &&
        !s.hoverText.includes("Breakpoint")
        ? s
        : null;
    });
    check(
      "Step 4: clicking active breakpoint removes it (-1), hides tooltip, and restores dim preview icon under stationary cursor",
      Boolean(step4 && step4.afterOpacity === "0.4"),
      JSON.stringify(step4),
    );

    // Step 5: Click a THIRD time WITHOUT moving cursor 1 pixel -> immediately bright again (+1).
    await clickStationary(coords.x, coords.execY);
    const step5 = await waitUntil(async () => {
      const s = await readGutterAtY(coords.execY);
      return s.hasBright &&
        !s.hasHover &&
        s.bpBadge === "3" &&
        s.afterOpacity === "1"
        ? s
        : null;
    });
    check(
      "Step 5: clicking again under stationary cursor immediately activates bright icon (+1)",
      Boolean(step5),
      JSON.stringify(step5),
    );

    // Step 6: Refused non-breakable row displays cross, activates explanatory tooltip, and disables Toggle Breakpoint in margin menu.
    await moveMouse(coords.x, coords.nonBreakableY);
    const refusedBeforeClick = await waitUntil(async () => {
      const s = await readGutterAtY(coords.nonBreakableY);
      return s.hasRefused ? s : null;
    });
    const refusedTooltip = await waitUntil(async () => {
      const s = await readGutterAtY(coords.nonBreakableY);
      return s.hoverText.includes("Breakpoint not allowed on this line")
        ? s
        : null;
    }, 4000);
    const refusedHoverDiag = refusedTooltip
      ? null
      : await inPage(`(() => {
          const ed = window.xlideBridge?.workspace?.activeEditor?.();
          const c = ed?.getContribution?.("editor.contrib.marginHover");
          const w = c?._glyphWidget;
          return {
            scrollTop: ed?.getScrollTop?.() ?? null,
            hasContrib: Boolean(c),
            isVisible: Boolean(w?._isVisible),
            opts: w?._hoverComputerOptions ?? null,
            opState: w?._hoverOperation?._state ?? null,
          };
        })()`);
    await clickStationary(coords.x, coords.nonBreakableY);
    await wait(150);
    const refusedAfterClick = await readGutterAtY(coords.nonBreakableY);
    check(
      "non-breakable line displays refused cross + explanatory tooltip and refuses clicks",
      Boolean(
        refusedBeforeClick &&
        refusedTooltip &&
        refusedAfterClick.hasRefused &&
        !refusedAfterClick.hasBright &&
        refusedAfterClick.bpBadge === "3",
      ),
      JSON.stringify({
        refusedTooltip: refusedTooltip?.hoverText,
        refusedHoverDiag,
        refusedAfterClick,
      }),
    );

    await rightClick(coords.x, coords.nonBreakableY);
    const refusedMenu = await waitUntil(readContextMenu);
    const refusedToggleItem = refusedMenu?.find((i) =>
      i.label.includes("Toggle Breakpoint"),
    );
    const refusedEditItem = refusedMenu?.find((i) =>
      i.label.includes("Edit Condition"),
    );
    check(
      "margin context menu disables Toggle Breakpoint and Edit Condition on non-breakable line",
      Boolean(refusedToggleItem?.disabled && refusedEditItem?.disabled),
      JSON.stringify(refusedMenu),
    );
    await inPage(
      `(() => { document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true })); })()`,
    );
    await wait(80);

    // Step 7: C# CanCarry parity on standalone Else and physical _ continuation line.
    if (coords.elseY && coords.contY) {
      await moveMouse(coords.x, coords.elseY);
      const elseHover = await waitUntil(async () => {
        const s = await readGutterAtY(coords.elseY);
        return s.hasRefused ? s : null;
      });
      await moveMouse(coords.x, coords.contY);
      const contHover = await waitUntil(async () => {
        const s = await readGutterAtY(coords.contY);
        return s.hasRefused ? s : null;
      });
      check(
        "standalone Else and physical _ continuation lines show refused cross rather than dim dot",
        Boolean(elseHover?.hasRefused && contHover?.hasRefused),
        JSON.stringify({ elseHover, contHover }),
      );
    }

    // Step 8: Margin context menu Edit Condition / Logpoint + Shift+Click logpoint diamond + Bookmark separation.
    await moveMouse(coords.x, coords.execY);
    await rightClick(coords.x, coords.execY);
    const activeBpMenu = await waitUntil(readContextMenu);
    const removeBpItem = activeBpMenu?.find((i) =>
      i.label.includes("Remove Breakpoint"),
    );
    const editRuleItem = activeBpMenu?.find((i) =>
      i.label.includes("Edit Condition"),
    );
    check(
      "margin context menu offers Remove Breakpoint and Edit Condition / Logpoint on active breakpoint",
      Boolean(
        removeBpItem &&
        !removeBpItem.disabled &&
        editRuleItem &&
        !editRuleItem.disabled,
      ),
      JSON.stringify(activeBpMenu),
    );

    if (editRuleItem) {
      await moveMouse(editRuleItem.x, editRuleItem.y);
      await clickStationary(editRuleItem.x, editRuleItem.y);
      const modalOpened = await waitUntil(() =>
        inPage(`Boolean(document.querySelector("#bp-rule-card"))`),
      );
      await inPage(`(() => {
        const cond = document.querySelector("#bp-rule-condition");
        if (cond) cond.value = "total > 10";
        document.querySelector("#bp-rule-save")?.click();
      })()`);
      await moveMouse(coords.x, coords.execY);
      const condState = await waitUntil(async () => {
        const s = await readGutterAtY(coords.execY);
        return s.hasConditional && s.hoverText.includes("if: total > 10")
          ? s
          : null;
      }, 3000);
      check(
        "saving condition rule paints conditional '=' breakpoint glyph and shows 'if: total > 10' in gutter hover",
        Boolean(modalOpened && condState),
        JSON.stringify(condState),
      );

      // Shift+Click (modifiers = 8) on the glyph margin opens #bp-rule-card directly; set logpoint and submit via Enter key.
      await clickStationary(coords.x, coords.execY, 8);
      const shiftModalOpened = await waitUntil(() =>
        inPage(`Boolean(document.querySelector("#bp-rule-card"))`),
      );
      await inPage(`(() => {
        const log = document.querySelector("#bp-rule-log");
        if (log) {
          log.value = "total={total}";
          log.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
        }
      })()`);
      const enterDismissed = await waitUntil(() =>
        inPage(`!document.querySelector("#bp-rule-card")`),
      );
      await moveMouse(coords.x, coords.execY);
      const logState = await waitUntil(async () => {
        const s = await readGutterAtY(coords.execY);
        return s.hasLogpoint && s.hoverText.includes("log: total={total}")
          ? s
          : null;
      }, 3000);
      check(
        "Shift+Click opens rule modal, Enter key submits logpoint, and gutter glyph switches to diamond with logpoint hover",
        Boolean(shiftModalOpened && enterDismissed && logState),
        JSON.stringify(logState),
      );

      // Toggle Bookmark on the same line via margin menu -> both classes render with horizontal offset.
      await rightClick(coords.x, coords.execY);
      const bmMenu = await waitUntil(readContextMenu);
      const bmItem = bmMenu?.find((i) => i.label.includes("Toggle Bookmark"));
      if (bmItem) {
        await moveMouse(bmItem.x, bmItem.y);
        await clickStationary(bmItem.x, bmItem.y);
      }
      const bothGlyphs = await waitUntil(async () => {
        const s = await readGutterAtY(coords.execY);
        return s.hasBookmark && s.hasBright ? s : null;
      });
      check(
        "Bookmark and Breakpoint on the same line coexist with horizontal glyph offset",
        Boolean(
          bothGlyphs && Number.parseFloat(bothGlyphs.afterLeft ?? "0") >= 8,
        ),
        JSON.stringify(bothGlyphs),
      );

      // Step 8b: Inline rule validation (#bp-rule-error) blocks invalid unbalanced parentheses and clears on fix.
      await clickStationary(coords.x, coords.execY, 8);
      await waitUntil(() =>
        inPage(`Boolean(document.querySelector("#bp-rule-card"))`),
      );
      const validationCheck = await inPage(`(() => {
        const cond = document.querySelector("#bp-rule-condition");
        const err = document.querySelector("#bp-rule-error");
        if (!cond || !err) return null;
        cond.value = "total > (10";
        document.querySelector("#bp-rule-save")?.click();
        const blockedOpen = Boolean(document.querySelector("#bp-rule-card"));
        const errHidden = err.hidden;
        const errText = err.textContent?.trim() ?? "";
        cond.value = "total > 10";
        cond.dispatchEvent(new Event("input", { bubbles: true }));
        const clearedOnInput = err.hidden;
        document.querySelector("#bp-rule-save")?.click();
        return { blockedOpen, errHidden, errText, clearedOnInput, closedAfterFix: !document.querySelector("#bp-rule-card") };
      })()`);
      check(
        "rule modal validates unbalanced VBA expressions inline and clears error on edit",
        Boolean(
          validationCheck &&
          validationCheck.blockedOpen &&
          !validationCheck.errHidden &&
          validationCheck.errText.includes("parentheses") &&
          validationCheck.clearedOnInput &&
          validationCheck.closedAfterFix,
        ),
        JSON.stringify(validationCheck),
      );

      // Step 8c: Alt+Click (CDP modifiers = 1) mutes/disables breakpoint into hollow ring while preserving rules, then re-enables.
      await moveMouse(coords.x, coords.execY);
      await clickStationary(coords.x, coords.execY, 1);
      const mutedState = await waitUntil(async () => {
        const s = await readGutterAtY(coords.execY);
        return s.hasDisabled &&
          s.bpBadge === "3" &&
          s.hoverText.includes("Disabled") &&
          s.hoverText.includes("if: total > 10")
          ? s
          : null;
      }, 3000);
      await clickStationary(coords.x, coords.execY, 1);
      const unmutedState = await waitUntil(async () => {
        const s = await readGutterAtY(coords.execY);
        return s.hasBright && !s.hasDisabled && s.bpBadge === "3" ? s : null;
      }, 3000);
      check(
        "Alt+Click disables breakpoint into hollow ring with preserved rules and Alt+Click re-enables it",
        Boolean(mutedState && unmutedState),
        JSON.stringify({ mutedState, unmutedState }),
      );

      // Step 8d: Breakpoints pane Disable All / Enable All (#breakpoints-toggle-all) and live filter (#breakpoints-filter).
      await inPage(`(() => {
        document.querySelector('.panel-tab[data-panel="breakpoints"]')?.click();
      })()`);
      await inPage(
        `document.querySelector("#breakpoints-toggle-all")?.click()`,
      );
      const afterDisableAll = await waitUntil(() =>
        inPage(`(() => {
          const btn = document.querySelector("#breakpoints-toggle-all");
          const disabledRows = document.querySelectorAll("#breakpoints-list .bp-row.bp-disabled").length;
          const disabledGlyphs = document.querySelectorAll(".editor-group .xlide-breakpoint-disabled").length;
          return disabledRows === 3 && disabledGlyphs >= 1
            ? { btnText: btn?.textContent?.trim() ?? "", disabledRows, disabledGlyphs }
            : null;
        })()`),
      );
      await inPage(
        `document.querySelector("#breakpoints-toggle-all")?.click()`,
      );
      const afterEnableAll = await waitUntil(() =>
        inPage(`(() => {
          const btn = document.querySelector("#breakpoints-toggle-all");
          const disabledRows = document.querySelectorAll("#breakpoints-list .bp-row.bp-disabled").length;
          const activeRows = document.querySelectorAll("#breakpoints-list .bp-row").length;
          return disabledRows === 0 && activeRows === 3
            ? { btnText: btn?.textContent?.trim() ?? "", disabledRows, activeRows }
            : null;
        })()`),
      );
      check(
        "Breakpoints pane Disable All / Enable All mutes and re-arms all tracked breakpoints without losing them",
        Boolean(
          afterDisableAll &&
          afterDisableAll.btnText === "Enable All" &&
          afterEnableAll &&
          afterEnableAll.btnText === "Disable All",
        ),
        JSON.stringify({ afterDisableAll, afterEnableAll }),
      );

      const filterCheck = await inPage(`(() => {
        const input = document.querySelector("#breakpoints-filter");
        if (!input) return null;
        input.value = "zzz_no_match";
        input.dispatchEvent(new Event("input", { bubbles: true }));
        const zeroRows = document.querySelectorAll("#breakpoints-list .bp-row").length;
        const emptyText = document.querySelector("#breakpoints-list")?.textContent?.trim() ?? "";
        input.value = "Exit Sub";
        input.dispatchEvent(new Event("input", { bubbles: true }));
        const oneRow = document.querySelectorAll("#breakpoints-list .bp-row").length;
        input.value = "";
        input.dispatchEvent(new Event("input", { bubbles: true }));
        const restoredRows = document.querySelectorAll("#breakpoints-list .bp-row").length;
        return { zeroRows, emptyText, oneRow, restoredRows };
      })()`);
      check(
        "Breakpoints pane live filter narrows rows and shows filter-empty explanation",
        Boolean(
          filterCheck &&
          filterCheck.zeroRows === 0 &&
          filterCheck.emptyText.includes("match") &&
          filterCheck.oneRow === 1 &&
          filterCheck.restoredRows === 3,
        ),
        JSON.stringify(filterCheck),
      );

      // Step 8e: Next Breakpoint / Previous Breakpoint editor actions cycle caret across tracked lines.
      const navCheck = await inPage(`(async () => {
        window.xlideUi?.act("select", { clear: 1, line: 1, column: 1 });
        await window.xlideUi?.act("editorAction", { id: "xlide.breakpoint.next" });
        const line1 = window.xlideUi?.state?.()?.focus?.line ?? 0;
        await window.xlideUi?.act("editorAction", { id: "xlide.breakpoint.next" });
        const line2 = window.xlideUi?.state?.()?.focus?.line ?? 0;
        await window.xlideUi?.act("editorAction", { id: "xlide.breakpoint.previous" });
        const lineBack = window.xlideUi?.state?.()?.focus?.line ?? 0;
        return { line1, line2, lineBack };
      })()`);
      check(
        "Next Breakpoint and Previous Breakpoint commands cycle across tracked breakpoint lines",
        Boolean(
          navCheck &&
          navCheck.line1 === 17 &&
          navCheck.line2 > 17 &&
          navCheck.lineBack === 17,
        ),
        JSON.stringify(navCheck),
      );

      // Step 8f: Multi-workbook ScopeSelect, DevSurface breakpointsPane API (= N hit mode), minimap gutter markers,
      // Space/F2 row keyboard shortcuts, and Add Logpoint initial focus.
      const round4Check = await inPage(`(async () => {
        const scopeSel = document.querySelector("#breakpoints-scope-file");
        const scopeVisible = Boolean(scopeSel && !scopeSel.hidden);
        const narrowRes = window.xlideUi?.act("breakpointsPane", { file: "Book2.xlsm" });
        const narrowedEmpty = document.querySelector("#breakpoints-list")?.textContent?.trim() ?? "";
        const clearLabelNarrowed = document.querySelector("#breakpoints-clear span:last-child")?.textContent?.trim() ?? "";
        window.xlideUi?.act("breakpointsPane", { file: "all" });

        const ruleRes = window.xlideUi?.act("breakpointsPane", { row: 0, hitCount: "= 2" });
        const snapAfterRule = window.xlideUi?.state?.()?.breakpointsPane;
        const hitEqRendered = (document.querySelector("#breakpoints-list")?.textContent ?? "").includes("hit = 2");

        // Space on focused row 0 toggles enabled -> disabled -> enabled while keeping focus in list
        const row0 = document.querySelector('#breakpoints-list [data-bp-i="0"]');
        row0?.focus();
        row0?.dispatchEvent(new KeyboardEvent("keydown", { key: " ", bubbles: true, cancelable: true }));
        const disabledAfterSpace = window.xlideUi?.state?.()?.breakpointsPane?.rows?.[0]?.enabled === false;
        const focusedRowAfterSpace = document.activeElement?.getAttribute("data-bp-i");
        document.activeElement?.dispatchEvent(new KeyboardEvent("keydown", { key: " ", bubbles: true, cancelable: true }));
        const enabledAfterSecondSpace = window.xlideUi?.state?.()?.breakpointsPane?.rows?.[0]?.enabled === true;

        // F2 on focused row opens #bp-rule-card
        document.activeElement?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true, cancelable: true }));
        const f2OpenedModal = Boolean(document.querySelector("#bp-rule-card"));
        document.querySelector("#bp-rule-close")?.click();

        // Add Logpoint action focuses #bp-rule-log directly
        await window.xlideUi?.act("editorAction", { id: "xlide.breakpoint.addLogpoint" });
        const addLogFocusedId = document.activeElement?.id ?? "";
        document.querySelector("#bp-rule-close")?.click();

        // Minimap gutter marker pixels are painted onto Monaco's .minimap-decorations-layer canvas
        const hadMinimap = Boolean(window.xlideUi?.state?.()?.minimap?.setting);
        if (!hadMinimap) {
          await window.xlideUi?.act("editorAction", { id: "xlide.toggleMinimap" });
        }
        await new Promise((r) => setTimeout(r, 120));
        const minimapGutterPixels = (() => {
          const canvas = document.querySelector(".editor-group .monaco-editor canvas.minimap-decorations-layer");
          if (!canvas || !canvas.width || !canvas.height) return 0;
          const ctx = canvas.getContext("2d");
          if (!ctx) return 0;
          const stripW = Math.min(canvas.width, Math.max(8, Math.ceil(canvas.width * 0.2)));
          const data = ctx.getImageData(0, 0, stripW, canvas.height).data;
          let lit = 0;
          for (let i = 3; i < data.length; i += 4) {
            if (data[i] > 0) lit++;
          }
          return lit;
        })();
        if (!hadMinimap) {
          await window.xlideUi?.act("editorAction", { id: "xlide.toggleMinimap" });
        }

        return {
          scopeVisible,
          narrowDid: narrowRes?.did,
          narrowedEmpty,
          clearLabelNarrowed,
          ruleDid: ruleRes?.did,
          row0Mode: snapAfterRule?.rows?.[0]?.hitCountMode,
          hitEqRendered,
          disabledAfterSpace,
          focusedRowAfterSpace,
          enabledAfterSecondSpace,
          f2OpenedModal,
          addLogFocusedId,
          minimapGutterPixels,
        };
      })()`);
      check(
        "ScopeSelect workbook filter, DevSurface breakpointsPane (= N hit mode), Space/F2 row shortcuts, Add Logpoint focus, and minimap gutter markers work cleanly",
        Boolean(
          round4Check &&
          round4Check.scopeVisible &&
          round4Check.narrowDid &&
          round4Check.narrowedEmpty.includes("Book2.xlsm") &&
          round4Check.clearLabelNarrowed === "Clear File" &&
          round4Check.ruleDid &&
          round4Check.row0Mode === "eq" &&
          round4Check.hitEqRendered &&
          round4Check.disabledAfterSpace &&
          round4Check.focusedRowAfterSpace === "0" &&
          round4Check.enabledAfterSecondSpace &&
          round4Check.f2OpenedModal &&
          round4Check.addLogFocusedId === "bp-rule-log" &&
          round4Check.minimapGutterPixels > 0,
        ),
        JSON.stringify(round4Check),
      );
    }

    // Step 9: Split editor right (Group 0 = unfocused Module2, Group 1 = active Module1) and click
    // Module2's executable glyph margin directly while Group 1 is focused.
    await inPage(`window.xlideUi?.act("split", { direction: "right" })`);
    const splitReadyAt = Date.now();
    const splitCoords = await waitUntil(() =>
      inPage(`(() => {
        const groups = [...document.querySelectorAll(".editor-group")];
        if (groups.length < 2) return null;
        const g0 = groups[0];
        const ed0 = g0.querySelector(".monaco-editor");
        const margin0 = ed0?.querySelector(".glyph-margin");
        const hasLens = Boolean(ed0?.querySelector(".codelens-decoration"));
        if (!hasLens && ${Date.now() - splitReadyAt} < 1500) return null;
        const lines0 = [...(ed0?.querySelectorAll(".view-lines .view-line") ?? [])].map((el) => ({
          text: (el.textContent ?? "").replace(/\\u00a0/g, " ").trim(),
          rect: el.getBoundingClientRect(),
        }));
        const targetRow = lines0.find((r) => r.text.includes("total = 2.5"));
        if (!margin0 || !targetRow || targetRow.rect.height === 0) return null;
        const mRect = margin0.getBoundingClientRect();
        return {
          focusBefore: window.xlideUi?.state?.()?.focus?.model ?? "",
          x: Math.round(mRect.left + Math.min(10, mRect.width / 2)),
          y: Math.round(targetRow.rect.top + targetRow.rect.height / 2),
        };
      })()`),
    );
    let splitAfter = null;
    if (splitCoords) {
      await moveMouse(splitCoords.x, splitCoords.y);
      await clickStationary(splitCoords.x, splitCoords.y);
      splitAfter = await waitUntil(async () => {
        const s = await readGutterAtY(splitCoords.y, 0);
        return s.focusModel.endsWith("/Module2") &&
          s.hasBright &&
          s.bpBadge === "4"
          ? s
          : null;
      });
    }
    check(
      "clicking glyph margin in unfocused split group activates that module and toggles its breakpoint without losing first module's breakpoints",
      Boolean(
        splitCoords &&
        splitCoords.focusBefore.endsWith("/Module1") &&
        splitAfter &&
        splitAfter.afterOpacity === "1",
      ),
      JSON.stringify({ splitCoords, splitAfter }),
    );

    // Both split panes keep their visible breakpoint dots simultaneously when focus moves to Group 0.
    const bothSplitPanesVisible = await inPage(`(() => {
      const groups = [...document.querySelectorAll(".editor-group")];
      if (groups.length < 2) return null;
      const g0Dots = groups[0].querySelectorAll(".xlide-breakpoint-glyph").length;
      const g1Dots = groups[1].querySelectorAll(".xlide-breakpoint-glyph").length;
      return { g0Dots, g1Dots };
    })()`);
    check(
      "both split editor panes simultaneously display their respective breakpoint glyphs when focus switches",
      Boolean(
        bothSplitPanesVisible &&
        bothSplitPanesVisible.g0Dots >= 1 &&
        bothSplitPanesVisible.g1Dots >= 1,
      ),
      JSON.stringify(bothSplitPanesVisible),
    );
  },
});

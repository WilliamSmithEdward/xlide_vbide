// Drives the BUILT editor and Object Browser pages (ui/editor/dist) in headless Edge across
// all 24 supported languages (#438):
// - Startup language welcome modal auto-detection (ja-JP -> ja, ar-SA -> ar RTL, tlh-KL -> en),
//   A-to-Z English-name option order, live 24-language modal preview, comfortable inset padding
//   and header spacing at 1280px and narrow 480px viewports, and atomic Apply hot-reload.
// - Full 24-language UI/UX and visual glitch audit across dark and light themes and narrow 620px
//   shell squeeze: zero raw `ui.*` keys or HTML entity double-escaping, zero horizontal shell
//   overflow, 1-row status bar, single-line ellipsis on tabs/rows/buttons/labels, tall-script
//   vertical headroom (bn, hi, mr, te, ar, arz, ur, vi), and RTL spatial/code LTR isolation
//   (ar, arz, he, ur).
// - Standalone Object Browser (`/index.html?view=objbrowser&uiLang=...`) localization in Japanese and Arabic.

import { runPageProbe } from "./page-probe.mjs";

const DRIVE = `(async () => {
  try {
    const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
    const act = (name, args) => window.xlideUi.act(name, args ?? {});
    const state = () => window.xlideUi.state();
    const waitFor = async (until, limitMs = 10000) => {
      for (let waited = 0; waited < limitMs; waited += 50) {
        if (until()) return true;
        await sleep(50);
      }
      return !!until();
    };

    const EXPECTED_CODES = [
      'bn', 'arz', 'en', 'fr', 'de', 'ha', 'he', 'hi',
      'id', 'it', 'ja', 'ko', 'zh-cn', 'zh-tw', 'mr', 'pcm',
      'pt-br', 'ru', 'es', 'ar', 'sw', 'te', 'ur', 'vi'
    ];
    const RTL_CODES = new Set(['ar', 'arz', 'he', 'ur']);
    const TALL_CODES = new Set(['bn', 'hi', 'mr', 'te', 'ar', 'arz', 'ur', 'vi']);
    const SHAPED_SCRIPT_CODES = new Set(['ar', 'arz', 'ur', 'hi', 'mr', 'bn', 'te']);

    const checks = [];
    const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

    // Counts vertically distinct line rows (inline icons/badges on the same row overlap vertically).
    const countLines = (el) => {
      if (!el) return 0;
      const range = document.createRange();
      range.selectNodeContents(el);
      const rects = [...range.getClientRects()]
        .filter((r) => r.width > 0.5 && r.height > 0.5)
        .sort((a, b) => a.top - b.top);
      let rows = 0;
      let bottom = -Infinity;
      for (const r of rects) {
        if (r.top >= bottom - 2) rows += 1;
        bottom = Math.max(bottom, r.bottom);
      }
      return rows;
    };

    const statusRows = () => {
      const bar = document.getElementById('status');
      if (!bar) return 0;
      const boxes = [...bar.children]
        .filter((one) => one.getClientRects().length > 0)
        .map((one) => one.getBoundingClientRect())
        .sort((a, b) => a.top - b.top);
      let rows = 0;
      let bottom = -Infinity;
      for (const box of boxes) {
        if (box.top >= bottom - 2) rows += 1;
        bottom = Math.max(bottom, box.bottom);
      }
      return rows;
    };

    const WELCOME_CONTENT_SELECTORS = [
      '#language-welcome-title',
      '#language-welcome-close',
      '#language-welcome-banner',
      '.language-welcome-field',
      '.language-welcome-checkbox',
      '.language-welcome-buttons',
      '#language-welcome-disclaimer',
    ];

    const measureWelcomeInsets = () => {
      const card = document.getElementById('language-welcome-card');
      if (!card) return { ok: false, detail: 'missing #language-welcome-card' };
      const cr = card.getBoundingClientRect();
      const parts = WELCOME_CONTENT_SELECTORS
        .map((sel) => card.querySelector(sel))
        .filter((el) => el && el.getClientRects().length > 0);
      if (parts.length < 5) return { ok: false, detail: 'missing welcome content parts: ' + parts.length };
      let minTop = Infinity;
      let minLeft = Infinity;
      let minRight = Infinity;
      let minBottom = Infinity;
      for (const part of parts) {
        const r = part.getBoundingClientRect();
        minTop = Math.min(minTop, r.top - cr.top);
        minLeft = Math.min(minLeft, r.left - cr.left);
        minRight = Math.min(minRight, cr.right - r.right);
        minBottom = Math.min(minBottom, cr.bottom - r.bottom);
      }
      const titleRect = card.querySelector('#language-welcome-title')?.getBoundingClientRect();
      const closeRect = card.querySelector('#language-welcome-close')?.getBoundingClientRect();
      const dir = card.getAttribute('dir') || 'ltr';
      const headGap = titleRect && closeRect
        ? (dir === 'rtl' ? titleRect.left - closeRect.right : closeRect.left - titleRect.right)
        : -1;
      const ok = minTop >= 14 && minLeft >= 14 && minRight >= 14 && minBottom >= 14 && headGap >= 6;
      return {
        ok,
        detail: JSON.stringify({
          top: Math.round(minTop),
          left: Math.round(minLeft),
          right: Math.round(minRight),
          bottom: Math.round(minBottom),
          headGap: Math.round(headGap),
          cardWidth: Math.round(cr.width),
        }),
      };
    };

    const measureSettingsInsets = () => {
      const card = document.getElementById('settings-card');
      if (!card) return { ok: false, detail: 'missing #settings-card' };
      const cr = card.getBoundingClientRect();
      const title = card.querySelector('#settings-head > span');
      const closeBtn = document.getElementById('settings-close');
      const firstRowLabel = card.querySelector('.settings-row .settings-label');
      const firstRowCtrl = card.querySelector('.settings-row select, .settings-row input, .settings-row .settings-segment');
      const samples = [title, closeBtn, firstRowLabel, firstRowCtrl].filter((el) => el && el.getClientRects().length > 0);
      if (samples.length < 3) return { ok: false, detail: 'missing settings samples' };
      let minTop = Infinity;
      let minLeft = Infinity;
      let minRight = Infinity;
      for (const s of samples) {
        const r = s.getBoundingClientRect();
        minTop = Math.min(minTop, r.top - cr.top);
        minLeft = Math.min(minLeft, r.left - cr.left);
        minRight = Math.min(minRight, cr.right - r.right);
      }
      const ok = minTop >= 9 && minLeft >= 12 && minRight >= 12;
      return {
        ok,
        detail: JSON.stringify({
          top: Math.round(minTop),
          left: Math.round(minLeft),
          right: Math.round(minRight),
          cardWidth: Math.round(cr.width),
        }),
      };
    };

    const findTextLeaks = (root) => {
      const bad = [];
      const leakRe = /(?:\\bui\\.(?:vbide|views|webviews|commands|engine)\\.[A-Za-z0-9_.]+|\\{[A-Za-z_][A-Za-z0-9_]*\\}|&amp;|&lt;|&gt;|&quot;|&#39;|\\uFFFD|\\u2014)/;
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT);
      let node = root;
      while (node) {
        if (node instanceof HTMLElement && !node.closest('.monaco-editor')) {
          for (const attr of ['placeholder', 'title', 'aria-label']) {
            const val = node.getAttribute(attr);
            if (val && leakRe.test(val)) {
              bad.push((node.id || node.className || node.tagName) + '[' + attr + ']=' + val.slice(0, 60));
            }
          }
          for (const child of node.childNodes) {
            if (child.nodeType === Node.TEXT_NODE) {
              const txt = child.nodeValue || '';
              if (leakRe.test(txt)) {
                bad.push((node.id || node.className || node.tagName) + ':' + txt.trim().slice(0, 60));
              }
            }
          }
        }
        node = walker.nextNode();
      }
      return bad;
    };

    // ---- 1. Boot on /index.html?welcome=1&lang=ja-JP: auto-popup + ja detection + A-to-Z order ----
    await waitFor(() => document.querySelectorAll('.tab').length >= 2);
    await waitFor(() => state().languageDialog?.open === true);

    const initialDialog = state().languageDialog;
    const welcomeSelect = document.getElementById('language-welcome-select');
    const optionCodes = welcomeSelect ? [...welcomeSelect.options].map((o) => o.value) : [];

    check('startup welcome modal opens automatically and pre-selects detected Office/OS language (ja-JP -> ja)',
      initialDialog?.open === true && initialDialog?.selectedLanguage === 'ja' && welcomeSelect?.value === 'ja',
      JSON.stringify(initialDialog));

    check('startup language dropdown has dir=ltr and lists all 24 languages in exact A-to-Z English order',
      welcomeSelect?.getAttribute('dir') === 'ltr'
        && JSON.stringify(optionCodes) === JSON.stringify(EXPECTED_CODES),
      optionCodes.join(','));

    const links = [...document.querySelectorAll('#language-welcome-card button.language-welcome-link')];
    const anchorCount = document.querySelectorAll('#language-welcome-card a').length;
    const readmeLink = links.find((b) => (b.textContent || '').includes('locales/README.md'));
    const issuesLink = links.find((b) => (b.textContent || '').includes('WilliamSmithEdward/xlide_vbide'));
    const disclaimerText = document.getElementById('language-welcome-disclaimer')?.textContent || '';
    check('welcome modal renders safe button links (zero <a href>), Japanese AI disclaimer, and dir=ltr repository identifiers',
      anchorCount === 0
        && !!readmeLink
        && readmeLink.getAttribute('dir') === 'ltr'
        && !!issuesLink
        && issuesLink.getAttribute('dir') === 'ltr'
        && /[\\u3040-\\u30FF\\u4E00-\\u9FFF]/.test(disclaimerText),
      disclaimerText);

    const welcomeInsets = measureWelcomeInsets();
    check('welcome modal keeps >= 14px content inset padding on all four sides and separated header controls at 1280px',
      welcomeInsets.ok, welcomeInsets.detail);

    // Preview all 24 languages live inside the welcome modal and verify inset + dir + zero leaks.
    const modalPreviewFailures = [];
    for (const code of EXPECTED_CODES) {
      act('languageDialog', { select: code });
      const card = document.getElementById('language-welcome-card');
      const expectedDir = RTL_CODES.has(code) ? 'rtl' : 'ltr';
      const actualDir = card?.getAttribute('dir');
      const ins = measureWelcomeInsets();
      const leaks = card ? findTextLeaks(card) : ['missing card'];
      if (actualDir !== expectedDir || !ins.ok || leaks.length > 0) {
        modalPreviewFailures.push(code + ':dir=' + actualDir + ',insets=' + ins.detail + ',leaks=' + leaks.join('|'));
      }
    }
    check('previewing all 24 languages in welcome modal updates copy, dir, and keeps clean inset geometry',
      modalPreviewFailures.length === 0,
      modalPreviewFailures.join('; ') || null);

    // Apply Japanese with "Don't show this again" checked.
    act('languageDialog', { select: 'ja', dontShowAgain: true, press: 'apply' });
    await waitFor(() => document.documentElement.lang === 'ja' && !state().languageDialog?.open);
    await sleep(80);

    const afterApply = state();
    const firstDockTabText = document.querySelector('.panel-tab')?.textContent || '';
    check('clicking Apply closes welcome modal, persists language + welcomeDismissed, and hot-reloads shell into Japanese',
      !afterApply.languageDialog?.open
        && afterApply.settings?.language === 'ja'
        && afterApply.settings?.languageWelcomeDismissed === true
        && /[\\u3040-\\u30FF\\u4E00-\\u9FFF]/.test(firstDockTabText),
      JSON.stringify({ language: afterApply.settings?.language, dismissed: afterApply.settings?.languageWelcomeDismissed, firstDockTabText }));

    // Verify manual language picker omits "Don't show this again" checkbox, and Power Query tree starts collapsed by default.
    act('languageDialog');
    const manualHasCheckbox = Boolean(document.getElementById('language-welcome-dismiss'));
    act('languageDialog', { press: 'close' });
    check('manual language picker omits startup-only "Don\\'t show this again" checkbox', !manualHasCheckbox, String(manualHasCheckbox));

    await waitFor(() => document.querySelectorAll('.tree-pq-root').length > 0, 3000);
    const pqRoots = [...document.querySelectorAll('.tree-pq-root')];
    const pqWorkbooks = state().explorer?.powerQuery?.workbooks ?? [];
    const pqStartsCollapsed = pqRoots.length > 0
      && pqWorkbooks.length > 0
      && pqRoots.every((r) => r.getAttribute('aria-expanded') === 'false')
      && document.querySelectorAll('.tree-pq-item, .tree-pq-empty').length === 0
      && pqWorkbooks.every((w) => w.expanded === false);
    // Click to expand and verify localized Japanese empty state, then click again to collapse.
    pqRoots[0]?.click();
    const expandedEmptyText = document.querySelector('.tree-pq-empty')?.textContent || '';
    const expandedLocalized = /[\\u3040-\\u30FF\\u4E00-\\u9FFF]/.test(expandedEmptyText);
    document.querySelector('.tree-pq-root')?.click();
    const recollapsed = document.querySelector('.tree-pq-root')?.getAttribute('aria-expanded') === 'false'
      && document.querySelectorAll('.tree-pq-empty').length === 0;
    check('Explorer Power Query tree sections start collapsed by default and localize empty state when expanded',
      pqStartsCollapsed && expandedLocalized && recollapsed,
      JSON.stringify({ pqStartsCollapsed, expandedEmptyText, recollapsed, powerQuery: state().explorer?.powerQuery }));

    // Verify Monaco Quick Fix menu header renders localized Japanese ("クイック修正") and
    // Turn-Off rule entry shows localized rule title alongside rule code (#606).
    const readActionWidgetTexts = (selector) => {
      const out = [];
      for (const el of document.querySelectorAll(selector)) {
        out.push((el.textContent || '').trim());
      }
      for (const host of document.querySelectorAll('.shadow-root-host')) {
        const sr = host.shadowRoot;
        if (!sr) continue;
        for (const el of sr.querySelectorAll(selector)) {
          out.push((el.textContent || '').trim());
        }
      }
      return out.filter(Boolean);
    };
    const qfEditor = window.xlideBridge?.workspace?.activeEditor?.();
    let qfHeaders = [];
    let qfItems = [];
    if (qfEditor) {
      const savedPos = qfEditor.getPosition() || { lineNumber: 1, column: 1 };
      qfEditor.focus();
      qfEditor.setPosition({ lineNumber: 11, column: 11 });
      qfEditor.trigger('probe', 'editor.action.quickFix', null);
      await waitFor(() => readActionWidgetTexts('.action-widget .group-header').length > 0, 3000).catch(() => false);
      qfHeaders = readActionWidgetTexts('.action-widget .group-header');
      qfItems = readActionWidgetTexts('.action-widget .action .title');
      qfEditor.trigger('probe', 'hideCodeActionWidget', null);
      qfEditor.setPosition(savedPos);
      await sleep(80);
    }
    check('Monaco Quick Fix menu header renders localized Japanese ("クイック修正") and localized Turn-Off rule title (#606)',
      qfHeaders.includes('クイック修正')
        && !qfHeaders.includes('Quick Fix')
        && qfItems.some((t) => t.includes('外側の宣言をシャドウしている変数 (XL0101)')),
      JSON.stringify({ qfHeaders, qfItems }));

    // Runtime DOM sweep under Japanese (#523): ensure visible workbench chrome (toolbar,
    // explorer header, dock tabs, status bar, problems filter bar) contains no unlocalized
    // multi-word English prose outside preserved technical tokens.
    const findUntranslatedEnglishChrome = () => {
      const preserved = new Set([
        'xlide', 'vba', 'vbe', 'git', 'utf-8', 'utf-16', 'crlf', 'lf', 'json', 'xml', 'csv',
        'com', 'pq', 'm', 'ok', 'vim', 'normal', 'insert', 'visual', 'replace', 'command',
        'power', 'query', 'userform', 'excel', 'word', 'access', 'office', 'windows', 'github',
        'monaco', 'starfallcss', 'ctrl', 'alt', 'shift', 'meta', 'tab', 'enter', 'esc', 'space',
        'ln', 'col', 'spaces', 'v1',
      ]);
      const isEnglishPhrase = (raw) => {
        const text = (raw || '').replace(/\\s+/g, ' ').trim();
        if (text.length < 3 || /[\\u3040-\\u30FF\\u4E00-\\u9FFF]/.test(text)) return false;
        const words = text
          .replace(/[^A-Za-z0-9\\-+]/g, ' ')
          .split(/\\s+/)
          .filter((w) => /^[A-Za-z]{2,}$/.test(w) && !preserved.has(w.toLowerCase()));
        return words.length >= 2;
      };
      const roots = [
        document.getElementById('toolbar'),
        document.getElementById('explorer-views'),
        document.getElementById('status'),
        document.getElementById('problems-filters'),
        ...document.querySelectorAll('.dock-tabs'),
      ].filter(Boolean);
      const leaks = [];
      for (const root of roots) {
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT);
        let el = root;
        while (el) {
          if (el instanceof HTMLElement && !el.hidden && el.getClientRects().length > 0 && !el.closest('#brand')) {
            for (const attr of ['placeholder', 'aria-label', 'title']) {
              const v = el.getAttribute(attr);
              if (v && isEnglishPhrase(v)) {
                leaks.push((el.id || el.className || el.tagName) + '[' + attr + ']=' + v.slice(0, 60));
              }
            }
            for (const child of el.childNodes) {
              if (child.nodeType === Node.TEXT_NODE && isEnglishPhrase(child.nodeValue || '')) {
                leaks.push((el.id || el.className || el.tagName) + ':' + (child.nodeValue || '').trim().slice(0, 60));
              }
            }
          }
          el = walker.nextNode();
        }
      }
      return leaks;
    };
    const jaChromeLeaks = findUntranslatedEnglishChrome();
    check(
      'Japanese workbench chrome contains zero unlocalized multi-word English prose (#523)',
      jaChromeLeaks.length === 0,
      jaChromeLeaks.slice(0, 10).join('; ') || null,
    );

    // Explorer module kind labels and Folders-view default folder names must localize in Japanese (#553).
    act('openPane', { name: 'explorer' });
    await sleep(60);
    const jaKindLabels = [...document.querySelectorAll('#sidebar-tree .tree-item .tree-kind')]
      .map((el) => (el.textContent || '').trim())
      .filter(Boolean);
    document.querySelector('#explorer-views button[data-view="folders"]')?.click();
    await sleep(80);
    for (const proj of [...document.querySelectorAll('#sidebar-tree .tree-project[aria-expanded="false"]')]) {
      proj.click();
      await sleep(30);
    }
    const jaKindFolderLabels = [...document.querySelectorAll('#sidebar-tree .tree-folder[data-kind-folder="true"] .tree-folder-name')]
      .map((el) => (el.textContent || '').trim())
      .filter(Boolean);
    document.querySelector('#explorer-views button[data-view="tree"]')?.click();
    await sleep(60);
    check(
      'Japanese Explorer localizes module kind labels and Folders-view default kind folders (#553)',
      jaKindLabels.length >= 3 &&
        jaKindLabels.every((s) => /[\u3040-\u30FF\u4E00-\u9FFF]/.test(s)) &&
        jaKindFolderLabels.length >= 2 &&
        jaKindFolderLabels.every((s) => /[\u3040-\u30FF\u4E00-\u9FFF]/.test(s)),
      JSON.stringify({ jaKindLabels, jaKindFolderLabels }),
    );

    // ---- 2. Full 24-language visual & UI/UX audit across main editor surfaces ----
    act('search', { withReplace: 1, query: 'total', scope: 'module' });

    const squeezeShell = (squeezeOn) => {
      const shell = document.getElementById('shell');
      if (!shell) return;
      if (squeezeOn) {
        shell.style.right = Math.max(0, window.innerWidth - 620) + 'px';
        for (const id of ['dock-left', 'dock-right']) {
          const dock = document.getElementById(id);
          if (dock) dock.style.setProperty('--dock-size', '150px');
        }
      } else {
        shell.style.right = '';
        for (const id of ['dock-left', 'dock-right']) {
          const dock = document.getElementById(id);
          if (dock) dock.style.removeProperty('--dock-size');
        }
      }
      window.dispatchEvent(new Event('resize'));
    };

    const auditFailures = [];

    for (const code of EXPECTED_CODES) {
      const themesToCheck = (RTL_CODES.has(code) || code === 'hi' || code === 'bn' || code === 'ja' || code === 'de')
        ? ['dark', 'light']
        : ['dark'];

      act('settings', { key: 'language', value: code });
      const switched = await waitFor(() => document.documentElement.lang === code, 5000);
      await sleep(60);
      if (!switched) {
        auditFailures.push(code + ':failed-to-switch-lang(got ' + document.documentElement.lang + ')');
        continue;
      }

      for (const theme of themesToCheck) {
        act('settings', { key: 'theme', value: theme });
        await sleep(30);

        // Open Settings dialog to audit settings rows, language select order, single-line ellipsis, and RTL row direction.
        act('settings');
        const settingsCard = document.getElementById('settings-card');
        const settingsBackdrop = document.getElementById('settings-backdrop');
        const settingsOpen = Boolean(settingsBackdrop && !settingsBackdrop.classList.contains('hidden'));

        if (settingsOpen && settingsCard) {
          const settingsInsets = measureSettingsInsets();
          if (!settingsInsets.ok) {
            auditFailures.push(code + '/' + theme + ':settings-insets=' + settingsInsets.detail);
          }
          const langSelect = document.getElementById('setting-language');
          if (langSelect) {
            const opts = [...langSelect.options].map((o) => o.value);
            if (JSON.stringify(opts) !== JSON.stringify(EXPECTED_CODES)) {
              auditFailures.push(code + '/' + theme + ':settings-lang-order=' + opts.join(','));
            }
          }
          for (const lbl of settingsCard.querySelectorAll('.settings-label')) {
            if (lbl.getClientRects().length > 0 && countLines(lbl) > 1) {
              auditFailures.push(code + '/' + theme + ':settings-label-wrapped=' + (lbl.textContent || '').trim());
            }
          }
          if (RTL_CODES.has(code)) {
            const cardDir = getComputedStyle(settingsCard).direction;
            if (cardDir !== 'rtl') {
              auditFailures.push(code + '/' + theme + ':settings-card-dir=' + cardDir);
            }
          }
        }

        // Check visible leaks across body (including open Settings modal & Search widget).
        const leaks = findTextLeaks(document.body);
        if (leaks.length > 0) {
          auditFailures.push(code + '/' + theme + ':leaks=' + leaks.slice(0, 3).join('|'));
        }

        if (settingsOpen) {
          document.getElementById('settings-close')?.click();
        }

        // Check shell bounds & status bar at full 1280px width.
        const shellRect = document.getElementById('shell').getBoundingClientRect();
        for (const id of ['toolbar', 'main', 'status']) {
          const el = document.getElementById(id);
          const r = el.getBoundingClientRect();
          if (r.right > shellRect.right + 1.5 || r.left < shellRect.left - 1.5) {
            auditFailures.push(code + '/' + theme + ':' + id + '-overflow(' + Math.round(r.left) + '..' + Math.round(r.right) + ' vs ' + Math.round(shellRect.left) + '..' + Math.round(shellRect.right) + ')');
          }
        }
        if (statusRows() > 1) {
          auditFailures.push(code + '/' + theme + ':status-wrapped-at-1280(rows=' + statusRows() + ')');
        }

        // RTL isolation check: spatial dock frame, toolbar, trees, Monaco, Immediate, and status bar must remain LTR!
        if (RTL_CODES.has(code)) {
          if (document.documentElement.dir !== 'rtl') {
            auditFailures.push(code + '/' + theme + ':html-dir=' + document.documentElement.dir);
          }
          for (const sel of ['#toolbar', '#main', '#workspace', '#editor-area', '#sidebar-tree', '#outline-list', '.monaco-editor', '#immediate', '#status']) {
            const el = document.querySelector(sel);
            if (el && getComputedStyle(el).direction !== 'ltr') {
              auditFailures.push(code + '/' + theme + ':rtl-corrupted-' + sel + '(dir=' + getComputedStyle(el).direction + ')');
            }
          }
        } else if (document.documentElement.dir !== 'ltr') {
          auditFailures.push(code + '/' + theme + ':expected-ltr-got-' + document.documentElement.dir);
        }

        // Cursive Arabic/Urdu and Indic ligature shaping check: no visible non-wordmark element may have >0px letter-spacing.
        if (SHAPED_SCRIPT_CODES.has(code)) {
          for (const el of document.querySelectorAll('body *')) {
            if (!(el instanceof HTMLElement) || el.getClientRects().length === 0) continue;
            if (el.id === 'help-name' || el.getAttribute('data-sf') === '@name' || el.closest('.monaco-editor')) continue;
            const ls = parseFloat(getComputedStyle(el).letterSpacing);
            if (Number.isFinite(ls) && ls > 0.05) {
              auditFailures.push(code + '/' + theme + ':positive-letter-spacing=' + (el.id || el.className || el.tagName) + '(' + ls + 'px)');
              break;
            }
          }
        }

        // Tall-script vertical clipping check on buttons, tabs, and selects.
        if (TALL_CODES.has(code)) {
          const controls = [
            ...document.querySelectorAll('.panel-tab, .explorer-view, .search-widget-run, #dock-bottom button, #search-scope'),
          ];
          if (controls.length < 4) {
            auditFailures.push(code + '/' + theme + ':missing-tall-controls(' + controls.length + ')');
          }
          for (const ctrl of controls) {
            if (!(ctrl instanceof HTMLElement) || ctrl.getClientRects().length === 0) continue;
            const cs = getComputedStyle(ctrl);
            if (cs.display === 'none' || cs.visibility === 'hidden') continue;
            if (ctrl.tagName !== 'SELECT' && countLines(ctrl) > 1) {
              auditFailures.push(code + '/' + theme + ':tall-ctrl-wrapped=' + (ctrl.className || ctrl.id));
            }
            const rect = ctrl.getBoundingClientRect();
            if (rect.height < 16) {
              auditFailures.push(code + '/' + theme + ':tall-ctrl-cramped=' + (ctrl.className || ctrl.id) + '(' + Math.round(rect.height) + 'px)');
            }
          }
        }

        // Squeeze shell to 620px and verify single-line ellipsis and non-overlap across tabs, rows, buttons, and status bar!
        squeezeShell(true);
        if (statusRows() > 1) {
          auditFailures.push(code + '/' + theme + ':status-wrapped-at-620(rows=' + statusRows() + ')');
        }
        const sortBox = document.querySelector('.explorer-sort');
        const collapseBtn = document.querySelector('.explorer-collapse-btn');
        if (sortBox && collapseBtn && sortBox.getClientRects().length > 0 && collapseBtn.getClientRects().length > 0) {
          const sr = sortBox.getBoundingClientRect();
          const cr = collapseBtn.getBoundingClientRect();
          if (sr.right > cr.left + 1.5) {
            auditFailures.push(code + '/' + theme + ':explorer-sort-overlaps-collapse(' + Math.round(sr.right) + '>' + Math.round(cr.left) + ')');
          }
        }
        const singleLineSelectors = [
          '.panel-tab',
          '.tab',
          '.explorer-view',
          '.tree-item .tree-item-name, .tree-project-name, .tree-folder-name',
          '.search-widget-run',
        ];
        for (const sel of singleLineSelectors) {
          const matched = document.querySelectorAll(sel);
          if (matched.length === 0) {
            auditFailures.push(code + '/' + theme + ':dead-selector(' + sel + ')');
            continue;
          }
          for (const el of matched) {
            if (!(el instanceof HTMLElement) || el.getClientRects().length === 0) continue;
            const lines = countLines(el);
            if (lines > 1) {
              auditFailures.push(code + '/' + theme + ':wrapped-at-620(' + sel + ':' + lines + ' lines:' + (el.textContent || '').trim().slice(0, 30) + ')');
              break;
            }
          }
        }
        squeezeShell(false);
      }
    }

    // Restore dark theme + English at end of main surface audit.
    act('settings', { key: 'theme', value: 'dark' });
    act('settings', { key: 'language', value: 'en' });
    await waitFor(() => document.documentElement.lang === 'en');

    check('all 24 languages pass dark/light theme, narrow-620px ellipsis, tall-script headroom, RTL isolation, and zero-leak visual audit',
      auditFailures.length === 0,
      auditFailures.slice(0, 10).join('; ') || null);

    return {
      pass: checks.every((c) => c.ok),
      origin: window.location.origin,
      checks,
    };
  } catch (err) {
    return {
      pass: false,
      checks: [{ name: 'drive threw', ok: false, detail: String(err && err.stack ? err.stack : err) }],
    };
  }
})()`;

await runPageProbe({
  label: "xlide-localization",
  path: "/index.html?welcome=1&lang=ja-JP&pq=1",
  drive: DRIVE,
  after: async ({ verdict, inPage, send, once, sessionId }) => {
    const origin = verdict.origin;
    if (!origin) return;

    const navigateAndWait = async (subpath) => {
      const loaded = once("Page.loadEventFired", sessionId);
      await send("Page.navigate", { url: `${origin}${subpath}` }, sessionId);
      await loaded;
    };

    // 1. Narrow 480px viewport check on RTL Arabic welcome modal (`/index.html?welcome=1&lang=ar-SA`)
    await send("Emulation.setDeviceMetricsOverride", {
      width: 480,
      height: 900,
      deviceScaleFactor: 1,
      mobile: false,
    }, sessionId);
    await navigateAndWait("/index.html?welcome=1&lang=ar-SA");
    const arWelcome = await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      for (let i = 0; i < 100; i++) {
        if (window.xlideUi?.state().languageDialog?.open) break;
        await sleep(50);
      }
      const card = document.getElementById('language-welcome-card');
      const sel = document.getElementById('language-welcome-select');
      const cr = card.getBoundingClientRect();
      const parts = [
        '#language-welcome-title',
        '#language-welcome-close',
        '#language-welcome-banner',
        '.language-welcome-field',
        '.language-welcome-checkbox',
        '.language-welcome-buttons',
        '#language-welcome-disclaimer',
      ].map((s) => card.querySelector(s)).filter((el) => el && el.getClientRects().length > 0);
      let minInset = Infinity;
      for (const ch of parts) {
        const r = ch.getBoundingClientRect();
        minInset = Math.min(minInset, r.top - cr.top, r.left - cr.left, cr.right - r.right, cr.bottom - r.bottom);
      }
      const titleRect = card.querySelector('#language-welcome-title').getBoundingClientRect();
      const closeRect = card.querySelector('#language-welcome-close').getBoundingClientRect();
      const headGap = titleRect.left - closeRect.right;
      return {
        selected: sel?.value,
        dir: card?.getAttribute('dir'),
        fitsViewport: cr.left >= 0 && cr.right <= window.innerWidth + 1,
        minInset: Math.round(minInset),
        headGap: Math.round(headGap),
      };
    })()`);
    verdict.checks.push({
      name: "RTL Arabic host locale (ar-SA) pre-selects ar with dir=rtl and comfortable >=14px insets at narrow 480px viewport",
      ok: Boolean(
        arWelcome
        && arWelcome.selected === "ar"
        && arWelcome.dir === "rtl"
        && arWelcome.fitsViewport
        && arWelcome.minInset >= 14
        && arWelcome.headGap >= 6,
      ),
      detail: JSON.stringify(arWelcome),
    });

    await send("Emulation.clearDeviceMetricsOverride", {}, sessionId);

    // 2. Unsupported host locale (`/index.html?welcome=1&lang=tlh-KL`) falls back cleanly to English
    await navigateAndWait("/index.html?welcome=1&lang=tlh-KL");
    const fallbackWelcome = await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      for (let i = 0; i < 100; i++) {
        if (window.xlideUi?.state().languageDialog?.open) break;
        await sleep(50);
      }
      const sel = document.getElementById('language-welcome-select');
      const card = document.getElementById('language-welcome-card');
      return { selected: sel?.value, dir: card?.getAttribute('dir') };
    })()`);
    verdict.checks.push({
      name: "unsupported Office/OS locale (tlh-KL) falls back cleanly to English in welcome modal",
      ok: Boolean(fallbackWelcome && fallbackWelcome.selected === "en" && fallbackWelcome.dir === "ltr"),
      detail: JSON.stringify(fallbackWelcome),
    });

    // 2b. Full startup welcome queue (?welcome=all): delayed automatic update arriving during Step 1
    //     keeps 1 / 2 -> 2 / 2, survives async locale load + Code Style Studio handoff, and opens cleanly at tail (#584).
    await navigateAndWait("/index.html?welcome=all&lang=en-US");
    const startupUpdateFlow = await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      const waitFor = async (fn, ms = 8000) => {
        for (let t = 0; t < ms; t += 40) {
          if (fn()) return true;
          await sleep(40);
        }
        return !!fn();
      };
      const backdrops = () => document.querySelectorAll(".modal-backdrop").length;
      const sendAutoUpdate = () => {
        window.xlideBridge.handle({
          type: "setUpdate",
          open: true,
          state: {
            phase: "available",
            installed: "1.10.5",
            developmentBuild: false,
            loadedFrom: null,
            host: "Excel",
            feed: "https://api.github.com/repos/WilliamSmithEdward/xlide_vbide/releases/latest",
            checkedAt: "2026-12-28T12:00:00Z",
            manual: false,
            version: "1.10.6",
            tag: "v1.10.6",
            publishedAt: "2026-12-28T12:00:00Z",
            notes: "## Release\\n- Startup update queue check.",
            page: "https://github.com/WilliamSmithEdward/xlide_vbide/releases/tag/v1.10.6",
            size: 1024,
            received: 0,
            path: null,
            pid: 0,
            exitCode: null,
            failure: null,
            skippedVersion: null,
          },
        });
      };

      await waitFor(() => !!document.getElementById("language-welcome-card"));
      const step1Before = document.getElementById("language-welcome-step")?.textContent ?? null;
      sendAutoUpdate();
      await sleep(50);
      const step1After = document.getElementById("language-welcome-step")?.textContent ?? null;
      const noStackOnStep1 = !document.getElementById("update-card") && backdrops() === 1;

      // Switch to Japanese so Step 1 -> Step 2 performs a real async locale pack load, and fire a duplicate auto-update mid-load.
      const sel = document.getElementById("language-welcome-select");
      if (sel) {
        sel.value = "ja";
        sel.dispatchEvent(new Event("change", { bubbles: true }));
      }
      document.getElementById("language-welcome-apply")?.click();
      sendAutoUpdate();

      const sawStep2 = await waitFor(() => !!document.getElementById("codestyle-welcome-card"));
      const step2Text = document.getElementById("codestyle-welcome-step")?.textContent ?? null;
      const noStackOnStep2 = !document.getElementById("update-card") && backdrops() === 1;

      // Hand off from Code Style welcome to Code Style Studio; update must still wait.
      document.getElementById("codestyle-welcome-open")?.click();
      const sawStudio = await waitFor(() => !!document.getElementById("codestyle-card"));
      await sleep(60);
      const noStackOnStudio = !document.getElementById("update-card") && backdrops() === 1;

      // Closing Code Style Studio releases the tail update-available step cleanly.
      document.getElementById("codestyle-close")?.click();
      const sawUpdate = await waitFor(() => !!document.getElementById("update-card"));
      const singleBackdropOnUpdate = backdrops() === 1;
      const updateTitle = document.getElementById("update-title")?.textContent ?? "";
      const updateBtnRows = new Set(
        [...document.querySelectorAll("#update-buttons button")].map((b) =>
          Math.round(b.getBoundingClientRect().top),
        ),
      ).size;

      document.getElementById("update-close")?.click();
      await sleep(80);
      const cleanAfterClose = !document.getElementById("update-card") && backdrops() === 0;

      return {
        step1Before,
        step1After,
        noStackOnStep1,
        sawStep2,
        step2Text,
        noStackOnStep2,
        sawStudio,
        noStackOnStudio,
        sawUpdate,
        singleBackdropOnUpdate,
        updateTitle,
        updateBtnRows,
        cleanAfterClose,
      };
    })()`);
    verdict.checks.push({
      name: "delayed automatic startup update during ?welcome=all keeps 1/2 -> 2/2, waits through async locale load + Code Style Studio, and opens once at tail (#584)",
      ok: Boolean(
        startupUpdateFlow
        && startupUpdateFlow.step1Before === "1 / 2"
        && startupUpdateFlow.step1After === "1 / 2"
        && startupUpdateFlow.noStackOnStep1
        && startupUpdateFlow.sawStep2
        && startupUpdateFlow.step2Text === "2 / 2"
        && startupUpdateFlow.noStackOnStep2
        && startupUpdateFlow.sawStudio
        && startupUpdateFlow.noStackOnStudio
        && startupUpdateFlow.sawUpdate
        && startupUpdateFlow.singleBackdropOnUpdate
        && startupUpdateFlow.updateBtnRows === 1
        && startupUpdateFlow.cleanAfterClose,
      ),
      detail: JSON.stringify(startupUpdateFlow),
    });

    // 3. Standalone Object Browser (`/index.html?view=objbrowser&uiLang=ja` and `/index.html?view=objbrowser&uiLang=ar`)
    for (const [lang, pattern, expectedHtmlDir] of [
      ["ja", "[\\u3040-\\u30FF\\u4E00-\\u9FFF]", "ltr"],
      ["ar", "[\\u0600-\\u06FF]", "rtl"],
    ]) {
      await navigateAndWait(`/index.html?view=objbrowser&uiLang=${lang}`);
      const ob = await inPage(`(async () => {
        const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
        const picker = () => document.getElementById('objbrowser-library');
        const re = new RegExp('${pattern}');
        for (let i = 0; i < 100; i++) {
          const txt = picker()?.options[0]?.textContent || '';
          if ((picker()?.options.length ?? 0) >= 3 && document.documentElement.lang === '${lang}' && re.test(txt)) break;
          await sleep(50);
        }
        const allLibLabel = picker()?.options[0]?.textContent || '';
        const searchPlaceholder = document.getElementById('objbrowser-search')?.getAttribute('placeholder') || '';
        const panes = document.getElementById('objbrowser-body');
        const panesDir = panes ? getComputedStyle(panes).direction : null;
        return {
          htmlLang: document.documentElement.lang,
          htmlDir: document.documentElement.dir,
          allLibLabel,
          searchPlaceholder,
          panesDir,
          localized: re.test(allLibLabel) && re.test(searchPlaceholder),
        };
      })()`);
      verdict.checks.push({
        name: `standalone Object Browser (?view=objbrowser&uiLang=${lang}) localizes labels while keeping symbol panes LTR`,
        ok: Boolean(
          ob
          && ob.htmlLang === lang
          && ob.htmlDir === expectedHtmlDir
          && ob.localized
          && ob.panesDir === "ltr",
        ),
        detail: JSON.stringify(ob),
      });
    }
  },
});

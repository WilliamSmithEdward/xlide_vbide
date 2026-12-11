import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const css = await readFile(path.join(root, 'src/styles.css'), 'utf8');

function blockFor(selector) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`(?:^|\\n)${escaped}\\s*\\{([^}]*)\\}`, 'm'));
  assert.ok(match, `expected CSS rule for ${selector}`);
  return match[1];
}

// 1. HTML [hidden] must always win over author display: flex/grid/block rules.
assert.match(blockFor('[hidden]'), /display\s*:\s*none\s*!important\s*;/);

// 2. Modal cards must use border-box sizing and keep responsive viewport insets.
const modalCard = blockFor('.modal-card');
assert.match(modalCard, /box-sizing\s*:\s*border-box\s*;/);
assert.match(modalCard, /max-width\s*:\s*calc\(100vw - 40px\)\s*;/);
assert.match(blockFor('#close-confirm-card'), /max-width\s*:\s*min\(460px,\s*calc\(100vw - 40px\)\)\s*;/);

// 3. Light theme must define readable tokens for git conflicts and blame ghost text.
const lightTheme = blockFor(':root[data-theme="light"]');
assert.match(lightTheme, /--vscode-gitDecoration-conflictingResourceForeground\s*:/);
assert.match(lightTheme, /--vscode-editorGhostText-foreground\s*:/);

// 4. Tag-select popup must use fixed positioning so .dock-body overflow: hidden cannot clip it.
assert.match(blockFor('.tag-select-popup'), /position\s*:\s*fixed\s*;/);

// 5. Toolbar summary/project labels must ellipsize on a single line.
for (const selector of ['#bookmarks-summary', '#changes-project', '#scm-project']) {
  const block = blockFor(selector);
  assert.match(block, /white-space\s*:\s*nowrap\s*;/, `${selector} nowrap`);
  assert.match(block, /overflow\s*:\s*hidden\s*;/, `${selector} overflow`);
  assert.match(block, /text-overflow\s*:\s*ellipsis\s*;/, `${selector} ellipsis`);
  assert.match(block, /min-width\s*:\s*0\s*;/, `${selector} min-width`);
}

console.log('CSS layout and theme invariants passed');

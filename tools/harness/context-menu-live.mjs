// Focused live regression for #51. Run against a Debug Excel/VBE session:
//   node tools/harness/context-menu-live.mjs <Excel PID>
// Checks the actual Monaco menu inside its shadow root, rather than document CSS.
import { open } from './xlide-api.mjs';
import { loopbackUrl } from './loopback-url.mjs';
import { isEditorTarget } from './cdp-targets.mjs';

const pid = Number(process.argv[2] ?? process.env.XLIDE_PID);
if (!Number.isInteger(pid) || pid <= 0) throw new Error('Pass the disposable Excel PID.');
const api = await open({ pid });
if (!api.devtoolsPort) throw new Error('The Debug add-in must expose DevTools for color-scheme emulation.');

const targets = await (await fetch(loopbackUrl(api.devtoolsPort, '/json'))).json();
const target = targets.find(isEditorTarget);
if (!target) throw new Error('The live editor DevTools target is unavailable.');
const socket = new WebSocket(target.webSocketDebuggerUrl);
await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
let nextId = 0;
const pending = new Map();
socket.onmessage = ({ data }) => {
  const reply = JSON.parse(data);
  const waiter = pending.get(reply.id);
  if (!waiter) return;
  pending.delete(reply.id);
  if (reply.error) waiter.reject(new Error(reply.error.message));
  else waiter.resolve(reply.result);
};
function cdp(method, params) {
  return new Promise((resolve, reject) => {
    const id = ++nextId;
    pending.set(id, { resolve, reject });
    socket.send(JSON.stringify({ id, method, params }));
  });
}

const inspect = `(() => {
  const line = document.querySelector('.monaco-editor .view-lines');
  if (!line) throw new Error('No live Monaco editor is open');
  const rect = line.getBoundingClientRect();
  line.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true,
    clientX: rect.x + 100, clientY: rect.y + 40, button: 2 }));
  const root = document.querySelector('.shadow-root-host')?.shadowRoot;
  const menu = root?.querySelector('.context-view.monaco-menu-container > .monaco-scrollable-element');
  const frame = root?.querySelector('.monaco-menu');
  const label = root?.querySelector('.monaco-menu .action-menu-item');
  const labelRect = label?.getBoundingClientRect();
  return { visible: !!menu, background: menu && getComputedStyle(menu).backgroundColor,
    foreground: label && getComputedStyle(label).color,
    borderWidth: frame && getComputedStyle(frame).borderTopWidth,
    borderColor: frame && getComputedStyle(frame).borderTopColor,
    hoverAt: labelRect && { x: labelRect.x + 20, y: labelRect.y + labelRect.height / 2 } };
})()`;
const inspectHover = `(() => {
  const root = document.querySelector('.shadow-root-host')?.shadowRoot;
  const item = root?.querySelector('.action-item.focused .action-menu-item');
  const style = item && getComputedStyle(item);
  return { selected: !!item, background: style?.backgroundColor, foreground: style?.color,
    outlineWidth: style?.outlineWidth, outlineColor: style?.outlineColor };
})()`;
const inspectShellHover = `(() => {
  const row = [...document.querySelectorAll('[data-component], [data-project]')]
    .find((one) => one.getBoundingClientRect().width > 0);
  if (!row) throw new Error('No visible Explorer row for the shell context menu');
  const rect = row.getBoundingClientRect();
  row.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true,
    clientX: rect.left + 8, clientY: rect.top + rect.height / 2, button: 2 }));
  const item = document.querySelector('.menu-dropdown .menu-item:not(.disabled)');
  item?.dispatchEvent(new PointerEvent('pointerenter', { bubbles: true }));
  const selected = document.querySelector('.menu-dropdown .menu-item.highlight');
  const style = selected && getComputedStyle(selected);
  return { selected: !!selected, background: style?.backgroundColor, foreground: style?.color };
})()`;

try {
  for (const [scheme, background, foreground, border, hoverBackground, hoverForeground, hoverOutline] of [
    ['dark', 'rgb(37, 37, 38)', 'rgb(240, 240, 240)',
      'rgb(107, 116, 125)', 'rgb(9, 71, 113)', 'rgb(255, 255, 255)', 'rgb(138, 200, 245)'],
    ['light', 'rgb(255, 255, 255)', 'rgb(27, 27, 31)',
      'rgb(133, 140, 150)', 'rgb(204, 232, 255)', 'rgb(27, 27, 31)', 'rgb(49, 120, 184)'],
  ]) {
    await cdp('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-color-scheme', value: scheme }] });
    // The theme lands on the document's data-theme from a media-change listener (#114), which
    // the browser delivers at its next rendering step rather than in the same style pass.
    for (let tries = 0; tries < 40; tries++) {
      if (await api.ask('document.documentElement.dataset.theme') === scheme) break;
      await new Promise((resolve) => setTimeout(resolve, 50));
    }
    const found = await api.ask(inspect);
    if (!found?.visible || found.background !== background || found.foreground !== foreground
      || found.borderWidth !== '1px' || found.borderColor !== border) {
      throw new Error(`${scheme} context menu surface: ${JSON.stringify(found)}`);
    }
    // Move out first so a previous scheme's pointer position cannot keep the same row hovered.
    await cdp('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 20, y: 20, button: 'none' });
    await cdp('Input.dispatchMouseEvent', { type: 'mouseMoved', ...found.hoverAt, button: 'none' });
    const hovered = await api.ask(inspectHover);
    if (!hovered?.selected || hovered.background !== hoverBackground
      || hovered.foreground !== hoverForeground || hovered.outlineWidth !== '1px'
      || hovered.outlineColor !== hoverOutline) {
      throw new Error(`${scheme} context menu hover: ${JSON.stringify(hovered)}`);
    }
    const shell = await api.ask(inspectShellHover);
    if (!shell?.selected || shell.background !== hoverBackground
      || shell.foreground !== hoverForeground) {
      throw new Error(`${scheme} Explorer menu hover: ${JSON.stringify(shell)}`);
    }
    console.log(`${scheme} context menu: opaque ${found.background}, ${found.borderWidth} border,`
      + ` editor and Explorer hover ${hovered.background} with ${hovered.outlineColor} editor outline`);
  }
  console.log('RESULT: PASS - live editor and Explorer menu highlights match in both themes');
} finally {
  await cdp('Emulation.setEmulatedMedia', { features: [] });
  const closed = new Promise((resolve) => { socket.onclose = resolve; });
  socket.close();
  await closed;
}

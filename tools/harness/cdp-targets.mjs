// Identifies the live editor and Object Browser WebView2 targets in DevTools /json
// without depending on a localized or capitalized document.title.

export function isEditorTarget(target) {
  if (!target || target.type !== "page") {
    return false;
  }
  const url = String(target.url ?? "");
  if (/\/index\.html(\?|$)/i.test(url)) {
    return !/[?&]view=objbrowser\b/i.test(url);
  }
  return /^xlide editor$/i.test(String(target.title ?? ""));
}

export function isPaletteTarget(target) {
  if (!target || target.type !== "page") {
    return false;
  }
  const url = String(target.url ?? "");
  if (/[?&]view=objbrowser\b/i.test(url)) {
    return true;
  }
  return /^object browser$/i.test(String(target.title ?? ""));
}

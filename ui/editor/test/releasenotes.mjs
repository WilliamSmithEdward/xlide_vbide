import assert from "node:assert/strict";
import { readdirSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { importTsSource } from "./_bundle.mjs";

const __dirname = dirname(fileURLToPath(import.meta.url));
const repoRoot = join(__dirname, "..", "..", "..");

// Minimal DOM stub sufficient to construct and inspect every node created by releasenotes.ts.
class FakeNode {
  constructor(nodeType) {
    this.nodeType = nodeType;
    this.childNodes = [];
    this.parentNode = null;
  }
  appendChild(child) {
    if (child.nodeType === 11) {
      for (const grand of child.childNodes) {
        grand.parentNode = this;
        this.childNodes.push(grand);
      }
      child.childNodes = [];
      return child;
    }
    child.parentNode = this;
    this.childNodes.push(child);
    return child;
  }
  get textContent() {
    return this.childNodes.map((c) => c.textContent).join("");
  }
  set textContent(value) {
    this.childNodes = [];
    if (value !== "" && value !== null && value !== undefined) {
      this.appendChild(new FakeText(String(value)));
    }
  }
}

class FakeText extends FakeNode {
  constructor(data) {
    super(3);
    this.data = String(data);
  }
  get textContent() {
    return this.data;
  }
  set textContent(value) {
    this.data = String(value);
  }
}

class FakeElement extends FakeNode {
  constructor(tagName) {
    super(1);
    this.tagName = tagName.toUpperCase();
    this.attributes = new Map();
    this.listeners = new Map();
    this.className = "";
    this.type = "";
    this.title = "";
    this.dir = "";
  }
  setAttribute(name, value) {
    this.attributes.set(name, String(value));
  }
  getAttribute(name) {
    return this.attributes.get(name) ?? null;
  }
  addEventListener(type, fn) {
    const list = this.listeners.get(type) ?? [];
    list.push(fn);
    this.listeners.set(type, list);
  }
  click() {
    for (const fn of this.listeners.get("click") ?? []) {
      fn();
    }
  }
  // Explicitly fail if anything ever tries to touch innerHTML.
  set innerHTML(_v) {
    throw new Error("innerHTML must never be used in release notes rendering");
  }
}

class FakeFragment extends FakeNode {
  constructor() {
    super(11);
  }
}

globalThis.document = {
  createDocumentFragment: () => new FakeFragment(),
  createElement: (tag) => new FakeElement(tag),
  createTextNode: (data) => new FakeText(data),
};

const { ALLOWED_HOST_EXTERNAL_URLS, parseSafeReleaseUrl, renderReleaseNotesMarkdown } =
  await importTsSource(
    `export {
       ALLOWED_HOST_EXTERNAL_URLS,
       parseSafeReleaseUrl,
       renderReleaseNotesMarkdown,
     } from './src/releasenotes.ts';`,
  );

function walkElements(root, out = []) {
  for (const child of root.childNodes) {
    if (child.nodeType === 1) {
      out.push(child);
      walkElements(child, out);
    }
  }
  return out;
}

function maxTreeDepth(node, depth = 0) {
  let max = depth;
  for (const child of node.childNodes) {
    max = Math.max(max, maxTreeDepth(child, depth + 1));
  }
  return max;
}

let passed = 0;
function test(name, fn) {
  fn();
  passed += 1;
  console.log(`  ok   ${name}`);
}

// 1. Source hygiene: verify releasenotes.ts never invokes innerHTML / insertAdjacentHTML / outerHTML sinks.
test("releasenotes.ts uses pure DOM construction without innerHTML sinks", () => {
  const src = readFileSync(join(repoRoot, "ui", "editor", "src", "releasenotes.ts"), "utf8");
  const withoutComments = src.replace(/\/\*[\s\S]*?\*\//g, "").replace(/\/\/.*$/gm, "");
  assert.ok(!/\b(innerHTML|outerHTML|insertAdjacentHTML)\b/.test(withoutComments));
});

// 2. URL validation
test("parseSafeReleaseUrl allows clean https URLs and rejects unsafe schemes and credentials", () => {
  assert.equal(
    parseSafeReleaseUrl("https://github.com/WilliamSmithEdward/xlide_vbide/releases/tag/v1.10.5"),
    "https://github.com/WilliamSmithEdward/xlide_vbide/releases/tag/v1.10.5",
  );
  for (const bad of [
    "",
    "   ",
    "http://github.com/WilliamSmithEdward/xlide_vbide",
    "javascript:alert(1)",
    "JAVASCRIPT:alert(1)",
    "data:text/html,<script>alert(1)</script>",
    "vbscript:msgbox(1)",
    "file:///C:/Windows/win.ini",
    "//evil.example/path",
    "https://user:pass@github.com/repo",
    "https://github.com/bad\npath",
    "https://github.com/bad\u0000path",
  ]) {
    assert.equal(parseSafeReleaseUrl(bad), null, `expected rejection for ${JSON.stringify(bad)}`);
  }
});

// 3. Headings, paragraphs, hard breaks, horizontal rules, blockquotes, lists, fenced code blocks
test("renders headings, lists, nested lists, ordered lists, blockquotes, hrs, and code blocks", () => {
  const md = [
    "# Release 1.11.0",
    "## Highlights ##",
    "### Details",
    "",
    "Intro paragraph with **bold**, *italic*, ***both***, ~~old~~, and `inline_code`.",
    "Second line with hard break  ",
    "After break and intraword xlide_vbide and foo_bar_baz.",
    "",
    "- First **item** with `code`",
    "  - Nested bullet one",
    "  - Nested bullet two",
    "- Second item with *italic **bold*** and **bold *italic***",
    "",
    "5. Step five",
    "6. Step six",
    "",
    "> Quoted note with **emphasis**",
    "> and continuation line.",
    "",
    "---",
    "",
    "```vba",
    "Sub Demo()",
    '    Debug.Print "<b>raw</b>"',
    "End Sub",
    "```",
  ].join("\n");

  const frag = renderReleaseNotesMarkdown(md);
  const els = walkElements(frag);
  const tags = els.map((e) => e.tagName);

  assert.ok(tags.includes("H3"));
  assert.ok(tags.includes("H4"));
  assert.ok(tags.includes("H5"));
  assert.equal(els.find((e) => e.tagName === "H4").textContent, "Highlights");
  assert.ok(tags.includes("BR"));
  assert.ok(tags.includes("DEL"));
  assert.ok(tags.includes("HR"));
  assert.ok(tags.includes("BLOCKQUOTE"));

  // Intraword underscores must stay literal text (no spurious <em> around "vbide" or "bar").
  const emTexts = els.filter((e) => e.tagName === "EM").map((e) => e.textContent);
  assert.ok(!emTexts.includes("bar"), `unexpected intraword em: ${JSON.stringify(emTexts)}`);
  assert.ok(frag.textContent.includes("xlide_vbide"));
  assert.ok(frag.textContent.includes("foo_bar_baz"));

  // Nested <ul> inside first <li>
  const outerUl = els.find((e) => e.tagName === "UL");
  assert.ok(outerUl);
  assert.equal(outerUl.childNodes.length, 2);
  const nestedUl = walkElements(outerUl.childNodes[0]).find((e) => e.tagName === "UL");
  assert.ok(nestedUl);
  assert.equal(nestedUl.childNodes.length, 2);

  // Ordered list preserves start="5"
  const ol = els.find((e) => e.tagName === "OL");
  assert.ok(ol);
  assert.equal(ol.getAttribute("start"), "5");
  assert.equal(ol.childNodes.length, 2);

  // Fenced code block preserves raw HTML literally and enforces dir="ltr"
  const pre = els.find((e) => e.tagName === "PRE");
  assert.ok(pre);
  assert.equal(pre.className, "update-notes-pre");
  assert.equal(pre.dir, "ltr");
  assert.ok(pre.textContent.includes('Debug.Print "<b>raw</b>"'));
  assert.ok(
    els.filter((e) => e.tagName === "CODE").every((c) => c.dir === "ltr" || c.parentNode === pre),
  );
});

// 4. Inline code nested inside bold (actual XLIDE release note pattern) and backslash escapes
test("handles inline code inside bold, multi-backtick code spans, and backslash escapes", () => {
  const md = [
    "- **`@Region` and `@End Region` Directive Completions (#554).**",
    "- **Ships analyzer `v14.1.2` (commit `b4bea25`).**",
    "- Escaped \\*not italic\\* and ``code with `tick` inside``.",
  ].join("\n");

  const frag = renderReleaseNotesMarkdown(md);
  const els = walkElements(frag);
  const strongs = els.filter((e) => e.tagName === "STRONG");
  assert.equal(strongs.length, 2);
  assert.equal(strongs[0].textContent, "@Region and @End Region Directive Completions (#554).");
  assert.equal(walkElements(strongs[0]).filter((e) => e.tagName === "CODE").length, 2);
  assert.equal(strongs[1].textContent, "Ships analyzer v14.1.2 (commit b4bea25).");
  assert.equal(els.filter((e) => e.tagName === "EM").length, 0);
  assert.ok(els.some((e) => e.tagName === "CODE" && e.textContent === "code with `tick` inside"));
  assert.ok(frag.textContent.includes("Escaped *not italic*"));
});

// 5. Links & Images security handling
test("delegates allowed links to host, renders non-allowlisted https as safe refs, and strips unsafe URLs and remote images", () => {
  const openedExternal = [];
  let openedRelease = 0;
  const releaseUrl = "https://github.com/WilliamSmithEdward/xlide_vbide/releases/tag/v1.10.5";
  const issuesUrl = "https://github.com/WilliamSmithEdward/xlide_vbide/issues";
  assert.ok(ALLOWED_HOST_EXTERNAL_URLS.has(issuesUrl));

  const md = [
    `Read [full notes](${releaseUrl}), file bugs on [Issues](${issuesUrl}),`,
    "see [StarfallCSS](https://example.com/starfall_(docs)),",
    "reject [bad js](javascript:alert(1)), [bad data](data:text/html,<svg>), [bad http](http://example.com),",
    "and strip remote image ![Build Badge](https://evil.example/track.png).",
  ].join("\n");

  const frag = renderReleaseNotesMarkdown(md, {
    releasePageUrl: releaseUrl,
    openReleasePage: () => {
      openedRelease += 1;
    },
    openExternal: (url) => {
      openedExternal.push(url);
    },
  });
  const els = walkElements(frag);

  // Never emits <a href> or <img>
  assert.equal(els.filter((e) => e.tagName === "A").length, 0);
  assert.equal(els.filter((e) => e.tagName === "IMG").length, 0);

  // Two allowlisted buttons
  const buttons = els.filter((e) => e.tagName === "BUTTON" && e.className === "update-notes-link");
  assert.equal(buttons.length, 2);
  assert.equal(buttons[0].textContent, "full notes");
  assert.equal(buttons[0].title, releaseUrl);
  assert.equal(buttons[1].textContent, "Issues");
  assert.equal(buttons[1].title, issuesUrl);
  buttons[0].click();
  buttons[1].click();
  assert.equal(openedRelease, 1);
  assert.deepEqual(openedExternal, [issuesUrl]);

  // Non-allowlisted https link becomes safe span ref with balanced-paren URL preserved
  const refs = els.filter((e) => e.tagName === "SPAN" && e.className === "update-notes-link-ref");
  assert.equal(refs.length, 1);
  assert.equal(refs[0].textContent, "StarfallCSS");
  assert.equal(refs[0].title, "https://example.com/starfall_(docs)");

  // Unsafe links rendered as plain text only (labels preserved, URLs dropped)
  assert.ok(frag.textContent.includes("bad js"));
  assert.ok(frag.textContent.includes("bad data"));
  assert.ok(frag.textContent.includes("bad http"));
  assert.ok(!frag.textContent.includes("javascript:"));
  assert.ok(!frag.textContent.includes("data:text/html"));
  assert.ok(frag.textContent.includes("Build Badge"));
  assert.ok(!frag.textContent.includes("evil.example"));
});

// 6. Raw HTML injection resistance
test("escapes raw HTML tags as literal text without creating dangerous elements", () => {
  const rawScript = ["<", 'script>alert("xss")</', "script>"].join("");
  const payload = [
    rawScript,
    '<img src=x onerror="alert(1)">',
    "<svg/onload=alert(1)>",
    '<a href="javascript:alert(1)">click</a>',
    '<iframe src="https://evil.example"></iframe>',
  ].join("\n\n");

  const frag = renderReleaseNotesMarkdown(payload);
  const els = walkElements(frag);
  for (const forbidden of ["SCRIPT", "IMG", "SVG", "A", "IFRAME", "OBJECT", "EMBED"]) {
    assert.equal(
      els.filter((e) => e.tagName === forbidden).length,
      0,
      `forbidden element <${forbidden}> must not be created`,
    );
  }
  assert.ok(frag.textContent.includes(rawScript));
});

// 7. Truncation boundary handling (ReleaseFeed.NotesLimit = 6000 appending "\n...")
test("handles mid-construct truncation gracefully without throwing or dropping text", () => {
  const cases = [
    "- **Unclosed bold at cutoff\n...",
    "- Unclosed `inline code at cutoff\n...",
    "- Unclosed [link label](https://github.com/WilliamSmithEdward/xlide\n...",
    "```vba\nSub CutOff()\n    Debug.Print 1\n...",
  ];
  for (const sample of cases) {
    const frag = renderReleaseNotesMarkdown(sample);
    assert.ok(frag.textContent.includes("..."), `expected ellipsis preserved for ${sample}`);
  }
  const fenced = renderReleaseNotesMarkdown("```vba\nSub CutOff()\n    Debug.Print 1\n...");
  assert.equal(walkElements(fenced).filter((e) => e.tagName === "PRE").length, 1);
});

// 8. Real XLIDE release notes corpus (all docs/releases/v*.md files)
test("renders every docs/releases/v*.md file cleanly with formatted lists, bold, and inline code", () => {
  const releasesDir = join(repoRoot, "docs", "releases");
  const files = readdirSync(releasesDir).filter((f) => /^v.+\.md$/i.test(f));
  assert.ok(files.length >= 20, `expected release note files, found ${files.length}`);

  for (const file of files) {
    const raw = readFileSync(join(releasesDir, file), "utf8");
    const frag = renderReleaseNotesMarkdown(raw);
    const els = walkElements(frag);
    assert.ok(els.length > 0, `${file} should produce elements`);
    assert.equal(
      els.filter((e) => e.tagName === "A" || e.tagName === "SCRIPT" || e.tagName === "IMG").length,
      0,
      file,
    );
  }

  // Spot-check v1.10.5.md specifically (the release shown in #581 screenshot)
  const v1105 = readFileSync(join(releasesDir, "v1.10.5.md"), "utf8");
  const frag1105 = renderReleaseNotesMarkdown(v1105);
  const els1105 = walkElements(frag1105);
  assert.ok(!frag1105.textContent.includes("**"), "v1.10.5 should have zero raw ** markers");
  assert.ok(!frag1105.textContent.includes("`"), "v1.10.5 should have zero raw backtick markers");
  assert.equal(els1105.filter((e) => e.tagName === "LI").length, 7);
  assert.ok(els1105.some((e) => e.tagName === "STRONG" && e.textContent === "xlide-setup.exe"));
  assert.ok(els1105.some((e) => e.tagName === "CODE" && e.textContent === "1.8.4"));
});

// 9. Pathological / ReDoS linear-time performance and bounded depth
test("renders pathological 10k-char inputs in linear time with bounded DOM depth", () => {
  const samples = [
    "*".repeat(10000),
    "**a ".repeat(2500),
    "[".repeat(10000),
    "`".repeat(10000),
    "~~x ".repeat(2500),
    "> ".repeat(300) + "deep quote",
    Array.from({ length: 120 }, (_, i) => "  ".repeat(i % 25) + "- item " + i).join("\n"),
  ];
  const t0 = performance.now();
  for (const sample of samples) {
    const frag = renderReleaseNotesMarkdown(sample);
    assert.ok(maxTreeDepth(frag) <= 20, `depth too deep: ${maxTreeDepth(frag)}`);
  }
  const elapsed = performance.now() - t0;
  assert.ok(elapsed < 250, `pathological render took too long: ${elapsed.toFixed(1)}ms`);
});

console.log(`releasenotes: ${passed}/${passed} passed`);

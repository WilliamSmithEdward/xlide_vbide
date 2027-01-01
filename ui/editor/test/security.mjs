import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { importTsSource, stubMonacoPlugin, xlideSpecAlias } from "./_bundle.mjs";

const { vbaLanguageConfiguration, configurations } = await importTsSource(
  `export { vbaLanguageConfiguration } from './src/vba.ts';
   import { registerMarkupLanguage } from './src/formmarkuplang.ts';
   registerMarkupLanguage();
   export { configurations } from 'monaco-editor/editor/editor.api.js';`,
  {
    alias: xlideSpecAlias,
    plugins: [
      stubMonacoPlugin({
        contents: `
          export const configurations = {};
          const stub = new Proxy(function(){}, {get:()=>stub, apply:()=>stub});
          export const languages = new Proxy({setLanguageConfiguration:(id,value)=>configurations[id]=value}, {get:(obj,key)=>obj[key]??stub});
        `,
      }),
    ],
  },
);
const indent = vbaLanguageConfiguration.indentationRules.increaseIndentPattern;
for (const name of ["i", "élément", "変数", "e\u0301"]) {
  assert.ok(indent.test(`For ${name} = 1 To 10`), name);
  assert.ok(indent.test(`For Each ${name} In values`), name);
}
const form = configurations["xlide-form"].onEnterRules[0].beforeText;
assert.ok(form.test('<Frame Name="Main" Caption="a > b">'));
assert.ok(!form.test('<Frame Name="Main" />'));
assert.ok(!form.test("</Frame>"));
// A separate process keeps the regression itself bounded if backtracking returns.
const stress = spawnSync(
  process.execPath,
  [
    "-e",
    'const re=new RegExp(process.argv[1]);process.exit(re.test("<Form "+String.fromCharCode(34).repeat(10000)+"x")?1:0)',
    form.source,
  ],
  { timeout: 2000 },
);
assert.equal(stress.status, 0, "malformed markup must not stall the editor");

const vbaStress = spawnSync(
  process.execPath,
  [
    "-e",
    `
      const inc = new RegExp(process.argv[1], process.argv[2]);
      const dec = new RegExp(process.argv[3], process.argv[4]);
      const q = '    Select Case ' + '"'.repeat(10000) + 'x';
      const qClosed = q + ': End Select';
      const c = '    For i = 1 To 10' + ': '.repeat(5000) + 'x';
      const cClosed = c + ': Next i';
      if (!inc.test(q) || dec.test(q) || inc.test(qClosed)) process.exit(2);
      if (!inc.test(c) || dec.test(c) || inc.test(cClosed)) process.exit(3);
    `,
    indent.source,
    indent.flags,
    vbaLanguageConfiguration.indentationRules.decreaseIndentPattern.source,
    vbaLanguageConfiguration.indentationRules.decreaseIndentPattern.flags,
  ],
  { timeout: 2000 },
);
assert.equal(vbaStress.status, 0, "malformed VBA quotes/colons must not stall indentation regexes");
console.log("Unicode indentation and malformed markup security regressions passed");

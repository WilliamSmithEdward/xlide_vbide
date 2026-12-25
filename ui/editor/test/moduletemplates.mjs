import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  MODULE_TEMPLATES,
  parseCustomTemplates,
  renderCustomModuleTemplate,
  renderModuleTemplate,
  sanitizeModuleName,
  serializeCustomTemplates,
} = await importTsModule("src/moduletemplates.ts");

assert.equal(MODULE_TEMPLATES.length, 5);
assert.equal(sanitizeModuleName("  My-Helper! 123 ", "Fallback"), "MyHelper123");
assert.equal(sanitizeModuleName("123Invalid", "Fallback"), "Fallback");

const util = renderModuleTemplate("utility", "InvoiceTools");
assert.ok(util);
assert.equal(util.name, "InvoiceTools");
assert.equal(util.template.componentKind, 1);
assert.ok(util.source.includes("Option Explicit"));
assert.ok(util.source.includes("InvoiceTools.RunTask"));

const cls = renderModuleTemplate("class", "Customer");
assert.ok(cls);
assert.equal(cls.template.componentKind, 2);
assert.ok(cls.source.includes("Private Sub Class_Initialize()"));
assert.ok(cls.source.includes("Public Property Get Id() As Long"));

const iface = renderModuleTemplate("interface", "ILogger");
assert.ok(iface);
assert.ok(iface.source.includes("Implements ILogger"));

assert.equal(renderModuleTemplate("nonexistent"), null);

// Custom template persistence round-trip & rendering
const saved = serializeCustomTemplates([
  {
    id: "custom-1",
    title: "AdoHelper",
    componentKind: 1,
    defaultName: "ModAdo",
    body: "Option Explicit\n' {{NAME}} helper",
  },
]);
const loaded = parseCustomTemplates(saved);
assert.equal(loaded.length, 1);
const renderedCustom = renderCustomModuleTemplate(loaded[0], "SqlLayer");
assert.equal(renderedCustom.name, "SqlLayer");
assert.ok(renderedCustom.source.includes("' SqlLayer helper"));
assert.deepEqual(parseCustomTemplates("not-json"), []);

console.log("moduletemplates.mjs: all assertions passed");

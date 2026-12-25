import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { ensureOptionExplicit, generateClassProperties, wrapProcedureInErrorHandler } =
  await importTsModule("src/vbarefactors.ts");

// 1. Wrap procedure in error handler (standard)
const sampleSub = [
  "Option Explicit",
  "Public Sub ProcessOrders(ByVal count As Long)",
  "    If count <= 0 Then Exit Sub",
  "    Debug.Print count",
  "End Sub",
].join("\n");

const wrapped = wrapProcedureInErrorHandler(sampleSub, 3);
assert.equal(wrapped.changed, true);
assert.ok(wrapped.source.includes("On Error GoTo ErrHandler"));
assert.ok(wrapped.source.includes("If count <= 0 Then GoTo CleanExit"));
assert.ok(wrapped.source.includes("CleanExit:\n    Exit Sub"));
assert.ok(
  wrapped.source.includes('ErrHandler:\n    MsgBox "Error " & Err.Number & " in ProcessOrders: "'),
);

// Idempotent on second run
const wrappedAgain = wrapProcedureInErrorHandler(wrapped.source, 3);
assert.equal(wrappedAgain.changed, false);
assert.equal(wrappedAgain.reason, "already-handled");

// Wrap with Excel state guard
const guarded = wrapProcedureInErrorHandler(sampleSub, 2, { guardExcelState: true });
assert.equal(guarded.changed, true);
assert.ok(guarded.source.includes("Application.ScreenUpdating = False"));
assert.ok(guarded.source.includes("Application.Calculation = prevCalc"));

// 2. Generate Property Get / Let / Set from Private class fields
const sampleClass = [
  "Option Explicit",
  "Private mCustomerId As Long",
  "Private m_Name As String",
  "Private mSheet As Worksheet",
].join("\n");

const withProps = generateClassProperties(sampleClass, 2, 4);
assert.equal(withProps.changed, true);
assert.ok(withProps.source.includes("Public Property Get CustomerId() As Long"));
assert.ok(withProps.source.includes("Public Property Let CustomerId(ByVal value As Long)"));
assert.ok(withProps.source.includes("Public Property Get Name() As String"));
assert.ok(withProps.source.includes("Public Property Get Sheet() As Worksheet"));
assert.ok(withProps.source.includes("Set Sheet = mSheet"));
assert.ok(withProps.source.includes("Public Property Set Sheet(ByVal value As Worksheet)"));

// Idempotent on second run
const withPropsAgain = generateClassProperties(withProps.source, 2, 4);
assert.equal(withPropsAgain.changed, false);

// 3. Ensure Option Explicit
const missingOE = "Public Sub Hi()\nEnd Sub\n";
const fixedOE = ensureOptionExplicit(missingOE);
assert.equal(fixedOE.changed, true);
assert.ok(fixedOE.source.startsWith("Option Explicit\n"));

const withAttr = 'Attribute VB_Name = "Mod1"\nPublic Sub Hi()\nEnd Sub\n';
const fixedAttr = ensureOptionExplicit(withAttr);
assert.equal(fixedAttr.changed, true);
assert.ok(fixedAttr.source.startsWith('Attribute VB_Name = "Mod1"\nOption Explicit\n'));

const alreadyOE = "Option Explicit\nPublic Sub Hi()\nEnd Sub\n";
assert.equal(ensureOptionExplicit(alreadyOE).changed, false);

console.log("vbarefactors.mjs: all assertions passed");

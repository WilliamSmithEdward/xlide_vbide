/*
 * Curated VBA Module Scaffolding Templates (pure, no Monaco/DOM).
 *
 * Provides idiomatic, Option Explicit-compliant starter archetypes for Standard Modules,
 * Class Modules, Interfaces, Unit Test Modules (XlideAssert), and Worksheet Event handlers.
 */

export interface ModuleTemplateDef {
  id: string;
  /** VBE component kind: 1 = Standard Module (.bas), 2 = Class Module (.cls). */
  componentKind: 1 | 2;
  titleKey: string;
  descKey: string;
  defaultName: string;
  body: string;
}

export const MODULE_TEMPLATES: readonly ModuleTemplateDef[] = [
  {
    id: "utility",
    componentKind: 1,
    titleKey: "ui.vbide.templates.utility.title",
    descKey: "ui.vbide.templates.utility.desc",
    defaultName: "ModUtility",
    body: [
      "Option Explicit",
      "",
      "' Summary: {{NAME}} utility module",
      "Public Sub RunTask()",
      "    On Error GoTo ErrHandler",
      "",
      "    ' TODO: implement task logic",
      "",
      "CleanExit:",
      "    Exit Sub",
      "",
      "ErrHandler:",
      '    MsgBox "Error " & Err.Number & " in {{NAME}}.RunTask: " & Err.Description, vbExclamation',
      "    Resume CleanExit",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "class",
    componentKind: 2,
    titleKey: "ui.vbide.templates.class.title",
    descKey: "ui.vbide.templates.class.desc",
    defaultName: "ClsRecord",
    body: [
      "Option Explicit",
      "",
      "Private mId As Long",
      "Private mName As String",
      "",
      "Private Sub Class_Initialize()",
      "    mId = 0",
      "    mName = vbNullString",
      "End Sub",
      "",
      "Private Sub Class_Terminate()",
      "    ' Release owned object references here",
      "End Sub",
      "",
      "Public Property Get Id() As Long",
      "    Id = mId",
      "End Property",
      "",
      "Public Property Let Id(ByVal value As Long)",
      "    mId = value",
      "End Property",
      "",
      "Public Property Get Name() As String",
      "    Name = mName",
      "End Property",
      "",
      "Public Property Let Name(ByVal value As String)",
      "    mName = value",
      "End Property",
    ].join("\r\n"),
  },
  {
    id: "interface",
    componentKind: 2,
    titleKey: "ui.vbide.templates.interface.title",
    descKey: "ui.vbide.templates.interface.desc",
    defaultName: "IService",
    body: [
      "Option Explicit",
      "",
      "' Interface: {{NAME}}",
      "' Implement in a class module with: Implements {{NAME}}",
      "",
      "Public Property Get ServiceName() As String",
      "End Property",
      "",
      "Public Function Execute(ByVal inputValue As Variant) As Boolean",
      "End Function",
    ].join("\r\n"),
  },
  {
    id: "tests",
    componentKind: 1,
    titleKey: "ui.vbide.templates.tests.title",
    descKey: "ui.vbide.templates.tests.desc",
    defaultName: "ModTests",
    body: [
      "Option Explicit",
      "'@TestModule",
      "",
      "'@TestMethod",
      "Public Sub TestExamplePasses()",
      "    Dim actual As Long",
      "    actual = 2 + 2",
      '    XlideAssert.AreEqual 4, actual, "2 + 2 should equal 4"',
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "events",
    componentKind: 1,
    titleKey: "ui.vbide.templates.events.title",
    descKey: "ui.vbide.templates.events.desc",
    defaultName: "ModSheetEvents",
    body: [
      "Option Explicit",
      "",
      "' Paste into a Worksheet code module to guard Worksheet_Change safely",
      "Private Sub Worksheet_Change(ByVal Target As Range)",
      "    On Error GoTo CleanExit",
      "    Application.EnableEvents = False",
      "",
      '    If Not Intersect(Target, Me.Range("A1:A100")) Is Nothing Then',
      "        ' Handle edited cells here",
      "    End If",
      "",
      "CleanExit:",
      "    Application.EnableEvents = True",
      "End Sub",
    ].join("\r\n"),
  },
];

/** Sanitizes a proposed VBA module name into a valid identifier. */
export function sanitizeModuleName(raw: string, fallback: string): string {
  const cleaned = raw.trim().replace(/[^A-Za-z0-9_]/g, "");
  if (!cleaned || !/^[A-Za-z]/.test(cleaned)) {
    return fallback;
  }
  return cleaned.slice(0, 31);
}

/** Renders the template body with the sanitized module name substituted. */
export function renderModuleTemplate(
  templateId: string,
  moduleName?: string,
): {
  template: ModuleTemplateDef;
  name: string;
  source: string;
} | null {
  const template = MODULE_TEMPLATES.find((t) => t.id === templateId);
  if (!template) return null;
  const name = sanitizeModuleName(moduleName ?? "", template.defaultName);
  const source = template.body.replace(/\{\{NAME\}\}/g, name);
  return { template, name, source };
}

export interface CustomModuleTemplate {
  id: string;
  title: string;
  componentKind: 1 | 2;
  defaultName: string;
  body: string;
}

/** Parses persisted custom module templates JSON safely. */
export function parseCustomTemplates(raw: string | null | undefined): CustomModuleTemplate[] {
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    const out: CustomModuleTemplate[] = [];
    for (const item of parsed) {
      if (!item || typeof item !== "object") continue;
      const rec = item as Record<string, unknown>;
      const id = typeof rec.id === "string" ? rec.id.trim() : "";
      const title = typeof rec.title === "string" ? rec.title.trim() : "";
      const body = typeof rec.body === "string" ? rec.body : "";
      const kind = rec.componentKind === 2 ? 2 : 1;
      const defaultName =
        typeof rec.defaultName === "string" && rec.defaultName.trim()
          ? rec.defaultName.trim()
          : title || "ModCustom";
      if (id && title && body) {
        out.push({ id, title, componentKind: kind, defaultName, body });
      }
    }
    return out;
  } catch {
    return [];
  }
}

/** Serializes custom module templates for preference storage. */
export function serializeCustomTemplates(list: readonly CustomModuleTemplate[]): string {
  return JSON.stringify(list);
}

/** Renders a custom module template with {{NAME}} substitution. */
export function renderCustomModuleTemplate(
  tpl: CustomModuleTemplate,
  moduleName?: string,
): { name: string; source: string; componentKind: 1 | 2 } {
  const name = sanitizeModuleName(moduleName ?? "", tpl.defaultName);
  return {
    name,
    source: tpl.body.replace(/\{\{NAME\}\}/g, name),
    componentKind: tpl.componentKind,
  };
}

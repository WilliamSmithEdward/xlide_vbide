/*
 * THE CUSTOM UI SCHEMA, as the editor needs it: which elements go inside which, which attributes
 * each takes, what an attribute's values may be, and the VBA signature of every callback.
 *
 * Written from Microsoft's customUI (2006/01) and customUI14 (2009/07) schemas and the
 * documented callback signatures, kept to what an author types. It drives completion, hovers,
 * the squiggles and Generate Callbacks; it is not what decides whether Office loads a part,
 * so it says "Office ignores" where the real schema would refuse - a warning, never a block.
 */

export const NS_2010 = "http://schemas.microsoft.com/office/2009/07/customui";
export const NS_2007 = "http://schemas.microsoft.com/office/2006/01/customui";

export type PartKind = "2010" | "2007";

export interface AttrSpec {
  readonly doc: string;
  /** The values it takes, for completion and the check. */
  readonly values?: readonly string[];
  /** A callback: its value names a VBA procedure. */
  readonly callback?: boolean;
}

export interface ElementSpec {
  readonly doc: string;
  readonly children: readonly string[];
  readonly attrs: readonly string[];
  /** It must have one of id, idQ or idMso. */
  readonly needsId?: boolean;
  /** Only id, never idMso or idQ (a custom thing with nothing built in to point at). */
  readonly customOnly?: boolean;
}

const BOOL = ["true", "false"] as const;

// Attribute groups, as the schema composes them.
const ID = ["id", "idQ", "idMso", "tag"];
const ID_CUSTOM = ["id", "idQ", "tag"];
const POS = ["insertAfterMso", "insertBeforeMso", "insertAfterQ", "insertBeforeQ"];
const VIS = ["visible", "getVisible"];
const ENA = ["enabled", "getEnabled"];
const LABEL = ["label", "getLabel"];
const SHOWLABEL = ["showLabel", "getShowLabel"];
const IMAGE = ["image", "imageMso", "getImage"];
const SHOWIMAGE = ["showImage", "getShowImage"];
const TIPS = ["screentip", "getScreentip", "supertip", "getSupertip"];
const KEYTIP = ["keytip", "getKeytip"];
const SIZE = ["size", "getSize"];
const DESC = ["description", "getDescription"];
const ITEMS = ["getItemCount", "getItemID", "getItemLabel", "getItemImage", "getItemScreentip", "getItemSupertip", "showItemImage"];

const CONTROL_BASE = [...ID, ...POS, ...VIS, ...ENA, ...LABEL, ...SHOWLABEL, ...IMAGE, ...SHOWIMAGE, ...TIPS, ...KEYTIP];

/** What a group (and a box) holds. */
const GROUP_CONTROLS = [
  "box", "button", "buttonGroup", "checkBox", "comboBox", "control", "dropDown", "dynamicMenu",
  "editBox", "gallery", "labelControl", "menu", "separator", "splitButton", "toggleButton",
];

/** What a menu (and a context menu, and the Office 2007 Office menu) holds. */
const MENU_CONTROLS = ["button", "checkBox", "control", "dynamicMenu", "gallery", "menu", "menuSeparator", "splitButton", "toggleButton"];

/** What Backstage's top and bottom item areas hold. */
const BACKSTAGE_ITEMS = [
  "button", "checkBox", "editBox", "dropDown", "radioGroup", "comboBox", "hyperlink",
  "labelControl", "groupBox", "layoutContainer", "imageControl",
];

export const ATTRS: Readonly<Record<string, AttrSpec>> = {
  xmlns: { doc: "The custom UI namespace. customUI14.xml: http://schemas.microsoft.com/office/2009/07/customui; customUI.xml: http://schemas.microsoft.com/office/2006/01/customui.", values: [NS_2010, NS_2007] },
  onLoad: { doc: "Called once when the ribbon loads, with the IRibbonUI to keep for Invalidate and InvalidateControl.", callback: true },
  loadImage: { doc: "Called for each image=\"...\" name, to supply the picture yourself instead of from the part's images.", callback: true },
  id: { doc: "Your own unique id for a custom control. Every id in the part must differ." },
  idMso: { doc: "The id of a built-in control, tab or group (TabHome, Copy, GroupClipboard...): the control is Office's own, repurposed, moved or hidden." },
  idQ: { doc: "A qualified id (prefix:name), to share a tab or group between add-ins that declare the same namespace prefix." },
  tag: { doc: "Any text of yours, read back from IRibbonControl.Tag in a callback." },
  insertAfterMso: { doc: "Places this after a built-in control, tab or group (by idMso)." },
  insertBeforeMso: { doc: "Places this before a built-in control, tab or group (by idMso)." },
  insertAfterQ: { doc: "Places this after a control with this qualified id." },
  insertBeforeQ: { doc: "Places this before a control with this qualified id." },
  visible: { doc: "Whether it shows.", values: BOOL },
  getVisible: { doc: "Callback deciding whether it shows.", callback: true },
  enabled: { doc: "Whether it can be used.", values: BOOL },
  getEnabled: { doc: "Callback deciding whether it can be used.", callback: true },
  label: { doc: "The text shown." },
  getLabel: { doc: "Callback supplying the text shown.", callback: true },
  showLabel: { doc: "Whether its label shows.", values: BOOL },
  getShowLabel: { doc: "Callback deciding whether its label shows.", callback: true },
  image: { doc: "The name (id) of a picture in this part's images, or a name passed to loadImage." },
  imageMso: { doc: "A built-in Office icon by name: HappyFace, FileSave, Copy, Paste, Refresh, Help..." },
  getImage: { doc: "Callback supplying the picture (an IPictureDisp, or an imageMso name).", callback: true },
  showImage: { doc: "Whether its picture shows.", values: BOOL },
  getShowImage: { doc: "Callback deciding whether its picture shows.", callback: true },
  screentip: { doc: "The bold first line of its tooltip." },
  getScreentip: { doc: "Callback supplying the tooltip's first line.", callback: true },
  supertip: { doc: "The rest of its tooltip." },
  getSupertip: { doc: "Callback supplying the rest of the tooltip.", callback: true },
  keytip: { doc: "The KeyTip letters shown when Alt is pressed." },
  getKeytip: { doc: "Callback supplying the KeyTip.", callback: true },
  size: { doc: "normal (small icon) or large.", values: ["normal", "large"] },
  getSize: { doc: "Callback deciding normal or large.", callback: true },
  description: { doc: "A second line of text, shown when the menu's itemSize is large." },
  getDescription: { doc: "Callback supplying the description.", callback: true },
  onAction: { doc: "Callback run when it is clicked or chosen.", callback: true },
  getPressed: { doc: "Callback deciding whether it is pressed or ticked.", callback: true },
  onChange: { doc: "Callback run when the text is changed and Enter or Tab is pressed.", callback: true },
  getText: { doc: "Callback supplying the text in the box.", callback: true },
  maxLength: { doc: "The most characters the box takes (1 to 1024)." },
  sizeString: { doc: "Text as wide as the box should be: \"WWWWWWWW\"." },
  getItemCount: { doc: "Callback supplying how many items there are.", callback: true },
  getItemID: { doc: "Callback supplying an item's id, by index.", callback: true },
  getItemLabel: { doc: "Callback supplying an item's label, by index.", callback: true },
  getItemImage: { doc: "Callback supplying an item's picture, by index.", callback: true },
  getItemScreentip: { doc: "Callback supplying an item's tooltip, by index.", callback: true },
  getItemSupertip: { doc: "Callback supplying the rest of an item's tooltip, by index.", callback: true },
  getItemHeight: { doc: "Callback supplying the gallery's item height.", callback: true },
  getItemWidth: { doc: "Callback supplying the gallery's item width.", callback: true },
  getSelectedItemID: { doc: "Callback supplying the selected item's id.", callback: true },
  getSelectedItemIndex: { doc: "Callback supplying the selected item's index.", callback: true },
  showItemImage: { doc: "Whether items show their pictures.", values: BOOL },
  showItemLabel: { doc: "Whether items show their labels.", values: BOOL },
  invalidateContentOnDrop: { doc: "Asks for the items again every time it is opened.", values: BOOL },
  getContent: { doc: "Callback supplying the menu's XML (a <menu> element as a string) each time it opens.", callback: true },
  itemSize: { doc: "normal, or large for items with a description line.", values: ["normal", "large"] },
  columns: { doc: "How many columns of items the gallery shows." },
  rows: { doc: "How many rows of items the gallery shows." },
  itemHeight: { doc: "Each gallery item's height, in pixels." },
  itemWidth: { doc: "Each gallery item's width, in pixels." },
  boxStyle: { doc: "Whether the box lays its controls out across or down.", values: ["horizontal", "vertical"] },
  title: { doc: "The heading text." },
  getTitle: { doc: "Callback supplying the heading.", callback: true },
  startFromScratch: { doc: "true hides every built-in tab and the Quick Access Toolbar: only your tabs show.", values: BOOL },
  autoScale: { doc: "Lets the group shrink its controls as the window narrows.", values: BOOL },
  centerVertically: { doc: "Centres the group's controls vertically.", values: BOOL },
  onShow: { doc: "Called when Backstage opens.", callback: true },
  onHide: { doc: "Called when Backstage closes.", callback: true },
  isDefinitive: { doc: "Closes Backstage after the action runs.", values: BOOL },
  columnWidthPercent: { doc: "The first column's width, as a percentage." },
  firstColumnMinWidth: { doc: "The first column's narrowest width, in pixels." },
  firstColumnMaxWidth: { doc: "The first column's widest width, in pixels." },
  secondColumnMinWidth: { doc: "The second column's narrowest width, in pixels." },
  secondColumnMaxWidth: { doc: "The second column's widest width, in pixels." },
  helperText: { doc: "Explanatory text under the group's heading." },
  getHelperText: { doc: "Callback supplying the helper text.", callback: true },
  style: { doc: "How the Backstage group is drawn.", values: ["normal", "warning", "error"] },
  getStyle: { doc: "Callback supplying the group's style.", callback: true },
  allowedTaskSizes: { doc: "Which task sizes the group may show.", values: ["largeMediumSmall", "largeMedium", "large", "mediumSmall", "medium", "small"] },
  target: { doc: "The address the hyperlink opens." },
  getTarget: { doc: "Callback supplying the hyperlink's address.", callback: true },
  altText: { doc: "The picture's text for screen readers." },
  getAltText: { doc: "Callback supplying the alternative text.", callback: true },
  align: { doc: "Where the container puts its controls.", values: ["topLeft", "top", "topRight", "left", "center", "right", "bottomLeft", "bottom", "bottomRight"] },
  expand: { doc: "Which way the container stretches.", values: ["neither", "horizontal", "vertical", "both"] },
  layoutChildren: { doc: "Whether the container lays its controls across or down.", values: ["horizontal", "vertical"] },
  alignLabel: { doc: "Where the control's label sits.", values: ["topLeft", "top", "topRight", "left", "center", "right", "bottomLeft", "bottom", "bottomRight"] },
  noWrap: { doc: "Keeps the label on one line.", values: BOOL },
};

const ELEMENTS: Record<string, ElementSpec> = {
  customUI: { doc: "The root of a custom UI part.", children: ["commands", "ribbon", "backstage", "contextMenus"], attrs: ["xmlns", "onLoad", "loadImage"] },
  commands: { doc: "Built-in commands to repurpose or disable.", children: ["command"], attrs: [] },
  command: { doc: "Repurposes a built-in command (by idMso): onAction runs instead of Office's own action.", children: [], attrs: ["idMso", ...ENA, "onAction"] },
  ribbon: { doc: "The ribbon: its tabs, contextual tabs and the Quick Access Toolbar.", children: ["qat", "tabs", "contextualTabs"], attrs: ["startFromScratch"] },
  qat: { doc: "The Quick Access Toolbar (only with startFromScratch=\"true\").", children: ["sharedControls", "documentControls"], attrs: [] },
  sharedControls: { doc: "Quick Access Toolbar controls shown for every document.", children: ["control", "button", "separator"], attrs: [] },
  documentControls: { doc: "Quick Access Toolbar controls shown for this document.", children: ["control", "button", "separator"], attrs: [] },
  tabs: { doc: "The ribbon's tabs.", children: ["tab"], attrs: [] },
  contextualTabs: { doc: "Tabs that show only in a context (a chart or a table selected).", children: ["tabSet"], attrs: [] },
  tabSet: { doc: "A built-in set of contextual tabs, by idMso (TabSetChartTools, TabSetTableToolsExcel...).", children: ["tab"], attrs: ["idMso", ...VIS] },
  tab: { doc: "A ribbon tab: your own (id) or a built-in one (idMso=\"TabHome\").", children: ["group"], attrs: [...ID, ...POS, ...VIS, ...LABEL, ...KEYTIP], needsId: true },
  group: { doc: "A group of controls on a tab.", children: [...GROUP_CONTROLS, "dialogBoxLauncher"], attrs: [...ID, ...POS, ...VIS, ...LABEL, ...IMAGE, ...TIPS, ...KEYTIP, "autoScale", "centerVertically"], needsId: true },
  box: { doc: "Lays controls out in a row or a column inside a group.", children: GROUP_CONTROLS, attrs: [...ID_CUSTOM, ...POS, ...VIS, "boxStyle"], needsId: true, customOnly: true },
  buttonGroup: { doc: "Buttons drawn joined together.", children: ["button", "control", "dynamicMenu", "gallery", "menu", "splitButton", "toggleButton", "separator"], attrs: [...ID_CUSTOM, ...POS, ...VIS], needsId: true, customOnly: true },
  button: { doc: "A button that runs onAction.", children: [], attrs: [...CONTROL_BASE, ...SIZE, ...DESC, "onAction"], needsId: true },
  toggleButton: { doc: "A button that stays pressed: onAction is told pressed True or False.", children: [], attrs: [...CONTROL_BASE, ...SIZE, ...DESC, "onAction", "getPressed"], needsId: true },
  checkBox: { doc: "A tick box: onAction is told pressed True or False.", children: [], attrs: [...ID, ...POS, ...VIS, ...ENA, ...LABEL, ...TIPS, ...KEYTIP, ...DESC, "onAction", "getPressed"], needsId: true },
  editBox: { doc: "A text box: onChange is told the text.", children: [], attrs: [...CONTROL_BASE, "maxLength", "sizeString", "getText", "onChange"], needsId: true },
  comboBox: { doc: "A text box with a list of suggestions.", children: ["item"], attrs: [...CONTROL_BASE, ...ITEMS, "maxLength", "sizeString", "getText", "onChange", "invalidateContentOnDrop"], needsId: true },
  dropDown: { doc: "A list to choose one item from: onAction is told its id and index.", children: ["item", "button"], attrs: [...CONTROL_BASE, ...ITEMS, "showItemLabel", "sizeString", "onAction", "getSelectedItemID", "getSelectedItemIndex"], needsId: true },
  gallery: { doc: "A grid of items to choose from.", children: ["item", "button"], attrs: [...CONTROL_BASE, ...SIZE, ...DESC, ...ITEMS, "showItemLabel", "sizeString", "columns", "rows", "itemHeight", "itemWidth", "getItemHeight", "getItemWidth", "onAction", "getSelectedItemID", "getSelectedItemIndex", "invalidateContentOnDrop"], needsId: true },
  item: { doc: "One item of a list or gallery.", children: [], attrs: ["id", "label", "image", "imageMso", "screentip", "supertip"], needsId: true, customOnly: true },
  menu: { doc: "A drop-down menu of controls.", children: MENU_CONTROLS, attrs: [...CONTROL_BASE, ...SIZE, ...DESC, "itemSize"], needsId: true },
  dynamicMenu: { doc: "A menu whose contents getContent supplies each time it opens.", children: [], attrs: [...CONTROL_BASE, ...SIZE, ...DESC, "getContent", "invalidateContentOnDrop"], needsId: true },
  splitButton: { doc: "A button with a menu beside it: one button (or toggleButton), then one menu.", children: ["button", "toggleButton", "menu"], attrs: [...ID, ...POS, ...VIS, ...ENA, ...SHOWLABEL, ...KEYTIP, ...SIZE], needsId: true },
  labelControl: { doc: "Text in a group.", children: [], attrs: [...ID, ...POS, ...VIS, ...ENA, ...LABEL, ...SHOWLABEL, ...TIPS], needsId: true },
  control: { doc: "A built-in control by idMso, as it is (in a group, the QAT or a menu).", children: [], attrs: [...CONTROL_BASE, ...SIZE, ...DESC], needsId: true },
  separator: { doc: "A vertical line between controls.", children: [], attrs: [...ID_CUSTOM, ...POS, ...VIS] },
  menuSeparator: { doc: "A line, or a heading, between menu items.", children: [], attrs: [...ID_CUSTOM, ...POS, "title", "getTitle"] },
  dialogBoxLauncher: { doc: "The small arrow in the corner of a group: one button.", children: ["button"], attrs: [] },
  contextMenus: { doc: "Right-click menus to change (Office 2010 and later).", children: ["contextMenu"], attrs: [] },
  contextMenu: { doc: "A built-in right-click menu by idMso (ContextMenuCell, ContextMenuRow...).", children: MENU_CONTROLS, attrs: ["idMso"] },
  officeMenu: { doc: "The Office 2007 Office-button menu.", children: MENU_CONTROLS, attrs: [] },
};

/** Backstage's elements; some share a name with a ribbon element and mean something else there. */
const BACKSTAGE: Record<string, ElementSpec> = {
  backstage: { doc: "The File tab (Backstage view), Office 2010 and later.", children: ["tab", "button"], attrs: ["onShow", "onHide"] },
  tab: { doc: "A Backstage tab: a page of the File tab.", children: ["firstColumn", "secondColumn"], attrs: [...ID, ...POS, ...VIS, ...ENA, ...LABEL, ...KEYTIP, "title", "getTitle", "columnWidthPercent", "firstColumnMinWidth", "firstColumnMaxWidth", "secondColumnMinWidth", "secondColumnMaxWidth"], needsId: true },
  button: { doc: "A Backstage button (a fast command in the File tab's list, or in a group).", children: [], attrs: [...ID, ...POS, ...VIS, ...ENA, ...LABEL, ...IMAGE, ...TIPS, ...KEYTIP, ...DESC, "onAction", "isDefinitive", "style", "expand"], needsId: true },
  firstColumn: { doc: "The left column of a Backstage tab.", children: ["group", "taskGroup", "taskFormGroup"], attrs: [] },
  secondColumn: { doc: "The right column of a Backstage tab.", children: ["group", "taskGroup", "taskFormGroup"], attrs: [...VIS] },
  group: { doc: "A Backstage group.", children: ["primaryItem", "topItems", "bottomItems"], attrs: [...ID, ...POS, ...VIS, ...LABEL, ...SHOWLABEL, "helperText", "getHelperText", "style", "getStyle"], needsId: true },
  primaryItem: { doc: "The group's main button or menu.", children: ["button", "menu"], attrs: [] },
  topItems: { doc: "The group's upper controls.", children: BACKSTAGE_ITEMS, attrs: [] },
  bottomItems: { doc: "The group's lower controls.", children: BACKSTAGE_ITEMS, attrs: [] },
  groupBox: { doc: "A framed set of controls.", children: BACKSTAGE_ITEMS, attrs: [...ID, ...LABEL, ...VIS, "expand"], needsId: true },
  layoutContainer: { doc: "Lays controls out.", children: BACKSTAGE_ITEMS, attrs: [...ID, ...VIS, "align", "expand", "layoutChildren"], needsId: true },
  taskGroup: { doc: "A list of tasks in categories.", children: ["category"], attrs: [...ID, ...POS, ...VIS, ...LABEL, ...SHOWLABEL, "helperText", "getHelperText", "allowedTaskSizes"], needsId: true },
  taskFormGroup: { doc: "Tasks that each show a form of groups.", children: ["category"], attrs: [...ID, ...POS, ...VIS, ...LABEL, ...SHOWLABEL, "helperText", "getHelperText", "allowedTaskSizes"], needsId: true },
  category: { doc: "A category of tasks.", children: ["task"], attrs: [...ID, ...VIS, ...LABEL], needsId: true },
  task: { doc: "One task: an action, or a form of groups.", children: ["group"], attrs: [...ID, ...POS, ...VIS, ...ENA, ...LABEL, ...IMAGE, ...KEYTIP, ...DESC, "onAction", "isDefinitive"], needsId: true },
  radioGroup: { doc: "Option buttons: onAction is told the chosen one's id and index.", children: ["radioButton"], attrs: [...ID, ...VIS, ...ENA, ...LABEL, ...KEYTIP, "onAction", "getSelectedItemID", "getSelectedItemIndex", ...ITEMS], needsId: true },
  radioButton: { doc: "One option of a radio group.", children: [], attrs: ["id", ...LABEL], needsId: true, customOnly: true },
  hyperlink: { doc: "A link: onAction runs, or target opens.", children: [], attrs: [...ID, ...VIS, ...ENA, ...LABEL, ...IMAGE, ...TIPS, ...KEYTIP, "target", "getTarget", "onAction"], needsId: true },
  imageControl: { doc: "A picture.", children: [], attrs: [...ID, ...VIS, ...ENA, "image", "imageMso", "getImage", "altText", "getAltText"], needsId: true },
  menu: { doc: "A Backstage menu.", children: ["button", "checkBox", "menu", "menuGroup"], attrs: [...ID, ...VIS, ...ENA, ...LABEL, ...IMAGE, ...TIPS, ...KEYTIP, ...DESC], needsId: true },
  menuGroup: { doc: "A group of items in a Backstage menu.", children: ["button", "checkBox", "menu"], attrs: [...ID, ...LABEL, "itemSize"], needsId: true },
  checkBox: { doc: "A Backstage tick box.", children: [], attrs: [...ID, ...VIS, ...ENA, ...LABEL, ...TIPS, ...KEYTIP, ...DESC, "onAction", "getPressed", "expand"], needsId: true },
  editBox: { doc: "A Backstage text box.", children: [], attrs: [...ID, ...VIS, ...ENA, ...LABEL, ...TIPS, ...KEYTIP, "maxLength", "sizeString", "getText", "onChange", "alignLabel", "expand"], needsId: true },
  dropDown: { doc: "A Backstage drop-down list.", children: ["item"], attrs: [...ID, ...VIS, ...ENA, ...LABEL, ...TIPS, ...KEYTIP, ...ITEMS, "sizeString", "onAction", "getSelectedItemID", "getSelectedItemIndex", "alignLabel", "expand"], needsId: true },
  comboBox: { doc: "A Backstage combo box.", children: ["item"], attrs: [...ID, ...VIS, ...ENA, ...LABEL, ...TIPS, ...KEYTIP, ...ITEMS, "sizeString", "getText", "onChange", "alignLabel", "expand"], needsId: true },
  labelControl: { doc: "Backstage text.", children: [], attrs: [...ID, ...VIS, ...ENA, ...LABEL, "alignLabel", "noWrap"], needsId: true },
  item: ELEMENTS.item!,
};

/** The elements of the 2010 schema outside Backstage. */
const ELEMENTS_2010: Record<string, ElementSpec> = { ...ELEMENTS, backstage: BACKSTAGE.backstage! };
delete ELEMENTS_2010.officeMenu;

/** The 2007 schema: no Backstage and no context menus, but the Office menu. */
const ELEMENTS_2007: Record<string, ElementSpec> = {
  ...ELEMENTS,
  customUI: { ...ELEMENTS.customUI!, children: ["commands", "ribbon"] },
  ribbon: { ...ELEMENTS.ribbon!, children: ["officeMenu", "qat", "tabs", "contextualTabs"] },
};
delete ELEMENTS_2007.contextMenus;
delete ELEMENTS_2007.contextMenu;

/** An element's spec: by its name, and whether it is inside Backstage, in a part of this kind. */
export function elementSpec(name: string, kind: PartKind, inBackstage: boolean): ElementSpec | undefined {
  if (inBackstage && kind === "2010") {
    return BACKSTAGE[name];
  }
  return (kind === "2010" ? ELEMENTS_2010 : ELEMENTS_2007)[name];
}

/** The attribute's spec, or undefined for one the schema does not have. */
export function attrSpec(name: string): AttrSpec | undefined {
  return ATTRS[name];
}

/** Whether an element name (unprefixed) is inside Backstage, given its ancestors' names. */
export function isInBackstage(ancestors: readonly string[]): boolean {
  return ancestors.some((one) => one === "backstage" || one.endsWith(":backstage"));
}

/**
 * The VBA parameters of a callback, by attribute and the element it is on. From Microsoft's
 * "Customizing the Office Fluent ribbon for developers" signatures, in VBA.
 */
export function callbackParams(attr: string, element: string): string {
  switch (attr) {
    case "onLoad": return "ribbon As IRibbonUI";
    case "loadImage": return "imageId As String, ByRef image";
    case "onShow":
    case "onHide": return "contextObject As Object";
    case "onChange": return "control As IRibbonControl, text As String";
    case "onAction":
      switch (element) {
        case "toggleButton":
        case "checkBox": return "control As IRibbonControl, pressed As Boolean";
        case "dropDown":
        case "gallery":
        case "radioGroup": return "control As IRibbonControl, id As String, index As Integer";
        case "command": return "control As IRibbonControl, ByRef cancelDefault";
        default: return "control As IRibbonControl";
      }
    case "getItemCount": return "control As IRibbonControl, ByRef count";
    case "getItemID":
    case "getItemLabel":
    case "getItemScreentip":
    case "getItemSupertip": return "control As IRibbonControl, index As Integer, ByRef returnedVal";
    case "getItemImage": return "control As IRibbonControl, index As Integer, ByRef image";
    case "getImage": return "control As IRibbonControl, ByRef image";
    default: return "control As IRibbonControl, ByRef returnedVal";
  }
}

/** Built-in tab ids an author reaches for, Excel's first. */
export const COMMON_TAB_IDS: readonly string[] = [
  "TabHome", "TabInsert", "TabPageLayoutExcel", "TabFormulas", "TabData", "TabReview", "TabView",
  "TabDeveloper", "TabAddIns", "TabDrawInk", "TabAutomate", "TabHelp",
];

/** Built-in groups an author reaches for, to place a group after or hide one. */
export const COMMON_GROUP_IDS: readonly string[] = [
  "GroupClipboard", "GroupFont", "GroupAlignmentExcel", "GroupNumber", "GroupStyles", "GroupCells",
  "GroupEditingExcel", "GroupInsertTablesExcel", "GroupInsertChartsExcel", "GroupFunctionLibrary",
  "GroupNamedCells", "GroupFormulaAuditing", "GroupSortFilter", "GroupDataTools", "GroupCode",
  "GroupControls", "GroupXml", "GroupAddInsCustomToolbars",
];

/** Built-in right-click menus in Excel. */
export const COMMON_CONTEXT_MENUS: readonly string[] = [
  "ContextMenuCell", "ContextMenuRow", "ContextMenuColumn", "ContextMenuWorkbookTab",
  "ContextMenuListRange", "ContextMenuPivotTable", "ContextMenuShape", "ContextMenuChartArea",
];

/** Built-in icons people use most, for imageMso completion. Office has thousands; any of them works. */
export const COMMON_IMAGE_MSO: readonly string[] = [
  "HappyFace", "FileSave", "FileSaveAs", "FileOpen", "FileNew", "FilePrint", "FileClose", "Copy", "Cut",
  "Paste", "Undo", "Redo", "Refresh", "Help", "Info", "Delete", "Clear", "Find", "Replace",
  "SortAscendingExcel", "SortDescendingExcel", "Filter", "AutoSum", "ChartInsert", "TableInsert",
  "PivotTableInsert", "PictureInsertFromFile", "HyperlinkInsert", "ReviewNewComment", "MacroPlay",
  "MacroRecord", "VisualBasic", "AddInManager", "ControlProperties", "ControlsGallery", "DatabaseSqlServer",
  "ExportExcel", "ImportExcel", "FileSendAsAttachment", "SendCopyFlyout", "Calculator", "CalculateNow",
  "FormulaEvaluate", "NameManager", "DataValidation", "ConditionalFormattingMenu", "FormatPainter",
  "Bold", "Italic", "Underline", "FontColorPicker", "FillColorPicker", "BordersAll", "MergeCenter",
  "WrapText", "ZoomIn", "ZoomOut", "WindowNew", "WindowsArrangeAll", "FreezePanes", "GridlinesExcel",
  "ShapeRectangle", "SmartArtInsert", "ClipArtInsert", "Lock", "Unlock", "ProtectSheet", "AdpPrimaryKey",
  "PropertySheet", "TagMarkComplete", "AcceptInvitation", "DeclineInvitation", "CreateReport",
  "Chart3DColumnChart", "ObjectPictureFill", "OutlineSubtotals", "GroupSmartArtQuickStyles",
  "SignatureLineInsert", "ShowClipboard", "GoTo", "SelectAll", "ListMacros", "ViewCode",
];

/*
 * Starting points for a custom UI part: the XML a new part starts with, and samples an author
 * can drop in - each a whole part that Office loads as it is.
 */

import { NS_2007, NS_2010, type PartKind } from "./ribbonSchema.js";

export interface RibbonSample {
  readonly key: string;
  readonly label: string;
  /** Only for this kind of part, when it uses what the other does not have. */
  readonly only?: PartKind;
  readonly body: string;
}

const wrap = (kind: PartKind, body: string, onLoad = true): string =>
  `<customUI xmlns="${kind === "2010" ? NS_2010 : NS_2007}"${onLoad ? " onLoad=\"Ribbon_Load\"" : ""}>\n${body}\n</customUI>\n`;

export const SAMPLES: readonly RibbonSample[] = [
  {
    key: "tab",
    label: "Custom Tab",
    body: `  <ribbon>
    <tabs>
      <tab id="tabCustom" label="My Tab">
        <group id="grpMain" label="My Group">
          <button id="btnRun" label="Run" imageMso="MacroPlay" size="large" onAction="Run_Click"
                  screentip="Run" supertip="Runs the macro." />
          <button id="btnRefresh" label="Refresh" imageMso="Refresh" onAction="Refresh_Click" />
          <separator id="sep1" />
          <toggleButton id="tglOption" label="Option" imageMso="HappyFace" onAction="Option_Toggle" getPressed="Option_GetPressed" />
        </group>
      </tab>
    </tabs>
  </ribbon>`,
  },
  {
    key: "home",
    label: "Group on the Home Tab",
    body: `  <ribbon>
    <tabs>
      <tab idMso="TabHome">
        <group id="grpTools" label="My Tools" insertAfterMso="GroupClipboard">
          <button id="btnTool" label="Tool" imageMso="HappyFace" size="large" onAction="Tool_Click" />
        </group>
      </tab>
    </tabs>
  </ribbon>`,
  },
  {
    key: "controls",
    label: "Every Kind of Control",
    body: `  <ribbon>
    <tabs>
      <tab id="tabControls" label="Controls">
        <group id="grpControls" label="Controls">
          <button id="btnButton" label="Button" imageMso="HappyFace" onAction="Button_Click" />
          <checkBox id="chkBox" label="Check Box" onAction="CheckBox_Click" getPressed="CheckBox_GetPressed" />
          <editBox id="txtBox" label="Edit Box" sizeString="WWWWWWWW" onChange="EditBox_Change" />
          <dropDown id="ddList" label="Drop Down" onAction="DropDown_Select">
            <item id="ddItem1" label="One" />
            <item id="ddItem2" label="Two" />
          </dropDown>
          <menu id="mnuMenu" label="Menu" imageMso="ControlsGallery">
            <button id="mnuItem1" label="First" onAction="Menu_Click" />
            <button id="mnuItem2" label="Second" onAction="Menu_Click" />
          </menu>
          <splitButton id="splSplit" size="large">
            <button id="splMain" label="Split Button" imageMso="FileSave" onAction="Split_Click" />
            <menu id="splMenu">
              <button id="splItem" label="Other" onAction="Split_Click" />
            </menu>
          </splitButton>
          <dialogBoxLauncher>
            <button id="dlgLauncher" screentip="More" onAction="Launcher_Click" />
          </dialogBoxLauncher>
        </group>
      </tab>
    </tabs>
  </ribbon>`,
  },
  {
    key: "dynamic",
    label: "Dynamic Labels and Menu",
    body: `  <ribbon>
    <tabs>
      <tab id="tabDynamic" label="Dynamic">
        <group id="grpDynamic" label="Dynamic">
          <button id="btnCount" getLabel="Count_GetLabel" getEnabled="Count_GetEnabled" imageMso="AutoSum" onAction="Count_Click" />
          <dynamicMenu id="dynMenu" label="Recent" imageMso="FileOpen" getContent="Recent_GetContent" invalidateContentOnDrop="true" />
        </group>
      </tab>
    </tabs>
  </ribbon>`,
  },
  {
    key: "repurpose",
    label: "Repurpose a Built-in Command",
    body: `  <commands>
    <command idMso="FileSave" onAction="FileSave_Repurpose" />
  </commands>`,
  },
  {
    key: "scratch",
    label: "Only My Tab (startFromScratch)",
    body: `  <ribbon startFromScratch="true">
    <tabs>
      <tab id="tabOnly" label="App">
        <group id="grpApp" label="App">
          <button id="btnStart" label="Start" imageMso="MacroPlay" size="large" onAction="Start_Click" />
        </group>
      </tab>
    </tabs>
  </ribbon>`,
  },
  {
    key: "context",
    label: "Cell Right-Click Menu",
    only: "2010",
    body: `  <contextMenus>
    <contextMenu idMso="ContextMenuCell">
      <button id="ctxTool" label="My Tool" imageMso="HappyFace" insertBeforeMso="Cut" onAction="CellTool_Click" />
      <menuSeparator id="ctxSeparator" insertBeforeMso="Cut" />
    </contextMenu>
  </contextMenus>`,
  },
  {
    key: "backstage",
    label: "Backstage (File Tab)",
    only: "2010",
    body: `  <backstage>
    <button id="bsAbout" label="About My Add-in" imageMso="Info" onAction="About_Click" isDefinitive="true" />
    <tab id="bsTab" label="My Add-in" title="My Add-in">
      <firstColumn>
        <group id="bsGroup" label="Settings" helperText="Choose how it behaves.">
          <topItems>
            <checkBox id="bsOption" label="Start with Excel" onAction="StartOption_Click" getPressed="StartOption_GetPressed" />
            <button id="bsReset" label="Reset" onAction="Reset_Click" />
          </topItems>
        </group>
      </firstColumn>
    </tab>
  </backstage>`,
  },
];

/** The whole part for a sample, in the namespace of the part it goes in. */
export function sampleText(sample: RibbonSample, kind: PartKind): string {
  return wrap(kind, sample.body, sample.key !== "repurpose");
}

/** What a new part starts with. */
export function starterText(kind: PartKind): string {
  return sampleText(SAMPLES[0]!, kind);
}

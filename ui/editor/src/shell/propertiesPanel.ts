import {
  closeColourPicker,
  colourPickerState,
  onColourPickerClosed,
  openColourPicker,
} from "../colourpicker.js";
import { dismissPopups, registerPopupDisposer, showContextMenu } from "../contextmenu.js";
import { isImeComposing, uiT } from "../i18n.js";
import { registerModalBeforeOpen } from "../modal.js";
import { positionAnchoredPopup } from "../popupPosition.js";
import type { ShellProperty } from "../shellTypes.js";
import { sf, sfSlot } from "../sf.js";

const PROPERTY_KIND_KEYS: Readonly<Record<string, string>> = {
  Module: "ui.vbide.props.kind.module",
  "Class Module": "ui.vbide.props.kind.classModule",
  UserForm: "ui.vbide.props.kind.userform",
  "ActiveX Designer": "ui.vbide.props.kind.activeXDesigner",
  Component: "ui.vbide.props.kind.component",
  Document: "ui.vbide.props.kind.document",
  Worksheet: "ui.vbide.props.kind.worksheet",
  Workbook: "ui.vbide.props.kind.workbook",
  Chart: "ui.vbide.props.kind.chart",
};

function localizePropertyKind(kind: string): string {
  const key = PROPERTY_KIND_KEYS[kind];
  return key ? uiT(key) : kind;
}

export interface PropertiesPanelHandlers {
  editProperty(component: string, name: string, value: string): void;
  pickPicture(component: string, name: string): void;
  focusEditor?: () => void;
}

export class PropertiesPanel {
  readonly listElement: HTMLElement;
  readonly objectElement: HTMLElement;
  readonly filterElement: HTMLInputElement;

  private readonly handlers: PropertiesPanelHandlers;
  private filterText = "";
  /** Closes each option list the pane is showing; emptied with the rows on every render. */
  private readonly optionListClosers: (() => void)[] = [];
  private component = "";
  private kind = "";
  private properties: ShellProperty[] = [];
  /** Serialized snapshot of the last rendered Properties panel so identical republishes skip DOM teardown. */
  private renderedKey = "";
  /** The component name last painted in the Properties panel, to preserve scrollTop across edits. */
  private paintedComponent = "";
  /** Bumped every time the HOST republishes the panel. See setProperties. */
  private round = 0;
  /** A republish that arrived while a colour picker, options list, or input was active. */
  private deferred = false;
  private lastCommitted: { component: string; name: string; value: string } | null = null;

  constructor(root: HTMLElement, handlers: PropertiesPanelHandlers) {
    this.handlers = handlers;

    const closeOptionLists = (): void => {
      for (const close of this.optionListClosers) {
        close();
      }
    };

    this.listElement = root.querySelector("#properties-list") as HTMLElement;
    this.listElement.addEventListener(
      "scroll",
      () => {
        closeColourPicker();
        closeOptionLists();
      },
      { passive: true },
    );
    this.listElement.addEventListener("focusout", (event) => {
      const next = event.relatedTarget;
      if (next instanceof HTMLInputElement && this.listElement.contains(next)) {
        return;
      }
      queueMicrotask(() => this.flushDeferred());
    });
    window.addEventListener("blur", closeOptionLists);
    window.addEventListener("resize", closeOptionLists);
    registerPopupDisposer("prop-options", closeOptionLists);
    registerModalBeforeOpen(closeOptionLists);

    // The republish a colour picker held back paints the moment the picker closes - by a
    // pick, an Escape, a click outside, or the scroll underneath - so the panel never shows
    // rows the host has since replaced.
    onColourPickerClosed(() => this.flushDeferred());
    this.objectElement = root.querySelector("#properties-object") as HTMLElement;
    this.filterElement = root.querySelector("#properties-filter") as HTMLInputElement;

    this.filterElement.addEventListener("input", () => {
      this.filterText = this.filterElement.value;
      this.render();
    });
    this.filterElement.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        if (this.filterElement.value.length > 0) {
          this.filterElement.value = "";
          this.filterText = "";
          this.render();
        } else {
          handlers.focusEditor?.();
        }
      } else if (event.key === "Enter" || event.key === "ArrowDown") {
        const first = this.listElement.querySelector<HTMLElement>(".prop-value");
        if (first) {
          event.preventDefault();
          first.focus();
        }
      }
    });

    this.listElement.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>(".prop-row");
      const propName = row?.dataset.property;
      if (!row || !propName) {
        return;
      }
      const prop = this.properties.find((one) => one.name === propName);
      if (!prop) {
        return;
      }
      event.preventDefault();
      showContextMenu(event.clientX, event.clientY, [
        {
          label: uiT("ui.vbide.props.copyValue"),
          run: () => {
            void navigator.clipboard?.writeText(prop.value).catch(() => {});
          },
        },
        {
          label: uiT("ui.vbide.props.copyNameValue"),
          run: () => {
            void navigator.clipboard?.writeText(`${prop.name} = ${prop.value}`).catch(() => {});
          },
        },
      ]);
    });
  }

  /** Replaces the properties panel with the selected component's properties. */
  setProperties(component: string, kind: string, properties: ShellProperty[]): void {
    this.component = component;
    this.kind = kind;
    this.properties = properties;

    // Counted so a caller can tell the HOST's answer from the page's own optimistic echo. The
    // controls set the row as they post the edit, the way every responsive control does, so the
    // value being what was asked for proves only that it was asked for. This number changes when
    // the host republishes, which it does whether it applied the edit or refused it.
    this.round += 1;

    // A republish landing while the developer is INSIDE the colour picker waits: rebuilding
    // the rows closes the picker, and the host republishes on every analysis pass, so a
    // picker being browsed vanished under the hand whenever one landed mid-choice (the
    // v0.7.0 gate caught it between "the picker is open" and the pick, 2026-08-19). The
    // freshest answer paints the moment the picker closes, by any of its ways out.
    if (colourPickerState() !== null) {
      this.deferred = true;
      return;
    }

    const sameComponent = component !== "" && component === this.paintedComponent;
    const activeInput =
      document.activeElement instanceof HTMLInputElement &&
      this.listElement.contains(document.activeElement)
        ? document.activeElement
        : null;
    const optionsOpen = this.listElement.querySelector(".prop-options:not([hidden])") !== null;
    if (sameComponent && (activeInput || optionsOpen)) {
      this.deferred = true;
      this.syncInPlace(activeInput);
      return;
    }

    const nextKey = JSON.stringify([component, kind, properties]);
    if (nextKey === this.renderedKey) {
      return;
    }

    this.deferred = false;
    this.renderedKey = nextKey;
    this.render();
  }

  focusFirstInput(): void {
    this.listElement.querySelector<HTMLInputElement>("input")?.focus();
  }

  refreshLocalization(): void {
    this.renderedKey = "";
    this.render();
  }

  /**
   * The properties panel as it stands, for the snapshot: the component it is showing, its kind,
   * and every row with the value the grid is displaying.
   *
   * Read from the rows the render draws from, not from the DOM, so it says what the panel means
   * rather than what a selector happened to find.
   */
  propertiesShown(): { component: string; kind: string; round: number; rows: ShellProperty[] } {
    return {
      component: this.component,
      kind: this.kind,
      round: this.round,
      rows: this.properties.map((row) => ({ ...row })),
    };
  }

  /**
   * Edits a property THROUGH THE PANEL, which is the only path a developer has to the object
   * model's own property setter.
   *
   * The controls call `handlers.editProperty` on change; so does this, after updating the row the
   * control would have updated. Answers false for a property this component does not have or one
   * the grid draws as read-only, because both are states a person cannot produce - there is no
   * control to touch.
   */
  editPropertyByName(name: string, value: string): boolean {
    const row = this.properties.find((one) => one.name.toLowerCase() === name.toLowerCase());
    if (!row || !row.writable) {
      return false;
    }

    row.value = value;
    this.renderedKey = "";
    this.handlers.editProperty(this.component, row.name, value);
    this.render();
    return true;
  }

  private flushDeferred(): void {
    if (!this.deferred || colourPickerState() !== null) {
      return;
    }
    if (
      (document.activeElement instanceof HTMLInputElement &&
        this.listElement.contains(document.activeElement)) ||
      this.listElement.querySelector(".prop-options:not([hidden])") !== null
    ) {
      return;
    }
    this.deferred = false;
    this.renderedKey = JSON.stringify([this.component, this.kind, this.properties]);
    this.render();
  }

  /** Updates non-focused property rows in place so a host echo never destroys the next focused input. */
  private syncInPlace(activeInput: HTMLInputElement | null): void {
    const byName = new Map<string, ShellProperty>();
    for (const prop of this.properties) {
      byName.set(prop.name, prop);
    }
    for (const row of this.listElement.querySelectorAll<HTMLElement>(".prop-row[data-property]")) {
      const propName = row.dataset.property;
      if (!propName) {
        continue;
      }
      const latest = byName.get(propName);
      if (!latest) {
        continue;
      }
      const swatch = row.querySelector<HTMLElement>(".prop-swatch");
      if (swatch && latest.swatch) {
        swatch.style.background = latest.swatch;
      }

      const input = row.querySelector<HTMLInputElement>("input.prop-value");
      if (input) {
        if (input === activeInput) {
          // Only revert the focused input if the user has not typed past what was just committed.
          if (
            this.lastCommitted &&
            this.lastCommitted.component === this.component &&
            this.lastCommitted.name === propName &&
            input.value === this.lastCommitted.value &&
            latest.value !== input.value
          ) {
            input.value = latest.value;
            input.dataset.committedValue = latest.value;
            this.lastCommitted = null;
          }
          continue;
        }
        input.dataset.committedValue = latest.value;
        if (input.value !== latest.value) {
          input.value = latest.value;
        }
      } else {
        const readonly = row.querySelector<HTMLElement>(".prop-value.readonly");
        if (readonly && readonly.textContent !== latest.value) {
          readonly.textContent = latest.value;
          readonly.title = latest.value;
        }
      }
    }
  }

  private render(): void {
    // Preserve scroll position when republishing the same component (for example after editing a
    // property near the bottom of a 40+ row control), and reset to top when switching objects.
    const sameComponent = this.component !== "" && this.component === this.paintedComponent;
    const scrollTop = sameComponent ? this.listElement.scrollTop : 0;
    this.paintedComponent = this.component;

    // A picker belongs to a row that is about to be replaced; the host republishes on every
    // edit, so leaving one open would leave it anchored to an element nothing owns. A DEFERRED
    // republish never reaches here with one open - setProperties holds it - so this close only
    // fires for direct renders, where the selection itself moved.
    closeColourPicker();
    for (const close of this.optionListClosers) {
      close();
    }
    this.optionListClosers.length = 0;

    // The object header, naming the selection and its class the way the editor's own window does.
    // With nothing selected it says so: the header cannot be hidden, because the docks own that
    // flag on it, and a bare rule under a blank line is a panel that looks broken rather than idle.
    this.objectElement.replaceChildren();
    const objectName = document.createElement("span");
    objectName.className = this.component ? "prop-object-name" : "prop-object-none";
    objectName.dataset.sf = this.component
      ? sfSlot("xl-prop-header", "@name")
      : sfSlot("xl-prop-header", "@none");
    objectName.textContent = this.component || uiT("ui.vbide.properties.nothingSelected");
    const objectKind = document.createElement("span");
    objectKind.className = "prop-object-kind";
    objectKind.dataset.sf = sfSlot("xl-prop-header", "@kind");
    objectKind.textContent = localizePropertyKind(this.kind);
    this.objectElement.append(objectName, objectKind);

    const needle = this.filterText.trim().toLowerCase();
    const shownProperties =
      needle.length > 0
        ? this.properties.filter(
            (p) => p.name.toLowerCase().includes(needle) || p.value.toLowerCase().includes(needle),
          )
        : this.properties;

    if (shownProperties.length === 0) {
      const empty = document.createElement("div");
      empty.className = "prop-empty";
      empty.textContent =
        needle.length > 0
          ? uiT("ui.vbide.properties.emptyNoMatch", { query: this.filterText.trim() })
          : this.component
            ? uiT("ui.vbide.properties.emptyNone")
            : uiT("ui.vbide.properties.emptyIdle");
      this.listElement.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    for (const property of shownProperties) {
      const row = document.createElement("div");
      row.className = "prop-row";
      row.dataset.sf = sf("xl-prop-row");
      row.setAttribute("role", "listitem");
      // Named on the element, so a probe aims at the row a developer would click rather than
      // counting children.
      row.dataset.property = property.name;

      const name = document.createElement("span");
      name.className = "prop-name";
      name.dataset.sf = sfSlot("xl-prop-row", "@name");
      name.textContent = property.name;
      name.title = property.name;

      row.appendChild(name);

      // A PICTURE has no value to type. The row says what it holds in the designer's own words,
      // shows it where there are pixels to show, and offers the two gestures a picture has.
      if (property.picture) {
        row.appendChild(this.pictureCell(property));
        fragment.appendChild(row);
        continue;
      }

      if (property.writable) {
        const input = document.createElement("input");
        input.className = "prop-value";
        input.type = "text";
        input.value = property.value;
        input.spellcheck = false;
        input.setAttribute(
          "aria-label",
          uiT("ui.vbide.shell.propertyOfComponent", {
            property: property.name,
            component: this.component,
          }),
        );

        // A property whose type library NAMED its values, or a colour, gets a control beside
        // the field rather than instead of it: the field stays typeable either way (the owner,
        // 2026-08-15: "the user should be able to type into a type if it's selected").
        // ONE dropdown in this pane, not two (the owner, 2026-08-16: "the drop down styles are
        // different, can u unify them"). A boolean's two values are just the shortest list a
        // type library ever names, so they go through the same combobox as an enum's fifteen -
        // same caret, same popup, same keys - and gain typing on the way, which a `<select>`
        // could never offer and which the enum rows already had.
        const options = property.options ?? (property.boolean ? ["True", "False"] : []);
        if (options.length > 0) {
          name.addEventListener("dblclick", () => {
            const current = input.value.trim().toLowerCase();
            const idx = options.findIndex((opt) => opt.toLowerCase() === current);
            const next = options[(idx + 1) % options.length] ?? options[0];
            if (next !== undefined) {
              input.value = next;
              this.commitProperty(property, input);
            }
          });
        }
        if (options.length > 0 || property.swatch) {
          const cell = document.createElement("div");
          cell.className = "prop-cell";
          cell.appendChild(input);

          let optionsList: HTMLElement | null = null;
          if (options.length > 0) {
            optionsList = this.attachOptions(cell, input, property, options);
          } else if (property.swatch) {
            this.attachColour(cell, input, property);
          }

          // The field stays typeable beside its list or its picker, and what is typed has to go
          // somewhere: these rows had no Enter, no Escape and no commit on leaving, so a typed
          // False or &H00FF0000& sat in the field until the next republish took it away. After
          // the control's own handler, which prevents the default of every key it used.
          input.addEventListener("keydown", (event) => {
            if (isImeComposing(event) || event.defaultPrevented) {
              return;
            }
            if (event.key === "Enter") {
              event.preventDefault();
              this.commitProperty(property, input);
            } else if (event.key === "Escape") {
              event.preventDefault();
              input.value = input.dataset.committedValue ?? property.value;
              input.blur();
            }
          });
          input.addEventListener("blur", (event) => {
            if (
              optionsList &&
              event.relatedTarget instanceof Node &&
              optionsList.contains(event.relatedTarget)
            ) {
              return;
            }
            this.commitProperty(property, input);
          });

          row.appendChild(cell);
          fragment.appendChild(row);
          continue;
        }

        // Committed when the developer is done, not per keystroke: Enter commits and stays,
        // leaving commits, Escape puts the truth back.
        input.addEventListener("keydown", (event) => {
          if (isImeComposing(event)) {
            return;
          }
          if (event.key === "Enter") {
            event.preventDefault();
            this.commitProperty(property, input);
          } else if (event.key === "Escape") {
            event.preventDefault();
            input.value = input.dataset.committedValue ?? property.value;
            input.blur();
          }
        });
        input.addEventListener("blur", () => this.commitProperty(property, input));

        row.appendChild(input);
      } else {
        const value = document.createElement("span");
        value.className = "prop-value readonly";
        value.textContent = property.value;
        value.title = property.value;
        row.appendChild(value);
      }

      fragment.appendChild(row);
    }

    this.listElement.replaceChildren(fragment);
    this.listElement.scrollTop = scrollTop;
  }

  /**
   * An editable combobox: the field the developer types in, and a caret that shows EVERY value
   * the type library named.
   *
   * The first landing used a `<datalist>`, which looks like this from the outside and is not:
   * it filters its list by what the field already holds, so a row showing `fmScrollBarsBoth`
   * offered exactly one choice - itself - and the caret only appeared on hover (the owner, both
   * within a minute). This popup lists everything, filters only while the developer is actually
   * typing something new, and its caret is always there, because a control that hides its
   * affordance until you find it is a control you have to know about already.
   */
  private attachOptions(
    cell: HTMLElement,
    input: HTMLInputElement,
    property: ShellProperty,
    options: string[],
  ): HTMLElement {
    const caret = document.createElement("button");
    caret.type = "button";
    caret.className = "prop-caret";
    caret.tabIndex = -1;
    caret.title = uiT("ui.vbide.shell.choosePropertyValue", { property: property.name });
    caret.setAttribute("aria-label", caret.title);
    caret.innerHTML =
      '<svg viewBox="0 0 10 10" width="10" height="10" aria-hidden="true">' +
      '<path d="M2 4l3 3 3-3" fill="none" stroke="currentColor" stroke-width="1.2" ' +
      'stroke-linecap="round" stroke-linejoin="round"/></svg>';

    const list = document.createElement("div");
    list.className = "prop-options";
    list.dataset.sf = sf("xl-prop-options");
    list.setAttribute("role", "listbox");
    list.tabIndex = -1;
    list.hidden = true;

    input.setAttribute("role", "combobox");
    input.setAttribute("aria-expanded", "false");
    input.autocomplete = "off";

    let active = -1;
    const shown = (): HTMLElement[] => [...list.querySelectorAll<HTMLElement>(".prop-option")];

    const paint = (filter: string): void => {
      list.replaceChildren();
      const needle = filter.trim().toLowerCase();
      // Everything, unless the developer is typing something the list can narrow to. A filter
      // that matches nothing shows the whole list rather than an empty box: they may be typing
      // a number, which is allowed and is in no list.
      const matching =
        needle.length === 0
          ? options
          : options.filter((option) => option.toLowerCase().includes(needle));
      for (const option of matching.length > 0 ? matching : options) {
        const choice = document.createElement("div");
        choice.className = "prop-option";
        choice.setAttribute("role", "option");
        choice.textContent = option;
        choice.setAttribute("aria-selected", String(option === input.value));
        if (option === input.value) {
          choice.classList.add("current");
        }

        choice.addEventListener("pointerdown", (event) => {
          if (event.button !== 0) {
            return;
          }
          // Before the field's blur, or the commit races the click.
          event.preventDefault();
          input.value = option;
          close();
          this.commitProperty(property, input);
        });
        list.appendChild(choice);
      }
    };

    const place = (): void => {
      const box = input.getBoundingClientRect();
      list.style.minWidth = `${box.width}px`;
      const width = Math.max(list.offsetWidth, box.width);
      const height = list.offsetHeight;
      const pos = positionAnchoredPopup(
        box,
        { width, height },
        { width: window.innerWidth, height: window.innerHeight },
        { align: "start", rtl: document.documentElement.dir === "rtl", gap: 2, margin: 4 },
      );
      list.style.left = `${pos.left}px`;
      list.style.top = `${pos.top}px`;
      if (pos.maxHeight !== undefined) {
        list.style.maxHeight = `${pos.maxHeight}px`;
      }
    };

    let removeOutsidePointerDown: (() => void) | null = null;

    const close = (): void => {
      removeOutsidePointerDown?.();
      list.hidden = true;
      input.setAttribute("aria-expanded", "false");
      active = -1;
    };

    const open = (filter = ""): void => {
      dismissPopups("prop-options");
      for (const closeOther of this.optionListClosers) {
        if (closeOther !== close) {
          closeOther();
        }
      }
      paint(filter);
      list.hidden = false;
      input.setAttribute("aria-expanded", "true");
      place();
      active = shown().findIndex((one) => one.classList.contains("current"));
      highlight();
      if (!removeOutsidePointerDown) {
        const onDocPointerDown = (event: PointerEvent): void => {
          const target = event.target;
          if (
            target instanceof Node &&
            (list.contains(target) || caret.contains(target) || target === input)
          ) {
            return;
          }
          close();
          this.flushDeferred();
        };
        const onDismiss = (): void => {
          close();
          this.flushDeferred();
        };
        document.addEventListener("pointerdown", onDocPointerDown, true);
        window.addEventListener("resize", onDismiss);
        window.addEventListener("blur", onDismiss);
        this.listElement.addEventListener("scroll", onDismiss, { passive: true });
        removeOutsidePointerDown = () => {
          document.removeEventListener("pointerdown", onDocPointerDown, true);
          window.removeEventListener("resize", onDismiss);
          window.removeEventListener("blur", onDismiss);
          this.listElement.removeEventListener("scroll", onDismiss);
          removeOutsidePointerDown = null;
        };
      }
    };

    const highlight = (): void => {
      const items = shown();
      items.forEach((item, at) => item.classList.toggle("active", at === active));
      items[active]?.scrollIntoView({ block: "nearest" });
    };

    const step = (by: number): void => {
      const items = shown();
      if (items.length === 0) {
        return;
      }

      active =
        active < 0 ? (by > 0 ? 0 : items.length - 1) : (active + by + items.length) % items.length;
      highlight();
    };

    caret.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) {
        return;
      }
      event.preventDefault();
      if (list.hidden) {
        input.focus();
        open();
      } else {
        close();
      }
    });

    input.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault();
        if (list.hidden) {
          open();
        } else {
          step(event.key === "ArrowDown" ? 1 : -1);
        }

        return;
      }

      if (event.key === "Enter" && !list.hidden && active >= 0) {
        event.preventDefault();
        const picked = shown()[active]?.textContent ?? input.value;
        input.value = picked;
        close();
        this.commitProperty(property, input);
        return;
      }

      if (event.key === "Escape" && !list.hidden) {
        // The list closes first; a second Escape puts the value back, which is the field's
        // own behaviour and worth reaching without losing the list's.
        event.preventDefault();
        event.stopPropagation();
        close();
      }
    });

    input.addEventListener("input", () => {
      if (!list.hidden) {
        paint(input.value);
        place();
        active = -1;
      }
    });
    input.addEventListener("blur", (event) => {
      if (event.relatedTarget instanceof Node && list.contains(event.relatedTarget)) {
        return;
      }
      close();
    });
    list.addEventListener("blur", (event) => {
      if (list.hidden) {
        return;
      }
      if (
        event.relatedTarget === input ||
        (event.relatedTarget instanceof Node && list.contains(event.relatedTarget))
      ) {
        return;
      }
      close();
      this.commitProperty(property, input);
    });
    // The list is fixed to the viewport, so anything that moves the panel moves it out from
    // under the field: closing is honest and costs the developer one click. Through the pane's
    // one scroll listener: a listener a row, added on every republish to a list that outlives
    // them all, kept every row ever drawn alive and ran them all on each scroll.
    this.optionListClosers.push(close);

    cell.append(caret, list);
    return list;
  }

  /**
   * A picture row: what it holds, a thumbnail of it, and the two gestures a picture has.
   *
   * There is no text box, unlike every other row in this panel, and that is the point rather
   * than an omission: a picture has no spelling. MSForms stores the pixels in the form's .frx
   * and does not remember the file they came from, so a field showing a path would show a path
   * that is not true a moment later. Browse asks the HOST for the file - a page cannot produce
   * a path - and Clear takes the picture off, which is the empty write.
   */
  private pictureCell(property: ShellProperty): HTMLElement {
    const cell = document.createElement("div");
    cell.className = "prop-cell prop-picture";

    const thumb = document.createElement("span");
    thumb.className = "prop-thumb";
    if (property.preview) {
      // Through a custom property rather than `background-image`, because the class layers the
      // picture over a transparency chequerboard and an inline background-image would replace
      // the whole stack rather than the top of it.
      thumb.style.setProperty("--prop-thumb-picture", `url("${property.preview}")`);
      thumb.classList.add("has-picture");
    }

    const pictureLabelKeyMap: Readonly<Record<string, string>> = {
      "(none)": "ui.vbide.props.picture.none",
      "(bitmap)": "ui.vbide.props.picture.bitmap",
      "(metafile)": "ui.vbide.props.picture.metafile",
      "(icon)": "ui.vbide.props.picture.icon",
    };
    const picKey = pictureLabelKeyMap[property.value.toLowerCase()];
    const displayValue = picKey ? uiT(picKey) : property.value;

    const held = document.createElement("span");
    held.className = "prop-value readonly";
    held.textContent = displayValue;
    held.title = property.preview ? `${property.name}: ${displayValue}` : displayValue;

    const browse = document.createElement("button");
    browse.type = "button";
    browse.className = "prop-browse";
    browse.textContent = "...";
    browse.title = uiT("ui.vbide.shell.choosePropertyPicture", { property: property.name });
    browse.setAttribute("aria-label", browse.title);
    browse.addEventListener("click", () => {
      this.handlers.pickPicture(this.component, property.name);
    });

    cell.append(thumb, held, browse);

    // Clear only where there is something to clear, because a button that does nothing is a
    // button a developer has to try to find out about.
    if (property.value !== "(None)") {
      const clear = document.createElement("button");
      clear.type = "button";
      clear.className = "prop-browse";
      clear.innerHTML =
        '<svg viewBox="0 0 10 10" width="9" height="9" aria-hidden="true">' +
        '<path d="M2 2l6 6M8 2l-6 6" fill="none" stroke="currentColor" stroke-width="1.4" ' +
        'stroke-linecap="round"/></svg>';
      clear.title = uiT("ui.vbide.shell.removePropertyPicture", { property: property.name });
      clear.setAttribute("aria-label", clear.title);
      clear.addEventListener("click", () => {
        this.handlers.editProperty(this.component, property.name, "");
      });
      cell.appendChild(clear);
    }

    return cell;
  }

  /**
   * A colour row: the swatch paints what the value MEANS - system colours resolved by the host,
   * because only it knows what the machine calls a button face today - and opens xlide's own
   * picker rather than the platform's (colourpicker.ts says why). The field beside it stays
   * typeable and takes every spelling the picker can produce, plus the two the VBE speaks.
   */
  private attachColour(cell: HTMLElement, input: HTMLInputElement, property: ShellProperty): void {
    const swatch = document.createElement("button");
    swatch.type = "button";
    swatch.className = "prop-swatch";
    swatch.style.background = property.swatch ?? "var(--sf-color-scrim)";
    swatch.tabIndex = -1;
    swatch.title = uiT("ui.vbide.shell.pickPropertyColor", { property: property.name });
    swatch.setAttribute("aria-label", swatch.title);

    const pick = (focusFirst: boolean): void => {
      openColourPicker({
        anchor: swatch,
        property: property.name,
        value: input.value,
        focusFirst,
        onPick: (spelling) => {
          input.value = spelling;
          this.commitProperty(property, input);
        },
      });
    };

    swatch.addEventListener("pointerdown", (event) => {
      // Before the field's blur, which would otherwise commit an unchanged value and close the
      // picker in the same gesture that opened it.
      event.preventDefault();
      pick(false);
    });

    // ArrowDown from the field opens it, exactly as it opens the list on an enum row: the swatch
    // is a mouse target, and a colour row that can only be picked with a pointer is a row half
    // the keyboard cannot reach. Typing a value into the field still works and always did.
    input.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "ArrowDown") {
        event.preventDefault();
        pick(true);
      }
    });

    cell.appendChild(swatch);
  }

  private commitProperty(property: ShellProperty, input: HTMLInputElement): void {
    const committed = input.dataset.committedValue ?? property.value;
    if (input.value === committed) {
      return;
    }

    // Remembered as sent, so blurring after Enter does not send the same edit twice. Clear
    // renderedKey so when the host refuses or normalizes the edit back to its previous value,
    // the next setProperties echo still repaints the real value instead of skipping DOM updates.
    property.value = input.value;
    input.dataset.committedValue = input.value;
    if (/^#[0-9a-f]{6}$/i.test(input.value.trim())) {
      const swatch = input.parentElement?.querySelector<HTMLElement>(".prop-swatch");
      if (swatch) {
        swatch.style.background = input.value.trim();
      }
    }
    this.lastCommitted = {
      component: this.component,
      name: property.name,
      value: input.value,
    };
    this.renderedKey = "";
    this.handlers.editProperty(this.component, property.name, input.value);
  }
}

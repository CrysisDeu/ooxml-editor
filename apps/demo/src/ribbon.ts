/**
 * The shell shared by the three formats (index.html): ribbon tabs, icons, colour bars, the
 * title bar's app letter, the sticky chrome height. Viewer code: it imports nothing that edits,
 * so view-only mode shows the same shell with the editing groups left out.
 *
 * Icons are Fluent UI System Icons (@fluentui/svg-icons 1.1.348, MIT, Microsoft), the set the
 * Microsoft 365 web apps use; build.mjs inlines the ones named in src/icons.json.
 */
import ICONS from "virtual:fluent-icons";

export type Format = "none" | "pptx" | "docx" | "xlsx";

/** The title bar's file-type badge: an outline icon and the format's letters. */
const BADGE: Record<Format, [string, string]> = { none: ["document", "OOXML"], pptx: ["slide_text", "PPTX"], docx: ["document_text", "DOCX"], xlsx: ["table", "XLSX"] };
const $ = (id: string) => document.getElementById(id)!;

let viewOnly = false;
let format: Format = "none";
let active = "home";

/** Draw the icon of every `[data-icon]` under `root` that has none yet, and turn titles into tooltips. */
export function paintIcons(root: ParentNode = document): void {
  tipify(root);
  for (const el of root.querySelectorAll<HTMLElement>("[data-icon]")) {
    if (el.querySelector(":scope > svg")) continue;
    const svg = ICONS[el.dataset.icon!];
    if (!svg) {
      console.warn(`no icon ${el.dataset.icon}`);
      continue;
    }
    el.insertAdjacentHTML("afterbegin", svg);
    const s = el.firstElementChild!;
    s.setAttribute("aria-hidden", "true");
    s.setAttribute("focusable", "false");
  }
  for (const input of root.querySelectorAll<HTMLInputElement>(".clr > input[type=color]")) {
    const bar = () => (input.parentElement as HTMLElement).style.setProperty("--c", input.value);
    if (input.dataset.bar) continue;
    input.dataset.bar = "1";
    bar();
    input.addEventListener("input", bar);
    input.addEventListener("change", bar);
  }
}

/*
 * Tooltips: an Office-style card (the command's name and shortcut in bold, then what it does) on
 * hover after a short delay, and on keyboard focus. The text is the element's `title`, written
 * "Name (Shortcut): what it does"; it moves to `data-tip` so the browser's own tooltip does not
 * show as well, and becomes the accessible name of an icon-only control that has none.
 */
const tip = document.createElement("div");
tip.id = "tip";
tip.setAttribute("role", "tooltip");
tip.hidden = true;
let tipTimer = 0;
let tipFor: HTMLElement | null = null;

function tipify(root: ParentNode): void {
  for (const el of root.querySelectorAll<HTMLElement>("#chrome [title], #statusbar [title]")) {
    el.dataset.tip = el.title;
    el.removeAttribute("title");
    const name = el.dataset.tip.replace(/:.*$/s, "").replace(/\s*\(.*\)$/, "");
    const ctl = el.matches("button, input, select") ? el : el.querySelector<HTMLElement>("select, input");
    if (ctl && !ctl.getAttribute("aria-label") && !(ctl === el && el.textContent?.trim())) ctl.setAttribute("aria-label", name);
  }
}

function showTip(el: HTMLElement): void {
  const text = el.dataset.tip;
  if (!text) return;
  const i = text.indexOf(": ");
  const head = i < 0 ? text : text.slice(0, i);
  const body = i < 0 ? "" : text.slice(i + 2);
  const b = document.createElement("b");
  b.textContent = head;
  tip.replaceChildren(b);
  if (body) tip.append(Object.assign(document.createElement("div"), { textContent: body[0]!.toUpperCase() + body.slice(1) }));
  tip.hidden = false;
  const r = el.getBoundingClientRect();
  const w = tip.offsetWidth;
  tip.style.left = `${Math.max(4, Math.min(r.left, innerWidth - w - 4))}px`;
  tip.style.top = `${r.bottom + 6}px`;
  tipFor = el;
}

function hideTip(): void {
  clearTimeout(tipTimer);
  tip.hidden = true;
  tipFor = null;
}

function initTips(): void {
  document.body.append(tip);
  const target = (e: Event) => (e.target as HTMLElement).closest?.<HTMLElement>("[data-tip]") ?? null;
  document.addEventListener("pointerover", (e) => {
    const el = target(e);
    if (el === tipFor) return;
    hideTip();
    if (el) tipTimer = window.setTimeout(() => showTip(el), 450);
  });
  document.addEventListener("focusin", (e) => {
    const el = target(e);
    hideTip();
    if (el && (e.target as HTMLElement).matches(":focus-visible")) showTip(el);
  });
  for (const ev of ["pointerdown", "focusout", "scroll", "keydown"]) document.addEventListener(ev, hideTip, true);
}

/*
 * Ribbon menus (Excel's Insert ▾, Delete ▾, Format ▾, Fill ▾, Find & Select ▾; Word's Find and Replace):
 * a button with aria-controls opens the `.menu` it names, under it. A command in a menu closes it; a
 * `.menu.panel` (one with boxes to type in) stays open until Escape or a click outside it.
 */
function openMenu(btn: HTMLElement, open: boolean): void {
  const m = document.getElementById(btn.getAttribute("aria-controls")!);
  if (!m) return;
  m.hidden = !open;
  btn.setAttribute("aria-expanded", String(open));
}
function closeMenus(except?: Element | null): void {
  for (const b of document.querySelectorAll<HTMLElement>("[aria-haspopup=menu][aria-expanded=true]")) if (b !== except) openMenu(b, false);
}
function initMenus(): void {
  document.addEventListener("click", (e) => {
    const t = e.target as HTMLElement;
    const opener = t.closest?.<HTMLElement>("[aria-haspopup=menu]");
    if (opener) {
      closeMenus(opener);
      openMenu(opener, opener.getAttribute("aria-expanded") !== "true");
      return;
    }
    const menu = t.closest?.(".menu");
    if (menu && !menu.classList.contains("panel") && t.closest("button")) setTimeout(() => closeMenus(), 0);
  });
  document.addEventListener("pointerdown", (e) => {
    const t = e.target as HTMLElement;
    if (!t.closest?.(".menu, [aria-haspopup=menu]")) closeMenus();
  }, true);
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape") return;
    const open = document.querySelector<HTMLElement>("[aria-haspopup=menu][aria-expanded=true]");
    if (!open) return;
    const panel = !!document.getElementById(open.getAttribute("aria-controls") ?? "")?.classList.contains("panel");
    closeMenus();
    // A box panel hands the focus back to the document, as Word's dialogs do; a command menu to its button.
    if (!(panel && focusDocument?.())) open.focus();
  });
}

const shows = (el: Element) => {
  const f = (el as HTMLElement).dataset.for;
  if (f && !f.split(/\s+/).includes(format)) return false;
  return !(viewOnly && el.classList.contains("edit-only"));
};

const tabs = () => [...document.querySelectorAll<HTMLButtonElement>("[role=tab]")];
const panelOf = (t: HTMLElement) => $(t.getAttribute("aria-controls")!);
/** A tab is offered when it is for this format and mode and its panel holds a group that is. */
const offered = (t: HTMLElement) => shows(t) && [...panelOf(t).querySelectorAll(":scope > .grp")].some(shows);

/** Show the tab `name` (Home, Insert, …). */
export function selectTab(name: string): void {
  active = name;
  for (const t of tabs()) {
    const on = t.dataset.ribbonTab === name;
    t.setAttribute("aria-selected", String(on));
    t.tabIndex = on ? 0 : -1;
    panelOf(t).hidden = !on || !offered(t);
  }
}

/** Switch the shell to a format: its colour, its tabs, its B / I / U buttons in its Font group. */
export function setFormat(f: Format): void {
  format = f;
  document.body.dataset.format = f;
  const [ic, text] = BADGE[f];
  $("badge-icon").innerHTML = ICONS[ic] ?? "";
  $("badge-text").textContent = text;
  $("badge").title = `${text} file`;
  const row = [...document.querySelectorAll<HTMLElement>("[data-fmt-row]")].find((r) => shows(r.closest(".grp")!));
  if (row) for (const id of ["bold", "italic", "underline", "fontcolor-btn"]) row.append($(id));
  const list = tabs().filter(offered);
  $("tabs").classList.toggle("none", list.length === 0);
  selectTab(list.some((t) => t.dataset.ribbonTab === active) ? active : (list[0]?.dataset.ribbonTab ?? "home"));
}

/** Review 13, finding 8: where the focus goes when Escape closes a box panel (Word's Find and Replace): the document. */
let focusDocument: (() => boolean) | null = null;
export function initShell(o: { viewOnly: boolean; focusDocument?: () => boolean }): void {
  viewOnly = o.viewOnly;
  focusDocument = o.focusDocument ?? null;
  initTips();
  initMenus();
  paintIcons();
  const list = $("tabs");
  list.addEventListener("pointerdown", (e) => {
    // A tab keeps the focus where it is: an open text box, the caret, the IME.
    if ((e.target as HTMLElement).closest("[role=tab]")) e.preventDefault();
  });
  list.addEventListener("click", (e) => {
    const t = (e.target as HTMLElement).closest<HTMLElement>("[role=tab]");
    if (t) selectTab(t.dataset.ribbonTab!);
  });
  list.addEventListener("keydown", (e) => {
    if (e.key !== "ArrowLeft" && e.key !== "ArrowRight" && e.key !== "Home" && e.key !== "End") return;
    const shown = tabs().filter(offered);
    const i = shown.findIndex((t) => t.dataset.ribbonTab === active);
    const j = e.key === "Home" ? 0 : e.key === "End" ? shown.length - 1 : (i + (e.key === "ArrowRight" ? 1 : -1) + shown.length) % shown.length;
    const t = shown[j];
    if (!t) return;
    e.preventDefault();
    selectTab(t.dataset.ribbonTab!);
    t.focus();
  });
  // Which buttons keep the focus in the document is each format's own rule (main.ts, docx-tools.ts),
  // as before the ribbon: an XLSX cell input commits when a button takes the focus.
  // The heights of the sticky chrome and the status bar, for the PPTX panes, the DOCX pane and the XLSX grid.
  const chrome = $("chrome");
  const bar = $("statusbar");
  const sizes = new ResizeObserver(() => {
    document.documentElement.style.setProperty("--chrome-h", `${chrome.offsetHeight}px`);
    document.documentElement.style.setProperty("--status-h", `${bar.offsetHeight}px`);
  });
  sizes.observe(chrome);
  sizes.observe(bar);
  setFormat("none");
}

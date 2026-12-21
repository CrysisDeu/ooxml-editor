import { mountOffice } from "./embed.js";
const $ = id => document.getElementById(id);
const examples = {
  pptx: ["pptx-text", "slides.pptx", "Editing text in PowerPoint"],
  docx: ["docx-styles", "article.docx", "Editing Word paragraph styles"],
  xlsx: ["xlsx-formula", "chart.xlsx", "Editing an Excel formula"],
};
const buttons = document.querySelectorAll("[data-key]");
for (const button of buttons) button.onclick = () => {
  const [shot, file, alt] = examples[button.dataset.key];
  for (const b of buttons) b.setAttribute("aria-pressed", String(b === button));
  $("shot").src = "./" + shot + ".png";
  $("shot").alt = alt;
  for (const mode of ["view", "edit"]) $(mode).href = "./viewer/index.html?mode=" + mode + "&file=samples/" + file;
};
const dialog = document.querySelector("dialog");
let preview;
function open(file, onSave) {
  if (!file || dialog.open) return;
  if (!/\.(pptx|xlsx|docx)$/i.test(file.name)) {
    $("message").textContent = "Choose a .docx, .xlsx or .pptx file.";
    return;
  }
  $("message").textContent = "";
  $("filename").textContent = file.name;
  $("saved").textContent = "";
  preview = mountOffice($("preview"), { assets: "./viewer/", file, mode: "edit", onSave });
  dialog.showModal();
}
$("local").onchange = e => { open(e.target.files[0]); e.target.value = ""; };
document.addEventListener("dragover", e => e.preventDefault());
document.addEventListener("drop", e => { e.preventDefault(); open(e.dataTransfer.files[0]); });
$("close").onclick = () => dialog.close();
dialog.onclose = () => preview?.destroy();

// A drive with stable document IDs and per-tab storage. A real host supplies
// its own authenticated read and conditional write operations in their place.
const documents = new Map();
for (const row of document.querySelectorAll("[data-drive]")) {
  const id = row.dataset.drive;
  const name = examples[id][1];
  let version = 0;
  row.onclick = async () => {
    row.disabled = true;
    try {
      if (!documents.has(id)) {
        const response = await fetch("./viewer/samples/" + name);
        if (!response.ok) throw new Error("Failed to open sample");
        documents.set(id, await response.blob());
      }
      open(new File([documents.get(id)], name), bytes => {
        documents.set(id, new Blob([bytes]));
        row.querySelector("small").textContent = "Version " + (++version + 1) + " →";
        $("saved").textContent = "Saved in this tab";
      });
    } catch {
      row.querySelector("small").textContent = "Retry →";
    } finally {
      row.disabled = false;
    }
  };
}

let snippet = "react";
const tabs = document.querySelectorAll("[data-code]");
for (const tab of tabs) tab.onclick = () => {
  snippet = tab.dataset.code;
  for (const t of tabs) {
    const selected = t === tab;
    t.setAttribute("aria-pressed", String(selected));
    $(t.dataset.code).hidden = !selected;
  }
};
for (const button of document.querySelectorAll("[data-copy]")) button.onclick = async () => {
  const code = $(button.dataset.copy === "snippet" ? snippet : "install");
  try {
    await navigator.clipboard.writeText(code.textContent);
    button.textContent = "Copied";
  } catch {
    const range = document.createRange();
    range.selectNodeContents(code);
    window.getSelection().removeAllRanges();
    window.getSelection().addRange(range);
    button.textContent = "Selected";
  }
  setTimeout(() => { button.textContent = "Copy"; }, 1800);
};

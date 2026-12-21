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
function open(file) {
  if (!file || dialog.open) return;
  if (!/\.(pptx|xlsx|docx)$/i.test(file.name)) {
    $("message").textContent = "Choose a .docx, .xlsx or .pptx file.";
    return;
  }
  $("message").textContent = "";
  $("filename").textContent = file.name;
  preview = mountOffice($("preview"), { assets: "./viewer/", file, mode: "edit" });
  dialog.showModal();
}
$("local").onchange = e => { open(e.target.files[0]); e.target.value = ""; };
document.addEventListener("dragover", e => e.preventDefault());
document.addEventListener("drop", e => { e.preventDefault(); open(e.dataTransfer.files[0]); });
$("close").onclick = () => dialog.close();
dialog.onclose = () => preview?.destroy();

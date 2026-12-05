import * as pdfjsLib from "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/pdf.min.mjs";

pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/pdf.worker.min.mjs";
const { PDFDocument } = window.PDFLib;
const input = document.querySelector("#pdfInput");
const dropzone = document.querySelector("#dropzone");
const status = document.querySelector("#fileStatus");
const pageDialog = document.querySelector("#pageDialog");
const pageList = document.querySelector("#pageList");
const suggestionDialog = document.querySelector("#suggestionDialog");
const installButton = document.querySelector("#installButton");
let files = [];
let orderedPages = [];
let installPrompt;

const readableSize = bytes => `${(bytes / 1024 / 1024).toFixed(2)} MB`;
const setFiles = selected => {
  files = [...selected].filter(file => file.type === "application/pdf" || file.name.toLowerCase().endsWith(".pdf"));
  status.textContent = files.length ? `${files.length} archivo${files.length > 1 ? "s" : ""} seleccionado${files.length > 1 ? "s" : ""} · ${files.map(file => readableSize(file.size)).join(" + ")}` : "Selecciona al menos un archivo PDF.";
};
input.addEventListener("change", event => setFiles(event.target.files));
["dragenter", "dragover"].forEach(type => dropzone.addEventListener(type, event => { event.preventDefault(); dropzone.classList.add("is-dragging"); }));
["dragleave", "drop"].forEach(type => dropzone.addEventListener(type, event => { event.preventDefault(); dropzone.classList.remove("is-dragging"); }));
dropzone.addEventListener("drop", event => setFiles(event.dataTransfer.files));

function download(blob, name) { const link = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: name }); link.click(); setTimeout(() => URL.revokeObjectURL(link.href), 3000); }
function requireFiles(minimum = 1) { if (files.length < minimum) { status.textContent = `Selecciona ${minimum === 1 ? "un archivo PDF" : "dos o más archivos PDF"} antes de continuar.`; return false; } return true; }
async function merge() { if (!requireFiles(2)) return; status.textContent = "Uniendo tus PDF…"; const output = await PDFDocument.create(); for (const file of files) { const source = await PDFDocument.load(await file.arrayBuffer()); const pages = await output.copyPages(source, source.getPageIndices()); pages.forEach(page => output.addPage(page)); } download(new Blob([await output.save()], { type: "application/pdf" }), "lincuna-pdf-unido.pdf"); status.textContent = "¡PDF unido y descargado!"; }
async function split() { if (!requireFiles()) return; status.textContent = "Creando páginas independientes…"; const source = await PDFDocument.load(await files[0].arrayBuffer()); for (const index of source.getPageIndices()) { const output = await PDFDocument.create(); const [page] = await output.copyPages(source, [index]); output.addPage(page); download(new Blob([await output.save()], { type: "application/pdf" }), `${files[0].name.replace(/\.pdf$/i, "")}-pagina-${index + 1}.pdf`); } status.textContent = `Se descargaron ${source.getPageCount()} páginas independientes.`; }
async function toWord() { if (!requireFiles()) return; status.textContent = "Extrayendo texto del PDF…"; const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise; const paragraphs = []; for (let number = 1; number <= pdf.numPages; number++) { const page = await pdf.getPage(number); const content = await page.getTextContent(); const text = content.items.map(item => item.str).join(" ").trim(); paragraphs.push(new window.docx.Paragraph({ children: [new window.docx.TextRun(text || " ")] })); } const doc = new window.docx.Document({ sections: [{ children: paragraphs }] }); download(await window.docx.Packer.toBlob(doc), `${files[0].name.replace(/\.pdf$/i, "")}.docx`); status.textContent = "Documento Word creado y descargado."; }
async function openOrder() { if (!requireFiles()) return; const source = await PDFDocument.load(await files[0].arrayBuffer()); orderedPages = source.getPageIndices(); pageList.innerHTML = ""; orderedPages.forEach((page, index) => { const chip = document.createElement("button"); chip.className = "page-chip"; chip.type = "button"; chip.textContent = `Página ${page + 1}`; chip.draggable = true; chip.dataset.index = index; pageList.append(chip); }); enableDragSort(); pageDialog.showModal(); }
function enableDragSort() { let dragged; pageList.querySelectorAll(".page-chip").forEach(chip => { chip.addEventListener("dragstart", () => { dragged = chip; chip.classList.add("dragging"); }); chip.addEventListener("dragend", () => chip.classList.remove("dragging")); chip.addEventListener("dragover", event => { event.preventDefault(); if (chip !== dragged) pageList.insertBefore(dragged, chip); }); }); }
document.querySelector("#downloadOrdered").addEventListener("click", async () => { const pageOrder = [...pageList.children].map(chip => orderedPages[Number(chip.dataset.index)]); const source = await PDFDocument.load(await files[0].arrayBuffer()); const output = await PDFDocument.create(); const pages = await output.copyPages(source, pageOrder); pages.forEach(page => output.addPage(page)); download(new Blob([await output.save()], { type: "application/pdf" }), `${files[0].name.replace(/\.pdf$/i, "")}-ordenado.pdf`); pageDialog.close(); status.textContent = "PDF ordenado y descargado."; });
document.querySelectorAll("[data-action]").forEach(button => button.addEventListener("click", () => ({ merge, split, word: toWord, order: openOrder })[button.dataset.action]().catch(error => { console.error(error); status.textContent = "No se pudo procesar el archivo. Verifica que sea un PDF válido."; })));
function openSuggestions() { suggestionDialog.showModal(); }
document.querySelector("#suggestionButton").addEventListener("click", openSuggestions); document.querySelector("#suggestionNav").addEventListener("click", openSuggestions);
document.querySelector("#suggestionForm").addEventListener("submit", event => { event.preventDefault(); const text = document.querySelector("#suggestionText").value.trim(); const suggestions = JSON.parse(localStorage.getItem("lincunaSuggestions") || "[]"); suggestions.push({ text, createdAt: new Date().toISOString() }); localStorage.setItem("lincunaSuggestions", JSON.stringify(suggestions)); document.querySelector("#suggestionFeedback").textContent = "Gracias. Tu sugerencia fue guardada en este dispositivo."; event.target.reset(); });

window.addEventListener("beforeinstallprompt", event => { event.preventDefault(); installPrompt = event; installButton.hidden = false; });
installButton.addEventListener("click", async () => { if (!installPrompt) return; installPrompt.prompt(); const result = await installPrompt.userChoice; if (result.outcome === "accepted") installButton.hidden = true; installPrompt = null; });
window.addEventListener("appinstalled", () => { installButton.hidden = true; status.textContent = "La aplicación se instaló correctamente en este equipo."; });
if ("serviceWorker" in navigator) window.addEventListener("load", () => navigator.serviceWorker.register("./sw.js"));

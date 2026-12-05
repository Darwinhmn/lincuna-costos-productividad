import * as pdfjsLib from "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/pdf.min.mjs";

pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/pdf.worker.min.mjs";
const { PDFDocument, StandardFonts, rgb } = window.PDFLib;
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
  if (files.length) openPdfWorkspace(files[0]).catch(error => { console.error(error); status.textContent = "No se pudo abrir el visor. Verifica que sea un PDF válido."; });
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

const editorWorkspace = document.querySelector("#pdfEditor");
const pdfPages = document.querySelector("#pdfPages");
const pageThumbnails = document.querySelector("#pageThumbnails");
const editorFileName = document.querySelector("#editorFileName");
const editorPageInfo = document.querySelector("#editorPageInfo");
const editorHint = document.querySelector("#editorHint");
const editPdfButton = document.querySelector("#editPdfButton");
const exportPdfButton = document.querySelector("#exportPdfButton");
let activePdfDocument;
let activePdfBytes;
let pdfAnnotations = [];
let pdfStrokes = [];
let editorTool = "select";
let editingEnabled = false;

function pageLayer(pageNumber) { return document.querySelector(`.annotation-layer[data-page="${pageNumber}"]`); }
function updateOverlay(pageNumber) {
  const layer = pageLayer(pageNumber);
  if (!layer) return;
  layer.querySelectorAll(".editor-note,.editor-strokes").forEach(element => element.remove());
  pdfAnnotations.filter(item => item.page === pageNumber).forEach(item => {
    const note = document.createElement("div");
    note.className = "editor-note";
    note.style.left = `${item.x}%`;
    note.style.top = `${item.y}%`;
    note.textContent = item.text;
    layer.append(note);
  });
  const pageStrokes = pdfStrokes.filter(item => item.page === pageNumber);
  if (pageStrokes.length) {
    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.setAttribute("class", "editor-strokes");
    svg.setAttribute("viewBox", "0 0 100 100");
    svg.setAttribute("preserveAspectRatio", "none");
    pageStrokes.forEach(stroke => {
      const path = document.createElementNS("http://www.w3.org/2000/svg", "polyline");
      path.setAttribute("points", stroke.points.map(point => `${point.x},${point.y}`).join(" "));
      svg.append(path);
    });
    layer.append(svg);
  }
}
function selectEditorTool(tool) {
  editorTool = tool;
  document.querySelectorAll("[data-editor-tool]").forEach(button => button.classList.toggle("active", button.dataset.editorTool === tool));
  document.querySelectorAll(".annotation-layer").forEach(layer => {
    layer.classList.toggle("edit-text", editingEnabled && tool === "text");
    layer.classList.toggle("edit-draw", editingEnabled && tool === "draw");
  });
  if (editingEnabled) editorHint.textContent = tool === "text" ? "Haz clic en una página para añadir texto." : tool === "draw" ? "Arrastra sobre una página para dibujar." : "Selecciona una herramienta de edición.";
}
function coordinates(event, layer) { const box = layer.getBoundingClientRect(); return { x: Math.max(0, Math.min(100, ((event.clientX - box.left) / box.width) * 100)), y: Math.max(0, Math.min(100, ((event.clientY - box.top) / box.height) * 100)) }; }
function attachEditorLayer(layer, pageNumber) {
  let activeStroke;
  layer.addEventListener("click", event => {
    if (!editingEnabled || editorTool !== "text" || event.detail === 0) return;
    const text = window.prompt("Texto para añadir al PDF:");
    if (!text?.trim()) return;
    const point = coordinates(event, layer);
    pdfAnnotations.push({ page: pageNumber, ...point, text: text.trim() });
    updateOverlay(pageNumber);
  });
  layer.addEventListener("pointerdown", event => {
    if (!editingEnabled || editorTool !== "draw") return;
    event.preventDefault();
    const point = coordinates(event, layer);
    activeStroke = { page: pageNumber, points: [point] };
    pdfStrokes.push(activeStroke);
    layer.setPointerCapture(event.pointerId);
    updateOverlay(pageNumber);
  });
  layer.addEventListener("pointermove", event => {
    if (!activeStroke) return;
    activeStroke.points.push(coordinates(event, layer));
    updateOverlay(pageNumber);
  });
  ["pointerup", "pointercancel"].forEach(type => layer.addEventListener(type, () => { activeStroke = null; }));
}
async function openPdfWorkspace(file) {
  status.textContent = "Abriendo visor de PDF…";
  activePdfBytes = await file.arrayBuffer();
  activePdfDocument = await pdfjsLib.getDocument({ data: activePdfBytes.slice(0) }).promise;
  pdfAnnotations = [];
  pdfStrokes = [];
  pdfPages.innerHTML = "";
  pageThumbnails.innerHTML = "";
  editorWorkspace.hidden = false;
  editorFileName.textContent = file.name;
  editorPageInfo.textContent = `Página 1 de ${activePdfDocument.numPages}`;
  editorHint.textContent = "Activa Editar PDF para añadir texto o trazos.";
  editingEnabled = false;
  editPdfButton.textContent = "Editar PDF";
  for (let pageNumber = 1; pageNumber <= activePdfDocument.numPages; pageNumber++) {
    const page = await activePdfDocument.getPage(pageNumber);
    const viewport = page.getViewport({ scale: 1.35 });
    const pageElement = document.createElement("article");
    pageElement.className = "pdf-page";
    pageElement.dataset.page = pageNumber;
    const canvas = document.createElement("canvas");
    canvas.width = viewport.width;
    canvas.height = viewport.height;
    pageElement.append(canvas);
    const layer = document.createElement("div");
    layer.className = "annotation-layer";
    layer.dataset.page = pageNumber;
    pageElement.append(layer);
    pdfPages.append(pageElement);
    await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
    attachEditorLayer(layer, pageNumber);
    const thumbnail = document.createElement("button");
    thumbnail.className = `thumbnail${pageNumber === 1 ? " active" : ""}`;
    thumbnail.type = "button";
    const thumbnailCanvas = document.createElement("canvas");
    const thumbnailViewport = page.getViewport({ scale: 0.18 });
    thumbnailCanvas.width = thumbnailViewport.width;
    thumbnailCanvas.height = thumbnailViewport.height;
    thumbnail.append(thumbnailCanvas, Object.assign(document.createElement("small"), { textContent: pageNumber }));
    pageThumbnails.append(thumbnail);
    page.render({ canvasContext: thumbnailCanvas.getContext("2d"), viewport: thumbnailViewport });
    thumbnail.addEventListener("click", () => { pageElement.scrollIntoView({ behavior: "smooth", block: "start" }); editorPageInfo.textContent = `Página ${pageNumber} de ${activePdfDocument.numPages}`; document.querySelectorAll(".thumbnail").forEach(item => item.classList.toggle("active", item === thumbnail)); });
  }
  selectEditorTool("select");
  status.textContent = "PDF listo para revisar, editar o exportar.";
  editorWorkspace.scrollIntoView({ behavior: "smooth", block: "start" });
}
document.querySelectorAll("[data-editor-tool]").forEach(button => button.addEventListener("click", () => { if (!editingEnabled) { editingEnabled = true; editPdfButton.textContent = "Edición activa"; } selectEditorTool(button.dataset.editorTool); }));
editPdfButton.addEventListener("click", () => { if (!activePdfDocument) return; editingEnabled = !editingEnabled; editPdfButton.textContent = editingEnabled ? "Edición activa" : "Editar PDF"; editorHint.textContent = editingEnabled ? "Elige Texto o Dibujar en la barra lateral." : "Edición pausada. Puedes exportar el PDF cuando quieras."; selectEditorTool(editorTool); });
exportPdfButton.addEventListener("click", async () => {
  if (!activePdfBytes || !files[0]) return;
  exportPdfButton.disabled = true;
  exportPdfButton.textContent = "Exportando…";
  try {
    const output = await PDFDocument.load(activePdfBytes.slice(0));
    const font = await output.embedFont(StandardFonts.Helvetica);
    pdfAnnotations.forEach(item => { const page = output.getPage(item.page - 1); const { width, height } = page.getSize(); page.drawText(item.text, { x: (item.x / 100) * width, y: height - (item.y / 100) * height - 14, size: 14, font, color: rgb(0.09, 0.25, 0.15) }); });
    pdfStrokes.forEach(stroke => { const page = output.getPage(stroke.page - 1); const { width, height } = page.getSize(); for (let index = 1; index < stroke.points.length; index++) { const from = stroke.points[index - 1]; const to = stroke.points[index]; page.drawLine({ start: { x: (from.x / 100) * width, y: height - (from.y / 100) * height }, end: { x: (to.x / 100) * width, y: height - (to.y / 100) * height }, thickness: 2, color: rgb(0.46, 0.32, 0.18) }); } });
    download(new Blob([await output.save()], { type: "application/pdf" }), `${files[0].name.replace(/\.pdf$/i, "")}-editado.pdf`);
    status.textContent = "PDF editado exportado correctamente.";
  } catch (error) { console.error(error); status.textContent = "No se pudo exportar el PDF editado."; }
  exportPdfButton.disabled = false;
  exportPdfButton.textContent = "Exportar PDF";
});

window.addEventListener("beforeinstallprompt", event => { event.preventDefault(); installPrompt = event; installButton.hidden = false; });
installButton.addEventListener("click", async () => { if (!installPrompt) return; installPrompt.prompt(); const result = await installPrompt.userChoice; if (result.outcome === "accepted") installButton.hidden = true; installPrompt = null; });
window.addEventListener("appinstalled", () => { installButton.hidden = true; status.textContent = "La aplicación se instaló correctamente en este equipo."; });
if ("serviceWorker" in navigator) window.addEventListener("load", () => navigator.serviceWorker.register("./sw.js"));

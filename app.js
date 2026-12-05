import * as pdfjsLib from "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/pdf.min.mjs";

pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/pdf.worker.min.mjs";
const { PDFDocument, StandardFonts, degrees, rgb } = window.PDFLib;
const input = document.querySelector("#pdfInput");
const dropzone = document.querySelector("#dropzone");
const status = document.querySelector("#fileStatus");
const suggestionDialog = document.querySelector("#suggestionDialog");
const installButton = document.querySelector("#installButton");
const editorWorkspace = document.querySelector("#pdfEditor");
const pdfPages = document.querySelector("#pdfPages");
const pageThumbnails = document.querySelector("#pageThumbnails");
const editorFileName = document.querySelector("#editorFileName");
const editorPageInfo = document.querySelector("#editorPageInfo");
const editorHint = document.querySelector("#editorHint");
const editPdfButton = document.querySelector("#editPdfButton");
const exportPdfButton = document.querySelector("#exportPdfButton");
const rotatePageButton = document.querySelector("#rotatePageButton");
const ocrButton = document.querySelector("#ocrButton");
const ocrPanel = document.querySelector("#ocrPanel");
const ocrText = document.querySelector("#ocrText");
const applyOcrButton = document.querySelector("#applyOcrButton");

let files = [];
let sources = [];
let pageModel = [];
let selectedPageId = null;
let annotations = [];
let strokes = [];
let ocrEdits = new Map();
let editingEnabled = false;
let editorTool = "select";

const readableSize = bytes => `${(bytes / 1024 / 1024).toFixed(2)} MB`;
const pageById = id => pageModel.find(page => page.id === id);
const pageLayer = id => document.querySelector(`.annotation-layer[data-page-id="${id}"]`);
const safeName = file => file.name.replace(/\.pdf$/i, "") || "lincuna-documento";

function download(blob, name) {
  const link = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: name });
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 3000);
}
function setStatus(message) { status.textContent = message; }
function resetBatch(message = "Puedes arrastrar o seleccionar otros PDF para crear un nuevo lote.") {
  files = [];
  sources = [];
  pageModel = [];
  selectedPageId = null;
  annotations = [];
  strokes = [];
  ocrEdits = new Map();
  input.value = "";
  pdfPages.innerHTML = "";
  pageThumbnails.innerHTML = "";
  editorWorkspace.hidden = true;
  ocrPanel.hidden = true;
  editingEnabled = false;
  setStatus(message);
}
function setFiles(selected) {
  const validFiles = [...selected].filter(file => file.type === "application/pdf" || file.name.toLowerCase().endsWith(".pdf"));
  if (validFiles.length < 3) {
    resetBatch("Selecciona tres o más archivos PDF para abrir el editor por lotes.");
    return;
  }
  files = validFiles;
  prepareBatch().catch(error => { console.error(error); resetBatch("No se pudo preparar el lote. Verifica que todos los archivos sean PDF válidos."); });
}
input.addEventListener("change", event => setFiles(event.target.files));
["dragenter", "dragover"].forEach(type => dropzone.addEventListener(type, event => { event.preventDefault(); dropzone.classList.add("is-dragging"); }));
["dragleave", "drop"].forEach(type => dropzone.addEventListener(type, event => { event.preventDefault(); dropzone.classList.remove("is-dragging"); }));
dropzone.addEventListener("drop", event => setFiles(event.dataTransfer.files));

async function prepareBatch() {
  setStatus("Preparando el lote de PDF…");
  sources = [];
  pageModel = [];
  annotations = [];
  strokes = [];
  ocrEdits = new Map();
  for (const [sourceIndex, file] of files.entries()) {
    const bytes = await file.arrayBuffer();
    const [pdf, pdfLib] = await Promise.all([
      pdfjsLib.getDocument({ data: bytes.slice(0) }).promise,
      PDFDocument.load(bytes.slice(0))
    ]);
    sources.push({ file, bytes, pdf, pdfLib });
    for (let pageIndex = 0; pageIndex < pdf.numPages; pageIndex++) pageModel.push({ id: crypto.randomUUID(), sourceIndex, pageIndex, rotation: 0 });
  }
  selectedPageId = pageModel[0]?.id ?? null;
  editorWorkspace.hidden = false;
  editorFileName.textContent = `${files.length} PDF · ${pageModel.length} páginas`;
  setStatus(`${files.length} archivos cargados (${files.map(file => readableSize(file.size)).join(" + ")}). Organiza las páginas y edita el lote.`);
  await renderWorkspace();
  editorWorkspace.scrollIntoView({ behavior: "smooth", block: "start" });
}

function selectPage(id, scroll = false) {
  selectedPageId = id;
  const index = pageModel.findIndex(page => page.id === id);
  editorPageInfo.textContent = index >= 0 ? `Página ${index + 1} de ${pageModel.length}` : "Página —";
  document.querySelectorAll(".thumbnail").forEach(button => button.classList.toggle("active", button.dataset.pageId === id));
  document.querySelectorAll(".pdf-page").forEach(page => page.classList.toggle("selected", page.dataset.pageId === id));
  if (scroll) document.querySelector(`.pdf-page[data-page-id="${id}"]`)?.scrollIntoView({ behavior: "smooth", block: "start" });
}
function coords(event, layer) {
  const box = layer.getBoundingClientRect();
  return { x: Math.max(0, Math.min(100, ((event.clientX - box.left) / box.width) * 100)), y: Math.max(0, Math.min(100, ((event.clientY - box.top) / box.height) * 100)) };
}
function styleLayers() {
  document.querySelectorAll(".annotation-layer").forEach(layer => {
    ["text", "draw", "highlight", "comment", "signature"].forEach(tool => layer.classList.toggle(`edit-${tool}`, editingEnabled && editorTool === tool));
  });
}
function selectTool(tool) {
  editorTool = tool;
  document.querySelectorAll("[data-editor-tool]").forEach(button => button.classList.toggle("active", button.dataset.editorTool === tool));
  styleLayers();
  if (!editingEnabled) return;
  const messages = { select: "Selecciona una página desde las miniaturas.", text: "Haz clic sobre una página para añadir texto.", highlight: "Haz clic sobre una página para resaltar una zona.", comment: "Haz clic sobre una página para añadir un comentario.", signature: "Haz clic sobre una página para añadir una firma.", draw: "Arrastra sobre una página para dibujar." };
  editorHint.textContent = messages[tool];
}
function addAnnotation(type, pageId, point, text = "") {
  annotations.push({ id: crypto.randomUUID(), type, pageId, ...point, text });
  updateOverlay(pageId);
}
function updateOverlay(pageId) {
  const layer = pageLayer(pageId);
  if (!layer) return;
  layer.querySelectorAll(".editor-note,.editor-comment,.editor-signature,.editor-highlight,.editor-strokes,.ocr-replacement").forEach(element => element.remove());
  annotations.filter(item => item.pageId === pageId).forEach(item => {
    const element = document.createElement("div");
    element.style.left = `${item.x}%`;
    element.style.top = `${item.y}%`;
    if (item.type === "text") { element.className = "editor-note"; element.textContent = item.text; }
    if (item.type === "highlight") element.className = "editor-highlight";
    if (item.type === "comment") { element.className = "editor-comment"; element.title = item.text; element.textContent = "●"; }
    if (item.type === "signature") { element.className = "editor-signature"; element.textContent = item.text; }
    layer.append(element);
  });
  const corrected = ocrEdits.get(pageId);
  if (corrected) {
    const replacement = document.createElement("div");
    replacement.className = "editor-note ocr-replacement";
    replacement.style.left = "4%";
    replacement.style.top = "4%";
    replacement.textContent = corrected;
    layer.append(replacement);
  }
  const pageStrokes = strokes.filter(stroke => stroke.pageId === pageId);
  if (pageStrokes.length) {
    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.setAttribute("class", "editor-strokes"); svg.setAttribute("viewBox", "0 0 100 100"); svg.setAttribute("preserveAspectRatio", "none");
    pageStrokes.forEach(stroke => { const path = document.createElementNS("http://www.w3.org/2000/svg", "polyline"); path.setAttribute("points", stroke.points.map(point => `${point.x},${point.y}`).join(" ")); svg.append(path); });
    layer.append(svg);
  }
  styleLayers();
}
function attachLayer(layer, model) {
  let activeStroke;
  layer.addEventListener("click", event => {
    selectPage(model.id);
    if (!editingEnabled || editorTool === "select" || editorTool === "draw") return;
    const point = coords(event, layer);
    if (editorTool === "text") { const text = window.prompt("Texto para añadir al PDF:"); if (text?.trim()) addAnnotation("text", model.id, point, text.trim()); }
    if (editorTool === "comment") { const text = window.prompt("Comentario:"); if (text?.trim()) addAnnotation("comment", model.id, point, text.trim()); }
    if (editorTool === "signature") { const text = window.prompt("Nombre para la firma:"); if (text?.trim()) addAnnotation("signature", model.id, point, text.trim()); }
    if (editorTool === "highlight") addAnnotation("highlight", model.id, point);
  });
  layer.addEventListener("pointerdown", event => {
    if (!editingEnabled || editorTool !== "draw") return;
    event.preventDefault(); selectPage(model.id); activeStroke = { id: crypto.randomUUID(), pageId: model.id, points: [coords(event, layer)] }; strokes.push(activeStroke); layer.setPointerCapture(event.pointerId); updateOverlay(model.id);
  });
  layer.addEventListener("pointermove", event => { if (!activeStroke) return; activeStroke.points.push(coords(event, layer)); updateOverlay(model.id); });
  ["pointerup", "pointercancel"].forEach(type => layer.addEventListener(type, () => { activeStroke = null; }));
}
function addThumbnail(model, page, pageNumber) {
  const thumbnail = document.createElement("button");
  thumbnail.className = "thumbnail"; thumbnail.type = "button"; thumbnail.draggable = true; thumbnail.dataset.pageId = model.id;
  const thumbCanvas = document.createElement("canvas");
  const thumbViewport = page.getViewport({ scale: 0.18, rotation: model.rotation });
  thumbCanvas.width = thumbViewport.width; thumbCanvas.height = thumbViewport.height;
  thumbnail.append(thumbCanvas, Object.assign(document.createElement("small"), { textContent: pageNumber }));
  pageThumbnails.append(thumbnail);
  page.render({ canvasContext: thumbCanvas.getContext("2d"), viewport: thumbViewport });
  thumbnail.addEventListener("click", () => selectPage(model.id, true));
  thumbnail.addEventListener("dragstart", event => event.dataTransfer.setData("text/plain", model.id));
  thumbnail.addEventListener("dragover", event => event.preventDefault());
  thumbnail.addEventListener("drop", async event => { event.preventDefault(); const draggedId = event.dataTransfer.getData("text/plain"); const from = pageModel.findIndex(item => item.id === draggedId); const to = pageModel.findIndex(item => item.id === model.id); if (from < 0 || to < 0 || from === to) return; const [moved] = pageModel.splice(from, 1); pageModel.splice(to, 0, moved); await renderWorkspace(); selectPage(draggedId); });
}
async function renderWorkspace() {
  pdfPages.innerHTML = ""; pageThumbnails.innerHTML = ""; ocrPanel.hidden = true;
  for (const [index, model] of pageModel.entries()) {
    const source = sources[model.sourceIndex];
    const page = await source.pdf.getPage(model.pageIndex + 1);
    const viewport = page.getViewport({ scale: 1.25, rotation: model.rotation });
    const pageElement = document.createElement("article"); pageElement.className = "pdf-page"; pageElement.dataset.pageId = model.id;
    const canvas = document.createElement("canvas"); canvas.width = viewport.width; canvas.height = viewport.height; pageElement.append(canvas);
    const layer = document.createElement("div"); layer.className = "annotation-layer"; layer.dataset.pageId = model.id; pageElement.append(layer); pdfPages.append(pageElement);
    await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
    attachLayer(layer, model); updateOverlay(model.id); addThumbnail(model, page, index + 1);
  }
  selectPage(selectedPageId || pageModel[0]?.id);
}
async function rotateSelectedPage() {
  const model = pageById(selectedPageId); if (!model) return;
  model.rotation = (model.rotation + 90) % 360;
  await renderWorkspace(); selectPage(model.id);
}
function startEditing() {
  if (!pageModel.length) return;
  editingEnabled = !editingEnabled;
  editPdfButton.textContent = editingEnabled ? "Edición activa" : "Editar PDF";
  editorHint.textContent = editingEnabled ? "Elige una herramienta de la barra vertical y aplícala sobre una página." : "Edición pausada. Puedes reordenar, rotar o exportar el lote.";
  selectTool(editorTool);
}
async function recognizeSelectedPage() {
  const model = pageById(selectedPageId); if (!model || !window.Tesseract) return;
  const canvas = document.querySelector(`.pdf-page[data-page-id="${model.id}"] canvas`);
  if (!canvas) return;
  ocrButton.disabled = true; ocrButton.textContent = "Reconociendo…"; editorHint.textContent = "OCR en proceso: esto puede tardar según la calidad de la página.";
  try {
    const result = await window.Tesseract.recognize(canvas, "spa+eng", { logger: progress => { if (progress.status === "recognizing text") editorHint.textContent = `OCR: ${Math.round((progress.progress || 0) * 100)}%`; } });
    ocrText.value = result.data.text.trim(); ocrPanel.hidden = false; editorHint.textContent = "Revisa el texto reconocido y pulsa Aplicar texto corregido.";
  } catch (error) { console.error(error); editorHint.textContent = "El OCR no pudo reconocer esta página. Prueba con una imagen más nítida."; }
  ocrButton.disabled = false; ocrButton.textContent = "Reconocer texto OCR";
}
function applyOcrText() {
  if (!selectedPageId || !ocrText.value.trim()) return;
  ocrEdits.set(selectedPageId, ocrText.value.trim()); updateOverlay(selectedPageId); ocrPanel.hidden = true; editorHint.textContent = "Texto OCR corregido aplicado como capa editable. Exporta el lote para guardar el cambio.";
}
function drawMultiline(page, text, x, y, maxWidth, font, size, color) {
  const words = text.split(/\s+/); let line = ""; let currentY = y;
  words.forEach(word => { const test = line ? `${line} ${word}` : word; if (font.widthOfTextAtSize(test, size) > maxWidth && line) { page.drawText(line, { x, y: currentY, size, font, color }); currentY -= size * 1.25; line = word; } else line = test; });
  if (line) page.drawText(line, { x, y: currentY, size, font, color });
}
async function exportBatch() {
  if (pageModel.length < 3) return;
  exportPdfButton.disabled = true; exportPdfButton.textContent = "Exportando…";
  try {
    const output = await PDFDocument.create();
    const font = await output.embedFont(StandardFonts.Helvetica); const italic = await output.embedFont(StandardFonts.HelveticaOblique);
    for (const model of pageModel) {
      const [page] = await output.copyPages(sources[model.sourceIndex].pdfLib, [model.pageIndex]); output.addPage(page); if (model.rotation) page.setRotation(degrees(model.rotation));
      const { width, height } = page.getSize();
      annotations.filter(item => item.pageId === model.id).forEach(item => {
        const x = (item.x / 100) * width; const y = height - (item.y / 100) * height;
        if (item.type === "text") page.drawText(item.text, { x, y: y - 14, size: 14, font, color: rgb(0.09, 0.25, 0.15) });
        if (item.type === "highlight") page.drawRectangle({ x, y: y - 24, width: width * 0.28, height: height * 0.04, color: rgb(1, 0.85, 0.15), opacity: 0.45 });
        if (item.type === "comment") { page.drawCircle({ x, y, size: 8, color: rgb(0.72, 0.57, 0.2) }); page.drawText(item.text, { x: x + 12, y: y - 5, size: 9, font, color: rgb(0.25, 0.2, 0.13) }); }
        if (item.type === "signature") page.drawText(item.text, { x, y: y - 18, size: 20, font: italic, color: rgb(0.28, 0.19, 0.1) });
      });
      strokes.filter(item => item.pageId === model.id).forEach(stroke => { for (let index = 1; index < stroke.points.length; index++) { const from = stroke.points[index - 1]; const to = stroke.points[index]; page.drawLine({ start: { x: (from.x / 100) * width, y: height - (from.y / 100) * height }, end: { x: (to.x / 100) * width, y: height - (to.y / 100) * height }, thickness: 2, color: rgb(0.46, 0.32, 0.18) }); } });
      const correctedText = ocrEdits.get(model.id); if (correctedText) { page.drawRectangle({ x: width * 0.035, y: height * 0.7, width: width * 0.93, height: height * 0.26, color: rgb(1, 0.99, 0.91), opacity: 0.94 }); drawMultiline(page, correctedText, width * 0.05, height * 0.92, width * 0.88, font, 11, rgb(0.09, 0.25, 0.15)); }
    }
    download(new Blob([await output.save()], { type: "application/pdf" }), "lincuna-lote-editado.pdf");
    resetBatch("Lote exportado correctamente. Puedes arrastrar o seleccionar tres o más PDF nuevos.");
  } catch (error) { console.error(error); setStatus("No se pudo exportar el lote. Intenta nuevamente."); }
  exportPdfButton.disabled = false; exportPdfButton.textContent = "Exportar PDF";
}

document.querySelectorAll("[data-editor-tool]").forEach(button => button.addEventListener("click", () => { if (!editingEnabled) { editingEnabled = true; editPdfButton.textContent = "Edición activa"; } selectTool(button.dataset.editorTool); }));
editPdfButton.addEventListener("click", startEditing); rotatePageButton.addEventListener("click", rotateSelectedPage); ocrButton.addEventListener("click", recognizeSelectedPage); applyOcrButton.addEventListener("click", applyOcrText); exportPdfButton.addEventListener("click", exportBatch);

function requireFiles(minimum = 1) { if (files.length < minimum) { setStatus(`Selecciona ${minimum} o más archivos PDF antes de continuar.`); return false; } return true; }
async function merge() { if (!requireFiles(2)) return; const output = await PDFDocument.create(); for (const file of files) { const source = await PDFDocument.load(await file.arrayBuffer()); const pages = await output.copyPages(source, source.getPageIndices()); pages.forEach(page => output.addPage(page)); } download(new Blob([await output.save()], { type: "application/pdf" }), "lincuna-pdf-unido.pdf"); }
document.querySelectorAll("[data-action]").forEach(button => button.addEventListener("click", () => { if (button.dataset.action === "merge") merge().catch(console.error); else if (pageModel.length) editorWorkspace.scrollIntoView({ behavior: "smooth" }); else setStatus("Carga tres o más PDF para usar el editor por lotes."); }));

function openSuggestions() { suggestionDialog.showModal(); }
document.querySelector("#suggestionButton").addEventListener("click", openSuggestions); document.querySelector("#suggestionNav").addEventListener("click", openSuggestions);
document.querySelector("#suggestionForm").addEventListener("submit", event => { event.preventDefault(); const text = document.querySelector("#suggestionText").value.trim(); const suggestions = JSON.parse(localStorage.getItem("lincunaSuggestions") || "[]"); suggestions.push({ text, createdAt: new Date().toISOString() }); localStorage.setItem("lincunaSuggestions", JSON.stringify(suggestions)); document.querySelector("#suggestionFeedback").textContent = "Gracias. Tu sugerencia fue guardada en este dispositivo."; event.target.reset(); });
window.addEventListener("beforeinstallprompt", event => { event.preventDefault(); installButton.hidden = false; installButton.onclick = async () => { event.prompt(); await event.userChoice; installButton.hidden = true; }; });
if ("serviceWorker" in navigator) window.addEventListener("load", () => navigator.serviceWorker.register("./sw.js"));

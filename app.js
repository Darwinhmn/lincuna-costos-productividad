import * as pdfjsLib from "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/pdf.min.mjs";
import { configureSignature, isLatinText } from "./signature.js";
import { sampleTextStyle, wrapText } from "./text-style.js";
import { configurePdfSplit } from "./split-pdf.js";
import { configurePdfExcel } from "./pdf-excel.js";
import { buildBackgroundPatch } from "./area-eraser.js";
import { createPdfFontCatalog } from "./pdf-fonts.js";

const pdfJsBase = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/";
pdfjsLib.GlobalWorkerOptions.workerSrc = pdfJsBase + "pdf.worker.min.mjs";
const { PDFDocument, StandardFonts, PDFName, PDFHexString, degrees, rgb,
  pushGraphicsState, popGraphicsState, beginText, endText, setFillingColor,
  setFontAndSize, setCharacterSqueeze, setTextMatrix, showText } = window.PDFLib;
const ui = Object.fromEntries([...document.querySelectorAll("[id]")].map(element => [element.id, element]));
const toolButtons = [...document.querySelectorAll("[data-editor-tool]")];
const quickTools = [...document.querySelectorAll(".quick-tool")];
const markTools = ["highlight", "underline", "strike"];
const shapeTools = ["draw", "line", "arrow", "rectangle", "ellipse"];
const zoneTools = ["ocr", "snapshot", "area-eraser"];
const formMarks = ["check", "cross", "dot"];
const hints = {
  select: "Selecciona texto para marcarlo o haz clic en una anotación para ajustarla.",
  pan: "Arrastra la página para mover la vista.",
  revise: "Haz clic en un texto del PDF para corregirlo. Si es un escaneo, selecciona OCR y delimita la zona.",
  text: "Haz clic donde quieres añadir texto.",
  comment: "Haz clic donde quieres colocar la nota.",
  signature: "Haz clic donde quieres colocar una firma escrita.",
  draw: "Arrastra sobre la página para dibujar.",
  line: "Arrastra para trazar una línea.",
  arrow: "Arrastra desde el origen hasta la punta de la flecha.",
  rectangle: "Arrastra para dibujar un rectángulo.",
  ellipse: "Arrastra para dibujar un óvalo.",
  eraser: "Haz clic en un dibujo para borrarlo.",
  "area-eraser": "Arrastra sobre lo que quieras borrar y deja visible un margen del fondo.",
  check: "Haz clic para colocar una marca de verificación.",
  cross: "Haz clic para colocar una cruz.",
  dot: "Haz clic para colocar un punto.",
  highlight: "Arrastra sobre el texto para resaltarlo. Empieza fuera de las letras para marcar una zona.",
  underline: "Arrastra sobre el texto para subrayarlo.",
  strike: "Arrastra sobre el texto para tacharlo.",
  snapshot: "Arrastra un rectángulo para copiar o descargar esa zona como imagen.",
  ocr: "Arrastra un rectángulo alrededor del texto que quieres reconocer.",
  "place-signature": "Haz clic en la página para colocar la firma o las iniciales."
};
const MAX_PIXELS = 16_000_000;
const correctionFaces = {
  sans: { css: "Arial, sans-serif", pdf: [StandardFonts.Helvetica, StandardFonts.HelveticaBold,
    StandardFonts.HelveticaOblique, StandardFonts.HelveticaBoldOblique] },
  serif: { css: '"Times New Roman", serif', pdf: [StandardFonts.TimesRoman, StandardFonts.TimesRomanBold,
    StandardFonts.TimesRomanItalic, StandardFonts.TimesRomanBoldItalic] },
  mono: { css: '"Courier New", monospace', pdf: [StandardFonts.Courier, StandardFonts.CourierBold,
    StandardFonts.CourierOblique, StandardFonts.CourierBoldOblique] }
};
const defaultCorrectionFace = { family: "sans", bold: false, italic: false };
const pdfFonts = createPdfFontCatalog();
ui.openFontOptions.replaceChildren(...pdfFonts.options("open"));
ui.useSystemFonts.hidden = typeof window.queryLocalFonts !== "function";
const originals = [];
const undo = [];
const redo = [];
let pages = [];
let selectedId;
let tool = "pan";
let manualZoom = null;
let fitScale = 1;
let busy = false;
let recognizing = false;
let pendingEdit = null;
let inlineTextDrag = null;
let renderTask = null;
let renderId = 0;
let thumbObserver;
let resizeFrame;
let lastViewportWidth = 0;
let lastDensity = 0;
let selectedMark = null;
let selectedText = null;
let signatureToPlace = null;
let textLayerTask = null;
let snapshotBlob = null;
let snapshotRevision = 0;
let newPageIds = new Set();

function svg(name, attrs) {
  const element = document.createElementNS("http://www.w3.org/2000/svg", name);
  for (const [key, value] of Object.entries(attrs)) element.setAttribute(key, value);
  return element;
}

function download(bytes, name, type = "application/pdf") {
  const url = URL.createObjectURL(new Blob([bytes], { type }));
  Object.assign(document.createElement("a"), { href: url, download: name }).click();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function setHint(message = hints[tool]) {
  ui.editorHint.textContent = message;
}

function activeIndex() {
  return pages.findIndex(page => page.id === selectedId);
}

function setTool(next) {
  tool = next;
  closeEdit();
  setSelectedMark(null);
  clearSelectedText();
  ui.commentsPanel.hidden = true;
  if (next !== "snapshot") clearSnapshot();
  if (next !== "place-signature") signatureToPlace = null;
  ui.pdfPages.dataset.tool = tool;
  ui.editPdfButton.setAttribute("aria-pressed", String(tool === "revise"));
  for (const button of toolButtons) {
    const active = button.dataset.editorTool === tool;
    button.classList.toggle("active", active);
    button.setAttribute("aria-pressed", String(active));
  }
  for (const group of quickTools) {
    const selected = group.querySelector("button.active");
    if (selected) {
      group.dataset.currentTool = selected.dataset.editorTool;
      updateQuickButton(group);
    }
    const active = Boolean(selected) || (next === "place-signature" && group.contains(ui.addSignature));
    group.classList.toggle("active", active);
    group.parentElement.querySelector(".quick-primary")?.setAttribute("aria-pressed", String(active));
  }
  setHint();
}

function updateControls() {
  const index = activeIndex();
  const sourcesInBatch = new Set(pages.map(page => page.source)).size;
  ui.editorFileName.textContent = `${sourcesInBatch} PDF · ${pages.length} ${pages.length === 1 ? "página" : "páginas"} en el lote`;
  ui.editorPageInfo.textContent = index < 0 ? "Página —" : `Página ${index + 1} de ${pages.length}`;
  ui.prevPage.disabled = ui.moveEarlier.disabled = index <= 0;
  ui.nextPage.disabled = ui.moveLater.disabled = index < 0 || index === pages.length - 1;
  ui.removePage.disabled = pages.length <= 1;
  ui.splitBatchButton.disabled = pages.length < 2;
  ui.undoButton.disabled = !undo.length;
  ui.redoButton.disabled = !redo.length;
  for (const button of ui.pageThumbnails.querySelectorAll("button")) {
    const active = selectedId === button.dataset.pageId;
    button.classList.toggle("active", active);
    if (active) button.setAttribute("aria-current", "page");
    else button.removeAttribute("aria-current");
  }
  const zoom = manualZoom ?? fitScale;
  ui.zoomLevel.value = `${Math.round(zoom * 100)}%`;
  ui.zoomOut.disabled = zoom <= 0.2;
  ui.zoomIn.disabled = zoom >= 4;
}

function closeEdit() {
  pendingEdit = null;
  inlineTextDrag = null;
  ui.applyOcrButton.disabled = false;
  ui.ocrPanel.hidden = true;
  ui.inlineEditorHome.append(ui.ocrPanel);
  ui.pdfPages.querySelector(".editing-mark")?.classList.remove("editing-mark");
}

function remember() {
  undo.push({ pages: structuredClone(pages), selectedId });
  if (undo.length > 60) undo.shift();
  redo.length = 0;
}

function restore(from, to) {
  if (busy || !from.length) return;
  to.push({ pages: structuredClone(pages), selectedId });
  ({ pages, selectedId } = from.pop());
  refreshPages();
}

function selectPage(id) {
  if (busy || selectedId === id || !pages.some(page => page.id === id)) return;
  selectedId = id;
  ui.pdfStage.scrollTo(0, 0);
  closeEdit();
  clearSelectedText();
  setSelectedMark(null);
  ui.commentsPanel.hidden = true;
  clearSnapshot();
  setHint();
  updateControls();
  ui.pageThumbnails.querySelector(`[data-page-id="${id}"]`)?.scrollIntoView({ block: "nearest", inline: "nearest" });
  renderPage();
}

function movePage(from, to) {
  if (busy || from === to || from < 0 || to < 0 || to >= pages.length) return;
  remember();
  const [page] = pages.splice(from, 1);
  pages.splice(to, 0, page);
  selectedId = page.id;
  refreshPages();
}

function rotatePage(delta) {
  const page = pages[activeIndex()];
  if (busy || !page) return;
  remember();
  page.rotation = (page.rotation + delta + 360) % 360;
  refreshPages();
}

function removePage() {
  if (busy || pages.length <= 1) return;
  const index = activeIndex();
  remember();
  pages.splice(index, 1);
  selectedId = pages[Math.min(index, pages.length - 1)].id;
  refreshPages();
}

function refreshPages() {
  closeEdit();
  clearSelectedText();
  setSelectedMark(null);
  ui.commentsPanel.hidden = true;
  clearSnapshot();
  setHint();
  renderThumbnails();
  updateControls();
  renderPage();
}

function viewportFor(model, rotation = model.rotation) {
  return originals[model.source].pages[model.index].getViewport({ scale: 1, rotation });
}

function startRender(pdfPage, canvas, viewport) {
  const density = Math.min(window.devicePixelRatio || 1, Math.sqrt(MAX_PIXELS / (viewport.width * viewport.height)));
  canvas.width = Math.max(1, Math.round(viewport.width * density));
  canvas.height = Math.max(1, Math.round(viewport.height * density));
  return pdfPage.render({
    canvasContext: canvas.getContext("2d", { alpha: false }),
    viewport,
    transform: [canvas.width / viewport.width, 0, 0, canvas.height / viewport.height, 0, 0]
  });
}

async function renderPage() {
  const model = pages[activeIndex()];
  if (!model || ui.pdfEditor.hidden) return;
  const generation = ++renderId;
  renderTask?.cancel();
  textLayerTask?.cancel();
  const pdfPage = originals[model.source].pages[model.index];
  const base = viewportFor(model);
  lastViewportWidth = ui.pdfStage.clientWidth;
  lastDensity = window.devicePixelRatio || 1;
  fitScale = Math.min(1.8, Math.max(0.1, (lastViewportWidth - 32) / base.width));
  const viewport = base.clone({ scale: manualZoom ?? fitScale });
  updateControls();

  const current = ui.pdfPages.firstElementChild;
  const samePage = current?.dataset.pageId === model.id && Number(current.dataset.rotation) === model.rotation;
  if (!samePage) ui.pdfPages.replaceChildren();
  ui.pdfPages.setAttribute("aria-busy", "true");
  const page = document.createElement("article");
  page.className = "pdf-page";
  page.dataset.pageId = model.id;
  page.dataset.rotation = model.rotation;
  page.style.width = `${viewport.width}px`;
  page.style.height = `${viewport.height}px`;
  const canvas = document.createElement("canvas");
  const textLayer = document.createElement("div");
  textLayer.className = "pdf-text-layer";
  textLayer.style.setProperty("--scale-factor", viewport.scale);
  const overlay = svg("svg", { class: "annotation-layer", viewBox: `0 0 ${base.width} ${base.height}`, "aria-label": "Anotaciones de la página" });
  page.append(canvas, textLayer, overlay);
  try {
    renderTask = startRender(pdfPage, canvas, viewport);
    await renderTask.promise;
    if (generation !== renderId) return;
    renderOverlay(overlay, model, base);
    attachOverlay(overlay, model, base);
    clearSelectedText();
    const focusEdit = document.activeElement === ui.ocrText;
    const caret = ui.ocrText.selectionStart;
    const end = ui.ocrText.selectionEnd;
    ui.pdfPages.replaceChildren(page);
    if (pendingEdit?.model === model) {
      page.append(ui.ocrPanel);
      updateCorrectionPreview();
      if (focusEdit) {
        ui.ocrText.focus({ preventScroll: true });
        ui.ocrText.setSelectionRange(caret, end);
      }
    }
    const layerTask = new pdfjsLib.TextLayer({ textContentSource: pdfPage.streamTextContent(), container: textLayer, viewport });
    textLayerTask = layerTask;
    layerTask.render().catch(error => {
      if (generation === renderId && error.name !== "AbortException") console.error(error);
    });
  } catch (error) {
    if (generation === renderId && error.name !== "RenderingCancelledException") {
      console.error(error);
      setHint("No se pudo mostrar esta página. Prueba con otro nivel de zoom.");
    }
  } finally {
    if (generation === renderId) {
      renderTask = null;
      ui.pdfPages.removeAttribute("aria-busy");
    }
  }
}

function renderThumbnails() {
  thumbObserver?.disconnect();
  thumbObserver = new IntersectionObserver(entries => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const button = entry.target;
      thumbObserver.unobserve(button);
      const model = pages.find(page => page.id === button.dataset.pageId);
      if (!model || !button.isConnected) continue;
      const pdfPage = originals[model.source].pages[model.index];
      const base = viewportFor(model);
      const viewport = base.clone({ scale: Math.min(116 / base.width, 134 / base.height) });
      const canvas = button.querySelector("canvas");
      startRender(pdfPage, canvas, viewport).promise.catch(console.error);
    }
  }, { root: ui.pageThumbnails, rootMargin: "150px" });
  const fragment = document.createDocumentFragment();
  for (const [index, model] of pages.entries()) {
    const button = document.createElement("button");
    const file = originals[model.source].file;
    button.type = "button";
    button.className = "thumbnail";
    button.classList.toggle("new-page", newPageIds.has(model.id));
    button.dataset.pageId = model.id;
    button.title = `${file.name} · Página original ${model.index + 1}`;
    button.draggable = true;
    const canvas = document.createElement("canvas");
    const label = Object.assign(document.createElement("small"), { textContent: index + 1 });
    button.setAttribute("aria-label", `Página ${index + 1}, ${button.title}`);
    button.append(canvas, label);
    button.addEventListener("click", () => selectPage(model.id));
    button.addEventListener("dragstart", event => {
      event.dataTransfer.effectAllowed = "move";
      event.dataTransfer.setData("text/plain", model.id);
    });
    button.addEventListener("dragover", event => {
      if (event.dataTransfer.types.includes("Files")) return;
      event.preventDefault();
      button.classList.add("drop-target");
    });
    button.addEventListener("dragleave", () => button.classList.remove("drop-target"));
    button.addEventListener("drop", event => {
      if (event.dataTransfer.types.includes("Files")) return;
      event.preventDefault();
      button.classList.remove("drop-target");
      movePage(pages.findIndex(page => page.id === event.dataTransfer.getData("text/plain")), index);
    });
    fragment.append(button);
    thumbObserver.observe(button);
  }
  ui.pageThumbnails.replaceChildren(fragment);
}

function clearBatch() {
  pdfExcel.reset();
  renderId++;
  renderTask?.cancel();
  renderTask = null;
  textLayerTask?.cancel();
  textLayerTask = null;
  thumbObserver?.disconnect();
  for (const source of originals.splice(0)) source.pdf.destroy().catch(console.error);
  pages = [];
  newPageIds.clear();
  selectedId = null;
  manualZoom = null;
  undo.length = redo.length = 0;
  ui.pdfPages.replaceChildren();
  ui.pageThumbnails.replaceChildren();
  ui.pdfStage.scrollTo(0, 0);
  ui.pdfEditor.hidden = true;
  ui.extraExport.open = false;
  ui.pdfInput.value = "";
  ui.appendPdfInput.value = "";
  ui.pagesPanel.classList.remove("is-file-target");
  document.body.classList.remove("is-editing-batch");
  for (const group of quickTools) {
    group.open = false;
    delete group.dataset.currentTool;
    updateQuickButton(group);
  }
  setTool("pan");
}

function returnToStart(message) {
  clearBatch();
  ui.fileStatus.textContent = message;
  window.scrollTo({ top: 0, left: 0, behavior: "instant" });
  ui["hero-title"].focus({ preventScroll: true });
}

async function loadFiles(selection, append = false) {
  if (busy || (append && !pages.length)) return;
  const report = append ? setHint : message => { ui.fileStatus.textContent = message; };
  const files = [...selection].filter(file => file.type === "application/pdf" || /\.pdf$/i.test(file.name));
  if (!files.length) {
    report("Selecciona uno o más archivos PDF.");
    return;
  }
  if (append && pendingEdit?.dirty && !commitInlineEdit()) {
    ui.appendPdfInput.value = "";
    return;
  }
  busy = true;
  ui.pdfInput.disabled = true;
  ui.appendPdfInput.disabled = ui.addPdfButton.disabled = true;
  report(append ? "Añadiendo PDF al lote…" : "Preparando documentos…");
  const loaded = [];
  let integrated = false;
  try {
    for (const file of files) {
      const bytes = await file.arrayBuffer();
      const pdfLib = await PDFDocument.load(bytes);
      const task = pdfjsLib.getDocument({ data: bytes.slice(0), isEvalSupported: false });
      try {
        const pdf = await task.promise;
        const permissions = await pdf.getPermissions();
        const source = { file, pdf, pdfLib, pages: [], canCopy: !permissions || permissions.includes(pdfjsLib.PermissionFlag.COPY) };
        for (let index = 1; index <= pdf.numPages; index++) source.pages.push(await pdf.getPage(index));
        loaded.push(source);
      } catch (error) {
        await task.destroy();
        throw error;
      }
    }
    const offset = append ? originals.length : 0;
    const inserted = loaded.flatMap((source, sourceIndex) => source.pages.map((page, index) => ({
      id: crypto.randomUUID(), source: offset + sourceIndex, index, rotation: page.rotate, edits: []
    })));
    if (!inserted.length) throw Error("El archivo no contiene páginas.");
    if (append) {
      remember();
      originals.push(...loaded);
      pages.push(...inserted);
      integrated = true;
      newPageIds = new Set(inserted.map(page => page.id));
      const { scrollTop, scrollLeft } = ui.pageThumbnails;
      renderThumbnails();
      ui.pageThumbnails.scrollTo({ top: scrollTop, left: scrollLeft, behavior: "instant" });
      updateControls();
      setHint(inserted.length === 1 ? "1 página añadida al final." : `${inserted.length} páginas añadidas al final.`);
      return;
    }
    clearBatch();
    originals.push(...loaded);
    pages = inserted;
    integrated = true;
    selectedId = pages[0]?.id;
    ui.pdfEditor.hidden = false;
    document.body.classList.add("is-editing-batch");
    window.scrollTo({ top: 0, left: 0, behavior: "instant" });
    refreshPages();
    ui.editorFileName.focus({ preventScroll: true });
  } catch (error) {
    if (!integrated) for (const source of loaded) source.pdf.destroy().catch(console.error);
    console.error(error);
    report(integrated ? "No se pudo completar la vista de los archivos."
      : append ? "No se añadieron archivos. Revisa que sean PDF válidos y estén desbloqueados."
      : "No se pudo abrir el lote. Revisa que los PDF sean válidos y estén desbloqueados.");
  } finally {
    busy = false;
    ui.pdfInput.disabled = false;
    ui.appendPdfInput.disabled = ui.addPdfButton.disabled = false;
    ui.pdfInput.value = "";
    ui.appendPdfInput.value = "";
  }
}

function changeZoom(multiplier) {
  manualZoom = Math.max(0.2, Math.min(4, (manualZoom ?? fitScale) * multiplier));
  renderPage();
}

function pointIn(event, layer, viewport) {
  const rect = layer.getBoundingClientRect();
  return {
    x: Math.max(0, Math.min(viewport.width, (event.clientX - rect.left) / rect.width * viewport.width)),
    y: Math.max(0, Math.min(viewport.height, (event.clientY - rect.top) / rect.height * viewport.height))
  };
}

function between(start, end) {
  return { x: Math.min(start.x, end.x), y: Math.min(start.y, end.y),
    width: Math.abs(end.x - start.x), height: Math.abs(end.y - start.y) };
}

function outputPoint(viewport, x, y) {
  const [px, py] = viewport.convertToPdfPoint(x, y);
  return { x: px, y: py };
}

function editMatrix(from, to) {
  const points = [[0, 0], [1, 0], [0, 1]].map(([x, y]) => to.convertToViewportPoint(...from.convertToPdfPoint(x, y)));
  const [[tx, ty], [xx, xy], [yx, yy]] = points;
  return [xx - tx, xy - ty, yx - tx, yy - ty, tx, ty];
}

function editTransform(from, to) {
  return `matrix(${editMatrix(from, to).join(" ")})`;
}

function drawingPaths(edit) {
  const { type, x, y, width, height, start, end } = edit;
  const point = (x, y) => ({ x, y });
  if (type === "draw") return [edit.points];
  if (type === "line") return [[start, end]];
  if (type === "arrow") {
    const angle = Math.atan2(end.y - start.y, end.x - start.x);
    const length = Math.min(12, Math.hypot(end.x - start.x, end.y - start.y) / 2);
    return [[start, end], [-0.5, 0, 0.5].map(offset => offset === 0 ? end
      : point(end.x - length * Math.cos(angle + offset), end.y - length * Math.sin(angle + offset)))];
  }
  if (type === "rectangle") {
    const right = x + width;
    const bottom = y + height;
    return [[point(x, y), point(right, y), point(right, bottom), point(x, bottom), point(x, y)]];
  }
  if (type === "ellipse") {
    return [Array.from({ length: 49 }, (_, index) => {
      const angle = index * Math.PI / 24;
      return point(x + width * (1 + Math.cos(angle)) / 2, y + height * (1 + Math.sin(angle)) / 2);
    })];
  }
  if (type === "check") return [[point(x, y + 8), point(x + 5, y + 13), point(x + 15, y + 1)]];
  if (type === "cross") return [[point(x, y), point(x + 12, y + 12)], [point(x + 12, y), point(x, y + 12)]];
  return [];
}

function overlayShape(group, edit) {
  const { x, y, width, height } = edit;
  if (shapeTools.includes(edit.type) || edit.type === "check" || edit.type === "cross") {
    for (const path of drawingPaths(edit)) {
      group.append(svg("polyline", { points: path.map(point => `${point.x},${point.y}`).join(" "),
        fill: "none", stroke: "#755331", "stroke-width": 2, "stroke-linecap": "round", "stroke-linejoin": "round" }));
    }
  } else if (edit.type === "dot") {
    group.append(svg("circle", { cx: x + 4, cy: y + 4, r: 3, fill: "#755331" }));
  } else if (edit.type === "signature-image" || edit.type === "area-eraser") {
    const image = svg("image", { x, y, width, height, href: edit.image });
    if (edit.type === "area-eraser") image.setAttribute("preserveAspectRatio", "none");
    group.append(image);
  } else if (edit.type === "highlight" || edit.type === "revision") {
    group.append(svg("rect", { x, y, width, height, fill: edit.type === "revision" ? edit.background ?? "#fff" : "#ffdc26",
      opacity: edit.type === "revision" ? 1 : 0.42 }));
  } else if (edit.type === "underline" || edit.type === "strike") {
    const lineY = y + height * (edit.type === "underline" ? 1 : 0.55);
    group.append(svg("line", { x1: x, x2: x + width, y1: lineY, y2: lineY, stroke: "#8d3027", "stroke-width": 1.5 }));
  } else if (edit.type === "comment") {
    const marker = svg("rect", { x, y, width: 18, height: 15, rx: 4, fill: "#eac25e", stroke: "#684b28" });
    const tooltip = svg("title", {});
    tooltip.textContent = edit.text;
    marker.append(tooltip);
    group.append(marker, svg("path", { d: `M${x + 5} ${y + 15}v4l4-4m-5-9h10m-10 4h6`, fill: "none", stroke: "#684b28" }));
  }
  if (["text", "signature", "revision"].includes(edit.type) && edit.text) {
    const face = edit.face ?? defaultCorrectionFace;
    const color = textColor(edit);
    for (const [index, text] of editLines(edit).entries()) {
      if (!text) continue;
      const baseline = (edit.baseline ?? y + edit.size) + index * edit.size * 1.2;
      const label = svg("text", { x, y: baseline, fill: color, "font-size": edit.size,
        "font-family": cssFontFamily(face), "font-weight": face.bold ? "bold" : "normal",
        "font-style": face.italic || edit.type === "signature" ? "italic" : "normal" });
      const naturalWidth = measureText(text, edit.size, face);
      const useWidth = Math.min(naturalWidth, edit.maxWidth ?? naturalWidth);
      if (useWidth < naturalWidth) {
        label.setAttribute("textLength", useWidth);
        label.setAttribute("lengthAdjust", "spacingAndGlyphs");
      }
      label.textContent = text;
      group.append(label);
      if (edit.underline) {
        const underlineY = baseline + lineOffset(edit);
        group.append(svg("line", { x1: x, x2: x + useWidth, y1: underlineY, y2: underlineY,
          stroke: color, "stroke-width": Math.max(0.55, edit.size * 0.045) }));
      }
    }
  }
}

function lineOffset(edit) { return edit.underlineOffset ?? Math.max(1, edit.size * 0.12); }
function textColor(edit) { return edit.color ?? (edit.type === "revision" ? "#161616" : "#315f3c"); }
function pdfColor(color) { return rgb(...color.slice(1).match(/../g).map(value => parseInt(value, 16) / 255)); }

function editLines(edit) {
  if (edit.type !== "text") return [edit.text];
  const face = edit.face ?? defaultCorrectionFace;
  return wrapText(edit.text, edit.maxWidth ?? 360, text => measureText(text, edit.size, face));
}

function textBounds(edit) {
  const lines = editLines(edit);
  const face = edit.face ?? defaultCorrectionFace;
  const longest = lines.reduce((width, line) => Math.max(width, measureText(line, edit.size, face)), 0);
  return { width: Math.min(edit.maxWidth ?? 360, Math.max(edit.size * 1.5, longest + edit.size * .3)),
    height: Math.max(1, lines.length) * edit.size * 1.2 + 1 };
}

let measureContext;
function cssFontFamily(face) {
  const custom = pdfFonts.record(face);
  return custom?.ready ? custom.id : (correctionFaces[face.family] ?? correctionFaces.sans).css;
}

function measureText(text, size, face) {
  measureContext ??= document.createElement("canvas").getContext("2d");
  measureContext.font = `${face.italic ? "italic" : "normal"} ${face.bold ? 700 : 400} ${size}px ${cssFontFamily(face)}`;
  return measureContext.measureText(text).width;
}

function findCorrectionFace(pdfPage, item, style) {
  // PDF.js exposes translated font metadata after rendering the page.
  const font = pdfPage.commonObjs.has(item.fontName) ? pdfPage.commonObjs.get(item.fontName) : null;
  const names = [font?.name, font?.systemFontInfo?.css, font?.fallbackName, style?.fontFamily].join(" ").toLowerCase();
  const family = /courier|mono|consolas|fixed/.test(names) ? "mono"
    : /times|cambria|georgia|garamond|palatino|bookman|baskerville|constantia|(?:^|[ ,])serif(?:$|[ ,])/.test(names) ? "serif"
    : "sans";
  return { family, bold: Boolean(font?.bold || font?.black || /bold|demi|black|heavy/.test(names)),
    italic: Boolean(font?.italic || /italic|oblique|slanted/.test(names)) };
}

function renderOverlay(layer, model, viewport) {
  const groups = model.edits.map((edit, index) => {
    const editing = edit === pendingEdit?.original ? " editing-mark" : "";
    const added = edit.type === "text" ? " added-text-mark" : "";
    const group = svg("g", { transform: editTransform(viewportFor(model, edit.rotation), viewport),
      "data-mark": index, class: (edit === selectedMark ? "selectable-mark selected-mark" : "selectable-mark") + added + editing });
    overlayShape(group, edit);
    if (added) group.append(svg("rect", { class: "text-mark-hit", x: edit.x, y: edit.y, ...textBounds(edit), fill: "transparent" }));
    return group;
  });
  layer.replaceChildren(...groups);
}

function addEdit(model, edit) {
  appendEdits(model, [edit]);
}

function appendEdits(model, edits) {
  remember();
  model.edits.push(...edits);
  const layer = ui.pdfPages.querySelector(".annotation-layer");
  if (layer) renderOverlay(layer, model, viewportFor(model));
  updateControls();
}

function activeOverlay() {
  return ui.pdfPages.querySelector(".annotation-layer");
}

function setSelectedMark(edit) {
  selectedMark = edit;
  ui.markActions.hidden = !edit;
  if (edit) {
    const isText = ["comment", "text", "signature", "revision"].includes(edit.type);
    const canResize = ["text", "signature", "signature-image"].includes(edit.type);
    ui.editMark.hidden = !isText;
    ui.smallerMark.hidden = ui.largerMark.hidden = !canResize;
    ui.markText.textContent = edit.type === "comment" ? edit.text
      : edit.type === "area-eraser" ? "Área borrada. Puedes quitar este borrado."
      : "Arrastra la anotación para moverla.";
  }
  const model = pages[activeIndex()];
  const overlay = activeOverlay();
  if (model && overlay) {
    const index = model.edits.indexOf(edit);
    for (const group of overlay.querySelectorAll("[data-mark]")) {
      group.classList.toggle("selected-mark", Number(group.dataset.mark) === index);
    }
  }
}

function changeMark(edit, model, change) {
  remember();
  const index = model.edits.indexOf(edit);
  if (change) model.edits[index] = { ...edit, ...change };
  else model.edits.splice(index, 1);
  const layer = activeOverlay();
  if (layer) renderOverlay(layer, model, viewportFor(model));
  setSelectedMark(change && tool === "select" ? model.edits[index] : null);
  updateControls();
}

function clearSelectedText() {
  selectedText = null;
  ui.selectionActions.hidden = true;
}

function readSelectedText() {
  const selection = window.getSelection();
  const layer = ui.pdfPages.querySelector(".pdf-text-layer");
  if (selection?.isCollapsed || !selection?.rangeCount || !layer?.contains(selection.anchorNode) ||
      !layer.contains(selection.focusNode)) return null;
  const model = pages[activeIndex()];
  const overlay = activeOverlay();
  if (!model || !overlay) return null;
  const bounds = overlay.getBoundingClientRect();
  const viewport = viewportFor(model);
  const scale = viewport.width / bounds.width;
  const boxes = [...selection.getRangeAt(0).getClientRects()].filter(rect => rect.width > 1 && rect.height > 1)
    .map(rect => ({ x: (rect.left - bounds.left) * scale, y: (rect.top - bounds.top) * scale, width: rect.width * scale, height: rect.height * scale }));
  return boxes.length ? { model, rotation: viewport.rotation, boxes } : null;
}

function captureSelectedText() {
  if (tool !== "select") return;
  const selection = readSelectedText();
  if (!selection) return;
  selectedText = selection;
  ui.selectionActions.hidden = false;
}

function showEdit(model, edit, label, text = "") {
  const page = ui.pdfPages.firstElementChild;
  if (!page || page.dataset.pageId !== model.id) return;
  closeEdit();
  if (edit.type === "text") setSelectedMark(null);
  pendingEdit = { model, edit, original: model.edits.includes(edit) ? edit : null, dirty: false };
  if (pendingEdit.original) page.querySelector(`[data-mark="${model.edits.indexOf(edit)}"]`)?.classList.add("editing-mark");
  ui.editFieldLabel.textContent = label;
  ui.ocrText.value = text;
  ui.ocrText.wrap = edit.type === "revision" ? "off" : "soft";
  ui.ocrPanel.dataset.editType = edit.type;
  ui.inlineTextActions.hidden = ui.inlineTextFrame.hidden = edit.type !== "text";
  if (edit.type !== "text") ui.inlineTextBox.removeAttribute("style");
  ui.correctionStyle.hidden = !["revision", "text"].includes(edit.type);
  const face = pdfFonts.normalize(edit.face ?? defaultCorrectionFace);
  pendingEdit.readyFace = face;
  setFontControls(face);
  setFontStatus("");
  ui.correctionUnderline.checked = Boolean(edit.underline);
  ui.correctionSize.value = Math.round((edit.size ?? 13) * 10) / 10;
  ui.correctionColor.value = textColor(edit);
  page.append(ui.ocrPanel);
  ui.ocrPanel.hidden = false;
  updateCorrectionPreview();
  ui.ocrText.focus({ preventScroll: true });
  ui.ocrText.select();
}

function readCorrectionFace() {
  if (pendingEdit?.fontLoading) return pendingEdit.readyFace;
  return readFontControls();
}

function readFontControls() {
  return { family: ui.correctionFamily.value, bold: ui.correctionBold.checked, italic: ui.correctionItalic.checked };
}

function setFontControls(face) {
  ui.correctionFamily.value = face.family;
  ui.correctionBold.checked = face.bold;
  ui.correctionItalic.checked = face.italic;
  ui.correctionBold.disabled = !pdfFonts.supports({ ...face, bold: !face.bold });
  ui.correctionItalic.disabled = !pdfFonts.supports({ ...face, italic: !face.italic });
}

function setFontStatus(message) {
  ui.fontStatus.textContent = message;
  ui.fontStatus.hidden = !message;
}

async function selectCorrectionFont() {
  if (!pendingEdit || ui.correctionStyle.hidden) return;
  const draft = pendingEdit;
  const request = Symbol();
  draft.fontRequest = request;
  const face = pdfFonts.normalize(readFontControls());
  const record = pdfFonts.record(face);
  setFontControls(face);
  draft.fontLoading = Boolean(record && !record.ready);
  ui.applyOcrButton.disabled = draft.fontLoading;
  setFontStatus(draft.fontLoading ? "Cargando la fuente…" : "");
  try {
    if (draft.fontLoading) await pdfFonts.load(face);
    if (pendingEdit !== draft || draft.fontRequest !== request) return;
    draft.readyFace = face;
    draft.dirty = true;
    setFontStatus("");
  } catch (error) {
    if (pendingEdit !== draft || draft.fontRequest !== request) return;
    setFontControls(draft.readyFace);
    setFontStatus(error.message || "No se pudo cargar la fuente elegida.");
  } finally {
    if (pendingEdit === draft && draft.fontRequest === request) {
      draft.fontLoading = false;
      ui.applyOcrButton.disabled = false;
      updateCorrectionPreview();
    }
  }
}

for (const input of [ui.correctionFamily, ui.correctionBold, ui.correctionItalic]) {
  input.addEventListener("change", selectCorrectionFont);
}

function fillFontOptions(element, source) {
  const selected = ui.correctionFamily.value;
  element.replaceChildren(...pdfFonts.options(source));
  element.hidden = !element.children.length;
  if (selected) ui.correctionFamily.value = selected;
}

ui.useSystemFonts.onclick = async () => {
  const draft = pendingEdit;
  ui.useSystemFonts.disabled = true;
  try {
    const count = await pdfFonts.addSystemFonts();
    fillFontOptions(ui.systemFontOptions, "system");
    if (pendingEdit === draft) {
      setFontStatus(count ? "Fuentes del equipo disponibles en el selector." : "El navegador no mostró fuentes del equipo. Puedes importar un archivo de fuente.");
      updateCorrectionPreview();
    }
  } catch {
    if (pendingEdit === draft) {
      setFontStatus("No se pudieron leer las fuentes del equipo. Puedes importar un archivo de fuente.");
      updateCorrectionPreview();
    }
  } finally {
    ui.useSystemFonts.disabled = false;
  }
};

ui.importFontFiles.onclick = () => ui.fontFilesInput.click();
ui.fontFilesInput.onchange = async () => {
  const draft = pendingEdit;
  const files = [...ui.fontFilesInput.files];
  ui.fontFilesInput.value = "";
  if (!files.length) return;
  try {
    const count = await pdfFonts.addFiles(files);
    fillFontOptions(ui.fileFontOptions, "file");
    if (pendingEdit === draft) setFontStatus(count ? "Fuentes importadas disponibles en el selector." : "No se pudo leer el archivo de fuente.");
  } catch (error) {
    if (pendingEdit === draft) setFontStatus(error.message || "No se pudieron importar las fuentes.");
  }
  if (pendingEdit === draft) updateCorrectionPreview();
};

function readInlineText(model, edit) {
  const room = viewportFor(model, edit.rotation).width - edit.x - 2;
  return { ...edit, text: ui.ocrText.value.replace(/[^\S\n]+/g, " "),
    face: readCorrectionFace(), size: readTextSize(edit), color: ui.correctionColor.value,
    underline: ui.correctionUnderline.checked, maxWidth: Math.max(1, Math.min(edit.maxWidth ?? 360, room)) };
}

function updateCorrectionPreview() {
  if (!pendingEdit) return;
  const { model, edit } = pendingEdit;
  const article = ui.ocrPanel.parentElement;
  const base = viewportFor(model);
  const original = viewportFor(model, edit.rotation);
  const scale = article.getBoundingClientRect().width / base.width;
  const placed = base.convertToViewportPoint(...original.convertToPdfPoint(edit.x, edit.y));
  const anchorX = placed[0] * scale;
  const anchorY = placed[1] * scale;
  const formatted = !ui.correctionStyle.hidden;
  const face = formatted ? readCorrectionFace() : { ...defaultCorrectionFace, italic: edit.type === "signature" };
  const fontSize = formatted ? readTextSize(edit) : edit.size ?? 13;
  const size = fontSize * scale;
  const baseline = (edit.baseline ?? edit.y + fontSize) - edit.y;
  const color = formatted ? ui.correctionColor.value : textColor(edit);
  ui.ocrText.style.font = `${face.italic ? "italic" : "normal"} ${face.bold ? 700 : 400} ${size}px/1.2 ${cssFontFamily(face)}`;
  ui.ocrText.style.color = color;
  ui.ocrText.style.textDecoration = formatted && ui.correctionUnderline.checked ? "underline" : "none";
  if (edit.type === "text") {
    const { width, height } = textBounds(readInlineText(model, edit));
    const [a, b, c, d] = editMatrix(original, base);
    Object.assign(ui.inlineTextBox.style, {
      left: `${anchorX}px`, top: `${anchorY}px`, width: `${width * scale}px`,
      height: `${Math.min(height, original.height - edit.y) * scale}px`, transform: `matrix(${a},${b},${c},${d},0,0)`
    });
    Object.assign(ui.ocrText.style, { left: "0", top: "0", width: "100%", height: "100%" });
    ui.inlineEditMask.hidden = true;
    positionInlineToolbar(article, ui.inlineTextBox);
    return;
  }
  const note = edit.type === "comment";
  const width = Math.min(base.width * scale - anchorX, (note ? 240 : Math.max(edit.width ?? 0, edit.maxWidth ?? 190)) * scale);
  const left = note ? Math.max(0, Math.min(anchorX, (base.width - 180) * scale)) : Math.max(0, anchorX);
  const top = Math.max(0, edit.type === "revision" && edit.rotation === base.rotation ? anchorY + (baseline - fontSize) * scale : anchorY);
  const boundWidth = note ? Math.min(240 * scale, base.width * scale - left) : width;
  Object.assign(ui.ocrText.style, { left: `${left}px`, top: `${top}px`, width: `${Math.max(12, boundWidth)}px`,
    height: `${note ? Math.max(46, 3.6 * size) : Math.max(12, 1.3 * size)}px` });
  ui.inlineEditMask.hidden = edit.type !== "revision" || edit.rotation !== base.rotation;
  if (!ui.inlineEditMask.hidden) {
    Object.assign(ui.inlineEditMask.style, { width: `${edit.width * scale}px`, height: `${edit.height * scale}px`,
      left: `${anchorX}px`, top: `${anchorY}px`, background: edit.background ?? "#fff" });
  }
  positionInlineToolbar(article, ui.ocrText);
}

function positionInlineToolbar(article, field) {
  const stage = ui.pdfStage.getBoundingClientRect();
  const page = article.getBoundingClientRect();
  const box = field.getBoundingClientRect();
  const left = box.left - page.left;
  const top = box.top - page.top;
  const visibleLeft = Math.max(0, stage.left + 6 - page.left);
  const visibleRight = Math.min(page.width, stage.left + ui.pdfStage.clientWidth - 6 - page.left);
  const toolbar = ui.inlineToolbar;
  toolbar.style.maxWidth = `${Math.max(120, visibleRight - visibleLeft)}px`;
  toolbar.style.left = `${Math.max(visibleLeft, Math.min(left, visibleRight - toolbar.offsetWidth))}px`;
  const above = top - toolbar.offsetHeight - 5;
  const below = top + box.height + 5;
  const visibleTop = Math.max(0, stage.top + 4 - page.top);
  const visibleBottom = Math.min(page.height, stage.top + ui.pdfStage.clientHeight - 4 - page.top);
  toolbar.style.top = `${above >= visibleTop ? above : Math.max(visibleTop, Math.min(below, visibleBottom - toolbar.offsetHeight))}px`;
}

function readTextSize(edit) {
  return Math.max(4, Math.min(144, Number(ui.correctionSize.value) || edit.size || 13));
}

async function reviseText(model, viewport, point) {
  const pdfPage = originals[model.source].pages[model.index];
  const content = await pdfPage.getTextContent();
  if (pages[activeIndex()] !== model || model.rotation !== viewport.rotation || tool !== "revise" || busy) return;
  const candidates = [];
  for (const [sourceKey, item] of content.items.entries()) {
    if (!item.str?.trim()) continue;
    const [a, b, , d, x, baseline] = pdfjsLib.Util.transform(viewport.transform, item.transform);
    if (a <= 0 || Math.abs(b) > 0.1) continue;
    const size = Math.abs(d);
    const style = content.styles[item.fontName];
    const width = item.width * Math.hypot(...viewport.transform.slice(0, 2));
    const y = baseline - Math.max(0.85, style?.ascent ?? 0.85) * size;
    if (width < 2 || size <= 0) continue;
    candidates.push({ sourceKey, item, style, x, y, baseline, width, size });
  }
  const block = candidates.find(({ x, y, baseline, width, size }) =>
    point.x >= x - 1 && point.x <= x + width + 1 && point.y >= y && point.y <= baseline + size * 0.27);
  if (block) {
    const { sourceKey, item, style, x, y, baseline, width, size } = block;
    const old = model.edits.find(edit => edit.type === "revision" && edit.sourceKey === sourceKey && edit.rotation === model.rotation);
    if (old) {
      showEdit(model, old, "Corregir texto", old.text);
      return;
    }
    const right = candidates.reduce((edge, candidate) => candidate.x >= x + width - 0.5 &&
      Math.abs(candidate.baseline - baseline) <= size * 0.4 ? Math.min(edge, candidate.x - 2) : edge, viewport.width - 3);
    const maxWidth = Math.max(width - 1, right - x);
    const canvas = ui.pdfPages.querySelector(".pdf-page > canvas");
    const sampled = canvas ? sampleTextStyle(canvas, viewport, block) : {};
    const descender = Math.max(0.2, Math.min(0.4, Math.abs(style?.descent ?? 0.2))) * size;
    const height = Math.max(descender, sampled.underline ? sampled.underlineOffset + 1.1 : 0) + baseline - y;
    showEdit(model, { type: "revision", rotation: model.rotation, sourceKey, x, y, baseline,
      width, maxWidth, height, size, ...sampled, face: findCorrectionFace(pdfPage, item, style) }, "Corregir texto", item.str);
    return;
  }
  setHint("No se encontró texto horizontal en este punto. Si es un escaneo, usa OCR y selecciona la zona.");
}

async function recognizeZone(model, viewport, box) {
  if (recognizing) return;
  if (!window.Tesseract) {
    setHint("No se pudo cargar el motor OCR. Revisa tu conexión.");
    return;
  }
  recognizing = true;
  const rotation = model.rotation;
  const isCurrent = () => pages[activeIndex()] === model && rotation === model.rotation && tool === "ocr" && !busy;
  let worker;
  setHint("Preparando el reconocimiento OCR…");
  try {
    const scale = Math.min(4, Math.sqrt(MAX_PIXELS / (box.width * box.height)));
    const canvas = document.createElement("canvas");
    canvas.width = Math.ceil(box.width * scale);
    canvas.height = Math.ceil(box.height * scale);
    const pdfPage = originals[model.source].pages[model.index];
    await pdfPage.render({ canvasContext: canvas.getContext("2d"), viewport: viewport.clone({ scale }),
      transform: [1, 0, 0, 1, -box.x * scale, -box.y * scale] }).promise;
    worker = await window.Tesseract.createWorker("spa+eng", 1, { logger: message => {
      if (isCurrent() && message.status === "recognizing text") setHint(`Reconociendo texto… ${Math.round(message.progress * 100)}%`);
    } });
    await worker.setParameters({ tessedit_pageseg_mode: "7" });
    const { data } = await worker.recognize(canvas);
    if (!isCurrent()) return;
    const text = data.text.trim();
    if (text) {
      showEdit(model, { type: "revision", rotation, ...box, maxWidth: box.width, size: box.height * 0.8 },
        "Corrección visual de la línea reconocida", text);
      setHint("Revisa el texto. La corrección se añadirá en la zona seleccionada.");
    } else setHint("No se reconoció texto. Selecciona una línea con mayor contraste.");
  } catch (error) {
    console.error(error);
    if (isCurrent()) setHint("No se pudo completar el OCR. Revisa la conexión y vuelve a intentarlo.");
  } finally {
    recognizing = false;
    if (worker) await worker.terminate().catch(console.error);
  }
}

function clearSnapshot() {
  snapshotRevision++;
  snapshotBlob = null;
  ui.snapshotActions.hidden = true;
}

async function captureZone(model, viewport, box) {
  if (!originals[model.source].canCopy) {
    setHint("Este PDF restringe la copia de contenido.");
    return;
  }
  clearSnapshot();
  const revision = snapshotRevision;
  const current = () => revision === snapshotRevision && pages[activeIndex()] === model;
  const buffer = captureZoneImage(model, viewport, box);
  const copying = navigator.clipboard?.write && typeof ClipboardItem === "function"
    ? navigator.clipboard.write([new ClipboardItem({ "image/png": buffer })]).then(() => true, () => false)
    : Promise.resolve(false);
  try {
    const [blob, copied] = await Promise.all([buffer, copying]);
    if (!current()) return;
    snapshotBlob = blob;
    ui.snapshotActions.hidden = false;
    ui.copySnapshot.hidden = !navigator.clipboard?.write || typeof ClipboardItem !== "function";
    setHint(copied ? "Imagen copiada. Puedes pegarla o descargarla como PNG." : "Captura lista. Puedes copiarla o descargarla como PNG.");
  } catch (error) {
    console.error(error);
    if (current()) setHint("No se pudo capturar esa zona.");
  }
}

async function captureZoneImage(model, viewport, box, maxScale = 3) {
  const scale = Math.min(maxScale, Math.sqrt(MAX_PIXELS / (box.width * box.height)));
  const canvas = document.createElement("canvas");
  canvas.width = Math.ceil(box.width * scale);
  canvas.height = Math.ceil(box.height * scale);
  const context = canvas.getContext("2d", { alpha: false });
  const pdfPage = originals[model.source].pages[model.index];
  await pdfPage.render({ canvasContext: context, viewport: viewport.clone({ scale }),
    transform: [1, 0, 0, 1, -box.x * scale, -box.y * scale] }).promise;
  if (model.edits.length) {
    const layer = svg("svg", { xmlns: "http://www.w3.org/2000/svg", width: canvas.width, height: canvas.height,
      viewBox: `${box.x} ${box.y} ${canvas.width / scale} ${canvas.height / scale}` });
    renderOverlay(layer, model, viewport);
    const fontStyles = await pdfFonts.svgStyles(model.edits.filter(edit => edit.face).map(edit => edit.face));
    if (fontStyles) {
      const style = svg("style", {});
      style.textContent = fontStyles;
      layer.prepend(style);
    }
    const url = URL.createObjectURL(new Blob([new XMLSerializer().serializeToString(layer)], { type: "image/svg+xml;charset=utf-8" }));
    try {
      const graphic = new Image();
      graphic.src = url;
      await graphic.decode();
      context.drawImage(graphic, 0, 0);
    } finally {
      URL.revokeObjectURL(url);
    }
  }
  return new Promise((resolve, reject) => canvas.toBlob(blob => blob ? resolve(blob) : reject(Error("Captura vacía")), "image/png"));
}

function eraseZone(layer, model, viewport, box) {
  const canvas = layer.parentElement.querySelector("canvas");
  if (!canvas) return;
  try {
    const image = buildBackgroundPatch(canvas, viewport, box);
    if (!image) {
      setHint("Deja un margen de fondo alrededor del área y vuelve a intentarlo.");
      return;
    }
    addEdit(model, { type: "area-eraser", rotation: viewport.rotation, ...box, image });
    setHint("Área borrada. Puedes usar Deshacer o seleccionar otra área.");
  } catch (error) {
    console.error(error);
    setHint("No se pudo borrar el área. Prueba con una selección más pequeña.");
  }
}

function attachOverlay(layer, model, viewport) {
  let gesture;
  layer.addEventListener("pointerdown", event => {
    if (busy || gesture || event.button !== 0) return;
    const group = event.target.closest("[data-mark]");
    const edit = group && model.edits[Number(group.dataset.mark)];
    if (edit?.type === "text" && ["select", "text"].includes(tool)) {
      event.preventDefault();
      showEdit(model, edit, "Editar texto añadido", edit.text);
      return;
    }
    if (tool === "eraser" && edit && shapeTools.includes(edit.type)) {
      changeMark(edit, model, null);
      return;
    }
    if (tool === "pan" || (tool === "select" && edit)) {
      event.preventDefault();
      if (edit && tool === "select") setSelectedMark(edit);
      if (tool === "select" && edit.type === "area-eraser") return;
      layer.setPointerCapture(event.pointerId);
      gesture = { type: tool, pointer: event.pointerId, clientX: event.clientX, clientY: event.clientY,
        left: ui.pdfStage.scrollLeft, top: ui.pdfStage.scrollTop, group, edit,
        transform: group?.getAttribute("transform") };
      return;
    }
    if (![...markTools, ...shapeTools, ...zoneTools].includes(tool)) return;
    const start = pointIn(event, layer, viewport);
    const preview = svg("g", { class: "annotation-preview" });
    layer.append(preview);
    layer.setPointerCapture(event.pointerId);
    gesture = { start, points: [start], type: tool, preview, pointer: event.pointerId };
  });
  layer.addEventListener("pointermove", event => {
    if (gesture?.pointer !== event.pointerId) return;
    if (gesture.type === "pan") {
      ui.pdfStage.scrollLeft = gesture.left + gesture.clientX - event.clientX;
      ui.pdfStage.scrollTop = gesture.top + gesture.clientY - event.clientY;
      return;
    }
    if (gesture.type === "select") {
      const scale = viewport.width / layer.getBoundingClientRect().width;
      gesture.dx = (event.clientX - gesture.clientX) * scale;
      gesture.dy = (event.clientY - gesture.clientY) * scale;
      gesture.group.setAttribute("transform", `translate(${gesture.dx} ${gesture.dy}) ${gesture.transform}`);
      return;
    }
    const point = pointIn(event, layer, viewport);
    const box = between(gesture.start, point);
    gesture.preview.replaceChildren();
    if (zoneTools.includes(gesture.type)) {
      gesture.preview.append(svg("rect", { ...box, fill: "#5b936b33", stroke: "#315f3c", "stroke-dasharray": "4 3" }));
    } else if (gesture.type === "draw") {
      gesture.points.push(point);
      overlayShape(gesture.preview, { type: "draw", points: gesture.points });
    } else overlayShape(gesture.preview, { type: gesture.type, ...box, start: gesture.start, end: point });
  });
  layer.addEventListener("pointerup", event => {
    if (gesture?.pointer !== event.pointerId) return;
    const { start, type, points, preview, edit, group, transform, dx, dy } = gesture;
    gesture = null;
    preview?.remove();
    if (type === "pan") return;
    if (type === "select") {
      group.setAttribute("transform", transform);
      if (tool === "select" && Math.hypot(dx ?? 0, dy ?? 0) > 1) {
        moveMark(edit, model, viewport, dx, dy);
      }
      return;
    }
    if (busy || tool !== type) return;
    const end = pointIn(event, layer, viewport);
    const box = between(start, end);
    if (type === "draw" && points.length > 1) {
      addEdit(model, { type, points, rotation: viewport.rotation });
    } else if (zoneTools.includes(type)) {
      if (box.width > 4 && box.height > 4) {
        if (type === "ocr") recognizeZone(model, viewport, box);
        else if (type === "snapshot") captureZone(model, viewport, box);
        else eraseZone(layer, model, viewport, box);
      }
    } else if (["line", "arrow"].includes(type) ? Math.hypot(box.width, box.height) > 2 : box.width > 2 && box.height > 2) {
      addEdit(model, { type, ...box, start, end, rotation: viewport.rotation });
    }
  });
  layer.addEventListener("pointercancel", () => {
    gesture?.preview?.remove();
    if (gesture?.type === "select") gesture.group.setAttribute("transform", gesture.transform);
    gesture = null;
  });
  layer.addEventListener("click", event => {
    if (busy || pendingEdit?.original?.type === "text") return;
    const point = pointIn(event, layer, viewport);
    if (tool === "revise") reviseText(model, viewport, point).catch(error => {
      console.error(error);
      setHint("No se pudo leer el texto. Puedes probar con OCR.");
    });
    if (tool === "place-signature" && signatureToPlace) {
      const stamp = signatureToPlace;
      const width = Math.min(stamp.kind === "initials" ? 64 : 144, 54 * stamp.ratio, viewport.width);
      const size = stamp.type === "signature-image" ? { width, height: width / stamp.ratio } : {};
      const position = boundedPosition(point, viewport, stamp.type === "signature-image" ? size : { width: 32, height: stamp.size * 1.25 });
      const edit = { ...stamp, ...position, ...size, rotation: viewport.rotation };
      addEdit(model, edit);
      setTool("select");
      setSelectedMark(edit);
    }
    if (formMarks.includes(tool)) addEdit(model, { ...boundedPosition(point, viewport, { width: 16, height: 15 }), type: tool, rotation: viewport.rotation });
    const labels = { text: "Texto para añadir", comment: "Comentario" };
    if (labels[tool]) {
      const maxSize = tool === "text" ? { width: 25, height: 17 } : { width: 19, height: 20 };
      const position = boundedPosition(point, viewport, maxSize);
      showEdit(model, { ...position, type: tool, rotation: viewport.rotation, size: 13,
        maxWidth: Math.min(360, viewport.width - position.x - 4) }, labels[tool]);
    }
  });
}

function boundedPosition(point, viewport, size) {
  return { x: Math.max(0, Math.min(point.x, viewport.width - size.width)),
    y: Math.max(0, Math.min(point.y, viewport.height - size.height)) };
}

function moveMark(edit, model, viewport, dx, dy) {
  const original = viewportFor(model, edit.rotation);
  const offset = editOffset(original, viewport, dx, dy);
  const points = drawingPaths(edit).flat();
  const xs = points.map(point => point.x);
  const ys = points.map(point => point.y);
  const x = points.length ? Math.min(...xs) : edit.x;
  const y = points.length ? Math.min(...ys) : edit.y;
  const size = points.length ? { width: Math.max(...xs) - x, height: Math.max(...ys) - y }
    : { width: edit.width ?? 18, height: edit.height ?? Math.max(18, (edit.size ?? 0) * 1.25) };
  const position = boundedPosition({ x: x + offset.x, y: y + offset.y }, original, size);
  const shift = point => ({ x: point.x + position.x - x, y: point.y + position.y - y });
  const changes = edit.type === "draw" ? { points: edit.points.map(shift) } : shift(edit);
  if (edit.start) changes.start = shift(edit.start);
  if (edit.end) changes.end = shift(edit.end);
  if (edit.baseline !== undefined) changes.baseline = edit.baseline + position.y - y;
  changeMark(edit, model, changes);
}

function editOffset(original, viewport, dx, dy) {
  const [px, py] = original.convertToViewportPoint(...viewport.convertToPdfPoint(dx, dy));
  const [ox, oy] = original.convertToViewportPoint(...viewport.convertToPdfPoint(0, 0));
  return { x: px - ox, y: py - oy };
}

async function drawEdit(output, page, model, edit, fonts) {
  const viewport = viewportFor(model, edit.rotation);
  const point = (x, y) => outputPoint(viewport, x, y);
  const { x, y, width, height, type } = edit;
  const factor = 1 / Math.hypot(...viewport.transform.slice(0, 2));
  const rotation = degrees(edit.rotation);
  if (type === "highlight" || type === "revision") {
    page.drawRectangle({ ...point(x, y + height), rotate: rotation, width: width * factor, height: height * factor,
      color: type === "revision" ? pdfColor(edit.background ?? "#ffffff") : rgb(1, 0.86, 0.15), opacity: type === "revision" ? 1 : 0.42 });
  }
  if (type === "underline" || type === "strike") {
    const lineY = y + height * (type === "underline" ? 1 : 0.55);
    page.drawLine({ start: point(x, lineY), end: point(x + width, lineY), thickness: 1.5 * factor, color: rgb(0.55, 0.19, 0.15) });
  }
  for (const path of drawingPaths(edit)) {
    for (let index = 1; index < path.length; index++) {
      const from = path[index - 1];
      const to = path[index];
      if (from.x === to.x && from.y === to.y) continue;
      page.drawLine({ start: point(from.x, from.y), end: point(to.x, to.y), thickness: 2 * factor, color: rgb(0.46, 0.32, 0.19) });
    }
  }
  if (type === "dot") page.drawCircle({ ...point(x + 4, y + 4), size: 3 * factor, color: rgb(0.46, 0.32, 0.19) });
  if (type === "signature-image") {
    const image = await output.embedPng(edit.image);
    page.drawImage(image, { ...point(x, y + height), width: width * factor, height: height * factor, rotate: rotation });
  }
  if (type === "comment") {
    const first = point(x, y);
    const last = point(x + 18, y + 18);
    const note = output.context.obj({
      Type: PDFName.of("Annot"), Subtype: PDFName.of("Text"), Name: PDFName.of("Comment"),
      P: page.ref, Rect: [Math.min(first.x, last.x), Math.min(first.y, last.y), Math.max(first.x, last.x), Math.max(first.y, last.y)],
      Contents: PDFHexString.fromText(edit.text), C: [0.92, 0.76, 0.37]
    });
    page.node.addAnnot(output.context.register(note));
  }
  if (["revision", "text"].includes(type) && edit.text) {
    const face = edit.face ?? defaultCorrectionFace;
    const font = fonts[exportedFontKey(face)];
    const size = edit.size * factor;
    const color = pdfColor(textColor(edit));
    const fontKey = page.node.newFontDictionary(font.name, font.ref);
    for (const [index, text] of editLines(edit).entries()) {
      if (!text) continue;
      const baseY = (edit.baseline ?? y + edit.size) + index * edit.size * 1.2;
      const baseline = point(x, baseY);
      const direction = point(x + 1, baseY);
      const cos = (direction.x - baseline.x) / factor;
      const sin = (direction.y - baseline.y) / factor;
      const naturalWidth = font.widthOfTextAtSize(text, size);
      const useWidth = Math.min(naturalWidth, Math.max(1, edit.maxWidth ?? viewport.width - x) * factor);
      page.pushOperators(pushGraphicsState(), beginText(), setFillingColor(color),
        setFontAndSize(fontKey, size), setCharacterSqueeze(100 * useWidth / naturalWidth),
        setTextMatrix(cos, sin, -sin, cos, baseline.x, baseline.y), showText(font.encodeText(text)),
        endText(), popGraphicsState());
      if (edit.underline) {
        const underlineY = baseY + lineOffset(edit);
        page.drawLine({ start: point(x, underlineY), end: point(x + useWidth / factor, underlineY),
          thickness: Math.max(0.55, edit.size * 0.045) * factor, color });
      }
    }
  }
  if (type === "signature") {
    const font = fonts.italic;
    const size = edit.size * factor;
    const textOptions = { ...point(x, y + edit.size), rotate: rotation, font, size,
      color: rgb(0.19, 0.37, 0.24) };
    const available = (viewport.width - x) * factor;
    const measured = font.widthOfTextAtSize(edit.text, size);
    page.drawText(edit.text, { ...textOptions, size: Math.min(size, size * Math.max(1, available) / measured) });
  }
}

function exportedFontKey(face) {
  return pdfFonts.record(face)?.id ??
    (correctionFaces[face.family] ?? correctionFaces.sans).pdf[Number(face.bold) + 2 * Number(face.italic)];
}

async function buildPdf(models) {
  const output = await PDFDocument.create();
  const fonts = { italic: await output.embedFont(StandardFonts.HelveticaOblique) };
  const lastErasures = new Map(models.map(model => [model.id, model.edits.findLastIndex(edit => edit.type === "area-eraser")]));
  for (const model of models) {
    for (const edit of model.edits) {
      if (!["revision", "text"].includes(edit.type)) continue;
      const face = edit.face ?? defaultCorrectionFace;
      const name = exportedFontKey(face);
      if (fonts[name]) continue;
      const record = pdfFonts.record(face);
      if (record) {
        const { kit, data, subset } = record.ready;
        output.registerFontkit(kit);
        fonts[name] = await output.embedFont(data, { subset });
      } else fonts[name] = await output.embedFont(name);
    }
  }
  const copied = new Map();
  const bySource = new Map();
  for (const model of models) {
    if (lastErasures.get(model.id) >= 0) continue;
    if (!bySource.has(model.source)) bySource.set(model.source, []);
    bySource.get(model.source).push(model);
  }
  for (const [sourceIndex, group] of bySource) {
    const copies = await output.copyPages(originals[sourceIndex].pdfLib, group.map(model => model.index));
    group.forEach((model, index) => copied.set(model.id, copies[index]));
  }
  for (const model of models) {
    const lastErasure = lastErasures.get(model.id);
    const page = lastErasure < 0 ? output.addPage(copied.get(model.id))
      : await flattenErasedPage(output, model, lastErasure);
    page.setRotation(degrees(model.rotation));
    for (const edit of model.edits.slice(lastErasure + 1)) await drawEdit(output, page, model, edit, fonts);
  }
  return output.save();
}

async function flattenErasedPage(output, model, lastErasure) {
  const viewport = viewportFor(model);
  const { width, height } = viewport;
  const original = originals[model.source].pdfLib.getPage(model.index);
  const media = original.getMediaBox();
  const crop = original.getCropBox();
  const page = output.addPage([media.width, media.height]);
  page.setMediaBox(media.x, media.y, media.width, media.height);
  page.setCropBox(crop.x, crop.y, crop.width, crop.height);
  const userUnit = originals[model.source].pages[model.index].userUnit;
  if (userUnit > 0 && userUnit !== 1) page.node.set(PDFName.of("UserUnit"), output.context.obj(userUnit));
  // Embed the rendered, edited pixels instead of copying the original page resources.
  const flattened = { ...model, edits: model.edits.slice(0, lastErasure + 1) };
  const image = await captureZoneImage(flattened, viewport, { x: 0, y: 0, width, height }, 300 / 72);
  const png = await output.embedPng(await image.arrayBuffer());
  const factor = 1 / Math.hypot(...viewport.transform.slice(0, 2));
  page.drawImage(png, { ...outputPoint(viewport, 0, height), width: width * factor, height: height * factor,
    rotate: degrees(model.rotation) });
  return page;
}

async function exportPdf(models = pages, name = "lincuna-lote-editado.pdf") {
  if (busy || !models.length) return;
  if (pendingEdit?.dirty && !commitInlineEdit()) return;
  busy = true;
  ui.exportPdfButton.disabled = true;
  ui.resetBatchButton.disabled = true;
  ui.pdfInput.disabled = true;
  ui.exportPdfButton.textContent = "Exportando…";
  closeEdit();
  try {
    download(await buildPdf(models), name);
    returnToStart("PDF exportado. Selecciona o arrastra archivos para empezar otro lote.");
  } catch (error) {
    console.error(error);
    setHint("No se pudo exportar el PDF. El lote sigue abierto.");
  } finally {
    busy = false;
    ui.pdfInput.disabled = false;
    ui.exportPdfButton.disabled = false;
    ui.resetBatchButton.disabled = false;
    ui.exportPdfButton.textContent = "Exportar PDF";
  }
}

ui.pdfInput.addEventListener("change", event => loadFiles(event.target.files));
ui.addPdfButton.onclick = () => { if (!busy) ui.appendPdfInput.click(); };
ui.appendPdfInput.addEventListener("change", event => loadFiles(event.target.files, true));
for (const type of ["dragenter", "dragover", "dragleave", "drop"]) {
  ui.pdfEditor.addEventListener(type, event => {
    if (!event.dataTransfer.types.includes("Files")) return;
    event.preventDefault();
    if (type === "dragleave" && ui.pdfEditor.contains(event.relatedTarget)) return;
    ui.pagesPanel.classList.toggle("is-file-target", !busy && (type === "dragenter" || type === "dragover"));
    if (type === "drop") loadFiles(event.dataTransfer.files, true);
  });
}
for (const type of ["dragenter", "dragover", "dragleave", "drop"]) {
  ui.dropzone.addEventListener(type, event => {
    event.preventDefault();
    ui.dropzone.classList.toggle("is-dragging", type === "dragenter" || type === "dragover");
    if (type === "drop") loadFiles(event.dataTransfer.files);
  });
}
const quickVariants = {
  select: "M5 3l14 11-7 1-3 6L5 3Z",
  underline: "M7 4v6a5 5 0 0 0 10 0V4M5 20h14",
  strike: "M17 6c-2-4-10-3-10 1 0 4 10 2 10 7 0 4-8 5-11 2M4 11h16",
  line: "M4 20 20 4",
  arrow: "M4 20 20 4M12 4h8v8",
  rectangle: "M4 6h16v12H4z",
  ellipse: "M3 12a9 6 0 1 0 18 0 9 6 0 1 0-18 0",
  eraser: "m5 11 8-8a2 2 0 0 1 3 0l5 5-10 10H7l-3-3a3 3 0 0 1 1-4Zm4-3 7 7M12 18h8",
  check: "m4 12 5 5L20 6",
  cross: "m6 6 12 12M18 6 6 18",
  dot: "M12 10a2 2 0 1 0 0 4 2 2 0 1 0 0-4"
};
const quickIcons = new Map();

function updateQuickButton(group) {
  const primary = group.parentElement.querySelector(".quick-primary");
  if (!primary) return;
  const current = group.dataset.currentTool ?? group.dataset.quickDefault;
  const label = group.querySelector(`[data-editor-tool="${current}"]`)?.textContent ?? "Añadir firma";
  primary.title = label;
  primary.setAttribute("aria-label", label);
  const icon = quickIcons.get(group).cloneNode(true);
  if (quickVariants[current]) icon.replaceChildren(svg("path", { d: quickVariants[current] }));
  primary.replaceChildren(icon);
}

for (const button of toolButtons) button.addEventListener("click", () => setTool(button.dataset.editorTool));
for (const group of quickTools) {
  const disclosure = group.querySelector("summary");
  quickIcons.set(group, disclosure.querySelector("svg"));
  disclosure.replaceChildren();
  const frame = document.createElement("div");
  frame.className = "quick-control";
  group.before(frame);
  const primary = Object.assign(document.createElement("button"), { type: "button", className: "quick-primary" });
  frame.append(primary, group);
  primary.onclick = () => {
    const current = group.dataset.currentTool ?? group.dataset.quickDefault;
    if (current === "signature") ui.addSignature.click();
    else setTool(current);
  };
  updateQuickButton(group);
  disclosure.addEventListener("click", () => {
    for (const other of quickTools) if (other !== group) other.open = false;
  });
  group.querySelector(".quick-menu").addEventListener("click", event => {
    if (event.target.closest("button")) group.open = false;
  });
}
document.addEventListener("pointerdown", event => {
  const reset = event.target.closest?.("#resetBatchButton, #resetBatchDialog");
  if (pendingEdit && !reset && !ui.ocrPanel.contains(event.target)) {
    if (pendingEdit.dirty) {
      if (!commitInlineEdit()) {
        event.preventDefault();
        event.stopPropagation();
        return;
      }
    } else closeEdit();
  }
  if (!ui.extraExport.contains(event.target)) ui.extraExport.open = false;
  for (const group of quickTools) if (!group.contains(event.target)) group.open = false;
  if (event.target.closest?.(".pdf-text-layer")) {
    setSelectedMark(null);
    clearSelectedText();
    ui.commentsPanel.hidden = true;
  }
}, true);
document.addEventListener("keydown", event => {
  if (ui.pdfEditor.hidden || ui.signatureDialog.open || ui.suggestionDialog.open || ui.resetBatchDialog.open ||
      ui.splitDialog.open || ui.excelDialog.open) return;
  const openMenu = quickTools.find(group => group.open);
  if (event.key === "Escape") {
    if (openMenu) {
      openMenu.open = false;
      openMenu.querySelector("summary").focus();
    } else if (ui.extraExport.open) {
      ui.extraExport.open = false;
      ui.extraExport.querySelector("summary").focus();
    } else if (!ui.ocrPanel.hidden) closeEdit();
    else setTool("pan");
  } else if (event.key === "Delete" && selectedMark && !event.target.closest?.("input, textarea, select, [contenteditable]")) {
    ui.deleteMark.click();
  }
});
configureSignature(ui, edit => {
  setTool("place-signature");
  signatureToPlace = edit;
});
document.addEventListener("selectionchange", captureSelectedText);
document.addEventListener("pointerup", event => {
  if (busy || !markTools.includes(tool) || !event.target.closest?.(".pdf-text-layer")) return;
  const type = tool;
  requestAnimationFrame(() => {
    if (tool !== type || busy) return;
    const selection = readSelectedText();
    if (!selection) return;
    window.getSelection()?.removeAllRanges();
    const { model, rotation, boxes } = selection;
    appendEdits(model, boxes.map(box => ({ ...box, type, rotation })));
    setHint("Marca aplicada al texto seleccionado.");
  });
});
ui.copySnapshot.onclick = async () => {
  if (!snapshotBlob) return;
  try {
    await navigator.clipboard.write([new ClipboardItem({ "image/png": snapshotBlob })]);
    setHint("Imagen copiada al portapapeles.");
  } catch {
    setHint("El navegador no permitió copiar. Puedes descargar el PNG.");
  }
};
ui.downloadSnapshot.onclick = () => { if (snapshotBlob) download(snapshotBlob, "lincuna-captura.png", "image/png"); };
ui.closeSnapshot.onclick = () => { clearSnapshot(); setHint(); };
for (const button of ui.selectionActions.querySelectorAll("[data-selection-action]")) {
  button.addEventListener("pointerdown", event => event.preventDefault());
  button.addEventListener("click", () => {
    if (busy || !selectedText) return;
    const { model, rotation, boxes } = selectedText;
    const type = button.dataset.selectionAction;
    clearSelectedText();
    window.getSelection()?.removeAllRanges();
    if (type === "comment") {
      const box = boxes[0];
      const position = boundedPosition({ x: box.x + box.width + 3, y: box.y }, viewportFor(model), { width: 19, height: 20 });
      showEdit(model, { ...position, type, rotation }, "Comentario sobre la selección");
    } else {
      appendEdits(model, boxes.map(box => ({ ...box, type, rotation })));
      setHint("Marca aplicada al texto seleccionado.");
    }
  });
}

ui.showComments.onclick = async () => {
  const model = pages[activeIndex()];
  if (!model || busy) return;
  setTool("select");
  const list = ui.commentsPanel;
  const annotations = await originals[model.source].pages[model.index].getAnnotations().catch(() => []);
  if (pages[activeIndex()] !== model || tool !== "select") return;
  list.replaceChildren();
  for (const edit of model.edits.filter(edit => edit.type === "comment")) {
    const button = Object.assign(document.createElement("button"), { type: "button", textContent: edit.text });
    button.onclick = () => { setSelectedMark(edit); list.hidden = true; };
    list.append(button);
  }
  for (const annotation of annotations) {
    if (annotation.subtype !== "Text" || !annotation.contentsObj?.str) continue;
    list.append(Object.assign(document.createElement("span"), { textContent: annotation.contentsObj.str }));
  }
  if (!list.childElementCount) list.textContent = "Esta página todavía no tiene comentarios.";
  list.hidden = false;
};

ui.editMark.onclick = () => {
  if (busy || !selectedMark) return;
  showEdit(pages[activeIndex()], selectedMark, "Editar anotación", selectedMark.text);
};
ui.deleteMark.onclick = () => {
  if (busy || !selectedMark) return;
  closeEdit();
  changeMark(selectedMark, pages[activeIndex()], null);
};
function resizeMark(scale) {
  if (busy || !selectedMark) return;
  const model = pages[activeIndex()];
  const viewport = viewportFor(model, selectedMark.rotation);
  if (selectedMark.type === "signature-image") {
    const { width, height, x, y } = selectedMark;
    const fit = Math.min(scale, (viewport.width - x) / width, (viewport.height - y) / height);
    if (width * fit >= 5 && height * fit >= 3) changeMark(selectedMark, model, { width: width * fit, height: height * fit });
  } else {
    const size = Math.min(72, viewport.height - selectedMark.y, Math.max(6, selectedMark.size * scale));
    changeMark(selectedMark, model, { size });
  }
}
ui.smallerMark.onclick = () => resizeMark(0.85);
ui.largerMark.onclick = () => resizeMark(1 / 0.85);
ui.editPdfButton.onclick = () => setTool(tool === "revise" ? "pan" : "revise");
ui.prevPage.onclick = () => selectPage(pages[activeIndex() - 1]?.id);
ui.nextPage.onclick = () => selectPage(pages[activeIndex() + 1]?.id);
ui.zoomOut.onclick = () => changeZoom(1 / 1.25);
ui.zoomIn.onclick = () => changeZoom(1.25);
ui.fitPage.onclick = () => { manualZoom = null; renderPage(); };
ui.rotateLeft.onclick = () => rotatePage(-90);
ui.rotatePageButton.onclick = () => rotatePage(90);
ui.moveEarlier.onclick = () => movePage(activeIndex(), activeIndex() - 1);
ui.moveLater.onclick = () => movePage(activeIndex(), activeIndex() + 1);
ui.removePage.onclick = removePage;
ui.undoButton.onclick = () => restore(undo, redo);
ui.redoButton.onclick = () => restore(redo, undo);
ui.exportPdfButton.onclick = () => exportPdf();
ui.resetBatchButton.onclick = () => {
  if (busy || !pages.length) return;
  if (!undo.length && !pendingEdit?.dirty) {
    returnToStart("Selecciona o arrastra los PDF para empezar otro lote.");
    return;
  }
  ui.resetBatchDialog.returnValue = "";
  ui.resetBatchDialog.showModal();
};
ui.resetBatchDialog.addEventListener("close", () => {
  if (ui.resetBatchDialog.returnValue === "restart" && !busy) {
    returnToStart("Lote reiniciado. Selecciona o arrastra otros PDF.");
  }
});
ui.cancelEdit.onclick = () => { closeEdit(); setHint(); };
function changeInlineTextSize(factor) {
  if (busy || pendingEdit?.edit.type !== "text") return;
  const size = Math.round(readTextSize(pendingEdit.edit) * factor * 10) / 10;
  ui.correctionSize.value = Math.max(4, Math.min(144, size));
  pendingEdit.dirty = true;
  updateCorrectionPreview();
  ui.ocrText.focus({ preventScroll: true });
}

ui.decreaseInlineText.onclick = () => changeInlineTextSize(.85);
ui.increaseInlineText.onclick = () => changeInlineTextSize(1 / .85);
ui.deleteInlineText.onclick = () => {
  if (busy || pendingEdit?.edit.type !== "text") return;
  const { model, original } = pendingEdit;
  closeEdit();
  if (original) changeMark(original, model, null);
  setTool("select");
  setHint("Texto eliminado.");
};

function moveInlineText(origin, dx, dy) {
  const { model } = pendingEdit;
  const base = viewportFor(model);
  const original = viewportFor(model, origin.rotation);
  const scale = base.width / ui.ocrPanel.parentElement.getBoundingClientRect().width;
  const offset = editOffset(original, base, dx * scale, dy * scale);
  const size = textBounds(readInlineText(model, origin));
  const position = boundedPosition({ x: origin.x + offset.x, y: origin.y + offset.y }, original, size);
  pendingEdit.edit = { ...origin, ...position };
  updateCorrectionPreview();
  return Math.hypot(position.x - origin.x, position.y - origin.y) > .5;
}

ui.inlineTextFrame.addEventListener("pointerdown", event => {
  if (busy || pendingEdit?.edit.type !== "text" || event.button !== 0 || inlineTextDrag) return;
  event.preventDefault();
  ui.inlineTextFrame.setPointerCapture(event.pointerId);
  inlineTextDrag = { pointer: event.pointerId, x: event.clientX, y: event.clientY,
    origin: pendingEdit.edit, dirty: pendingEdit.dirty };
});
ui.inlineTextFrame.addEventListener("pointermove", event => {
  const drag = inlineTextDrag;
  if (drag?.pointer !== event.pointerId) return;
  const moved = moveInlineText(drag.origin, event.clientX - drag.x, event.clientY - drag.y);
  pendingEdit.dirty = drag.dirty || moved;
});
ui.inlineTextFrame.addEventListener("pointerup", event => {
  if (inlineTextDrag?.pointer !== event.pointerId) return;
  const drag = inlineTextDrag;
  inlineTextDrag = null;
  const moved = moveInlineText(drag.origin, event.clientX - drag.x, event.clientY - drag.y);
  pendingEdit.dirty = drag.dirty || moved;
  if (moved && ui.ocrText.value.trim()) commitInlineEdit();
});
ui.inlineTextFrame.addEventListener("lostpointercapture", event => {
  if (inlineTextDrag?.pointer !== event.pointerId) return;
  pendingEdit.edit = inlineTextDrag.origin;
  pendingEdit.dirty = inlineTextDrag.dirty;
  inlineTextDrag = null;
  updateCorrectionPreview();
});
ui.moveInlineText.addEventListener("keydown", event => {
  const offset = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[event.key];
  if (!offset || busy || pendingEdit?.edit.type !== "text") return;
  event.preventDefault();
  const step = event.shiftKey ? 12 : 2;
  if (moveInlineText(pendingEdit.edit, offset[0] * step, offset[1] * step)) pendingEdit.dirty = true;
});

ui.ocrPanel.addEventListener("input", () => {
  if (pendingEdit) pendingEdit.dirty = true;
  updateCorrectionPreview();
});
ui.ocrPanel.addEventListener("keydown", event => {
  if (event.key === "Enter" && (event.ctrlKey || event.metaKey)) {
    event.preventDefault();
    ui.ocrPanel.requestSubmit();
  }
});
ui.pdfStage.addEventListener("scroll", () => { if (pendingEdit) updateCorrectionPreview(); }, { passive: true });
ui.ocrPanel.addEventListener("submit", event => {
  event.preventDefault();
  commitInlineEdit();
});

function commitInlineEdit() {
  if (busy || !pendingEdit || pages[activeIndex()] !== pendingEdit.model) return false;
  if (pendingEdit.fontLoading) return false;
  const { model, edit, original } = pendingEdit;
  const inputText = ui.ocrText.value.trim();
  const text = ["text", "comment"].includes(edit.type) ? inputText : inputText.replace(/\s+/g, " ");
  if (!text && edit.type !== "revision") {
    closeEdit();
    return true;
  }
  if (edit.type !== "comment") {
    const face = ui.correctionStyle.hidden ? defaultCorrectionFace : readCorrectionFace();
    const custom = pdfFonts.record(face);
    const printable = text.replace(/\s/g, " ");
    const missing = custom && [...printable].find(character => !custom.ready.parsed.hasGlyphForCodePoint(character.codePointAt(0)));
    if (missing || (!custom && !isLatinText(printable))) {
      if (missing) setFontStatus(`La fuente elegida no contiene «${missing}». Elige otra fuente para ese carácter.`);
      else setHint("Usa caracteres latinos para el texto sobre la página. Las notas admiten otros alfabetos.");
      ui.ocrText.focus({ preventScroll: true });
      return false;
    }
  }
  const updated = edit.type === "text" ? { ...readInlineText(model, edit), text: text.replace(/[^\S\n]+/g, " ") }
    : { ...edit, text };
  if (edit.type === "revision") {
    updated.face = readCorrectionFace();
    updated.color = ui.correctionColor.value;
    updated.size = readTextSize(edit);
    updated.underline = ui.correctionUnderline.checked;
    if (edit.size !== updated.size) delete updated.underlineOffset;
  }
  if (updated.type === "text") {
    const remaining = viewportFor(model, edit.rotation).height - edit.y;
    if (updated.size * (editLines(updated).length - 1) * 1.2 + updated.size * 1.18 > remaining) {
      setHint("El texto excede el espacio de la hoja. Reduce el tamaño o acorta el texto.");
      return false;
    }
  }
  closeEdit();
  if (original) changeMark(original, model, updated);
  else addEdit(model, updated);
  if (edit.type === "text") setTool("select");
  setHint(edit.type === "revision" ? "Corrección visual aplicada. El texto original sigue en el archivo." : "Cambio aplicado.");
  return true;
}

function scheduleRender() {
  cancelAnimationFrame(resizeFrame);
  resizeFrame = requestAnimationFrame(() => {
    if (lastDensity !== (window.devicePixelRatio || 1) || lastViewportWidth !== ui.pdfStage.clientWidth) renderPage();
  });
}
let stageWidth;
new ResizeObserver(() => {
  if (stageWidth === ui.pdfStage.clientWidth) return;
  stageWidth = ui.pdfStage.clientWidth;
  scheduleRender();
}).observe(ui.pdfStage);
window.addEventListener("resize", scheduleRender);

const openSplitDialog = configurePdfSplit(ui, {
  download,
  async buildParts(groups) {
    if (busy) throw Error("Hay otra operación en curso.");
    busy = true;
    try {
      const parts = [];
      for (const { name, pageIndices } of groups) {
        const bytes = await buildPdf(pageIndices.map(index => pages[index]));
        parts.push({ name, bytes });
      }
      return parts;
    } finally {
      busy = false;
    }
  }
});
ui.splitBatchButton.onclick = () => {
  if (busy || (pendingEdit?.dirty && !commitInlineEdit())) return;
  ui.extraExport.open = false;
  openSplitDialog(pages.length);
};

const pdfExcel = configurePdfExcel(ui, {
  download, transform: pdfjsLib.Util.transform, ops: pdfjsLib.OPS,
  sourceId: index => pages[index].source,
  source(index) {
    const model = pages[index];
    const source = originals[model.source];
    return { pdfPage: source.pages[model.index], viewport: viewportFor(model), canCopy: source.canCopy };
  }
});
ui.exportExcelButton.onclick = async () => {
  if (busy || !pages.length || (pendingEdit?.dirty && !commitInlineEdit())) return;
  closeEdit();
  ui.extraExport.open = false;
  ui.extraExport.querySelector("summary").focus();
  const batch = new Set(pages.map(model => model.source));
  const base = batch.size === 1 ? originals[batch.values().next().value].file.name.replace(/\.pdf$/i, "") : "lincuna-lote";
  busy = true;
  ui.exportExcelButton.disabled = true;
  ui.excelOptionsButton.disabled = true;
  setHint("Preparando la conversión a Excel…");
  try {
    await pdfExcel.downloadDocument(pages.length, (base || "lincuna") + ".xlsx", setHint);
  } catch (error) {
    console.error(error);
    setHint(error.message?.startsWith("No se pudo") ? error.message : "No se pudo descargar el Excel. Vuelve a intentarlo.");
  } finally {
    busy = false;
    ui.exportExcelButton.disabled = false;
    ui.excelOptionsButton.disabled = false;
  }
};
ui.excelOptionsButton.onclick = () => {
  if (busy || !pages.length || (pendingEdit?.dirty && !commitInlineEdit())) return;
  closeEdit();
  ui.extraExport.open = false;
  pdfExcel.open(pages.length, activeIndex());
};

ui.splitPdfButton.onclick = () => {
  ui.extraExport.open = false;
  const page = pages[activeIndex()];
  if (page) exportPdf([page], "lincuna-pagina-extraida.pdf");
};
ui.exportWordButton.onclick = async () => {
  if (busy || !pages.length) return;
  ui.extraExport.open = false;
  busy = true;
  try {
    const { Document, Paragraph, Packer } = window.docx;
    const sections = [];
    for (const model of pages) {
      const content = await originals[model.source].pages[model.index].getTextContent();
      const lines = content.items.map(item => (item.str ?? "") + (item.hasEOL ? "\n" : " ")).join("").trim().split("\n");
      sections.push({ children: lines.map(text => new Paragraph(text)) });
    }
    download(await Packer.toBlob(new Document({ sections })), "lincuna-texto.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    setHint("Se descargó el texto seleccionable del lote en Word.");
  } catch (error) {
    console.error(error);
    setHint("No se pudo exportar el texto a Word.");
  } finally {
    busy = false;
  }
};

function openSuggestions() { ui.suggestionDialog.showModal(); }
ui.suggestionButton.onclick = ui.suggestionNav.onclick = openSuggestions;
ui.suggestionForm.addEventListener("submit", event => {
  event.preventDefault();
  const text = ui.suggestionText.value.trim();
  const suggestions = JSON.parse(localStorage.getItem("lincunaSuggestions") || "[]");
  suggestions.push({ text, createdAt: new Date().toISOString() });
  localStorage.setItem("lincunaSuggestions", JSON.stringify(suggestions));
  ui.suggestionFeedback.textContent = "Gracias. Tu sugerencia fue guardada en este dispositivo.";
  event.target.reset();
});
window.addEventListener("beforeinstallprompt", event => {
  event.preventDefault();
  ui.installButton.hidden = false;
  ui.installButton.onclick = async () => {
    event.prompt();
    await event.userChoice;
    ui.installButton.hidden = true;
  };
});
if ("serviceWorker" in navigator) window.addEventListener("load", () => navigator.serviceWorker.register("./sw.js"));

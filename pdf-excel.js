import { detectGrid, makeTable, ocrTokens, removeGridFromOcr, spreadsheetValue } from "./table-extraction.js";
import { assembleWorkbook, cleanPageForOcr, extractPageTables, pageAsText } from "./document-tables.js";
import { preparePageLayout, renderPageWorksheet } from "./pdf-layout-excel.js";

const workbookMime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const excelJsUrl = "https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js";
const maxRows = 500;
const maxColumns = 64;
const emptyCell = () => ({ text: "", review: false });

function loadExcelJs() {
  if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
  return new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = excelJsUrl;
    const timer = setTimeout(() => fail(), 15000);
    function fail() {
      clearTimeout(timer);
      script.remove();
      reject(Error("No se pudo cargar el exportador de Excel. Verifica tu conexión e inténtalo de nuevo."));
    }
    script.onerror = fail;
    script.onload = () => {
      clearTimeout(timer);
      if (window.ExcelJS?.Workbook) resolve(window.ExcelJS);
      else fail();
    };
    document.head.append(script);
  });
}

async function renderCrop({ pdfPage, viewport }, region, scale) {
  const canvas = document.createElement("canvas");
  const density = Math.min(scale, Math.sqrt(7_500_000 / (region.width * region.height)));
  canvas.width = Math.max(1, Math.ceil(region.width * density));
  canvas.height = Math.max(1, Math.ceil(region.height * density));
  const x = canvas.width / region.width;
  const y = canvas.height / region.height;
  await pdfPage.render({
    canvasContext: canvas.getContext("2d", { alpha: false, willReadFrequently: true }),
    viewport,
    transform: [x, 0, 0, y, -region.x * x, -region.y * y]
  }).promise;
  return canvas;
}

async function pdfTokens({ pdfPage, viewport }, region, transform, withFont = false) {
  const { items } = await pdfPage.getTextContent();
  return items.flatMap(item => {
    if (!item.str?.trim() || !item.width) return [];
    const [a, b, , , x, baseline] = transform(viewport.transform, item.transform);
    if (Math.abs(b) > Math.abs(a) * .45 || a <= 0) return [];
    const height = item.height || Math.hypot(a, b);
    const y = baseline - height * .83;
    const stride = item.width / item.str.length;
    const font = withFont && pdfPage.commonObjs.has(item.fontName) ? pdfPage.commonObjs.get(item.fontName) : null;
    const bold = font?.bold || /bold|black|heavy/i.test(font?.name ?? "");
    if (y + height / 2 < region.y || y + height / 2 > region.y + region.height) return [];
    return [...item.str.matchAll(/\S+(?:[ \t](?=\S)\S+)*/g)].flatMap(match => {
      const start = x + match.index * stride;
      const width = match[0].length * stride;
      if (start + width / 2 < region.x || start + width / 2 > region.x + region.width) return [];
      return [{ x: start, y, width, height, text: match[0], confidence: 100, bold }];
    });
  });
}

async function readScan(image, region, worker, { wholePage = false } = {}) {
  const context = image.getContext("2d");
  const pixels = context.getImageData(0, 0, image.width, image.height);
  if (wholePage) cleanPageForOcr(context, pixels);
  else {
    const clean = removeGridFromOcr(pixels);
    if (clean) context.putImageData(clean, 0, 0);
  }
  const modes = wholePage ? ["11", "6"] : ["6", "11"];
  let tokens = [];
  for (const mode of modes) {
    await worker.setParameters({ tessedit_pageseg_mode: mode });
    const { data } = await worker.recognize(image, {}, { tsv: true });
    tokens = ocrTokens(data.tsv, region, image.width, image.height);
    if (tokens.length) break;
  }
  return { tokens, pixels };
}

function columnLabel(index) {
  let label = "";
  for (let number = index + 1; number; number = Math.floor((number - 1) / 26)) {
    label = String.fromCharCode(65 + (number - 1) % 26) + label;
  }
  return label;
}

function typedCell(sheet, row, column) {
  if (sheet.rowContext) {
    const text = sheet.rows[row][column].text;
    const format = sheet.rowContext[row]?.[column];
    return sheet.headerRows.has(row) || !format ? { value: text || null }
      : spreadsheetValue(text, format.type, format.heading, format.decimal);
  }
  if (sheet.headers && row === 0) return { value: sheet.rows[row][column].text };
  const header = sheet.headers ? sheet.rows[0][column].text : "";
  return spreadsheetValue(sheet.rows[row][column].text, sheet.types[column], header, sheet.decimal);
}

function sheetName(value, index, used) {
  const base = value.replace(/[\[\]:*?/\\\u0000-\u001f]/g, " ").trim().replace(/^'+|'+$/g, "") || "Tabla " + (index + 1);
  let name = /^history$/i.test(base) ? "History 2" : base.slice(0, 31);
  for (let suffix = 2; used.has(name.toLowerCase()); suffix++) {
    const tail = " (" + suffix + ")";
    name = base.slice(0, 31 - tail.length) + tail;
  }
  used.add(name.toLowerCase());
  return name;
}

async function writeWorkbook(sheets) {
  const { Workbook } = await loadExcelJs();
  const workbook = new Workbook();
  const used = new Set();
  sheets.forEach((sheet, index) => {
    const headerRows = sheet.headerRows ?? new Set(sheet.headers ? [0] : []);
    const leadingHeader = headerRows.values().next().value;
    const options = leadingHeader <= 1 ? { views: [{ state: "frozen", ySplit: leadingHeader + 1 }] } : {};
    const worksheet = workbook.addWorksheet(sheetName(sheet.name, index, used), options);
    sheet.rows.forEach((row, rowIndex) => row.forEach((cell, column) => {
      const target = worksheet.getCell(rowIndex + 1, column + 1);
      const typed = typedCell(sheet, rowIndex, column);
      target.value = typed.value;
      if (typed.format) target.numFmt = typed.format;
      if (cell.text.includes("\n")) {
        target.alignment = { wrapText: true, vertical: "top" };
        const row = worksheet.getRow(rowIndex + 1);
        row.height = Math.max(row.height || 15, 15 * cell.text.split("\n").length);
      }
      if (headerRows.has(rowIndex)) {
        target.font = { bold: true, color: { argb: "FFFFFFFF" } };
        target.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF315F3C" } };
      } else if (cell.review || typed.review) {
        target.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFEAB3" } };
      }
    }));
    sheet.rows.forEach((row, rowIndex) => row.forEach((cell, column) => {
      if (cell.span > 1) worksheet.mergeCells(rowIndex + 1, column + 1, rowIndex + 1, column + cell.span);
    }));
    sheet.types.forEach((_, column) => {
      const longest = Math.max(...sheet.rows.map(row => Math.max(...row[column].text.split("\n").map(line => line.length))));
      worksheet.getColumn(column + 1).width = Math.max(12, Math.min(48, longest + 3));
    });
    if (leadingHeader !== undefined && sheet.filtered !== false && sheet.rows.length > leadingHeader + 1 &&
        !sheet.rows[leadingHeader].some(cell => cell.span > 1)) {
      worksheet.autoFilter = { from: "A" + (leadingHeader + 1), to: columnLabel(sheet.types.length - 1) + sheet.rows.length };
    }
  });
  return workbook.xlsx.writeBuffer();
}

export function configurePdfExcel(ui, { source, sourceId, ops, transform, download }) {
  const sheets = [];
  let sheetIndex = -1;
  let nextSheet = 1;
  let documentPage;
  let region;
  let drag;
  let busy = false;
  let previewId = 0;
  let renderTask;
  let activePage = 0;
  let pageCount = 0;
  let automatic;
  const imageOps = [ops.paintImageXObject, ops.paintInlineImageXObject, ops.paintInlineImageXObjectGroup, ops.paintImageXObjectRepeat];

  const currentSheet = () => sheets[sheetIndex];
  const say = message => { ui.excelStatus.textContent = message; };

  function controls() {
    ui.excelAutoOptions.inert = busy;
    ui.excelConvert.disabled = busy || !pageCount;
    ui.excelCancel.hidden = !automatic;
    ui.excelCancel.disabled = automatic?.signal.aborted ?? false;
    ui.excelPage.disabled = busy;
    ui.excelMethod.disabled = busy;
    ui.excelWholePage.disabled = busy || !documentPage;
    ui.excelZoom.disabled = !documentPage;
    ui.excelExtract.disabled = busy || !region || !documentPage.canCopy;
    ui.excelDownload.disabled = busy || !sheets.length;
    ui.closeExcel.disabled = busy;
    ui.excelTableControls.inert = busy;
    ui.excelGrid.inert = busy;
    ui.excelGridControls.inert = busy;
    ui.excelSheet.disabled = busy;
    ui.excelAddRow.disabled = (currentSheet()?.rows.length ?? 0) >= maxRows;
    ui.excelAddCol.disabled = (currentSheet()?.types.length ?? 0) >= maxColumns;
  }

  async function createOcr(update) {
    if (!window.Tesseract) throw Error("No se pudo cargar OCR. Verifica tu conexión e inténtalo de nuevo.");
    return window.Tesseract.createWorker("spa+eng", 1, { logger: message => {
      if (message.status === "recognizing text") update(Math.round(message.progress * 100));
    } });
  }

  function paintSelection(position) {
    ui.excelSelection.hidden = !position;
    if (!position) return;
    const { width, height } = documentPage.viewport;
    Object.assign(ui.excelSelection.style, {
      left: position.x / width * 100 + "%", top: position.y / height * 100 + "%",
      width: position.width / width * 100 + "%", height: position.height / height * 100 + "%"
    });
  }

  function showRegion(position) {
    region = position;
    paintSelection(region);
    controls();
  }

  function releasePage() {
    previewId++;
    renderTask?.cancel();
    renderTask = null;
    documentPage = null;
    drag = null;
    showRegion(null);
    ui.excelPaper.hidden = true;
  }

  async function preview() {
    releasePage();
    const id = previewId;
    const index = Number(ui.excelPage.value);
    say("Cargando vista del PDF…");
    try {
      const page = await source(index);
      if (id !== previewId) return;
      documentPage = page;
      const { viewport, pdfPage } = page;
      const scale = Math.min(2, Math.sqrt(6_000_000 / (viewport.width * viewport.height)));
      const canvas = ui.excelCanvas;
      canvas.width = Math.max(1, Math.ceil(viewport.width * scale));
      canvas.height = Math.max(1, Math.ceil(viewport.height * scale));
      renderTask = pdfPage.render({
        canvasContext: canvas.getContext("2d", { alpha: false }), viewport,
        transform: [canvas.width / viewport.width, 0, 0, canvas.height / viewport.height, 0, 0]
      });
      await renderTask.promise;
      if (id !== previewId) return;
      renderTask = null;
      ui.excelPaper.hidden = false;
      ui.excelPdfScroll.scrollTo(0, 0);
      controls();
      say(page.canCopy ? "" : "El PDF tiene restricciones de copia. La extracción está deshabilitada para esta página.");
    } catch (error) {
      if (id !== previewId || error.name === "RenderingCancelledException") return;
      console.error(error);
      releasePage();
      say(error.message || "No se pudo mostrar la página.");
    }
  }

  function showReview() {
    ui.excelReview.hidden = !ui.excelGrid.querySelector(".excel-review");
  }

  function markCell(input, cell, typed) {
    input.classList.toggle("excel-review", Boolean(cell.review || typed.review));
    const note = typed.review ? "Formato de dato ambiguo" : cell.review ? "Revisar el reconocimiento" : "";
    const address = input.dataset.address;
    input.setAttribute("aria-label", note ? address + ". " + note : address);
    input.title = note;
  }

  function showSheet() {
    const sheet = currentSheet();
    ui.excelSheet.replaceChildren(...sheets.map((item, index) =>
      new Option(item.name + " · página " + item.page, String(index), false, index === sheetIndex)));
    ui.excelSheetLabel.hidden = ui.excelTableControls.hidden = ui.excelGridControls.hidden = !sheet;
    controls();
    if (!sheet) {
      const empty = document.createElement("p");
      empty.className = "excel-empty";
      empty.textContent = "Las tablas extraídas aparecerán aquí en hojas separadas.";
      ui.excelGrid.replaceChildren(empty);
      showReview();
      return;
    }
    ui.excelSheetName.value = sheet.name;
    ui.excelHeaders.checked = sheet.headers;
    ui.excelDecimal.value = sheet.decimal;
    const table = document.createElement("table");
    table.setAttribute("aria-label", "Datos de " + sheet.name);
    const heading = table.createTHead().insertRow();
    heading.append(document.createElement("th"));
    sheet.types.forEach((type, index) => {
      const th = document.createElement("th");
      th.scope = "col";
      const letter = columnLabel(index);
      const input = document.createElement("select");
      input.setAttribute("aria-label", "Tipo de columna " + letter);
      for (const [key, label] of [["auto", "Auto"], ["text", "Texto"], ["number", "Número"], ["date", "Fecha"]]) {
        input.add(new Option(label, key, false, key === type));
      }
      input.onchange = () => {
        sheet.types[index] = input.value;
        showSheet();
        ui.excelGrid.querySelectorAll("thead select")[index]?.focus();
      };
      th.append(letter, input);
      heading.append(th);
    });
    const body = table.createTBody();
    sheet.rows.forEach((row, rowIndex) => {
      const tr = body.insertRow();
      tr.classList.toggle("excel-first-row", sheet.headers && rowIndex === 0);
      const number = document.createElement("th");
      number.scope = "row";
      number.textContent = rowIndex + 1;
      tr.append(number);
      row.forEach((cell, column) => {
        const input = document.createElement("textarea");
        input.rows = Math.min(4, cell.text.split("\n").length);
        input.value = cell.text;
        input.dataset.address = columnLabel(column) + (rowIndex + 1);
        markCell(input, cell, typedCell(sheet, rowIndex, column));
        input.oninput = () => {
          cell.text = input.value;
          cell.review = false;
          markCell(input, cell, typedCell(sheet, rowIndex, column));
          showReview();
        };
        if (sheet.headers && rowIndex === 0) input.onchange = () => {
          for (let index = 1; index < sheet.rows.length; index++) {
            const text = body.rows[index].cells[column + 1].firstElementChild;
            markCell(text, sheet.rows[index][column], typedCell(sheet, index, column));
          }
          showReview();
        };
        tr.insertCell().append(input);
      });
    });
    ui.excelGrid.replaceChildren(table);
    showReview();
  }

  const position = event => {
    const area = ui.excelCanvas.getBoundingClientRect();
    const { width, height } = documentPage.viewport;
    const within = (value, size) => Math.min(1, Math.max(0, value / size));
    return { x: within(event.clientX - area.left, area.width) * width, y: within(event.clientY - area.top, area.height) * height };
  };
  const bounds = (start, end) => ({
    x: Math.min(start.x, end.x), y: Math.min(start.y, end.y),
    width: Math.abs(start.x - end.x), height: Math.abs(start.y - end.y)
  });
  ui.excelCanvas.onpointerdown = event => {
    if (!documentPage || busy || event.button !== 0) return;
    event.preventDefault();
    drag = { id: event.pointerId, start: position(event) };
    ui.excelCanvas.setPointerCapture(event.pointerId);
    paintSelection(bounds(drag.start, drag.start));
  };
  ui.excelCanvas.onpointermove = event => {
    if (drag?.id === event.pointerId) paintSelection(bounds(drag.start, position(event)));
  };
  ui.excelCanvas.onpointerup = event => {
    if (drag?.id !== event.pointerId) return;
    const selection = bounds(drag.start, position(event));
    drag = null;
    showRegion(selection.width >= 6 && selection.height >= 6 ? selection : region);
  };
  ui.excelCanvas.onpointercancel = () => {
    drag = null;
    paintSelection(region);
  };
  ui.excelWholePage.onclick = () => showRegion({ x: 0, y: 0, width: documentPage.viewport.width, height: documentPage.viewport.height });
  ui.excelZoom.onclick = () => {
    const zoomed = ui.excelPaper.classList.toggle("excel-paper-zoomed");
    ui.excelZoom.setAttribute("aria-pressed", String(zoomed));
    ui.excelZoom.textContent = zoomed ? "Ajustar vista" : "Ampliar";
  };

  ui.excelPage.onchange = preview;
  ui.excelAdvanced.querySelector("summary").addEventListener("click", event => {
    if (busy) event.preventDefault();
  });
  ui.excelAdvanced.ontoggle = () => {
    if (!ui.excelDialog.open || busy) return;
    if (ui.excelAdvanced.open) void preview();
    else releasePage();
  };
  ui.excelSheet.onchange = () => {
    sheetIndex = Number(ui.excelSheet.value);
    showSheet();
  };
  ui.excelSheetName.oninput = () => {
    const sheet = currentSheet();
    sheet.name = ui.excelSheetName.value;
    ui.excelSheet.options[sheetIndex].textContent = (sheet.name || "Tabla") + " · página " + sheet.page;
  };
  ui.excelHeaders.onchange = () => {
    currentSheet().headers = ui.excelHeaders.checked;
    showSheet();
  };
  ui.excelDecimal.onchange = () => {
    currentSheet().decimal = ui.excelDecimal.value;
    showSheet();
  };
  ui.excelAddRow.onclick = () => {
    const sheet = currentSheet();
    sheet.rows.push(sheet.types.map(emptyCell));
    showSheet();
    ui.excelGrid.querySelector("tbody tr:last-child textarea")?.focus();
  };
  ui.excelAddCol.onclick = () => {
    const sheet = currentSheet();
    sheet.types.push("auto");
    sheet.rows.forEach(row => row.push(emptyCell()));
    showSheet();
    ui.excelGrid.querySelector("tbody tr:first-child td:last-child textarea")?.focus();
  };
  ui.excelDeleteSheet.onclick = () => {
    sheets.splice(sheetIndex, 1);
    sheetIndex = Math.min(sheetIndex, sheets.length - 1);
    showSheet();
    say("Tabla retirada del archivo de Excel.");
  };
  ui.excelDialog.addEventListener("cancel", event => { if (busy) event.preventDefault(); });
  ui.excelDialog.addEventListener("close", () => { if (!ui.excelDialog.open) releasePage(); });
  ui.excelCancel.onclick = () => {
    if (!automatic) return;
    automatic.abort();
    controls();
    say("Cancelando al terminar la página actual…");
  };
  ui.excelConvert.onclick = async () => {
    if (busy || !pageCount) return;
    const scope = ui.excelScope.value;
    const method = ui.excelAutoMethod.value;
    const grouping = ui.excelGrouping.value;
    const includeText = ui.excelIncludeText.checked;
    const indices = Array.from({ length: pageCount }, (_, index) => index)
      .filter(index => scope === "all" || (scope === "page" ? index === activePage : sourceId(index) === sourceId(activePage)));
    busy = true;
    automatic = new AbortController();
    const { signal } = automatic;
    controls();
    let worker;
    let progressLabel = "";
    const results = [];
    const skipped = [];
    const withoutData = [];
    try {
      for (const [step, index] of indices.entries()) {
        if (signal.aborted) return;
        progressLabel = "Página " + (index + 1) + " · " + (step + 1) + " de " + indices.length;
        say(progressLabel + " · Detectando tablas…");
        try {
          const page = await source(index);
          if (!page.canCopy) { skipped.push(index + 1); continue; }
          const full = { x: 0, y: 0, width: page.viewport.width, height: page.viewport.height };
          let tokens = method === "ocr" ? [] : await pdfTokens(page, full, transform);
          let tables = [];
          let outside = tokens;
          if (tokens.length) {
            const image = await renderCrop(page, full, 1.55);
            const pixels = image.getContext("2d").getImageData(0, 0, image.width, image.height);
            ({ tables, outside } = extractPageTables(tokens, pixels, full));
          }
          const scannedWithOverlay = method === "auto" && !tables.length && tokens.length > 0 && tokens.length < 20 &&
            (await page.pdfPage.getOperatorList()).fnArray.some(operation => imageOps.includes(operation));
          if (method === "ocr" || scannedWithOverlay || (method === "auto" && !tokens.length)) {
            if (signal.aborted) return;
            if (!worker) {
              say(progressLabel + " · Preparando OCR…");
              worker = await createOcr(percent => { if (!signal.aborted) say(progressLabel + " · OCR " + percent + "%"); });
            }
            const image = await renderCrop(page, full, 3);
            const scan = await readScan(image, full, worker, { wholePage: true });
            const fromScan = extractPageTables(scan.tokens, scan.pixels, full);
            if (fromScan.tables.length || scan.tokens.length > tokens.length) {
              tokens = scan.tokens;
              ({ tables, outside } = fromScan);
            }
          }
          if (tokens.length) results.push({ number: index + 1, source: sourceId(index), tables,
            text: includeText || !tables.length ? pageAsText(outside) : [] });
          else withoutData.push(index + 1);
        } catch (error) {
          console.error(error);
          skipped.push(index + 1);
        }
      }
      if (signal.aborted) return;
      const workbook = assembleWorkbook(results, grouping);
      const omissions = entries => entries.length > 8 ? entries.slice(0, 8).join(", ") + " y " + (entries.length - 8) + " más" : entries.join(", ");
      const note = (skipped.length ? " Páginas omitidas por restricciones o errores: " + omissions(skipped) + "." : "") +
        (withoutData.length ? " Páginas sin texto utilizable: " + omissions(withoutData) + "." : "");
      if (!workbook.length) {
        say("No se encontraron datos para convertir." + note);
        return;
      }
      say("Preparando el archivo de Excel…");
      const xlsx = await writeWorkbook(workbook);
      if (signal.aborted) return;
      download(xlsx, "lincuna-conversion.xlsx", workbookMime);
      const textPages = results.filter(result => !result.tables.length).length;
      const keptText = textPages ? " Páginas sin tablas exportadas como texto: " + textPages + "." : "";
      say("Descarga iniciada · " + workbook.length + (workbook.length === 1 ? " hoja." : " hojas.") + keptText + note);
    } catch (error) {
      console.error(error);
      say(error.message?.startsWith("No se pudo") ? error.message : "No se pudo generar el Excel. Prueba con una selección de páginas más pequeña.");
    } finally {
      if (worker) await worker.terminate().catch(console.error);
      if (signal.aborted) say("Conversión cancelada. El lote de PDF sigue abierto.");
      automatic = null;
      busy = false;
      controls();
    }
  };
  ui.excelExtract.onclick = async () => {
    if (busy || !region || !documentPage) return;
    busy = true;
    controls();
    say("Analizando la zona seleccionada…");
    let worker;
    try {
      const method = ui.excelMethod.value;
      let tokens = method === "ocr" ? [] : await pdfTokens(documentPage, region, transform);
      if (!tokens.length && method === "native") {
        say("Esta zona no contiene texto seleccionable. Prueba OCR para escaneos.");
        return;
      }
      const useOcr = !tokens.length;
      const image = await renderCrop(documentPage, region, useOcr ? 3 : 1.7);
      let pixels;
      if (useOcr) {
        say("Preparando OCR en español e inglés…");
        worker = await createOcr(percent => say("Reconociendo texto… " + percent + "%"));
        ({ tokens, pixels } = await readScan(image, region, worker));
      } else pixels = image.getContext("2d").getImageData(0, 0, image.width, image.height);
      if (!tokens.length) {
        say("No se encontró texto. Selecciona otra zona o prueba una página más nítida.");
        return;
      }
      if (tokens.length > 4000) {
        say("La selección contiene demasiado texto. Extrae una tabla o una sección a la vez.");
        return;
      }
      const grid = detectGrid(pixels, region, tokens);
      const rows = makeTable(tokens, grid);
      if (rows.length > maxRows) {
        say("La selección tiene demasiadas filas. Extrae la tabla en dos zonas.");
        return;
      }
      const number = Number(ui.excelPage.value) + 1;
      sheets.push({ name: "Tabla " + nextSheet++, page: number, rows, headers: rows.length > 1,
        types: rows[0].map(() => "auto"), decimal: "auto" });
      sheetIndex = sheets.length - 1;
      showSheet();
      const structure = rows[0].length === 1 ? " Se obtuvo una sola columna. Puedes revisar el resultado o delimitar otra zona." : "";
      say(rows.length + (rows.length === 1 ? " fila" : " filas") + " y " + rows[0].length +
        (rows[0].length === 1 ? " columna" : " columnas") + " · " + (useOcr ? "OCR." : "Texto del PDF.") + structure);
    } catch (error) {
      console.error(error);
      say(error.message?.startsWith("No se pudo") ? error.message : "No se pudo extraer la tabla. Vuelve a seleccionar la zona e inténtalo de nuevo.");
    } finally {
      if (worker) await worker.terminate().catch(console.error);
      busy = false;
      controls();
    }
  };
  ui.excelDownload.onclick = async () => {
    if (busy || !sheets.length) return;
    busy = true;
    controls();
    say("Preparando el archivo de Excel…");
    try {
      download(await writeWorkbook(sheets), "lincuna-tablas.xlsx", workbookMime);
      say("Descarga iniciada. Puedes seguir extrayendo tablas o volver al editor.");
    } catch (error) {
      console.error(error);
      say(error.message?.startsWith("No se pudo") ? error.message : "No se pudo preparar el archivo. Tus tablas siguen en la vista previa.");
    } finally {
      busy = false;
      controls();
    }
  };
  return {
    async downloadDocument(count, name, status) {
      const { Workbook } = await loadExcelJs();
      const workbook = new Workbook();
      const failed = [];
      let worker;
      let progress = "";
      try {
        for (let index = 0; index < count; index++) {
          progress = "Convirtiendo a Excel · página " + (index + 1) + " de " + count;
          status(progress + "…");
          try {
            const page = source(index);
            if (!page.canCopy) { failed.push(index + 1); continue; }
            const full = { x: 0, y: 0, width: page.viewport.width, height: page.viewport.height };
            const operators = await page.pdfPage.getOperatorList();
            let canvas = await renderCrop(page, full, 2);
            let tokens = await pdfTokens(page, full, transform, true);
            if (!tokens.length || (tokens.length < 8 && operators.fnArray.some(operation => imageOps.includes(operation)))) {
              worker ??= await createOcr(percent => status(progress + " · OCR " + percent + "%"));
              canvas = await renderCrop(page, full, 3);
              const scan = await readScan(canvas, full, worker, { wholePage: true });
              if (scan.tokens.length > tokens.length) tokens = scan.tokens;
              canvas.getContext("2d").putImageData(scan.pixels, 0, 0);
            }
            const layout = preparePageLayout(page, canvas, tokens, operators, ops, transform);
            if (!layout) { failed.push(index + 1); continue; }
            renderPageWorksheet(workbook, "Página " + (index + 1), layout);
          } catch (error) {
            console.error(error);
            failed.push(index + 1);
          }
        }
        const omitted = failed.length ? " Páginas sin convertir: " + failed.join(", ") + "." : "";
        if (!workbook.worksheets.length) {
          status("No se encontró contenido que se pueda convertir a Excel." + omitted);
          return;
        }
        status("Preparando el archivo de Excel…");
        download(await workbook.xlsx.writeBuffer(), name, workbookMime);
        status("Descarga de Excel iniciada." + omitted);
      } finally {
        if (worker) await worker.terminate().catch(console.error);
      }
    },
    open(count, index) {
      pageCount = count;
      activePage = Math.max(0, index);
      ui.excelScope.replaceChildren(new Option("Todo el lote (" + count + (count === 1 ? " página)" : " páginas)"), "all"),
        new Option("PDF de la página actual", "source"), new Option("Página actual (" + (activePage + 1) + ")", "page"));
      ui.excelPage.replaceChildren(...Array.from({ length: count }, (_, page) =>
        new Option(String(page + 1), String(page), false, page === activePage)));
      say("");
      ui.excelAdvanced.open = false;
      if (!ui.excelDialog.open) ui.excelDialog.showModal();
      showSheet();
    },
    reset() {
      pageCount = 0;
      ui.excelAdvanced.open = false;
      ui.excelAutoMethod.value = "auto";
      ui.excelGrouping.value = "auto";
      ui.excelIncludeText.checked = false;
      sheets.length = 0;
      sheetIndex = -1;
      nextSheet = 1;
      ui.excelMethod.value = "auto";
      ui.excelPaper.classList.remove("excel-paper-zoomed");
      ui.excelZoom.setAttribute("aria-pressed", "false");
      ui.excelZoom.textContent = "Ampliar";
      if (ui.excelDialog.open) ui.excelDialog.close();
      releasePage();
      showSheet();
    }
  };
}

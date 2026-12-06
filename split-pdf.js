function defaultRanges(total, count) {
  let first = 1;
  return Array.from({ length: count }, (_, i) => {
    const size = Math.floor(total / count) + Number(i < total % count);
    const last = first + size - 1;
    const range = size === 1 ? String(first) : `${first}-${last}`;
    first = last + 1;
    return range;
  });
}

function parsePages(value, total) {
  if (!value.trim()) throw Error("Indica al menos una página.");
  const selected = new Set();
  for (const part of value.split(",")) {
    const match = part.trim().match(/^(\d+)(?:\s*[-–—]\s*(\d+))?$/);
    if (!match) throw Error("Escribe números o rangos separados por comas.");
    const first = Number(match[1]);
    const last = Number(match[2] ?? match[1]);
    if (first < 1 || first > total || last > total) throw Error(`Usa páginas del 1 al ${total}.`);
    if (last < first) throw Error("Escribe los rangos de menor a mayor.");
    for (let index = first; index <= last; index++) {
      if (selected.has(index)) throw Error(`La página ${index} está repetida en este archivo.`);
      selected.add(index);
    }
  }
  return [...selected].map(index => index - 1);
}

export function configurePdfSplit(ui, { buildParts, download }) {
  let pageCount = 0;
  let rows = [];
  let generating = false;
  let manual = false;
  const urls = [];

  function clearDownloads() {
    for (const url of urls.splice(0)) URL.revokeObjectURL(url);
    ui.splitDownloads.replaceChildren();
    ui.splitDownloads.hidden = true;
    ui.cancelSplitButton.textContent = "Cancelar";
  }

  function showRows() {
    if (!ui.splitCount.checkValidity()) return;
    const count = Number(ui.splitCount.value);
    if (rows.length === count) return;
    const previous = rows.map(input => input.value);
    const values = defaultRanges(pageCount, count);
    rows = values.map((value, index) => {
      const name = `Parte ${index + 1}.pdf`;
      const label = Object.assign(document.createElement("label"), { className: "split-row" });
      const caption = Object.assign(document.createElement("span"), { textContent: name });
      const input = Object.assign(document.createElement("input"), {
        type: "text", value: manual ? previous[index] ?? "" : value, placeholder: "Ej. 1, 3-5",
        autocomplete: "off", spellcheck: false
      });
      input.setAttribute("aria-label", `Páginas de ${name}`);
      input.setAttribute("aria-describedby", "splitHelp");
      label.append(caption, input);
      return input;
    });
    ui.splitRows.replaceChildren(...rows.map(input => input.parentElement));
    ui.downloadSplitButton.textContent = `Descargar ${count} PDF en ZIP`;
    clearDownloads();
    ui.splitStatus.textContent = "";
  }

  function readGroups() {
    const assigned = new Set();
    const groups = [];
    for (const [index, input] of rows.entries()) {
      try {
        const pageIndices = parsePages(input.value, pageCount);
        pageIndices.forEach(page => assigned.add(page));
        groups.push({ pageIndices, name: `parte-${index + 1}.pdf` });
      } catch (error) {
        ui.splitStatus.textContent = `Parte ${index + 1}: ${error.message}`;
        input.setAttribute("aria-invalid", "true");
        input.focus();
        return null;
      }
    }
    return { groups, omitted: pageCount - assigned.size };
  }

  function setGenerating(next) {
    generating = next;
    for (const control of [ui.splitCount, ui.cancelSplitButton, ui.downloadSplitButton, ...rows]) control.disabled = next;
  }

  async function showDownloads(parts, omitted) {
    for (const part of parts) {
      const url = URL.createObjectURL(new Blob([part.bytes], { type: "application/pdf" }));
      urls.push(url);
      const link = Object.assign(document.createElement("a"), { href: url, download: part.name, textContent: part.name });
      ui.splitDownloads.append(link);
    }
    ui.splitDownloads.hidden = false;
    ui.cancelSplitButton.textContent = "Cerrar";
    const done = `${parts.length} PDF listos. Puedes descargarlos por separado.`;
    const unassigned = omitted ? ` Páginas sin asignar: ${omitted}.` : "";
    try {
      if (window.JSZip) {
        const zip = new window.JSZip();
        for (const part of parts) zip.file(part.name, part.bytes);
        download(await zip.generateAsync({ type: "blob" }), "lincuna-pdf-dividido.zip", "application/zip");
        ui.splitStatus.textContent = done + unassigned;
      } else ui.splitStatus.textContent = "El ZIP no está disponible. " + done + unassigned;
    } catch (error) {
      console.error(error);
      ui.splitStatus.textContent = "No se pudo crear el ZIP. " + done + unassigned;
    }
  }

  ui.splitCount.addEventListener("input", showRows);
  ui.splitRows.addEventListener("input", event => {
    manual = true;
    event.target.removeAttribute("aria-invalid");
    ui.splitStatus.textContent = "";
    clearDownloads();
  });
  ui.cancelSplitButton.onclick = () => { if (!generating) ui.splitDialog.close(); };
  ui.splitDialog.addEventListener("cancel", event => { if (generating) event.preventDefault(); });
  ui.splitDialog.addEventListener("close", clearDownloads);
  ui.splitForm.addEventListener("submit", async event => {
    event.preventDefault();
    if (generating) return;
    showRows();
    const selection = readGroups();
    if (!selection) return;
    clearDownloads();
    setGenerating(true);
    ui.splitStatus.textContent = "Preparando los archivos…";
    try {
      const parts = await buildParts(selection.groups);
      await showDownloads(parts, selection.omitted);
    } catch (error) {
      console.error(error);
      ui.splitStatus.textContent = "No se pudo dividir el lote. Puedes revisar la selección y volver a intentarlo.";
    } finally {
      setGenerating(false);
    }
  });

  return total => {
    if (total < 2 || ui.splitDialog.open) return;
    rows = [];
    manual = false;
    pageCount = total;
    ui.splitCount.max = String(total);
    ui.splitCount.value = "2";
    ui.splitIntro.textContent = `El lote tiene ${total} páginas. Elige cuáles van en cada archivo.`;
    showRows();
    ui.splitDialog.showModal();
  };
}

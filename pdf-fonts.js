const fontkitUrl = "https://cdn.jsdelivr.net/npm/@pdf-lib/fontkit@1.1.1/dist/fontkit.umd.min.js";
const fontsUrl = "https://raw.githubusercontent.com/google/fonts/99c71a05dd6b9e1224bd42d3ecef52ad91f72f65/";
const styles = ["Regular", "Bold", "Italic", "BoldItalic"];
const openFonts = [
  ["Alegreya Sans", "ofl/alegreyasans/AlegreyaSans"],
  ["Balsamiq Sans", "ofl/balsamiqsans/BalsamiqSans"],
  ["Caladea", "ofl/caladea/Caladea"],
  ["Carlito", "ofl/carlito/Carlito"],
  ["IBM Plex Mono", "ofl/ibmplexmono/IBMPlexMono"],
  ["IBM Plex Serif", "ofl/ibmplexserif/IBMPlexSerif"],
  ["Lato", "ofl/lato/Lato"],
  ["PT Sans", "ofl/ptsans/PT_Sans-Web"],
  ["PT Serif", "ofl/ptserif/PT_Serif-Web"],
  ["Radley", "ofl/radley/Radley", [0, 2]],
  ["Ubuntu", "ufl/ubuntu/Ubuntu"],
  ["Ubuntu Mono", "ufl/ubuntumono/UbuntuMono"]
];

let fontkitPromise;
function loadFontkit() {
  if (window.fontkit) return Promise.resolve(window.fontkit);
  fontkitPromise ??= new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = fontkitUrl;
    const timer = setTimeout(fail, 12000);
    function fail() {
      clearTimeout(timer);
      script.remove();
      reject(Error("No se pudo cargar el lector de fuentes."));
    }
    script.onerror = fail;
    script.onload = () => {
      if (!window.fontkit?.create) return fail();
      clearTimeout(timer);
      resolve(window.fontkit);
    };
    document.head.append(script);
  }).catch(error => {
    fontkitPromise = undefined;
    throw error;
  });
  return fontkitPromise;
}

function fontStyle(name) {
  return Number(/bold|demi|black|heavy|negrita|fett|gras/i.test(name)) +
    2 * Number(/italic|oblique|slanted|cursiva|kursiv|italique/i.test(name));
}

function collectionFaces(font) {
  const members = font.fonts;
  return Array.isArray(members) ? members : [font];
}

function fontTables(view, offset) {
  return Array.from({ length: view.getUint16(offset + 4) }, (_, index) => {
    const entry = offset + 12 + index * 16;
    return { tag: view.getUint32(entry), start: view.getUint32(entry + 8), length: view.getUint32(entry + 12) };
  });
}

function fontBytes(bytes, member) {
  const source = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (source.getUint32(0) !== 0x74746366) return bytes;
  const offset = source.getUint32(12 + 4 * member);
  const tables = fontTables(source, offset);
  const directory = 12 + 16 * tables.length;
  // A collection shares tables. Copy the selected face into a standalone SFNT file.
  const aligned = length => Math.ceil(length / 4) * 4;
  const standalone = new Uint8Array(tables.reduce((size, table) => size + aligned(table.length), directory));
  const view = new DataView(standalone.buffer);
  standalone.set(bytes.subarray(offset, offset + directory));
  let target = directory;
  let head;
  tables.forEach(({ tag, start, length }, index) => {
    if (start + length > bytes.length) throw Error("La colección de fuentes está dañada.");
    standalone.set(bytes.subarray(start, start + length), target);
    view.setUint32(12 + index * 16 + 8, target);
    if (tag === 0x68656164) head = target;
    target += aligned(length);
  });
  if (head !== undefined) {
    view.setUint32(head + 8, 0);
    let checksum = 0;
    for (let i = 0; i < standalone.length; i += 4) checksum = (checksum + view.getUint32(i)) >>> 0;
    view.setUint32(head + 8, (0xb1b0afba - checksum) >>> 0);
  }
  return standalone;
}

function embeddingFlags(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const table = fontTables(view, 0).find(table => table.tag === 0x4f532f32);
  return table && table.length >= 10 ? view.getUint16(table.start + 8) : 0;
}

function decodeFace(kit, bytes, postscriptName) {
  const faces = collectionFaces(kit.create(bytes));
  const index = postscriptName ? faces.findIndex(face => face.postscriptName === postscriptName) : 0;
  // Some system font providers return a standalone file with a normalized PostScript name.
  const selected = index < 0 && faces.length === 1 ? 0 : index;
  if (selected < 0 || !faces[selected]) throw Error("No se encontró esa variante en el archivo de fuente.");
  return { parsed: faces[selected], data: fontBytes(bytes, selected) };
}

function toDataUrl(bytes) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(new Blob([bytes], { type: "application/octet-stream" }));
  });
}

export function createPdfFontCatalog() {
  const families = new Map();
  let nextId = 0;

  function add(group, label, style, read, postscriptName, priority = 0) {
    if (!label) return;
    const id = `${group}:${label}`;
    if (!families.has(id)) families.set(id, { id, label, group, variants: new Map() });
    const variants = families.get(id).variants;
    const current = variants.get(style);
    if (current && (current.ready || current.loading || current.priority <= priority)) return;
    variants.set(style, { id: `lincuna-font-${++nextId}`, style, read, postscriptName, priority });
  }

  for (const [label, path, available = [0, 1, 2, 3]] of openFonts) {
    for (const style of available) {
      add("open", label, style, async () => {
        const response = await fetch(`${fontsUrl}${path}-${styles[style]}.ttf`, { signal: AbortSignal.timeout(15000) });
        if (!response.ok) throw Error(`No se pudo descargar la fuente ${label}.`);
        return response.arrayBuffer();
      });
    }
  }

  function variant(face) {
    const requested = Number(face.bold) + 2 * Number(face.italic);
    const family = families.get(face.family);
    return family && [requested, requested & 2, requested & 1, 0, ...family.variants.keys()]
      .map(style => family.variants.get(style)).find(Boolean);
  }

  const options = group => [...families.values()].filter(family => family.group === group)
    .sort((a, b) => a.label.localeCompare(b.label, "es")).map(({ id, label }) => new Option(label, id));

  return {
    options,
    supports(face) {
      const family = families.get(face.family);
      return !family || family.variants.has(Number(face.bold) + 2 * Number(face.italic));
    },
    normalize(face) {
      const record = variant(face);
      return record ? { ...face, bold: Boolean(record.style & 1), italic: Boolean(record.style & 2) } : face;
    },
    record: variant,
    async load(face) {
      const record = variant(face);
      if (!record || record.ready) return;
      record.loading ??= (async () => {
        const [kit, buffer] = await Promise.all([loadFontkit(), record.read()]);
        const { parsed, data } = decodeFace(kit, new Uint8Array(buffer), record.postscriptName);
        const flags = embeddingFlags(data);
        if (flags & (0x0002 | 0x0200)) throw Error("Esta fuente restringe su incrustación en PDF.");
        const browserFont = new FontFace(record.id, data, {
          weight: record.style & 1 ? "700" : "400", style: record.style & 2 ? "italic" : "normal"
        });
        await browserFont.load();
        document.fonts.add(browserFont);
        record.ready = { kit, data, parsed, subset: !(flags & 0x0100) };
      })().finally(() => { record.loading = undefined; });
      await record.loading;
    },
    async addSystemFonts() {
      const fonts = await window.queryLocalFonts();
      for (const font of fonts) {
        const name = font.style || font.fullName;
        const style = fontStyle(name);
        const priority = /thin|light|medium|semi|black|extra|heavy|narrow|condensed/i.test(name) ? 1 : 0;
        add("system", font.family, style, async () => (await font.blob()).arrayBuffer(), font.postscriptName, priority);
        if (priority) add("system", font.fullName, style, async () => (await font.blob()).arrayBuffer(), font.postscriptName);
      }
      return options("system").length;
    },
    async addFiles(files) {
      const kit = await loadFontkit();
      let accepted = 0;
      for (const file of files) {
        try {
          const buffer = await file.arrayBuffer();
          for (const font of collectionFaces(kit.create(new Uint8Array(buffer)))) {
            if (!font.familyName) continue;
            add("file", font.familyName, fontStyle(font.subfamilyName || font.fullName || font.postscriptName),
              async () => buffer, font.postscriptName);
            accepted++;
          }
        } catch {
          // Other selected files can still be used.
        }
      }
      return accepted;
    },
    async svgStyles(faces) {
      const records = new Set(faces.map(variant).filter(record => record?.ready));
      return (await Promise.all([...records].map(async record => {
        const url = await toDataUrl(record.ready.data);
        return `@font-face{font-family:${record.id};src:url(${url});font-weight:${record.style & 1 ? 700 : 400};font-style:${record.style & 2 ? "italic" : "normal"}}`;
      }))).join("\n");
    }
  };
}

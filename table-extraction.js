export const median = values => {
  const sorted = values.slice().sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)] ?? 0;
};

function linesInProjection(counts, threshold) {
  const lines = [];
  let start = -1;
  for (let index = 0; index <= counts.length; index++) {
    if (counts[index] >= threshold) {
      if (start < 0) start = index;
    } else if (start >= 0) {
      lines.push((start + index - 1) / 2);
      start = -1;
    }
  }
  return lines;
}

export function removeGridFromOcr({ data, width, height }) {
  const horizontal = new Uint32Array(height);
  const vertical = new Uint32Array(width);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const offset = 4 * (y * width + x);
      if (data[offset] + data[offset + 1] + data[offset + 2] > 630) continue;
      horizontal[y]++;
      vertical[x]++;
    }
  }
  const rules = (counts, threshold) => {
    const marked = new Uint8Array(counts.length);
    let start = -1;
    for (let index = 0; index <= counts.length; index++) {
      if (counts[index] >= threshold) {
        if (start < 0) start = index;
      } else if (start >= 0) {
        if (index - start <= 12) marked.fill(1, Math.max(0, start - 1), Math.min(marked.length, index + 1));
        start = -1;
      }
    }
    return marked;
  };
  const rows = rules(horizontal, Math.max(28, width * .63));
  const columns = rules(vertical, Math.max(28, height * .63));
  if (!rows.includes(1) && !columns.includes(1)) return null;
  const clean = new Uint8ClampedArray(data);
  for (let y = 0; y < height; y++) {
    if (rows[y]) clean.fill(255, 4 * y * width, 4 * (y + 1) * width);
    else for (let x = 0; x < width; x++) {
      if (columns[x]) clean.fill(255, 4 * (y * width + x), 4 * (y * width + x + 1));
    }
  }
  return new ImageData(clean, width, height);
}

export function detectGrid({ data, width, height }, region, tokens, { verticalCoverage = .77 } = {}) {
  const left = Math.min(...tokens.map(token => token.x));
  const top = Math.min(...tokens.map(token => token.y));
  const right = Math.max(...tokens.map(token => token.x + token.width));
  const bottom = Math.max(...tokens.map(token => token.y + token.height));
  const scaleX = width / region.width;
  const scaleY = height / region.height;
  const x1 = Math.max(0, Math.floor((left - region.x) * scaleX));
  const y1 = Math.max(0, Math.floor((top - region.y) * scaleY));
  const x2 = Math.min(width, Math.ceil((right - region.x) * scaleX));
  const y2 = Math.min(height, Math.ceil((bottom - region.y) * scaleY));
  const horizontal = new Uint32Array(height);
  const vertical = new Uint32Array(width);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const offset = 4 * (y * width + x);
      if (data[offset] + data[offset + 1] + data[offset + 2] > 630) continue;
      if (x >= x1 && x < x2) horizontal[y]++;
      if (y >= y1 && y < y2) vertical[x]++;
    }
  }
  const rows = linesInProjection(horizontal, Math.max(20, (x2 - x1) * .84))
    .map(value => region.y + value / scaleY);
  const columns = linesInProjection(vertical, Math.max(20, (y2 - y1) * verticalCoverage))
    .map(value => region.x + value / scaleX);
  if (rows.length < 3 || columns.length < 3 || columns.length > 65 || rows.length > 401) return null;
  if (tokens.filter(token => token.x < columns[0] - 2 || token.x + token.width > columns.at(-1) + 2 ||
      token.y < rows[0] - 2 || token.y + token.height > rows.at(-1) + 2).length > tokens.length * .1) return null;
  return { columns: columns.slice(1, -1), rows: rows.slice(1, -1), top: rows[0], bottom: rows.at(-1) };
}

export function visualRows(tokens, height) {
  const rows = [];
  for (const token of tokens.slice().sort((a, b) => a.y + a.height / 2 - b.y - b.height / 2)) {
    const mid = token.y + token.height / 2;
    const last = rows.at(-1);
    if (last && Math.abs(last.mid - mid) <= Math.max(2, height * .53)) last.tokens.push(token);
    else rows.push({ mid, tokens: [token] });
  }
  return rows.map(row => row.tokens.sort((a, b) => a.x - b.x));
}

function inferColumns(rows, height) {
  const tokens = rows.flat();
  const charWidth = median(tokens.map(token => token.width / token.text.length));
  const gapSize = Math.max(3, charWidth * 1.55, height * .32);
  const gapsByRow = rows.map(row => row.slice(1).map((token, index) => {
    const previous = row[index];
    return [previous.x + previous.width + gapSize * .35, token.x - gapSize * .35];
  }).filter(([left, right]) => right - left >= gapSize * .3));
  const edges = [...new Set(gapsByRow.flat(2))].sort((a, b) => a - b);
  const candidates = [];
  for (let index = 1; index < edges.length; index++) {
    const left = edges[index - 1];
    const right = edges[index];
    const mid = (left + right) / 2;
    const support = gapsByRow.filter(row => row.some(([from, to]) => from <= mid && mid <= to)).length;
    const crossing = rows.filter(row => row.some(token => token.x + 1 < mid && mid < token.x + token.width - 1)).length;
    const minimum = rows.length === 1 ? 1 : Math.max(2, Math.ceil(rows.length * .36));
    if (support < minimum || crossing > Math.floor(support * .34)) continue;
    const last = candidates.at(-1);
    if (last && last.right === left) last.right = right;
    else candidates.push({ left, right });
  }
  return candidates.slice(0, 63).map(({ left, right }) => (left + right) / 2);
}

function cell(tokens) {
  const lines = visualRows(tokens, median(tokens.map(token => token.height)));
  return {
    text: lines.map(line => line.map(token => token.text).join(" ")).join("\n"),
    review: tokens.some(token => token.confidence < 80)
  };
}

export function makeTable(tokens, grid) {
  if (!tokens.length) return [];
  const height = median(tokens.map(token => token.height));
  const rows = grid
    ? Array.from({ length: grid.rows.length + 1 }, () => [])
    : visualRows(tokens, height);
  if (grid) {
    for (const token of tokens) {
      const row = grid.rows.filter(boundary => token.y + token.height / 2 > boundary).length;
      rows[row].push(token);
    }
  }
  const columns = grid?.columns ?? inferColumns(rows, height);
  return rows.map(row => {
    const columnsOfTokens = Array.from({ length: columns.length + 1 }, () => []);
    for (const token of row) {
      const midpoint = token.x + token.width / 2;
      const index = columns.filter(boundary => midpoint > boundary).length;
      columnsOfTokens[index].push(token);
    }
    return columnsOfTokens.map(cell);
  });
}

export function ocrTokens(tsv, region, width, height) {
  return (tsv ?? "").split(/\r?\n/).slice(1).flatMap(line => {
    const fields = line.split("\t");
    const [x, y, w, h, confidence] = fields.slice(6, 11).map(Number);
    const value = fields.slice(11).join(" ").trim();
    if (fields[0] !== "5" || !value || ![x, y, w, h, confidence].every(Number.isFinite)) return [];
    return [{
      x: region.x + x * region.width / width, y: region.y + y * region.height / height,
      width: w * region.width / width, height: h * region.height / height, text: value, confidence
    }];
  });
}

export function spreadsheetValue(value, type = "auto", header = "", decimal = "auto") {
  const raw = value.trim();
  if (!raw) return { value: value ? value : null };
  const identifier = /\b(c[oó]d(?:igo)?s?|ruc|dni|sku|id|serie|tel[eé]fono|cuenta|cci|identificador|postal)\b/i;
  if (type === "text" || (type === "auto" && (identifier.test(header) || /^[-+]?0\d/.test(raw)))) return { value };
  if (type === "date") {
    const iso = raw.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    const local = raw.match(/^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})$/);
    if (iso || local) {
      const [year, month, day] = (iso ? iso.slice(1) : local.slice(1).reverse()).map(Number);
      const date = new Date(Date.UTC(year, month - 1, day));
      if (year >= 1900 && date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day) {
        return { value: date, format: "dd/mm/yyyy" };
      }
    }
    return { value, review: true };
  }
  const match = raw.replace(/\u2212/g, "-").match(/^(\()?\s*([+\-]?)\s*(S\/\.?|US\$|USD|PEN|\$|€)?\s*([+\-]?)\s*(\d[\d.,\u00a0\u202f ]*)\s*(%)?\s*(\))?$/i);
  if (!match || Boolean(match[1]) !== Boolean(match[7]) || (match[2] && match[4])) return { value, review: type === "number" };
  const [, parentheses, sign, currency, innerSign, digits, percent] = match;
  const number = digits.trim();
  const comma = number.lastIndexOf(",");
  const dot = number.lastIndexOf(".");
  let separator = "";
  if (comma >= 0 && dot >= 0) separator = comma > dot ? "," : ".";
  else if (comma >= 0 || dot >= 0) {
    const used = comma >= 0 ? "," : ".";
    const pieces = number.split(used);
    if (decimal === used) separator = used;
    if (decimal === "auto" && pieces.length === 2) {
      if (pieces[1].length === 3 && pieces[0] !== "0" && pieces[0].length <= 3) return { value, review: true };
      separator = used;
    }
  }
  const [whole, fraction, ...rest] = separator ? number.split(separator) : [number];
  if (rest.length || (separator && !/^\d+$/.test(fraction))) return { value, review: true };
  const grouping = whole.match(/[^0-9]/)?.[0];
  if (grouping) {
    const groups = whole.split(grouping);
    if (!/^\d{1,3}$/.test(groups[0]) || groups.slice(1).some(group => !/^\d{3}$/.test(group))) return { value, review: true };
  } else if (!/^\d+$/.test(whole)) return { value, review: true };
  const normalized = whole.replace(/\D/g, "") + (fraction ? "." + fraction : "");
  if (normalized.replace(".", "").replace(/^0+/, "").length > 15) return { value, review: type === "number" };
  let numeric = Number(normalized);
  if (parentheses || (sign || innerSign) === "-") numeric = -numeric;
  const decimals = fraction?.length ? "." + "0".repeat(fraction.length) : "";
  if (percent) return { value: numeric / 100, format: "0" + decimals + "%" };
  const symbol = currency?.toUpperCase().replace(/\.$/, "");
  const format = symbol
    ? '"' + (symbol === "PEN" ? "S/" : symbol === "USD" ? "US$" : symbol) + ' " #,##0' + decimals
    : (grouping ? "#,##0" : "0") + decimals;
  return { value: numeric, format };
}

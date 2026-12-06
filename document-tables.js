import { detectGrid, makeTable, median, removeGridFromOcr, visualRows } from "./table-extraction.js";

const blank = () => ({ text: "", review: false });
const centerY = token => token.y + token.height / 2;
const centerX = token => token.x + token.width / 2;
const normalize = text => text.normalize("NFD").replace(/\p{Diacritic}/gu, "").toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim();

const isInk = (data, offset) => data[offset] + data[offset + 1] + data[offset + 2] < 590;

function continuousBorders(pixels, x, top, bottom) {
  let hits = 0;
  let total = 0;
  for (let y = Math.max(0, Math.ceil(top)); y < Math.min(pixels.height, Math.floor(bottom)); y++) {
    total++;
    for (let i = Math.max(0, Math.round(x) - 2); i < Math.min(pixels.width, Math.round(x) + 3); i++) {
      if (!isInk(pixels.data, 4 * (y * pixels.width + i))) continue;
      hits++;
      break;
    }
  }
  return total ? hits / total : 0;
}

function horizontalRules({ data, width, height }) {
  const rules = [];
  const minimum = Math.max(35, width * .11);
  let previous = [];
  for (let y = 0; y < height; y++) {
    let start = -1;
    let end = -1;
    const current = [];
    for (let x = 0; x <= width + 2; x++) {
      if (x < width && isInk(data, 4 * (y * width + x))) {
        if (start < 0) start = x;
        end = x;
      } else if (start >= 0 && x - end > 2) {
        if (end - start >= minimum) {
          const old = previous.find(rule => Math.abs(start - rule.left) <= 4 && Math.abs(end - rule.right) <= 4);
          const rule = old || { left: start, right: end, first: y, last: y };
          if (!old) rules.push(rule);
          rule.last = y;
          current.push(rule);
        }
        start = -1;
      }
    }
    previous = current;
  }
  return rules.filter(rule => rule.last - rule.first <= 10)
    .map(rule => ({ left: rule.left, right: rule.right, y: (rule.first + rule.last) / 2 }));
}

function ruledRegions(pixels) {
  const groups = [];
  for (const line of horizontalRules(pixels)) {
    const group = groups.find(candidate =>
      Math.abs(candidate.left - line.left) <= 5 && Math.abs(candidate.right - line.right) <= 5 &&
      line.y - candidate.bottom > 4 &&
      Math.max(continuousBorders(pixels, candidate.left, candidate.bottom, line.y),
        continuousBorders(pixels, candidate.right, candidate.bottom, line.y)) >= .73);
    if (group) {
      group.bottom = line.y;
      group.count++;
    } else groups.push({ left: line.left, right: line.right, top: line.y, bottom: line.y, count: 1 });
  }
  return groups.filter(group => group.count >= 3 && group.bottom - group.top >= 22);
}

function cropPixels(original, box) {
  const left = Math.max(0, Math.floor(box.left) - 3);
  const top = Math.max(0, Math.floor(box.top) - 3);
  const width = Math.min(original.width, Math.ceil(box.right) + 4) - left;
  const height = Math.min(original.height, Math.ceil(box.bottom) + 4) - top;
  const data = new Uint8ClampedArray(4 * width * height);
  for (let y = 0; y < height; y++) {
    const from = 4 * ((y + top) * original.width + left);
    data.set(original.data.subarray(from, from + 4 * width), 4 * y * width);
  }
  return { left, top, width, height, data };
}

export function cleanPageForOcr(context, pixels) {
  const whole = removeGridFromOcr(pixels);
  if (whole) context.putImageData(whole, 0, 0);
  for (const box of ruledRegions(pixels)) {
    const crop = cropPixels(pixels, box);
    const clean = removeGridFromOcr(crop);
    if (clean) context.putImageData(clean, crop.left, crop.top);
  }
}

function mergeRuledCells(rows, grid, pixels, region) {
  const boundaries = [grid.top, ...grid.rows, grid.bottom];
  const scaleX = pixels.width / region.width;
  const scaleY = pixels.height / region.height;
  rows.forEach((row, index) => {
    const top = (boundaries[index] - region.y) * scaleY + 2;
    const bottom = (boundaries[index + 1] - region.y) * scaleY - 2;
    if (bottom - top < 12) return;
    let start = 0;
    for (let col = 0; col < row.length; col++) {
      const x = (grid.columns[col] - region.x) * scaleX;
      if (col < row.length - 1 && continuousBorders(pixels, x, top, bottom) < .29) continue;
      if (col > start) {
        const cells = row.slice(start, col + 1);
        const text = cells.map(cell => cell.text).filter(Boolean).join(" ");
        if (text) {
          row[start] = { text, review: cells.some(cell => cell.review), span: col - start + 1 };
          for (let clear = start + 1; clear <= col; clear++) row[clear] = blank();
        }
      }
      start = col + 1;
    }
  });
}

function borderlessTables(tokens, height) {
  if (!tokens.length) return [];
  const distance = Math.max(5, height * .75);
  const lines = visualRows(tokens, height).map(line => {
    const groups = [];
    for (const token of line) {
      const last = groups.at(-1);
      if (last && token.x - last.right < distance) last.right = Math.max(last.right, token.x + token.width);
      else groups.push({ left: token.x, right: token.x + token.width });
    }
    return { tokens: line, groups, y: median(line.map(centerY)) };
  });
  const aligned = (left, right) => left.groups.filter(a => right.groups.some(b =>
    Math.abs(a.left - b.left) <= distance || Math.abs(a.right - b.right) <= distance)).length >= 2;
  const blocks = [];
  let block = [];
  let previous = null;
  function flush() {
    if (block.filter(line => line.groups.length >= 2).length >= 2) blocks.push(block);
    block = [];
    previous = null;
  }
  for (const [index, line] of lines.entries()) {
    if (line.groups.length < 2) {
      const next = lines[index + 1];
      const continuation = previous && next?.groups.length >= 2 && aligned(previous, next) &&
        line.y - previous.y <= height * 1.65 && next.y - line.y <= height * 2.1 &&
        previous.groups.slice(1).some(group => Math.abs(group.left - line.groups[0].left) <= distance);
      if (continuation) block.push(line);
      else flush();
      continue;
    }
    if (previous && (line.y - previous.y > height * 3.85 || !aligned(previous, line))) flush();
    block.push(line);
    previous = line;
  }
  flush();
  return blocks.flatMap(group => {
    const rows = makeTable(group.flatMap(line => line.tokens));
    if (rows[0]?.length < 2) return [];
    const result = [];
    rows.forEach((row, index) => {
      if (index > 0 && group[index]?.groups.length === 1) {
        const column = row.findIndex(cell => cell.text);
        const above = result.at(-1)?.[column];
        if (above?.text && column > 0) {
          above.text += "\n" + row[column].text;
          above.review ||= row[column].review;
          return;
        }
      }
      result.push(row);
    });
    return [{ rows: result, tokens: group.flatMap(line => line.tokens), x: group[0].tokens[0].x, y: group[0].y }];
  });
}

export function extractPageTables(tokens, pixels, region) {
  if (!tokens.length) return { tables: [], outside: [] };
  const height = median(tokens.map(token => token.height));
  const scaleX = pixels.width / region.width;
  const scaleY = pixels.height / region.height;
  const assigned = new Set();
  const tables = [];
  for (const box of ruledRegions(pixels)) {
    const selected = tokens.filter(token => {
      const x = (centerX(token) - region.x) * scaleX;
      const y = (centerY(token) - region.y) * scaleY;
      return x >= box.left && x <= box.right && y >= box.top && y <= box.bottom && !assigned.has(token);
    });
    if (selected.length < 3) continue;
    const crop = cropPixels(pixels, box);
    const scope = { x: region.x + crop.left / scaleX, y: region.y + crop.top / scaleY,
      width: crop.width / scaleX, height: crop.height / scaleY };
    const grid = detectGrid(crop, scope, selected, { verticalCoverage: .60 });
    if (!grid) continue;
    const rows = makeTable(selected, grid);
    mergeRuledCells(rows, grid, crop, scope);
    selected.forEach(token => assigned.add(token));
    tables.push({ rows, x: scope.x, y: scope.y });
  }
  for (const { tokens: used, ...table } of borderlessTables(tokens.filter(token => !assigned.has(token)), height)) {
    used.forEach(token => assigned.add(token));
    tables.push(table);
  }
  return { tables: tables.sort((a, b) => a.y - b.y || a.x - b.x),
    outside: tokens.filter(token => !assigned.has(token)) };
}

export function pageAsText(tokens) {
  return visualRows(tokens, median(tokens.map(token => token.height))).map(line => [{
    text: line.map(token => token.text).join(" "), review: line.some(token => token.confidence < 80)
  }]);
}

function headerIndex(rows) {
  const index = rows[0]?.some(cell => cell.span > 1) ? 1 : 0;
  const row = rows[index];
  if (!row || rows.length < index + 2) return -1;
  const values = row.map(cell => cell.text.trim()).filter(Boolean);
  // A record containing a quantity, amount, or code should keep its data types.
  return values.length >= 2 && values.every(value => /\p{L}/u.test(value) && !/^[-+]?\d[\d.,% ]*$/.test(value))
    ? index : -1;
}

function consistentDecimal(rows, column) {
  const found = new Set();
  for (const row of rows) {
    const value = row[column]?.text.trim().replace(/^(?:S\/\.?|US\$|USD|PEN|\$|€)\s*/i, "");
    if (!value || !/^[-+]?[0-9][0-9., ]*%?$/.test(value)) continue;
    const last = value.match(/([,.])\d{1,2}%?$/)?.[1];
    if (last) found.add(last);
    else if (value.includes(",") && value.includes(".")) found.add(value.lastIndexOf(",") > value.lastIndexOf(".") ? "," : ".");
    else if (/^[-+]?\d{1,3}(,\d{3}){2,}$/.test(value)) found.add(".");
    else if (/^[-+]?\d{1,3}(\.\d{3}){2,}$/.test(value)) found.add(",");
  }
  return found.size === 1 ? found.values().next().value : "auto";
}

export function assembleWorkbook(pages, grouping) {
  const sections = [];
  const byPosition = new Map();
  for (const page of pages) {
    const blocks = page.text.length ? page.tables.concat({ rows: page.text }) : page.tables;
    const parts = blocks.map((block, position) => {
      const header = headerIndex(block.rows);
      return { ...block, page: page.number, source: page.source, header,
        key: header >= 0 ? block.rows[header].map(cell => normalize(cell.text)).join("|") : "", position };
    });
    if (grouping === "auto" && parts.length) {
      for (const part of parts) {
        const previous = byPosition.get(part.position);
        if (part.key && previous?.key === part.key && previous.source === part.source && previous.lastPage + 1 === part.page) {
          previous.rows = previous.rows.concat(part.rows.slice(part.header + 1));
          previous.lastPage = part.page;
        } else {
          const section = { ...part, lastPage: part.page };
          sections.push(section);
          byPosition.set(part.position, section);
        }
      }
    } else if (grouping === "page" && parts.length) {
      sections.push({ parts, page: page.number, name: "Página " + page.number });
    } else sections.push(...parts);
  }
  const result = grouping === "book" && sections.length
    ? [{ parts: sections, name: "Documento" }] : sections;
  return result.map((section, index) => {
    const parts = section.parts || [section];
    const width = parts.reduce((maximum, part) => part.rows.reduce((widest, row) => Math.max(widest, row.length), maximum), 1);
    const rows = [];
    const rowContext = [];
    const headerRows = new Set();
    parts.forEach((part, partIndex) => {
      if (partIndex) {
        rows.push(Array.from({ length: width }, blank));
        rowContext.push(null);
      }
      const headers = part.rows[part.header];
      const body = part.rows.slice(part.header + 1);
      const columns = Array.from({ length: width }, (_, column) => {
        const heading = headers?.[column]?.text || "";
        const type = part.rows[0].length === 1 ? "text"
          : /\b(fecha|vencimiento|date)\b/i.test(heading) ? "date" : "auto";
        return { heading, type, decimal: consistentDecimal(body, column) };
      });
      part.rows.forEach((row, rowIndex) => {
        if (rowIndex === part.header) headerRows.add(rows.length);
        rows.push(row.concat(Array.from({ length: width - row.length }, blank)));
        rowContext.push(rowIndex < part.header ? null : columns);
      });
    });
    return { name: section.name || (width === 1 ? "Texto página " + section.page : "Tabla " + (index + 1)),
      rows, types: Array(width).fill("auto"), rowContext, headerRows, filtered: parts.length === 1 };
  });
}

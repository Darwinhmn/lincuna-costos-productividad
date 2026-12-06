import { median, spreadsheetValue, visualRows } from "./table-extraction.js";

const pointsToPixels = 96 / 72;
const identity = [1, 0, 0, 1, 0, 0];

function imageRegions({ viewport }, { fnArray, argsArray }, ops, transform) {
  let matrix = identity;
  const stack = [];
  const regions = [];
  fnArray.forEach((operation, index) => {
    const args = argsArray[index];
    if (operation === ops.save || operation === ops.paintFormXObjectBegin) {
      stack.push(matrix);
      if (operation === ops.paintFormXObjectBegin && args?.[0]) matrix = transform(matrix, args[0]);
    } else if (operation === ops.restore || operation === ops.paintFormXObjectEnd) matrix = stack.pop() ?? identity;
    else if (operation === ops.transform) matrix = transform(matrix, args);
    else if (operation === ops.paintImageXObject || operation === ops.paintInlineImageXObject) {
      const [a, b, c, d, e, f] = transform(viewport.transform, matrix);
      const xs = [e, e + a, e + c, e + a + c];
      const ys = [f, f + b, f + d, f + b + d];
      const x = Math.max(0, Math.min(...xs));
      const y = Math.max(0, Math.min(...ys));
      const width = Math.min(viewport.width, Math.max(...xs)) - x;
      const height = Math.min(viewport.height, Math.max(...ys)) - y;
      const area = width * height;
      if (width < 10 || height < 8 || area > viewport.width * viewport.height * .68) return;
      if (!regions.some(box => Math.abs(box.x - x) + Math.abs(box.y - y) < 2)) regions.push({ x, y, width, height });
    }
  });
  return regions;
}

function rulings({ data, width, height }, viewport, images, horizontal) {
  const lines = [];
  const across = horizontal ? width : height;
  const down = horizontal ? height : width;
  const acrossScale = across / (horizontal ? viewport.width : viewport.height);
  const downScale = down / (horizontal ? viewport.height : viewport.width);
  const minimum = acrossScale * (horizontal ? 26 : 11);
  let previous = [];
  for (let i = 0; i < down; i++) {
    const current = [];
    let start = -1;
    let last = -1;
    for (let pos = 0; pos <= across + 2; pos++) {
      const pixel = 4 * (horizontal ? i * width + pos : pos * width + i);
      if (pos < across && data[pixel] + data[pixel + 1] + data[pixel + 2] < 480) {
        if (start < 0) start = pos;
        last = pos;
      } else if (start >= 0 && pos - last > 2) {
        if (last - start >= minimum) {
          const existing = previous.find(rule => Math.abs(start - rule.start) <= 3 && Math.abs(last - rule.end) <= 3);
          const line = existing || { start, end: last, from: i, to: i };
          line.to = i;
          if (!existing) lines.push(line);
          current.push(line);
        }
        start = -1;
      }
    }
    previous = current;
  }
  return lines.filter(line => (line.to - line.from) / downScale <= 3.5)
    .map(line => ({ at: (line.from + line.to + 1) / (2 * downScale), start: line.start / acrossScale, end: (line.end + 1) / acrossScale }))
    .filter(rule => !images.some(box => {
      const [a, b, sizeA, sizeB] = horizontal ? [box.x, box.y, box.width, box.height] : [box.y, box.x, box.height, box.width];
      return rule.start >= a - 2 && rule.end <= a + sizeA + 2 && rule.at >= b - 2 && rule.at <= b + sizeB + 2;
    }));
}

function removeOverprintedText(tokens) {
  const kept = [];
  const lines = new Map();
  for (const token of tokens.slice().sort((a, b) => b.width - a.width)) {
    const key = token.text.replace(/\s+/g, " ").trim();
    const copies = lines.get(key) ?? [];
    const right = token.x + token.width;
    if (copies.some(copy => Math.abs(token.y - copy.y) < Math.max(2, token.height * .34) &&
        Math.min(right, copy.x + copy.width) - Math.max(token.x, copy.x) > token.width * .74)) continue;
    copies.push(token);
    lines.set(key, copies);
    kept.push(token);
  }
  return kept;
}

function visibleText(tokens, pixels, viewport) {
  const scaleX = pixels.width / viewport.width;
  const scaleY = pixels.height / viewport.height;
  return tokens.filter(token => {
    // OCR is already based on the rendered image. For embedded text, ignore
    // alternate versions of fields that the PDF paints white or covers up.
    if (token.confidence !== 100) return true;
    const left = Math.max(0, Math.floor(token.x * scaleX));
    const right = Math.min(pixels.width, Math.ceil((token.x + token.width) * scaleX));
    const top = Math.max(0, Math.floor((token.y + token.height * .12) * scaleY));
    const bottom = Math.min(pixels.height, Math.ceil((token.y + token.height * .91) * scaleY));
    let light = 0;
    let dark = 0;
    let firstInk = right;
    let lastInk = left;
    const necessary = Math.max(3, (right - left) * (bottom - top) * .035);
    for (let py = top; py < bottom; py++) for (let px = left; px < right; px++) {
      const offset = (py * pixels.width + px) * 4;
      const tone = pixels.data[offset] + pixels.data[offset + 1] + pixels.data[offset + 2];
      if (tone < 630) {
        dark++;
        firstInk = Math.min(firstInk, px);
        lastInk = Math.max(lastInk, px);
      }
      if (tone > 675) light++;
      if (dark >= necessary && light >= necessary && lastInk - firstInk + 1 >= (right - left) * .29) return true;
    }
    return false;
  });
}

function lineSegments(tokens, zones) {
  const height = median(tokens.map(token => token.height));
  return visualRows(removeOverprintedText(tokens), height).map(group => {
    const y = median(group.map(token => token.y + token.height / 2));
    const spanning = zones.filter(rule => rule.start - 1 <= y && y <= rule.end + 1).map(rule => rule.at);
    const segments = [];
    for (const token of group) {
      const previous = segments.at(-1);
      const gap = previous ? token.x - previous.right : Infinity;
      const hasLine = previous && spanning.some(x => previous.right - 1 < x && x < token.x + 1);
      const separateNumbers = previous && /[\d%]$/.test(previous.text) && /^[\dS$€]/.test(token.text) && gap > 2;
      if (previous && gap <= Math.max(2.1, token.height * .64) && !hasLine && !separateNumbers) {
        const join = /[(/%.-]$/.test(previous.text) && gap < .9 ? "" : " ";
        previous.text += join + token.text;
        previous.right = Math.max(previous.right, token.x + token.width);
        previous.review ||= token.confidence < 80;
        previous.bold &&= token.bold;
      } else segments.push({ x: token.x, right: token.x + token.width, text: token.text,
        size: token.height, bold: token.bold, review: token.confidence < 80 });
    }
    return { y, top: Math.min(...group.map(token => token.y)), segments };
  });
}

function sheetAxes(limit, stops, tolerance) {
  const result = [0];
  for (const stop of stops.filter(stop => stop > tolerance && stop < limit - tolerance).sort((a, b) => a - b)) {
    if (stop - result.at(-1) >= tolerance) result.push(stop);
  }
  result.push(limit);
  return result;
}

function nearest(stops, point) {
  let minimum = 0;
  let maximum = stops.length - 1;
  while (maximum - minimum > 1) {
    const mid = (maximum + minimum) >>> 1;
    if (stops[mid] > point) maximum = mid;
    else minimum = mid;
  }
  return point - stops[minimum] < stops[maximum] - point ? minimum : maximum;
}

function atOrAfter(stops, point) {
  const index = nearest(stops, point);
  return Math.min(stops.length - 1, stops[index] < point ? index + 1 : index);
}

function fractionalPosition(stops, point) {
  let index = nearest(stops, point);
  if (index > 0 && stops[index] > point) index--;
  const size = stops[index + 1] - stops[index];
  return index + (size > 0 ? (point - stops[index]) / size : 0);
}

function layoutValue(text) {
  const raw = text.trim();
  const isDate = /^(?:\d{1,2}[/.-]\d{1,2}[/.-]\d{4}|\d{4}-\d{2}-\d{2})$/.test(raw);
  if (/^\d{8,}$/.test(raw)) return { value: text };
  return spreadsheetValue(text, isDate ? "date" : "auto");
}

function readImage(canvas, viewport, box) {
  const scaleX = canvas.width / viewport.width;
  const scaleY = canvas.height / viewport.height;
  const image = document.createElement("canvas");
  image.width = Math.ceil(box.width * scaleX);
  image.height = Math.ceil(box.height * scaleY);
  image.getContext("2d").drawImage(canvas, box.x * scaleX, box.y * scaleY, image.width, image.height, 0, 0, image.width, image.height);
  return { ...box, base64: image.toDataURL("image/png") };
}

export function preparePageLayout(page, canvas, tokens, operators, ops, transform) {
  const { viewport } = page;
  const images = imageRegions(page, operators, ops, transform);
  if (!tokens.length && !images.length) return null;
  const context = canvas.getContext("2d");
  const pixels = context.getImageData(0, 0, canvas.width, canvas.height);
  const horizontal = rulings(pixels, viewport, images, true);
  const vertical = rulings(pixels, viewport, images, false);
  let detectedTables = null;
  const lines = lineSegments(visibleText(tokens, pixels, viewport), vertical);
  const xGuides = vertical.map(rule => rule.at);
  for (const line of lines) {
    const crossing = vertical.filter(rule => line.y >= rule.start - 1 && line.y <= rule.end + 1).map(rule => rule.at);
    const guides = sheetAxes(viewport.width, crossing, 6).slice(1, -1);
    const assigned = guides.length >= 4 ? line.segments.filter(cell => cell.x >= guides[0] && cell.right <= guides.at(-1) + 3) : [];
    if (assigned.length >= 4) detectedTables = { guides, y: line.y };
    const current = assigned.length >= 4 ? { guides, y: line.y } : detectedTables;
    if (!current || line.y - current.y > 145) continue;
    const found = line.segments.filter(cell => cell.x >= current.guides[0] && cell.right <= current.guides.at(-1) + 3);
    const description = current.guides.slice(0, -1).reduce((widest, value, index) => {
      const size = current.guides[index + 1] - value;
      return size > widest.size ? { left: value, size } : widest;
    }, { left: 0, size: 0 });
    const continuation = found.length === 1 && line.segments.length === 1 && description.size > 80 &&
      found[0].x < description.left + 12 && found[0].x >= description.left - 1 && line.y - current.y < 75;
    if (assigned.length < 4 && found.length < 4 && !continuation) continue;
    const lookup = new Set();
    for (const segment of found) {
      const left = current.guides.findLast(value => value <= segment.x + 1);
      const right = current.guides.find(value => value > left + 1);
      if (right === undefined || segment.right > right + 2.5 || lookup.has(left)) continue;
      lookup.add(left);
      segment.anchor = left;
      segment.limit = continuation ? null : right;
      segment.align = assigned.length >= 4 ? "center"
        : typeof layoutValue(segment.text).value === "number" ? "right" : "left";
    }
  }
  const x = sheetAxes(viewport.width, xGuides.concat(images.map(box => box.x),
    lines.flatMap(line => line.segments.map(segment => segment.anchor ?? segment.x))), 5);
  const y = sheetAxes(viewport.height, horizontal.map(rule => rule.at).concat(
    images.map(box => box.y), lines.map(line => Math.max(0, line.top - 1))), 4);
  const rows = new Map();
  for (const line of lines) {
    const row = Math.min(y.length - 2, nearest(y, Math.max(0, line.top - 1)));
    const entries = rows.get(row) ?? [];
    for (const segment of line.segments) {
      const column = Math.min(x.length - 2, nearest(x, segment.anchor ?? segment.x));
      const end = segment.limit ? nearest(x, segment.limit) : atOrAfter(x, segment.right + Math.max(3, segment.size * .8));
      const same = entries.find(entry => entry.column === column);
      if (same) {
        same.text += " " + segment.text;
        same.end = Math.max(same.end, end);
        same.review ||= segment.review;
      } else entries.push({ ...segment, column, end });
    }
    rows.set(row, entries);
  }
  return { x, y, rows, horizontal, vertical, images: images.map(box => readImage(canvas, viewport, box)) };
}

export function renderPageWorksheet(workbook, name, layout) {
  const { x, y, rows, horizontal, vertical, images } = layout;
  const sheet = workbook.addWorksheet(name, {
    views: [{ showGridLines: false }],
    pageSetup: { fitToPage: true, fitToWidth: 1, fitToHeight: 1, paperSize: 9,
      orientation: x.at(-1) > y.at(-1) ? "landscape" : "portrait",
      margins: { left: .1, right: .1, top: .1, bottom: .1, header: 0, footer: 0 } }
  });
  for (let column = 0; column < x.length - 1; column++) {
    const pixels = (x[column + 1] - x[column]) * pointsToPixels;
    sheet.getColumn(column + 1).width = Math.max(.55, pixels / 7);
  }
  for (let row = 0; row < y.length - 1; row++) sheet.getRow(row + 1).height = Math.max(4.5, y[row + 1] - y[row]);
  for (const [row, entries] of rows) {
    entries.sort((a, b) => a.column - b.column);
    entries.forEach((entry, index) => {
      const { column, text } = entry;
      const next = entries[index + 1]?.column ?? x.length - 1;
      const boundary = Math.min(next, Math.max(column + 1, entry.end));
      if (boundary - column > 1) sheet.mergeCells(row + 1, column + 1, row + 1, boundary);
      const target = sheet.getCell(row + 1, column + 1);
      const formatted = layoutValue(text);
      target.value = formatted.value;
      if (formatted.format) target.numFmt = formatted.format;
      target.font = { name: "Arial", size: Math.min(21, Math.max(6, Math.round(entry.size))), bold: Boolean(entry.bold) };
      target.alignment = { vertical: "top", horizontal: entry.align ?? "left", shrinkToFit: true };
      if (entry.review || formatted.review) target.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFEAB3" } };
    });
  }
  const borderStyle = { style: "thin", color: { argb: "FF202020" } };
  const horizontalAt = new Map();
  const verticalAt = new Map();
  for (const rule of horizontal) {
    const row = nearest(y, rule.at);
    const local = horizontalAt.get(row) ?? [];
    local.push(rule);
    horizontalAt.set(row, local);
  }
  for (const rule of vertical) {
    const column = nearest(x, rule.at);
    const local = verticalAt.get(column) ?? [];
    local.push(rule);
    verticalAt.set(column, local);
  }
  const covers = (rules, from, to) => rules?.some(rule => rule.start <= from + 2.5 && rule.end >= to - 2.5);
  for (let row = 0; row < y.length - 1; row++) for (let column = 0; column < x.length - 1; column++) {
    const border = {};
    if (covers(horizontalAt.get(row), x[column], x[column + 1])) border.top = borderStyle;
    if (covers(horizontalAt.get(row + 1), x[column], x[column + 1])) border.bottom = borderStyle;
    if (covers(verticalAt.get(column), y[row], y[row + 1])) border.left = borderStyle;
    if (covers(verticalAt.get(column + 1), y[row], y[row + 1])) border.right = borderStyle;
    if (Object.keys(border).length) {
      const cell = sheet.getCell(row + 1, column + 1);
      cell.style = { ...cell.style, border };
    }
  }
  for (const image of images) {
    const id = workbook.addImage({ base64: image.base64, extension: "png" });
    sheet.addImage(id, { tl: { col: fractionalPosition(x, image.x), row: fractionalPosition(y, image.y) },
      br: { col: fractionalPosition(x, image.x + image.width), row: fractionalPosition(y, image.y + image.height) }, editAs: "oneCell" });
  }
  return sheet;
}

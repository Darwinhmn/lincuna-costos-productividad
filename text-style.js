function commonColor(pixels, include = () => true) {
  const buckets = new Map();
  for (let i = 0; i < pixels.length; i += 4) {
    const color = [pixels[i], pixels[i + 1], pixels[i + 2]];
    if (!include(color)) continue;
    const key = color.map(value => value >> 4).join(",");
    const bucket = buckets.get(key) ?? { count: 0, sum: [0, 0, 0] };
    bucket.count++;
    color.forEach((value, index) => { bucket.sum[index] += value; });
    buckets.set(key, bucket);
  }
  let best;
  for (const bucket of buckets.values()) if (!best || bucket.count > best.count) best = bucket;
  return best?.sum.map(value => Math.round(value / best.count));
}

const distance = (a, b) => a.reduce((sum, value, i) => sum + Math.abs(value - b[i]), 0);
const hex = color => "#" + color.map(value => value.toString(16).padStart(2, "0")).join("");

export function sampleTextStyle(canvas, viewport, box) {
  const sx = canvas.width / viewport.width;
  const sy = canvas.height / viewport.height;
  const x = Math.max(0, Math.floor(box.x * sx));
  const y = Math.max(0, Math.floor(box.y * sy));
  const bottom = box.baseline + Math.max(2, box.size * 0.32);
  const width = Math.min(canvas.width - x, Math.ceil(box.width * sx));
  const height = Math.min(canvas.height - y, Math.ceil(bottom * sy) - y);
  if (width < 4 || height < 4) return {};

  const context = canvas.getContext("2d");
  const image = context.getImageData(x, y, width, height);
  const background = commonColor(image.data) ?? [255, 255, 255];
  const base = Math.max(1, Math.min(height, Math.round(box.baseline * sy) - y));
  const dark = commonColor(image.data.subarray(0, base * 4 * width), color => distance(color, background) > 180);
  let underline = false;
  let underlineOffset = Math.max(1, box.size * 0.11);
  const far = Math.min(height - 1, base + Math.ceil(box.size * 0.26 * sy));
  for (let row = Math.max(0, base - Math.round(0.4 * sy)); row <= far; row++) {
    let run = 0;
    let maxRun = 0;
    for (let col = 0; col < width; col++) {
      const i = (row * width + col) * 4;
      const color = image.data.subarray(i, i + 3);
      run = distance(color, background) > 110 ? run + 1 : 0;
      maxRun = Math.max(run, maxRun);
    }
    if (maxRun / width >= 0.8) {
      underline = true;
      underlineOffset = Math.max(0.5, (row + y + 0.5) / sy - box.baseline);
      break;
    }
  }
  return { background: hex(background), color: dark ? hex(dark) : "#161616", underline, underlineOffset };
}

export function wrapText(text, width, measure) {
  const lines = [];
  for (const paragraph of text.split("\n")) {
    let line = "";
    for (const word of paragraph.trim().split(/\s+/)) {
      const candidate = line ? line + " " + word : word;
      if (line && measure(candidate) > width) {
        lines.push(line);
        line = word;
      } else line = candidate;
    }
    lines.push(line);
  }
  return lines;
}

function median(values) {
  values.sort((a, b) => a - b);
  return values[values.length >> 1];
}

function sampleBorder(source, viewport, box) {
  const margin = Math.min(24, Math.max(8, Math.min(box.width, box.height) * .35));
  const left = Math.max(0, box.x - margin);
  const top = Math.max(0, box.y - margin);
  const right = Math.min(viewport.width, box.x + box.width + margin);
  const bottom = Math.min(viewport.height, box.y + box.height + margin);
  const canvas = document.createElement("canvas");
  canvas.width = Math.min(480, Math.ceil(right - left));
  canvas.height = Math.min(480, Math.ceil(bottom - top));
  const context = canvas.getContext("2d", { alpha: false });
  const sx = source.width / viewport.width;
  const sy = source.height / viewport.height;
  context.drawImage(source, left * sx, top * sy, (right - left) * sx, (bottom - top) * sy,
    0, 0, canvas.width, canvas.height);
  const { data } = context.getImageData(0, 0, canvas.width, canvas.height);
  const scaleX = canvas.width / (right - left);
  const scaleY = canvas.height / (bottom - top);
  const points = [];

  function collect(x, y, band) {
    const px = Math.floor((x - left) * scaleX);
    const py = Math.floor((y - top) * scaleY);
    const channels = [[], [], []];
    for (let row = Math.max(0, py - 1); row <= Math.min(canvas.height - 1, py + 1); row++) {
      for (let column = Math.max(0, px - 1); column <= Math.min(canvas.width - 1, px + 1); column++) {
        const dx = left + (column + .5) / scaleX;
        const dy = top + (row + .5) / scaleY;
        if (dx >= box.x && dx <= box.x + box.width && dy >= box.y && dy <= box.y + box.height) continue;
        const offset = (row * canvas.width + column) * 4;
        for (let channel = 0; channel < 3; channel++) channels[channel].push(data[offset + channel]);
      }
    }
    if (channels[0].length) points.push({ x: (x - box.x) / box.width - .5, y: (y - box.y) / box.height - .5,
      weight: band, color: channels.map(median) });
  }

  for (const [depth, weight] of [[.28, 2], [.7, 1]]) {
    const above = box.y - (box.y - top) * depth;
    const below = box.y + box.height + (bottom - box.y - box.height) * depth;
    const before = box.x - (box.x - left) * depth;
    const after = box.x + box.width + (right - box.x - box.width) * depth;
    for (let index = 0; index < 24; index++) {
      const fraction = (index + .5) / 24;
      const x = box.x + fraction * box.width;
      const y = box.y + fraction * box.height;
      if (box.y - top >= 2) collect(x, above, weight);
      if (bottom - box.y - box.height >= 2) collect(x, below, weight);
      if (box.x - left >= 2) collect(before, y, weight);
      if (right - box.x - box.width >= 2) collect(after, y, weight);
    }
  }
  return points;
}

function fitColor(points, weights) {
  const matrix = Array.from({ length: 3 }, () => Array(6).fill(0));
  for (const [index, { x, y, color }] of points.entries()) {
    const coordinates = [1, x, y];
    for (const [row, coordinate] of coordinates.entries()) {
      const weighted = coordinate * weights[index];
      for (let column = 0; column < 3; column++) {
        matrix[row][column] += weighted * coordinates[column];
        matrix[row][column + 3] += weighted * color[column];
      }
    }
  }
  // A little regularization also covers selections with samples on a single edge.
  matrix[1][1] += .25;
  matrix[2][2] += .25;
  for (let pivot = 0; pivot < 3; pivot++) {
    const divisor = matrix[pivot][pivot];
    for (let column = pivot; column < 6; column++) matrix[pivot][column] /= divisor;
    for (let row = 0; row < 3; row++) {
      if (row === pivot) continue;
      const multiple = matrix[row][pivot];
      for (let column = pivot; column < 6; column++) matrix[row][column] -= multiple * matrix[pivot][column];
    }
  }
  return matrix.map(row => row.slice(3));
}

export function buildBackgroundPatch(source, viewport, box) {
  const samples = sampleBorder(source, viewport, box);
  if (!samples.length) return null;
  let weights = samples.map(sample => sample.weight);
  let [base, across, down] = fitColor(samples, weights);
  for (let pass = 0; pass < 3; pass++) {
    const residuals = samples.map(({ x, y, color }) =>
      Math.max(...color.map((value, channel) => Math.abs(value - base[channel] - across[channel] * x - down[channel] * y))));
    const limit = Math.max(5, median(residuals.slice()) * 2.2);
    weights = samples.map((sample, index) => sample.weight / (1 + (residuals[index] / limit) ** 4));
    [base, across, down] = fitColor(samples, weights);
  }
  const canvas = document.createElement("canvas");
  canvas.width = canvas.height = 48;
  const context = canvas.getContext("2d", { alpha: false });
  const image = context.createImageData(canvas.width, canvas.height);
  for (let row = 0; row < canvas.height; row++) {
    const y = row / (canvas.height - 1) - .5;
    for (let column = 0; column < canvas.width; column++) {
      const x = column / (canvas.width - 1) - .5;
      const offset = (row * canvas.width + column) * 4;
      for (let channel = 0; channel < 3; channel++) {
        image.data[offset + channel] = base[channel] + across[channel] * x + down[channel] * y;
      }
      image.data[offset + 3] = 255;
    }
  }
  context.putImageData(image, 0, 0);
  return canvas.toDataURL("image/png");
}

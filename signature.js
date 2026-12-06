const isLatinText = text => !/[^\u0020-\u007e\u00a0-\u00ff€–—‘’“”•…]/u.test(text);

export { isLatinText };

export function configureSignature(ui, onReady) {
  const buttons = [...ui.signatureDialog.querySelectorAll("[data-sign-mode]")];
  const pad = ui.signaturePad;
  const context = pad.getContext("2d");
  let mode = "type";
  let kind;
  let drawing = null;
  let hasInk = false;
  let busy = false;

  function clearPad() {
    drawing = null;
    hasInk = false;
    context.clearRect(0, 0, pad.width, pad.height);
  }

  function pickMode(next) {
    mode = next;
    for (const button of buttons) button.setAttribute("aria-pressed", String(button.dataset.signMode === mode));
    ui.signatureTextField.hidden = mode !== "type";
    ui.signatureDrawField.hidden = mode !== "draw";
    ui.signatureImageField.hidden = mode !== "image";
    ui.signatureStatus.textContent = "";
  }

  function open(nextKind) {
    kind = nextKind;
    ui.signatureTitle.textContent = kind === "initials" ? "Añadir iniciales" : "Añadir firma";
    ui.signatureText.maxLength = kind === "initials" ? 12 : 80;
    ui.signatureForm.reset();
    clearPad();
    pickMode("type");
    ui.signatureDialog.showModal();
    ui.signatureText.focus();
  }

  function point(event) {
    const rect = pad.getBoundingClientRect();
    return [(event.clientX - rect.left) * pad.width / rect.width, (event.clientY - rect.top) * pad.height / rect.height];
  }

  pad.addEventListener("pointerdown", event => {
    if (event.button !== 0 || drawing !== null) return;
    drawing = event.pointerId;
    pad.setPointerCapture(drawing);
    context.beginPath();
    context.moveTo(...point(event));
  });
  pad.addEventListener("pointermove", event => {
    if (drawing !== event.pointerId) return;
    context.strokeStyle = "#23382a";
    context.lineWidth = 6;
    context.lineCap = "round";
    context.lineJoin = "round";
    context.lineTo(...point(event));
    context.stroke();
    hasInk = true;
  });
  for (const type of ["pointerup", "pointercancel", "lostpointercapture"]) {
    pad.addEventListener(type, event => { if (drawing === event.pointerId) drawing = null; });
  }

  function croppedPad() {
    const { width, height } = pad;
    const { data } = context.getImageData(0, 0, width, height);
    let left = width;
    let right = 0;
    let top = height;
    let bottom = 0;
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        if (!data[4 * (y * width + x) + 3]) continue;
        left = Math.min(left, x);
        top = Math.min(top, y);
        right = Math.max(right, x);
        bottom = Math.max(bottom, y);
      }
    }
    return bitmapSignature(pad, left, top, right - left + 1, bottom - top + 1);
  }

  function bitmapSignature(image, x, y, width, height) {
    const scale = Math.min(1, 900 / Math.max(width, height));
    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(width * scale));
    canvas.height = Math.max(1, Math.round(height * scale));
    canvas.getContext("2d").drawImage(image, x, y, width, height, 0, 0, canvas.width, canvas.height);
    return { type: "signature-image", image: canvas.toDataURL("image/png"), ratio: width / height, kind };
  }

  ui.addSignature.onclick = () => open("signature");
  ui.addInitials.onclick = () => open("initials");
  ui.clearSignature.onclick = clearPad;
  ui.cancelSignature.onclick = () => { if (!busy) ui.signatureDialog.close(); };
  ui.signatureDialog.addEventListener("cancel", event => { if (busy) event.preventDefault(); });
  for (const button of buttons) button.onclick = () => { if (!busy) pickMode(button.dataset.signMode); };
  ui.signatureForm.addEventListener("submit", async event => {
    event.preventDefault();
    if (busy) return;
    busy = true;
    ui.applySignature.disabled = true;
    try {
      let edit;
      if (mode === "type") {
        const text = ui.signatureText.value.trim();
        if (!text || !isLatinText(text)) throw Error("Escribe una firma con caracteres latinos.");
        edit = { type: "signature", text, size: 21, kind };
      } else if (mode === "draw") {
        if (!hasInk) throw Error("Dibuja tu firma en el recuadro.");
        edit = croppedPad();
      } else {
        const file = ui.signatureImage.files[0];
        if (!file || !["image/png", "image/jpeg"].includes(file.type) || file.size > 12_000_000) {
          throw Error("Selecciona una imagen PNG o JPEG de hasta 12 MB.");
        }
        const bitmap = await createImageBitmap(file).catch(() => { throw Error("No se pudo leer la imagen de la firma."); });
        try { edit = bitmapSignature(bitmap, 0, 0, bitmap.width, bitmap.height); }
        finally { bitmap.close(); }
      }
      ui.signatureDialog.close();
      onReady(edit);
    } catch (error) {
      ui.signatureStatus.textContent = error.message;
    } finally {
      ui.applySignature.disabled = false;
      busy = false;
    }
  });
}

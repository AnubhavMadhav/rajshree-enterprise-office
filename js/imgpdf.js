// Photos -> one A4 PDF (for EPFO / ESIC receipts, bank statement etc.)
export async function imageToJpeg(file, maxSide = 1800, quality = 0.82) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error("Could not open the photo")); i.src = url; });
    const s = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight));
    const c = document.createElement("canvas");
    c.width = Math.round(img.naturalWidth * s); c.height = Math.round(img.naturalHeight * s);
    const g = c.getContext("2d");
    g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height);
    g.drawImage(img, 0, 0, c.width, c.height);
    const blob = await new Promise((res) => c.toBlob(res, "image/jpeg", quality));
    return { bytes: new Uint8Array(await blob.arrayBuffer()), w: c.width, h: c.height, thumb: c.toDataURL("image/jpeg", 0.5) };
  } finally { URL.revokeObjectURL(url); }
}

export async function imagesToPdf(images, title = "Document") {
  const { PDFDocument } = window.PDFLib;
  const doc = await PDFDocument.create();
  doc.setTitle(title);
  const A4 = [595.28, 841.89], M = 24;
  for (const im of images) {
    const j = await doc.embedJpg(im.bytes);
    const land = im.w > im.h * 1.15;
    const page = doc.addPage(land ? [A4[1], A4[0]] : A4);
    const W = page.getWidth() - 2 * M, H = page.getHeight() - 2 * M;
    const s = Math.min(W / im.w, H / im.h);
    page.drawImage(j, { x: (page.getWidth() - im.w * s) / 2, y: (page.getHeight() - im.h * s) / 2, width: im.w * s, height: im.h * s });
  }
  return await doc.save();
}

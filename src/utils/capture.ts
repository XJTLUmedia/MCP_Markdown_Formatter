import { toPng } from 'html-to-image';
import { jsPDF } from 'jspdf';

export async function captureDocument(element: HTMLElement) {
  await document.fonts.ready;
  return toPng(element, {
    backgroundColor: '#ffffff',
    pixelRatio: 2,
    includeQueryParams: true,
    skipFonts: !element.querySelector('.katex'),
    // Remote images can display in the preview but disallow embedding in a canvas.
    // Only change the cloned image used for export.
    onImageErrorHandler(event) {
      if (typeof event !== 'string' && event.target instanceof HTMLImageElement) {
        const image = event.target;
        image.replaceWith(document.createTextNode(image.alt || '[Image unavailable]'));
      }
    },
  });
}

export async function capturePdf(element: HTMLElement) {
  const image = await captureDocument(element);
  const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4', compress: true });
  const { width, height } = pdf.getImageProperties(image);
  const pageWidth = pdf.internal.pageSize.getWidth();
  const pageHeight = pdf.internal.pageSize.getHeight();
  const imageHeight = height * pageWidth / width;
  for (let offset = 0; offset < imageHeight; offset += pageHeight) {
    if (offset) pdf.addPage();
    pdf.addImage(image, 'PNG', 0, -offset, pageWidth, imageHeight, 'document', 'FAST');
  }
  return pdf;
}

export interface RenderedVisionPage {
  mimeType: "image/jpeg";
  bytes: Uint8Array;
  fileName: string;
}

const DEFAULT_MAX_PAGES = 3;
const DEFAULT_SCALE = 2;
const DEFAULT_MAX_TOTAL_BYTES = 3.2 * 1024 * 1024;

function canvasToJpegBytes(
  canvas: HTMLCanvasElement,
  quality: number
): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (!blob) {
          reject(new Error("JPEG izris strani ni uspel."));
          return;
        }
        void blob.arrayBuffer().then(
          (buffer) => resolve(new Uint8Array(buffer)),
          (err) => reject(err)
        );
      },
      "image/jpeg",
      quality
    );
  });
}

/**
 * Izriše prve strani PDF-ja v visoki ločljivosti za Gemini Vision.
 * Ob napaki vrne prazen seznam, da klicatelj uporabi surovi PDF.
 */
export async function renderPdfPagesForVision(
  pdfBytes: Uint8Array,
  options?: {
    maxPages?: number;
    scale?: number;
    maxTotalBytes?: number;
  }
): Promise<RenderedVisionPage[]> {
  if (typeof document === "undefined" || pdfBytes.byteLength === 0) {
    return [];
  }

  const maxPages = options?.maxPages ?? DEFAULT_MAX_PAGES;
  const maxTotalBytes = options?.maxTotalBytes ?? DEFAULT_MAX_TOTAL_BYTES;
  let scale = options?.scale ?? DEFAULT_SCALE;

  try {
    const pdfjsLib = await import("pdfjs-dist");
    pdfjsLib.GlobalWorkerOptions.workerSrc = "/pdf.worker.min.mjs";
    const loadingTask = pdfjsLib.getDocument({ data: pdfBytes.slice() });
    const pdf = await loadingTask.promise;
    const pageCount = Math.min(pdf.numPages, maxPages);
    if (pageCount < 1) {
      await pdf.destroy();
      return [];
    }

    const renderOnce = async (renderScale: number, quality: number) => {
      const pages: RenderedVisionPage[] = [];
      for (let pageNumber = 1; pageNumber <= pageCount; pageNumber++) {
        const page = await pdf.getPage(pageNumber);
        const viewport = page.getViewport({ scale: renderScale });
        const canvas = document.createElement("canvas");
        canvas.width = Math.max(1, Math.floor(viewport.width));
        canvas.height = Math.max(1, Math.floor(viewport.height));
        const context = canvas.getContext("2d");
        if (!context) {
          throw new Error("Canvas 2D ni na voljo.");
        }
        await page.render({ canvasContext: context, viewport }).promise;
        const bytes = await canvasToJpegBytes(canvas, quality);
        pages.push({
          mimeType: "image/jpeg",
          bytes,
          fileName: `stran-${pageNumber}.jpg`,
        });
        canvas.width = 0;
        canvas.height = 0;
      }
      return pages;
    };

    let pages = await renderOnce(scale, 0.86);
    let total = pages.reduce((sum, page) => sum + page.bytes.byteLength, 0);
    if (total > maxTotalBytes) {
      pages = await renderOnce(scale, 0.72);
      total = pages.reduce((sum, page) => sum + page.bytes.byteLength, 0);
    }
    if (total > maxTotalBytes && scale > 1.35) {
      scale = 1.35;
      pages = await renderOnce(scale, 0.7);
      total = pages.reduce((sum, page) => sum + page.bytes.byteLength, 0);
    }

    await pdf.destroy();
    if (total > maxTotalBytes) {
      return [];
    }
    return pages;
  } catch {
    return [];
  }
}

(function () {
  "use strict";

  const core = globalThis.InvoiceCore;

  function bytesFromBundle(group, name) {
    const encoded = globalThis.InvoicePdfAssets?.[group]?.[name];
    if (!encoded) throw new Error("本地 PDF 字库未包含 " + name);
    return Uint8Array.from(atob(encoded), character => character.charCodeAt(0));
  }

  class CMapReaderFactory {
    async fetch({ name }) {
      return { cMapData: bytesFromBundle("cmaps", name + ".bcmap"), compressionType: 1 };
    }
  }

  class StandardFontDataFactory {
    async fetch({ filename }) {
      return bytesFromBundle("standard_fonts", filename);
    }
  }

  async function parse(file) {
    let task;
    let data;
    try {
      data = new Uint8Array(await file.arrayBuffer());
    } catch {
      return core.failed("FAILED_UNKNOWN", "无法读取此文件，请检查文件是否可打开后重新导入");
    }
    try {
      // Loading pdf.worker as a classic script enables PDF.js's in-page worker for file://.
      task = pdfjsLib.getDocument({
        data,
        CMapReaderFactory,
        StandardFontDataFactory,
        cMapPacked: true,
        useWorkerFetch: false,
        isEvalSupported: false,
        disableFontFace: true,
      });
      const pdf = await task.promise;
      const lines = [];
      for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber++) {
        const page = await pdf.getPage(pageNumber);
        const { items } = await page.getTextContent();
        const viewport = page.getViewport({ scale: 1 });
        lines.push(...core.linesFromTextItems(items, pageNumber, viewport.transform));
        page.cleanup();
      }
      return core.parseLines(lines);
    } catch (error) {
      if (error.name === "PasswordException") return core.failed("FAILED_ENCRYPTED");
      if (error.name === "InvalidPDFException") {
        return core.failed("FAILED_UNKNOWN", "PDF 文件损坏或格式无效，请检查原文件");
      }
      return core.failed("FAILED_UNKNOWN");
    } finally {
      await task?.destroy().catch(() => {});
    }
  }

  globalThis.InvoicePDF = { parse };
})();

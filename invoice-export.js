(function () {
  "use strict";

  const core = globalThis.InvoiceCore;
  const headers = [
    "序号", "状态", "开票日期", "发票类型", "发票号码", "销售方名称", "购买方名称",
    "项目摘要", "不含税金额", "税额", "价税合计", "原文件名", "重命名后文件名", "核查备注",
  ];
  const moneyFields = ["amountExclTax", "taxAmount", "totalAmount"];
  const excelType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

  function rowFor(record, index) {
    return [
      index + 1, core.statusNames[record.status], record.issueDate, record.invoiceType,
      record.invoiceNumber, record.sellerName, record.buyerName, record.itemSummary,
      ...moneyFields.map(field => record[field] ?? ""),
      record.originalFileName, record.newFileName,
      [record.duplicateReason, ...record.complianceWarnings].filter(Boolean).join("；") || null,
    ];
  }

  function xmlElement(doc, localName, attributes) {
    const element = doc.createElementNS(doc.documentElement.namespaceURI, localName);
    for (const [name, value] of Object.entries(attributes)) element.setAttribute(name, value);
    return element;
  }

  async function highlightMissing(bytes, missing) {
    if (missing.size === 0) return new Blob([bytes], { type: excelType });

    // SheetJS CE writes the workbook. Add an OOXML fill to its blank amount cells.
    const archive = await JSZip.loadAsync(bytes);
    const stylePath = "xl/styles.xml";
    const sheetPath = "xl/worksheets/sheet1.xml";
    const [styleXml, sheetXml] = await Promise.all(
      [stylePath, sheetPath].map(path => archive.file(path).async("string"))
    );
    const parser = new DOMParser();
    const style = parser.parseFromString(styleXml, "application/xml");
    const sheet = parser.parseFromString(sheetXml, "application/xml");
    const fills = style.getElementsByTagNameNS("*", "fills")[0];
    const formats = style.getElementsByTagNameNS("*", "cellXfs")[0];
    const fillId = fills.children.length;
    const styleId = formats.children.length;
    const fill = xmlElement(style, "fill", {});
    const pattern = xmlElement(style, "patternFill", { patternType: "solid" });
    pattern.append(xmlElement(style, "fgColor", { rgb: "FFFFF2B3" }), xmlElement(style, "bgColor", { indexed: "64" }));
    fill.append(pattern);
    fills.append(fill);
    fills.setAttribute("count", fills.children.length);
    formats.append(xmlElement(style, "xf", {
      numFmtId: "0", fontId: "0", fillId, borderId: "0", xfId: "0", applyFill: "1",
    }));
    formats.setAttribute("count", formats.children.length);

    for (const cell of sheet.getElementsByTagNameNS("*", "c")) {
      if (!missing.has(cell.getAttribute("r"))) continue;
      cell.removeAttribute("t");
      cell.setAttribute("s", styleId);
      cell.replaceChildren();
    }
    const serializer = new XMLSerializer();
    archive.file(stylePath, serializer.serializeToString(style));
    archive.file(sheetPath, serializer.serializeToString(sheet));
    return archive.generateAsync({ type: "blob", compression: "DEFLATE", mimeType: excelType });
  }

  async function workbook(records) {
    const rows = [headers, ...records.map(rowFor)];
    const dataEnd = rows.length;
    rows.push(["合计", null, null, null, null, null, null, null, null, null, null]);
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    const missing = new Set();
    moneyFields.forEach((field, index) => {
      const column = String.fromCharCode(73 + index);
      records.forEach((record, row) => {
        const address = column + (row + 2);
        if (record[field] === null) missing.add(address);
        else sheet[address].z = "#,##0.00";
      });
      sheet[column + (dataEnd + 1)] = {
        t: "n", f: "SUM(" + column + "2:" + column + dataEnd + ")",
        v: core.sumAmounts(records, field), z: "#,##0.00",
      };
    });
    sheet["!ref"] = "A1:N" + (dataEnd + 1);
    sheet["!cols"] = [7, 12, 13, 19, 25, 28, 28, 27, 14, 12, 14, 37, 53, 60].map(wch => ({ wch }));
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, "报销汇总台账");
    const bytes = XLSX.write(book, { bookType: "xlsx", type: "array", compression: true });
    return highlightMissing(bytes, missing);
  }

  async function zip(records) {
    const archive = new JSZip();
    for (const record of records) archive.file(record.newFileName, await record.fileObj.arrayBuffer());
    return archive.generateAsync({ type: "blob", mimeType: "application/zip" });
  }

  async function printSheet(records, perPage) {
    if (perPage !== 2 && perPage !== 4) throw new Error("请选择 A4 一页 2 张或 4 张。");
    const { PDFDocument, degrees, rgb } = PDFLib;
    const doc = await PDFDocument.create();
    const sheetWidth = 595.28;
    const sheetHeight = 841.89;
    const margin = 24;
    const gap = 16;
    const columns = perPage / 2;
    const cellWidth = (sheetWidth - 2 * margin - (columns - 1) * gap) / columns;
    const cellHeight = (sheetHeight - 2 * margin - gap) / 2;
    const cutLine = { color: rgb(0.65, 0.65, 0.65), dashArray: [4, 4] };
    let page;
    let slot = 0;

    for (const record of records) {
      try {
        const source = await PDFDocument.load(await record.fileObj.arrayBuffer());
        const pages = source.getPages();
        if (!pages.length) throw new Error("PDF 没有页面");
        for (const sourcePage of pages) {
          const { x, y, width, height } = sourcePage.getCropBox();
          if (!(width > 0 && height > 0)) throw new Error("PDF 页面尺寸无效");
          // A blank page can lack a content stream. It still occupies its original place.
          if (!sourcePage.node.Contents()) sourcePage.pushOperators();
          const embedded = await doc.embedPage(sourcePage, { left: x, bottom: y, right: x + width, top: y + height });
          await embedded.embed();

          if (slot === 0) {
            page = doc.addPage([sheetWidth, sheetHeight]);
            page.drawLine({
              ...cutLine, start: { x: margin, y: sheetHeight / 2 }, end: { x: sheetWidth - margin, y: sheetHeight / 2 },
            });
            if (columns === 2) page.drawLine({
              ...cutLine, start: { x: sheetWidth / 2, y: margin }, end: { x: sheetWidth / 2, y: sheetHeight - margin },
            });
          }
          const rotation = ((sourcePage.getRotation().angle % 360) + 360) % 360;
          const sideways = rotation === 90 || rotation === 270;
          const visibleWidth = sideways ? height : width;
          const visibleHeight = sideways ? width : height;
          const scale = Math.min(cellWidth / visibleWidth, cellHeight / visibleHeight);
          const row = Math.floor(slot / columns);
          const left = margin + (slot % columns) * (cellWidth + gap) + (cellWidth - visibleWidth * scale) / 2;
          const bottom = sheetHeight - margin - (row + 1) * cellHeight - row * gap + (cellHeight - visibleHeight * scale) / 2;
          const shiftX = rotation === 180 ? width : rotation === 270 ? height : 0;
          const shiftY = rotation === 90 ? width : rotation === 180 ? height : 0;
          page.drawPage(embedded, {
            x: left + shiftX * scale, y: bottom + shiftY * scale,
            width: width * scale, height: height * scale, rotate: degrees(-rotation),
          });
          slot = (slot + 1) % perPage;
        }
      } catch (error) {
        throw new Error("无法拼版「" + record.originalFileName + "」，请检查原 PDF。", { cause: error });
      }
    }
    return new Blob([await doc.save()], { type: "application/pdf" });
  }

  globalThis.InvoiceExport = { workbook, zip, printSheet };
})();

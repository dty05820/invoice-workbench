(function () {
  "use strict";

  const core = globalThis.InvoiceCore;
  const headers = [
    "序号", "状态", "开票日期", "发票类型", "发票号码", "销售方名称", "购买方名称",
    "项目摘要", "不含税金额", "税额", "价税合计", "原文件名", "重命名后文件名",
  ];
  const moneyFields = ["amountExclTax", "taxAmount", "totalAmount"];
  const excelType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

  function rowFor(record, index) {
    return [
      index + 1, core.statusNames[record.status], record.issueDate, record.invoiceType,
      record.invoiceNumber, record.sellerName, record.buyerName, record.itemSummary,
      ...moneyFields.map(field => record[field] ?? ""),
      record.originalFileName, record.newFileName,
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
    sheet["!ref"] = "A1:M" + (dataEnd + 1);
    sheet["!cols"] = [7, 12, 13, 19, 25, 28, 28, 27, 14, 12, 14, 37, 53].map(wch => ({ wch }));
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

  globalThis.InvoiceExport = { workbook, zip };
})();

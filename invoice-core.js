(function () {
  "use strict";

  const fields = [
    "invoiceType", "invoiceNumber", "issueDate", "sellerName", "buyerName", "buyerTaxId",
    "itemSummary", "amountExclTax", "taxAmount", "totalAmount",
  ];
  const required = ["invoiceNumber", "issueDate", "sellerName", "totalAmount"];
  const messages = {
    PARTIAL: "有核心字段未识别，请人工核对",
    FAILED_SCAN: "疑似纯图片扫描件（无文本层），暂不支持离线解析",
    FAILED_ENCRYPTED: "文件已加密，请先解密后再导入",
    FAILED_UNKNOWN: "暂未识别该票据版式，请人工核对或补录",
  };
  const statusNames = {
    SUCCESS: "识别成功",
    PARTIAL: "需核对",
    FAILED_SCAN: "疑似扫描件",
    FAILED_ENCRYPTED: "已加密",
    FAILED_UNKNOWN: "未识别",
  };
  const labels = {
    issueDate: "日期", sellerName: "销售方", itemSummary: "项目",
    totalAmount: "价税合计", invoiceNumber: "发票号码",
  };
  const presets = [
    ["issueDate", "itemSummary", "totalAmount"],
    ["issueDate", "sellerName", "totalAmount", "invoiceNumber"],
    ["totalAmount", "itemSummary", "sellerName"],
  ];
  const moneySource = "[+−-]?(?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d{1,2})?";
  const moneyValue = new RegExp("^" + moneySource + "$", "u");
  const firstAmount = new RegExp("^[:(]*(?:¥)?(" + moneySource + ")(?![\\d.,])", "u");
  const currencyAmounts = new RegExp("¥(" + moneySource + ")(?![\\d.,])", "gu");
  const unsupportedTitle = /铁路电子客票|航空运输电子客票|网约车行程单|定额发票|机动车销售统一发票|二手车销售统一发票/u;
  const nameLabel = /(?:(?:购货方|购买方|销货方|销售方)(?:信息)?)?名称:/gu;
  const taxIdLabel = /(?:(购货方|购买方|销货方|销售方)(?:信息)?:?)?(?:统一社会信用代码(?:\/纳税人识别号)?|纳税人识别号):/gu;
  const nameStop = /(?:统一社会信用代码|纳税人识别号|地址[、,]?电话|开户行[及与]?账号|开户银行|(?:购货方|购买方|销货方|销售方)信息|密码区|项目名称|货物或应税)/u;

  function clean(text) {
    return String(text ?? "").normalize("NFKC").replace(/[\u200B-\u200F\uFEFF]/gu, "").replace(/￥/gu, "¥");
  }

  function compact(text) {
    return clean(text).replace(/\s+/gu, "");
  }

  function parseDate(value) {
    const match = compact(value).match(/^(\d{4})(?:年|[-./])(\d{1,2})(?:月|[-./])(\d{1,2})日?$/u);
    if (!match) return null;
    const [, year, month, day] = match;
    const iso = [year, month.padStart(2, "0"), day.padStart(2, "0")].join("-");
    const date = new Date(iso + "T00:00:00Z");
    return Number(year) > 0 && !Number.isNaN(date.valueOf()) && date.toISOString().slice(0, 10) === iso ? iso : null;
  }

  function parseInvoiceNumber(value) {
    const number = value.replace(/\s+/gu, "");
    return /^(?:\d{8}|\d{20})$/u.test(number) ? number : null;
  }

  function parseMoney(value) {
    let text = clean(value).trim().replace(/^\s*¥\s*/u, "").replace(/^[−]/u, "-");
    text = text.replace(/^([+-])\s*¥\s*/u, "$1");
    if (!moneyValue.test(text)) return null;
    const amount = Number(text.replace(/,/gu, ""));
    const cents = Math.round(amount * 100);
    return Number.isSafeInteger(cents) ? cents / 100 : null;
  }

  function statusOf(record) {
    return required.every(field => record[field] !== null) ? "SUCCESS" : "PARTIAL";
  }

  function failed(status, errorMessage = messages[status]) {
    return { ...Object.fromEntries(fields.map(field => [field, null])), status, errorMessage };
  }

  function linesFromTextItems(items, page, viewport) {
    const positions = items.filter(item => item.str && item.str.trim()).map(item => {
      const [a, b, c, d, x, y] = item.transform;
      const [va, vb, vc, vd, ve, vf] = viewport;
      return {
        x: va * x + vc * y + ve,
        y: vb * x + vd * y + vf,
        width: item.width,
        height: Math.hypot(c, d) || Math.hypot(a, b),
        text: clean(item.str).trim(),
      };
    }).sort((a, b) => a.y - b.y || a.x - b.x);

    const lines = [];
    for (const item of positions) {
      let line = lines.at(-1);
      if (!line || Math.abs(line.y - item.y) > Math.max(1, Math.min(line.height, item.height) * 0.3)) {
        line = { y: item.y, height: item.height, page, items: [], cells: [] };
        lines.push(line);
      }
      line.items.push(item);
    }
    for (const line of lines) {
      line.items.sort((a, b) => a.x - b.x);
      for (const item of line.items) {
        const cell = line.cells.at(-1);
        if (cell && item.x - cell.end <= Math.max(1, Math.min(line.height, item.height) * 0.4)) {
          const space = item.x - cell.end > 1 && /[A-Za-z]$/u.test(cell.text) && /^[A-Za-z]/u.test(item.text);
          cell.text += (space ? " " : "") + item.text;
          cell.end = Math.max(cell.end, item.x + item.width);
        } else {
          line.cells.push({ x: item.x, end: item.x + item.width, text: item.text });
        }
      }
      line.text = line.cells.map(cell => cell.text).join(" ");
    }
    return lines;
  }

  function labeledValue(rows, label, value) {
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      const labelIndex = row.indexOf(label);
      if (labelIndex < 0) continue;
      const remainder = row.slice(labelIndex + label.length).replace(/^:/u, "");
      const candidates = [remainder];
      if (!remainder && rows[i + 1]) candidates.push(rows[i + 1]);
      for (const candidate of candidates) {
        const match = candidate.match(value);
        if (match) return match[0];
      }
    }
    return null;
  }

  function invoiceType(rows) {
    for (const row of rows) {
      if (/增值税电子专用发票/u.test(row)) return "增值税电子专票";
      if (/增值税电子普通发票/u.test(row)) return "增值税电子普票";
      if (/电子发票\((?:增值税)?专用发票\)/u.test(row)) return "数电专票";
      if (/电子发票\((?:增值税)?普通发票\)/u.test(row)) return "数电普票";
    }
    return null;
  }

  function taxLabelX(line, offset) {
    for (const cell of line.cells ?? []) {
      const length = compact(cell.text).length;
      if (offset < length) return cell.x;
      offset -= length;
    }
    return null;
  }

  function buyerTaxFromLine(line, row, side, sellerFirst, divider) {
    const matches = [...row.matchAll(taxIdLabel)];
    for (const [index, match] of matches.entries()) {
      const explicitSide = match[1];
      let isBuyer = side === "buyerName";
      if (explicitSide) {
        isBuyer = explicitSide === "购买方" || explicitSide === "购货方";
      } else if (matches.length === 2) {
        isBuyer = (index === 0) !== sellerFirst;
      } else if (divider !== null) {
        const x = taxLabelX(line, match.index);
        isBuyer = x !== null && (x < divider) !== sellerFirst;
      }
      if (!isBuyer) continue;
      const end = matches[index + 1]?.index ?? row.length;
      const value = row.slice(match.index + match[0].length, end).toUpperCase();
      const number = value.match(/^[A-Z0-9]{15,20}(?![A-Z0-9])/u);
      if (number) return number[0];
    }
    return null;
  }

  function partyInfo(lines, type) {
    const info = { buyerName: null, sellerName: null, buyerTaxId: null };
    let side = null;
    let sellerFirst = false;
    let combined = false;
    let beforeItems = true;
    let divider = null;
    for (const line of lines) {
      const row = compact(line.text);
      const sectionOnly = /^(?:(?:购买方|购货方|销售方|销货方)(?:信息)?){1,2}:?$/u.test(row);
      const buyer = row.search(sectionOnly ? /购买方|购货方/u : /(?:购买方|购货方)(?=信息|名称:)/u);
      const seller = row.search(sectionOnly ? /销售方|销货方/u : /(?:销售方|销货方)(?=信息|名称:)/u);
      if (buyer >= 0 && seller >= 0) {
        combined = true;
        sellerFirst = seller < buyer;
        side = null;
      } else if (buyer >= 0 || seller >= 0) {
        combined = false;
        side = seller >= 0 ? "sellerName" : "buyerName";
      }
      if (/^(?:项目名称|货物或应税|价税合计)/u.test(row)) beforeItems = false;
      if (beforeItems && info.buyerTaxId === null) {
        const jointHeader = buyer >= 0 && seller >= 0;
        const columns = line.cells?.filter(cell => {
          const text = compact(cell.text);
          return jointHeader
            ? /^(?:购买方|购货方|销售方|销货方)(?:信息)?:?$/u.test(text)
            : text.includes("名称:");
        });
        if (columns?.length === 2) divider = (columns[0].x + columns[1].x) / 2;
        const taxSide = combined || type?.startsWith("数电") ? null : side;
        info.buyerTaxId = buyerTaxFromLine(line, row, taxSide, sellerFirst, divider);
      }
      const matches = [...row.matchAll(nameLabel)];
      if (matches.length === 0) continue;
      matches.forEach((match, index) => {
        const next = matches[index + 1]?.index ?? row.length;
        const shortened = row.slice(match.index + match[0].length, next).split(nameStop)[0];
        if (!shortened || !/[\p{L}\p{N}]/u.test(shortened)) return;
        let field = side;
        if (/^(?:购买方|购货方)/u.test(match[0])) field = "buyerName";
        if (/^(?:销售方|销货方)/u.test(match[0])) field = "sellerName";
        if (!field && matches.length === 2) field = (index === 0) === sellerFirst ? "sellerName" : "buyerName";
        if (!field && combined) return;
        if (field && info[field] === null) info[field] = shortened;
      });
    }
    return info;
  }

  function projectName(lines) {
    const header = lines.findIndex(line => /项目名称|货物或应税劳务(?:、|或)?服务名称|货物或应税劳务名称/u.test(compact(line.text)));
    if (header < 0) return null;
    const column = lines[header].cells?.find(cell => /规格型号|^(?:单位|数量|单价|金额|税率)$/u.test(compact(cell.text)));
    for (const line of lines.slice(header + 1)) {
      const row = compact(line.text);
      if (/^(?:价税合计|合计|销售方|销货方|备注)/u.test(row)) break;
      if (/^(?:规格型号|单位|数量|单价|金额|税率|税额|详见销货清单|见销货清单)$/u.test(row)) continue;
      let name = line.text;
      if (column && line.cells?.some(cell => cell.x < column.x)) {
        name = line.cells.filter(cell => cell.x < column.x).map(cell => cell.text).join(" ");
      }
      name = clean(name).trim().replace(/^\*[^*]+\*\s*/u, "")
        .replace(/\s+(?:份|件|个|项|套|张|次|台|箱|瓶|盒|小时|天)\s+(?=[+-]?\d)/u, " ")
        .replace(/\s+(?:(?:[+−-]?\d[\d.,]*%?|¥|免税|不征税|\*\*\*)\s*)+$/u, "").trim();
      if (/[\p{L}]/u.test(name) && !/^(?:免税|不征税)$/u.test(name)) return name;
    }
    return null;
  }

  function totals(rows) {
    let amountExclTax = null;
    let taxAmount = null;
    let totalAmount = null;
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i].replace(/([+−-])¥/gu, "¥$1");
      if (row.includes("价税合计")) {
        const lowercaseRow = row.includes("小写") ? row : rows[i + 1] || "";
        const lowercase = lowercaseRow.indexOf("小写");
        const tail = lowercase >= 0 ? lowercaseRow.slice(lowercase + 2).replace(/^[:()]+/u, "") : "";
        const next = rows[i + (lowercaseRow === row ? 1 : 2)] || "";
        const separated = !tail && lowercase >= 0 && /^[+−-]?¥/u.test(next);
        const match = (separated ? next.replace(/([+−-])¥/gu, "¥$1") : tail).match(firstAmount);
        if (match) totalAmount = parseMoney(match[1]);
      } else if (row.startsWith("合计")) {
        const amounts = [...row.matchAll(currencyAmounts)].map(match => parseMoney(match[1]));
        if (amounts.length === 2) [amountExclTax, taxAmount] = amounts;
        else if (amounts.length === 1 && /(?:\*{3}|免税|不征税)$/u.test(row)) [amountExclTax] = amounts;
      }
    }
    return { amountExclTax, taxAmount, totalAmount };
  }

  function parseLines(input) {
    const lines = input.map(line => typeof line === "string" ? { text: line } : line);
    const rows = lines.map(line => compact(line.text)).filter(Boolean);
    if ([...rows.join("")].length < 15) return failed("FAILED_SCAN");
    const header = rows.slice(0, rows.findIndex(row => /开票日期|价税合计/u.test(row)) + 1 || rows.length).join("");
    if (unsupportedTitle.test(header)) return failed("FAILED_UNKNOWN");

    const type = invoiceType(rows);
    const invoiceNumber = labeledValue(rows, "发票号码", /^(?:\d{20}|\d{8})(?!\d)/u);
    const issueDate = parseDate(labeledValue(rows, "开票日期", /^\d{4}(?:年|[-./])\d{1,2}(?:月|[-./])\d{1,2}日?/u));
    const record = {
      invoiceType: type, invoiceNumber, issueDate,
      ...partyInfo(lines, type), itemSummary: projectName(lines), ...totals(rows),
    };
    if (!type && !(invoiceNumber && rows.some(row => row.includes("价税合计")) &&
      (record.buyerName || record.sellerName))) return failed("FAILED_UNKNOWN");
    if (!required.some(field => record[field] !== null)) return failed("FAILED_UNKNOWN");
    const status = statusOf(record);
    return { ...record, status, errorMessage: messages[status] ?? null };
  }

  function cleanFilenamePart(text) {
    return String(text).replace(/[\\/:*?"<>|\u0000-\u001F\u007F]/gu, "");
  }

  function limitedFilename(stem, suffix = "") {
    const capacity = 240 - suffix.length - ".pdf".length;
    let safe = stem.slice(0, capacity).replace(/[\uD800-\uDBFF]$/u, "").replace(/[. ]+$/u, "").trimStart();
    if (!safe) safe = "未识别";
    if (/^(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:[. ]|$)/iu.test(safe)) safe = "_" + safe.slice(0, capacity - 1);
    return safe + suffix + ".pdf";
  }

  function filename(record, convention) {
    const parts = convention.tags.map(field => {
      const value = record[field];
      if (value == null) return "未识别";
      return field === "totalAmount" ? value.toFixed(2) + "元" : cleanFilenamePart(value).trim() || "未识别";
    });
    return limitedFilename(cleanFilenamePart(convention.prefix) + parts.join("_"));
  }

  function uniqueNames(names) {
    const key = name => name.normalize("NFC").toLowerCase();
    const original = new Set(names.map(key));
    const used = new Set();
    return names.map(name => {
      let result = name;
      let suffix = 0;
      while (used.has(key(result)) || (suffix > 0 && original.has(key(result)))) {
        result = limitedFilename(name.slice(0, -4), "_" + ++suffix);
      }
      used.add(key(result));
      return result;
    });
  }

  function trialSlots(records) {
    return records.filter(record => !record.status.startsWith("FAILED")).slice(0, 3);
  }

  function exportable(records, activated) {
    return (activated ? records : trialSlots(records)).filter(record => record.selected);
  }

  function markDuplicates(records, historyNumbers = new Set()) {
    const firstRows = new Map();
    return records.map((record, index) => {
      const number = record.invoiceNumber;
      let duplicateReason = null;
      if (!record.status.startsWith("FAILED") && number !== null) {
        const first = firstRows.get(number);
        if (historyNumbers.has(number)) {
          duplicateReason = first === undefined
            ? "历史台账已存在该发票号码"
            : "历史台账已存在该发票号码（且同批重复）";
        } else if (first !== undefined) {
          duplicateReason = "同批重复（与第 " + first + " 行发票号码相同）";
        }
        if (first === undefined) firstRows.set(number, index + 1);
      }
      const isDuplicate = duplicateReason !== null;
      return { isDuplicate, duplicateReason, newlyDuplicate: isDuplicate && !record.isDuplicate };
    });
  }

  function extractHistoryNumbersFromRows(rows) {
    const isHeader = value => typeof value === "string" && compact(value) === "发票号码";
    const header = rows.findIndex(row => row.some(isHeader));
    if (header < 0) throw new Error("历史台账的第一个工作表未找到“发票号码”列。");
    const column = rows[header].findIndex(isHeader);
    const numbers = new Set();
    for (const row of rows.slice(header + 1)) {
      const value = row[column];
      if (typeof value !== "string" && !Number.isSafeInteger(value)) continue;
      const number = parseInvoiceNumber(String(value));
      if (number !== null) numbers.add(number);
    }
    return numbers;
  }

  function checkCompliance(record, config) {
    if (record.status.startsWith("FAILED")) return [];
    const warnings = [];
    const keyword = compact(config.buyerNameKeyword).toLowerCase();
    const taxId = compact(config.buyerTaxId).toUpperCase();
    const { startDate, endDate } = config;
    if (keyword && !compact(record.buyerName).toLowerCase().includes(keyword)) {
      warnings.push("抬头不匹配（当前：" + (record.buyerName ?? "未识别") + "）");
    }
    if (taxId && record.buyerTaxId !== taxId) {
      warnings.push("购买方税号不匹配（当前：" + (record.buyerTaxId ?? "未识别") + "）");
    }
    if (startDate || endDate) {
      if (record.issueDate === null) {
        warnings.push("开票日期缺失，无法核验有效期");
      } else if ((startDate && record.issueDate < startDate) || (endDate && record.issueDate > endDate)) {
        warnings.push("开票日期超出设定范围");
      }
    }
    return warnings;
  }

  function sumAmounts(records, field) {
    return records.reduce((sum, record) => {
      const amount = record[field];
      return amount === null ? sum : sum + Math.round(amount * 100);
    }, 0) / 100;
  }

  globalThis.InvoiceCore = {
    labels, presets, messages, statusNames,
    failed, filename, uniqueNames, parseMoney, parseDate, parseInvoiceNumber,
    linesFromTextItems, parseLines, statusOf, trialSlots, exportable, sumAmounts,
    markDuplicates, extractHistoryNumbersFromRows, checkCompliance,
  };
})();

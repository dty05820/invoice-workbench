(function () {
  "use strict";

  const core = globalThis.InvoiceCore;
  const license = globalThis.InvoiceLicense;
  const byId = id => document.getElementById(id);
  const workspace = byId("workspace");
  const input = byId("file-input");
  const dropzone = byId("dropzone");
  const template = byId("template");
  const prefix = byId("prefix");
  const xlsxButton = byId("export-xlsx");
  const zipButton = byId("export-zip");
  const printButton = byId("export-pdf");
  const printLayout = byId("print-layout");
  const historyInput = byId("history-input");
  const complianceInputs = {
    buyerNameKeyword: byId("buyer-name-keyword"), buyerTaxId: byId("buyer-tax-id"),
    startDate: byId("start-date"), endDate: byId("end-date"),
  };
  const complianceKey = "invpro_compliance_v1";
  const body = byId("records");
  const licenseDialog = byId("license-dialog");
  const editDialog = byId("edit-dialog");
  const records = [];
  const customTags = [];
  let state = "IDLE";
  let activated = false;
  let editing = null;
  let lastId = 0;
  let historyNumbers = new Set();
  let historyLoading = false;

  try {
    activated = license.validate(localStorage.getItem(license.key));
  } catch {
    // A browser can block localStorage for local files or in a private session.
  }

  const ready = Boolean(
    globalThis.pdfjsLib && globalThis.pdfjsWorker && globalThis.InvoicePdfAssets &&
    globalThis.XLSX && globalThis.JSZip && globalThis.PDFLib
  );

  function notify(message = "", error = false) {
    const notice = byId("feedback");
    notice.hidden = !message;
    notice.textContent = message;
    notice.classList.toggle("error", error);
  }

  function isBusy() {
    return state === "PARSING" || state === "EXPORTING" || historyLoading;
  }

  function setState(value) {
    state = value;
    workspace.dataset.state = value;
    input.disabled = !ready || isBusy();
    byId("progress-area").hidden = value !== "PARSING";
    byId("results").hidden = records.length === 0;
    template.disabled = isBusy();
    prefix.disabled = isBusy();
    printLayout.disabled = isBusy();
    historyInput.disabled = byId("import-history").disabled = !ready || isBusy();
    byId("clear-history").disabled = isBusy();
    byId("clear-compliance").disabled = isBusy();
    Object.values(complianceInputs).forEach(field => { field.disabled = isBusy(); });
    byId("unlock").disabled = isBusy();
    byId("available-tags").querySelectorAll("button").forEach(button => { button.disabled = isBusy(); });
    byId("chosen-tags").querySelectorAll("button").forEach(button => { button.disabled = isBusy(); });
    updateControls();
  }

  function updateLicense() {
    const label = byId("license-label");
    label.textContent = activated ? "永久版已解锁" : "免费试用版（导出限前 3 份）";
    label.classList.toggle("active", activated);
    byId("unlock").hidden = activated;
  }

  function updateNames() {
    const custom = template.value === "custom";
    const convention = custom
      ? { tags: customTags, prefix: prefix.value }
      : { tags: core.presets[Number(template.value)], prefix: "" };
    const exporting = core.exportable(records, activated);
    const selected = new Set(exporting);
    const byPriority = [...exporting, ...records.filter(record => !selected.has(record))];
    const names = core.uniqueNames(byPriority.map(record => core.filename(record, convention)));
    byPriority.forEach((record, index) => { record.newFileName = names[index]; });
  }

  function updateControls() {
    const selected = records.filter(record => record.selected);
    const eligible = core.exportable(records, activated);
    const selectableCount = records.filter(record => !record.status.startsWith("FAILED")).length;
    const all = byId("select-all");
    all.checked = selectableCount > 0 && selected.length === selectableCount;
    all.indeterminate = selected.length > 0 && selected.length < selectableCount;
    all.disabled = isBusy() || selectableCount === 0;
    const validTemplate = template.value !== "custom" || customTags.length > 0;
    const blocked = !ready || isBusy() || (activated ? selected.length === 0 : selectableCount === 0);
    xlsxButton.disabled = zipButton.disabled = blocked || !validTemplate;
    printButton.disabled = blocked;
    byId("selected-info").textContent = "已选 " + selected.length + " 份 · 本次可导出 " + eligible.length + " 份"
      + (validTemplate ? "" : " · 导出 Excel 或 ZIP 前请选择自定义标签");
  }

  function updateStats() {
    const selected = records.filter(record => record.selected);
    const success = records.filter(record => record.status === "SUCCESS").length;
    const partial = records.filter(record => record.status === "PARTIAL").length;
    byId("count-total").textContent = records.length;
    byId("count-success").textContent = success;
    byId("count-partial").textContent = partial;
    byId("count-failed").textContent = records.length - success - partial;
    byId("count-duplicates").textContent = records.filter(record => record.isDuplicate).length;
    byId("count-compliance").textContent = records.filter(record => record.complianceWarnings.length).length;
    byId("sum-total").textContent = "¥" + core.sumAmounts(selected, "totalAmount").toFixed(2);
    byId("partial-hint").hidden = partial === 0;
  }

  function cell(row, text, className = "") {
    const element = row.insertCell();
    element.textContent = text;
    if (className) element.className = className;
    return element;
  }

  function appendSpan(parent, text, className) {
    const span = document.createElement("span");
    span.className = className;
    span.textContent = text;
    parent.append(span);
  }

  function editCell(row, record, field, failed) {
    const value = record[field];
    const text = value === null ? "未识别" : field === "totalAmount" ? value.toFixed(2) : value;
    const element = cell(row, "", field === "totalAmount" ? "numeric" : "");
    if (failed) {
      element.textContent = text;
      element.classList.add("muted");
      return;
    }
    const button = document.createElement("button");
    button.type = "button";
    button.className = value === null ? "edit-cell muted" : "edit-cell";
    button.dataset.field = field;
    button.textContent = text;
    button.setAttribute("aria-label", "校对" + core.labels[field] + "，当前：" + text);
    button.disabled = isBusy();
    button.addEventListener("click", () => openEdit(record, field));
    element.append(button);
  }

  function renderRows() {
    const slots = activated ? null : new Set(core.trialSlots(records));
    const fragment = document.createDocumentFragment();
    records.forEach(record => {
      const row = document.createElement("tr");
      row.dataset.id = record.id;
      row.dataset.status = record.status;
      const failed = record.status.startsWith("FAILED");
      if (failed) row.classList.add("failure");
      const select = document.createElement("input");
      select.type = "checkbox";
      select.checked = record.selected;
      select.disabled = isBusy() || failed;
      select.setAttribute("aria-label", "选择 " + record.originalFileName);
      select.addEventListener("change", () => {
        record.selected = !failed && select.checked;
        updateNames();
        refreshPreviews();
        updateStats();
        updateControls();
      });
      cell(row, "").append(select);

      const original = cell(row, record.originalFileName, "name-cell");
      if (record.errorMessage) {
        appendSpan(original, record.errorMessage, record.status === "PARTIAL" ? "row-error muted" : "row-error");
      }
      if (record.duplicateReason) appendSpan(original, record.duplicateReason, "row-error duplicate");
      record.complianceWarnings.forEach(warning => appendSpan(original, warning, "row-error"));

      const status = cell(row, "");
      const badgeClass = failed ? "status-badge failure" : record.status === "PARTIAL" ? "status-badge partial" : "status-badge";
      appendSpan(status, core.statusNames[record.status], badgeClass);
      if (record.isDuplicate) appendSpan(status, "疑似重复", "status-badge duplicate");
      if (record.complianceWarnings.length) appendSpan(status, "体检异常", "status-badge compliance-warning");
      if (!activated && !failed && !slots.has(record)) {
        const mask = cell(row, "解锁永久版后可查看及导出全部", "mask");
        mask.colSpan = 6;
      } else {
        ["issueDate", "sellerName", "itemSummary", "totalAmount"].forEach(field => editCell(row, record, field, failed));
        editCell(row, record, "invoiceNumber", failed);
        cell(row, record.newFileName, "preview-cell");
      }
      fragment.append(row);
    });
    body.replaceChildren(fragment);
  }

  function refreshPreviews() {
    for (let index = 0; index < body.rows.length; index++) {
      const row = body.rows[index];
      const preview = row.querySelector(".preview-cell");
      if (preview) preview.textContent = records[index].newFileName;
      row.querySelector('input[type="checkbox"]').checked = records[index].selected;
    }
  }

  function refresh() {
    const config = complianceConfig();
    core.markDuplicates(records, historyNumbers).forEach((result, index) => {
      const record = records[index];
      record.isDuplicate = result.isDuplicate;
      record.duplicateReason = result.duplicateReason;
      record.complianceWarnings = core.checkCompliance(record, config);
      if (result.newlyDuplicate) record.selected = false;
    });
    updateNames();
    renderRows();
    updateStats();
    updateControls();
  }

  function complianceConfig() {
    return Object.fromEntries(Object.entries(complianceInputs).map(([key, field]) => [key, field.value]));
  }

  function restoreCompliance() {
    try {
      const saved = JSON.parse(localStorage.getItem(complianceKey));
      for (const [key, field] of Object.entries(complianceInputs)) {
        if (typeof saved?.[key] === "string") field.value = saved[key];
      }
    } catch {
      // Keep the current values when localStorage is unavailable or its data is invalid.
    }
  }

  function saveCompliance() {
    try {
      const config = complianceConfig();
      if (Object.values(config).some(Boolean)) localStorage.setItem(complianceKey, JSON.stringify(config));
      else localStorage.removeItem(complianceKey);
    } catch {
      // The form still provides in-memory settings for this session.
    }
    refresh();
  }

  function showHistory() {
    const count = historyNumbers.size;
    const status = byId("history-status");
    status.hidden = count === 0;
    status.textContent = count ? "已载入历史号码 " + count + " 条" : "";
    byId("clear-history").hidden = count === 0;
  }

  async function importHistory(file) {
    if (!file || !ready || isBusy()) return;
    if (!/\.(?:xlsx|xls)$/iu.test(file.name)) {
      notify("请选择 .xlsx 或 .xls 历史台账。", true);
      return;
    }
    historyLoading = true;
    setState(state);
    renderRows();
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: "array" });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      if (!sheet) throw new Error("文件没有工作表。");
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, blankrows: false });
      const numbers = core.extractHistoryNumbersFromRows(rows);
      if (numbers.size === 0) throw new Error("“发票号码”列没有有效的 8 位或 20 位号码。");
      historyNumbers = numbers;
      showHistory();
      notify("已用第一个工作表核查历史发票号码。");
    } catch (error) {
      notify("历史台账导入失败。" + error.message, true);
    } finally {
      historyLoading = false;
      setState(state);
      refresh();
    }
  }

  function updateTemplate() {
    byId("custom").hidden = template.value !== "custom";
    updateNames();
    refreshPreviews();
    updateControls();
  }

  function renderChosen() {
    const chosen = byId("chosen-tags");
    byId("chosen-label").hidden = customTags.length === 0;
    chosen.replaceChildren(...customTags.map((field, index) => tagButton(field, () => {
      customTags.splice(index, 1);
      renderChosen();
      updateTemplate();
    }, "移除")));
  }

  function tagButton(field, onClick, action) {
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = "[" + core.labels[field] + "]";
    button.className = "tag";
    button.setAttribute("aria-label", action + core.labels[field]);
    button.addEventListener("click", onClick);
    return button;
  }

  async function importFiles(files) {
    if (isBusy() || !ready) return;
    const pdfs = files.filter(file => /\.pdf$/iu.test(file.name));
    const ignored = files.length - pdfs.length;
    if (!pdfs.length) {
      if (ignored) notify("请选择 PDF 文件。", true);
      return;
    }
    notify();
    setState("PARSING");
    const progress = byId("progress");
    const label = byId("progress-label");
    progress.max = pdfs.length;
    try {
      for (let index = 0; index < pdfs.length; index++) {
        label.textContent = "正在本地解析第 " + (index + 1) + " / " + pdfs.length + " 份发票...";
        progress.value = index;
        // Paint the progress before running the parser's local in-page worker.
        await new Promise(resolve => setTimeout(resolve, 0));
        const file = pdfs[index];
        const parsed = await InvoicePDF.parse(file);
        records.push({
          id: globalThis.crypto?.randomUUID?.() ?? String(++lastId),
          originalFileName: file.name,
          fileObj: file,
          ...parsed,
          selected: parsed.status === "SUCCESS" || parsed.status === "PARTIAL",
          newFileName: "",
          isDuplicate: false,
          duplicateReason: null,
          complianceWarnings: [],
        });
        progress.value = index + 1;
      }
      if (ignored) notify("已跳过 " + ignored + " 份非 PDF 文件。");
    } finally {
      setState(records.length ? "READY" : "IDLE");
      refresh();
    }
  }

  function openEdit(record, field) {
    if (isBusy()) return;
    editing = { record, field };
    const input = byId("edit-value");
    const labels = {
      issueDate: "开票日期", sellerName: "销售方", itemSummary: "项目摘要",
      totalAmount: "价税合计", invoiceNumber: "发票号码",
    };
    const placeholders = { issueDate: "YYYY-MM-DD", invoiceNumber: "8 位或 20 位数字" };
    byId("edit-label").textContent = labels[field];
    byId("edit-error").hidden = true;
    input.inputMode = field === "totalAmount" ? "decimal" : "text";
    input.placeholder = placeholders[field] ?? "";
    input.value = record[field] === null ? "" : field === "totalAmount" ? record[field].toFixed(2) : record[field];
    editDialog.showModal();
    input.select();
  }

  byId("edit-form").addEventListener("submit", event => {
    event.preventDefault();
    if (!editing) return;
    const { record, field } = editing;
    const text = byId("edit-value").value.trim();
    let value = text || null;
    if (text && field === "issueDate") value = core.parseDate(text);
    if (text && field === "totalAmount") value = core.parseMoney(text);
    if (text && field === "invoiceNumber") value = core.parseInvoiceNumber(text);
    if (text && value === null) {
      const error = byId("edit-error");
      const messages = {
        issueDate: "请输入有效的日期，例如 2026-12-01。",
        totalAmount: "请输入有效金额，最多保留两位小数。",
        invoiceNumber: "请输入 8 位或 20 位数字发票号码",
      };
      error.textContent = messages[field];
      error.hidden = false;
      return;
    }
    record[field] = value;
    record.status = core.statusOf(record);
    record.errorMessage = core.messages[record.status] ?? null;
    editDialog.close();
    refresh();
    body.querySelector('[data-id="' + record.id + '"] [data-field="' + field + '"]')?.focus();
  });

  function openLicense(description) {
    byId("license-description").textContent = description || "输入激活码，解锁全部发票明细和导出。";
    byId("license-error").hidden = true;
    byId("license-code").value = "";
    licenseDialog.showModal();
  }

  async function exportRecords(kind) {
    if (isBusy() || !ready || (kind !== "pdf" && template.value === "custom" && !customTags.length)) return;
    updateNames();
    const exporting = core.exportable(records, activated);
    if (!exporting.length) {
      if (!activated) openLicense("试用版可导出前 3 份可识别发票中已勾选的部分。输入激活码可导出全部已选发票。");
      return;
    }
    const perPage = Number(printLayout.value);
    const outputs = {
      xlsx: { label: "Excel 台账", name: "报销汇总台账.xlsx", make: InvoiceExport.workbook },
      zip: { label: "ZIP 压缩包", name: "重命名发票.zip", make: InvoiceExport.zip },
      pdf: {
        label: "A4 拼版 PDF", name: "报销拼版打印_" + perPage + "合1.pdf",
        make: records => InvoiceExport.printSheet(records, perPage),
      },
    };
    const output = outputs[kind];
    setState("EXPORTING");
    renderRows();
    notify("正在本地生成 " + output.label + "…");
    try {
      const blob = await output.make(exporting);
      downloadInvoiceFile(blob, output.name);
      notify("已生成 " + exporting.length + " 份发票的下载文件。");
      if (!activated) openLicense("试用版已导出前 3 份可识别发票中已勾选的部分。输入激活码可查看及导出全部。");
    } catch (error) {
      console.error(error);
      notify(kind === "pdf" ? error.message : "生成文件失败，请检查可用内存后重试。", true);
    } finally {
      setState("READY");
      renderRows();
    }
  }

  input.addEventListener("change", () => {
    const files = [...input.files];
    input.value = "";
    void importFiles(files);
  });
  byId("import-history").addEventListener("click", () => historyInput.click());
  historyInput.addEventListener("change", () => {
    const file = historyInput.files[0];
    historyInput.value = "";
    void importHistory(file);
  });
  byId("clear-history").addEventListener("click", () => {
    historyNumbers.clear();
    showHistory();
    notify();
    refresh();
    byId("import-history").focus();
  });
  Object.values(complianceInputs).forEach(field => field.addEventListener("input", saveCompliance));
  byId("clear-compliance").addEventListener("click", () => {
    Object.values(complianceInputs).forEach(field => { field.value = ""; });
    saveCompliance();
  });
  window.addEventListener("dragover", event => {
    if (event.dataTransfer?.types.includes("Files")) event.preventDefault();
  });
  window.addEventListener("drop", event => {
    if (event.dataTransfer?.types.includes("Files")) event.preventDefault();
  });
  dropzone.addEventListener("dragover", event => {
    if (!event.dataTransfer?.types.includes("Files")) return;
    event.preventDefault();
    event.dataTransfer.dropEffect = isBusy() || !ready ? "none" : "copy";
    dropzone.classList.toggle("dragging", !isBusy() && ready);
  });
  dropzone.addEventListener("dragleave", event => {
    if (!dropzone.contains(event.relatedTarget)) dropzone.classList.remove("dragging");
  });
  dropzone.addEventListener("drop", event => {
    event.preventDefault();
    dropzone.classList.remove("dragging");
    void importFiles([...(event.dataTransfer?.files ?? [])]);
  });
  template.addEventListener("change", updateTemplate);
  prefix.addEventListener("input", updateTemplate);
  byId("available-tags").append(...Object.keys(core.labels).map(field => tagButton(field, () => {
    customTags.push(field);
    renderChosen();
    updateTemplate();
  }, "插入")));
  renderChosen();
  byId("select-all").addEventListener("change", event => {
    records.forEach(record => {
      record.selected = event.target.checked && !record.status.startsWith("FAILED");
    });
    updateNames();
    refreshPreviews();
    updateStats();
    updateControls();
  });

  xlsxButton.addEventListener("click", () => { void exportRecords("xlsx"); });
  zipButton.addEventListener("click", () => { void exportRecords("zip"); });
  printButton.addEventListener("click", () => { void exportRecords("pdf"); });
  byId("cancel-edit").addEventListener("click", () => editDialog.close());
  editDialog.addEventListener("close", () => { editing = null; });
  byId("unlock").addEventListener("click", () => openLicense());
  byId("cancel-license").addEventListener("click", () => licenseDialog.close());
  byId("license-form").addEventListener("submit", event => {
    event.preventDefault();
    const code = byId("license-code").value.trim().toUpperCase();
    if (!license.validate(code)) {
      const error = byId("license-error");
      error.textContent = "激活码无效，请核对后重试。";
      error.hidden = false;
      return;
    }
    let persisted = true;
    try {
      localStorage.setItem(license.key, code);
      persisted = localStorage.getItem(license.key) === code;
    } catch {
      persisted = false;
    }
    activated = true;
    licenseDialog.close();
    updateLicense();
    refresh();
    notify(persisted ? "永久版已激活。" : "本次已解锁。浏览器阻止保存授权，刷新后可能需要重新输入激活码。");
  });

  restoreCompliance();
  updateLicense();
  setState("IDLE");
  if (!ready) notify("本地依赖未加载。请将页面和 libs 目录完整解压到同一文件夹后再打开。", true);
})();

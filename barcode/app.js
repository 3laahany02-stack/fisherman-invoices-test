/* ==========================================================================
   شيت طباعة الباركود (35mm x 30mm Split Label)
   Exact match to Odoo pos_addons/static/src/js/barcode_printer.js
   ========================================================================== */

(function () {
  "use strict";

  let nextId = 1;
  let rows = [
    { id: nextId++, name: "طرحة ديجتال", barcode: "200001001", price: 650, copies: 1 },
    { id: nextId++, name: "بندانه سوري جاد", barcode: "200001002", price: 230, copies: 1 },
  ];

  // DOM
  const excelInput = document.getElementById("excelInput");
  const dropZone = document.getElementById("dropZone");
  const btnDownloadTemplate = document.getElementById("btnDownloadTemplate");
  const btnExportExcel = document.getElementById("btnExportExcel");
  const btnPasteHint = document.getElementById("btnPasteHint");
  const btnPrintAll = document.getElementById("btnPrintAll");
  const totalLabelsCount = document.getElementById("totalLabelsCount");

  const chkShowBrand = document.getElementById("chkShowBrand");
  const inpBrandName = document.getElementById("inpBrandName");
  const inpCurrency = document.getElementById("inpCurrency");
  const liveStickerPreview = document.getElementById("liveStickerPreview");

  const rowsStats = document.getElementById("rowsStats");
  const btnGenMissing = document.getElementById("btnGenMissing");
  const btnAddRow = document.getElementById("btnAddRow");
  const btnClearAll = document.getElementById("btnClearAll");
  const sheetTbody = document.getElementById("sheetTbody");

  // ==================== Helpers ====================

  function sanitizeDigits(val) {
    if (val === undefined || val === null) return "";
    let str = String(val);
    const arabic = ["٠", "١", "٢", "٣", "٤", "٥", "٦", "٧", "٨", "٩"];
    for (let i = 0; i < 10; i++) {
      str = str.replaceAll(arabic[i], String(i));
    }
    return str;
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function generateRandomBarcode() {
    // 10-digit clean CODE128 barcode starting with 20
    const rand = Math.floor(10000000 + Math.random() * 90000000);
    return "20" + String(rand);
  }

  // ==================== Exact Odoo Barcode Label Printer ====================
  // Matches pos_addons/static/src/js/barcode_printer.js 100% identically!

  function printBarcodeLabels(items) {
    const validItems = items.filter((it) => String(it.barcode || "").trim().length > 0);
    if (!validItems.length) {
      alert("لا يوجد أي منتج يحتوي على باركود للطباعة. اضغط (توليد باركود تلقائي) أو أدخل الباركود أولاً.");
      return;
    }

    const brandName = (inpBrandName.value || "").trim();
    const showBrand = chkShowBrand.checked && Boolean(brandName);
    const currency = (inpCurrency.value || "ج").trim();

    const oldIframe = document.getElementById("barcode_print_iframe");
    if (oldIframe) oldIframe.remove();

    const iframe = document.createElement("iframe");
    iframe.id = "barcode_print_iframe";
    iframe.style.position = "fixed";
    iframe.style.top = "-10000px";
    iframe.style.left = "-10000px";
    iframe.style.width = "35mm";
    iframe.style.height = "30mm";
    iframe.style.border = "none";
    document.body.appendChild(iframe);

    const labelCSS = `
      @page { size: 35mm 30mm; margin: 0; }
      * { box-sizing: border-box; margin: 0; padding: 0; }
      html, body { width: 35mm; height: 30mm; margin: 0; padding: 0; background: #fff; font-family: Arial, Helvetica, sans-serif; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
      .label { width: 35mm; height: 30mm; display: flex; flex-direction: column; justify-content: space-evenly; align-items: center; padding: 0.5mm 1mm; page-break-after: always; overflow: hidden; }
      .half { width: 33mm; height: 14mm; display: flex; flex-direction: column; justify-content: center; align-items: center; overflow: hidden; }
      .half svg { width: 100% !important; height: 9mm !important; }
      .half.no-brand svg { height: 10.3mm !important; }
      .brand { font-size: 6px; font-weight: bold; color: #000; text-align: center; width: 33mm; line-height: 1; margin-bottom: 0.3mm; letter-spacing: 0.2px; }
      .info { display: flex; justify-content: space-between; align-items: center; width: 33mm; margin-top: 0.4mm; direction: rtl; }
      .pname { font-size: 8px; font-weight: bold; color: #000; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 19mm; }
      .pprice { font-size: 8px; font-weight: bold; color: #000; white-space: nowrap; }
    `;

    let labelsHTML = "";
    const barcodeData = [];

    validItems.forEach((item) => {
      const copies = Math.max(1, parseInt(sanitizeDigits(item.copies), 10) || 1);
      const safeName = escapeHtml(item.name || "");
      const safePrice = escapeHtml(item.price !== "" && item.price !== undefined ? item.price : "0");
      const safeBrand = escapeHtml(brandName);
      const bcVal = String(item.barcode).trim();

      for (let c = 0; c < copies; c++) {
        const id1 = "bc" + Math.random().toString(36).slice(2, 11);
        const id2 = "bc" + Math.random().toString(36).slice(2, 11);
        barcodeData.push({ id: id1, val: bcVal });
        barcodeData.push({ id: id2, val: bcVal });

        const brandHTML = showBrand ? `<span class="brand">${safeBrand}</span>` : "";
        const halfClass = showBrand ? "half" : "half no-brand";

        labelsHTML += `
          <div class="label">
            <div class="${halfClass}">${brandHTML}<svg id="${id1}"></svg><div class="info"><span class="pname">${safeName}</span><span class="pprice">${safePrice} ${escapeHtml(currency)}</span></div></div>
            <div class="${halfClass}">${brandHTML}<svg id="${id2}"></svg><div class="info"><span class="pname">${safeName}</span><span class="pprice">${safePrice} ${escapeHtml(currency)}</span></div></div>
          </div>`;
      }
    });

    const iframeDoc = iframe.contentWindow.document;
    iframeDoc.open();
    iframeDoc.write(`<!DOCTYPE html><html><head><meta charset="UTF-8"><style>${labelCSS}</style></head><body>${labelsHTML}</body></html>`);
    iframeDoc.close();

    // Render SVG barcodes directly using loaded JsBarcode (works 100% on file:// and offline)
    barcodeData.forEach((d) => {
      const el = iframeDoc.getElementById(d.id);
      if (el && typeof JsBarcode === "function") {
        try {
          JsBarcode(el, d.val, {
            format: "CODE128",
            width: 1.6,
            height: 38,
            displayValue: true,
            font: "Arial",
            fontSize: 11,
            fontOptions: "bold",
            margin: 0,
            textMargin: 1,
          });
        } catch (e) {
          console.error("Barcode render error:", d.val, e);
        }
      }
    });

    setTimeout(() => {
      iframe.contentWindow.focus();
      iframe.contentWindow.print();
    }, 200);
  }

  // ==================== Live Sticker Preview ====================

  function renderLivePreview(sampleRow) {
    const item = sampleRow || rows.find((r) => r.barcode) || rows[0] || {
      name: "طرحة ديجتال",
      barcode: "200001001",
      price: 650,
    };

    const brandName = (inpBrandName.value || "").trim();
    const showBrand = chkShowBrand.checked && Boolean(brandName);
    const currency = (inpCurrency.value || "ج").trim();
    const halfClass = showBrand ? "half" : "half no-brand";
    const brandHTML = showBrand ? `<span class="brand-txt">${escapeHtml(brandName)}</span>` : "";

    liveStickerPreview.innerHTML = `
      <div class="${halfClass}">${brandHTML}<svg id="prevBc1"></svg><div class="info"><span class="pname">${escapeHtml(item.name || "منتج")}</span><span class="pprice">${escapeHtml(item.price ?? 0)} ${escapeHtml(currency)}</span></div></div>
      <div class="${halfClass}">${brandHTML}<svg id="prevBc2"></svg><div class="info"><span class="pname">${escapeHtml(item.name || "منتج")}</span><span class="pprice">${escapeHtml(item.price ?? 0)} ${escapeHtml(currency)}</span></div></div>
    `;

    const bcVal = String(item.barcode || "200001001").trim();
    ["prevBc1", "prevBc2"].forEach((id) => {
      const el = document.getElementById(id);
      if (el && typeof JsBarcode === "function") {
        try {
          JsBarcode(el, bcVal, {
            format: "CODE128",
            width: 1.6,
            height: 38,
            displayValue: true,
            font: "Arial",
            fontSize: 11,
            fontOptions: "bold",
            margin: 0,
            textMargin: 1,
          });
        } catch (e) {}
      }
    });
  }

  // ==================== Table Rendering ====================

  function updateCounters() {
    const valid = rows.filter((r) => String(r.barcode || "").trim().length > 0);
    const totalStickers = valid.reduce((sum, r) => sum + (Math.max(1, parseInt(sanitizeDigits(r.copies), 10) || 1)), 0);
    rowsStats.textContent = `${rows.length} منتج (${totalStickers} ستيكر)`;
    totalLabelsCount.textContent = totalStickers;
    btnPrintAll.disabled = valid.length === 0;
  }

  function renderTable() {
    sheetTbody.innerHTML = "";
    rows.forEach((row, idx) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${idx + 1}</td>
        <td><input type="text" class="inp-name" value="${escapeHtml(row.name)}" placeholder="اسم المنتج" /></td>
        <td><input type="text" class="inp-barcode" value="${escapeHtml(row.barcode)}" placeholder="الباركود" /></td>
        <td><input type="text" class="inp-price" value="${escapeHtml(row.price)}" placeholder="السعر" /></td>
        <td><input type="number" min="1" class="inp-copies" value="${row.copies || 1}" /></td>
        <td>
          <button class="btn-icon print-one" title="طباعة هذا المنتج فقط">🖨️ طباعة</button>
          <button class="btn-icon btn-gen-one" title="توليد باركود">⚡</button>
          <button class="btn-icon danger btn-del" title="حذف">🗑️</button>
        </td>
      `;

      tr.querySelector(".inp-name").addEventListener("input", (e) => {
        row.name = e.target.value;
        renderLivePreview(row);
      });

      tr.querySelector(".inp-barcode").addEventListener("input", (e) => {
        row.barcode = e.target.value.trim();
        updateCounters();
        renderLivePreview(row);
      });

      tr.querySelector(".inp-price").addEventListener("input", (e) => {
        row.price = sanitizeDigits(e.target.value);
        renderLivePreview(row);
      });

      tr.querySelector(".inp-copies").addEventListener("input", (e) => {
        row.copies = Math.max(1, parseInt(sanitizeDigits(e.target.value), 10) || 1);
        updateCounters();
      });

      tr.querySelector(".print-one").addEventListener("click", () => {
        printBarcodeLabels([row]);
      });

      tr.querySelector(".btn-gen-one").addEventListener("click", () => {
        row.barcode = generateRandomBarcode();
        tr.querySelector(".inp-barcode").value = row.barcode;
        updateCounters();
        renderLivePreview(row);
      });

      tr.querySelector(".btn-del").addEventListener("click", () => {
        rows = rows.filter((r) => r.id !== row.id);
        renderTable();
      });

      sheetTbody.appendChild(tr);
    });

    updateCounters();
    renderLivePreview();
  }

  // ==================== Excel Import / Export / Paste ====================

  function handleExcelFile(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

        const imported = [];
        // Auto-detect header row
        let startIdx = 0;
        let colMap = { name: 0, barcode: 1, price: 2, copies: 3 };

        if (json.length > 0) {
          const header = json[0].map((c) => String(c).trim().toLowerCase());
          const hasHeader = header.some(
            (h) =>
              h.includes("المنتج") ||
              h.includes("الصنف") ||
              h.includes("باركود") ||
              h.includes("barcode") ||
              h.includes("name") ||
              h.includes("السعر")
          );
          if (hasHeader) {
            startIdx = 1;
            const findCol = (kws, fallback) => {
              const i = header.findIndex((h) => kws.some((k) => h.includes(k)));
              return i >= 0 ? i : fallback;
            };
            colMap = {
              name: findCol(["اسم", "المنتج", "الصنف", "name", "product"], 0),
              barcode: findCol(["باركود", "كود", "barcode", "code"], 1),
              price: findCol(["سعر", "السعر", "price"], 2),
              copies: findCol(["عدد", "كمي", "نسخ", "ملصق", "ستيكر", "qty", "copies"], 3),
            };
          }
        }

        for (let i = startIdx; i < json.length; i++) {
          const r = json[i];
          if (!r || r.every((c) => String(c).trim() === "")) continue;
          const name = String(r[colMap.name] ?? "").trim();
          const barcode = String(r[colMap.barcode] ?? "").trim();
          const price = sanitizeDigits(r[colMap.price] ?? 0).trim() || "0";
          const copies = Math.max(1, parseInt(sanitizeDigits(r[colMap.copies] ?? 1), 10) || 1);
          if (!name && !barcode) continue;
          imported.push({ id: nextId++, name, barcode, price, copies });
        }

        if (!imported.length) {
          alert("لم يتم العثور على بيانات في شيت الإكسيل.");
          return;
        }
        rows = imported;
        renderTable();
      } catch (err) {
        console.error(err);
        alert("تعذر قراءة ملف الإكسيل: " + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function downloadExcelFile(dataRows, filename) {
    const aoa = [
      ["اسم المنتج", "الباركود", "السعر", "عدد الاستيكرات"],
      ...dataRows.map((r) => [r.name, r.barcode, Number(r.price) || 0, Number(r.copies) || 1]),
    ];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = [{ wch: 28 }, { wch: 18 }, { wch: 12 }, { wch: 16 }];
    const wb = XLSX.utils.book_new();
    if (!wb.Workbook) wb.Workbook = {};
    wb.Workbook.Views = [{ RTL: true }];
    XLSX.utils.book_append_sheet(wb, ws, "الباركود");
    XLSX.writeFile(wb, filename);
  }

  // Paste directly from Excel (Tab-separated rows)
  document.addEventListener("paste", (e) => {
    const active = document.activeElement;
    if (active && (active.tagName === "INPUT" || active.tagName === "TEXTAREA")) {
      const text = (e.clipboardData || window.clipboardData).getData("text");
      if (!text || !text.includes("\t")) return; // normal single-cell paste
    }
    const text = (e.clipboardData || window.clipboardData).getData("text");
    if (!text || !text.includes("\t")) return;

    e.preventDefault();
    const lines = text.split(/\r?\n/).filter((l) => l.trim().length > 0);
    const pasted = [];
    for (const line of lines) {
      const cols = line.split("\t").map((c) => c.trim());
      if (!cols[0] && !cols[1]) continue;
      if (cols[0].includes("اسم المنتج") || cols[0].includes("الصنف")) continue;
      pasted.push({
        id: nextId++,
        name: cols[0] || "",
        barcode: cols[1] || "",
        price: sanitizeDigits(cols[2] || "0") || "0",
        copies: Math.max(1, parseInt(sanitizeDigits(cols[3] || "1"), 10) || 1),
      });
    }
    if (pasted.length) {
      rows = pasted;
      renderTable();
    }
  });

  // ==================== Events ====================

  excelInput.addEventListener("change", (e) => {
    if (e.target.files && e.target.files[0]) {
      handleExcelFile(e.target.files[0]);
      excelInput.value = "";
    }
  });

  dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropZone.classList.add("drag-over");
  });
  dropZone.addEventListener("dragleave", () => dropZone.classList.remove("drag-over"));
  dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropZone.classList.remove("drag-over");
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleExcelFile(e.dataTransfer.files[0]);
    }
  });

  btnDownloadTemplate.addEventListener("click", () => {
    downloadExcelFile(
      [
        { name: "طرحة ديجتال", barcode: "200001001", price: 650, copies: 5 },
        { name: "بندانه سوري جاد", barcode: "200001002", price: 230, copies: 10 },
      ],
      "شيت_طباعة_الباركود.xlsx"
    );
  });

  btnExportExcel.addEventListener("click", () => {
    downloadExcelFile(rows, "شيت_الباركود.xlsx");
  });

  btnPasteHint.addEventListener("click", () => {
    alert("انسخ الأعمدة من Excel بالترتيب:\n(اسم المنتج | الباركود | السعر | عدد الاستيكرات)\nثم اضغط Ctrl + V في أي مكان داخل الصفحة ليتم إدخالها فوراً.");
  });

  chkShowBrand.addEventListener("change", () => renderLivePreview());
  inpBrandName.addEventListener("input", () => renderLivePreview());
  inpCurrency.addEventListener("input", () => renderLivePreview());

  btnGenMissing.addEventListener("click", () => {
    rows.forEach((r) => {
      if (!String(r.barcode || "").trim()) {
        r.barcode = generateRandomBarcode();
      }
    });
    renderTable();
  });

  btnAddRow.addEventListener("click", () => {
    rows.push({ id: nextId++, name: "", barcode: generateRandomBarcode(), price: 0, copies: 1 });
    renderTable();
  });

  btnClearAll.addEventListener("click", () => {
    if (rows.length && !confirm("هل تريد مسح جميع الصفوف؟")) return;
    rows = [];
    renderTable();
  });

  btnPrintAll.addEventListener("click", () => {
    printBarcodeLabels(rows);
  });

  // Initial render
  renderTable();
})();


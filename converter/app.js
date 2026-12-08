/* ==========================================================================
   الصياد - محول كشف الحساب إلى فاتورة شراء
   PDF.js Column-Aware Arabic Statement Parser + Live Invoice Builder
   ========================================================================== */

(function () {
  "use strict";

  // Configure PDF.js worker cleanly (supports both file:// and http://)
  if (typeof pdfjsLib !== "undefined" && pdfjsLib.GlobalWorkerOptions) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = "./lib/pdf.worker.min.js";
  }

  // Payment / non-item keywords to auto-exclude from purchase invoice
  const SKIP_KEYWORDS = [
    "نقد",
    "كاش",
    "سداد",
    "تنزيل",
    "تحويل",
    "دفعة",
    "دفعه",
    "بداية مديونية",
    "بدايه مديونيه",
    "رصيد افتتاحي",
    "رصيد سابق",
    "خصم",
    "فودافون",
    "انستا باي",
    "انستاباي",
    "شيك",
  ];

  // Application State
  let state = {
    title: "فاتورة شراء",
    customer: "",
    date: getTodayFormatted(),
    dateFilter: "ALL",
    showSkipped: false,
    hidePrices: false,
    activeTemplate: "classic", // "classic" | "modern"
    rows: [], // { id, date, name, qty, price, total, included, skippedReason, rawDetails }
  };

  let nextRowId = 1;

  // DOM References
  const pdfInput = document.getElementById("pdfInput");
  const dropZone = document.getElementById("dropZone");
  const fileNameBadge = document.getElementById("fileNameBadge");
  const editorSection = document.getElementById("editorSection");
  const invoiceWrapper = document.getElementById("invoiceWrapper");

  const inpTitle = document.getElementById("inpTitle");
  const inpCustomer = document.getElementById("inpCustomer");
  const inpDate = document.getElementById("inpDate");
  const selDateFilter = document.getElementById("selDateFilter");
  const chkHidePrices = document.getElementById("chkHidePrices");
  const chkShowSkipped = document.getElementById("chkShowSkipped");
  const skippedCountEl = document.getElementById("skippedCount");
  const statsSummary = document.getElementById("statsSummary");
  const editorTbody = document.getElementById("editorTbody");

  const btnPrintClassic = document.getElementById("btnPrintClassic");
  const btnPrintModern = document.getElementById("btnPrintModern");
  const btnPrintClassicBottom = document.getElementById("btnPrintClassicBottom");
  const btnPrintModernBottom = document.getElementById("btnPrintModernBottom");
  const tabClassic = document.getElementById("tabClassic");
  const tabModern = document.getElementById("tabModern");
  const btnAddRow = document.getElementById("btnAddRow");
  const btnSelectAll = document.getElementById("btnSelectAll");

  const invoiceSheetClassic = document.getElementById("invoiceSheetClassic");
  const invoiceSheetModern = document.getElementById("invoiceSheetModern");

  // Classic template refs
  const invTitle = document.getElementById("invTitle");
  const invCustomer = document.getElementById("invCustomer");
  const invDate = document.getElementById("invDate");
  const invTbody = document.getElementById("invTbody");
  const invGrandTotal = document.getElementById("invGrandTotal");

  // Modern template refs
  const modTitle = document.getElementById("modTitle");
  const modCustomer = document.getElementById("modCustomer");
  const modDate = document.getElementById("modDate");
  const modItemCount = document.getElementById("modItemCount");
  const modTotalQty = document.getElementById("modTotalQty");
  const modGrandTotalTop = document.getElementById("modGrandTotalTop");
  const modTbody = document.getElementById("modTbody");
  const modAmountWords = document.getElementById("modAmountWords");

  // ==================== Helpers ====================

  function getTodayFormatted() {
    const d = new Date();
    const dd = String(d.getDate()).padStart(2, "0");
    const mm = String(d.getMonth() + 1).padStart(2, "0");
    const yyyy = d.getFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }

  function normalizeArabic(str) {
    if (!str) return "";
    // Convert Arabic Presentation Forms (FE70-FEFF) to standard logical Arabic
    return str
      .normalize("NFKC")
      .replace(/\u06CC/g, "\u064A")
      .replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069]/g, "");
  }

  function joinRtlItems(items) {
    if (!items || !items.length) return "";
    const sorted = [...items].sort((a, b) => b.x - a.x);
    let out = sorted[0].str;
    for (let i = 1; i < sorted.length; i++) {
      const prev = sorted[i - 1];
      const curr = sorted[i];
      const gap = prev.x - (curr.x + curr.w);
      if (gap > 1.8 && !out.endsWith(" ") && !curr.str.startsWith(" ")) {
        out += " ";
      }
      out += curr.str;
    }
    return out.replace(/\s+/g, " ").trim();
  }

  function parseNumber(str) {
    if (!str) return NaN;
    // Convert Arabic-Indic digits if present and strip commas
    const cleaned = String(str)
      .replace(/[٠-٩]/g, (d) => "٠١٢٣٤٥٦٧٨٩".indexOf(d))
      .replace(/,/g, "")
      .replace(/[^\d.\-]/g, "");
    return cleaned ? parseFloat(cleaned) : NaN;
  }

  function formatNumber(num) {
    if (isNaN(num) || num === null) return "0";
    const rounded = Math.round(num * 100) / 100;
    const isInt = Math.abs(rounded - Math.round(rounded)) < 1e-6;
    return rounded.toLocaleString("en-US", {
      minimumFractionDigits: 0,
      maximumFractionDigits: isInt ? 0 : 2,
    });
  }

  function isSkippedText(text) {
    const norm = normalizeArabic(text);
    return SKIP_KEYWORDS.some((kw) => norm.includes(kw));
  }

  // ==================== PDF Parsing Engine ====================

  async function parseStatementPDF(file) {
    const arrayBuffer = await file.arrayBuffer();
    const loadingTask = pdfjsLib.getDocument({ data: arrayBuffer });
    const pdf = await loadingTask.promise;

    let customerName = "";
    const parsedRows = [];

    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
      const page = await pdf.getPage(pageNum);
      const textContent = await page.getTextContent();

      // Group text items into visual lines by Y coordinate (tolerance 5pt)
      const items = textContent.items
        .map((it) => ({
          str: normalizeArabic(it.str),
          raw: it.str,
          x: it.transform[4],
          y: it.transform[5],
          w: it.width || 0,
        }))
        .filter((it) => it.str.length > 0);

      // Sort top-to-bottom (higher Y first in PDF coords)
      items.sort((a, b) => b.y - a.y || b.x - a.x);

      const lines = [];
      for (const it of items) {
        let line = lines.find((l) => Math.abs(l.y - it.y) <= 5.5);
        if (!line) {
          line = { y: it.y, items: [] };
          lines.push(line);
        }
        line.items.push(it);
      }

      // Detect column X positions on this page
      let colDetailsMinX = 260;

      for (const line of lines) {
        const fullLineText = joinRtlItems(line.items);

        // Extract Customer Name from "الاسم: ..."
        if (!customerName && fullLineText.includes("الاسم")) {
          const match = fullLineText.match(/الاسم\s*[:：]?\s*(.+)/);
          if (match && match[1]) {
            customerName = match[1].replace(/[:：]/g, "").trim();
          }
          continue;
        }

        // Detect table header row to calibrate column boundaries
        if (
          fullLineText.includes("التاريخ") &&
          fullLineText.includes("التفاصيل")
        ) {
          // "عليه" column header is around x=237..246; details start right of ~260
          const debitItem = line.items.find((i) => i.x > 200 && i.x < 260);
          if (debitItem) {
            colDetailsMinX = Math.max(258, debitItem.x + 15);
          }
          continue;
        }

        // Skip footer / title / summary lines
        if (
          fullLineText.includes("تم إصدار هذا الكشف") ||
          fullLineText.includes("الرصيد الإجمالي") ||
          fullLineText === "كشف حساب"
        ) {
          continue;
        }

        // Check if this line contains a date (DD/MM/YYYY)
        const dateItem = line.items.find((i) =>
          /^\d{2}\/\d{2}\/\d{4}$/.test(i.str.trim())
        );
        if (!dateItem) continue;

        const rowDate = dateItem.str.trim();

        // Separate items into Details vs Numeric columns (عليه / له / الرصيد)
        const detailsItems = [];
        const leftNumericItems = [];

        for (const it of line.items) {
          if (it === dateItem) continue;
          if (it.x >= colDetailsMinX) {
            detailsItems.push(it);
          } else {
            leftNumericItems.push(it);
          }
        }

        // Sort leftNumericItems right-to-left:
        // Column X positions: عليه (~225), له (~145), الرصيد (~56).
        // If only 1 number exists and it's in the الرصيد column (x < 115), then عليه/له is empty (0)!
        leftNumericItems.sort((a, b) => b.x - a.x);
        const numericVals = leftNumericItems
          .map((i) => ({ val: parseNumber(i.str), x: i.x }))
          .filter((n) => !isNaN(n.val));

        let rowAmount = 0;
        if (numericVals.length >= 2) {
          rowAmount = Math.abs(numericVals[0].val);
        } else if (numericVals.length === 1 && numericVals[0].x >= 115) {
          rowAmount = Math.abs(numericVals[0].val);
        }

        // Parse detailsItems into { name, qty, price, total }
        const parsed = parseDetailItems(detailsItems, rowAmount);
        parsedRows.push({
          id: nextRowId++,
          date: rowDate,
          name: parsed.name,
          qty: parsed.qty,
          price: parsed.price,
          total: parsed.total,
          included: parsed.isItem,
          skippedReason: parsed.isItem ? "" : "حركة سداد / رصيد",
          rawDetails: parsed.rawDetails,
        });
      }
    }

    // Fallback customer name from filename if not found in PDF
    if (!customerName) {
      customerName = file.name
        .replace(/\.pdf$/i, "")
        .replace(/كشف\s*حساب\s*[-–_]?\s*/i, "")
        .trim();
    }

    return { customerName, rows: parsedRows };
  }

  /**
   * Smartly parses the "التفاصيل" column items using their exact X positions.
   * Handles:
   * - "سوري مفتوح جاد 50 * 230" (RTL: Arabic on right, qty right of *, price left of *)
   * - "طرحة بندانة roz 15 * 1030" (Mixed LTR: Latin before qty * price)
   * - "خمار فرنسي 680" (Single item with no *, qty = 1)
   * - "سداد نقدي فاتورة 4500" / "نقد 5000" / "بداية مديونية 21650" (Non-item payment/balance)
   */
  function parseDetailItems(detailsItems, rowAmount) {
    const rawDetails = joinRtlItems(detailsItems);

    // Check for multiplication pattern anywhere in details: "<name> <qty> * <price>"
    const multRegex = /(\d+(?:\.\d+)?)\s*[*×xX]\s*(\d+(?:\.\d+)?)/;
    const match = rawDetails.match(multRegex);

    if (match) {
      let qty = parseFloat(match[1]);
      let price = parseFloat(match[2]);

      // Sanity override: if second number is fractional and first is >= 50, swap
      const isQFrac = Math.abs(qty - Math.round(qty)) > 1e-6;
      const isPFrac = Math.abs(price - Math.round(price)) > 1e-6;
      if (isPFrac && !isQFrac && qty >= 50) {
        const tmp = qty;
        qty = price;
        price = tmp;
      }

      // Clean item name: remove the "qty * price" part
      let cleanName = rawDetails
        .replace(multRegex, "")
        .replace(/\s+/g, " ")
        .trim();

      const calcTotal = Math.round(qty * price * 100) / 100;
      // Always trust qty * price (especially when price is 0 => total must be 0!)
      const total = price === 0 ? 0 : calcTotal;

      return {
        name: cleanName || rawDetails,
        qty,
        price,
        total,
        isItem: !isSkippedText(cleanName),
        rawDetails,
      };
    }

    // No multiplication sign -> check if it's a single-unit item (e.g. "خمار فرنسي 680") or payment
    const trailingNumMatch = rawDetails.match(/(\d+(?:,\d+)*(?:\.\d+)?)\s*$/);
    const leadingNumMatch = rawDetails.match(/^(\d+(?:,\d+)*(?:\.\d+)?)\s+/);
    let cleanName = rawDetails;
    let extractedPrice = rowAmount;

    if (trailingNumMatch) {
      const val = parseNumber(trailingNumMatch[1]);
      if (rowAmount > 0 && Math.abs(val - rowAmount) < 1) {
        cleanName = rawDetails.slice(0, trailingNumMatch.index).trim();
        extractedPrice = val;
      }
    } else if (leadingNumMatch) {
      const val = parseNumber(leadingNumMatch[1]);
      if (rowAmount > 0 && Math.abs(val - rowAmount) < 1) {
        cleanName = rawDetails.slice(leadingNumMatch[0].length).trim();
        extractedPrice = val;
      }
    }

    const skip = isSkippedText(cleanName) || isSkippedText(rawDetails);

    return {
      name: cleanName || rawDetails,
      qty: 1,
      price: extractedPrice,
      total: extractedPrice,
      isItem: !skip,
      rawDetails,
    };
  }

  // ==================== Rendering ====================

  function getFilteredRows() {
    return state.rows.filter((r) => {
      if (state.dateFilter !== "ALL" && r.date !== state.dateFilter) {
        return false;
      }
      return true;
    });
  }

  function renderAll() {
    renderEditor();
    renderInvoicePreview();
    updateDocumentTitle();
  }

  function updateDocumentTitle() {
    const safeName = (state.customer || "عميل").trim().replace(/\s+/g, "_");
    const safeTitle = (state.title || "فاتورة_شراء").trim().replace(/\s+/g, "_");
    document.title = `${safeTitle}_-_${safeName}`;
  }

  function renderDateFilterOptions() {
    const dates = [...new Set(state.rows.map((r) => r.date).filter(Boolean))];
    selDateFilter.innerHTML = `<option value="ALL">كل التواريخ (${state.rows.length})</option>`;
    for (const dt of dates) {
      const count = state.rows.filter((r) => r.date === dt).length;
      const opt = document.createElement("option");
      opt.value = dt;
      opt.textContent = `${dt} (${count} بند)`;
      selDateFilter.appendChild(opt);
    }
    selDateFilter.value = state.dateFilter;
  }

  function renderEditor() {
    const filtered = getFilteredRows();
    const skippedRows = filtered.filter((r) => !r.included);
    const includedRows = filtered.filter((r) => r.included);

    skippedCountEl.textContent = skippedRows.length;
    statsSummary.textContent = `${includedRows.length} صنف محدد — الإجمالي: ${formatNumber(
      includedRows.reduce((sum, r) => sum + r.total, 0)
    )} جنيه`;

    const hasRows = includedRows.length > 0;
    btnPrintClassic.disabled = !hasRows;
    btnPrintModern.disabled = !hasRows;
    btnPrintClassicBottom.disabled = !hasRows;
    btnPrintModernBottom.disabled = !hasRows;

    editorTbody.innerHTML = "";
    let visibleIdx = 0;

    for (const row of filtered) {
      if (!row.included && !state.showSkipped) continue;
      if (row.included) visibleIdx++;

      const tr = document.createElement("tr");
      if (!row.included) tr.className = "row-skipped";

      tr.innerHTML = `
        <td>
          <input type="checkbox" class="chk-inc" ${row.included ? "checked" : ""} />
        </td>
        <td>${row.included ? visibleIdx : "—"}</td>
        <td>${row.date || ""}</td>
        <td><input type="text" class="inp-name" value="${escapeHtml(row.name)}" /></td>
        <td><input type="number" step="any" class="inp-qty" value="${row.qty}" /></td>
        <td><input type="number" step="any" class="inp-price" value="${row.price}" /></td>
        <td class="cell-total">${formatNumber(row.total)}</td>
        <td>
          <button class="btn-icon btn-swap" title="عكس الكمية والسعر">⇄</button>
          <button class="btn-icon danger btn-del" title="حذف الصنف">🗑️</button>
        </td>
      `;

      // Events
      tr.querySelector(".chk-inc").addEventListener("change", (e) => {
        row.included = e.target.checked;
        renderAll();
      });

      tr.querySelector(".inp-name").addEventListener("input", (e) => {
        row.name = e.target.value;
        renderInvoicePreview();
      });

      tr.querySelector(".inp-qty").addEventListener("input", (e) => {
        const val = parseFloat(e.target.value);
        row.qty = isNaN(val) ? 0 : val;
        row.total = Math.round(row.qty * row.price * 100) / 100;
        tr.querySelector(".cell-total").textContent = formatNumber(row.total);
        renderInvoicePreview();
        updateStatsOnly();
      });

      tr.querySelector(".inp-price").addEventListener("input", (e) => {
        const val = parseFloat(e.target.value);
        row.price = isNaN(val) ? 0 : val;
        row.total = Math.round(row.qty * row.price * 100) / 100;
        tr.querySelector(".cell-total").textContent = formatNumber(row.total);
        renderInvoicePreview();
        updateStatsOnly();
      });

      tr.querySelector(".btn-swap").addEventListener("click", () => {
        const tmp = row.qty;
        row.qty = row.price;
        row.price = tmp;
        row.total = Math.round(row.qty * row.price * 100) / 100;
        renderAll();
      });

      tr.querySelector(".btn-del").addEventListener("click", () => {
        state.rows = state.rows.filter((r) => r.id !== row.id);
        renderDateFilterOptions();
        renderAll();
      });

      editorTbody.appendChild(tr);
    }
  }

  function updateStatsOnly() {
    const includedRows = getFilteredRows().filter((r) => r.included);
    statsSummary.textContent = `${includedRows.length} صنف محدد — الإجمالي: ${formatNumber(
      includedRows.reduce((sum, r) => sum + r.total, 0)
    )} جنيه`;
  }

  // ==================== Arabic Number-to-Words (تفقيط) ====================

  function numberToArabicWords(num) {
    const n = Math.floor(Math.abs(num));
    const piasters = Math.round((Math.abs(num) - n) * 100);
    if (n === 0 && piasters === 0) return "فقط صفر جنيه مصري لا غير";

    const ones = ["", "واحد", "اثنان", "ثلاثة", "أربعة", "خمسة", "ستة", "سبعة", "ثمانية", "تسعة"];
    const teens = ["عشرة", "أحد عشر", "اثنا عشر", "ثلاثة عشر", "أربعة عشر", "خمسة عشر", "ستة عشر", "سبعة عشر", "ثمانية عشر", "تسعة عشر"];
    const tens = ["", "عشرة", "عشرون", "ثلاثون", "أربعون", "خمسون", "ستون", "سبعون", "ثمانون", "تسعون"];
    const hundreds = ["", "مائة", "مائتان", "ثلاثمائة", "أربعمائة", "خمسمائة", "ستمائة", "سبعمائة", "ثمانمائة", "تسعمائة"];

    function convertUnder1000(val) {
      const h = Math.floor(val / 100);
      const rem = val % 100;
      const parts = [];
      if (h > 0) parts.push(hundreds[h]);
      if (rem >= 10 && rem <= 19) {
        parts.push(teens[rem - 10]);
      } else {
        const u = rem % 10;
        const t = Math.floor(rem / 10);
        if (u > 0) parts.push(ones[u]);
        if (t > 0) parts.push(tens[t]);
      }
      return parts.join(" و");
    }

    const parts = [];
    const millions = Math.floor(n / 1000000);
    const thousands = Math.floor((n % 1000000) / 1000);
    const rest = n % 1000;

    if (millions > 0) {
      if (millions === 1) parts.push("مليون");
      else if (millions === 2) parts.push("مليونان");
      else if (millions <= 10) parts.push(`${convertUnder1000(millions)} ملايين`);
      else parts.push(`${convertUnder1000(millions)} مليوناً`);
    }

    if (thousands > 0) {
      if (thousands === 1) parts.push("ألف");
      else if (thousands === 2) parts.push("ألفان");
      else if (thousands <= 10) parts.push(`${convertUnder1000(thousands)} آلاف`);
      else parts.push(`${convertUnder1000(thousands)} ألفاً`);
    }

    if (rest > 0) {
      parts.push(convertUnder1000(rest));
    }

    let result = `فقط ${parts.join(" و")} جنيهاً مصرياً`;
    if (piasters > 0) {
      result += ` و${convertUnder1000(piasters)} قرشاً`;
    }
    return `${result} لا غير`;
  }

  function setActiveTemplate(tpl) {
    state.activeTemplate = tpl;
    const isClassic = tpl === "classic";
    invoiceSheetClassic.classList.toggle("hidden", !isClassic);
    invoiceSheetModern.classList.toggle("hidden", isClassic);
    tabClassic.classList.toggle("active", isClassic);
    tabModern.classList.toggle("active", !isClassic);
  }

  function renderInvoicePreview() {
    const titleText = state.title || "فاتورة شراء";
    const custText = state.customer || "";
    const dateText = state.date || "";

    // Classic Header
    invTitle.textContent = titleText;
    invCustomer.textContent = custText;
    invDate.textContent = dateText;

    // Modern Header
    modTitle.textContent = titleText;
    modCustomer.textContent = custText;
    modDate.textContent = dateText;

    const activeRows = getFilteredRows().filter((r) => r.included);
    invTbody.innerHTML = "";
    modTbody.innerHTML = "";

    let grandTotal = 0;
    let totalQty = 0;

    activeRows.forEach((row, index) => {
      grandTotal += row.total;
      totalQty += Number(row.qty) || 0;

      // Classic Row
      const trClassic = document.createElement("tr");
      trClassic.innerHTML = `
        <td class="col-idx">${index + 1}</td>
        <td class="col-name">${escapeHtml(row.name)}</td>
        <td class="col-qty">${formatNumber(row.qty)}</td>
        <td class="col-price">${formatNumber(row.price)}</td>
        <td class="col-total">${formatNumber(row.total)}</td>
      `;
      invTbody.appendChild(trClassic);

      // Modern Row
      const trModern = document.createElement("tr");
      trModern.innerHTML = `
        <td class="mcol-idx">${index + 1}</td>
        <td class="mcol-name">${escapeHtml(row.name)}</td>
        <td class="mcol-qty">${formatNumber(row.qty)}</td>
        <td class="mcol-price">${formatNumber(row.price)}</td>
        <td class="mcol-total">${formatNumber(row.total)}</td>
      `;
      modTbody.appendChild(trModern);
    });

    const formattedTotal = formatNumber(grandTotal);
    const formattedQty = formatNumber(totalQty);

    invGrandTotal.textContent = formattedTotal;

    modItemCount.textContent = `${activeRows.length} صنف`;
    modTotalQty.textContent = formattedQty;
    modGrandTotalTop.textContent = formattedTotal;
    modAmountWords.textContent = numberToArabicWords(grandTotal);
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  // ==================== File Upload & UI Events ====================

  async function handleFile(file) {
    if (!file || !file.name.toLowerCase().endsWith(".pdf")) {
      alert("من فضلك اختر ملف PDF خاص بكشف الحساب.");
      return;
    }

    fileNameBadge.textContent = `جاري قراءة: ${file.name} ...`;
    fileNameBadge.classList.remove("hidden");

    try {
      const result = await parseStatementPDF(file);
      state.customer = result.customerName;
      state.rows = result.rows;
      state.dateFilter = "ALL";
      state.date = getTodayFormatted();

      inpCustomer.value = state.customer;
      inpDate.value = state.date;
      inpTitle.value = state.title;

      fileNameBadge.textContent = `✅ تم تحميل: ${file.name} (${result.rows.length} حركة)`;

      editorSection.classList.remove("hidden");
      invoiceWrapper.classList.remove("hidden");

      renderDateFilterOptions();
      renderAll();
    } catch (err) {
      console.error(err);
      fileNameBadge.textContent = `❌ تعذر قراءة الملف: ${err.message}`;
      alert("حدث خطأ أثناء قراءة ملف الـ PDF. تأكد أنه ملف كشف حساب سليم.");
    }
  }

  pdfInput.addEventListener("change", (e) => {
    if (e.target.files && e.target.files[0]) {
      handleFile(e.target.files[0]);
    }
  });

  dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropZone.classList.add("drag-over");
  });

  dropZone.addEventListener("dragleave", () => {
    dropZone.classList.remove("drag-over");
  });

  dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropZone.classList.remove("drag-over");
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFile(e.dataTransfer.files[0]);
    }
  });

  inpTitle.addEventListener("input", (e) => {
    state.title = e.target.value;
    renderInvoicePreview();
    updateDocumentTitle();
  });

  inpCustomer.addEventListener("input", (e) => {
    state.customer = e.target.value;
    renderInvoicePreview();
    updateDocumentTitle();
  });

  inpDate.addEventListener("input", (e) => {
    state.date = e.target.value;
    renderInvoicePreview();
  });

  selDateFilter.addEventListener("change", (e) => {
    state.dateFilter = e.target.value;
    renderAll();
  });

  chkHidePrices.addEventListener("change", (e) => {
    state.hidePrices = e.target.checked;
    invoiceSheetClassic.classList.toggle("hide-prices", state.hidePrices);
    invoiceSheetModern.classList.toggle("hide-prices", state.hidePrices);
  });

  chkShowSkipped.addEventListener("change", (e) => {
    state.showSkipped = e.target.checked;
    renderEditor();
  });

  btnAddRow.addEventListener("click", () => {
    state.rows.push({
      id: nextRowId++,
      date: state.dateFilter === "ALL" ? state.date : state.dateFilter,
      name: "",
      qty: 1,
      price: 0,
      total: 0,
      included: true,
      skippedReason: "",
      rawDetails: "",
    });
    renderAll();
  });

  btnSelectAll.addEventListener("click", () => {
    const filtered = getFilteredRows();
    const anyUnchecked = filtered.some((r) => !r.included);
    filtered.forEach((r) => (r.included = anyUnchecked));
    renderAll();
  });

  function triggerPrint(templateName) {
    setActiveTemplate(templateName);
    updateDocumentTitle();
    setTimeout(() => window.print(), 60);
  }

  tabClassic.addEventListener("click", () => setActiveTemplate("classic"));
  tabModern.addEventListener("click", () => setActiveTemplate("modern"));

  btnPrintClassic.addEventListener("click", () => triggerPrint("classic"));
  btnPrintClassicBottom.addEventListener("click", () => triggerPrint("classic"));
  btnPrintModern.addEventListener("click", () => triggerPrint("modern"));
  btnPrintModernBottom.addEventListener("click", () => triggerPrint("modern"));

  // Initialize date input
  inpDate.value = state.date;
})();

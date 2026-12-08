/**
 * شيت طباعة الباركود (35mm x 30mm مقسوم نصين) — مطابق لإعدادات أودو
 * ملف واحد فقط! الصق هذا الكود بالكامل داخل: Extensions -> Apps Script -> Code.gs ثم احفظ (Ctrl+S)
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🏷️ طباعة الباركود")
    .addItem("🖨️ طباعة الصف المحدد", "printSelectedRow")
    .addItem("🖨️ طباعة كل الأصناف في الشيت", "printAllRows")
    .addSeparator()
    .addItem("⚡ توليد باركود تلقائي للفارغ", "generateMissingBarcodes")
    .addToUi();
}

function sanitizeDigits_(val) {
  if (val === null || val === undefined) return "";
  var str = String(val);
  var arabic = ["٠", "١", "٢", "٣", "٤", "٥", "٦", "٧", "٨", "٩"];
  for (var i = 0; i < 10; i++) {
    str = str.split(arabic[i]).join(String(i));
  }
  return str.trim();
}

function generateRandomBarcode_() {
  var rand = Math.floor(10000000 + Math.random() * 90000000);
  return "20" + String(rand);
}

function generateMissingBarcodes() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert("لا توجد أصناف في الشيت.");
    return;
  }
  var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  var generated = 0;
  for (var i = 0; i < data.length; i++) {
    var name = String(data[i][0] || "").trim();
    var barcode = String(data[i][1] || "").trim();
    if (name && !barcode) {
      var cell = sheet.getRange(i + 2, 2);
      cell.setNumberFormat("@");
      cell.setValue(generateRandomBarcode_());
      generated++;
    }
  }
  SpreadsheetApp.getUi().alert("تم توليد باركود تلقائي لـ " + generated + " صنف.");
}

function printSelectedRow() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = sheet.getActiveRange();
  if (!range) {
    SpreadsheetApp.getUi().alert("حدد صفاً واحداً على الأقل أولاً.");
    return;
  }
  var startRow = Math.max(2, range.getRow());
  var numRows = range.getNumRows();
  if (range.getRow() === 1) numRows = Math.max(0, numRows - 1);
  if (numRows <= 0) {
    SpreadsheetApp.getUi().alert("حدد صف صنف (تحت صف العناوين).");
    return;
  }
  var values = sheet.getRange(startRow, 1, numRows, 4).getValues();
  openPrintDialog_(values);
}

function printAllRows() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert("لا توجد أصناف في الشيت للطباعة.");
    return;
  }
  var values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  openPrintDialog_(values);
}

function openPrintDialog_(values) {
  var items = [];
  for (var i = 0; i < values.length; i++) {
    var name = String(values[i][0] || "").trim();
    var barcode = sanitizeDigits_(values[i][1]);
    var price = sanitizeDigits_(values[i][2]) || "0";
    var copies = parseInt(sanitizeDigits_(values[i][3]), 10) || 1;
    if (barcode) {
      items.push({
        name: name,
        barcode: barcode,
        price: price,
        copies: Math.max(1, copies),
      });
    }
  }

  if (items.length === 0) {
    SpreadsheetApp.getUi().alert(
      "لا يوجد أي صف يحتوي على باركود.\nاستخدم (⚡ توليد باركود تلقائي للفارغ) أولاً."
    );
    return;
  }

  var props = PropertiesService.getDocumentProperties();
  var savedBrand = props.getProperty("BRAND_NAME") || "";
  var savedShowBrand = props.getProperty("SHOW_BRAND");
  var showBrandBool = savedShowBrand === null ? Boolean(savedBrand) : savedShowBrand === "true";
  var savedW = parseFloat(props.getProperty("LABEL_W")) || 38.8;
  var savedH = parseFloat(props.getProperty("LABEL_H")) || 25.4;
  var savedOffsetX = props.getProperty("OFFSET_X");
  var offsetXNum = savedOffsetX === null ? 5 : parseFloat(savedOffsetX) || 0;

  var itemsJson = JSON.stringify(items);
  var htmlStr = buildPrintDialogHtml_(itemsJson, savedBrand, showBrandBool, savedW, savedH, offsetXNum);
  var html = HtmlService.createHtmlOutput(htmlStr)
    .setWidth(460)
    .setHeight(485);
  SpreadsheetApp.getUi().showModalDialog(html, "🖨️ طباعة ملصقات الباركود (" + savedW + "×" + savedH + "mm)");
}

function saveBrandSettings(brandName, showBrand, labelW, labelH, offsetX) {
  var props = PropertiesService.getDocumentProperties();
  props.setProperty("BRAND_NAME", String(brandName || "").trim());
  props.setProperty("SHOW_BRAND", showBrand ? "true" : "false");
  if (labelW && parseFloat(labelW) > 10) props.setProperty("LABEL_W", String(parseFloat(labelW)));
  if (labelH && parseFloat(labelH) > 10) props.setProperty("LABEL_H", String(parseFloat(labelH)));
  if (offsetX !== undefined && offsetX !== null && !isNaN(parseFloat(offsetX))) {
    props.setProperty("OFFSET_X", String(parseFloat(offsetX)));
  }
  return true;
}

function buildPrintDialogHtml_(itemsJson, savedBrand, showBrandBool, savedW, savedH, offsetXNum) {
  var safeBrandJson = JSON.stringify(String(savedBrand || ""));
  var safeShowBrand = showBrandBool ? "true" : "false";
  var initW = Number(savedW) || 38.8;
  var initH = Number(savedH) || 25.4;
  var initOffsetX = isNaN(Number(offsetXNum)) ? 5 : Number(offsetXNum);
  return [
    '<!DOCTYPE html>',
    '<html lang="ar" dir="rtl">',
    '<head>',
    '<base target="_top" />',
    '<meta charset="UTF-8" />',
    '<script src="https://cdn.jsdelivr.net/npm/jsbarcode@3.11.6/dist/JsBarcode.all.min.js"><\/script>',
    '<style>',
    '* { box-sizing: border-box; font-family: Arial, Tahoma, sans-serif; }',
    'body { margin: 0; padding: 14px; background: #f8faf9; color: #111; direction: rtl; }',
    '.summary { background: #eff5f2; border: 1px solid #0e6b5c; border-radius: 8px; padding: 10px 12px; margin-bottom: 12px; font-size: 13px; color: #0e6b5c; font-weight: bold; display: flex; justify-content: space-between; }',
    '.field { margin-bottom: 10px; }',
    '.field input[type="text"], .field input[type="number"] { width: 100%; padding: 7px 10px; border: 1px solid #cbd5e1; border-radius: 7px; font-size: 13px; }',
    '.size-row { display: flex; gap: 10px; margin-bottom: 10px; }',
    '.size-row > div { flex: 1; }',
    '.size-row label { display: block; font-size: 11px; font-weight: bold; color: #555; margin-bottom: 3px; }',
    '.chk-row { display: flex; align-items: center; gap: 6px; margin-bottom: 6px; font-size: 13px; font-weight: bold; cursor: pointer; }',
    '.preview-box { background: #fff; border: 1px dashed #cbd5e1; border-radius: 8px; padding: 14px; display: flex; justify-content: center; margin-bottom: 14px; }',
    '.sticker { background: #fff; border: 1px solid #94a3b8; display: flex; flex-direction: column; justify-content: space-evenly; align-items: center; padding: 0.4mm 1mm; overflow: hidden; transform: scale(1.25); }',
    '.half { display: flex; flex-direction: column; justify-content: center; align-items: center; overflow: hidden; }',
    '.half + .half { border-top: 1px dashed #ccc; }',
    '.brand { font-size: 6px; font-weight: bold; color: #000; text-align: center; width: 100%; line-height: 1; margin-bottom: 0.2mm; }',
    '.info { display: flex; justify-content: space-between; align-items: center; width: 100%; margin-top: 0.3mm; }',
    '.pname { font-size: 7.5px; font-weight: bold; color: #000; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 62%; }',
    '.pprice { font-size: 7.5px; font-weight: bold; color: #000; white-space: nowrap; }',
    '.actions { display: flex; gap: 8px; justify-content: flex-end; }',
    'button { border: none; border-radius: 8px; padding: 9px 18px; font-size: 14px; font-weight: bold; cursor: pointer; }',
    '.btn-print { background: #0e6b5c; color: #fff; flex: 1; }',
    '.btn-print:hover { background: #0a5246; }',
    '.btn-close { background: #e5e7eb; color: #374151; }',
    '</style>',
    '</head>',
    '<body>',
    '<div class="summary"><span id="lblCount"></span><span id="lblTotalStickers"></span></div>',
    '<div class="field">',
    '  <label class="chk-row"><input type="checkbox" id="chkBrand" /><span>إظهار اسم البراند / المحل على الملصق</span></label>',
    '  <input type="text" id="inpBrand" value="" placeholder="اكتب اسم البراند أو المحل (يُحفظ تلقائياً)..." />',
    '</div>',
    '<div class="size-row">',
    '  <div><label>عرض الاستيكر (mm)</label><input type="number" step="0.1" id="inpW" /></div>',
    '  <div><label>ارتفاع الاستيكر (mm)</label><input type="number" step="0.1" id="inpH" /></div>',
    '  <div><label>إزاحة يمين/شمال (mm)</label><input type="number" step="0.5" id="inpOffX" /></div>',
    '</div>',
    '<div class="preview-box"><div id="preview" class="sticker"></div></div>',
    '<div class="actions">',
    '  <button class="btn-print" onclick="printNow()">🖨️ طباعة فورية</button>',
    '  <button class="btn-close" onclick="google.script.host.close()">إغلاق</button>',
    '</div>',
    '<script>',
    'var items = ' + itemsJson + ';',
    'var initialBrand = ' + safeBrandJson + ';',
    'var initialShowBrand = ' + safeShowBrand + ';',
    'document.getElementById("inpBrand").value = initialBrand;',
    'document.getElementById("chkBrand").checked = initialShowBrand;',
    'document.getElementById("inpW").value = ' + initW + ';',
    'document.getElementById("inpH").value = ' + initH + ';',
    'document.getElementById("inpOffX").value = ' + initOffsetX + ';',
    'function getDims(){',
    '  var w = parseFloat(document.getElementById("inpW").value) || 38.8;',
    '  var h = parseFloat(document.getElementById("inpH").value) || 25.4;',
    '  var offX = parseFloat(document.getElementById("inpOffX").value); if (isNaN(offX)) offX = 5;',
    '  var innerW = Math.max(15, +(w - 6).toFixed(2));',
    '  var halfH = Math.max(8, +((h - 1.2) / 2).toFixed(2));',
    '  var svgHBrand = Math.max(4.5, +(halfH - 4.4).toFixed(2));',
    '  var svgHNoBrand = Math.max(5.5, +(halfH - 3.2).toFixed(2));',
    '  return { w: w, h: h, offX: offX, innerW: innerW, halfH: halfH, svgHBrand: svgHBrand, svgHNoBrand: svgHNoBrand };',
    '}',
    'var saveTimer = null;',
    'function persistBrand(){',
    '  clearTimeout(saveTimer);',
    '  saveTimer = setTimeout(function(){',
    '    var b = (document.getElementById("inpBrand").value || "").trim();',
    '    var s = document.getElementById("chkBrand").checked;',
    '    var d = getDims();',
    '    google.script.run.saveBrandSettings(b, s, d.w, d.h, d.offX);',
    '  }, 300);',
    '}',
    'function esc(s){return String(s||"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");}',
    'var totalStickers = items.reduce(function(a,b){return a+(parseInt(b.copies,10)||1);},0);',
    'document.getElementById("lblCount").textContent = "عدد الأصناف: " + items.length;',
    'document.getElementById("lblTotalStickers").textContent = "إجمالي الاستيكرات: " + totalStickers;',
    'function renderPreview(){',
    '  var item = items[0];',
    '  var d = getDims();',
    '  var showBrand = document.getElementById("chkBrand").checked;',
    '  var brandName = (document.getElementById("inpBrand").value || "").trim();',
    '  var useBrand = showBrand && Boolean(brandName);',
    '  var svgH = useBrand ? d.svgHBrand : d.svgHNoBrand;',
    '  var brandHtml = useBrand ? \'<span class="brand">\' + esc(brandName) + "</span>" : "";',
    '  var prev = document.getElementById("preview");',
    '  prev.style.width = d.w + "mm";',
    '  prev.style.height = d.h + "mm";',
    '  var halfStyle = "width:" + d.innerW + "mm;height:" + d.halfH + "mm;";',
    '  prev.innerHTML =',
    '    \'<div class="half" style="\' + halfStyle + \'">\' + brandHtml + \'<svg id="p1" style="width:100%;height:\' + svgH + \'mm;"></svg><div class="info"><span class="pname">\' + esc(item.name) + \'</span><span class="pprice">\' + esc(item.price) + " ج</span></div></div>" +',
    '    \'<div class="half" style="\' + halfStyle + \'">\' + brandHtml + \'<svg id="p2" style="width:100%;height:\' + svgH + \'mm;"></svg><div class="info"><span class="pname">\' + esc(item.name) + \'</span><span class="pprice">\' + esc(item.price) + " ج</span></div></div>";',
    '  ["p1","p2"].forEach(function(id){',
    '    JsBarcode("#"+id, item.barcode, {format:"CODE128",width:1.6,height:34,displayValue:true,font:"Arial",fontSize:11,fontOptions:"bold",margin:0,textMargin:1});',
    '  });',
    '}',
    'document.getElementById("chkBrand").addEventListener("change", function(){ renderPreview(); persistBrand(); });',
    'document.getElementById("inpBrand").addEventListener("input", function(){',
    '  var val = (this.value || "").trim();',
    '  if (val && !document.getElementById("chkBrand").checked) { document.getElementById("chkBrand").checked = true; }',
    '  renderPreview(); persistBrand();',
    '});',
    'document.getElementById("inpW").addEventListener("input", function(){ renderPreview(); persistBrand(); });',
    'document.getElementById("inpH").addEventListener("input", function(){ renderPreview(); persistBrand(); });',
    'document.getElementById("inpOffX").addEventListener("input", function(){ renderPreview(); persistBrand(); });',
    'renderPreview();',
    'function printNow(){',
    '  var showBrand = document.getElementById("chkBrand").checked;',
    '  var brandName = (document.getElementById("inpBrand").value || "").trim();',
    '  var d = getDims();',
    '  google.script.run.saveBrandSettings(brandName, showBrand, d.w, d.h, d.offX);',
    '  var useBrand = showBrand && Boolean(brandName);',
    '  var svgH = useBrand ? d.svgHBrand : d.svgHNoBrand;',
    '  var old = document.getElementById("printFrame"); if(old) old.remove();',
    '  var iframe = document.createElement("iframe");',
    '  iframe.id = "printFrame"; iframe.style.position = "fixed"; iframe.style.top = "-10000px";',
    '  iframe.style.width = d.w + "mm"; iframe.style.height = d.h + "mm"; iframe.style.border = "none";',
    '  document.body.appendChild(iframe);',
    '  var css = "@page { size: " + d.w + "mm " + d.h + "mm; margin: 0; } * { box-sizing: border-box; margin: 0; padding: 0; } html, body { width: " + d.w + "mm; height: " + d.h + "mm; background: #fff; font-family: Arial, Helvetica, sans-serif; -webkit-print-color-adjust: exact; } .label { width: " + d.w + "mm; height: " + d.h + "mm; display: flex; flex-direction: column; justify-content: space-evenly; align-items: center; padding: 0.4mm 0; page-break-after: always; overflow: hidden; } .half { width: " + d.innerW + "mm; height: " + d.halfH + "mm; display: flex; flex-direction: column; justify-content: center; align-items: center; overflow: hidden; transform: translateX(" + d.offX + "mm); } .half svg { width: 100% !important; height: " + svgH + "mm !important; } .brand { font-size: 6px; font-weight: bold; color: #000; text-align: center; width: 100%; line-height: 1; margin-bottom: 0.2mm; } .info { display: flex; justify-content: space-between; align-items: center; width: 100%; margin-top: 0.3mm; direction: rtl; } .pname { font-size: 7.5px; font-weight: bold; color: #000; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 62%; } .pprice { font-size: 7.5px; font-weight: bold; color: #000; white-space: nowrap; }";',
    '  var labelsHtml = "", bcList = [];',
    '  var brandHtml = useBrand ? \'<span class="brand">\' + esc(brandName) + "</span>" : "";',
    '  items.forEach(function(it){',
    '    var copies = parseInt(it.copies,10)||1;',
    '    for(var c=0;c<copies;c++){',
    '      var id1 = "b"+Math.random().toString(36).slice(2,10);',
    '      var id2 = "b"+Math.random().toString(36).slice(2,10);',
    '      bcList.push({id:id1,val:it.barcode},{id:id2,val:it.barcode});',
    '      labelsHtml += \'<div class="label"><div class="half">\'+brandHtml+\'<svg id="\'+id1+\'"></svg><div class="info"><span class="pname">\'+esc(it.name)+\'</span><span class="pprice">\'+esc(it.price)+\' ج</span></div></div><div class="half">\'+brandHtml+\'<svg id="\'+id2+\'"></svg><div class="info"><span class="pname">\'+esc(it.name)+\'</span><span class="pprice">\'+esc(it.price)+\' ج</span></div></div></div>\';',
    '    }',
    '  });',
    '  var doc = iframe.contentWindow.document;',
    '  doc.open(); doc.write("<!DOCTYPE html><html><head><meta charset=UTF-8><style>"+css+"</style></head><body>"+labelsHtml+"</body></html>"); doc.close();',
    '  bcList.forEach(function(b){',
    '    var el = doc.getElementById(b.id);',
    '    if(el) JsBarcode(el, b.val, {format:"CODE128",width:1.6,height:34,displayValue:true,font:"Arial",fontSize:11,fontOptions:"bold",margin:0,textMargin:1});',
    '  });',
    '  setTimeout(function(){ iframe.contentWindow.focus(); iframe.contentWindow.print(); }, 250);',
    '}',
    '<\/script>',
    '</body>',
    '</html>'
  ].join("\n");
}

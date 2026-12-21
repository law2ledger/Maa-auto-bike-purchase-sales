/* Tally Purchase / Sales -> Master Template (offline tool)
   Export: asli template .xlsx ko hi patch karke banti hai, taki har cell ka format same rahe. */
(function () {
  'use strict';

  var BUILD = 'v3.0 · 21-12-2026';
  var DATA_SHEET = 'xl/worksheets/sheet1.xml';
  var SST = 'xl/sharedStrings.xml';
  var COLS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';

  /* 20-column itemized template (purchase + sales) */
  var COLS20 = [
    ['gstin', 'str'], ['party', 'str'], ['invNo', 'str'], ['date', 'date'], ['pos', 'str'],
    ['item', 'str'], ['hsn', 'hsn'], ['rate', 'num'], ['qty', 'num'], ['uom', 'str'],
    ['gstRate', 'num'], ['taxable', 'num'], ['igst', 'num'], ['cgst', 'num'], ['sgst', 'num'],
    ['empty', 'empty'], ['empty', 'empty'], ['empty', 'empty'], ['narration', 'str'], ['empty', 'empty']
  ];
  /* 15-column non-itemized template (service charges) */
  var COLS15 = [
    ['gstin', 'str'], ['party', 'str'], ['invNo', 'str'], ['date', 'date'], ['pos', 'str'],
    ['particulars', 'str'], ['gstRate', 'num'], ['taxable', 'num'], ['igst', 'num'],
    ['cgst', 'num'], ['sgst', 'num'], ['empty', 'empty'], ['empty', 'empty'], ['empty', 'empty'],
    ['narration', 'str']
  ];

  var MODULES = {
    purchase: {
      title: 'Purchase', store: 'mpt_v3_purchase', cols: COLS20,
      tpl: function () { return TEMPLATE_PURCHASE_B64; },
      file: 'Master_Purchase_Templet_',
      hint: 'Part purchase aur bike purchase ki Tally Excel files daalein.',
      exportLabel: 'Master Purchase Template export karein (.xlsx)'
    },
    sales: {
      title: 'Sales', store: 'mpt_v3_sales', cols: COLS20,
      tpl: function () { return TEMPLATE_SALES_B64; },
      file: 'Master_Sales_Templet_',
      hint: 'Vehicle sales, Part sales aur Service invoice ki Tally files daalein — item lines itemized template me, service-charge (UOM = Each) lines non-itemized template me chali jati hain.',
      exportLabel: 'Itemized sales export karein (.xlsx)'
    },
    service: {
      title: 'Service charges', store: 'mpt_v3_service', cols: COLS15,
      tpl: function () { return TEMPLATE_SERVICE_B64; },
      file: 'Service_Charges_NonItemized_',
      exportLabel: 'Service charges export karein (non-itemized .xlsx)'
    }
  };

  /* ---------- helpers ---------- */
  function r2(v) { return Math.round((Number(v) + Number.EPSILON) * 100) / 100; }
  function num(v) {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    var s = String(v).replace(/[,\s₹]/g, '');
    var n = parseFloat(s);
    return isFinite(n) ? n : 0;
  }
  function txt(v) { return v === null || v === undefined ? '' : String(v).replace(/\u00a0/g, ' ').trim(); }
  function norm(h) { return txt(h).replace(/\s+/g, ' ').toLowerCase(); }
  function pad(n) { return (n < 10 ? '0' : '') + n; }

  var MON = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };

  function toDate(v) {
    if (v instanceof Date && !isNaN(v)) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    if (typeof v === 'number' && isFinite(v)) {
      var ms = Math.round((v - 25569) * 86400000);
      var d = new Date(ms);
      return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    }
    var s = txt(v);
    if (!s) return null;
    var m = s.match(/^(\d{1,2})[-\/ .]([A-Za-z]{3,})[-\/ .](\d{2,4})$/);
    if (m) {
      var mo = MON[m[2].slice(0, 3).toLowerCase()];
      if (mo !== undefined) {
        var y = +m[3]; if (y < 100) y += 2000;
        return new Date(y, mo, +m[1]);
      }
    }
    m = s.match(/^(\d{1,2})[-\/ .](\d{1,2})[-\/ .](\d{2,4})$/);
    if (m) {
      var y2 = +m[3]; if (y2 < 100) y2 += 2000;
      return new Date(y2, +m[2] - 1, +m[1]);
    }
    m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    var d2 = new Date(s);
    return isNaN(d2) ? null : new Date(d2.getFullYear(), d2.getMonth(), d2.getDate());
  }

  function excelSerial(d) {
    return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
  }

  function cleanParty(s) {
    s = txt(s).replace(/\s+/g, ' ');
    var m = s.match(/^(.*?)\s*(\d{4,6}-[0-9A-Za-z-]+)$/);
    if (m && m[1]) s = m[1];
    return s.trim();
  }

  function stripPartNo(name, partNo) {
    name = txt(name);
    var p = txt(partNo);
    if (p) {
      if (name.slice(-(p.length + 1)) === '-' + p) name = name.slice(0, -(p.length + 1));
      else if (name.slice(-p.length) === p) name = name.slice(0, -p.length);
    }
    return name.replace(/[\s-]+$/, '').replace(/\s+/g, ' ').trim();
  }

  /* part code jaisa suffix hata do: "-17208AAT00099S", "-SPDCHC0002S" */
  function stripTrailingCode(name) {
    name = txt(name);
    var m = name.match(/^(.*\S)\s*-\s*([A-Za-z0-9]{7,})$/);
    if (m && /\d/.test(m[2])) name = m[1];
    return name.replace(/[\s-]+$/, '').replace(/\s+/g, ' ').trim();
  }

  function bikeName(model, variant) {
    model = txt(model).replace(/\s+/g, ' ').replace(/\s+\+/g, '+');
    variant = txt(variant).replace(/\s+/g, ' ').replace(/\s+\+/g, '+');
    return (model + ' ' + variant).replace(/\s+/g, ' ').trim();
  }

  /* Place of Supply: khali ya sirf code (BH, BR) ho to Bihar; warna asli state ka naam */
  var STATE_FIX = {
    'BH': 'Bihar', 'BR': 'Bihar', 'BIHAR': 'Bihar',
    'W BENGAL': 'West Bengal', 'WEST BENGAL': 'West Bengal', 'WB': 'West Bengal',
    'UP': 'Uttar Pradesh', 'MP': 'Madhya Pradesh', 'AP': 'Andhra Pradesh',
    'TN': 'Tamil Nadu', 'MH': 'Maharashtra', 'GJ': 'Gujarat', 'RJ': 'Rajasthan',
    'PB': 'Punjab', 'HR': 'Haryana', 'DL': 'Delhi', 'OD': 'Odisha', 'OR': 'Odisha'
  };

  function posName(s) {
    var v = txt(s).toUpperCase().replace(/[.\s]+/g, ' ').trim();
    if (!v || v.length <= 2) return 'Bihar';
    if (STATE_FIX[v]) return STATE_FIX[v];
    return titleCase(v);
  }

  function titleCase(s) {
    s = txt(s).toLowerCase();
    return s.replace(/(^|\s)([a-z])/g, function (_, a, b) { return a + b.toUpperCase(); });
  }

  function hsnStr(v) {
    if (v === null || v === undefined || v === '') return '';
    if (typeof v === 'number') return String(Math.round(v));
    return txt(v).replace(/\.0+$/, '');
  }

  function xesc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }
  function numStr(v) {
    var s = String(Math.round(Number(v) * 1e6) / 1e6);
    return /e/i.test(s) ? Number(v).toFixed(6) : s;
  }

  /* ---------- storage ---------- */
  var memStore = {};
  function loadBatches(mod) {
    try { var raw = localStorage.getItem(MODULES[mod].store); return raw ? JSON.parse(raw) : []; }
    catch (e) { return memStore[mod] || []; }
  }
  function saveBatches(mod, list) {
    try { localStorage.setItem(MODULES[mod].store, JSON.stringify(list)); }
    catch (e) { memStore[mod] = list; }
  }

  var state = {
    tab: 'purchase',
    batches: {
      purchase: loadBatches('purchase'),
      sales: loadBatches('sales'),
      service: loadBatches('service')
    }
  };
  function cur() { return state.batches[state.tab]; }

  /* ---------- parsing ---------- */
  function parseWorkbook(buf, fileName) {
    var wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellDates: true });
    var ws = wb.Sheets[wb.SheetNames[0]];
    var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, blankrows: true, defval: null });

    var hi = -1, i, j;
    for (i = 0; i < Math.min(aoa.length, 15); i++) {
      var row = aoa[i] || [];
      for (j = 0; j < row.length; j++) {
        if (norm(row[j]) === 'invoice number' || norm(row[j]) === 'invoice no') { hi = i; break; }
      }
      if (hi >= 0) break;
    }
    if (hi < 0) throw new Error('Header row (Invoice Number) nahi mila — yeh Tally export file lagti hi nahi.');

    var map = {};
    (aoa[hi] || []).forEach(function (h, idx) {
      var k = norm(h);
      if (k && map[k] === undefined) map[k] = idx;
    });
    function col() {
      for (var a = 0; a < arguments.length; a++) {
        var k = norm(arguments[a]);
        if (map[k] !== undefined) return map[k];
      }
      return -1;
    }
    function get(row, idx) { return idx >= 0 ? row[idx] : null; }

    var module = map['supplier name'] !== undefined ? 'purchase'
      : (map['customer name'] !== undefined ? 'sales' : '');
    if (!module) throw new Error('Yeh file na Purchase hai na Sales (Supplier Name / Customer Name column nahi mila).');

    var kind = '';
    if (map['part name'] !== undefined || map['part no'] !== undefined) kind = 'parts';
    else if (map['model'] !== undefined && map['variant'] !== undefined) kind = 'bike';
    else if (map['sku name'] !== undefined) kind = 'service';
    if (!kind) throw new Error('Item columns pehchane nahi gaye (Part Name / Model+Variant / SKU Name).');

    var c = {
      invNo: col('invoice number', 'invoice no'), invDate: col('invoice date'),
      party: col('supplier name', 'customer name'),
      gstin: col('gstin no', 'gstin'), state: col('state'),
      hsn: col('hsn number', 'hsn', 'hsn code', 'hsn/sac number'),
      qty: col('actual received quantity', 'quantity', 'qty'), uom: col('uom'),
      invVal: col('invoice value', 'bill amount', 'total invoice amount'),
      narr: col('narration'),
      taxable: col('net taxable value', 'assessable value', 'value'),
      cgstA: col('cgst amt', 'cgst amount'), sgstA: col('sgst amt', 'sgst amount', 'sgst/utgst amt'),
      igstA: col('igst amt', 'igst amount'),
      cgstP: col('cgst %'), sgstP: col('sgst %', 'sgst/utgst %'), igstP: col('igst %'),
      partName: col('part name'), partNo: col('part no'),
      model: col('model'), variant: col('variant'), skuName: col('sku name')
    };

    var rows = [], svcRows = [], skipped = 0, zeroSvc = 0;
    for (i = hi + 1; i < aoa.length; i++) {
      var r = aoa[i] || [];
      var invNo = txt(get(r, c.invNo));
      if (!invNo || /^applied filters/i.test(invNo)) { skipped++; continue; }
      var dt = toDate(get(r, c.invDate));
      if (!dt) { skipped++; continue; }

      var qty = num(get(r, c.qty));
      if (!(qty > 0)) qty = 1;
      var taxable = r2(num(get(r, c.taxable)));
      var gstRate = r2(num(get(r, c.cgstP)) + num(get(r, c.sgstP)) + num(get(r, c.igstP)));
      var base = {
        gstin: txt(get(r, c.gstin)),
        party: cleanParty(get(r, c.party)),
        invNo: invNo,
        date: dt.getTime(),
        pos: posName(get(r, c.state)),
        gstRate: gstRate,
        taxable: taxable,
        igst: r2(num(get(r, c.igstA))),
        cgst: r2(num(get(r, c.cgstA))),
        sgst: r2(num(get(r, c.sgstA))),
        narration: txt(get(r, c.narr))
      };

      /* service invoice: 'Each' wali lines = service charge -> non-itemized template */
      if (kind === 'service' && txt(get(r, c.uom)).toLowerCase() === 'each') {
        var particulars = txt(get(r, c.skuName)).replace(/\s+/g, ' ');
        if (!particulars) { skipped++; continue; }
        if (taxable === 0 && base.cgst === 0 && base.sgst === 0 && base.igst === 0) { zeroSvc++; continue; }
        base.particulars = particulars;
        base.qty = 1;
        base.uom = 'Each';
        base.rate = taxable;
        svcRows.push(base);
        continue;
      }

      var item = '';
      if (kind === 'parts') item = stripPartNo(get(r, c.partName), get(r, c.partNo));
      else if (kind === 'bike') item = bikeName(get(r, c.model), get(r, c.variant));
      else item = stripTrailingCode(get(r, c.skuName));
      if (!item) { skipped++; continue; }

      rows.push({
        gstin: base.gstin, party: base.party, invNo: base.invNo, date: base.date, pos: base.pos,
        item: item,
        hsn: hsnStr(get(r, c.hsn)),
        rate: r2(taxable / qty),
        qty: qty,
        uom: txt(get(r, c.uom)) || 'PC',
        gstRate: gstRate,
        taxable: taxable,
        igst: base.igst, cgst: base.cgst, sgst: base.sgst,
        narration: base.narration,
        invValue: num(get(r, c.invVal))
      });
    }
    if (!rows.length && !svcRows.length) throw new Error('File me koi valid row nahi mili.');

    /* itemized rows: invoice total uske Invoice Value se match karo */
    adjustInvoiceTotals(rows);

    var out = [];
    if (rows.length) {
      out.push({
        id: 'b' + Date.now() + Math.random().toString(36).slice(2, 7),
        name: fileName, module: 'sales', kind: kind, added: Date.now(),
        invoices: uniqInvoices(rows), rows: rows, totals: totalsOf(rows),
        skipped: skipped, serviceSkipped: 0, zeroSkipped: 0
      });
    }
    if (svcRows.length) {
      out.push({
        id: 's' + Date.now() + Math.random().toString(36).slice(2, 7),
        name: fileName, module: 'service', kind: 'svc', added: Date.now(),
        invoices: uniqInvoices(svcRows), rows: svcRows, totals: totalsOf(svcRows),
        skipped: skipped, zeroSkipped: zeroSvc
      });
    }
    if (module === 'purchase') {
      /* purchase file me service rows nahi hote — sab ek hi batch */
      out[0].module = 'purchase';
      out[0].zeroSkipped = 0;
      out[0].serviceSkipped = 0;
    }
    return { module: module, kind: kind, batches: out };
  }

  function uniqInvoices(rows) {
    var seen = {}, out = [];
    rows.forEach(function (x) { if (!seen[x.invNo]) { seen[x.invNo] = 1; out.push(x.invNo); } });
    return out;
  }

  function adjustInvoiceTotals(rows) {
    var groups = {}, order = [];
    rows.forEach(function (x) {
      if (!groups[x.invNo]) { groups[x.invNo] = []; order.push(x.invNo); }
      groups[x.invNo].push(x);
    });
    order.forEach(function (inv) {
      var g = groups[inv], tot = 0, maxI = 0;
      g.forEach(function (x, k) {
        tot += x.taxable + x.igst + x.cgst + x.sgst;
        if (x.taxable > g[maxI].taxable) maxI = k;
      });
      var iv = g[0].invValue;
      if (iv > 0) {
        var diff = r2(iv - r2(tot));
        if (Math.abs(diff) >= 0.01) {
          g[maxI].taxable = r2(g[maxI].taxable + diff);
          g[maxI].rate = r2(g[maxI].taxable / g[maxI].qty);
        }
      }
    });
  }

  function totalsOf(rows) {
    var t = { taxable: 0, cgst: 0, sgst: 0, igst: 0, grand: 0, qty: 0 };
    rows.forEach(function (x) {
      t.taxable += x.taxable; t.cgst += x.cgst; t.sgst += x.sgst; t.igst += x.igst; t.qty += x.qty || 0;
      t.grand += x.taxable + x.cgst + x.sgst + x.igst;
    });
    Object.keys(t).forEach(function (k) { t[k] = r2(t[k]); });
    return t;
  }

  /* ---------- render ---------- */
  var $ = function (id) { return document.getElementById(id); };
  var KIND_LABEL = { parts: 'Parts', bike: 'Bike', service: 'Service (part lines)', svc: 'Service charges' };

  function money(v) {
    return '₹' + Number(v || 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function render() {
    var isSales = state.tab === 'sales';
    var list = isSales ? state.batches.sales.concat(state.batches.service) : state.batches.purchase;
    var tb = $('batchBody');
    tb.innerHTML = '';
    if (!list.length) {
      $('emptyMsg').style.display = '';
      $('tableWrap').style.display = 'none';
    } else {
      $('emptyMsg').style.display = 'none';
      $('tableWrap').style.display = '';
      list.forEach(function (b) {
        var tr = document.createElement('tr');
        tr.innerHTML = '<td class="fname" data-label="File" title="' + b.name + '">' + b.name + '</td>' +
          '<td data-label="Type"><span class="tag ' + b.kind + '">' + (KIND_LABEL[b.kind] || b.kind) + '</span></td>' +
          '<td class="r" data-label="Invoice">' + b.invoices.length + '</td>' +
          '<td class="r" data-label="Rows">' + b.rows.length + '</td>' +
          '<td class="r" data-label="Amount">' + money(b.totals.grand) + '</td>' +
          '<td class="r" data-label=""><button class="del" data-id="' + b.id + '">हटाएँ</button></td>';
        tb.appendChild(tr);
      });
    }

    var s = sumBuckets(state.batches[state.tab]);
    $('stRows').textContent = s.rows;
    $('stInv').textContent = s.invoices;
    $('stTax').textContent = money(s.taxable);
    $('stCgst').textContent = money(s.cgst);
    $('stSgst').textContent = money(s.sgst);
    $('stGrand').textContent = money(s.grand);
    $('exportBtn').disabled = !s.rows;
    $('clearBtn').disabled = !list.length;

    $('svcCard').style.display = isSales ? '' : 'none';
    if (isSales) {
      var v = sumBuckets(state.batches.service);
      $('svcRows').textContent = v.rows;
      $('svcInv').textContent = v.invoices;
      $('svcGrand').textContent = money(v.grand);
      $('svcExportBtn').disabled = !v.rows;
    }

    $('tabPurchase').className = 'tab' + (isSales ? '' : ' active');
    $('tabSales').className = 'tab' + (isSales ? ' active' : '');
    $('exportBtn').textContent = MODULES[state.tab].exportLabel;
    $('hint').textContent = MODULES[state.tab].hint;
    $('emptyMsg').textContent = 'Abhi ' + MODULES[state.tab].title + ' me koi file nahi judi hai.';
    $('salesTitle').textContent = isSales ? 'Itemized sales (item + service-part lines)' : 'Total (export me ye sab jayega)';
  }

  function sumBuckets(bucket) {
    var s = { rows: 0, invoices: 0, taxable: 0, cgst: 0, sgst: 0, igst: 0, grand: 0 };
    var seen = {};
    (bucket || []).forEach(function (b) {
      s.rows += b.rows.length;
      b.invoices.forEach(function (i) { if (!seen[i]) { seen[i] = 1; s.invoices++; } });
      s.taxable += b.totals.taxable; s.cgst += b.totals.cgst; s.sgst += b.totals.sgst;
      s.igst += b.totals.igst; s.grand += b.totals.grand;
    });
    return s;
  }

  function flash(msg, type) {
    var el = $('msg');
    el.textContent = msg;
    el.className = 'msg ' + (type || 'ok');
    el.style.display = '';
    clearTimeout(flash._t);
    flash._t = setTimeout(function () { el.style.display = 'none'; }, 9000);
  }

  /* ---------- import ---------- */
  function addToBucket(mod, batch) {
    var list = state.batches[mod];
    var known = {};
    list.forEach(function (x) { x.invoices.forEach(function (i) { known[i] = 1; }); });
    var fresh = batch.invoices.filter(function (i) { return !known[i]; });
    var dup = batch.invoices.length - fresh.length;
    if (!fresh.length) return { added: 0, dup: batch.invoices.length };
    if (dup) {
      batch.rows = batch.rows.filter(function (x) { return fresh.indexOf(x.invNo) >= 0; });
      batch.invoices = fresh;
      batch.totals = totalsOf(batch.rows);
    }
    list.push(batch);
    return { added: batch.rows.length, dup: dup };
  }

  function handleFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []);
    if (!files.length) return;
    var done = 0, msgs = [];
    files.forEach(function (f) {
      var rd = new FileReader();
      rd.onload = function () {
        try {
          var res = parseWorkbook(rd.result, f.name);
          if (res.module !== state.tab) {
            msgs.push(f.name + ': yeh ' + MODULES[res.module].title + ' ki file hai — ' + MODULES[res.module].title + ' tab me daalein.');
          } else {
            var parts = [];
            res.batches.forEach(function (b) {
              var r = addToBucket(b.module, b);
              if (r.added) parts.push(r.added + ' rows ' + MODULES[b.module].title + ' me' + (b.module === 'service' ? ' (non-itemized export)' : ''));
              else if (r.dup) msgs.push(f.name + ': ' + MODULES[b.module].title + ' ke saare invoice pehle se jude hain.');
              if (b.zeroSkipped) parts.push(b.zeroSkipped + ' zero-value service lines chhodi gayin');
            });
            if (parts.length) msgs.push(f.name + ': ' + parts.join(', ') + '.');
          }
        } catch (e) {
          msgs.push(f.name + ': ' + e.message);
        }
        if (++done === files.length) {
          saveBatches('purchase', state.batches.purchase);
          saveBatches('sales', state.batches.sales);
          saveBatches('service', state.batches.service);
          render();
          flash(msgs.join(' | ') || 'File jud gayi.', msgs.length ? 'warn' : 'ok');
        }
      };
      rd.onerror = function () {
        msgs.push(f.name + ': file padhi nahi ja saki.');
        if (++done === files.length) { render(); flash(msgs.join(' | '), 'err'); }
      };
      rd.readAsArrayBuffer(f);
    });
  }

  /* ---------- export: template ko patch karo ---------- */
  function collectRows() {
    var all = [];
    cur().forEach(function (b) { all = all.concat(b.rows); });
    all.sort(function (a, b) {
      if (a.date !== b.date) return a.date - b.date;
      if (a.invNo !== b.invNo) return a.invNo < b.invNo ? -1 : 1;
      return 0;
    });
    return all;
  }

  var STYLE_CACHE = {};

  function readTemplateStyles(sheetXml, key) {
    if (STYLE_CACHE[key]) return STYLE_CACHE[key];
    var row3 = sheetXml.match(/<row r="3"[\s\S]*?<\/row>/);
    if (!row3) throw new Error('Template ki row 3 nahi mili.');
    var map = {}, re = /<c r="([A-Z]+)3"([^>]*)>/g, m;
    while ((m = re.exec(row3[0]))) {
      var s = m[2].match(/s="(\d+)"/);
      map[m[1]] = s ? s[1] : null;
    }
    STYLE_CACHE[key] = map;
    return map;
  }

  function buildSheetXml(sheetXml, rows, cols, key, sstBase) {
    var styles = readTemplateStyles(sheetXml, key);
    sstBase = sstBase || 0;

    var head = sheetXml.slice(0, sheetXml.indexOf('<sheetData>'));
    var tail = sheetXml.slice(sheetXml.indexOf('</sheetData>') + '</sheetData>'.length);
    var row1 = sheetXml.match(/<row r="1"[\s\S]*?<\/row>/)[0];
    var row2 = sheetXml.match(/<row r="2"[\s\S]*?<\/row>/)[0];

    var sstAdd = [], sstIndex = {};
    function si(val) {
      if (sstIndex[val] === undefined) { sstIndex[val] = sstBase + sstAdd.length; sstAdd.push(val); }
      return sstIndex[val];
    }

    var out = [], stringCells = 0;
    rows.forEach(function (x, k) {
      var r = k + 3;
      var cells = [];
      cols.forEach(function (spec, ci) {
        var field = spec[0], type = spec[1];
        var L = COLS.charAt(ci);
        var s = styles[L];
        var sAttr = s === null || s === undefined ? '' : ' s="' + s + '"';
        var ref = L + r;
        if (type === 'empty') { cells.push('<c r="' + ref + '"' + sAttr + '/>'); return; }
        if (type === 'date') {
          cells.push('<c r="' + ref + '"' + sAttr + '><v>' + excelSerial(new Date(x.date)) + '</v></c>');
          return;
        }
        if (type === 'hsn') {
          var v = x.hsn;
          if (/^\d+$/.test(String(v))) { cells.push('<c r="' + ref + '"' + sAttr + '><v>' + numStr(v) + '</v></c>'); return; }
          type = 'str';
        }
        if (type === 'str') {
          var val = x[field];
          if (val === '' || val === null || val === undefined) { cells.push('<c r="' + ref + '"' + sAttr + '/>'); return; }
          stringCells++;
          cells.push('<c r="' + ref + '"' + sAttr + ' t="s"><v>' + si(val) + '</v></c>');
          return;
        }
        cells.push('<c r="' + ref + '"' + sAttr + '><v>' + numStr(x[field] || 0) + '</v></c>');
      });
      out.push('<row r="' + r + '" spans="1:' + cols.length + '" ht="15" x14ac:dyDescent="0.2">' + cells.join('') + '</row>');
    });

    var lastRow = rows.length + 2;
    var lastCol = COLS.charAt(cols.length - 1);
    head = head.replace(/<dimension ref="[^"]*"\/>/, '<dimension ref="A1:' + lastCol + lastRow + '"/>');
    var newSheet = head + '<sheetData>' + row1 + row2 + out.join('') + '</sheetData>' + tail;

    var newStrings = sstAdd.map(function (v) {
      return '<si><t xml:space="preserve">' + xesc(v) + '</t></si>';
    }).join('');

    return { sheet: newSheet, sstAdd: newStrings, addCount: stringCells, addUnique: sstAdd.length };
  }

  function patchSharedStrings(xml, addXml, addCount, addUnique) {
    var m = xml.match(/<sst([^>]*)>/);
    if (!m) throw new Error('sharedStrings.xml galat lagti hai.');
    var attrs = m[1];
    var c = attrs.match(/count="(\d+)"/);
    var existing = (xml.match(/<si\b/g) || []).length;
    var nc = (c ? parseInt(c[1], 10) : existing) + addCount;
    var nu = existing + addUnique;
    var newAttrs = attrs.replace(/count="\d+"/, 'count="' + nc + '"').replace(/uniqueCount="\d+"/, 'uniqueCount="' + nu + '"');
    if (!c) newAttrs += ' count="' + nc + '"';
    if (!/uniqueCount=/.test(newAttrs)) newAttrs += ' uniqueCount="' + nu + '"';
    var body = xml.replace(/<sst[^>]*>/, '<sst' + newAttrs + '>');
    return body.replace(/<\/sst>\s*$/, addXml + '</sst>');
  }

  async function buildWorkbookBlob(mod) {
    if (typeof JSZip === 'undefined') throw new Error('Zip library load nahi hui.');
    mod = mod || state.tab;
    var rows = collectRowsFor(mod);
    if (!rows.length) throw new Error('Export karne ke liye koi row nahi hai.');
    var zip = await JSZip.loadAsync(MODULES[mod].tpl(), { base64: true });
    var sheetXml = await zip.file(DATA_SHEET).async('string');
    var sstXml = await zip.file(SST).async('string');
    var sstBase = (sstXml.match(/<si\b/g) || []).length;
    var built = buildSheetXml(sheetXml, rows, MODULES[mod].cols, mod, sstBase);
    zip.file(DATA_SHEET, built.sheet);
    zip.file(SST, patchSharedStrings(sstXml, built.sstAdd, built.addCount, built.addUnique));
    Object.keys(zip.files).forEach(function (pth) {
      if (zip.files[pth].dir) { delete zip.files[pth]; }
    });
    return zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });
  }

  function collectRowsFor(mod) {
    var all = [];
    state.batches[mod].forEach(function (b) { all = all.concat(b.rows); });
    all.sort(function (a, b) {
      if (a.date !== b.date) return a.date - b.date;
      if (a.invNo !== b.invNo) return a.invNo < b.invNo ? -1 : 1;
      return 0;
    });
    return all;
  }

  async function exportFile(mod) {
    mod = mod || state.tab;
    if (!state.batches[mod].length) return;
    var btn = $(mod === state.tab ? 'exportBtn' : 'svcExportBtn');
    btn.disabled = true;
    try {
      var blob = await buildWorkbookBlob(mod);
      var d = new Date();
      var name = MODULES[mod].file + pad(d.getDate()) + pad(d.getMonth() + 1) + d.getFullYear() + '.xlsx';
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url; a.download = name;
      document.body.appendChild(a); a.click();
      setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 2000);
      flash('Export ho gaya: ' + name, 'ok');
    } catch (e) {
      flash('Export me dikkat: ' + e.message, 'err');
    }
    btn.disabled = !state.batches[mod].length;
  }

  /* ---------- wiring ---------- */
  function init() {
    $('build').textContent = BUILD;

    var di = $('fileInput');
    $('pickBtn').addEventListener('click', function () { di.click(); });
    di.addEventListener('change', function () { handleFiles(di.files); di.value = ''; });

    var dz = $('drop');
    ['dragenter', 'dragover'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.add('over'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.remove('over'); });
    });
    dz.addEventListener('drop', function (e) {
      if (e.dataTransfer && e.dataTransfer.files) handleFiles(e.dataTransfer.files);
    });

    $('tabPurchase').addEventListener('click', function () { state.tab = 'purchase'; render(); });
    $('tabSales').addEventListener('click', function () { state.tab = 'sales'; render(); });

    $('batchBody').addEventListener('click', function (e) {
      var t = e.target;
      if (t && t.classList.contains('del')) {
        var id = t.getAttribute('data-id');
        ['purchase', 'sales', 'service'].forEach(function (m) {
          state.batches[m] = state.batches[m].filter(function (b) { return b.id !== id; });
          saveBatches(m, state.batches[m]);
        });
        render();
        flash('Batch hata diya.', 'ok');
      }
    });

    $('exportBtn').addEventListener('click', function () { exportFile(state.tab); });
    $('svcExportBtn').addEventListener('click', function () { exportFile('service'); });

    $('clearBtn').addEventListener('click', function () {
      if (!state.batches[state.tab].length && !(state.tab === 'sales' && state.batches.service.length)) return;
      var what = state.tab === 'sales' ? 'Sales aur service charges' : MODULES[state.tab].title;
      if (!confirm(what + ' ka saara joda hua data mit jayega. Pakka?')) return;
      state.batches[state.tab] = [];
      saveBatches(state.tab, []);
      if (state.tab === 'sales') { state.batches.service = []; saveBatches('service', []); }
      render();
      flash('Sab clear ho gaya.', 'ok');
    });

    render();
  }

  /* test hooks */
  window.__app = {
    batches: function (mod) { return state.batches[mod || state.tab]; },
    tab: function (t) { if (t) { state.tab = t; render(); } return state.tab; },
    rows: function (mod) { return collectRowsFor(mod || state.tab); },
    blobB64: async function (mod) {
      var blob = await buildWorkbookBlob(mod || state.tab);
      var buf = await blob.arrayBuffer();
      var bytes = new Uint8Array(buf), bin = '';
      for (var i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
      return btoa(bin);
    },
    clear: function (mod) {
      state.batches[mod || state.tab] = [];
      saveBatches(mod || state.tab, []);
      render();
    }
  };

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();

  /* offline + installable (https ya localhost par; file:// par service worker nahi chalta) */
  var swOK = location.protocol === 'https:' || location.hostname === 'localhost' || location.hostname === '127.0.0.1';
  if ('serviceWorker' in navigator && swOK) {
    navigator.serviceWorker.register('sw.js').catch(function () {});
  }
})();

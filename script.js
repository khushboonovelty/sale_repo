/* ═══════════════════════════════════════════════════════════════
   BRAND WISE SALE SLIP SYSTEM — script.js
   Dependencies: jQuery, Bootstrap 5, SheetJS (xlsx.full.min.js)
   ═══════════════════════════════════════════════════════════════ */

$(function () {

  /* ─── STATE ─── */
  let brandData = {};   // { brandName: [rows] }
  let brandOrder = [];   // brands in original order
  let storeInfo = {};   // { name, address, mobile, dateRange }
  let slipModal = null; // Bootstrap 5 modal instance

  /* ─── HELPERS ─── */
  const fmt = v => '₹' + Number(v || 0).toLocaleString('en-IN');
  const today = () => {
    const d = new Date();
    return d.toLocaleDateString('en-IN', { day: '2-digit', month: '2-digit', year: 'numeric' })
      + ' ' + d.toLocaleDateString('en-IN', { weekday: 'short' });
  };

  /* ─── FILE UPLOAD WIRING ─── */
  $('#fileInput').on('change', function () {
    const file = this.files[0];
    if (file) handleFile(file);
  });

  // Drag & drop
  const zone = $('#uploadZone')[0];
  zone.addEventListener('dragover', e => { e.preventDefault(); $('#uploadZone').addClass('drag-over'); });
  zone.addEventListener('dragleave', () => $('#uploadZone').removeClass('drag-over'));
  zone.addEventListener('drop', e => {
    e.preventDefault();
    $('#uploadZone').removeClass('drag-over');
    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
  });

  /* ─── PARSE EXCEL ─── */
  function handleFile(file) {
    $('#uploadError').addClass('d-none').text('');
    const reader = new FileReader();
    reader.onload = function (e) {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: 'array', cellDates: true });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
        parseSheet(raw);
        renderApp();
      } catch (err) {
        showError('Could not read file. Please upload a valid .xls / .xlsx file.');
        console.error(err);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function parseSheet(rows) {
    brandData = {};
    brandOrder = [];
    storeInfo = {};

    // First few rows = store header
    const headerLines = [];
    let dataStartIdx = -1;

    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      const firstCell = (row[0] || '').toString().trim();

      // Detect column header row
      if (firstCell.toLowerCase() === 'from date' && row[2]) {
        dataStartIdx = i + 1;
        break;
      }
      headerLines.push(firstCell);
    }

    // Store metadata from header lines
    storeInfo.name = headerLines[0] || 'STORE';
    storeInfo.address = headerLines[1] || '';
    storeInfo.mobile = headerLines[2] || '';
    storeInfo.dateRange = headerLines[5] || '';

    if (dataStartIdx < 0) {
      showError('Could not find data header row. Check column names (From Date, Brand, Product…)');
      return;
    }

    // Parse data rows
    // Columns: From Date | To date | Brand | Product | Barcode | Sales Rate | Sales Qty | Amount | Closing Qty
    for (let i = dataStartIdx; i < rows.length; i++) {
      const row = rows[i];
      const brand = (row[2] || '').toString().trim();
      if (!brand) continue;                          // skip totals/empty rows

      const record = {
        product: (row[3] || '').toString().trim(),
        barcode: (row[4] || '').toString().trim(),
        mrp: Number(row[5]) || 0,
        qty: Number(row[6]) || 0,
        amount: Number(row[7]) || 0,
        closing: row[8] !== null && row[8] !== undefined ? Number(row[8]) : '-',
      };

      if (!brandData[brand]) {
        brandData[brand] = [];
        brandOrder.push(brand);
      }
      brandData[brand].push(record);
    }
  }

  /* ─── RENDER MAIN APP ─── */
  function renderApp() {
    if (!brandOrder.length) {
      showError('No brand data found in file.');
      return;
    }

    $('#uploadScreen').addClass('d-none');
    $('#appScreen').removeClass('d-none');

    // Topbar meta
    $('#topbarMeta').text(storeInfo.name + (storeInfo.dateRange ? '  ·  ' + storeInfo.dateRange : ''));

    // Summary strip
    const allRows = Object.values(brandData).flat();
    const totalQty = allRows.reduce((s, r) => s + r.qty, 0);
    const totalVal = allRows.reduce((s, r) => s + r.amount, 0);

    $('#summaryStrip').html(`
      <div class="summary-card">
        <div class="summary-card-label">Brands</div>
        <div class="summary-card-value">${brandOrder.length}</div>
      </div>
      <div class="summary-card">
        <div class="summary-card-label">Total Items Sold</div>
        <div class="summary-card-value">${totalQty}</div>
      </div>
      <div class="summary-card">
        <div class="summary-card-label">Total Sale Value</div>
        <div class="summary-card-value">${fmt(totalVal)}</div>
      </div>
      <div class="summary-card">
        <div class="summary-card-label">Date</div>
        <div class="summary-card-value" style="font-size:14px">${today()}</div>
      </div>
    `);

    // Brand table
    const tbody = $('#brandTableBody').empty();
    brandOrder.forEach((brand, idx) => {
      const rows = brandData[brand];
      const totalQty = rows.reduce((s, r) => s + r.qty, 0);
      const totalVal = rows.reduce((s, r) => s + r.amount, 0);

      tbody.append(`
        <tr>
          <td class="brand-num">${idx + 1}</td>
          <td>
            <div class="brand-name-cell">${brand}</div>
            <div class="brand-tag">${rows.length} products</div>
          </td>
          <td class="text-center"><span class="total-items-badge">${totalQty}</span></td>
          <td class="text-right total-value-cell">${fmt(totalVal)}</td>
          <td class="text-center">
            <button class="btn-view-sale" data-brand="${escAttr(brand)}">View Sale</button>
          </td>
          <td class="text-center">
            <button class="btn-print-brand" data-brand="${escAttr(brand)}">🖨️ Print</button>
          </td>
        </tr>
      `);
    });

    // Init Bootstrap 5 modal
    slipModal = new bootstrap.Modal(document.getElementById('slipModal'));
  }

  /* ─── VIEW SALE MODAL ─── */
  $(document).on('click', '.btn-view-sale', function () {
    const brand = $(this).data('brand');
    openSlipModal(brand);
  });

  function openSlipModal(brand) {
    const rows = brandData[brand] || [];
    const totalQty = rows.reduce((s, r) => s + r.qty, 0);
    const totalVal = rows.reduce((s, r) => s + r.amount, 0);

    $('#modalBrandName').text(brand);
    $('#modalDate').text(storeInfo.dateRange || today());
    $('#modalTotalsBar').html(`Total Items: ${totalQty} &nbsp;|&nbsp; Total Value: ${fmt(totalVal)}`);
    $('#modalFooterStore').text(storeInfo.name);

    // Set print brand reference for modal print button
    $('#btnPrintSlip').data('brand', brand);

    // Render table rows
    const tbody = $('#modalSlipBody').empty();
    rows.forEach(r => {
      
      tbody.append(`
        <tr>
          <td><div class="product-name">${r.product}</div></td>
          <td><span class="barcode-text">${r.barcode}</span></td>
          <td class="text-right">${fmt(r.mrp)}</td>
          <td class="text-center"><span class="qty-badge">${r.qty}</span></td>
          <td class="text-right">${fmt(r.amount)}</td>
          <td class="text-center" style="font-size:11px;color:#888">${r.closing}</td>
        </tr>
      `);
    });

    // Total row
    tbody.append(`
      <tr class="slip-total-row">
        <td colspan="3"><strong style="letter-spacing:2px">TOTAL</strong></td>
        <td class="text-center"><strong>${totalQty}</strong></td>
        <td class="text-right"><strong>${fmt(totalVal)}</strong></td>
        <td></td>
      </tr>
    `);

    slipModal.show();
  }

  /* ─── PRINT SINGLE BRAND (from modal) ─── */
  $('#btnPrintSlip').on('click', function () {
    const brand = $(this).data('brand');
    printBrands([brand]);
  });

  /* ─── PRINT SINGLE BRAND (from table) ─── */
  $(document).on('click', '.btn-print-brand', function () {
    const brand = $(this).data('brand');
    printBrands([brand]);
  });

  /* ─── PRINT ALL BRANDS — queue: one print job per brand for auto-cut ─── */
  $('#btnPrintAll').on('click', function () {
    printAllQueue([...brandOrder]);
  });
  let isPrinting = false;

  function printAllQueue(queue) {

    if (isPrinting) return;      // prevent double trigger
    if (!queue || queue.length === 0) return;

    isPrinting = true;

    function next() {

      if (queue.length === 0) {
        $('#printContainer').empty();
        isPrinting = false;
        return;
      }

      const brand = queue.shift();

      renderSingleBrandForPrint(brand);

      setTimeout(function () {
        window.print();
      }, 300);

      setTimeout(next, 2000); // give printer time to cut
    }

    next();
  }

  function renderSingleBrandForPrint(brand) {

    const container = $('#printContainer').empty();

    const rows = brandData[brand] || [];
    const totalQty = rows.reduce((s, r) => s + r.qty, 0);
    const totalVal = rows.reduce((s, r) => s + r.amount, 0);

    let rowsHtml = '';

    rows.forEach((r, ri) => {
      rowsHtml += `
      <tr>
        <td class="t-product">${ri + 1}. ${r.product}<br> ${r.barcode}</td>
        <td class="t-num">${r.qty}</td>
        <td class="t-num">${fmt(r.mrp)}</td>
        <td class="t-num">${fmt(r.amount)}</td>
        <td class="t-num">${r.closing}</td>
      </tr>
    `;
    });

    const slipHtml = `
    <div class="thermal-slip">
      <div class="t-store">
        <div><strong>${storeInfo.name}</strong></div>
        <div>${storeInfo.address}</div>
        <div>${storeInfo.mobile}</div>
        <div>${storeInfo.dateRange}</div>
      </div>
      <div class="t-brand">${brand}</div>
      <div class="t-meta">${storeInfo.dateRange || today()}</div>
      <table>
        <thead>
              <tr>
                <th>Product</th>
                <th style="text-align:right">Qty</th>
                <th style="text-align:right">MRP</th>
                <th style="text-align:right">Amt</th>
                <th style="text-align:right">Cls</th>
              </tr>
            </thead>
        <tbody>
          ${rowsHtml}
          <tr class="t-total-row">
            <td><strong>TOTAL</strong></td>
            <td class="t-num"><strong>${totalQty}</strong></td>
            <td></td>
            <td class="t-num"><strong>${fmt(totalVal)}</strong></td>
            <td></td>
          </tr>
        </tbody>
      </table>
    </div>
  `;

    container.html(slipHtml);
  }

  /* ─── CORE PRINT FUNCTION ─── */
  function printBrands(brands) {
    if (!brands.length) return;
    renderSingleBrandForPrint(brands[0]);

    setTimeout(function () {
      window.print();
    }, 300);
  }

  /* ─── RESET ─── */
  $('#btnReset').on('click', function () {
    brandData = {};
    brandOrder = [];
    storeInfo = {};
    $('#fileInput').val('');
    $('#appScreen').addClass('d-none');
    $('#uploadScreen').removeClass('d-none');
    $('#printContainer').empty();
  });

  /* ─── UTILS ─── */
  function showError(msg) {
    $('#uploadError').removeClass('d-none').text(msg);
  }

  function escAttr(str) {
    return String(str).replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

});
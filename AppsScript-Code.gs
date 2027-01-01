/**
 * Backend Google Apps Script untuk "Kalkulator HPP dan Penjualan ES Kristal"
 * -------------------------------------------------------------------------
 * CARA PAKAI:
 * 1. Buat Google Spreadsheet baru (kosong).
 * 2. Buka menu Extensions > Apps Script, hapus isi Code.gs lalu tempel kode ini.
 * 3. Klik Deploy > New deployment > pilih "Web app":
 *      - Execute as          : Me
 *      - Who has access      : Anyone
 * 4. Salin URL Web App (/exec), lalu tempel ke file HTML pada baris:
 *      const APPS_SCRIPT_URL = '';
 * 5. Simpan HTML, upload/hosting web tersebut, lalu buka di desktop & mobile.
 *
 * Data disimpan utuh (format JSON yang sama dengan file backup .json aplikasi)
 * secara terpotong di sheet "DATA" agar aman melebihi batas 50.000 karakter/sel.
 * Sheet Ringkasan, Customers, Orders, Sales, Log dibuat otomatis sebagai laporan
 * yang bisa langsung dilihat/ diedit di Spreadsheet.
 */

// Opsional: isi jika script ini dipasang terpisah (standalone) dari spreadsheet
const SPREADSHEET_ID = '';

const CHUNK_SIZE = 15000; // karakter per sel (batas Google Sheets = 50.000)
const MAX_REPORT_ROWS = 20000;

function getSpreadsheet_(){
  return SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

function getSheet_(name){
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(name);
  if(!sh) sh = ss.insertSheet(name);
  return sh;
}

function setupSheets_(){
  const data = getSheet_('DATA');
  if(data.getRange('A1').getValue() !== 'CHUNK'){
    data.getRange('A1:D1').setValues([['CHUNK', 'JSON_PART', 'REV', 'UPDATED_AT']]);
  }
  const heads = {
    Ringkasan: [['Product','Modal Bahan+Operasional','Porsi (kg)','HPP / kg','Harga Jual','Profit / kg','Margin (%)','Total Investasi','Depresiasi / tahun','Depresiasi / kg']],
    Customers: [['ID','Nama','HP','Alamat','Maps Link']],
    Orders: [['ID Pesanan','Tanggal','Customer ID','Customer','Menu','Pack (kg)','Qty','Harga','Total','Status','Catatan']],
    Sales: [['ID Penjualan','Tanggal','Verified','Menu','Pack (kg)','Customer ID','Customer','Qty','Harga','Total']],
    Log: [['Waktu','Rev','Menu','Customer','Penjualan','Pesanan','Ukuran JSON']]
  };
  Object.keys(heads).forEach(name=>{
    const sh = getSheet_(name);
    if(sh.getLastRow() === 0) sh.getRange(1, 1, 1, heads[name][0].length).setValues(heads[name]);
  });
}

function readData_(){
  const sh = getSheet_('DATA');
  const last = sh.getLastRow();
  if(last < 2) return null;
  const parts = sh.getRange(2, 2, last - 1, 1).getValues()
    .map(row => String(row[0] || ''))
    .join('');
  if(!parts) return null;
  try{
    const obj = JSON.parse(parts);
    return Array.isArray(obj.products) ? obj : null;
  }catch(e){
    return null;
  }
}

function writeData_(payload){
  const json = JSON.stringify(payload);
  const sh = getSheet_('DATA');
  const last = sh.getLastRow();
  if(last >= 2) sh.getRange(2, 1, last - 1, 4).clearContent();
  const rows = [];
  for(let i = 0; i < json.length; i += CHUNK_SIZE){
    rows.push([
      'P' + Math.floor(i / CHUNK_SIZE),
      json.slice(i, i + CHUNK_SIZE),
      i === 0 ? payload.rev : '',
      i === 0 ? payload.updatedAtISO : ''
    ]);
  }
  if(rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows);
  return json.length;
}

/* ---------- Laporan yang bisa dibaca langsung di Spreadsheet ---------- */
function num_(v){
  if(typeof v === 'number') return isFinite(v) ? v : 0;
  if(v === null || v === undefined || v === '') return 0;
  const n = parseFloat(String(v).replace(/[^\d.\-]/g, ''));
  return isFinite(n) ? n : 0;
}
function numBlank_(v){ return (v === null || v === undefined || v === '') ? '' : num_(v); }
function itemTotal_(it){ return num_(it.qty) * num_(it.harga); }
function depresiasiPerTahun_(it){
  const umur = num_(it.umur);
  return umur > 0 ? itemTotal_(it) / umur : 0;
}

function writeReport_(name, rows){
  const sh = getSheet_(name);
  sh.clearContents();
  if(!rows.length) return;
  const limited = rows.slice(0, MAX_REPORT_ROWS);
  const cols = Math.max.apply(null, limited.map(r => r.length));
  sh.getRange(1, 1, limited.length, cols).setValues(limited.map(r => {
    while(r.length < cols) r.push('');
    return r;
  }));
}

function writeReports_(d){
  const products = Array.isArray(d.products) ? d.products : [];
  const customers = Array.isArray(d.customers) ? d.customers : [];
  const orders = Array.isArray(d.orders) ? d.orders : [];
  const sales = Array.isArray(d.sales) ? d.sales : [];

  // Ringkasan HPP
  const rk = [['Product','Modal Bahan+Operasional','Porsi (kg)','HPP / kg','Harga Jual','Profit / kg','Margin (%)','Total Investasi','Depresiasi / tahun','Depresiasi / kg']];
  products.forEach(p=>{
    const bahan = (p.bahan || []).reduce((a,x)=>a + itemTotal_(x), 0);
    const ops = (p.operasional || []).reduce((a,x)=>a + itemTotal_(x), 0);
    const inv = (p.investasi || []).reduce((a,x)=>a + itemTotal_(x), 0);
    const dep = (p.investasi || []).reduce((a,x)=>a + depresiasiPerTahun_(x), 0);
    const modal = bahan + ops;
    const porsi = Math.max(1, num_(p.porsi));
    const hpp = modal / porsi + (dep / 365) / porsi;
    const jual = num_(p.hargaJual);
    rk.push([
      p.nama || 'Tanpa nama', modal, porsi, Math.round(hpp), jual, Math.round(jual - hpp),
      jual > 0 ? Math.round((jual - hpp) / jual * 100) : 0,
      inv, Math.round(dep), Math.round((dep / 365) / porsi)
    ]);
  });
  writeReport_('Ringkasan', rk);

  // Customers + harga per product
  const head = ['ID','Nama','HP','Alamat','Maps Link'];
  products.forEach(p=>{
    const nm = p.nama || 'Product';
    head.push(nm + ' 5kg', nm + ' 10kg');
  });
  const cs = [head];
  customers.forEach(c=>{
    const row = [c.id || '', c.nama || '', c.hp || '', c.alamat || '', c.mapsLink || ''];
    products.forEach(p=>{
      const pr = (c.prices && c.prices[p.nama]) || {};
      row.push(numBlank_(pr.harga5kg), numBlank_(pr.harga10kg));
    });
    cs.push(row);
  });
  writeReport_('Customers', cs);

  // Orders
  const os = [['ID Pesanan','Tanggal','Customer ID','Customer','Menu','Pack (kg)','Qty','Harga','Total','Status','Catatan']];
  orders.forEach(o=>{
    const qty = num_(o.qty), harga = num_(o.harga);
    os.push([o.id || '', o.tanggal || '', o.customerId || '', o.customerNama || '', o.menuNama || '',
      numBlank_(o.pack), qty, harga, o.total !== undefined ? num_(o.total) : qty * harga,
      o.status || '', o.catatan || '']);
  });
  writeReport_('Orders', os);

  // Sales
  const sl = [['ID Penjualan','Tanggal','Verified','Menu','Pack (kg)','Customer ID','Customer','Qty','Harga','Total']];
  sales.forEach(s=>{
    const qty = num_(s.qty), harga = num_(s.harga);
    sl.push([s.id || '', s.tanggal || '', s.verifiedAt || '', s.menuNama || '', numBlank_(s.pack),
      s.customerId || '', s.customerNama || '', qty, harga,
      s.total !== undefined ? num_(s.total) : qty * harga]);
  });
  writeReport_('Sales', sl);
}

function respond_(obj, callback){
  const text = JSON.stringify(obj);
  if(callback && /^[A-Za-z0-9_$.]+$/.test(callback)){
    return ContentService.createTextOutput(callback + '(' + text + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(text)
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e){
  try{
    setupSheets_();
    const p = (e && e.parameter) || {};
    const stored = readData_();
    if(p.action === 'load'){
      return respond_({
        ok: true,
        rev: stored ? Number(stored.rev || 0) : 0,
        updatedAt: stored ? Number(stored.updatedAt || 0) : 0,
        updatedAtISO: stored ? (stored.updatedAtISO || '') : '',
        data: stored
      }, p.callback);
    }
    return respond_({
      ok: true,
      service: 'HPP Es Kristal — Spreadsheet Sync',
      url: ScriptApp.getService().getUrl(),
      hasData: !!stored,
      rev: stored ? Number(stored.rev || 0) : 0,
      updatedAtISO: stored ? (stored.updatedAtISO || '') : ''
    }, p.callback);
  }catch(err){
    return respond_({ ok:false, error:String(err && err.message || err) }, (e && e.parameter && e.parameter.callback) || '');
  }
}

function doPost(e){
  try{
    setupSheets_();
    const p = (e && e.parameter) || {};
    let body = {};
    try{
      body = JSON.parse(e.postData && e.postData.contents ? e.postData.contents : '{}');
    }catch(err){
      return respond_({ ok:false, error:'Body bukan JSON valid' }, p.callback);
    }
    const action = body.action || p.action || 'save';
    if(action !== 'save') return respond_({ ok:false, error:'Action tidak dikenal: ' + action }, p.callback);

    const d = body.data;
    if(!d || !Array.isArray(d.products)){
      return respond_({ ok:false, error:'Format data tidak valid (products wajib array)' }, p.callback);
    }

    const stored = readData_();
    const curRev = stored ? Number(stored.rev || 0) : 0;
    const baseRev = Number(body.baseRev || 0);
    if(!body.force && curRev > 0 && baseRev < curRev){
      // Perangkat lain lebih baru -> minta web mengambil data server
      return respond_({
        ok:false,
        conflict:true,
        rev:curRev,
        updatedAt:Number(stored.updatedAt || 0),
        updatedAtISO:stored.updatedAtISO || '',
        data:stored
      }, p.callback);
    }

    const newRev = curRev + 1;
    const now = Date.now();
    d.rev = newRev;
    d.updatedAt = now;
    d.updatedAtISO = new Date(now).toISOString();
    const size = writeData_(d);
    writeReports_(d);

    const log = getSheet_('Log');
    log.appendRow([new Date(), newRev, (d.products || []).length, (d.customers || []).length,
      (d.sales || []).length, (d.orders || []).length, size]);

    return respond_({
      ok:true, rev:newRev, updatedAt:now, updatedAtISO:d.updatedAtISO
    }, p.callback);
  }catch(err){
    return respond_({ ok:false, error:String(err && err.message || err) }, (e && e.parameter && e.parameter.callback) || '');
  }
}

function onOpen(){
  SpreadsheetApp.getUi()
    .createMenu('HPP Online')
    .addItem('Salin URL Web App', 'showWebAppUrl_')
    .addItem('Tulis Ulang Laporan', 'rebuildReports_')
    .addToUi();
}

function showWebAppUrl_(){
  SpreadsheetApp.getUi().alert('URL Web App untuk ditempel di file HTML:\n\n' + ScriptApp.getService().getUrl());
}

function rebuildReports_(){
  const d = readData_();
  if(!d){ SpreadsheetApp.getUi().alert('Belum ada data tersimpan di sheet DATA.'); return; }
  writeReports_(d);
  SpreadsheetApp.getUi().alert('Laporan berhasil ditulis ulang.');
}

const express = require('express');
const { createClient } = require('@libsql/client');
const ExcelJS = require('exceljs');

const app = express();
app.use(express.json({ limit: '5mb' }));
app.use(express.urlencoded({ extended: true }));

const MAX_CAPACITY = 120;

const HTML_PAGE = `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Sistem Tracking Palet Baterai - Scrap Room</title>
  <script src="https://cdn.jsdelivr.net/npm/jsbarcode@3.11.6/dist/JsBarcode.all.min.js"></script>
  <style>
    body { font-family: 'Segoe UI', Arial, sans-serif; background: #f4f6f9; margin: 0; padding: 20px; color: #333; }
    .container { max-width: 1150px; margin: auto; }
    h1 { text-align: center; color: #1e293b; margin-bottom: 20px; }
    .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-bottom: 20px; }
    @media (max-width: 850px) { .grid { grid-template-columns: 1fr; } }
    .card { background: #fff; padding: 20px; border-radius: 10px; box-shadow: 0 2px 6px rgba(0,0,0,0.08); }
    .card h2 { margin-top: 0; font-size: 18px; border-bottom: 2px solid #e2e8f0; padding-bottom: 8px; }
    input, textarea, button { padding: 10px; font-size: 15px; border-radius: 6px; border: 1px solid #cbd5e1; box-sizing: border-box; }
    textarea { width: 100%; height: 95px; font-family: monospace; margin-bottom: 8px; }
    button { background: #2563eb; color: white; border: none; cursor: pointer; font-weight: bold; }
    button:hover { background: #1d4ed8; }
    .btn-green { background: #16a34a; }
    .btn-green:hover { background: #15803d; }
    .btn-orange { background: #ea580c; }
    .btn-orange:hover { background: #c2410c; }
    .btn-red { background: #dc2626; }
    .btn-red:hover { background: #b91c1c; }
    .btn-dark { background: #334155; }
    .btn-dark:hover { background: #1e293b; }
    .status-box { background: #eff6ff; border-left: 5px solid #2563eb; padding: 15px; border-radius: 6px; margin-bottom: 15px; }
    .counter { font-size: 32px; font-weight: bold; color: #2563eb; }
    .alert { padding: 12px; border-radius: 6px; margin-top: 10px; font-weight: bold; display: none; }
    .alert-success { background: #dcfce7; color: #166534; display: block; }
    .alert-error { background: #fee2e2; color: #991b1b; display: block; }
    table { width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 14px; }
    th, td { border: 1px solid #e2e8f0; padding: 8px 10px; text-align: left; }
    th { background: #f8fafc; }
    .badge { padding: 4px 8px; border-radius: 4px; font-size: 12px; font-weight: bold; color: white; display: inline-block; }
    .bg-active { background: #2563eb; }
    .bg-full { background: #16a34a; }
    .bg-shortage { background: #dc2626; }
    .bg-borrowed { background: #ea580c; }
    #printArea { text-align: center; padding: 15px; border: 1px dashed #94a3b8; margin-top: 10px; background: #fff; }
    @media print {
      body * { visibility: hidden; }
      #printArea, #printArea * { visibility: visible; }
      #printArea { position: absolute; left: 0; top: 0; width: 100%; border: none; }
    }
  </style>
</head>
<body>
<div class="container">
  <h1>Sistem Tracking Palet Baterai</h1>

  <div class="grid">
    <div>
      <!-- 1A. SCAN SATUAN -->
      <div class="card" style="margin-bottom:20px;">
        <h2>1A. Scan SFC Satuan & Barcode Palet</h2>
        <div class="status-box">
          <div>Pallet ID Aktif: <strong id="activePalletCode" style="font-size:20px;">Memuat...</strong></div>
          <div>Kapasitas Terisi: <span class="counter" id="batteryCount">0</span> / 120</div>
        </div>

        <div style="display:flex; gap:8px;">
          <input type="text" id="sfcInput" placeholder="Scan atau ketik nomor SFC..." style="flex:1;" autofocus>
          <button onclick="scanSFC()">Input SFC</button>
        </div>
        <div id="scanAlert" class="alert"></div>

        <div id="printArea">
          <div style="font-weight:bold; margin-bottom:5px;">LABEL BARCODE PALET</div>
          <svg id="palletBarcode"></svg>
          <div id="printCountInfo" style="font-size:13px; margin-top:4px;">Jumlah: 0 / 120 Unit</div>
        </div>
        <div style="margin-top:10px; display:flex; justify-content:space-between; gap:8px;">
          <button class="btn-orange" onclick="createNewPalletManual()" style="font-size:13px;">+ Tutup & Buat Palet Baru</button>
          <button class="btn-dark" onclick="window.print()">Cetak Barcode Palet</button>
        </div>
      </div>

      <!-- 1B. INPUT MASSAL -->
      <div class="card">
        <h2>1B. Input Massal dari Notepad (120 SFC Sekaligus)</h2>
        <div style="margin-bottom:8px; font-size:13px; color:#475569;">
          Pilih file <strong>.txt</strong> dari Notepad atau tempel (Paste) daftar SFC di bawah (1 baris = 1 SFC):
        </div>
        <input type="file" id="txtFileInput" accept=".txt" onchange="loadTxtFile(event)" style="width:100%; margin-bottom:8px; padding:6px;">
        <textarea id="bulkSfcInput" placeholder="Contoh:
SFC261126000101
SFC261126000102
SFC261126000103"></textarea>
        <button class="btn-green" onclick="scanBulkSFC()">Proses Semua SFC ke Sistem</button>
        <div id="bulkAlert" class="alert"></div>
      </div>
    </div>

    <div>
      <!-- 2. PEMINJAMAN -->
      <div class="card" style="margin-bottom:20px;">
        <h2>2. Peminjaman / Keluar ke Divisi Lain</h2>
        <div style="display:flex; gap:8px; margin-bottom:8px;">
          <input type="text" id="borrowSfc" placeholder="Scan SFC yang dipinjam..." style="width:50%;">
          <input type="text" id="borrowDivision" placeholder="Nama Divisi (misal: QC / R&D)" style="width:50%;">
        </div>
        <button class="btn-orange" onclick="borrowBattery()">Catat Peminjaman</button>
        <div id="borrowAlert" class="alert"></div>
      </div>

      <!-- 3. SCAN 1 BARCODE PALET -->
      <div class="card">
        <h2>3. Scan 1 Barcode Palet (Otomatis Download Excel & Lihat Isi)</h2>
        <div style="margin-bottom:8px; font-size:13px; color:#475569;">
          Saat barcode palet di-scan, detail isi langsung tampil dan file Excel otomatis terunduh.
        </div>
        <div style="display:flex; gap:8px;">
          <input type="text" id="searchPalletInput" placeholder="Scan Barcode Palet (misal: PLT-0001)" style="flex:1;">
          <button onclick="searchPallet(true)">Scan & Download</button>
        </div>
        <div style="margin-top:8px;">
          <label style="font-size:13px; cursor:pointer;">
            <input type="checkbox" id="autoDownloadCheck" checked style="width:auto;"> Otomatis download Excel (.xlsx) saat barcode palet di-scan
          </label>
        </div>
        <div id="palletDetailResult" style="margin-top:12px; max-height:420px; overflow-y:auto;"></div>
      </div>
    </div>
  </div>

  <!-- 4. MONITORING -->
  <div class="card">
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
      <h2 style="border:none; margin:0;">4. Monitoring Status Semua Palet</h2>
      <a href="/api/export"><button class="btn-green">Ekspor Semua Palet ke Excel (.xlsx)</button></a>
    </div>
    <div style="overflow-x:auto;">
      <table>
        <thead>
          <tr>
            <th>Pallet ID</th>
            <th>Jumlah Baterai Aktif</th>
            <th>Status Palet</th>
            <th>Waktu Dibuat</th>
            <th>Aksi</th>
          </tr>
        </thead>
        <tbody id="palletTableBody"></tbody>
      </table>
    </div>
  </div>
</div>

<script>
  function renderBarcode(code) {
    const svg = document.getElementById('palletBarcode');
    if (!svg || !code || code === '-') return;
    if (typeof JsBarcode !== 'undefined') {
      JsBarcode('#palletBarcode', code, {
        format: 'CODE128',
        width: 2,
        height: 60,
        displayValue: true,
        fontSize: 16,
        margin: 8
      });
    } else {
      svg.innerHTML = \`<text x="50%" y="30" text-anchor="middle" font-family="monospace" font-size="18">\${code}</text>\`;
    }
  }

  async function loadStatus() {
    try {
      const res = await fetch('/api/status');
      const data = await res.json();

      if (!data.success) {
        document.getElementById('activePalletCode').textContent = 'Error DB';
        showAlert('scanAlert', 'Gagal memuat database: ' + (data.message || 'Cek Environment Variables Turso di Vercel'), false);
        return;
      }

      const code = data.activePallet.pallet_code;
      document.getElementById('activePalletCode').textContent = code;
      document.getElementById('batteryCount').textContent = data.count;
      document.getElementById('printCountInfo').textContent = \`Jumlah: \${data.count} / 120 Unit\`;

      renderBarcode(code);

      const tbody = document.getElementById('palletTableBody');
      tbody.innerHTML = '';

      data.allPallets.forEach((p) => {
        let badgeClass = 'bg-active';
        if (p.status === 'FULL') badgeClass = 'bg-full';
        if (p.status === 'SHORTAGE') badgeClass = 'bg-shortage';

        const tr = document.createElement('tr');
        tr.innerHTML = \`
          <td><strong>\${p.pallet_code}</strong> \${p.pallet_code === code ? '<span style="font-size:11px;color:#2563eb;">(Aktif)</span>' : ''}</td>
          <td>\${p.count} / 120</td>
          <td><span class="badge \${badgeClass}">\${p.status}</span></td>
          <td>\${p.created_at}</td>
          <td>
            <button class="btn-dark" style="padding:5px 10px; font-size:12px; margin-right:5px;" onclick="quickView('\${p.pallet_code}')">Lihat & Ubah Isi</button>
            <a href="/api/export-pallet/\${encodeURIComponent(p.pallet_code)}"><button class="btn-green" style="padding:5px 10px; font-size:12px;">Excel</button></a>
          </td>
        \`;
        tbody.appendChild(tr);
      });
    } catch (err) {
      document.getElementById('activePalletCode').textContent = 'Offline';
      showAlert('scanAlert', 'Tidak dapat terhubung ke server API: ' + err.message, false);
    }
  }

  function showAlert(id, msg, isSuccess) {
    const el = document.getElementById(id);
    el.textContent = msg;
    el.className = isSuccess ? 'alert alert-success' : 'alert alert-error';
  }

  async function scanSFC() {
    const input = document.getElementById('sfcInput');
    const sfc = input.value.trim();
    if (!sfc) {
      showAlert('scanAlert', 'Nomor SFC tidak boleh kosong!', false);
      return;
    }

    try {
      const res = await fetch('/api/scan', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ sfc })
      });
      const data = await res.json();
      showAlert('scanAlert', data.message, data.success);
      if (data.success) {
        input.value = '';
        await loadStatus();
      }
      input.focus();
    } catch (err) {
      showAlert('scanAlert', 'Gagal mengirim data: ' + err.message, false);
    }
  }

  async function createNewPalletManual() {
    if (!confirm('Tutup palet aktif saat ini dan buat palet baru?')) return;
    try {
      const res = await fetch('/api/new-pallet', { method: 'POST' });
      const data = await res.json();
      showAlert('scanAlert', data.message, data.success);
      if (data.success) await loadStatus();
    } catch (err) {
      showAlert('scanAlert', 'Error: ' + err.message, false);
    }
  }

  function loadTxtFile(event) {
    const file = event.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = function(e) {
      document.getElementById('bulkSfcInput').value = e.target.result;
    };
    reader.readAsText(file);
  }

  async function scanBulkSFC() {
    const raw = document.getElementById('bulkSfcInput').value;
    const sfcs = raw.split(/\\r?\\n/).map(s => s.trim()).filter(Boolean);
    if (sfcs.length === 0) {
      showAlert('bulkAlert', 'Daftar SFC masih kosong!', false);
      return;
    }

    showAlert('bulkAlert', 'Sedang memproses ' + sfcs.length + ' SFC ke database...', true);
    try {
      const res = await fetch('/api/scan-bulk', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ sfcs })
      });
      const data = await res.json();
      showAlert('bulkAlert', data.message, data.success);
      if (data.success) {
        document.getElementById('bulkSfcInput').value = '';
        document.getElementById('txtFileInput').value = '';
        await loadStatus();
      }
    } catch (err) {
      showAlert('bulkAlert', 'Gagal input massal: ' + err.message, false);
    }
  }

  async function borrowBattery() {
    const sfcInput = document.getElementById('borrowSfc');
    const divInput = document.getElementById('borrowDivision');
    const sfc = sfcInput.value.trim();
    const division = divInput.value.trim();

    if (!sfc || !division) {
      showAlert('borrowAlert', 'Nomor SFC dan Nama Divisi wajib diisi!', false);
      return;
    }

    try {
      const res = await fetch('/api/borrow', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ sfc, division })
      });
      const data = await res.json();
      showAlert('borrowAlert', data.message, data.success);
      if (data.success) {
        sfcInput.value = '';
        await loadStatus();
      }
      sfcInput.focus();
    } catch (err) {
      showAlert('borrowAlert', 'Gagal mencatat peminjaman: ' + err.message, false);
    }
  }

  async function returnBattery(palletCode, sfc) {
    try {
      const res = await fetch('/api/return', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ sfc })
      });
      const data = await res.json();
      if (data.success) {
        await loadStatus();
        await searchPallet(false, palletCode);
      } else {
        alert(data.message);
      }
    } catch (err) {
      alert('Error: ' + err.message);
    }
  }

  async function removeBattery(palletCode, sfc) {
    if (!confirm(\`Hapus SFC \${sfc} dari \${palletCode}?\`)) return;
    try {
      const res = await fetch('/api/battery/' + encodeURIComponent(sfc), { method: 'DELETE' });
      const data = await res.json();
      if (data.success) {
        await loadStatus();
        await searchPallet(false, palletCode);
      } else {
        alert(data.message);
      }
    } catch (err) {
      alert('Error: ' + err.message);
    }
  }

  function quickView(palletCode) {
    document.getElementById('searchPalletInput').value = palletCode;
    searchPallet(false, palletCode);
    document.getElementById('searchPalletInput').scrollIntoView({ behavior: 'smooth' });
  }

  async function searchPallet(triggerDownload, overrideCode = null) {
    const code = (overrideCode || document.getElementById('searchPalletInput').value).trim().toUpperCase();
    const resultDiv = document.getElementById('palletDetailResult');
    if (!code) {
      resultDiv.innerHTML = '<div class="alert alert-error">Masukkan atau scan kode palet terlebih dahulu.</div>';
      return;
    }

    try {
      const res = await fetch('/api/pallet/' + encodeURIComponent(code));
      const data = await res.json();

      if (!data.success) {
        resultDiv.innerHTML = \`<div class="alert alert-error">\${data.message}</div>\`;
        return;
      }

      const p = data.pallet;
      let rowsHtml = '';
      if (data.items.length === 0) {
        rowsHtml = '<tr><td colspan="5" style="text-align:center;">Belum ada baterai di palet ini.</td></tr>';
      } else {
        data.items.forEach((item, idx) => {
          const isBorrowed = item.status === 'BORROWED';
          rowsHtml += \`
            <tr>
              <td>\${idx + 1}</td>
              <td><code>\${item.sfc}</code></td>
              <td><span class="badge \${isBorrowed ? 'bg-borrowed' : 'bg-full'}">\${item.status}</span></td>
              <td>\${item.division}</td>
              <td>
                \${isBorrowed ? \`<button class="btn-green" style="padding:3px 7px; font-size:11px;" onclick="returnBattery('\${p.pallet_code}', '\${item.sfc}')">Kembalikan</button>\` : ''}
                <button class="btn-red" style="padding:3px 7px; font-size:11px;" onclick="removeBattery('\${p.pallet_code}', '\${item.sfc}')">Hapus</button>
              </td>
            </tr>
          \`;
        });
      }

      resultDiv.innerHTML = \`
        <div style="background:#f8fafc; padding:10px; border-radius:6px; border:1px solid #cbd5e1; margin-bottom:8px;">
          <strong>\${p.pallet_code}</strong> | Terisi: <strong>\${data.activeCount}/120</strong> | Status: <strong>\${p.status}</strong>
          <a href="/api/export-pallet/\${encodeURIComponent(p.pallet_code)}"><button class="btn-green" style="float:right; padding:4px 8px; font-size:12px;">Download Excel</button></a>
        </div>
        <table>
          <thead>
            <tr>
              <th>No</th>
              <th>Nomor SFC</th>
              <th>Status</th>
              <th>Divisi</th>
              <th>Aksi</th>
            </tr>
          </thead>
          <tbody>\${rowsHtml}</tbody>
        </table>
      \`;

      const autoCheck = document.getElementById('autoDownloadCheck').checked;
      if (triggerDownload && autoCheck) {
        window.location.href = '/api/export-pallet/' + encodeURIComponent(p.pallet_code);
      }
    } catch (err) {
      resultDiv.innerHTML = \`<div class="alert alert-error">Gagal mengambil data palet: \${err.message}</div>\`;
    }
  }

  document.getElementById('sfcInput').addEventListener('keypress', e => {
    if (e.key === 'Enter') { e.preventDefault(); scanSFC(); }
  });
  document.getElementById('searchPalletInput').addEventListener('keypress', e => {
    if (e.key === 'Enter') { e.preventDefault(); searchPallet(true); }
  });
  document.getElementById('borrowSfc').addEventListener('keypress', e => {
    if (e.key === 'Enter') { e.preventDefault(); document.getElementById('borrowDivision').focus(); }
  });
  document.getElementById('borrowDivision').addEventListener('keypress', e => {
    if (e.key === 'Enter') { e.preventDefault(); borrowBattery(); }
  });

  window.addEventListener('DOMContentLoaded', loadStatus);
</script>
</body>
</html>
`;

function getDb() {
  const url = process.env.TURSO_DATABASE_URL;
  const authToken = process.env.TURSO_AUTH_TOKEN;

  if (!url) {
    throw new Error('TURSO_DATABASE_URL belum diatur di Environment Variables Vercel!');
  }

  return createClient({
    url,
    authToken,
  });
}

let dbInitialized = false;

async function ensureColumns(db, tableName, columnsDef) {
  const info = await db.execute(`PRAGMA table_info(${tableName})`);
  const existingCols = new Set(info.rows.map((r) => String(r.name)));
  for (const [colName, colType] of columnsDef) {
    if (!existingCols.has(colName)) {
      await db.execute(`ALTER TABLE ${tableName} ADD COLUMN ${colName} ${colType}`);
    }
  }
}

async function initDb() {
  if (dbInitialized) return;
  const db = getDb();

  await db.execute(`
    CREATE TABLE IF NOT EXISTS pallets (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      pallet_code TEXT UNIQUE NOT NULL,
      status TEXT NOT NULL DEFAULT 'ACTIVE',
      created_at TEXT NOT NULL
    )
  `);

  await db.execute(`
    CREATE TABLE IF NOT EXISTS batteries (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      sfc TEXT UNIQUE NOT NULL,
      pallet_code TEXT NOT NULL,
      status TEXT NOT NULL DEFAULT 'IN_PALLET',
      division TEXT DEFAULT '-',
      scanned_at TEXT NOT NULL,
      updated_at TEXT DEFAULT '-'
    )
  `);

  // Migrasi otomatis jika tabel lama di Turso memiliki skema berbeda (misal belum ada kolom pallet_code)
  await ensureColumns(db, 'pallets', [
    ['pallet_code', 'TEXT'],
    ['status', "TEXT DEFAULT 'ACTIVE'"],
    ['created_at', 'TEXT']
  ]);

  await ensureColumns(db, 'batteries', [
    ['sfc', 'TEXT'],
    ['pallet_code', 'TEXT'],
    ['status', "TEXT DEFAULT 'IN_PALLET'"],
    ['division', "TEXT DEFAULT '-'"],
    ['scanned_at', 'TEXT'],
    ['updated_at', "TEXT DEFAULT '-'"]
  ]);

  // Jika tabel pallets lama memakai nama kolom 'code' atau 'pallet_id', salin ke pallet_code
  const palInfo = await db.execute(`PRAGMA table_info(pallets)`);
  const palCols = palInfo.rows.map((r) => String(r.name));
  if (palCols.includes('code')) {
    await db.execute(`UPDATE pallets SET pallet_code = code WHERE pallet_code IS NULL OR pallet_code = ''`);
  } else if (palCols.includes('pallet_id')) {
    await db.execute(`UPDATE pallets SET pallet_code = pallet_id WHERE pallet_code IS NULL OR pallet_code = ''`);
  }

  const batInfo = await db.execute(`PRAGMA table_info(batteries)`);
  const batCols = batInfo.rows.map((r) => String(r.name));
  if (batCols.includes('pallet_id') && batCols.includes('pallet_code')) {
    await db.execute(`
      UPDATE batteries
      SET pallet_code = (SELECT p.pallet_code FROM pallets p WHERE p.id = batteries.pallet_id)
      WHERE (pallet_code IS NULL OR pallet_code = '') AND pallet_id IS NOT NULL
    `);
  }

  const existing = await db.execute(`SELECT * FROM pallets WHERE pallet_code IS NOT NULL AND pallet_code != '' ORDER BY id DESC LIMIT 1`);
  if (existing.rows.length === 0) {
    const now = getNowString();
    await db.execute({
      sql: `INSERT INTO pallets (pallet_code, status, created_at) VALUES (?, 'ACTIVE', ?)`,
      args: ['PLT-0001', now],
    });
  }

  dbInitialized = true;
}

function getNowString() {
  const d = new Date(new Date().toLocaleString('en-US', { timeZone: 'Asia/Jakarta' }));
  const pad = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

function formatPalletCode(num) {
  return 'PLT-' + String(num).padStart(4, '0');
}

async function getOrCreateActivePallet(db) {
  const activeRes = await db.execute(`SELECT * FROM pallets WHERE status = 'ACTIVE' AND pallet_code IS NOT NULL AND pallet_code != '' ORDER BY id DESC LIMIT 1`);
  if (activeRes.rows.length > 0) {
    return activeRes.rows[0];
  }

  const lastRes = await db.execute(`SELECT * FROM pallets WHERE pallet_code IS NOT NULL AND pallet_code != '' ORDER BY id DESC LIMIT 1`);
  let nextNum = 1;
  if (lastRes.rows.length > 0) {
    const match = String(lastRes.rows[0].pallet_code).match(/(\d+)$/);
    if (match) nextNum = parseInt(match[1], 10) + 1;
  }

  const newCode = formatPalletCode(nextNum);
  const now = getNowString();
  await db.execute({
    sql: `INSERT INTO pallets (pallet_code, status, created_at) VALUES (?, 'ACTIVE', ?)`,
    args: [newCode, now],
  });

  const created = await db.execute({
    sql: `SELECT * FROM pallets WHERE pallet_code = ?`,
    args: [newCode],
  });
  return created.rows[0];
}

async function syncPalletStatus(db, palletCode) {
  const countRes = await db.execute({
    sql: `SELECT COUNT(*) as cnt FROM batteries WHERE pallet_code = ? AND status = 'IN_PALLET'`,
    args: [palletCode],
  });
  const totalRes = await db.execute({
    sql: `SELECT COUNT(*) as total FROM batteries WHERE pallet_code = ?`,
    args: [palletCode],
  });
  const borrowedRes = await db.execute({
    sql: `SELECT COUNT(*) as bcnt FROM batteries WHERE pallet_code = ? AND status = 'BORROWED'`,
    args: [palletCode],
  });

  const palletRes = await db.execute({
    sql: `SELECT * FROM pallets WHERE pallet_code = ?`,
    args: [palletCode],
  });
  if (palletRes.rows.length === 0) return;

  const activeCount = Number(countRes.rows[0].cnt || 0);
  const totalCount = Number(totalRes.rows[0].total || 0);
  const borrowedCount = Number(borrowedRes.rows[0].bcnt || 0);
  const currentStatus = palletRes.rows[0].status;

  let newStatus = currentStatus;
  if (activeCount >= MAX_CAPACITY) {
    newStatus = 'FULL';
  } else if (borrowedCount > 0 && (currentStatus === 'FULL' || currentStatus === 'SHORTAGE' || totalCount >= MAX_CAPACITY)) {
    newStatus = 'SHORTAGE';
  } else if (currentStatus !== 'ACTIVE' && activeCount < MAX_CAPACITY && borrowedCount === 0) {
    newStatus = 'FULL';
  }

  if (newStatus !== currentStatus) {
    await db.execute({
      sql: `UPDATE pallets SET status = ? WHERE pallet_code = ?`,
      args: [newStatus, palletCode],
    });
  }

  if (activeCount >= MAX_CAPACITY) {
    await getOrCreateActivePallet(db);
  }
}

app.use('/api', async (req, res, next) => {
  try {
    await initDb();
    next();
  } catch (err) {
    console.error('DB Init Error:', err);
    res.status(500).json({ success: false, message: err.message });
  }
});

app.get('/api/status', async (req, res) => {
  try {
    const db = getDb();
    const activePallet = await getOrCreateActivePallet(db);

    const activeCountRes = await db.execute({
      sql: `SELECT COUNT(*) as cnt FROM batteries WHERE pallet_code = ? AND status = 'IN_PALLET'`,
      args: [activePallet.pallet_code],
    });
    const count = Number(activeCountRes.rows[0].cnt || 0);

    const allPalletsRes = await db.execute(`
      SELECT p.pallet_code, p.status, p.created_at,
             COALESCE(SUM(CASE WHEN b.status = 'IN_PALLET' THEN 1 ELSE 0 END), 0) as count
      FROM pallets p
      LEFT JOIN batteries b ON p.pallet_code = b.pallet_code
      WHERE p.pallet_code IS NOT NULL AND p.pallet_code != ''
      GROUP BY p.id, p.pallet_code, p.status, p.created_at
      ORDER BY p.id DESC
    `);

    res.json({
      success: true,
      activePallet,
      count,
      allPallets: allPalletsRes.rows.map((r) => ({
        pallet_code: r.pallet_code,
        status: r.status || 'ACTIVE',
        created_at: r.created_at || '-',
        count: Number(r.count || 0),
      })),
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.post('/api/scan', async (req, res) => {
  try {
    const sfc = String(req.body.sfc || '').trim().toUpperCase();
    if (!sfc) {
      return res.status(400).json({ success: false, message: 'Nomor SFC tidak boleh kosong!' });
    }

    const db = getDb();
    const dupRes = await db.execute({
      sql: `SELECT * FROM batteries WHERE sfc = ?`,
      args: [sfc],
    });
    if (dupRes.rows.length > 0) {
      const existing = dupRes.rows[0];
      return res.status(400).json({
        success: false,
        message: `SFC ${sfc} sudah terdaftar di ${existing.pallet_code} (${existing.status})!`,
      });
    }

    const activePallet = await getOrCreateActivePallet(db);
    const now = getNowString();

    await db.execute({
      sql: `INSERT INTO batteries (sfc, pallet_code, status, division, scanned_at, updated_at) VALUES (?, ?, 'IN_PALLET', '-', ?, '-')`,
      args: [sfc, activePallet.pallet_code, now],
    });

    await syncPalletStatus(db, activePallet.pallet_code);
    const nextActive = await getOrCreateActivePallet(db);

    const switched = nextActive.pallet_code !== activePallet.pallet_code;
    res.json({
      success: true,
      message: switched
        ? `SFC ${sfc} masuk ke ${activePallet.pallet_code} (PENUH 120/120). Otomatis pindah ke ${nextActive.pallet_code}!`
        : `Berhasil input SFC ${sfc} ke ${activePallet.pallet_code}.`,
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.post('/api/scan-bulk', async (req, res) => {
  try {
    const sfcs = Array.isArray(req.body.sfcs) ? req.body.sfcs : [];
    const cleaned = [...new Set(sfcs.map((s) => String(s).trim().toUpperCase()).filter(Boolean))];

    if (cleaned.length === 0) {
      return res.status(400).json({ success: false, message: 'Daftar SFC kosong!' });
    }

    const db = getDb();
    let added = 0;
    let duplicates = 0;

    for (const sfc of cleaned) {
      const dupRes = await db.execute({
        sql: `SELECT id FROM batteries WHERE sfc = ?`,
        args: [sfc],
      });
      if (dupRes.rows.length > 0) {
        duplicates++;
        continue;
      }

      const activePallet = await getOrCreateActivePallet(db);
      const now = getNowString();

      await db.execute({
        sql: `INSERT INTO batteries (sfc, pallet_code, status, division, scanned_at, updated_at) VALUES (?, ?, 'IN_PALLET', '-', ?, '-')`,
        args: [sfc, activePallet.pallet_code, now],
      });

      await syncPalletStatus(db, activePallet.pallet_code);
      added++;
    }

    res.json({
      success: true,
      message: `Selesai! ${added} SFC berhasil masuk, ${duplicates} duplikat dilewati.`,
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.post('/api/new-pallet', async (req, res) => {
  try {
    const db = getDb();
    const activePallet = await getOrCreateActivePallet(db);

    const countRes = await db.execute({
      sql: `SELECT COUNT(*) as cnt FROM batteries WHERE pallet_code = ? AND status = 'IN_PALLET'`,
      args: [activePallet.pallet_code],
    });
    const count = Number(countRes.rows[0].cnt || 0);
    if (count === 0) {
      return res.status(400).json({
        success: false,
        message: `Palet ${activePallet.pallet_code} masih kosong (0 unit).`,
      });
    }

    const borrowedRes = await db.execute({
      sql: `SELECT COUNT(*) as bcnt FROM batteries WHERE pallet_code = ? AND status = 'BORROWED'`,
      args: [activePallet.pallet_code],
    });
    const closedStatus = Number(borrowedRes.rows[0].bcnt || 0) > 0 ? 'SHORTAGE' : 'FULL';

    await db.execute({
      sql: `UPDATE pallets SET status = ? WHERE pallet_code = ?`,
      args: [closedStatus, activePallet.pallet_code],
    });

    const newPallet = await getOrCreateActivePallet(db);
    res.json({
      success: true,
      message: `Palet ${activePallet.pallet_code} ditutup (${closedStatus}). Palet aktif baru: ${newPallet.pallet_code}.`,
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.post('/api/borrow', async (req, res) => {
  try {
    const sfc = String(req.body.sfc || '').trim().toUpperCase();
    const division = String(req.body.division || '').trim();

    if (!sfc || !division) {
      return res.status(400).json({ success: false, message: 'Nomor SFC dan Nama Divisi wajib diisi!' });
    }

    const db = getDb();
    const batRes = await db.execute({
      sql: `SELECT * FROM batteries WHERE sfc = ?`,
      args: [sfc],
    });
    if (batRes.rows.length === 0) {
      return res.status(404).json({ success: false, message: `SFC ${sfc} tidak ditemukan!` });
    }

    const bat = batRes.rows[0];
    if (bat.status === 'BORROWED') {
      return res.status(400).json({ success: false, message: `SFC ${sfc} sedang dipinjam oleh ${bat.division}!` });
    }

    const now = getNowString();
    await db.execute({
      sql: `UPDATE batteries SET status = 'BORROWED', division = ?, updated_at = ? WHERE sfc = ?`,
      args: [division, now, sfc],
    });

    await syncPalletStatus(db, bat.pallet_code);

    res.json({
      success: true,
      message: `SFC ${sfc} (dari ${bat.pallet_code}) dicatat keluar ke divisi ${division}.`,
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.post('/api/return', async (req, res) => {
  try {
    const sfc = String(req.body.sfc || '').trim().toUpperCase();
    const db = getDb();

    const batRes = await db.execute({
      sql: `SELECT * FROM batteries WHERE sfc = ?`,
      args: [sfc],
    });
    if (batRes.rows.length === 0) {
      return res.status(404).json({ success: false, message: 'SFC tidak ditemukan.' });
    }

    const bat = batRes.rows[0];
    const now = getNowString();
    await db.execute({
      sql: `UPDATE batteries SET status = 'IN_PALLET', division = '-', updated_at = ? WHERE sfc = ?`,
      args: [now, sfc],
    });

    await syncPalletStatus(db, bat.pallet_code);
    res.json({ success: true, message: `SFC ${sfc} berhasil dikembalikan ke ${bat.pallet_code}.` });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.delete('/api/battery/:sfc', async (req, res) => {
  try {
    const sfc = String(req.params.sfc || '').trim().toUpperCase();
    const db = getDb();

    const batRes = await db.execute({
      sql: `SELECT * FROM batteries WHERE sfc = ?`,
      args: [sfc],
    });
    if (batRes.rows.length === 0) {
      return res.status(404).json({ success: false, message: 'SFC tidak ditemukan.' });
    }

    const palletCode = batRes.rows[0].pallet_code;
    await db.execute({
      sql: `DELETE FROM batteries WHERE sfc = ?`,
      args: [sfc],
    });

    await syncPalletStatus(db, palletCode);
    res.json({ success: true, message: `SFC ${sfc} dihapus dari ${palletCode}.` });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.get('/api/pallet/:code', async (req, res) => {
  try {
    const code = String(req.params.code || '').trim().toUpperCase();
    const db = getDb();

    const palRes = await db.execute({
      sql: `SELECT * FROM pallets WHERE pallet_code = ?`,
      args: [code],
    });
    if (palRes.rows.length === 0) {
      return res.status(404).json({ success: false, message: `Palet ${code} tidak ditemukan.` });
    }

    const itemsRes = await db.execute({
      sql: `SELECT * FROM batteries WHERE pallet_code = ? ORDER BY id ASC`,
      args: [code],
    });

    const activeCount = itemsRes.rows.filter((i) => i.status === 'IN_PALLET').length;

    res.json({
      success: true,
      pallet: palRes.rows[0],
      activeCount,
      items: itemsRes.rows,
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.get('/api/export-pallet/:code', async (req, res) => {
  try {
    const code = String(req.params.code || '').trim().toUpperCase();
    const db = getDb();

    const palRes = await db.execute({
      sql: `SELECT * FROM pallets WHERE pallet_code = ?`,
      args: [code],
    });
    if (palRes.rows.length === 0) {
      return res.status(404).send('Palet tidak ditemukan');
    }

    const itemsRes = await db.execute({
      sql: `SELECT * FROM batteries WHERE pallet_code = ? ORDER BY id ASC`,
      args: [code],
    });

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet(code);

    sheet.columns = [
      { header: 'No', key: 'no', width: 6 },
      { header: 'Pallet ID', key: 'pallet_code', width: 15 },
      { header: 'Nomor SFC', key: 'sfc', width: 25 },
      { header: 'Status', key: 'status', width: 15 },
      { header: 'Divisi Peminjam', key: 'division', width: 20 },
      { header: 'Waktu Scan Masuk', key: 'scanned_at', width: 22 },
      { header: 'Update Terakhir', key: 'updated_at', width: 22 },
    ];

    sheet.getRow(1).font = { bold: true };

    if (itemsRes.rows.length === 0) {
      sheet.addRow({
        no: 1,
        pallet_code: code,
        sfc: '(Kosong)',
        status: '-',
        division: '-',
        scanned_at: palRes.rows[0].created_at,
        updated_at: '-',
      });
    } else {
      itemsRes.rows.forEach((item, idx) => {
        sheet.addRow({
          no: idx + 1,
          pallet_code: item.pallet_code,
          sfc: item.sfc,
          status: item.status,
          division: item.division,
          scanned_at: item.scanned_at,
          updated_at: item.updated_at,
        });
      });
    }

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${code}_Tracking.xlsx"`);
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).send('Gagal membuat file Excel: ' + err.message);
  }
});

app.get('/api/export', async (req, res) => {
  try {
    const db = getDb();
    const palletsRes = await db.execute(`
      SELECT p.pallet_code, p.status, p.created_at,
             COALESCE(SUM(CASE WHEN b.status = 'IN_PALLET' THEN 1 ELSE 0 END), 0) as active_count,
             COUNT(b.id) as total_count
      FROM pallets p
      LEFT JOIN batteries b ON p.pallet_code = b.pallet_code
      WHERE p.pallet_code IS NOT NULL AND p.pallet_code != ''
      GROUP BY p.id, p.pallet_code, p.status, p.created_at
      ORDER BY p.id ASC
    `);

    const allItemsRes = await db.execute(`SELECT * FROM batteries ORDER BY pallet_code ASC, id ASC`);

    const workbook = new ExcelJS.Workbook();
    const summarySheet = workbook.addWorksheet('Ringkasan_Palet');
    summarySheet.columns = [
      { header: 'Pallet ID', key: 'pallet_code', width: 15 },
      { header: 'Baterai Aktif', key: 'active_count', width: 16 },
      { header: 'Total Tercatat', key: 'total_count', width: 16 },
      { header: 'Status Palet', key: 'status', width: 15 },
      { header: 'Waktu Dibuat', key: 'created_at', width: 22 },
    ];
    summarySheet.getRow(1).font = { bold: true };

    palletsRes.rows.forEach((p) => {
      summarySheet.addRow({
        pallet_code: p.pallet_code,
        active_count: Number(p.active_count || 0),
        total_count: Number(p.total_count || 0),
        status: p.status,
        created_at: p.created_at,
      });
    });

    const detailSheet = workbook.addWorksheet('Detail_Semua_SFC');
    detailSheet.columns = [
      { header: 'Pallet ID', key: 'pallet_code', width: 15 },
      { header: 'No', key: 'no', width: 6 },
      { header: 'Nomor SFC', key: 'sfc', width: 25 },
      { header: 'Status', key: 'status', width: 15 },
      { header: 'Divisi Peminjam', key: 'division', width: 20 },
      { header: 'Waktu Scan Masuk', key: 'scanned_at', width: 22 },
      { header: 'Update Terakhir', key: 'updated_at', width: 22 },
    ];
    detailSheet.getRow(1).font = { bold: true };

    allItemsRes.rows.forEach((item, idx) => {
      detailSheet.addRow({
        pallet_code: item.pallet_code,
        no: idx + 1,
        sfc: item.sfc,
        status: item.status,
        division: item.division,
        scanned_at: item.scanned_at,
        updated_at: item.updated_at,
      });
    });

    const today = getNowString().slice(0, 10);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="Semua_Palet_Baterai_${today}.xlsx"`);
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).send('Gagal ekspor Excel: ' + err.message);
  }
});

app.get('/', (req, res) => {
  res.setHeader('Content-Type', 'text/html; charset=utf-8');
  res.send(HTML_PAGE);
});

app.use((req, res) => {
  if (req.path.startsWith('/api/')) {
    return res.status(404).json({ success: false, message: 'Endpoint API tidak ditemukan' });
  }
  res.setHeader('Content-Type', 'text/html; charset=utf-8');
  res.send(HTML_PAGE);
});

if (require.main === module) {
  const PORT = process.env.PORT || 3000;
  app.listen(PORT, () => {
    console.log(`Server berjalan di http://localhost:${PORT}`);
  });
}

module.exports = app;

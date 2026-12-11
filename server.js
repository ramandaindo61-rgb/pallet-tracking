const express = require('express');
const Database = require('better-sqlite3');
const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');

const app = express();

// 1. Pastikan folder 'data' tersedia untuk penyimpanan database permanen di Cloud
const dataDir = path.join(__dirname, 'data');
if (!fs.existsSync(dataDir)) {
  fs.mkdirSync(dataDir, { recursive: true });
}

// Simpan database di dalam folder 'data'
const dbPath = path.join(dataDir, 'pallet.db');
const db = new Database(dbPath);

app.use(express.json({ limit: '10mb' }));
app.use(express.static(__dirname));

db.exec(`
  CREATE TABLE IF NOT EXISTS pallets (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    pallet_code TEXT UNIQUE NOT NULL,
    status TEXT DEFAULT 'ACTIVE',
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS batteries (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sfc TEXT UNIQUE NOT NULL,
    pallet_id INTEGER NOT NULL,
    status TEXT DEFAULT 'IN_PALLET',
    borrowed_by TEXT DEFAULT NULL,
    scanned_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (pallet_id) REFERENCES pallets(id)
  );
`);

function getOrCreateActivePallet() {
  let pallet = db.prepare("SELECT * FROM pallets WHERE status = 'ACTIVE' ORDER BY id DESC LIMIT 1").get();
  if (!pallet) {
    const lastPallet = db.prepare("SELECT id FROM pallets ORDER BY id DESC LIMIT 1").get();
    const nextNum = (lastPallet ? lastPallet.id + 1 : 1).toString().padStart(4, '0');
    const newCode = `PLT-${nextNum}`;
    const info = db.prepare("INSERT INTO pallets (pallet_code, status) VALUES (?, 'ACTIVE')").run(newCode);
    pallet = db.prepare("SELECT * FROM pallets WHERE id = ?").get(info.lastInsertRowid);
  }
  return pallet;
}

app.get('/api/status', (req, res) => {
  const activePallet = getOrCreateActivePallet();
  const batteries = db.prepare("SELECT * FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET' ORDER BY id DESC").all(activePallet.id);
  const allPallets = db.prepare(`
    SELECT p.*, 
      (SELECT COUNT(*) FROM batteries b WHERE b.pallet_id = p.id AND b.status = 'IN_PALLET') as count
    FROM pallets p ORDER BY p.id DESC
  `).all();

  res.json({ activePallet, count: batteries.length, batteries, allPallets });
});

app.post('/api/scan', (req, res) => {
  const sfc = (req.body.sfc || '').trim().toUpperCase();
  if (!sfc) return res.status(400).json({ error: 'Nomor SFC tidak boleh kosong!' });

  const existing = db.prepare(`
    SELECT b.*, p.pallet_code FROM batteries b 
    JOIN pallets p ON b.pallet_id = p.id 
    WHERE b.sfc = ?
  `).get(sfc);

  if (existing) {
    return res.status(400).json({
      error: `SFC GANDA! Nomor ${sfc} sudah terdaftar di ${existing.pallet_code} (Status: ${existing.status}).`
    });
  }

  let activePallet = getOrCreateActivePallet();
  const currentCount = db.prepare("SELECT COUNT(*) as total FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET'").get(activePallet.id).total;

  if (currentCount >= 120) {
    db.prepare("UPDATE pallets SET status = 'FULL' WHERE id = ?").run(activePallet.id);
    activePallet = getOrCreateActivePallet();
  }

  db.prepare("INSERT INTO batteries (sfc, pallet_id, status) VALUES (?, ?, 'IN_PALLET')").run(sfc, activePallet.id);
  const newCount = db.prepare("SELECT COUNT(*) as total FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET'").get(activePallet.id).total;

  let message = `SFC ${sfc} berhasil masuk ke ${activePallet.pallet_code} (${newCount}/120).`;
  if (newCount >= 120) {
    db.prepare("UPDATE pallets SET status = 'FULL' WHERE id = ?").run(activePallet.id);
    message = `Palet ${activePallet.pallet_code} PENUH (120/120)! Sistem otomatis menyiapkan palet baru.`;
  }

  res.json({ success: true, message, pallet_code: activePallet.pallet_code, count: newCount });
});

app.post('/api/scan-bulk', (req, res) => {
  const rawText = req.body.sfcs || '';
  const list = rawText
    .split(/[\r\n,;\t\s]+/)
    .map(s => s.trim().toUpperCase())
    .filter(s => s.length > 0);

  if (list.length === 0) {
    return res.status(400).json({ error: 'Daftar SFC kosong! Masukkan minimal 1 kode SFC.' });
  }

  let successCount = 0;
  let duplicates = [];

  const checkExisting = db.prepare("SELECT sfc FROM batteries WHERE sfc = ?");
  const insertBattery = db.prepare("INSERT INTO batteries (sfc, pallet_id, status) VALUES (?, ?, 'IN_PALLET')");
  const countInPallet = db.prepare("SELECT COUNT(*) as total FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET'");
  const markFull = db.prepare("UPDATE pallets SET status = 'FULL' WHERE id = ?");

  const runBulk = db.transaction((sfcArray) => {
    for (const sfc of sfcArray) {
      if (checkExisting.get(sfc)) {
        duplicates.push(sfc);
        continue;
      }

      let activePallet = getOrCreateActivePallet();
      let currentCount = countInPallet.get(activePallet.id).total;

      if (currentCount >= 120) {
        markFull.run(activePallet.id);
        activePallet = getOrCreateActivePallet();
      }

      insertBattery.run(sfc, activePallet.id);
      successCount++;

      const newCount = countInPallet.get(activePallet.id).total;
      if (newCount >= 120) {
        markFull.run(activePallet.id);
      }
    }
  });

  runBulk(list);

  res.json({
    success: true,
    message: `Berhasil masuk: ${successCount} SFC. Ditolak (Ganda): ${duplicates.length} SFC.`,
    duplicates
  });
});

app.post('/api/borrow', (req, res) => {
  const sfc = (req.body.sfc || '').trim().toUpperCase();
  const division = (req.body.division || '').trim();

  if (!sfc || !division) return res.status(400).json({ error: 'SFC dan Nama Divisi wajib diisi!' });

  const battery = db.prepare(`
    SELECT b.*, p.pallet_code FROM batteries b 
    JOIN pallets p ON b.pallet_id = p.id 
    WHERE b.sfc = ?
  `).get(sfc);

  if (!battery) return res.status(404).json({ error: `SFC ${sfc} tidak ditemukan di database!` });
  if (battery.status === 'BORROWED') {
    return res.status(400).json({ error: `SFC ${sfc} sedang dipinjam oleh ${battery.borrowed_by}!` });
  }

  db.prepare("UPDATE batteries SET status = 'BORROWED', borrowed_by = ? WHERE id = ?").run(division, battery.id);
  db.prepare("UPDATE pallets SET status = 'SHORTAGE' WHERE id = ?").run(battery.pallet_id);

  res.json({
    success: true,
    message: `SFC ${sfc} dari ${battery.pallet_code} tercatat dipinjam oleh divisi ${division}.`
  });
});

app.post('/api/return', (req, res) => {
  const sfc = (req.body.sfc || '').trim().toUpperCase();
  const battery = db.prepare(`
    SELECT b.*, p.pallet_code FROM batteries b 
    JOIN pallets p ON b.pallet_id = p.id 
    WHERE b.sfc = ?
  `).get(sfc);

  if (!battery) return res.status(404).json({ error: `SFC ${sfc} tidak ditemukan.` });
  if (battery.status !== 'BORROWED') {
    return res.status(400).json({ error: `SFC ${sfc} statusnya tidak sedang dipinjam.` });
  }

  db.prepare("UPDATE batteries SET status = 'IN_PALLET', borrowed_by = NULL WHERE id = ?").run(battery.id);

  const count = db.prepare("SELECT COUNT(*) as total FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET'").get(battery.pallet_id).total;
  const newStatus = count >= 120 ? 'FULL' : 'ACTIVE';
  db.prepare("UPDATE pallets SET status = ? WHERE id = ?").run(newStatus, battery.pallet_id);

  res.json({ success: true, message: `SFC ${sfc} dikembalikan ke ${battery.pallet_code} (${count}/120).` });
});

app.delete('/api/battery/:sfc', (req, res) => {
  const sfc = req.params.sfc.trim().toUpperCase();
  const battery = db.prepare("SELECT * FROM batteries WHERE sfc = ?").get(sfc);
  if (!battery) return res.status(404).json({ error: `SFC ${sfc} tidak ditemukan.` });

  db.prepare("DELETE FROM batteries WHERE id = ?").run(battery.id);
  db.prepare("UPDATE pallets SET status = 'ACTIVE' WHERE id = ? AND status = 'FULL'").run(battery.pallet_id);

  res.json({ success: true, message: `SFC ${sfc} berhasil dihapus dari sistem.` });
});

app.get('/api/pallet/:code', (req, res) => {
  const code = req.params.code.trim().toUpperCase();
  const pallet = db.prepare("SELECT * FROM pallets WHERE pallet_code = ?").get(code);
  if (!pallet) return res.status(404).json({ error: `Palet ${code} tidak ditemukan.` });

  const batteries = db.prepare("SELECT * FROM batteries WHERE pallet_id = ? ORDER BY id ASC").all(pallet.id);
  res.json({ pallet, batteries });
});

// Ekspor Excel Khusus 1 Palet (Otomatis ter-download saat barcode palet di-scan)
app.get('/api/export-pallet/:code', async (req, res) => {
  const code = req.params.code.trim().toUpperCase();
  const pallet = db.prepare("SELECT * FROM pallets WHERE pallet_code = ?").get(code);
  if (!pallet) return res.status(404).send(`Palet ${code} tidak ditemukan.`);

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet(`Isi ${code}`);

  sheet.columns = [
    { header: 'No', key: 'no', width: 6 },
    { header: 'Pallet ID', key: 'pallet_code', width: 15 },
    { header: 'Status Palet', key: 'pallet_status', width: 15 },
    { header: 'Nomor SFC Baterai', key: 'sfc', width: 25 },
    { header: 'Status Baterai', key: 'battery_status', width: 15 },
    { header: 'Dipinjam Divisi', key: 'borrowed_by', width: 20 },
    { header: 'Waktu Scan', key: 'scanned_at', width: 22 }
  ];

  const rows = db.prepare(`
    SELECT p.pallet_code, p.status as pallet_status, b.sfc, b.status as battery_status, b.borrowed_by, b.scanned_at
    FROM batteries b
    JOIN pallets p ON b.pallet_id = p.id
    WHERE p.id = ?
    ORDER BY b.id ASC
  `).all(pallet.id);

  rows.forEach((row, index) => {
    sheet.addRow({ no: index + 1, ...row, borrowed_by: row.borrowed_by || '-' });
  });

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename=Detail_${code}.xlsx`);
  await workbook.xlsx.write(res);
  res.end();
});

// Ekspor Excel Semua Palet
app.get('/api/export', async (req, res) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data Palet & Baterai');

  sheet.columns = [
    { header: 'No', key: 'no', width: 6 },
    { header: 'Pallet ID', key: 'pallet_code', width: 15 },
    { header: 'Status Palet', key: 'pallet_status', width: 15 },
    { header: 'Nomor SFC Baterai', key: 'sfc', width: 25 },
    { header: 'Status Baterai', key: 'battery_status', width: 15 },
    { header: 'Dipinjam Divisi', key: 'borrowed_by', width: 20 },
    { header: 'Waktu Scan', key: 'scanned_at', width: 22 }
  ];

  const rows = db.prepare(`
    SELECT p.pallet_code, p.status as pallet_status, b.sfc, b.status as battery_status, b.borrowed_by, b.scanned_at
    FROM batteries b
    JOIN pallets p ON b.pallet_id = p.id
    ORDER BY p.id ASC, b.id ASC
  `).all();

  rows.forEach((row, index) => {
    sheet.addRow({ no: index + 1, ...row, borrowed_by: row.borrowed_by || '-' });
  });

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', 'attachment; filename=Laporan_Semua_Pallet.xlsx');
  await workbook.xlsx.write(res);
  res.end();
});

// 2. Gunakan Port Dinamis dari Cloud Server
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Server berjalan di port ${PORT}`);
});

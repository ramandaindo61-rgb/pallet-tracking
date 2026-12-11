const express = require('express');
const { createClient } = require('@libsql/client');
const ExcelJS = require('exceljs');
const path = require('path');

const app = express();

// Koneksi ke Database Cloud Turso (via Environment Variables di Vercel)
const db = createClient({
  url: process.env.TURSO_DATABASE_URL,
  authToken: process.env.TURSO_AUTH_TOKEN,
});

app.use(express.json({ limit: '10mb' }));
app.use(express.static(__dirname));

// Route utama agar Vercel langsung menampilkan index.html (mengatasi Cannot GET /)
app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

// Inisialisasi tabel di database Turso
let isInitialized = false;
async function initDB() {
  if (isInitialized) return;
  await db.executeMultiple(`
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
  isInitialized = true;
}

// Middleware agar database dipastikan siap sebelum memproses API
app.use('/api', async (req, res, next) => {
  try {
    await initDB();
    next();
  } catch (err) {
    console.error('Database Error:', err);
    res.status(500).json({ error: 'Gagal terhubung ke database Turso. Cek TURSO_DATABASE_URL dan TURSO_AUTH_TOKEN.' });
  }
});

async function getOrCreateActivePallet() {
  const res = await db.execute("SELECT * FROM pallets WHERE status = 'ACTIVE' ORDER BY id DESC LIMIT 1");
  let pallet = res.rows[0];
  if (!pallet) {
    const lastRes = await db.execute("SELECT id FROM pallets ORDER BY id DESC LIMIT 1");
    const lastPallet = lastRes.rows[0];
    const nextNum = (lastPallet ? Number(lastPallet.id) + 1 : 1).toString().padStart(4, '0');
    const newCode = `PLT-${nextNum}`;
    const info = await db.execute({
      sql: "INSERT INTO pallets (pallet_code, status) VALUES (?, 'ACTIVE')",
      args: [newCode]
    });
    const newRes = await db.execute({
      sql: "SELECT * FROM pallets WHERE id = ?",
      args: [Number(info.lastInsertRowid)]
    });
    pallet = newRes.rows[0];
  }
  return pallet;
}

app.get('/api/status', async (req, res) => {
  try {
    const activePallet = await getOrCreateActivePallet();
    const batRes = await db.execute({
      sql: "SELECT * FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET' ORDER BY id DESC",
      args: [Number(activePallet.id)]
    });
    const allRes = await db.execute(`
      SELECT p.*, 
        (SELECT COUNT(*) FROM batteries b WHERE b.pallet_id = p.id AND b.status = 'IN_PALLET') as count
      FROM pallets p ORDER BY p.id DESC
    `);

    res.json({
      activePallet,
      count: batRes.rows.length,
      batteries: batRes.rows,
      allPallets: allRes.rows
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/scan', async (req, res) => {
  try {
    const sfc = (req.body.sfc || '').trim().toUpperCase();
    if (!sfc) return res.status(400).json({ error: 'Nomor SFC tidak boleh kosong!' });

    const exRes = await db.execute({
      sql: `SELECT b.*, p.pallet_code FROM batteries b 
            JOIN pallets p ON b.pallet_id = p.id 
            WHERE b.sfc = ?`,
      args: [sfc]
    });
    const existing = exRes.rows[0];

    if (existing) {
      return res.status(400).json({
        error: `SFC GANDA! Nomor ${sfc} sudah terdaftar di ${existing.pallet_code} (Status: ${existing.status}).`
      });
    }

    let activePallet = await getOrCreateActivePallet();
    const countRes = await db.execute({
      sql: "SELECT COUNT(*) as total FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET'",
      args: [Number(activePallet.id)]
    });
    const currentCount = Number(countRes.rows[0].total);

    if (currentCount >= 120) {
      await db.execute({
        sql: "UPDATE pallets SET status = 'FULL' WHERE id = ?",
        args: [Number(activePallet.id)]
      });
      activePallet = await getOrCreateActivePallet();
    }

    await db.execute({
      sql: "INSERT INTO batteries (sfc, pallet_id, status) VALUES (?, ?, 'IN_PALLET')",
      args: [sfc, Number(activePallet.id)]
    });

    const newCountRes = await db.execute({
      sql: "SELECT COUNT(*) as total FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET'",
      args: [Number(activePallet.id)]
    });
    const newCount = Number(newCountRes.rows[0].total);

    let message = `SFC ${sfc} berhasil masuk ke ${activePallet.pallet_code} (${newCount}/120).`;
    if (newCount >= 120) {
      await db.execute({
        sql: "UPDATE pallets SET status = 'FULL' WHERE id = ?",
        args: [Number(activePallet.id)]
      });
      message = `Palet ${activePallet.pallet_code} PENUH (120/120)! Sistem otomatis menyiapkan palet baru.`;
    }

    res.json({ success: true, message, pallet_code: activePallet.pallet_code, count: newCount });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/scan-bulk', async (req, res) => {
  try {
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

    for (const sfc of list) {
      const checkRes = await db.execute({
        sql: "SELECT sfc FROM batteries WHERE sfc = ?",
        args: [sfc]
      });
      if (checkRes.rows.length > 0) {
        duplicates.push(sfc);
        continue;
      }

      let activePallet = await getOrCreateActivePallet();
      const countRes = await db.execute({
        sql: "SELECT COUNT(*) as total FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET'",
        args: [Number(activePallet.id)]
      });
      let currentCount = Number(countRes.rows[0].total);

      if (currentCount >= 120) {
        await db.execute({
          sql: "UPDATE pallets SET status = 'FULL' WHERE id = ?",
          args: [Number(activePallet.id)]
        });
        activePallet = await getOrCreateActivePallet();
      }

      await db.execute({
        sql: "INSERT INTO batteries (sfc, pallet_id, status) VALUES (?, ?, 'IN_PALLET')",
        args: [sfc, Number(activePallet.id)]
      });
      successCount++;

      const newCountRes = await db.execute({
        sql: "SELECT COUNT(*) as total FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET'",
        args: [Number(activePallet.id)]
      });
      if (Number(newCountRes.rows[0].total) >= 120) {
        await db.execute({
          sql: "UPDATE pallets SET status = 'FULL' WHERE id = ?",
          args: [Number(activePallet.id)]
        });
      }
    }

    res.json({
      success: true,
      message: `Berhasil masuk: ${successCount} SFC. Ditolak (Ganda): ${duplicates.length} SFC.`,
      duplicates
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/borrow', async (req, res) => {
  try {
    const sfc = (req.body.sfc || '').trim().toUpperCase();
    const division = (req.body.division || '').trim();

    if (!sfc || !division) return res.status(400).json({ error: 'SFC dan Nama Divisi wajib diisi!' });

    const batRes = await db.execute({
      sql: `SELECT b.*, p.pallet_code FROM batteries b 
            JOIN pallets p ON b.pallet_id = p.id 
            WHERE b.sfc = ?`,
      args: [sfc]
    });
    const battery = batRes.rows[0];

    if (!battery) return res.status(404).json({ error: `SFC ${sfc} tidak ditemukan di database!` });
    if (battery.status === 'BORROWED') {
      return res.status(400).json({ error: `SFC ${sfc} sedang dipinjam oleh ${battery.borrowed_by}!` });
    }

    await db.execute({
      sql: "UPDATE batteries SET status = 'BORROWED', borrowed_by = ? WHERE id = ?",
      args: [division, Number(battery.id)]
    });
    await db.execute({
      sql: "UPDATE pallets SET status = 'SHORTAGE' WHERE id = ?",
      args: [Number(battery.pallet_id)]
    });

    res.json({
      success: true,
      message: `SFC ${sfc} dari ${battery.pallet_code} tercatat dipinjam oleh divisi ${division}.`
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/return', async (req, res) => {
  try {
    const sfc = (req.body.sfc || '').trim().toUpperCase();
    const batRes = await db.execute({
      sql: `SELECT b.*, p.pallet_code FROM batteries b 
            JOIN pallets p ON b.pallet_id = p.id 
            WHERE b.sfc = ?`,
      args: [sfc]
    });
    const battery = batRes.rows[0];

    if (!battery) return res.status(404).json({ error: `SFC ${sfc} tidak ditemukan.` });
    if (battery.status !== 'BORROWED') {
      return res.status(400).json({ error: `SFC ${sfc} statusnya tidak sedang dipinjam.` });
    }

    await db.execute({
      sql: "UPDATE batteries SET status = 'IN_PALLET', borrowed_by = NULL WHERE id = ?",
      args: [Number(battery.id)]
    });

    const countRes = await db.execute({
      sql: "SELECT COUNT(*) as total FROM batteries WHERE pallet_id = ? AND status = 'IN_PALLET'",
      args: [Number(battery.pallet_id)]
    });
    const count = Number(countRes.rows[0].total);
    const newStatus = count >= 120 ? 'FULL' : 'ACTIVE';

    await db.execute({
      sql: "UPDATE pallets SET status = ? WHERE id = ?",
      args: [newStatus, Number(battery.pallet_id)]
    });

    res.json({ success: true, message: `SFC ${sfc} dikembalikan ke ${battery.pallet_code} (${count}/120).` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.delete('/api/battery/:sfc', async (req, res) => {
  try {
    const sfc = req.params.sfc.trim().toUpperCase();
    const batRes = await db.execute({
      sql: "SELECT * FROM batteries WHERE sfc = ?",
      args: [sfc]
    });
    const battery = batRes.rows[0];
    if (!battery) return res.status(404).json({ error: `SFC ${sfc} tidak ditemukan.` });

    await db.execute({
      sql: "DELETE FROM batteries WHERE id = ?",
      args: [Number(battery.id)]
    });
    await db.execute({
      sql: "UPDATE pallets SET status = 'ACTIVE' WHERE id = ? AND status = 'FULL'",
      args: [Number(battery.pallet_id)]
    });

    res.json({ success: true, message: `SFC ${sfc} berhasil dihapus dari sistem.` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/pallet/:code', async (req, res) => {
  try {
    const code = req.params.code.trim().toUpperCase();
    const palRes = await db.execute({
      sql: "SELECT * FROM pallets WHERE pallet_code = ?",
      args: [code]
    });
    const pallet = palRes.rows[0];
    if (!pallet) return res.status(404).json({ error: `Palet ${code} tidak ditemukan.` });

    const batRes = await db.execute({
      sql: "SELECT * FROM batteries WHERE pallet_id = ? ORDER BY id ASC",
      args: [Number(pallet.id)]
    });
    res.json({ pallet, batteries: batRes.rows });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Ekspor Excel Khusus 1 Palet
app.get('/api/export-pallet/:code', async (req, res) => {
  try {
    const code = req.params.code.trim().toUpperCase();
    const palRes = await db.execute({
      sql: "SELECT * FROM pallets WHERE pallet_code = ?",
      args: [code]
    });
    const pallet = palRes.rows[0];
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

    const rowsRes = await db.execute({
      sql: `SELECT p.pallet_code, p.status as pallet_status, b.sfc, b.status as battery_status, b.borrowed_by, b.scanned_at
            FROM batteries b
            JOIN pallets p ON b.pallet_id = p.id
            WHERE p.id = ?
            ORDER BY b.id ASC`,
      args: [Number(pallet.id)]
    });

    rowsRes.rows.forEach((row, index) => {
      sheet.addRow({
        no: index + 1,
        pallet_code: row.pallet_code,
        pallet_status: row.pallet_status,
        sfc: row.sfc,
        battery_status: row.battery_status,
        borrowed_by: row.borrowed_by || '-',
        scanned_at: row.scanned_at
      });
    });

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename=Detail_${code}.xlsx`);
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).send(err.message);
  }
});

// Ekspor Excel Semua Palet
app.get('/api/export', async (req, res) => {
  try {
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

    const rowsRes = await db.execute(`
      SELECT p.pallet_code, p.status as pallet_status, b.sfc, b.status as battery_status, b.borrowed_by, b.scanned_at
      FROM batteries b
      JOIN pallets p ON b.pallet_id = p.id
      ORDER BY p.id ASC, b.id ASC
    `);

    rowsRes.rows.forEach((row, index) => {
      sheet.addRow({
        no: index + 1,
        pallet_code: row.pallet_code,
        pallet_status: row.pallet_status,
        sfc: row.sfc,
        battery_status: row.battery_status,
        borrowed_by: row.borrowed_by || '-',
        scanned_at: row.scanned_at
      });
    });

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=Laporan_Semua_Pallet.xlsx');
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).send(err.message);
  }
});

// Ekspor app untuk Vercel Serverless & jalankan listen jika berjalan lokal
if (require.main === module) {
  const PORT = process.env.PORT || 3000;
  app.listen(PORT, () => {
    console.log(`Server berjalan di port ${PORT}`);
  });
}

module.exports = app;

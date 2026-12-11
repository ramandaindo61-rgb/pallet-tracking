require('dotenv').config();
const express = require('express');
const cors = require('cors');
const path = require('path');
const { createClient } = require('@libsql/client');
const ExcelJS = require('exceljs');

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

// Koneksi Turso Database (atau fallback SQLite lokal)
const db = createClient({
  url: process.env.TURSO_DATABASE_URL || 'file:local.db',
  authToken: process.env.TURSO_AUTH_TOKEN,
});

// Inisialisasi Tabel Database
async function initDB() {
  await db.execute(`
    CREATE TABLE IF NOT EXISTS pallets (
      id TEXT PRIMARY KEY,
      status TEXT DEFAULT 'ACTIVE',
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )
  `);

  await db.execute(`
    CREATE TABLE IF NOT EXISTS items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      sfc TEXT UNIQUE NOT NULL,
      pallet_id TEXT NOT NULL,
      status TEXT DEFAULT 'IN_PALLET',
      borrowed_by TEXT,
      updated_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      FOREIGN KEY (pallet_id) REFERENCES pallets(id) ON DELETE CASCADE
    )
  `);

  const existing = await db.execute("SELECT * FROM pallets ORDER BY id DESC LIMIT 1");
  if (existing.rows.length === 0) {
    await db.execute({
      sql: "INSERT INTO pallets (id, status) VALUES (?, 'ACTIVE')",
      args: ['PLT-0001'],
    });
  }
}

initDB().catch(console.error);

async function getNextPalletId() {
  const res = await db.execute("SELECT id FROM pallets ORDER BY id DESC LIMIT 1");
  if (res.rows.length === 0) return 'PLT-0001';
  const lastId = res.rows[0].id;
  const num = parseInt(lastId.replace('PLT-', ''), 10) + 1;
  return `PLT-${String(num).padStart(4, '0')}`;
}

// 1. Get Dashboard Data
app.get('/api/dashboard', async (req, res) => {
  try {
    const palletsRes = await db.execute(`
      SELECT p.id, p.status, p.created_at,
             COUNT(CASE WHEN i.status = 'IN_PALLET' THEN 1 END) as active_count,
             COUNT(CASE WHEN i.status = 'BORROWED' THEN 1 END) as borrowed_count
      FROM pallets p
      LEFT JOIN items i ON p.id = i.pallet_id
      GROUP BY p.id
      ORDER BY p.id DESC
    `);

    const borrowedRes = await db.execute(`
      SELECT id, sfc, pallet_id, borrowed_by, updated_at
      FROM items
      WHERE status = 'BORROWED'
      ORDER BY updated_at DESC
    `);

    let activePallet = palletsRes.rows.find(p => p.status === 'ACTIVE');
    if (!activePallet) {
      const nextId = await getNextPalletId();
      await db.execute({ sql: "INSERT INTO pallets (id, status) VALUES (?, 'ACTIVE')", args: [nextId] });
      return res.redirect('/api/dashboard');
    }

    res.json({
      activePallet,
      pallets: palletsRes.rows,
      borrowedItems: borrowedRes.rows
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 2. Tutup Palet Aktif & Buat Baru
app.post('/api/pallets/new', async (req, res) => {
  try {
    const currentRes = await db.execute("SELECT id FROM pallets WHERE status = 'ACTIVE'");
    for (const row of currentRes.rows) {
      const countRes = await db.execute({
        sql: "SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'",
        args: [row.id]
      });
      const newStatus = countRes.rows[0].cnt >= 120 ? 'FULL' : 'SHORTAGE';
      await db.execute({
        sql: "UPDATE pallets SET status = ? WHERE id = ?",
        args: [newStatus, row.id]
      });
    }

    const nextId = await getNextPalletId();
    await db.execute({
      sql: "INSERT INTO pallets (id, status) VALUES (?, 'ACTIVE')",
      args: [nextId]
    });

    res.json({ message: `Palet baru ${nextId} berhasil dibuat`, palletId: nextId });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 3. Input SFC Satuan / Massal
app.post('/api/items', async (req, res) => {
  const { sfcs, palletId } = req.body;
  if (!sfcs || !Array.isArray(sfcs) || sfcs.length === 0) {
    return res.status(400).json({ error: 'Daftar SFC kosong' });
  }

  try {
    let added = 0;
    let duplicates = [];

    for (let rawSfc of sfcs) {
      const sfc = rawSfc.trim().toUpperCase();
      if (!sfc) continue;

      try {
        await db.execute({
          sql: "INSERT INTO items (sfc, pallet_id, status) VALUES (?, ?, 'IN_PALLET')",
          args: [sfc, palletId]
        });
        added++;
      } catch (e) {
        duplicates.push(sfc);
      }
    }

    const countRes = await db.execute({
      sql: "SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'",
      args: [palletId]
    });
    if (countRes.rows[0].cnt >= 120) {
      await db.execute({
        sql: "UPDATE pallets SET status = 'FULL' WHERE id = ? AND status != 'ACTIVE'",
        args: [palletId]
      });
    }

    res.json({ added, duplicates });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 4. Get Detail Isi Palet
app.get('/api/pallets/:id', async (req, res) => {
  try {
    const itemsRes = await db.execute({
      sql: "SELECT * FROM items WHERE pallet_id = ? ORDER BY id DESC",
      args: [req.params.id]
    });
    res.json({ palletId: req.params.id, items: itemsRes.rows });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 5. Hapus Satu SFC dari Palet
app.delete('/api/items/:sfc', async (req, res) => {
  try {
    const sfc = req.params.sfc.toUpperCase();
    const itemRes = await db.execute({ sql: "SELECT pallet_id FROM items WHERE sfc = ?", args: [sfc] });
    if (itemRes.rows.length === 0) return res.status(404).json({ error: 'SFC tidak ditemukan' });

    const palletId = itemRes.rows[0].pallet_id;
    await db.execute({ sql: "DELETE FROM items WHERE sfc = ?", args: [sfc] });

    const countRes = await db.execute({
      sql: "SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'",
      args: [palletId]
    });
    if (countRes.rows[0].cnt < 120) {
      await db.execute({
        sql: "UPDATE pallets SET status = 'SHORTAGE' WHERE id = ? AND status = 'FULL'",
        args: [palletId]
      });
    }

    res.json({ message: `SFC ${sfc} berhasil dihapus` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 6. Hapus Palet Permanen
app.delete('/api/pallets/:id', async (req, res) => {
  try {
    const palletId = req.params.id;
    await db.execute({ sql: "DELETE FROM items WHERE pallet_id = ?", args: [palletId] });
    await db.execute({ sql: "DELETE FROM pallets WHERE id = ?", args: [palletId] });
    res.json({ message: `Palet ${palletId} beserta seluruh isinya berhasil dihapus` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 7. Peminjaman Baterai
app.post('/api/borrow', async (req, res) => {
  const { sfc, division } = req.body;
  try {
    const cleanSfc = sfc.trim().toUpperCase();
    const check = await db.execute({ sql: "SELECT * FROM items WHERE sfc = ?", args: [cleanSfc] });
    if (check.rows.length === 0) {
      return res.status(404).json({ error: 'Nomor SFC tidak terdaftar di palet mana pun!' });
    }
    if (check.rows[0].status === 'BORROWED') {
      return res.status(400).json({ error: `SFC ini sedang dipinjam oleh ${check.rows[0].borrowed_by}` });
    }

    await db.execute({
      sql: "UPDATE items SET status = 'BORROWED', borrowed_by = ?, updated_at = CURRENT_TIMESTAMP WHERE sfc = ?",
      args: [division.trim(), cleanSfc]
    });

    res.json({ message: `SFC ${cleanSfc} dicatat dipinjam oleh ${division}` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 8. Pengembalian Baterai Dipinjam
app.post('/api/return', async (req, res) => {
  const { sfc } = req.body;
  try {
    await db.execute({
      sql: "UPDATE items SET status = 'IN_PALLET', borrowed_by = NULL, updated_at = CURRENT_TIMESTAMP WHERE sfc = ?",
      args: [sfc]
    });
    res.json({ message: `SFC ${sfc} telah dikembalikan ke palet asalnya` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 9. Pencarian Global SFC
app.get('/api/search/:sfc', async (req, res) => {
  try {
    const query = `%${req.params.sfc.trim().toUpperCase()}%`;
    const result = await db.execute({
      sql: "SELECT * FROM items WHERE sfc LIKE ? LIMIT 20",
      args: [query]
    });
    res.json(result.rows);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 10. Export Excel Per Palet atau Semua Palet
app.get('/api/export/:palletId', async (req, res) => {
  try {
    const { palletId } = req.params;
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet(palletId === 'ALL' ? 'Semua Palet' : palletId);

    sheet.columns = [
      { header: 'No', key: 'no', width: 6 },
      { header: 'Pallet ID', key: 'pallet_id', width: 15 },
      { header: 'Nomor SFC Baterai', key: 'sfc', width: 25 },
      { header: 'Status', key: 'status', width: 15 },
      { header: 'Peminjam / Divisi', key: 'borrowed_by', width: 20 },
      { header: 'Waktu Update', key: 'updated_at', width: 22 },
    ];

    let query = "SELECT * FROM items ORDER BY pallet_id DESC, id ASC";
    let args = [];
    if (palletId !== 'ALL') {
      query = "SELECT * FROM items WHERE pallet_id = ? ORDER BY id ASC";
      args = [palletId];
    }

    const itemsRes = await db.execute({ sql: query, args });
    itemsRes.rows.forEach((row, index) => {
      sheet.addRow({
        no: index + 1,
        pallet_id: row.pallet_id,
        sfc: row.sfc,
        status: row.status === 'IN_PALLET' ? 'Di Dalam Palet' : 'Dipinjam',
        borrowed_by: row.borrowed_by || '-',
        updated_at: row.updated_at
      });
    });

    sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename=Tracking_${palletId}.xlsx`);

    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server berjalan di port ${PORT}`));
module.exports = app;

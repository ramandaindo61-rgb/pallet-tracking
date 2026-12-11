const express = require('express');
const path = require('path');
const { createClient } = require('@libsql/client');
const ExcelJS = require('exceljs');

const app = express();
app.use(express.json({ limit: '5mb' }));
app.use(express.urlencoded({ extended: true }));

// Sajikan file statis dari folder public atau root
app.use(express.static(path.join(__dirname, 'public')));
app.use(express.static(__dirname));

const MAX_CAPACITY = 120;

// Inisialisasi koneksi Turso (@libsql/client)
function getDb() {
  const url = process.env.TURSO_DATABASE_URL;
  const authToken = process.env.TURSO_AUTH_TOKEN;

  if (!url) {
    throw new Error('TURSO_DATABASE_URL belum diatur di Environment Variables!');
  }

  return createClient({
    url,
    authToken,
  });
}

let dbInitialized = false;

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

  // Pastikan minimal ada 1 palet aktif (PLT-0001)
  const existing = await db.execute(`SELECT * FROM pallets ORDER BY id DESC LIMIT 1`);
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
  const activeRes = await db.execute(`SELECT * FROM pallets WHERE status = 'ACTIVE' ORDER BY id DESC LIMIT 1`);
  if (activeRes.rows.length > 0) {
    return activeRes.rows[0];
  }

  const lastRes = await db.execute(`SELECT * FROM pallets ORDER BY id DESC LIMIT 1`);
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

// Middleware memastikan tabel siap
app.use('/api', async (req, res, next) => {
  try {
    await initDb();
    next();
  } catch (err) {
    console.error('DB Init Error:', err);
    res.status(500).json({ success: false, message: err.message });
  }
});

// 1. GET Status Utama & Semua Palet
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
      GROUP BY p.id, p.pallet_code, p.status, p.created_at
      ORDER BY p.id DESC
    `);

    res.json({
      success: true,
      activePallet,
      count,
      allPallets: allPalletsRes.rows.map((r) => ({
        pallet_code: r.pallet_code,
        status: r.status,
        created_at: r.created_at,
        count: Number(r.count || 0),
      })),
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 2. POST Scan SFC Satuan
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

// 3. POST Input Massal SFC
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

// 4. POST Tutup Palet Manual & Buat Baru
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

// 5. POST Peminjaman Baterai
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

// 6. POST Kembalikan Baterai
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

// 7. DELETE Hapus SFC dari Palet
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

// 8. GET Detail Isi 1 Palet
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

// 9. GET Export Excel 1 Palet (ExcelJS)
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

// 10. GET Export Semua Palet ke Excel (ExcelJS)
app.get('/api/export', async (req, res) => {
  try {
    const db = getDb();
    const palletsRes = await db.execute(`
      SELECT p.pallet_code, p.status, p.created_at,
             COALESCE(SUM(CASE WHEN b.status = 'IN_PALLET' THEN 1 ELSE 0 END), 0) as active_count,
             COUNT(b.id) as total_count
      FROM pallets p
      LEFT JOIN batteries b ON p.pallet_code = b.pallet_code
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

// Fallback ke index.html
app.get(/.*/, (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// Jalankan server lokal jika tidak di Vercel
if (require.main === module) {
  const PORT = process.env.PORT || 3000;
  app.listen(PORT, () => {
    console.log(`Server berjalan di http://localhost:${PORT}`);
  });
}

module.exports = app;

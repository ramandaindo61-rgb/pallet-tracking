const express = require('express');
const cors = require('cors');
const ExcelJS = require('exceljs');

const app = express();
app.use(cors());
app.use(express.json({ limit: '25mb' }));

// Koneksi Langsung ke Turso HTTP Pipeline API (Tanpa dependensi @libsql/client agar 100% bebas crash di Vercel)
function getTursoConfig() {
  const rawUrl = (process.env.TURSO_DATABASE_URL || '').trim();
  const authToken = (process.env.TURSO_AUTH_TOKEN || '').trim();
  if (!rawUrl) {
    throw new Error("Environment variable TURSO_DATABASE_URL belum diisi di Settings Vercel!");
  }
  const httpUrl = rawUrl.replace(/^libsql:\/\//, 'https://').replace(/\/$/, '') + '/v2/pipeline';
  return { httpUrl, authToken };
}

function toTursoArg(val) {
  if (val === null || val === undefined) return { type: 'null' };
  if (typeof val === 'number') {
    return Number.isInteger(val) ? { type: 'integer', value: String(val) } : { type: 'float', value: val };
  }
  return { type: 'text', value: String(val) };
}

function parseTursoResult(resObj) {
  if (resObj.type === 'error') {
    throw new Error(resObj.error?.message || 'Turso SQL Error');
  }
  const result = resObj.response?.result;
  if (!result) return { rows: [] };
  const cols = result.cols.map(c => c.name);
  const rows = (result.rows || []).map(row => {
    const obj = {};
    cols.forEach((col, i) => {
      const cell = row[i];
      if (!cell || cell.type === 'null') obj[col] = null;
      else if (cell.type === 'integer') obj[col] = Number(cell.value);
      else if (cell.type === 'float') obj[col] = parseFloat(cell.value);
      else obj[col] = cell.value;
    });
    return obj;
  });
  return { rows };
}

async function dbBatch(statements) {
  const { httpUrl, authToken } = getTursoConfig();
  const requests = statements.map(s => {
    const stmt = typeof s === 'string' ? { sql: s, args: [] } : s;
    return {
      type: 'execute',
      stmt: {
        sql: stmt.sql,
        args: (stmt.args || []).map(toTursoArg)
      }
    };
  });
  requests.push({ type: 'close' });

  const response = await fetch(httpUrl, {
    method: 'POST',
    headers: {
      'Authorization': `Bearer ${authToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({ requests })
  });

  if (!response.ok) {
    const errText = await response.text();
    throw new Error(`Turso HTTP ${response.status}: ${errText}`);
  }

  const data = await response.json();
  return data.results.slice(0, -1).map(parseTursoResult);
}

// Timestamp database disimpan sebagai waktu lokal WIB (UTC+7), format SQLite DATETIME.
async function dbExecute(sql, args = []) {
  const [res] = await dbBatch([{ sql, args }]);
  return res;
}

let dbInitialized = false;
async function ensureDB() {
  if (dbInitialized) return;

  // Jangan menghapus tabel/data secara otomatis saat startup. Migrasi dilakukan
  // secara aditif di bawah agar data operasional yang sudah ada tetap aman.

  await dbBatch([
    `CREATE TABLE IF NOT EXISTS pallets (
      id TEXT PRIMARY KEY,
      status TEXT DEFAULT 'ACTIVE',
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`,
    `CREATE TABLE IF NOT EXISTS items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      sfc TEXT UNIQUE NOT NULL,
      pallet_id TEXT NOT NULL,
      status TEXT DEFAULT 'IN_PALLET',
      borrowed_by TEXT,
      updated_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`,
    `CREATE TABLE IF NOT EXISTS audit_logs (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      action TEXT NOT NULL,
      sfc TEXT,
      from_pallet TEXT,
      to_pallet TEXT,
      details TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`,
    `CREATE TABLE IF NOT EXISTS system_migrations (
      migration_key TEXT PRIMARY KEY,
      applied_at TEXT NOT NULL
    )`
  ]);

  // Migrasi aman untuk database lama: tambahkan created_at tanpa menghapus data.
  const itemColumns = await dbExecute("PRAGMA table_info(items)");
  if (!itemColumns.rows.some(c => c.name === 'created_at')) {
    await dbExecute("ALTER TABLE items ADD COLUMN created_at DATETIME");
    await dbExecute("UPDATE items SET created_at = COALESCE(updated_at, CURRENT_TIMESTAMP) WHERE created_at IS NULL");
  }

  // Migrasi satu kali: timestamp lama yang dibuat dengan CURRENT_TIMESTAMP (UTC)
  // digeser +7 jam agar tersimpan sebagai waktu lokal WIB. Tabel migrasi mencegah
  // data bergeser berulang pada setiap startup. Backup database sebelum deploy.
  const timeMigration = await dbExecute("SELECT migration_key FROM system_migrations WHERE migration_key = 'timestamps_utc_to_wib_v1'");
  if (timeMigration.rows.length === 0) {
    await dbBatch([
      "UPDATE pallets SET created_at = datetime(created_at, '+7 hours') WHERE created_at IS NOT NULL",
      "UPDATE items SET created_at = datetime(created_at, '+7 hours') WHERE created_at IS NOT NULL",
      "UPDATE items SET updated_at = datetime(updated_at, '+7 hours') WHERE updated_at IS NOT NULL",
      "UPDATE audit_logs SET created_at = datetime(created_at, '+7 hours') WHERE created_at IS NOT NULL",
      "INSERT INTO system_migrations (migration_key, applied_at) VALUES ('timestamps_utc_to_wib_v1', datetime('now', '+7 hours'))"
    ]);
  }

  const existing = await dbExecute("SELECT id FROM pallets ORDER BY id DESC LIMIT 1");
  if (existing.rows.length === 0) {
    await dbExecute("INSERT OR IGNORE INTO pallets (id, status, created_at) VALUES (?, 'ACTIVE', datetime('now', '+7 hours'))", ['PLT-0001']);
  }
  dbInitialized = true;
}

async function getNextPalletId() {
  const res = await dbExecute("SELECT id FROM pallets ORDER BY id DESC LIMIT 1");
  if (res.rows.length === 0) return 'PLT-0001';
  const lastId = String(res.rows[0].id);
  const match = lastId.match(/(\d+)$/);
  const num = match ? parseInt(match[1], 10) + 1 : 1;
  return `PLT-${String(num).padStart(4, '0')}`;
}

// 1. Get Dashboard Data
app.get('/api/dashboard', async (req, res) => {
  try {
    await ensureDB();
    const [palletsRes, borrowedRes, productionRes, overdueRes] = await dbBatch([
      `SELECT p.id, p.status, p.created_at,
              COUNT(CASE WHEN i.status = 'IN_PALLET' THEN 1 END) as active_count,
              COUNT(CASE WHEN i.status = 'BORROWED' THEN 1 END) as borrowed_count
       FROM pallets p
       LEFT JOIN items i ON p.id = i.pallet_id
       GROUP BY p.id
       ORDER BY p.id DESC`,
      `SELECT id, sfc, pallet_id, borrowed_by, updated_at,
              CAST((julianday('now', '+7 hours') - julianday(updated_at)) AS INTEGER) as days_borrowed
       FROM items WHERE status = 'BORROWED' ORDER BY updated_at DESC`,
      `SELECT date(created_at) as day, COUNT(*) as total
       FROM items WHERE created_at >= date('now', '+7 hours', '-6 days')
       GROUP BY date(created_at) ORDER BY day ASC`,
      `SELECT id, sfc, pallet_id, borrowed_by, updated_at,
              CAST((julianday('now', '+7 hours') - julianday(updated_at)) AS INTEGER) as days_borrowed
       FROM items WHERE status = 'BORROWED'
       AND julianday('now', '+7 hours') - julianday(updated_at) > 3 ORDER BY updated_at ASC`
    ]);

    let activePallet = palletsRes.rows.find(p => p.status === 'ACTIVE');
    if (!activePallet) {
      const nextId = await getNextPalletId();
      await dbExecute("INSERT OR IGNORE INTO pallets (id, status, created_at) VALUES (?, 'ACTIVE', datetime('now', '+7 hours'))", [nextId]);
      const newRes = await dbExecute("SELECT id, status, created_at, 0 as active_count, 0 as borrowed_count FROM pallets WHERE id = ?", [nextId]);
      activePallet = newRes.rows[0];
      palletsRes.rows.unshift(activePallet);
    }

    res.json({
      activePallet,
      pallets: palletsRes.rows,
      borrowedItems: borrowedRes.rows,
      productionDaily: productionRes.rows,
      overdueItems: overdueRes.rows
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 2. Tutup Palet Aktif & Buat Baru
app.post('/api/pallets/new', async (req, res) => {
  try {
    await ensureDB();
    const currentRes = await dbExecute("SELECT id FROM pallets WHERE status = 'ACTIVE'");
    for (const row of currentRes.rows) {
      const countRes = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [row.id]);
      const newStatus = Number(countRes.rows[0].cnt) >= 120 ? 'FULL' : 'SHORTAGE';
      await dbExecute("UPDATE pallets SET status = ? WHERE id = ?", [newStatus, row.id]);
    }

    const nextId = await getNextPalletId();
    await dbExecute("INSERT OR IGNORE INTO pallets (id, status, created_at) VALUES (?, 'ACTIVE', datetime('now', '+7 hours'))", [nextId]);

    res.json({ message: `Palet baru ${nextId} berhasil dibuat`, palletId: nextId });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 3. Input SFC Satuan / Massal (mendukung ribuan kode, diproses per batch)
app.post('/api/items', async (req, res) => {
  const { sfcs, palletId } = req.body || {};
  if (!Array.isArray(sfcs) || sfcs.length === 0) return res.status(400).json({ error: 'Daftar SFC kosong' });
  if (sfcs.length > 5000) return res.status(413).json({ error: 'Maksimal 5.000 SFC per sekali proses.' });
  try {
    await ensureDB();
    const targetPallet = String(palletId || 'PLT-0001').trim().toUpperCase();
    const uniqueSfcs = [...new Set(sfcs.map(s => String(s).trim().toUpperCase()).filter(Boolean))];
    if (!uniqueSfcs.length) return res.status(400).json({ error: 'Tidak ada nomor SFC valid' });
    const existingSet = new Set();
    for (let i = 0; i < uniqueSfcs.length; i += 400) {
      const chunk = uniqueSfcs.slice(i, i + 400);
      const found = await dbExecute(`SELECT sfc FROM items WHERE sfc IN (${chunk.map(() => '?').join(',')})`, chunk);
      found.rows.forEach(row => existingSet.add(String(row.sfc)));
    }
    const duplicates = uniqueSfcs.filter(sfc => existingSet.has(sfc));
    const toInsert = uniqueSfcs.filter(sfc => !existingSet.has(sfc));
    await dbExecute("INSERT OR IGNORE INTO pallets (id, status, created_at) VALUES (?, 'ACTIVE', datetime('now', '+7 hours'))", [targetPallet]);

    // Kapasitas 120 unit per palet dipertahankan; input ratusan dibagi otomatis ke palet berikutnya.
    let currentPallet = targetPallet;
    const countResult = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [currentPallet]);
    let currentCount = Number(countResult.rows[0].cnt || 0);
    const last = await dbExecute("SELECT id FROM pallets ORDER BY id DESC LIMIT 1");
    const idMatch = String(last.rows[0]?.id || 'PLT-0000').match(/(\d+)$/);
    let nextNum = idMatch ? Number(idMatch[1]) : 0;
    const placed = [];
    for (const sfc of toInsert) {
      if (currentCount >= 120) {
        await dbExecute("UPDATE pallets SET status = 'FULL' WHERE id = ?", [currentPallet]);
        nextNum += 1;
        currentPallet = `PLT-${String(nextNum).padStart(4, '0')}`;
        await dbExecute("INSERT OR IGNORE INTO pallets (id, status, created_at) VALUES (?, 'ACTIVE', datetime('now', '+7 hours'))", [currentPallet]);
        const nextCount = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [currentPallet]);
        currentCount = Number(nextCount.rows[0].cnt || 0);
      }
      placed.push({ sfc, palletId: currentPallet });
      currentCount++;
    }
    for (let i = 0; i < placed.length; i += 100) {
      const chunk = placed.slice(i, i + 100);
      await dbBatch(chunk.map(x => ({
        sql: "INSERT INTO items (sfc, pallet_id, status, created_at, updated_at) VALUES (?, ?, 'IN_PALLET', datetime('now', '+7 hours'), datetime('now', '+7 hours'))",
        args: [x.sfc, x.palletId]
      })));
      await dbBatch(chunk.map(x => ({
        sql: "INSERT INTO audit_logs (action, sfc, to_pallet, details, created_at) VALUES ('INPUT', ?, ?, 'SFC ditambahkan melalui input massal', datetime('now', '+7 hours'))",
        args: [x.sfc, x.palletId]
      })));
    }
    const palletsUsed = [...new Set(placed.map(x => x.palletId))];
    for (const id of palletsUsed) {
      const count = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [id]);
      if (Number(count.rows[0].cnt) >= 120) await dbExecute("UPDATE pallets SET status = 'FULL' WHERE id = ?", [id]);
    }
    res.json({ added: placed.length, duplicates, palletsUsed, lastPallet: placed.at(-1)?.palletId || targetPallet, uniqueReceived: uniqueSfcs.length });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// 4. Get Detail Isi Palet
app.get('/api/pallets/:id', async (req, res) => {
  try {
    await ensureDB();
    const itemsRes = await dbExecute("SELECT * FROM items WHERE pallet_id = ? ORDER BY id DESC", [req.params.id]);
    res.json({ palletId: req.params.id, items: itemsRes.rows });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 5. Hapus Satu SFC dari Palet
app.delete('/api/items/:sfc', async (req, res) => {
  try {
    await ensureDB();
    const sfc = req.params.sfc.toUpperCase();
    const itemRes = await dbExecute("SELECT pallet_id FROM items WHERE sfc = ?", [sfc]);
    if (itemRes.rows.length === 0) return res.status(404).json({ error: 'SFC tidak ditemukan' });

    const palletId = itemRes.rows[0].pallet_id;
    await dbExecute("INSERT INTO audit_logs (action, sfc, from_pallet, details, created_at) VALUES ('DELETE', ?, ?, 'SFC dihapus dari sistem', datetime('now', '+7 hours'))", [sfc, palletId]);
    await dbExecute("DELETE FROM items WHERE sfc = ?", [sfc]);

    const countRes = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [palletId]);
    if (Number(countRes.rows[0].cnt) < 120) {
      await dbExecute("UPDATE pallets SET status = 'SHORTAGE' WHERE id = ? AND status = 'FULL'", [palletId]);
    }

    res.json({ message: `SFC ${sfc} berhasil dihapus` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 5A. Koreksi nomor SFC
app.put('/api/items/:sfc', async (req, res) => {
  try {
    await ensureDB();
    const oldSfc = String(req.params.sfc || '').trim().toUpperCase();
    const newSfc = String(req.body.newSfc || '').trim().toUpperCase();
    if (!newSfc) return res.status(400).json({ error: 'Nomor SFC baru wajib diisi' });
    const current = await dbExecute('SELECT * FROM items WHERE sfc = ?', [oldSfc]);
    if (!current.rows.length) return res.status(404).json({ error: 'SFC tidak ditemukan' });
    if (oldSfc !== newSfc) {
      const duplicate = await dbExecute('SELECT id FROM items WHERE sfc = ?', [newSfc]);
      if (duplicate.rows.length) return res.status(409).json({ error: 'Nomor SFC baru sudah digunakan' });
    }
    await dbExecute("UPDATE items SET sfc = ?, updated_at = datetime('now', '+7 hours') WHERE sfc = ?", [newSfc, oldSfc]);
    await dbExecute("INSERT INTO audit_logs (action, sfc, from_pallet, to_pallet, details, created_at) VALUES ('EDIT_SFC', ?, ?, ?, ?, datetime('now', '+7 hours'))", [newSfc, current.rows[0].pallet_id, current.rows[0].pallet_id, `SFC ${oldSfc} dikoreksi menjadi ${newSfc}`]);
    res.json({ message: `SFC berhasil dikoreksi menjadi ${newSfc}` });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// 5B. Transfer satu atau beberapa SFC antar palet
app.post('/api/items/transfer', async (req, res) => {
  try {
    await ensureDB();
    const sfcs = [...new Set((req.body.sfcs || []).map(v => String(v).trim().toUpperCase()).filter(Boolean))];
    const target = String(req.body.targetPallet || '').trim().toUpperCase();
    if (!sfcs.length || !target) return res.status(400).json({ error: 'Pilih SFC dan palet tujuan' });
    const targetInfo = await dbExecute('SELECT id FROM pallets WHERE id = ?', [target]);
    if (!targetInfo.rows.length) return res.status(404).json({ error: 'Palet tujuan tidak ditemukan' });
    const targetCurrent = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [target]);
    let availableSlots = Math.max(0, 120 - Number(targetCurrent.rows[0].cnt));
    const moved = [];
    for (const sfc of sfcs) {
      const item = await dbExecute('SELECT pallet_id, status FROM items WHERE sfc = ?', [sfc]);
      if (!item.rows.length) continue;
      if (item.rows[0].status === 'BORROWED') continue;
      if (item.rows[0].pallet_id === target) continue;
      if (availableSlots <= 0) continue;
      const from = item.rows[0].pallet_id;
      await dbExecute("UPDATE items SET pallet_id = ?, updated_at = datetime('now', '+7 hours') WHERE sfc = ?", [target, sfc]);
      availableSlots -= 1;
      await dbExecute("INSERT INTO audit_logs (action, sfc, from_pallet, to_pallet, details, created_at) VALUES ('TRANSFER', ?, ?, ?, 'SFC dipindahkan antar palet', datetime('now', '+7 hours'))", [sfc, from, target]);
      moved.push(sfc);
      const count = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [from]);
      if (Number(count.rows[0].cnt) < 120) await dbExecute("UPDATE pallets SET status = 'SHORTAGE' WHERE id = ? AND status = 'FULL'", [from]);
    }
    const targetCount = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [target]);
    if (Number(targetCount.rows[0].cnt) >= 120) await dbExecute("UPDATE pallets SET status = 'FULL' WHERE id = ? AND status != 'ACTIVE'", [target]);
    res.json({ moved: moved.length, skipped: sfcs.length - moved.length, message: `${moved.length} SFC berhasil dipindahkan` });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// 5C. Aktifkan kembali palet lama
app.post('/api/pallets/:id/activate', async (req, res) => {
  try {
    await ensureDB();
    const palletId = String(req.params.id).trim().toUpperCase();
    const target = await dbExecute('SELECT id, status FROM pallets WHERE id = ?', [palletId]);
    if (!target.rows.length) return res.status(404).json({ error: 'Palet tidak ditemukan' });
    const active = await dbExecute("SELECT id FROM pallets WHERE status = 'ACTIVE' AND id != ?", [palletId]);
    for (const row of active.rows) {
      const count = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [row.id]);
      await dbExecute('UPDATE pallets SET status = ? WHERE id = ?', [Number(count.rows[0].cnt) >= 120 ? 'FULL' : 'SHORTAGE', row.id]);
    }
    await dbExecute("UPDATE pallets SET status = 'ACTIVE' WHERE id = ?", [palletId]);
    res.json({ message: `Palet ${palletId} sekarang aktif dan siap menerima input` });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// Riwayat audit untuk tampilan dan ekspor
app.get('/api/audit', async (req, res) => {
  try { await ensureDB(); const r = await dbExecute('SELECT * FROM audit_logs ORDER BY id DESC LIMIT 2000'); res.json(r.rows); }
  catch (err) { res.status(500).json({ error: err.message }); }
});

// 6. Hapus Palet Permanen
app.delete('/api/pallets/:id', async (req, res) => {
  try {
    await ensureDB();
    const palletId = req.params.id;
    await dbBatch([
      { sql: "DELETE FROM items WHERE pallet_id = ?", args: [palletId] },
      { sql: "DELETE FROM pallets WHERE id = ?", args: [palletId] }
    ]);
    res.json({ message: `Palet ${palletId} beserta seluruh isinya berhasil dihapus` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 7. Peminjaman Baterai
app.post('/api/borrow', async (req, res) => {
  const { sfc, division } = req.body;
  try {
    await ensureDB();
    const cleanSfc = String(sfc).trim().toUpperCase();
    const check = await dbExecute("SELECT * FROM items WHERE sfc = ?", [cleanSfc]);
    if (check.rows.length === 0) {
      return res.status(404).json({ error: 'Nomor SFC tidak terdaftar di palet mana pun!' });
    }
    if (check.rows[0].status === 'BORROWED') {
      return res.status(400).json({ error: `SFC ini sedang dipinjam oleh ${check.rows[0].borrowed_by}` });
    }

    await dbExecute("UPDATE items SET status = 'BORROWED', borrowed_by = ?, updated_at = datetime('now', '+7 hours') WHERE sfc = ?", [String(division).trim(), cleanSfc]);
    await dbExecute("INSERT INTO audit_logs (action, sfc, from_pallet, details, created_at) VALUES ('BORROW', ?, ?, ?, datetime('now', '+7 hours'))", [cleanSfc, check.rows[0].pallet_id, `Dipinjam oleh ${String(division).trim()}`]);

    res.json({ message: `SFC ${cleanSfc} dicatat dipinjam oleh ${division}` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});


// 7A. Peminjaman SFC massal
app.post('/api/borrow/bulk', async (req, res) => {
  const { sfcs, division } = req.body || {};
  if (!Array.isArray(sfcs) || !sfcs.length) return res.status(400).json({ error: 'Daftar SFC kosong' });
  const cleanDivision = String(division || '').trim();
  if (!cleanDivision) return res.status(400).json({ error: 'Nama divisi / PIC wajib diisi' });
  if (sfcs.length > 5000) return res.status(413).json({ error: 'Maksimal 5.000 SFC per sekali proses' });
  try {
    await ensureDB();
    const uniqueSfcs = [...new Set(sfcs.map(v => String(v).trim().toUpperCase()).filter(Boolean))];
    const success = [], notFound = [], alreadyBorrowed = [], updates = [];
    const foundMap = new Map();
    for (let i = 0; i < uniqueSfcs.length; i += 400) {
      const chunk = uniqueSfcs.slice(i, i + 400);
      const result = await dbExecute(`SELECT sfc, pallet_id, status, borrowed_by FROM items WHERE sfc IN (${chunk.map(() => '?').join(',')})`, chunk);
      result.rows.forEach(row => foundMap.set(String(row.sfc), row));
    }
    for (const sfc of uniqueSfcs) {
      const item = foundMap.get(sfc);
      if (!item) { notFound.push(sfc); continue; }
      if (item.status === 'BORROWED') { alreadyBorrowed.push({ sfc, division: item.borrowed_by }); continue; }
      success.push(sfc);
      updates.push({ sfc, palletId: item.pallet_id });
    }
    // Update dan audit dilakukan dalam batch agar ratusan peminjaman tetap efisien.
    for (let i = 0; i < updates.length; i += 100) {
      const chunk = updates.slice(i, i + 100);
      await dbBatch(chunk.map(item => ({
        sql: "UPDATE items SET status = 'BORROWED', borrowed_by = ?, updated_at = datetime('now', '+7 hours') WHERE sfc = ? AND status = 'IN_PALLET'",
        args: [cleanDivision, item.sfc]
      })));
      await dbBatch(chunk.map(item => ({
        sql: "INSERT INTO audit_logs (action, sfc, from_pallet, details, created_at) VALUES ('BORROW', ?, ?, ?, datetime('now', '+7 hours'))",
        args: [item.sfc, item.palletId, `Dipinjam oleh ${cleanDivision}`]
      })));
    }
    res.json({ borrowed: success.length, notFound, alreadyBorrowed, message: `${success.length} SFC berhasil dicatat dipinjam oleh ${cleanDivision}` });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// 8. Pengembalian Baterai Dipinjam
app.post('/api/return', async (req, res) => {
  const { sfc } = req.body;
  try {
    await ensureDB();
    const item = await dbExecute('SELECT pallet_id FROM items WHERE sfc = ?', [String(sfc).trim().toUpperCase()]);
    await dbExecute("UPDATE items SET status = 'IN_PALLET', borrowed_by = NULL, updated_at = datetime('now', '+7 hours') WHERE sfc = ?", [String(sfc).trim().toUpperCase()]);
    if (item.rows.length) await dbExecute("INSERT INTO audit_logs (action, sfc, to_pallet, details, created_at) VALUES ('RETURN', ?, ?, 'Baterai dikembalikan', datetime('now', '+7 hours'))", [String(sfc).trim().toUpperCase(), item.rows[0].pallet_id]);
    res.json({ message: `SFC ${sfc} telah dikembalikan ke palet asalnya` });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// 8A. Pengembalian massal khusus SFC yang sedang dipinjam.
// SFC dikembalikan ke palet asal yang tersimpan pada item.pallet_id.
app.post('/api/return/bulk', async (req, res) => {
  try {
    await ensureDB();
    const sfcs = normalizeBulkSfcs(req.body?.sfcs);
    if (!sfcs.length) return res.status(400).json({ error: 'Masukkan minimal satu nomor SFC.' });
    if (sfcs.length > 1000) return res.status(413).json({ error: 'Maksimal 1.000 SFC per batch pengembalian.' });
    const foundMap = await fetchItemsBySfcs(sfcs);
    const returned = [], notFound = [], notBorrowed = [], failed = [];
    for (const sfc of sfcs) {
      const item = foundMap.get(sfc);
      if (!item) { notFound.push(sfc); continue; }
      if (item.status !== 'BORROWED') { notBorrowed.push(sfc); continue; }
      // Kondisi status menjaga agar item yang berubah status tidak tercatat kembali dua kali.
      const update = await dbExecute(
        "UPDATE items SET status = 'IN_PALLET', borrowed_by = NULL, updated_at = datetime('now', '+7 hours') WHERE sfc = ? AND status = 'BORROWED'",
        [sfc]
      );
      // Turso HTTP pipeline tidak selalu mengekspos changes pada helper ini; audit dilakukan
      // setelah update bersyarat dan SFC dicatat sebagai dikembalikan.
      await dbExecute(
        "INSERT INTO audit_logs (action, sfc, to_pallet, details, created_at) VALUES ('BULK_RETURN', ?, ?, 'Dikembalikan massal ke palet asal', datetime('now', '+7 hours'))",
        [sfc, item.pallet_id]
      );
      returned.push({ sfc, pallet_id: item.pallet_id });
    }
    res.json({ requested: sfcs.length, returned: returned.length, notFound: notFound.length, notBorrowed: notBorrowed.length, returnedItems: returned, notFoundSfcs: notFound, notBorrowedSfcs: notBorrowed });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// 8B. Hapus massal dari daftar peminjaman saja (status BORROWED).
// Data audit tetap disimpan sebelum record item dihapus.
app.post('/api/borrowed/bulk-delete', async (req, res) => {
  try {
    await ensureDB();
    const sfcs = normalizeBulkSfcs(req.body?.sfcs);
    if (!sfcs.length) return res.status(400).json({ error: 'Masukkan minimal satu nomor SFC.' });
    if (sfcs.length > 1000) return res.status(413).json({ error: 'Maksimal 1.000 SFC per batch penghapusan.' });
    const foundMap = await fetchItemsBySfcs(sfcs);
    const borrowed = [], notFound = [], notBorrowed = [];
    for (const sfc of sfcs) {
      const item = foundMap.get(sfc);
      if (!item) { notFound.push(sfc); continue; }
      if (item.status !== 'BORROWED') { notBorrowed.push(sfc); continue; }
      borrowed.push(item);
    }
    for (let i = 0; i < borrowed.length; i += 100) {
      const chunk = borrowed.slice(i, i + 100);
      await dbBatch(chunk.map(item => ({
        sql: "INSERT INTO audit_logs (action, sfc, from_pallet, details, created_at) VALUES ('BORROWED_DELETE', ?, ?, ?, datetime('now', '+7 hours'))",
        args: [item.sfc, item.pallet_id, `Record SFC yang dipinjam dihapus massal; peminjam: ${item.borrowed_by || '-'}`]
      })));
      await dbBatch(chunk.map(item => ({
        sql: "DELETE FROM items WHERE sfc = ? AND status = 'BORROWED'",
        args: [item.sfc]
      })));
    }
    res.json({ requested: sfcs.length, deleted: borrowed.length, notFound: notFound.length, notBorrowed: notBorrowed.length, deletedItems: borrowed.map(item => ({ sfc: item.sfc, pallet_id: item.pallet_id, borrowed_by: item.borrowed_by })), notFoundSfcs: notFound, notBorrowedSfcs: notBorrowed });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// 9. Pencarian Global SFC
app.get('/api/search/:sfc', async (req, res) => {
  try {
    await ensureDB();
    const query = `%${req.params.sfc.trim().toUpperCase()}%`;
    const result = await dbExecute("SELECT * FROM items WHERE sfc LIKE ? LIMIT 20", [query]);
    res.json(result.rows);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});


// 9A. Operasi massal SFC: pencarian, hapus, dan transfer.
// Batas 5.000 nomor per request; frontend mengirim antrean dalam batch kecil.
function normalizeBulkSfcs(input) {
  if (!Array.isArray(input)) return [];
  return [...new Set(input.map(v => String(v || '').trim().toUpperCase()).filter(Boolean))];
}

async function fetchItemsBySfcs(sfcs) {
  const found = new Map();
  for (let i = 0; i < sfcs.length; i += 400) {
    const chunk = sfcs.slice(i, i + 400);
    const result = await dbExecute(
      `SELECT sfc, pallet_id, status, borrowed_by, updated_at, created_at FROM items WHERE sfc IN (${chunk.map(() => '?').join(',')})`,
      chunk
    );
    result.rows.forEach(row => found.set(String(row.sfc).toUpperCase(), row));
  }
  return found;
}

app.post('/api/items/bulk-search', async (req, res) => {
  try {
    await ensureDB();
    const sfcs = normalizeBulkSfcs(req.body?.sfcs);
    if (!sfcs.length) return res.status(400).json({ error: 'Masukkan minimal satu nomor SFC.' });
    if (sfcs.length > 5000) return res.status(413).json({ error: 'Maksimal 5.000 SFC per batch.' });
    const foundMap = await fetchItemsBySfcs(sfcs);
    const found = sfcs.map(sfc => foundMap.get(sfc)).filter(Boolean);
    const notFound = sfcs.filter(sfc => !foundMap.has(sfc));
    res.json({ requested: sfcs.length, found: found.length, notFound: notFound.length, items: found, notFoundSfcs: notFound });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

app.post('/api/items/bulk-delete', async (req, res) => {
  try {
    await ensureDB();
    const sfcs = normalizeBulkSfcs(req.body?.sfcs);
    if (!sfcs.length) return res.status(400).json({ error: 'Masukkan minimal satu nomor SFC.' });
    if (sfcs.length > 5000) return res.status(413).json({ error: 'Maksimal 5.000 SFC per batch.' });
    const foundMap = await fetchItemsBySfcs(sfcs);
    const existing = sfcs.map(sfc => foundMap.get(sfc)).filter(Boolean);
    const notFound = sfcs.filter(sfc => !foundMap.has(sfc));
    for (let i = 0; i < existing.length; i += 100) {
      const chunk = existing.slice(i, i + 100);
      await dbBatch(chunk.map(item => ({
        sql: "INSERT INTO audit_logs (action, sfc, from_pallet, details, created_at) VALUES ('BULK_DELETE', ?, ?, 'SFC dihapus melalui penghapusan massal', datetime('now', '+7 hours'))",
        args: [item.sfc, item.pallet_id]
      })));
    }
    const affectedPallets = [...new Set(existing.map(item => item.pallet_id))];
    for (let i = 0; i < sfcs.length; i += 400) {
      const chunk = sfcs.slice(i, i + 400);
      await dbExecute(`DELETE FROM items WHERE sfc IN (${chunk.map(() => '?').join(',')})`, chunk);
    }
    for (const palletId of affectedPallets) {
      const count = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [palletId]);
      if (Number(count.rows[0]?.cnt || 0) < 120) {
        await dbExecute("UPDATE pallets SET status = 'SHORTAGE' WHERE id = ? AND status = 'FULL'", [palletId]);
      }
    }
    res.json({ requested: sfcs.length, deleted: existing.length, notFound: notFound.length, deletedItems: existing.map(item => ({ sfc: item.sfc, pallet_id: item.pallet_id, status: 'DELETED' })), notFoundSfcs: notFound });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

app.post('/api/items/bulk-transfer', async (req, res) => {
  try {
    await ensureDB();
    const sfcs = normalizeBulkSfcs(req.body?.sfcs);
    const target = String(req.body?.targetPallet || '').trim().toUpperCase();
    if (!sfcs.length || !target) return res.status(400).json({ error: 'Masukkan SFC dan palet tujuan.' });
    if (sfcs.length > 5000) return res.status(413).json({ error: 'Maksimal 5.000 SFC per batch.' });
    const targetInfo = await dbExecute('SELECT id FROM pallets WHERE id = ?', [target]);
    if (!targetInfo.rows.length) return res.status(404).json({ error: `Palet tujuan ${target} tidak ditemukan.` });
    const targetCount = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [target]);
    let slots = Math.max(0, 120 - Number(targetCount.rows[0]?.cnt || 0));
    const foundMap = await fetchItemsBySfcs(sfcs);
    const notFound = [], borrowed = [], alreadyThere = [], full = [], moved = [];
    const changes = [];
    for (const sfc of sfcs) {
      const item = foundMap.get(sfc);
      if (!item) { notFound.push(sfc); continue; }
      if (item.status === 'BORROWED') { borrowed.push(sfc); continue; }
      if (item.pallet_id === target) { alreadyThere.push(sfc); continue; }
      if (slots <= 0) { full.push(sfc); continue; }
      changes.push({ sfc, from: item.pallet_id });
      moved.push(sfc);
      slots -= 1;
    }
    for (let i = 0; i < changes.length; i += 100) {
      const chunk = changes.slice(i, i + 100);
      await dbBatch(chunk.map(item => ({
        sql: "UPDATE items SET pallet_id = ?, updated_at = datetime('now', '+7 hours') WHERE sfc = ? AND status = 'IN_PALLET'",
        args: [target, item.sfc]
      })));
      await dbBatch(chunk.map(item => ({
        sql: "INSERT INTO audit_logs (action, sfc, from_pallet, to_pallet, details, created_at) VALUES ('BULK_TRANSFER', ?, ?, ?, 'SFC dipindahkan melalui transfer massal', datetime('now', '+7 hours'))",
        args: [item.sfc, item.from, target]
      })));
    }
    const sourcePallets = [...new Set(changes.map(x => x.from))];
    for (const palletId of sourcePallets) {
      const count = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [palletId]);
      if (Number(count.rows[0]?.cnt || 0) < 120) await dbExecute("UPDATE pallets SET status = 'SHORTAGE' WHERE id = ? AND status = 'FULL'", [palletId]);
    }
    const finalTargetCount = await dbExecute("SELECT COUNT(*) as cnt FROM items WHERE pallet_id = ? AND status = 'IN_PALLET'", [target]);
    if (Number(finalTargetCount.rows[0]?.cnt || 0) >= 120) await dbExecute("UPDATE pallets SET status = 'FULL' WHERE id = ? AND status != 'ACTIVE'", [target]);
    res.json({ requested: sfcs.length, moved: moved.length, notFound: notFound.length, borrowed: borrowed.length, alreadyThere: alreadyThere.length, capacitySkipped: full.length, targetPallet: target, movedSfcs: moved, notFoundSfcs: notFound, borrowedSfcs: borrowed, capacitySkippedSfcs: full });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// 10. Ekspor Excel profesional multi-sheet
app.get('/api/export/:palletId', async (req, res) => {
  try {
    await ensureDB();
    const { palletId } = req.params;
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'Smart Pallet Tracking';
    workbook.created = new Date();
    const filter = palletId === 'ALL' ? '' : ' WHERE p.id = ?';
    const args = palletId === 'ALL' ? [] : [palletId];

    const summary = workbook.addWorksheet('Ringkasan Palet');
    summary.columns = [
      { header: 'Pallet ID', key: 'id', width: 18 }, { header: 'Status', key: 'status', width: 16 },
      { header: 'Baterai Aktif', key: 'active_count', width: 16 }, { header: 'Dipinjam', key: 'borrowed_count', width: 14 },
      { header: 'Dibuat', key: 'created_at', width: 24 }
    ];
    const palletRows = await dbExecute(`SELECT p.id, p.status, p.created_at, COUNT(CASE WHEN i.status='IN_PALLET' THEN 1 END) active_count, COUNT(CASE WHEN i.status='BORROWED' THEN 1 END) borrowed_count FROM pallets p LEFT JOIN items i ON p.id=i.pallet_id${filter} GROUP BY p.id ORDER BY p.id`, args);
    palletRows.rows.forEach(r => summary.addRow(r));

    const detail = workbook.addWorksheet('Detail Seluruh SFC');
    detail.columns = [
      { header: 'No', key: 'no', width: 7 }, { header: 'Pallet ID', key: 'pallet_id', width: 18 },
      { header: 'Nomor SFC', key: 'sfc', width: 28 }, { header: 'Status', key: 'status', width: 18 },
      { header: 'Peminjam / Divisi', key: 'borrowed_by', width: 24 }, { header: 'Waktu Input', key: 'created_at', width: 23 },
      { header: 'Waktu Update', key: 'updated_at', width: 23 }
    ];
    const itemSql = palletId === 'ALL' ? 'SELECT * FROM items ORDER BY pallet_id, id' : 'SELECT * FROM items WHERE pallet_id = ? ORDER BY id';
    const itemRows = await dbExecute(itemSql, args);
    itemRows.rows.forEach((r, i) => detail.addRow({ no: i + 1, ...r, status: r.status === 'IN_PALLET' ? 'Di Dalam Palet' : 'Dipinjam', borrowed_by: r.borrowed_by || '-' }));

    const audit = workbook.addWorksheet('Riwayat & Audit Log');
    audit.columns = [
      { header: 'ID', key: 'id', width: 9 }, { header: 'Aksi', key: 'action', width: 18 },
      { header: 'Nomor SFC', key: 'sfc', width: 28 }, { header: 'Dari Palet', key: 'from_pallet', width: 18 },
      { header: 'Ke Palet', key: 'to_pallet', width: 18 }, { header: 'Keterangan', key: 'details', width: 42 },
      { header: 'Waktu', key: 'created_at', width: 24 }
    ];
    const auditSql = palletId === 'ALL' ? 'SELECT * FROM audit_logs ORDER BY id DESC' : 'SELECT * FROM audit_logs WHERE from_pallet = ? OR to_pallet = ? ORDER BY id DESC';
    const auditArgs = palletId === 'ALL' ? [] : [palletId, palletId];
    const auditRows = await dbExecute(auditSql, auditArgs);
    auditRows.rows.forEach(r => audit.addRow(r));

    workbook.eachSheet(sheet => {
      sheet.views = [{ state: 'frozen', ySplit: 1 }];
      sheet.autoFilter = { from: 'A1', to: { row: 1, column: sheet.columnCount } };
      const header = sheet.getRow(1);
      header.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      header.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
      header.alignment = { vertical: 'middle', horizontal: 'center' };
      header.height = 22;
      sheet.eachRow((row, rowNumber) => { if (rowNumber > 1) row.alignment = { vertical: 'middle' }; });
    });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename=Tracking_${palletId}_MultiSheet.xlsx`);
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// 11. Render Langsung Halaman Web
const htmlPage = String.raw`<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Enterprise Battery Pallet Tracking</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500;700&display=swap" rel="stylesheet">
  <style>
    body { font-family: 'Inter', sans-serif; background-color: #f1f5f9; }
    .mono { font-family: 'JetBrains Mono', monospace; }
    @keyframes overduePulse { 0%,100% { box-shadow: 0 0 0 0 rgba(225,29,72,.08); } 50% { box-shadow: 0 0 0 4px rgba(225,29,72,.18); } }
    .overdue-alert { animation: overduePulse 1.4s ease-in-out infinite; }
    @media print {
      body * { visibility: hidden; }
      #print-area, #print-area * { visibility: visible; }
      #print-area { position: fixed; left: 50%; top: 50%; transform: translate(-50%, -50%); text-align: center; background: white; padding: 20px; }
    }
  </style>
</head>
<body class="text-slate-800 antialiased">

  <div id="toast-container" class="fixed top-5 right-5 z-50 flex flex-col gap-2"></div>

  <nav class="bg-slate-900 text-white shadow-lg sticky top-0 z-40">
    <div class="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
      <div class="flex items-center gap-3">
        <div class="w-9 h-9 rounded-lg bg-blue-600 flex items-center justify-center font-bold text-lg shadow-inner">🔋</div>
        <div>
          <h1 class="font-bold text-lg tracking-tight leading-none">Smart Pallet Tracking</h1>
          <span class="text-xs text-slate-400">Battery Warehouse Management System</span>
        </div>
      </div>

      <div class="flex items-center gap-2 bg-slate-800 p-1 rounded-xl">
        <button onclick="switchTab('operasional')" id="tab-operasional" class="tab-btn bg-blue-600 text-white px-4 py-1.5 rounded-lg text-sm font-medium transition">Operasional</button>
        <button onclick="switchTab('peminjaman')" id="tab-peminjaman" class="tab-btn text-slate-300 hover:text-white px-4 py-1.5 rounded-lg text-sm font-medium transition">Log Peminjaman</button>
        <button onclick="switchTab('pencarian')" id="tab-pencarian" class="tab-btn text-slate-300 hover:text-white px-4 py-1.5 rounded-lg text-sm font-medium transition">Lacak SFC</button>
        <button onclick="switchTab('massal')" id="tab-massal" class="tab-btn text-slate-300 hover:text-white px-4 py-1.5 rounded-lg text-sm font-medium transition">Kelola Massal</button>
      </div>
    </div>
  </nav>

  <main class="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8 space-y-8">

    <div id="db-error-banner" class="hidden bg-rose-50 border border-rose-300 text-rose-800 px-5 py-4 rounded-2xl text-sm">
      <strong class="font-bold block mb-1">⚠️ Koneksi Database Turso Bermasalah:</strong>
      <span id="db-error-text" class="mono text-xs"></span>
    </div>

    <div class="grid grid-cols-1 md:grid-cols-4 gap-4">
      <div class="bg-white p-5 rounded-2xl shadow-sm border border-slate-200/80">
        <p class="text-xs font-semibold uppercase tracking-wider text-slate-400">Palet Aktif Saat Ini</p>
        <p id="stat-active-id" class="text-2xl font-bold text-blue-600 mono mt-1">PLT-0001</p>
      </div>
      <div class="bg-white p-5 rounded-2xl shadow-sm border border-slate-200/80">
        <p class="text-xs font-semibold uppercase tracking-wider text-slate-400">Total Palet Terdaftar</p>
        <p id="stat-total-pallets" class="text-2xl font-bold text-slate-800 mt-1">0</p>
      </div>
      <div class="bg-white p-5 rounded-2xl shadow-sm border border-slate-200/80">
        <p class="text-xs font-semibold uppercase tracking-wider text-slate-400">Total Baterai di Palet</p>
        <p id="stat-total-items" class="text-2xl font-bold text-emerald-600 mt-1">0 Unit</p>
      </div>
      <div class="bg-white p-5 rounded-2xl shadow-sm border border-slate-200/80">
        <p class="text-xs font-semibold uppercase tracking-wider text-slate-400">Sedang Dipinjam Divisi</p>
        <p id="stat-borrowed-items" class="text-2xl font-bold text-amber-600 mt-1">0 Unit</p>
      </div>
    </div>

    <div id="view-operasional" class="space-y-8">
      <div class="grid grid-cols-1 lg:grid-cols-12 gap-6">

        <div class="lg:col-span-7 bg-white rounded-2xl shadow-sm border border-slate-200/80 p-6 space-y-6">
          <div class="flex flex-wrap items-center justify-between gap-4 border-b border-slate-100 pb-4">
            <div>
              <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-blue-100 text-blue-800 mb-1">1A. PALET AKTIF</span>
              <h2 class="text-xl font-bold text-slate-900">ID: <span id="active-pallet-title" class="mono text-blue-600">PLT-0001</span></h2>
            </div>
            <div class="text-right">
              <span class="text-xs text-slate-500 block">Kapasitas Terisi</span>
              <span class="text-2xl font-bold text-slate-900"><span id="active-count" class="text-blue-600">0</span> <span class="text-sm font-normal text-slate-400">/ 120 Unit</span></span>
            </div>
          </div>

          <div class="w-full bg-slate-100 rounded-full h-2.5 overflow-hidden">
            <div id="capacity-bar" class="bg-blue-600 h-2.5 rounded-full transition-all duration-500" style="width: 0%"></div>
          </div>

          <form onsubmit="handleSingleScan(event)" class="flex gap-2">
            <input type="text" id="single-sfc-input" placeholder="Scan atau ketik nomor SFC baterai..." class="flex-1 mono text-sm px-4 py-3 rounded-xl border border-slate-300 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none" autofocus required />
            <button type="submit" class="bg-blue-600 hover:bg-blue-700 text-white font-semibold px-6 py-3 rounded-xl shadow-sm transition">Input SFC</button>
          </form>

          <div id="print-area" class="bg-white border-2 border-dashed border-slate-300 rounded-2xl p-6 flex flex-col items-center justify-center">
            <span class="text-xs font-bold tracking-widest text-slate-400 uppercase mb-3">LABEL BARCODE PALET</span>
            <div id="pallet-barcode-box" class="flex flex-col items-center justify-center min-h-[90px]"></div>
            <p class="text-xs text-slate-500 mt-3">Kapasitas: <span id="barcode-cap-text">0 / 120 Unit</span></p>
          </div>

          <div class="flex flex-wrap gap-3 pt-2">
            <button onclick="createNewPallet()" class="flex-1 bg-amber-500 hover:bg-amber-600 text-white font-semibold py-2.5 px-4 rounded-xl shadow-sm transition text-sm">
              + Tutup & Buat Palet Baru
            </button>
            <button onclick="window.print()" class="bg-slate-800 hover:bg-slate-900 text-white font-semibold py-2.5 px-5 rounded-xl shadow-sm transition text-sm">
              🖨️ Cetak Label Barcode
            </button>
          </div>
        </div>

        <div class="lg:col-span-5 space-y-6">
          <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-6 space-y-4">
            <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-amber-100 text-amber-800">2. PEMINJAMAN / KELUAR</span>
            <h3 class="text-base font-bold text-slate-900">Catat Baterai Keluar ke Divisi Lain</h3>
            <form onsubmit="handleBorrow(event)" class="space-y-3">
              <textarea id="borrow-sfc-list" rows="4" placeholder="Scan banyak SFC (scanner mengirim Enter setelah tiap barcode) atau paste daftar. Satu SFC per baris." class="w-full mono text-sm px-4 py-3 rounded-xl border border-slate-300 focus:ring-2 focus:ring-amber-500 outline-none" required></textarea>
              <div class="text-xs text-slate-500">Hingga 5.000 kode per proses. Duplikat otomatis disatukan.</div>
              <input type="text" id="borrow-div" placeholder="Nama Divisi / PIC (misal: QC / R&D)" class="w-full text-sm px-4 py-2.5 rounded-xl border border-slate-300 focus:ring-2 focus:ring-amber-500 outline-none" required />
              <button id="borrow-submit-btn" type="submit" class="w-full bg-amber-500 hover:bg-amber-600 text-white font-semibold py-2.5 rounded-xl shadow-sm transition text-sm">Proses Semua Peminjaman</button>
              <div id="borrow-result" class="hidden text-xs rounded-lg bg-slate-50 border border-slate-200 p-3" aria-live="polite"></div>
            </form>
          </div>

          <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-6 space-y-4">
            <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-emerald-100 text-emerald-800">3. SCAN BARCODE PALET</span>
            <h3 class="text-base font-bold text-slate-900">Lihat Isi & Auto-Download Excel</h3>
            <form onsubmit="handlePalletScan(event)" class="flex gap-2">
              <input type="text" id="scan-pallet-input" placeholder="Scan Barcode Palet (PLT-0001)..." class="flex-1 mono text-sm px-4 py-2.5 rounded-xl border border-slate-300 focus:ring-2 focus:ring-emerald-500 outline-none" required />
              <button type="submit" class="bg-emerald-600 hover:bg-emerald-700 text-white font-semibold px-4 py-2.5 rounded-xl shadow-sm transition text-sm">Cek</button>
            </form>
            <label class="flex items-center gap-2 text-xs text-slate-600 cursor-pointer">
              <input type="checkbox" id="auto-download-check" checked class="rounded text-blue-600 focus:ring-blue-500" />
              Otomatis unduh file Excel (.xlsx) saat barcode palet di-scan
            </label>
          </div>
        </div>
      </div>

      <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-6 space-y-4">
        <div class="flex flex-wrap items-center justify-between gap-2">
          <div>
            <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-indigo-100 text-indigo-800">1B. INPUT MASSAL (Hingga 5.000 SFC / proses)</span>
            <h3 class="text-base font-bold text-slate-900 mt-1">Scan beruntun, upload .txt, atau paste daftar SFC</h3>
          </div>
          <input type="file" id="txt-file-input" accept=".txt" onchange="loadTxtFile(event)" class="text-xs text-slate-500 file:mr-3 file:py-2 file:px-4 file:rounded-xl file:border-0 file:text-xs file:font-semibold file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100" />
        </div>
        <textarea id="bulk-sfc-text" rows="4" placeholder="Scan barcode beruntun (scanner mengirim Enter/baris baru) atau paste ratusan SFC sekaligus. Satu SFC per baris." class="w-full mono text-sm p-4 rounded-xl border border-slate-300 focus:ring-2 focus:ring-indigo-500 outline-none"></textarea>
        <button id="bulk-submit-btn" onclick="handleBulkSubmit()" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold px-6 py-2.5 rounded-xl shadow-sm transition text-sm">
          Proses Semua SFC ke Palet Aktif
        </button>\n        <div id="bulk-result" class="text-xs text-slate-500" aria-live="polite"></div>
      </div>

      <div class="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-6">
          <h3 class="text-lg font-bold text-slate-900">Analitik Produksi Harian</h3>
          <p class="text-xs text-slate-500 mb-4">Jumlah baterai masuk per hari (7 hari terakhir)</p>
          <div id="production-chart" class="w-full overflow-hidden"><p class="text-sm text-slate-400">Memuat grafik...</p></div>
        </div>
        <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-6">
          <h3 class="text-lg font-bold text-slate-900">Peminjaman Overdue</h3>
          <p class="text-xs text-slate-500 mb-4">Baterai yang dipinjam lebih dari 3 hari</p>
          <div id="overdue-list" class="space-y-2"><p class="text-sm text-slate-400">Memuat data...</p></div>
        </div>
      </div>

      <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-6 space-y-4">
        <div class="flex flex-wrap items-center justify-between gap-4">
          <div>
            <h3 class="text-lg font-bold text-slate-900">4. Monitoring Status Semua Palet</h3>
            <p class="text-xs text-slate-500">Klik "Edit / Lihat Isi" untuk koreksi SFC, transfer item, atau menghapus data</p>
          </div>
          <a href="/api/export/ALL" class="bg-emerald-600 hover:bg-emerald-700 text-white font-semibold px-4 py-2.5 rounded-xl shadow-sm transition text-sm">
            📥 Ekspor Semua Palet (.xlsx)
          </a>
        </div>

        <div class="overflow-x-auto">
          <table class="w-full text-left border-collapse">
            <thead>
              <tr class="border-b border-slate-200 text-xs font-semibold uppercase text-slate-500 bg-slate-50">
                <th class="py-3 px-4 rounded-tl-xl">Pallet ID</th>
                <th class="py-3 px-4">Baterai Aktif</th>
                <th class="py-3 px-4">Dipinjam</th>
                <th class="py-3 px-4">Status</th>
                <th class="py-3 px-4">Waktu Dibuat</th>
                <th class="py-3 px-4 rounded-tr-xl text-right">Aksi</th>
              </tr>
            </thead>
            <tbody id="pallets-table-body" class="divide-y divide-slate-100 text-sm"></tbody>
          </table>
        </div>
      </div>
    </div>

    <div id="view-peminjaman" class="hidden space-y-6">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-6 space-y-4">
        <div>
          <h3 class="text-lg font-bold text-slate-900">Daftar Baterai Sedang Dipinjam Divisi Lain</h3>
          <p class="text-xs text-slate-500">Klik "Kembalikan" jika baterai sudah kembali ke dalam palet</p>
        </div>
        <div class="rounded-2xl border border-blue-100 bg-gradient-to-br from-blue-50 via-white to-indigo-50 p-4 md:p-5 space-y-3">
          <div class="flex flex-wrap items-start justify-between gap-2">
            <div><h4 class="font-bold text-slate-900">Kelola Banyak SFC yang Dipinjam</h4><p class="text-xs text-slate-500 mt-1">Tempel hasil scan barcode (Enter/baris baru) atau unggah file TXT/CSV. Maksimal 1.000 SFC per batch.</p></div>
            <span class="text-xs font-semibold rounded-full bg-blue-100 text-blue-700 px-3 py-1">Bulk return & delete</span>
          </div>
          <textarea id="borrowed-bulk-input" rows="4" oninput="updateBorrowedBulkCount()" placeholder="Scan/paste nomor SFC di sini...&#10;Satu nomor per baris atau dipisahkan spasi/koma" class="w-full mono text-sm px-4 py-3 rounded-xl border border-slate-200 bg-white focus:ring-2 focus:ring-blue-500 outline-none"></textarea>
          <div class="flex flex-wrap items-center justify-between gap-2">
            <div class="flex flex-wrap items-center gap-2">
              <label class="cursor-pointer inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50">📄 Upload TXT/CSV<input id="borrowed-bulk-file" type="file" accept=".txt,.csv,text/plain,text/csv" onchange="loadBorrowedBulkFile(event)" class="hidden"></label>
              <button type="button" onclick="clearBorrowedBulkInput()" class="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-50">Bersihkan</button>
            </div>
            <span id="borrowed-bulk-count" class="text-xs font-semibold text-blue-700">0 SFC unik</span>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-3 gap-2">
            <button type="button" id="borrowed-bulk-search-btn" onclick="runBorrowedBulk('search')" class="rounded-xl bg-slate-800 hover:bg-slate-900 text-white font-semibold text-sm py-3">🔎 Periksa SFC</button>
            <button type="button" id="borrowed-bulk-return-btn" onclick="runBorrowedBulk('return')" class="rounded-xl bg-blue-600 hover:bg-blue-700 text-white font-semibold text-sm py-3">↩ Kembalikan ke Palet Asal</button>
            <button type="button" id="borrowed-bulk-delete-btn" onclick="runBorrowedBulk('delete')" class="rounded-xl bg-rose-600 hover:bg-rose-700 text-white font-semibold text-sm py-3">🗑 Hapus Massal</button>
          </div>
          <div id="borrowed-bulk-progress-wrap" class="hidden space-y-1"><div class="flex justify-between text-xs text-slate-500"><span id="borrowed-bulk-progress-label">Memproses...</span><span id="borrowed-bulk-progress-pct">0%</span></div><div class="h-2 rounded-full bg-slate-200 overflow-hidden"><div id="borrowed-bulk-progress-bar" class="h-full bg-blue-600 rounded-full" style="width:0%"></div></div></div>
          <div id="borrowed-bulk-summary" class="hidden grid grid-cols-2 md:grid-cols-4 gap-2"></div>
          <div id="borrowed-bulk-results" class="hidden rounded-xl border border-slate-200 bg-white overflow-hidden"><div class="px-3 py-2 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2"><span id="borrowed-bulk-note" class="text-xs text-slate-600"></span><button type="button" onclick="exportBorrowedBulkResults()" class="text-xs font-semibold text-blue-700 hover:text-blue-900">⬇ Ekspor CSV</button></div><div class="max-h-64 overflow-auto"><table class="w-full text-left text-xs"><thead class="sticky top-0 bg-slate-50 text-slate-500"><tr><th class="p-2">Nomor SFC</th><th class="p-2">Asal Palet</th><th class="p-2">Hasil</th></tr></thead><tbody id="borrowed-bulk-results-body" class="divide-y divide-slate-100"></tbody></table></div></div>
        </div>
        <div class="flex flex-wrap items-center justify-between gap-2"><p class="text-xs text-slate-500">Daftar aktif di bawah tetap menyediakan pengembalian satu per satu.</p><span id="borrowed-total-count" class="text-xs font-semibold text-slate-500"></span></div>
        <div class="overflow-x-auto">
          <table class="w-full text-left border-collapse">
            <thead>
              <tr class="border-b border-slate-200 text-xs font-semibold uppercase text-slate-500 bg-slate-50">
                <th class="py-3 px-4">Nomor SFC</th>
                <th class="py-3 px-4">Asal Palet</th>
                <th class="py-3 px-4">Peminjam / Divisi</th>
                <th class="py-3 px-4">Waktu Keluar</th>
                <th class="py-3 px-4 text-right">Aksi</th>
              </tr>
            </thead>
            <tbody id="borrowed-table-body" class="divide-y divide-slate-100 text-sm"></tbody>
          </table>
        </div>
      </div>
    </div>

    <div id="view-pencarian" class="hidden space-y-6">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200/80 p-6 space-y-4 max-w-3xl mx-auto">
        <h3 class="text-lg font-bold text-slate-900">Pencarian Cepat Nomor SFC</h3>
        <p class="text-xs text-slate-500">Ketik sebagian atau seluruh nomor SFC untuk mengetahui lokasi palet dan statusnya</p>
        <input type="text" id="global-search-input" onkeyup="searchSFC(this.value)" placeholder="Masukkan nomor SFC (misal: SFC261126...)" class="w-full mono text-sm px-4 py-3 rounded-xl border border-slate-300 focus:ring-2 focus:ring-blue-500 outline-none" />
        <div id="search-results" class="divide-y divide-slate-100 pt-2"></div>
      </div>
    </div>

    <div id="view-massal" class="hidden space-y-6">
      <div class="rounded-3xl bg-gradient-to-r from-slate-950 via-blue-950 to-indigo-900 p-6 md:p-8 text-white shadow-lg">
        <div class="flex flex-wrap items-start justify-between gap-4">
          <div><span class="text-xs font-semibold uppercase tracking-[.18em] text-blue-200">Enterprise tools</span><h2 class="text-2xl md:text-3xl font-bold mt-2">Pusat Kelola Multi-SFC</h2><p class="text-sm text-blue-100/80 mt-2 max-w-2xl">Cari, hapus, dan pindahkan banyak baterai dalam satu alur. Tempel daftar barcode atau unggah file TXT/CSV.</p></div>
          <div class="rounded-2xl bg-white/10 border border-white/15 px-4 py-3"><div class="text-xs text-blue-100">Mode pemrosesan</div><div class="font-bold">Batch aman database</div></div>
        </div>
      </div>
      <div class="grid grid-cols-1 xl:grid-cols-5 gap-6">
        <div class="xl:col-span-2 bg-white rounded-2xl border border-slate-200 shadow-sm p-6 space-y-4">
          <div><h3 class="font-bold text-slate-900">Pengaturan operasi</h3><p class="text-xs text-slate-500 mt-1">Pilih tindakan yang akan dilakukan pada daftar SFC.</p></div>
          <label class="block text-xs font-semibold text-slate-600">Jenis operasi</label>
          <select id="multi-operation" onchange="updateBulkOperationUI()" class="w-full rounded-xl border border-slate-300 px-3 py-3 text-sm focus:ring-2 focus:ring-blue-500 outline-none">
            <option value="search">🔎 Pencarian banyak SFC</option><option value="delete">🗑️ Hapus banyak SFC</option><option value="transfer">↗️ Pindahkan ke palet tujuan</option>
          </select>
          <div id="multi-target-wrap" class="hidden space-y-1"><label class="block text-xs font-semibold text-slate-600">ID palet tujuan</label><input id="multi-target-pallet" type="text" placeholder="Contoh: PLT-0002" class="w-full mono rounded-xl border border-slate-300 px-3 py-3 text-sm uppercase focus:ring-2 focus:ring-indigo-500 outline-none"/><p class="text-xs text-slate-400">Palet tujuan harus sudah terdaftar. Kapasitas maksimal 120 SFC aktif.</p></div>
          <div class="rounded-xl border border-blue-100 bg-blue-50 p-3 text-xs text-blue-900"><strong>Tips:</strong> Scanner barcode umumnya mengirim Enter. Setiap SFC dapat dipisahkan dengan baris baru, spasi, koma, titik koma, atau tab.</div>
          <div class="space-y-1"><label class="block text-xs font-semibold text-slate-600">Upload daftar SFC (.TXT / .CSV)</label><input id="multi-sfc-file" type="file" accept=".txt,.csv,text/plain,text/csv" onchange="loadMultiSfcFile(event)" class="w-full text-xs file:mr-3 file:rounded-lg file:border-0 file:bg-slate-100 file:px-3 file:py-2 file:font-semibold file:text-slate-700"/></div>
          <button id="multi-run-btn" onclick="runMultiSfcOperation()" class="w-full rounded-xl bg-blue-600 hover:bg-blue-700 text-white font-semibold py-3 shadow-sm transition">Jalankan Operasi</button>
          <div id="multi-progress-wrap" class="hidden space-y-2"><div class="flex justify-between text-xs text-slate-500"><span id="multi-progress-label">Menyiapkan...</span><span id="multi-progress-value">0%</span></div><div class="h-2 rounded-full bg-slate-100 overflow-hidden"><div id="multi-progress-bar" class="h-full bg-blue-600 rounded-full" style="width:0%"></div></div></div>
          <p class="text-[11px] leading-relaxed text-slate-400">Data diproses berurutan per batch hingga 1.000 SFC per permintaan. Untuk daftar sangat besar, unggah file berukuran wajar dan biarkan tab tetap terbuka sampai selesai.</p>
        </div>
        <div class="xl:col-span-3 bg-white rounded-2xl border border-slate-200 shadow-sm p-6 space-y-4">
          <div class="flex flex-wrap items-center justify-between gap-2"><div><h3 class="font-bold text-slate-900">Daftar nomor SFC</h3><p class="text-xs text-slate-500">Paste banyak nomor sekaligus di bawah ini.</p></div><span id="multi-input-count" class="rounded-full bg-slate-100 px-3 py-1 text-xs font-semibold text-slate-600">0 SFC</span></div>
          <textarea id="multi-sfc-input" oninput="updateMultiInputCount()" rows="13" placeholder="001CBLU200000NGC99997348&#10;001CBLU200000NGC99887725&#10;001CBLU200000NGC99790057&#10;&#10;Tempel ratusan atau ribuan nomor SFC di sini..." class="w-full mono text-sm leading-6 rounded-xl border border-slate-300 p-4 focus:ring-2 focus:ring-blue-500 outline-none"></textarea>
          <div class="flex flex-wrap items-center justify-between gap-2"><span class="text-xs text-slate-400">Duplikat otomatis disatukan sebelum diproses.</span><button onclick="clearMultiSfcInput()" class="text-xs font-semibold text-slate-500 hover:text-rose-600">Bersihkan daftar</button></div>
          <div id="multi-summary" class="hidden grid grid-cols-2 md:grid-cols-4 gap-3"></div>
          <div id="multi-results" class="hidden space-y-2"><div class="flex items-center justify-between gap-2"><h4 class="text-sm font-bold text-slate-800">Hasil operasi</h4><button id="multi-export-btn" onclick="exportMultiResults()" class="text-xs font-semibold text-blue-600 hover:text-blue-800">Unduh hasil CSV</button></div><div class="max-h-80 overflow-auto border border-slate-200 rounded-xl"><table class="w-full text-left text-xs"><thead class="sticky top-0 bg-slate-50 text-slate-500"><tr><th class="p-3">Nomor SFC</th><th class="p-3">Lokasi Palet</th><th class="p-3">Status / Hasil</th></tr></thead><tbody id="multi-results-body" class="divide-y divide-slate-100"></tbody></table></div><p id="multi-results-note" class="text-[11px] text-slate-400"></p></div>
        </div>
      </div>
    </div>

  </main>

  <div id="pallet-modal" class="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 hidden items-center justify-center p-4">
    <div class="bg-white rounded-2xl shadow-2xl max-w-2xl w-full max-h-[85vh] flex flex-col overflow-hidden">
      <div class="px-6 py-4 border-b border-slate-100 flex items-center justify-between bg-slate-50">
        <div>
          <h3 class="font-bold text-lg text-slate-900">Detail & Edit Isi Palet <span id="modal-pallet-id" class="mono text-blue-600"></span></h3>
          <p class="text-xs text-slate-500">Koreksi nomor, pilih beberapa SFC untuk transfer, atau hapus data</p>
        </div>
        <button onclick="closeModal()" class="text-slate-400 hover:text-slate-700 text-2xl font-bold leading-none">&times;</button>
      </div>

      <div class="p-6 overflow-y-auto flex-1 space-y-4">
        <div class="flex flex-wrap items-center gap-2 bg-indigo-50 p-3 rounded-xl border border-indigo-100">
          <label class="text-xs font-semibold text-slate-700">Palet tujuan</label>
          <input id="transfer-target" type="text" placeholder="PLT-0002" class="mono text-sm px-3 py-2 rounded-lg border border-slate-300 w-32" />
          <button onclick="transferSelected()" class="bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold px-4 py-2 rounded-lg">Pindahkan SFC Terpilih</button>
          <span id="transfer-selection-count" class="text-xs text-slate-500">0 dipilih</span>
        </div>
        <div class="flex flex-wrap items-center justify-between gap-4 bg-white p-4 rounded-xl border border-slate-200">
          <div id="modal-barcode-box" class="flex flex-col items-center"></div>
          <button id="modal-delete-pallet-btn" class="bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold px-4 py-2.5 rounded-xl shadow-sm transition">
            🗑️ Hapus Palet Ini Permanen
          </button>
        </div>

        <div class="space-y-2">
          <div class="flex flex-wrap items-center justify-between gap-3">
            <div><h4 class="text-sm font-bold text-slate-800">Daftar SFC dalam Palet</h4><p id="modal-items-summary" class="text-xs text-slate-500">Memuat data SFC...</p></div>
            <button type="button" onclick="clearModalSearch()" class="text-xs font-semibold text-slate-500 hover:text-blue-600">Reset pencarian</button>
          </div>
          <div class="relative">
            <input id="modal-sfc-search" type="search" oninput="filterModalItems(this.value)" placeholder="Cari nomor SFC, status, atau nama peminjam..." autocomplete="off" class="w-full mono text-sm pl-10 pr-4 py-3 rounded-xl border border-slate-300 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none" />
            <span class="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400">⌕</span>
          </div>
          <div class="overflow-x-auto border border-slate-200 rounded-xl">
            <table class="w-full text-left border-collapse text-sm">
              <thead class="bg-slate-50 sticky top-0"><tr class="border-b border-slate-200 text-xs uppercase text-slate-400">
                <th class="py-2 px-3"><input type="checkbox" id="select-all-modal" onchange="toggleAllModalItems(this.checked)" title="Pilih semua hasil pencarian" /></th>
                <th class="py-2 px-3">No</th><th class="py-2 px-3">Nomor SFC</th><th class="py-2 px-3">Status</th><th class="py-2 px-3 text-right">Aksi</th>
              </tr></thead>
              <tbody id="modal-items-body" class="divide-y divide-slate-100"></tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  </div>

  <script>
    let currentActivePalletId = 'PLT-0001';
    let modalItems = [];
    let selectedModalSfcs = new Set();
    let modalSearchQuery = '';

    const CODE128_PATTERNS = [
      "11011001100","11001101100","11001100110","10010011000","10010001100","10001001100","10011001000","10011000100","10001100100","11001001000",
      "11001000100","11000100100","10110011100","10011011100","10011001110","10111001100","10011101100","10011100110","11001110010","11001011100",
      "11001001110","11011100100","11001110100","11101101110","11101001100","11100101100","11100100110","11101100100","11100110100","11100110010",
      "11011011000","11011000110","11000110110","10100011000","10001011000","10001000110","10110001000","10001101000","10001100010","11010001000",
      "11000101000","11000100010","10110111000","10110001110","10001101110","10111011000","10111000110","10001110110","11101110110","11010001110",
      "11000101110","11011101000","11011100010","11011101110","11101011000","11101000110","11100010110","11101101000","11101100010","11100011010",
      "11101111010","11001000010","11110001010","10100110000","10100001100","10010110000","10010000110","10000101100","10000100110","10110010000",
      "10110000100","10011010000","10011000010","10000110100","10000110010","11000010010","11001010000","11110111010","11000010100","10001111010",
      "10100111100","10010111100","10010011110","10111100100","10011110100","10011110010","11110100100","11110010100","11110010010","11011011110",
      "11011110110","11110110110","10101111000","10100011110","10001011110","10111101000","10111100010","11110101000","11110100010","10111011110",
      "10111101110","11101011110","11110101110","11010000100","11010010000","11010011100","1100011101011"
    ];

    function renderBarcode(containerId, text, barHeight = 68, barWidth = 2.2) {
      const container = document.getElementById(containerId);
      if (!container) return;

      const str = String(text || 'PLT-0001');
      let codes = [104];
      let checksum = 104;

      for (let i = 0; i < str.length; i++) {
        const code = str.charCodeAt(i) - 32;
        if (code >= 0 && code <= 95) {
          codes.push(code);
          checksum += code * (i + 1);
        }
      }
      codes.push(checksum % 103);
      codes.push(106);

      let binary = '';
      codes.forEach(c => { binary += CODE128_PATTERNS[c] || ''; });

      const quietZone = 10;
      const totalModules = binary.length + quietZone * 2;
      const svgWidth = Math.round(totalModules * barWidth);
      const svgHeight = barHeight + 26;

      let rects = '';
      for (let i = 0; i < binary.length; i++) {
        if (binary[i] === '1') {
          const x = ((i + quietZone) * barWidth).toFixed(2);
          rects += '<rect x="' + x + '" y="4" width="' + barWidth + '" height="' + barHeight + '" fill="#0f172a"/>';
        }
      }

      container.innerHTML =
        '<svg xmlns="http://www.w3.org/2000/svg" width="' + svgWidth + '" height="' + svgHeight + '" viewBox="0 0 ' + svgWidth + ' ' + svgHeight + '" class="max-w-full h-auto bg-white rounded">' +
          '<rect width="100%" height="100%" fill="#ffffff"/>' +
          rects +
          '<text x="50%" y="' + (barHeight + 21) + '" text-anchor="middle" font-family="JetBrains Mono, monospace" font-size="14" font-weight="700" fill="#0f172a">' + str + '</text>' +
        '</svg>';
    }

    function showToast(message, type = 'success') {
      const container = document.getElementById('toast-container');
      const toast = document.createElement('div');
      const bg = type === 'error' ? 'bg-rose-600' : 'bg-slate-900';
      toast.className = bg + ' text-white px-5 py-3 rounded-xl shadow-lg text-sm font-medium transition-all duration-300';
      toast.textContent = message;
      container.appendChild(toast);
      setTimeout(() => toast.remove(), 4500);
    }

    function switchTab(tabName) {
      ['operasional', 'peminjaman', 'pencarian', 'massal'].forEach(t => {
        document.getElementById('view-' + t).classList.add('hidden');
        document.getElementById('tab-' + t).classList.remove('bg-blue-600', 'text-white');
        document.getElementById('tab-' + t).classList.add('text-slate-300');
      });
      document.getElementById('view-' + tabName).classList.remove('hidden');
      document.getElementById('tab-' + tabName).classList.add('bg-blue-600', 'text-white');
      document.getElementById('tab-' + tabName).classList.remove('text-slate-300');
    }

    async function loadDashboard() {
  
    let multiResultRows = [];
    function parseMultiSfcList(raw) {
      return [...new Set(String(raw || '').toUpperCase().split(/[\s,;]+/).map(v => v.trim()).filter(Boolean))];
    }
    function updateMultiInputCount() {
      const count = parseMultiSfcList(document.getElementById('multi-sfc-input').value).length;
      document.getElementById('multi-input-count').textContent = count.toLocaleString('id-ID') + ' SFC unik';
    }
    function clearMultiSfcInput() {
      document.getElementById('multi-sfc-input').value = '';
      document.getElementById('multi-sfc-file').value = '';
      updateMultiInputCount();
    }
    function loadMultiSfcFile(event) {
      const file = event.target.files && event.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = e => {
        const input = document.getElementById('multi-sfc-input');
        input.value = (input.value.trim() ? input.value.trim() + '\n' : '') + String(e.target.result || '');
        updateMultiInputCount();
        showToast(file.name + ' berhasil dimuat.');
      };
      reader.onerror = () => showToast('File tidak dapat dibaca.', 'error');
      reader.readAsText(file);
    }
    function updateBulkOperationUI() {
      const op = document.getElementById('multi-operation').value;
      document.getElementById('multi-target-wrap').classList.toggle('hidden', op !== 'transfer');
      const btn = document.getElementById('multi-run-btn');
      btn.textContent = op === 'search' ? '🔎 Cari Semua SFC' : op === 'delete' ? '🗑️ Hapus Semua SFC Terpilih' : '↗️ Pindahkan Semua SFC';
      btn.className = 'w-full rounded-xl text-white font-semibold py-3 shadow-sm transition ' + (op === 'delete' ? 'bg-rose-600 hover:bg-rose-700' : op === 'transfer' ? 'bg-indigo-600 hover:bg-indigo-700' : 'bg-blue-600 hover:bg-blue-700');
    }
    function setMultiProgress(done, total) {
      const wrap = document.getElementById('multi-progress-wrap');
      wrap.classList.remove('hidden');
      const pct = total ? Math.min(100, Math.round(done / total * 100)) : 0;
      document.getElementById('multi-progress-label').textContent = done.toLocaleString('id-ID') + ' / ' + total.toLocaleString('id-ID') + ' SFC diproses';
      document.getElementById('multi-progress-value').textContent = pct + '%';
      document.getElementById('multi-progress-bar').style.width = pct + '%';
    }
    function renderMultiResults(rows, note) {
      multiResultRows = rows || [];
      const wrap = document.getElementById('multi-results');
      const body = document.getElementById('multi-results-body');
      wrap.classList.remove('hidden');
      body.innerHTML = multiResultRows.slice(0, 300).map(row => '<tr><td class="p-3 mono font-semibold">' + escapeHtml(row.sfc || '') + '</td><td class="p-3">' + escapeHtml(row.pallet_id || row.targetPallet || '-') + '</td><td class="p-3">' + escapeHtml(row.result || (row.status === 'BORROWED' ? 'Dipinjam: ' + (row.borrowed_by || '-') : row.status === 'IN_PALLET' ? 'Di Palet' : row.status || '-')) + '</td></tr>').join('');
      if (!multiResultRows.length) body.innerHTML = '<tr><td colspan="3" class="p-4 text-center text-slate-400">Tidak ada data hasil untuk ditampilkan.</td></tr>';
      document.getElementById('multi-results-note').textContent = note + (multiResultRows.length > 300 ? ' Tampilan dibatasi 300 baris pertama; file CSV memuat seluruh hasil yang dikumpulkan.' : '');
      document.getElementById('multi-export-btn').classList.toggle('hidden', !multiResultRows.length);
    }
    function escapeHtml(value) {
      return String(value).replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
    }
    function showMultiSummary(cards) {
      const el = document.getElementById('multi-summary');
      el.classList.remove('hidden');
      el.innerHTML = cards.map(card => '<div class="rounded-xl border border-slate-200 bg-slate-50 p-3"><div class="text-[11px] text-slate-500">' + escapeHtml(card.label) + '</div><div class="text-xl font-bold text-slate-900 mt-1">' + Number(card.value || 0).toLocaleString('id-ID') + '</div></div>').join('');
    }
    async function runMultiSfcOperation() {
      const sfcs = parseMultiSfcList(document.getElementById('multi-sfc-input').value);
      const op = document.getElementById('multi-operation').value;
      const targetPallet = document.getElementById('multi-target-pallet').value.trim().toUpperCase();
      if (!sfcs.length) return showToast('Masukkan atau unggah daftar SFC terlebih dahulu.', 'error');
      if (op === 'transfer' && !targetPallet) return showToast('Isi ID palet tujuan terlebih dahulu.', 'error');
      if (op === 'delete' && !confirm('PERINGATAN: Anda akan menghapus ' + sfcs.length.toLocaleString('id-ID') + ' nomor SFC dari database. Riwayat audit akan disimpan. Lanjutkan?')) return;
      if (op === 'delete' && prompt('Ketik HAPUS untuk mengonfirmasi penghapusan massal:') !== 'HAPUS') return showToast('Penghapusan dibatalkan.');
      if (op === 'transfer' && !confirm('Pindahkan SFC yang memenuhi syarat ke ' + targetPallet + '? Palet tujuan memiliki kapasitas maksimum 120 unit aktif.')) return;
      const btn = document.getElementById('multi-run-btn');
      btn.disabled = true; btn.classList.add('opacity-60');
      document.getElementById('multi-summary').classList.add('hidden');
      document.getElementById('multi-results').classList.add('hidden');
      document.getElementById('multi-progress-wrap').classList.remove('hidden');
      const totals = { found:0, notFound:0, deleted:0, moved:0, borrowed:0, alreadyThere:0, capacitySkipped:0 };
      const rows = [];
      try {
        const endpoint = op === 'search' ? '/api/items/bulk-search' : op === 'delete' ? '/api/items/bulk-delete' : '/api/items/bulk-transfer';
        const chunkSize = 1000;
        for (let i = 0; i < sfcs.length; i += chunkSize) {
          const chunk = sfcs.slice(i, i + chunkSize);
          const response = await fetch(endpoint, { method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({ sfcs:chunk, targetPallet }) });
          const data = await response.json();
          if (!response.ok) throw new Error(data.error || 'Operasi batch gagal.');
          if (op === 'search') {
            totals.found += data.found; totals.notFound += data.notFound;
            data.items.forEach(item => rows.push({ sfc:item.sfc, pallet_id:item.pallet_id, status:item.status, borrowed_by:item.borrowed_by }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
          } else if (op === 'delete') {
            totals.deleted += data.deleted; totals.notFound += data.notFound;
            (data.deletedItems || []).forEach(item => rows.push({ sfc:item.sfc, pallet_id:item.pallet_id, result:'Berhasil dihapus' }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
          } else {
            totals.moved += data.moved; totals.notFound += data.notFound; totals.borrowed += data.borrowed; totals.alreadyThere += data.alreadyThere; totals.capacitySkipped += data.capacitySkipped;
            (data.movedSfcs || []).forEach(sfc => rows.push({ sfc, pallet_id:targetPallet, result:'Berhasil dipindahkan' }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
            data.borrowedSfcs.forEach(sfc => rows.push({ sfc, result:'Sedang dipinjam - tidak dipindahkan' }));
            data.capacitySkippedSfcs.forEach(sfc => rows.push({ sfc, result:'Kapasitas palet tujuan penuh' }));
          }
          setMultiProgress(Math.min(i + chunk.length, sfcs.length), sfcs.length);
        }
        if (op === 'search') {
          const foundRows = rows.filter(r => r.pallet_id);
          showMultiSummary([{label:'SFC diminta',value:sfcs.length},{label:'Ditemukan',value:totals.found},{label:'Tidak ditemukan',value:totals.notFound},{label:'Hasil',value:rows.length}]);
          renderMultiResults(foundRows.concat(rows.filter(r => !r.pallet_id)), 'Pencarian selesai.');
        } else if (op === 'delete') {
          showMultiSummary([{label:'SFC diminta',value:sfcs.length},{label:'Berhasil dihapus',value:totals.deleted},{label:'Tidak ditemukan',value:totals.notFound}]);
          renderMultiResults(rows, 'Penghapusan selesai. Data yang dihapus tercatat di audit log.');
        } else {
          showMultiSummary([{label:'SFC diminta',value:sfcs.length},{label:'Berhasil dipindahkan',value:totals.moved},{label:'Sedang dipinjam',value:totals.borrowed},{label:'Tidak dipindahkan',value:totals.notFound + totals.alreadyThere + totals.capacitySkipped}]);
          renderMultiResults(rows, 'Transfer selesai ke ' + targetPallet + '. SFC yang sudah berada di palet tujuan tidak dipindahkan ulang.');
        }
        showToast('Operasi selesai untuk ' + sfcs.length.toLocaleString('id-ID') + ' SFC.');
        loadDashboard();
      } catch (err) {
        showToast('Operasi terhenti: ' + err.message + '. Jalankan kembali untuk sisa data yang belum diproses.', 'error');
      } finally {
        btn.disabled = false; btn.classList.remove('opacity-60');
      }
    }
    function exportMultiResults() {
      if (!multiResultRows.length) return;
      const columns = ['sfc','pallet_id','status','borrowed_by','result'];
      const csv = [columns.join(','), ...multiResultRows.map(row => columns.map(key => '"' + String(row[key] ?? '').replace(/"/g,'""') + '"').join(','))].join('\r\n');
      const blob = new Blob(['\uFEFF' + csv], {type:'text/csv;charset=utf-8;'});
      const url = URL.createObjectURL(blob); const a = document.createElement('a');
      a.href = url; a.download = 'hasil_multi_sfc_' + new Date().toISOString().slice(0,10) + '.csv'; a.click(); URL.revokeObjectURL(url);
    }

    updateBulkOperationUI();
    renderBarcode('pallet-barcode-box', currentActivePalletId, 72, 2.3);

      try {
        const res = await fetch('/api/dashboard');
        const text = await res.text();
        let data;
        try {
          data = JSON.parse(text);
        } catch (e) {
          throw new Error('Server crash: ' + text.slice(0, 120));
        }

        if (!res.ok) {
          const banner = document.getElementById('db-error-banner');
          const errText = document.getElementById('db-error-text');
          banner.classList.remove('hidden');
          errText.textContent = data.error || 'Server Error 500';
          return;
        }

        document.getElementById('db-error-banner').classList.add('hidden');
        if (!data || !data.activePallet) return;

        currentActivePalletId = data.activePallet.id;
        const activeCount = Number(data.activePallet.active_count || 0);

        document.getElementById('stat-active-id').textContent = currentActivePalletId;
        document.getElementById('active-pallet-title').textContent = currentActivePalletId;
        document.getElementById('active-count').textContent = activeCount;
        document.getElementById('barcode-cap-text').textContent = activeCount + ' / 120 Unit';

        const percent = Math.min(100, Math.round((activeCount / 120) * 100));
        document.getElementById('capacity-bar').style.width = percent + '%';

    
    let multiResultRows = [];
    function parseMultiSfcList(raw) {
      return [...new Set(String(raw || '').toUpperCase().split(/[\s,;]+/).map(v => v.trim()).filter(Boolean))];
    }
    function updateMultiInputCount() {
      const count = parseMultiSfcList(document.getElementById('multi-sfc-input').value).length;
      document.getElementById('multi-input-count').textContent = count.toLocaleString('id-ID') + ' SFC unik';
    }
    function clearMultiSfcInput() {
      document.getElementById('multi-sfc-input').value = '';
      document.getElementById('multi-sfc-file').value = '';
      updateMultiInputCount();
    }
    function loadMultiSfcFile(event) {
      const file = event.target.files && event.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = e => {
        const input = document.getElementById('multi-sfc-input');
        input.value = (input.value.trim() ? input.value.trim() + '\n' : '') + String(e.target.result || '');
        updateMultiInputCount();
        showToast(file.name + ' berhasil dimuat.');
      };
      reader.onerror = () => showToast('File tidak dapat dibaca.', 'error');
      reader.readAsText(file);
    }
    function updateBulkOperationUI() {
      const op = document.getElementById('multi-operation').value;
      document.getElementById('multi-target-wrap').classList.toggle('hidden', op !== 'transfer');
      const btn = document.getElementById('multi-run-btn');
      btn.textContent = op === 'search' ? '🔎 Cari Semua SFC' : op === 'delete' ? '🗑️ Hapus Semua SFC Terpilih' : '↗️ Pindahkan Semua SFC';
      btn.className = 'w-full rounded-xl text-white font-semibold py-3 shadow-sm transition ' + (op === 'delete' ? 'bg-rose-600 hover:bg-rose-700' : op === 'transfer' ? 'bg-indigo-600 hover:bg-indigo-700' : 'bg-blue-600 hover:bg-blue-700');
    }
    function setMultiProgress(done, total) {
      const wrap = document.getElementById('multi-progress-wrap');
      wrap.classList.remove('hidden');
      const pct = total ? Math.min(100, Math.round(done / total * 100)) : 0;
      document.getElementById('multi-progress-label').textContent = done.toLocaleString('id-ID') + ' / ' + total.toLocaleString('id-ID') + ' SFC diproses';
      document.getElementById('multi-progress-value').textContent = pct + '%';
      document.getElementById('multi-progress-bar').style.width = pct + '%';
    }
    function renderMultiResults(rows, note) {
      multiResultRows = rows || [];
      const wrap = document.getElementById('multi-results');
      const body = document.getElementById('multi-results-body');
      wrap.classList.remove('hidden');
      body.innerHTML = multiResultRows.slice(0, 300).map(row => '<tr><td class="p-3 mono font-semibold">' + escapeHtml(row.sfc || '') + '</td><td class="p-3">' + escapeHtml(row.pallet_id || row.targetPallet || '-') + '</td><td class="p-3">' + escapeHtml(row.result || (row.status === 'BORROWED' ? 'Dipinjam: ' + (row.borrowed_by || '-') : row.status === 'IN_PALLET' ? 'Di Palet' : row.status || '-')) + '</td></tr>').join('');
      if (!multiResultRows.length) body.innerHTML = '<tr><td colspan="3" class="p-4 text-center text-slate-400">Tidak ada data hasil untuk ditampilkan.</td></tr>';
      document.getElementById('multi-results-note').textContent = note + (multiResultRows.length > 300 ? ' Tampilan dibatasi 300 baris pertama; file CSV memuat seluruh hasil yang dikumpulkan.' : '');
      document.getElementById('multi-export-btn').classList.toggle('hidden', !multiResultRows.length);
    }
    function escapeHtml(value) {
      return String(value).replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
    }
    function showMultiSummary(cards) {
      const el = document.getElementById('multi-summary');
      el.classList.remove('hidden');
      el.innerHTML = cards.map(card => '<div class="rounded-xl border border-slate-200 bg-slate-50 p-3"><div class="text-[11px] text-slate-500">' + escapeHtml(card.label) + '</div><div class="text-xl font-bold text-slate-900 mt-1">' + Number(card.value || 0).toLocaleString('id-ID') + '</div></div>').join('');
    }
    async function runMultiSfcOperation() {
      const sfcs = parseMultiSfcList(document.getElementById('multi-sfc-input').value);
      const op = document.getElementById('multi-operation').value;
      const targetPallet = document.getElementById('multi-target-pallet').value.trim().toUpperCase();
      if (!sfcs.length) return showToast('Masukkan atau unggah daftar SFC terlebih dahulu.', 'error');
      if (op === 'transfer' && !targetPallet) return showToast('Isi ID palet tujuan terlebih dahulu.', 'error');
      if (op === 'delete' && !confirm('PERINGATAN: Anda akan menghapus ' + sfcs.length.toLocaleString('id-ID') + ' nomor SFC dari database. Riwayat audit akan disimpan. Lanjutkan?')) return;
      if (op === 'delete' && prompt('Ketik HAPUS untuk mengonfirmasi penghapusan massal:') !== 'HAPUS') return showToast('Penghapusan dibatalkan.');
      if (op === 'transfer' && !confirm('Pindahkan SFC yang memenuhi syarat ke ' + targetPallet + '? Palet tujuan memiliki kapasitas maksimum 120 unit aktif.')) return;
      const btn = document.getElementById('multi-run-btn');
      btn.disabled = true; btn.classList.add('opacity-60');
      document.getElementById('multi-summary').classList.add('hidden');
      document.getElementById('multi-results').classList.add('hidden');
      document.getElementById('multi-progress-wrap').classList.remove('hidden');
      const totals = { found:0, notFound:0, deleted:0, moved:0, borrowed:0, alreadyThere:0, capacitySkipped:0 };
      const rows = [];
      try {
        const endpoint = op === 'search' ? '/api/items/bulk-search' : op === 'delete' ? '/api/items/bulk-delete' : '/api/items/bulk-transfer';
        const chunkSize = 1000;
        for (let i = 0; i < sfcs.length; i += chunkSize) {
          const chunk = sfcs.slice(i, i + chunkSize);
          const response = await fetch(endpoint, { method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({ sfcs:chunk, targetPallet }) });
          const data = await response.json();
          if (!response.ok) throw new Error(data.error || 'Operasi batch gagal.');
          if (op === 'search') {
            totals.found += data.found; totals.notFound += data.notFound;
            data.items.forEach(item => rows.push({ sfc:item.sfc, pallet_id:item.pallet_id, status:item.status, borrowed_by:item.borrowed_by }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
          } else if (op === 'delete') {
            totals.deleted += data.deleted; totals.notFound += data.notFound;
            (data.deletedItems || []).forEach(item => rows.push({ sfc:item.sfc, pallet_id:item.pallet_id, result:'Berhasil dihapus' }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
          } else {
            totals.moved += data.moved; totals.notFound += data.notFound; totals.borrowed += data.borrowed; totals.alreadyThere += data.alreadyThere; totals.capacitySkipped += data.capacitySkipped;
            (data.movedSfcs || []).forEach(sfc => rows.push({ sfc, pallet_id:targetPallet, result:'Berhasil dipindahkan' }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
            data.borrowedSfcs.forEach(sfc => rows.push({ sfc, result:'Sedang dipinjam - tidak dipindahkan' }));
            data.capacitySkippedSfcs.forEach(sfc => rows.push({ sfc, result:'Kapasitas palet tujuan penuh' }));
          }
          setMultiProgress(Math.min(i + chunk.length, sfcs.length), sfcs.length);
        }
        if (op === 'search') {
          const foundRows = rows.filter(r => r.pallet_id);
          showMultiSummary([{label:'SFC diminta',value:sfcs.length},{label:'Ditemukan',value:totals.found},{label:'Tidak ditemukan',value:totals.notFound},{label:'Hasil',value:rows.length}]);
          renderMultiResults(foundRows.concat(rows.filter(r => !r.pallet_id)), 'Pencarian selesai.');
        } else if (op === 'delete') {
          showMultiSummary([{label:'SFC diminta',value:sfcs.length},{label:'Berhasil dihapus',value:totals.deleted},{label:'Tidak ditemukan',value:totals.notFound}]);
          renderMultiResults(rows, 'Penghapusan selesai. Data yang dihapus tercatat di audit log.');
        } else {
          showMultiSummary([{label:'SFC diminta',value:sfcs.length},{label:'Berhasil dipindahkan',value:totals.moved},{label:'Sedang dipinjam',value:totals.borrowed},{label:'Tidak dipindahkan',value:totals.notFound + totals.alreadyThere + totals.capacitySkipped}]);
          renderMultiResults(rows, 'Transfer selesai ke ' + targetPallet + '. SFC yang sudah berada di palet tujuan tidak dipindahkan ulang.');
        }
        showToast('Operasi selesai untuk ' + sfcs.length.toLocaleString('id-ID') + ' SFC.');
        loadDashboard();
      } catch (err) {
        showToast('Operasi terhenti: ' + err.message + '. Jalankan kembali untuk sisa data yang belum diproses.', 'error');
      } finally {
        btn.disabled = false; btn.classList.remove('opacity-60');
      }
    }
    function exportMultiResults() {
      if (!multiResultRows.length) return;
      const columns = ['sfc','pallet_id','status','borrowed_by','result'];
      const csv = [columns.join(','), ...multiResultRows.map(row => columns.map(key => '"' + String(row[key] ?? '').replace(/"/g,'""') + '"').join(','))].join('\r\n');
      const blob = new Blob(['\uFEFF' + csv], {type:'text/csv;charset=utf-8;'});
      const url = URL.createObjectURL(blob); const a = document.createElement('a');
      a.href = url; a.download = 'hasil_multi_sfc_' + new Date().toISOString().slice(0,10) + '.csv'; a.click(); URL.revokeObjectURL(url);
    }

    updateBulkOperationUI();
    renderBarcode('pallet-barcode-box', currentActivePalletId, 72, 2.3);

        let totalItems = 0;
        let totalBorrowed = 0;
        data.pallets.forEach(p => {
          totalItems += Number(p.active_count || 0);
          totalBorrowed += Number(p.borrowed_count || 0);
        });
        document.getElementById('stat-total-pallets').textContent = data.pallets.length;
        document.getElementById('stat-total-items').textContent = totalItems + ' Unit';
        document.getElementById('stat-borrowed-items').textContent = totalBorrowed + ' Unit';

        const tbody = document.getElementById('pallets-table-body');
        tbody.innerHTML = data.pallets.map(p => {
          let badge = '<span class="px-2.5 py-1 rounded-md text-xs font-bold bg-rose-100 text-rose-700">SHORTAGE</span>';
          if (p.status === 'ACTIVE') badge = '<span class="px-2.5 py-1 rounded-md text-xs font-bold bg-blue-100 text-blue-700">ACTIVE</span>';
          if (p.status === 'FULL') badge = '<span class="px-2.5 py-1 rounded-md text-xs font-bold bg-emerald-100 text-emerald-700">FULL</span>';

          return '<tr class="hover:bg-slate-50 transition">' +
            '<td class="py-3.5 px-4 font-bold mono text-slate-900">' + p.id + (p.status === 'ACTIVE' ? ' <span class="text-xs font-normal text-blue-600">(Aktif)</span>' : '') + '</td>' +
            '<td class="py-3.5 px-4 font-semibold">' + p.active_count + ' / 120</td>' +
            '<td class="py-3.5 px-4 text-amber-600 font-medium">' + p.borrowed_count + ' Unit</td>' +
            '<td class="py-3.5 px-4">' + badge + '</td>' +
            '<td class="py-3.5 px-4 text-slate-500 text-xs">' + p.created_at + '</td>' +
            '<td class="py-3.5 px-4 text-right space-x-1.5">' +
              '<button data-id="' + p.id + '" onclick="openPalletModal(this.dataset.id)" class="bg-slate-800 hover:bg-slate-900 text-white text-xs font-medium px-3 py-1.5 rounded-lg transition">Edit / Lihat Isi</button> ' +
              (p.status !== 'ACTIVE' ? '<button data-id="' + p.id + '" onclick="activatePallet(this.dataset.id)" class="bg-blue-100 hover:bg-blue-200 text-blue-700 text-xs font-semibold px-2.5 py-1.5 rounded-lg">Jadikan Aktif</button> ' : '') +
              '<a href="/api/export/' + p.id + '" class="inline-block bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-medium px-3 py-1.5 rounded-lg transition">Excel</a> ' +
              '<button data-id="' + p.id + '" onclick="deletePallet(this.dataset.id)" class="bg-rose-100 hover:bg-rose-200 text-rose-700 text-xs font-semibold px-2.5 py-1.5 rounded-lg transition">Hapus</button>' +
            '</td>' +
          '</tr>';
        }).join('');

        renderProductionChart(data.productionDaily || []);
        renderOverdueItems(data.overdueItems || []);
        const borrowedBody = document.getElementById('borrowed-table-body');
        const borrowedCount = document.getElementById('borrowed-total-count');
        if (borrowedCount) borrowedCount.textContent = data.borrowedItems.length.toLocaleString('id-ID') + ' baterai sedang dipinjam';
        borrowedBody.innerHTML = data.borrowedItems.length === 0
          ? '<tr><td colspan="5" class="py-8 text-center text-slate-400">Tidak ada baterai yang sedang dipinjam</td></tr>'
          : data.borrowedItems.map(item =>
            '<tr class="hover:bg-slate-50">' +
              '<td class="py-3 px-4 mono font-semibold text-slate-900">' + item.sfc + '</td>' +
              '<td class="py-3 px-4 mono text-blue-600 font-medium">' + item.pallet_id + '</td>' +
              '<td class="py-3 px-4 font-medium">' + item.borrowed_by + '</td>' +
              '<td class="py-3 px-4 text-xs text-slate-500">' + item.updated_at + '</td>' +
              '<td class="py-3 px-4 text-right">' +
                '<button data-sfc="' + item.sfc + '" onclick="returnItem(this.dataset.sfc)" class="bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold px-3 py-1.5 rounded-lg">Kembalikan</button>' +
              '</td>' +
            '</tr>'
          ).join('');
      } catch (err) {
        const banner = document.getElementById('db-error-banner');
        const errText = document.getElementById('db-error-text');
        banner.classList.remove('hidden');
        errText.textContent = err.message;
      }
    }

    async function handleSingleScan(e) {
      e.preventDefault();
      const input = document.getElementById('single-sfc-input');
      const sfc = input.value.trim();
      if (!sfc) return;

      const res = await fetch('/api/items', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ sfcs: [sfc], palletId: currentActivePalletId })
      });
      const result = await res.json();
      if (!res.ok) return showToast(result.error, 'error');
      if (result.added > 0) {
        showToast('Berhasil menambahkan ' + sfc);
      } else {
        showToast('SFC ' + sfc + ' sudah terdaftar sebelumnya!', 'error');
      }
      input.value = '';
      loadDashboard();
    }

    function loadTxtFile(e) {
      const file = e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = (event) => {
        document.getElementById('bulk-sfc-text').value = event.target.result;
      };
      reader.readAsText(file);
    }

    function parseSfcList(raw) {
      return [...new Set(String(raw || '').toUpperCase().split(/[\s,;]+/).map(v => v.trim()).filter(Boolean))];
    }

    async function handleBulkSubmit() {
      const textarea = document.getElementById('bulk-sfc-text');
      const btn = document.getElementById('bulk-submit-btn');
      const lines = parseSfcList(textarea.value);
      if (!lines.length) return showToast('Daftar SFC masih kosong!', 'error');
      if (lines.length > 5000) return showToast('Maksimal 5.000 SFC per proses.', 'error');
      btn.disabled = true;
      btn.textContent = 'Memproses ' + lines.length + ' SFC...';
      try {
        const res = await fetch('/api/items', { method: 'POST', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ sfcs: lines, palletId: currentActivePalletId }) });
        const result = await res.json();
        if (!res.ok) throw new Error(result.error || 'Gagal menyimpan data');
        showToast(result.added + ' SFC masuk. ' + result.duplicates.length + ' duplikat dilewati.');
        textarea.value = '';
        const report = document.getElementById('bulk-result');
        if (report) report.textContent = 'Berhasil: ' + result.added + ' | Duplikat: ' + result.duplicates.length + ' | Palet: ' + ((result.palletsUsed || []).join(', ') || '-');
        loadDashboard();
      } catch (err) { showToast('Gagal memproses: ' + err.message, 'error'); }
      finally { btn.disabled = false; btn.textContent = 'Proses Semua SFC ke Palet Aktif'; }
    }

    async function createNewPallet() {
      if (!confirm('Tutup palet saat ini dan buat ID palet baru?')) return;
      const res = await fetch('/api/pallets/new', { method: 'POST' });
      const data = await res.json();
      if (!res.ok) return showToast(data.error, 'error');
      showToast(data.message);
      loadDashboard();
    }

    async function handleBorrow(e) {
      e.preventDefault();
      const textarea = document.getElementById('borrow-sfc-list');
      const division = document.getElementById('borrow-div').value.trim();
      const sfcs = parseSfcList(textarea.value);
      const btn = document.getElementById('borrow-submit-btn');
      if (!sfcs.length) return showToast('Scan atau masukkan minimal satu SFC.', 'error');
      if (!division) return showToast('Nama divisi / PIC wajib diisi.', 'error');
      btn.disabled = true;
      btn.textContent = 'Memproses ' + sfcs.length + ' SFC...';
      try {
        const res = await fetch('/api/borrow/bulk', { method: 'POST', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ sfcs, division }) });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || 'Gagal mencatat peminjaman');
        showToast(data.message);
        const report = document.getElementById('borrow-result');
        report.classList.remove('hidden');
        report.textContent = 'Berhasil dipinjam: ' + data.borrowed + ' | Tidak ditemukan: ' + data.notFound.length + ' | Sudah dipinjam: ' + data.alreadyBorrowed.length;
        textarea.value = '';
        loadDashboard();
      } catch (err) { showToast('Gagal memproses: ' + err.message, 'error'); }
      finally { btn.disabled = false; btn.textContent = 'Proses Semua Peminjaman'; }
    }

    let borrowedBulkRows = [];
    function parseBorrowedBulk(raw) {
      return [...new Set(String(raw || '').toUpperCase().split(/[\s,;]+/).map(v => v.trim()).filter(Boolean))];
    }
    function updateBorrowedBulkCount() {
      const el = document.getElementById('borrowed-bulk-count');
      if (el) el.textContent = parseBorrowedBulk(document.getElementById('borrowed-bulk-input').value).length.toLocaleString('id-ID') + ' SFC unik';
    }
    function clearBorrowedBulkInput() {
      document.getElementById('borrowed-bulk-input').value = '';
      document.getElementById('borrowed-bulk-file').value = '';
      updateBorrowedBulkCount();
    }
    function loadBorrowedBulkFile(event) {
      const file = event.target.files && event.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = e => {
        const input = document.getElementById('borrowed-bulk-input');
        input.value = (input.value.trim() ? input.value.trim() + '\n' : '') + String(e.target.result || '');
        updateBorrowedBulkCount();
        showToast(file.name + ' berhasil dimuat.');
      };
      reader.onerror = () => showToast('File tidak dapat dibaca.', 'error');
      reader.readAsText(file);
    }
    function renderBorrowedBulkResults(rows, note) {
      borrowedBulkRows = rows || [];
      const wrap = document.getElementById('borrowed-bulk-results');
      const body = document.getElementById('borrowed-bulk-results-body');
      wrap.classList.remove('hidden');
      body.innerHTML = borrowedBulkRows.slice(0, 500).map(row => '<tr><td class="p-2 mono font-semibold">' + escapeHtml(row.sfc || '') + '</td><td class="p-2">' + escapeHtml(row.pallet_id || '-') + '</td><td class="p-2">' + escapeHtml(row.result || (row.status === 'BORROWED' ? 'Dipinjam: ' + (row.borrowed_by || '-') : row.status === 'IN_PALLET' ? 'Sudah di palet' : '-')) + '</td></tr>').join('');
      if (!borrowedBulkRows.length) body.innerHTML = '<tr><td colspan="3" class="p-3 text-center text-slate-400">Tidak ada hasil.</td></tr>';
      document.getElementById('borrowed-bulk-note').textContent = note + (borrowedBulkRows.length > 500 ? ' Tampilan 500 baris; CSV memuat seluruh hasil.' : '');
    }
    function exportBorrowedBulkResults() {
      if (!borrowedBulkRows.length) return;
      const cols = ['sfc','pallet_id','result','status','borrowed_by'];
      const csv = [cols.join(','), ...borrowedBulkRows.map(row => cols.map(k => '"' + String(row[k] ?? '').replace(/"/g, '""') + '"').join(','))].join('\n');
      const url = URL.createObjectURL(new Blob(['\ufeff' + csv], { type:'text/csv;charset=utf-8;' }));
      const a = document.createElement('a'); a.href = url; a.download = 'hasil_kelola_peminjaman_' + new Date().toISOString().slice(0,10) + '.csv'; a.click(); URL.revokeObjectURL(url);
    }
    async function runBorrowedBulk(mode) {
      const sfcs = parseBorrowedBulk(document.getElementById('borrowed-bulk-input').value);
      if (!sfcs.length) return showToast('Scan, paste, atau unggah daftar SFC terlebih dahulu.', 'error');
      const actionName = mode === 'search' ? 'memeriksa' : mode === 'return' ? 'mengembalikan ke palet asal' : 'menghapus permanen';
      if (mode === 'delete') {
        if (!confirm('PERINGATAN: Hapus permanen maksimal ' + sfcs.length.toLocaleString('id-ID') + ' SFC yang masih berstatus DIPINJAM? SFC yang sudah kembali ke palet tidak akan dihapus.')) return;
        if (prompt('Ketik HAPUS untuk mengonfirmasi penghapusan permanen:') !== 'HAPUS') return showToast('Penghapusan dibatalkan.');
      }
      if (mode === 'return' && !confirm('Kembalikan ' + sfcs.length.toLocaleString('id-ID') + ' SFC yang masih dipinjam ke palet asal masing-masing?')) return;
      const ids = ['borrowed-bulk-search-btn','borrowed-bulk-return-btn','borrowed-bulk-delete-btn'];
      ids.forEach(id => { const b=document.getElementById(id); b.disabled=true; b.classList.add('opacity-60'); });
      document.getElementById('borrowed-bulk-summary').classList.add('hidden');
      document.getElementById('borrowed-bulk-results').classList.add('hidden');
      const progress = document.getElementById('borrowed-bulk-progress-wrap'); progress.classList.remove('hidden');
      const rows = [], totals = { found:0, notFound:0, returned:0, deleted:0, notBorrowed:0 };
      try {
        const chunkSize = 500;
        for (let i=0; i<sfcs.length; i+=chunkSize) {
          const chunk = sfcs.slice(i, i+chunkSize);
          const endpoint = mode === 'search' ? '/api/items/bulk-search' : mode === 'return' ? '/api/return/bulk' : '/api/borrowed/bulk-delete';
          const response = await fetch(endpoint, { method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({ sfcs:chunk }) });
          const data = await response.json();
          if (!response.ok) throw new Error(data.error || 'Operasi gagal.');
          if (mode === 'search') {
            totals.found += data.found; totals.notFound += data.notFound;
            data.items.forEach(item => rows.push({ sfc:item.sfc, pallet_id:item.pallet_id, status:item.status, borrowed_by:item.borrowed_by, result:item.status === 'BORROWED' ? 'Dipinjam: ' + (item.borrowed_by || '-') : 'Sudah berada di palet' }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
          } else if (mode === 'return') {
            totals.returned += data.returned; totals.notFound += data.notFound; totals.notBorrowed += data.notBorrowed;
            (data.returnedItems || []).forEach(item => rows.push({ sfc:item.sfc, pallet_id:item.pallet_id, result:'Dikembalikan ke palet asal' }));
            (data.notFoundSfcs || []).forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
            (data.notBorrowedSfcs || []).forEach(sfc => rows.push({ sfc, result:'Tidak sedang dipinjam - dilewati' }));
          } else {
            totals.deleted += data.deleted; totals.notFound += data.notFound; totals.notBorrowed += data.notBorrowed;
            (data.deletedItems || []).forEach(item => rows.push({ sfc:item.sfc, pallet_id:item.pallet_id, borrowed_by:item.borrowed_by, result:'Dihapus permanen dari database' }));
            (data.notFoundSfcs || []).forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
            (data.notBorrowedSfcs || []).forEach(sfc => rows.push({ sfc, result:'Tidak berstatus dipinjam - aman, tidak dihapus' }));
          }
          const done = Math.min(i + chunk.length, sfcs.length), pct = Math.round(done / sfcs.length * 100);
          document.getElementById('borrowed-bulk-progress-label').textContent = done.toLocaleString('id-ID') + ' / ' + sfcs.length.toLocaleString('id-ID') + ' SFC diproses';
          document.getElementById('borrowed-bulk-progress-pct').textContent = pct + '%';
          document.getElementById('borrowed-bulk-progress-bar').style.width = pct + '%';
        }
        const summary = document.getElementById('borrowed-bulk-summary'); summary.classList.remove('hidden');
        const cards = mode === 'search' ? [['SFC ditemukan',totals.found],['Tidak ditemukan',totals.notFound]] : mode === 'return' ? [['Dikembalikan',totals.returned],['Tidak ditemukan',totals.notFound],['Bukan status pinjam',totals.notBorrowed]] : [['Dihapus permanen',totals.deleted],['Tidak ditemukan',totals.notFound],['Bukan status pinjam',totals.notBorrowed]];
        summary.innerHTML = cards.map(c => '<div class="rounded-xl border border-slate-200 bg-white p-3"><div class="text-[11px] text-slate-500">' + c[0] + '</div><div class="text-xl font-bold text-slate-900 mt-1">' + Number(c[1]).toLocaleString('id-ID') + '</div></div>').join('');
        renderBorrowedBulkResults(rows, 'Selesai ' + actionName + ' ' + sfcs.length.toLocaleString('id-ID') + ' SFC.');
        showToast('Proses selesai: ' + (mode === 'return' ? totals.returned + ' dikembalikan.' : mode === 'delete' ? totals.deleted + ' dihapus.' : totals.found + ' ditemukan.'));
        if (mode !== 'search') loadDashboard();
      } catch (err) { showToast('Proses terhenti: ' + err.message + '. Jalankan ulang untuk melanjutkan daftar.', 'error'); }
      finally { ids.forEach(id => { const b=document.getElementById(id); b.disabled=false; b.classList.remove('opacity-60'); }); }
    }

    async function returnItem(sfc) {
      const res = await fetch('/api/return', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ sfc })
      });
      const data = await res.json();
      showToast(data.message);
      loadDashboard();
    }

    function handlePalletScan(e) {
      e.preventDefault();
      const palletId = document.getElementById('scan-pallet-input').value.trim().toUpperCase();
      if (!palletId) return;

      openPalletModal(palletId);
      if (document.getElementById('auto-download-check').checked) {
        window.location.href = '/api/export/' + palletId;
      }
      document.getElementById('scan-pallet-input').value = '';
    }

    async function openPalletModal(palletId) {
      try {
        const res = await fetch('/api/pallets/' + encodeURIComponent(palletId));
        const data = await res.json();
        if (!res.ok) return showToast(data.error || 'Gagal memuat isi palet', 'error');
        document.getElementById('modal-pallet-id').textContent = palletId;
        renderBarcode('modal-barcode-box', palletId, 48, 1.8);
        document.getElementById('modal-delete-pallet-btn').onclick = () => deletePallet(palletId, true);
        modalItems = Array.isArray(data.items) ? data.items : [];
        selectedModalSfcs = new Set();
        modalSearchQuery = '';
        const searchInput = document.getElementById('modal-sfc-search');
        if (searchInput) searchInput.value = '';
        renderModalItems();
        const modal = document.getElementById('pallet-modal');
        modal.classList.remove('hidden');
        modal.classList.add('flex');
      } catch (err) {
        showToast('Gagal memuat isi palet: ' + err.message, 'error');
      }
    }

    function filterModalItems(query) {
      modalSearchQuery = String(query || '').trim().toLowerCase();
      renderModalItems();
    }

    function clearModalSearch() {
      const input = document.getElementById('modal-sfc-search');
      if (input) input.value = '';
      filterModalItems('');
    }

    function renderModalItems() {
      const tbody = document.getElementById('modal-items-body');
      const summary = document.getElementById('modal-items-summary');
      const query = modalSearchQuery;
      const filtered = modalItems.map((item, idx) => ({ item, idx })).filter(({ item }) => {
        const haystack = [item.sfc, item.status, item.borrowed_by, item.pallet_id].map(v => String(v || '')).join(' ').toLowerCase();
        return !query || haystack.includes(query);
      });
      if (summary) summary.textContent = query ? (filtered.length + ' dari ' + modalItems.length + ' SFC ditemukan') : (modalItems.length + ' SFC terdaftar dalam palet');
      if (!modalItems.length) {
        tbody.innerHTML = '<tr><td colspan="5" class="py-6 text-center text-slate-400">Palet ini masih kosong</td></tr>';
      } else if (!filtered.length) {
        tbody.innerHTML = '<tr><td colspan="5" class="py-6 text-center text-slate-400">SFC tidak ditemukan. Periksa kembali kata kunci pencarian.</td></tr>';
      } else {
        tbody.innerHTML = filtered.map(({ item, idx }) =>
          '<tr class="hover:bg-slate-50">' +
            '<td class="py-2.5 px-3">' + (item.status === 'IN_PALLET' ? '<input class="modal-item-check" type="checkbox" value="' + item.sfc + '" ' + (selectedModalSfcs.has(item.sfc) ? 'checked' : '') + ' onchange="updateModalItemSelection(this)" />' : '') + '</td>' +
            '<td class="py-2.5 px-3 text-slate-400">' + (idx + 1) + '</td>' +
            '<td class="py-2.5 px-3 mono font-semibold text-slate-800">' + item.sfc + '</td>' +
            '<td class="py-2.5 px-3 text-xs">' + (item.status === 'IN_PALLET' ? '<span class="text-emerald-600 font-semibold">Di Palet</span>' : '<span class="text-amber-600 font-semibold">Dipinjam (' + (item.borrowed_by || '-') + ')</span>') + '</td>' +
            '<td class="py-2.5 px-3 text-right whitespace-nowrap">' +
              '<button data-sfc="' + item.sfc + '" data-pid="' + document.getElementById('modal-pallet-id').textContent + '" onclick="editSFC(this.dataset.sfc, this.dataset.pid)" class="text-blue-600 hover:text-blue-800 font-semibold text-xs mr-3">Edit</button>' +
              '<button data-sfc="' + item.sfc + '" data-pid="' + document.getElementById('modal-pallet-id').textContent + '" onclick="deleteSFC(this.dataset.sfc, this.dataset.pid)" class="text-rose-600 hover:text-rose-800 font-semibold text-xs">Hapus</button>' +
            '</td></tr>'
        ).join('');
      }
      const selectAll = document.getElementById('select-all-modal');
      if (selectAll) {
        const selectable = filtered.filter(({ item }) => item.status === 'IN_PALLET');
        const selected = selectable.filter(({ item }) => selectedModalSfcs.has(item.sfc)).length;
        selectAll.checked = selectable.length > 0 && selected === selectable.length;
        selectAll.indeterminate = selected > 0 && selected < selectable.length;
      }
      updateTransferSelection();
    }

    function updateModalItemSelection(checkbox) {
      if (checkbox.checked) selectedModalSfcs.add(checkbox.value);
      else selectedModalSfcs.delete(checkbox.value);
      renderModalItems();
    }

    function renderProductionChart(rows) {
      const el = document.getElementById('production-chart');
      if (!el) return;
      const days = [];
      const now = new Date();
      for (let i = 6; i >= 0; i--) {
        const d = new Date(now); d.setDate(now.getDate() - i);
        const key = d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0');
        const found = rows.find(r => r.day === key);
        days.push({ label: d.toLocaleDateString('id-ID', { day: '2-digit', month: 'short' }), value: Number(found ? found.total : 0) });
      }
      const max = Math.max(1, ...days.map(d => d.value));
      const bars = days.map((d, i) => {
        const h = Math.max(2, Math.round((d.value / max) * 112));
        const x = 28 + i * 49;
        return '<rect x="' + x + '" y="' + (132-h) + '" width="25" height="' + h + '" rx="4" fill="#2563eb"/><text x="' + (x+12) + '" y="' + (125-h) + '" text-anchor="middle" font-size="10" fill="#334155">' + d.value + '</text><text x="' + (x+12) + '" y="151" text-anchor="middle" font-size="9" fill="#64748b">' + d.label + '</text>';
      }).join('');
      el.innerHTML = '<svg viewBox="0 0 380 165" role="img" aria-label="Grafik baterai masuk per hari" style="width:100%;height:auto"><line x1="15" y1="132" x2="365" y2="132" stroke="#cbd5e1"/>' + bars + '</svg>';
    }

    function renderOverdueItems(items) {
      const el = document.getElementById('overdue-list');
      if (!el) return;
      el.innerHTML = items.length ? items.map(i => '<div class="overdue-alert flex items-center justify-between gap-3 p-3 rounded-lg border border-rose-200 bg-rose-50"><div><div class="mono text-sm font-bold text-rose-800">' + i.sfc + '</div><div class="text-xs text-rose-700">' + i.borrowed_by + ' • ' + i.pallet_id + '</div></div><span class="text-xs font-bold text-rose-700 whitespace-nowrap">' + i.days_borrowed + ' hari</span></div>').join('') : '<p class="text-sm text-emerald-600">Tidak ada peminjaman overdue.</p>';
    }

    async function activatePallet(palletId) {
      if (!confirm('Jadikan ' + palletId + ' sebagai palet aktif? Palet aktif sebelumnya akan ditutup.')) return;
      const res = await fetch('/api/pallets/' + encodeURIComponent(palletId) + '/activate', { method: 'POST' });
      const data = await res.json();
      if (!res.ok) return showToast(data.error || 'Gagal mengaktifkan palet', 'error');
      showToast(data.message); loadDashboard();
    }

    async function editSFC(sfc, palletId) {
      const newSfc = prompt('Koreksi nomor SFC:', sfc);
      if (newSfc === null || !newSfc.trim() || newSfc.trim().toUpperCase() === sfc) return;
      const res = await fetch('/api/items/' + encodeURIComponent(sfc), { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ newSfc }) });
      const data = await res.json();
      if (!res.ok) return showToast(data.error || 'Gagal mengoreksi SFC', 'error');
      showToast(data.message); openPalletModal(palletId); loadDashboard();
    }

    function toggleAllModalItems(checked) {
      modalItems.forEach(item => {
        const haystack = [item.sfc, item.status, item.borrowed_by, item.pallet_id].map(v => String(v || '')).join(' ').toLowerCase();
        if (item.status === 'IN_PALLET' && (!modalSearchQuery || haystack.includes(modalSearchQuery))) {
          if (checked) selectedModalSfcs.add(item.sfc);
          else selectedModalSfcs.delete(item.sfc);
        }
      });
      renderModalItems();
    }

    function updateTransferSelection() {
      const label = document.getElementById('transfer-selection-count');
      if (label) label.textContent = selectedModalSfcs.size + ' dipilih';
    }

    async function transferSelected() {
      const sfcs = [...selectedModalSfcs];
      const targetPallet = document.getElementById('transfer-target').value.trim().toUpperCase();
      if (!sfcs.length) return showToast('Pilih minimal satu SFC yang akan dipindahkan', 'error');
      if (!targetPallet) return showToast('Isi ID palet tujuan', 'error');
      if (!confirm('Pindahkan ' + sfcs.length + ' SFC ke ' + targetPallet + '?')) return;
      const res = await fetch('/api/items/transfer', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ sfcs, targetPallet }) });
      const data = await res.json();
      if (!res.ok) return showToast(data.error || 'Transfer gagal', 'error');
      showToast(data.message + (data.skipped ? ' (' + data.skipped + ' dilewati)' : ''));
      openPalletModal(document.getElementById('modal-pallet-id').textContent); loadDashboard();
    }

    function closeModal() {
      const modal = document.getElementById('pallet-modal');
      modal.classList.add('hidden');
      modal.classList.remove('flex');
    }

    async function deleteSFC(sfc, palletId) {
      if (!confirm('Hapus nomor SFC ' + sfc + ' dari palet ' + palletId + '?')) return;
      const res = await fetch('/api/items/' + sfc, { method: 'DELETE' });
      const data = await res.json();
      showToast(data.message);
      openPalletModal(palletId);
      loadDashboard();
    }

    async function deletePallet(palletId, fromModal = false) {
      if (!confirm('PERINGATAN: Hapus palet ' + palletId + ' beserta SELURUH data baterai di dalamnya secara permanen?')) return;
      const res = await fetch('/api/pallets/' + palletId, { method: 'DELETE' });
      const data = await res.json();
      showToast(data.message);
      if (fromModal) closeModal();
      loadDashboard();
    }

    async function searchSFC(query) {
      const container = document.getElementById('search-results');
      if (query.trim().length < 2) {
        container.innerHTML = '';
        return;
      }
      const res = await fetch('/api/search/' + encodeURIComponent(query));
      const items = await res.json();
      container.innerHTML = items.length === 0
        ? '<p class="text-sm text-slate-400 py-4">SFC tidak ditemukan.</p>'
        : items.map(i =>
          '<div class="py-3 flex items-center justify-between">' +
            '<div>' +
              '<span class="mono font-bold text-slate-900">' + i.sfc + '</span>' +
              '<span class="text-xs text-slate-500 block">Lokasi: <strong class="text-blue-600">' + i.pallet_id + '</strong> • Status: ' + (i.status === 'IN_PALLET' ? 'Tersedia di Palet' : 'Dipinjam (' + i.borrowed_by + ')') + '</span>' +
            '</div>' +
            '<button data-pid="' + i.pallet_id + '" onclick="openPalletModal(this.dataset.pid)" class="text-xs bg-slate-100 hover:bg-slate-200 font-semibold px-3 py-1.5 rounded-lg">Buka Palet</button>' +
          '</div>'
        ).join('');
    }


    let multiResultRows = [];
    function parseMultiSfcList(raw) {
      return [...new Set(String(raw || '').toUpperCase().split(/[\s,;]+/).map(v => v.trim()).filter(Boolean))];
    }
    function updateMultiInputCount() {
      const count = parseMultiSfcList(document.getElementById('multi-sfc-input').value).length;
      document.getElementById('multi-input-count').textContent = count.toLocaleString('id-ID') + ' SFC unik';
    }
    function clearMultiSfcInput() {
      document.getElementById('multi-sfc-input').value = '';
      document.getElementById('multi-sfc-file').value = '';
      updateMultiInputCount();
    }
    function loadMultiSfcFile(event) {
      const file = event.target.files && event.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = e => {
        const input = document.getElementById('multi-sfc-input');
        input.value = (input.value.trim() ? input.value.trim() + '\n' : '') + String(e.target.result || '');
        updateMultiInputCount();
        showToast(file.name + ' berhasil dimuat.');
      };
      reader.onerror = () => showToast('File tidak dapat dibaca.', 'error');
      reader.readAsText(file);
    }
    function updateBulkOperationUI() {
      const op = document.getElementById('multi-operation').value;
      document.getElementById('multi-target-wrap').classList.toggle('hidden', op !== 'transfer');
      const btn = document.getElementById('multi-run-btn');
      btn.textContent = op === 'search' ? '🔎 Cari Semua SFC' : op === 'delete' ? '🗑️ Hapus Semua SFC Terpilih' : '↗️ Pindahkan Semua SFC';
      btn.className = 'w-full rounded-xl text-white font-semibold py-3 shadow-sm transition ' + (op === 'delete' ? 'bg-rose-600 hover:bg-rose-700' : op === 'transfer' ? 'bg-indigo-600 hover:bg-indigo-700' : 'bg-blue-600 hover:bg-blue-700');
    }
    function setMultiProgress(done, total) {
      const wrap = document.getElementById('multi-progress-wrap');
      wrap.classList.remove('hidden');
      const pct = total ? Math.min(100, Math.round(done / total * 100)) : 0;
      document.getElementById('multi-progress-label').textContent = done.toLocaleString('id-ID') + ' / ' + total.toLocaleString('id-ID') + ' SFC diproses';
      document.getElementById('multi-progress-value').textContent = pct + '%';
      document.getElementById('multi-progress-bar').style.width = pct + '%';
    }
    function renderMultiResults(rows, note) {
      multiResultRows = rows || [];
      const wrap = document.getElementById('multi-results');
      const body = document.getElementById('multi-results-body');
      wrap.classList.remove('hidden');
      body.innerHTML = multiResultRows.slice(0, 300).map(row => '<tr><td class="p-3 mono font-semibold">' + escapeHtml(row.sfc || '') + '</td><td class="p-3">' + escapeHtml(row.pallet_id || row.targetPallet || '-') + '</td><td class="p-3">' + escapeHtml(row.result || (row.status === 'BORROWED' ? 'Dipinjam: ' + (row.borrowed_by || '-') : row.status === 'IN_PALLET' ? 'Di Palet' : row.status || '-')) + '</td></tr>').join('');
      if (!multiResultRows.length) body.innerHTML = '<tr><td colspan="3" class="p-4 text-center text-slate-400">Tidak ada data hasil untuk ditampilkan.</td></tr>';
      document.getElementById('multi-results-note').textContent = note + (multiResultRows.length > 300 ? ' Tampilan dibatasi 300 baris pertama; file CSV memuat seluruh hasil yang dikumpulkan.' : '');
      document.getElementById('multi-export-btn').classList.toggle('hidden', !multiResultRows.length);
    }
    function escapeHtml(value) {
      return String(value).replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
    }
    function showMultiSummary(cards) {
      const el = document.getElementById('multi-summary');
      el.classList.remove('hidden');
      el.innerHTML = cards.map(card => '<div class="rounded-xl border border-slate-200 bg-slate-50 p-3"><div class="text-[11px] text-slate-500">' + escapeHtml(card.label) + '</div><div class="text-xl font-bold text-slate-900 mt-1">' + Number(card.value || 0).toLocaleString('id-ID') + '</div></div>').join('');
    }
    async function runMultiSfcOperation() {
      const sfcs = parseMultiSfcList(document.getElementById('multi-sfc-input').value);
      const op = document.getElementById('multi-operation').value;
      const targetPallet = document.getElementById('multi-target-pallet').value.trim().toUpperCase();
      if (!sfcs.length) return showToast('Masukkan atau unggah daftar SFC terlebih dahulu.', 'error');
      if (op === 'transfer' && !targetPallet) return showToast('Isi ID palet tujuan terlebih dahulu.', 'error');
      if (op === 'delete' && !confirm('PERINGATAN: Anda akan menghapus ' + sfcs.length.toLocaleString('id-ID') + ' nomor SFC dari database. Riwayat audit akan disimpan. Lanjutkan?')) return;
      if (op === 'delete' && prompt('Ketik HAPUS untuk mengonfirmasi penghapusan massal:') !== 'HAPUS') return showToast('Penghapusan dibatalkan.');
      if (op === 'transfer' && !confirm('Pindahkan SFC yang memenuhi syarat ke ' + targetPallet + '? Palet tujuan memiliki kapasitas maksimum 120 unit aktif.')) return;
      const btn = document.getElementById('multi-run-btn');
      btn.disabled = true; btn.classList.add('opacity-60');
      document.getElementById('multi-summary').classList.add('hidden');
      document.getElementById('multi-results').classList.add('hidden');
      document.getElementById('multi-progress-wrap').classList.remove('hidden');
      const totals = { found:0, notFound:0, deleted:0, moved:0, borrowed:0, alreadyThere:0, capacitySkipped:0 };
      const rows = [];
      try {
        const endpoint = op === 'search' ? '/api/items/bulk-search' : op === 'delete' ? '/api/items/bulk-delete' : '/api/items/bulk-transfer';
        const chunkSize = 1000;
        for (let i = 0; i < sfcs.length; i += chunkSize) {
          const chunk = sfcs.slice(i, i + chunkSize);
          const response = await fetch(endpoint, { method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({ sfcs:chunk, targetPallet }) });
          const data = await response.json();
          if (!response.ok) throw new Error(data.error || 'Operasi batch gagal.');
          if (op === 'search') {
            totals.found += data.found; totals.notFound += data.notFound;
            data.items.forEach(item => rows.push({ sfc:item.sfc, pallet_id:item.pallet_id, status:item.status, borrowed_by:item.borrowed_by }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
          } else if (op === 'delete') {
            totals.deleted += data.deleted; totals.notFound += data.notFound;
            (data.deletedItems || []).forEach(item => rows.push({ sfc:item.sfc, pallet_id:item.pallet_id, result:'Berhasil dihapus' }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
          } else {
            totals.moved += data.moved; totals.notFound += data.notFound; totals.borrowed += data.borrowed; totals.alreadyThere += data.alreadyThere; totals.capacitySkipped += data.capacitySkipped;
            (data.movedSfcs || []).forEach(sfc => rows.push({ sfc, pallet_id:targetPallet, result:'Berhasil dipindahkan' }));
            data.notFoundSfcs.forEach(sfc => rows.push({ sfc, result:'Tidak ditemukan' }));
            data.borrowedSfcs.forEach(sfc => rows.push({ sfc, result:'Sedang dipinjam - tidak dipindahkan' }));
            data.capacitySkippedSfcs.forEach(sfc => rows.push({ sfc, result:'Kapasitas palet tujuan penuh' }));
          }
          setMultiProgress(Math.min(i + chunk.length, sfcs.length), sfcs.length);
        }
        if (op === 'search') {
          const foundRows = rows.filter(r => r.pallet_id);
          showMultiSummary([{label:'SFC diminta',value:sfcs.length},{label:'Ditemukan',value:totals.found},{label:'Tidak ditemukan',value:totals.notFound},{label:'Hasil',value:rows.length}]);
          renderMultiResults(foundRows.concat(rows.filter(r => !r.pallet_id)), 'Pencarian selesai.');
        } else if (op === 'delete') {
          showMultiSummary([{label:'SFC diminta',value:sfcs.length},{label:'Berhasil dihapus',value:totals.deleted},{label:'Tidak ditemukan',value:totals.notFound}]);
          renderMultiResults(rows, 'Penghapusan selesai. Data yang dihapus tercatat di audit log.');
        } else {
          showMultiSummary([{label:'SFC diminta',value:sfcs.length},{label:'Berhasil dipindahkan',value:totals.moved},{label:'Sedang dipinjam',value:totals.borrowed},{label:'Tidak dipindahkan',value:totals.notFound + totals.alreadyThere + totals.capacitySkipped}]);
          renderMultiResults(rows, 'Transfer selesai ke ' + targetPallet + '. SFC yang sudah berada di palet tujuan tidak dipindahkan ulang.');
        }
        showToast('Operasi selesai untuk ' + sfcs.length.toLocaleString('id-ID') + ' SFC.');
        loadDashboard();
      } catch (err) {
        showToast('Operasi terhenti: ' + err.message + '. Jalankan kembali untuk sisa data yang belum diproses.', 'error');
      } finally {
        btn.disabled = false; btn.classList.remove('opacity-60');
      }
    }
    function exportMultiResults() {
      if (!multiResultRows.length) return;
      const columns = ['sfc','pallet_id','status','borrowed_by','result'];
      const csv = [columns.join(','), ...multiResultRows.map(row => columns.map(key => '"' + String(row[key] ?? '').replace(/"/g,'""') + '"').join(','))].join('\r\n');
      const blob = new Blob(['\uFEFF' + csv], {type:'text/csv;charset=utf-8;'});
      const url = URL.createObjectURL(blob); const a = document.createElement('a');
      a.href = url; a.download = 'hasil_multi_sfc_' + new Date().toISOString().slice(0,10) + '.csv'; a.click(); URL.revokeObjectURL(url);
    }

    updateBulkOperationUI();
    renderBarcode('pallet-barcode-box', currentActivePalletId, 72, 2.3);
    window.addEventListener('DOMContentLoaded', loadDashboard);
  </script>
</body>
</html>`;

app.get('*', (req, res) => {
  res.setHeader('Content-Type', 'text/html');
  res.send(htmlPage);
});

const PORT = process.env.PORT || 3000;
if (require.main === module) {
  app.listen(PORT, () => console.log(`Server berjalan di port ${PORT}`));
}
module.exports = app;

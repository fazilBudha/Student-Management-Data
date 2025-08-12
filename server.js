const express = require('express');
const mongoose = require('mongoose');
const path = require('path');
const session = require('express-session');
const multer = require('multer');
const ExcelJS = require('exceljs');
require('dotenv').config();

const app = express();
app.use(express.json());

// --- Config from env (with sensible defaults) ---
const {
  MONGO_URI,
  ADMIN_EMAIL,
  ADMIN_PASS,
  SESSION_SECRET
} = process.env;

if (!MONGO_URI) {
  console.error('MONGO_URI missing in .env');
  process.exit(1);
}

// --- Mongoose connect ---
mongoose
  .connect(MONGO_URI, { useNewUrlParser: true, useUnifiedTopology: true })
  .then(()=>console.log('MongoDB connected'))
  .catch(err => { console.error(err); process.exit(1); });

// --- Session (simple, server-memory, resets on restart) ---
app.use(session({
  secret: SESSION_SECRET,
  resave: false,
  saveUninitialized: false,
  cookie: { maxAge: 1000 * 60 * 60 * 24 } // 1 day
}));

// --- Models ---
const studentSchema = new mongoose.Schema({}, { strict: false });
const batchSchema = new mongoose.Schema({
  name: { type: String, required: true, unique: true },
  columns: { type: [String], default: [] },
  students: { type: [studentSchema], default: [] }
}, { timestamps: true });

const Batch = mongoose.model('Batch', batchSchema);

// --- Auth helpers & middleware ---
function requireAuth(req, res, next) {
  if (req.session && req.session.user && req.session.user.email) return next();
  return res.status(401).json({ error: 'Unauthorized' });
}

// Login route (POST /api/login) — use JSON { email, password }
app.post('/api/login', (req, res) => {
  const { email, password } = req.body || {};
  if (!email || !password) return res.status(400).json({ error: 'email & password required' });

  if (email === ADMIN_EMAIL && password === ADMIN_PASS) {
    req.session.user = { email };
    return res.json({ email });
  }
  return res.status(401).json({ error: 'Invalid credentials' });
});

// Logout
app.post('/api/logout', (req, res) => {
  req.session.destroy(err => {
    if (err) return res.status(500).json({ error: 'Logout failed' });
    res.clearCookie('connect.sid');
    return res.json({ ok: true });
  });
});

// Check session
app.get('/api/auth', (req, res) => {
  if (req.session && req.session.user && req.session.user.email) {
    return res.json({ email: req.session.user.email });
  }
  return res.status(401).json({ error: 'Not logged in' });
});

// ---------- API Routes (protected) ----------
const apiBase = '/api/batches';

// list batches (lightweight)
app.get('/api/batches', requireAuth, async (req, res) => {
  try {
    // return the full students too since frontend expects counts and will fetch single batch when needed
    const batches = await Batch.find({}, { name:1, columns:1, students:1, createdAt:1 }).sort({ createdAt: -1 });
    res.json(batches);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// get all batches full (for View All)
app.get('/api/batches/all', requireAuth, async (req, res) => {
  try {
    const batches = await Batch.find({}).sort({ createdAt: -1 });
    res.json(batches);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// create batch (duplicate check, case-insensitive)
app.post('/api/batches', requireAuth, async (req, res) => {
  try {
    const name = (req.body.name || '').trim();
    if (!name) return res.status(400).json({ error: 'name required' });

    const exists = await Batch.findOne({ name: { $regex: `^${escapeRegExp(name)}$`, $options: 'i' } });
    if (exists) return res.status(400).json({ error: 'Batch name already exists' });

    const b = new Batch({ name, columns: [], students: [] });
    await b.save();
    res.status(201).json(b);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// get single batch
app.get('/api/batches/:id', requireAuth, async (req,res) => {
  try {
    const b = await Batch.findById(req.params.id);
    if (!b) return res.status(404).json({ error: 'Batch not found' });
    res.json(b);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// rename batch (duplicate check)
app.put('/api/batches/:id/rename', requireAuth, async (req,res) => {
  try {
    const name = (req.body.name || '').trim();
    if (!name) return res.status(400).json({ error: 'name required' });

    const dup = await Batch.findOne({ _id: { $ne: req.params.id }, name: { $regex: `^${escapeRegExp(name)}$`, $options: 'i' } });
    if (dup) return res.status(400).json({ error: 'Another batch with that name exists' });

    const b = await Batch.findByIdAndUpdate(req.params.id, { name }, { new: true });
    if (!b) return res.status(404).json({ error: 'Batch not found' });
    res.json(b);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// delete batch
app.delete('/api/batches/:id', requireAuth, async (req,res) => {
  try {
    const b = await Batch.findByIdAndDelete(req.params.id);
    if (!b) return res.status(404).json({ error: 'Batch not found' });
    res.json({ message: 'Deleted' });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// add column (no duplicates)
app.post('/api/batches/:id/columns', requireAuth, async (req,res) => {
  try {
    const column = (req.body.column || '').trim();
    if (!column) return res.status(400).json({ error: 'column required' });

    const b = await Batch.findById(req.params.id);
    if (!b) return res.status(404).json({ error: 'Batch not found' });

    if (b.columns.some(c => c.toLowerCase() === column.toLowerCase())) return res.status(400).json({ error: 'Column exists' });

    b.columns.push(column);
    // ensure all students have the new key
    b.students = b.students.map(s => ({ ...s.toObject ? s.toObject() : s, [column]: '' }));
    await b.save();
    res.json(b);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// remove column by index
app.delete('/api/batches/:id/columns/:colIndex', requireAuth, async (req,res) => {
  try {
    const idx = parseInt(req.params.colIndex, 10);
    const b = await Batch.findById(req.params.id);
    if (!b) return res.status(404).json({ error: 'Batch not found' });
    if (isNaN(idx) || idx < 0 || idx >= b.columns.length) return res.status(400).json({ error: 'invalid column index' });

    const colName = b.columns[idx];
    b.columns.splice(idx,1);
    b.students = b.students.map(s => {
      const copy = s.toObject ? s.toObject() : { ...s };
      delete copy[colName];
      return copy;
    });
    await b.save();
    res.json(b);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// add student (duplicate name check optional — check by given key 'Name' if present)
app.post('/api/batches/:id/students', requireAuth, async (req,res) => {
  try {
    const data = req.body || {};
    const b = await Batch.findById(req.params.id);
    if (!b) return res.status(404).json({ error: 'Batch not found' });

    // optional duplicate detection: if batch has "Name" column, check case-insensitive duplicates
    if (b.columns.map(c=>c.toLowerCase()).includes('name')) {
      const incomingName = (data['Name'] || data['name'] || '').toString().trim();
      if (incomingName) {
        const dup = b.students.find(s => ((s.Name||s.name||'') + '').toLowerCase() === incomingName.toLowerCase());
        if (dup) return res.status(400).json({ error: 'Student with this name already exists in batch' });
      }
    }

    // ensure columns keys exist
    b.columns.forEach(c => { if (data[c] === undefined) data[c] = ''; });
    b.students.push(data);
    await b.save();
    res.status(201).json(b);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// update student by mongo _id
app.put('/api/batches/:batchId/students/:studentId', requireAuth, async (req, res) => {
  try {
    const { batchId, studentId } = req.params;
    const updates = req.body;

    const batch = await Batch.findById(batchId);
    if (!batch) return res.status(404).json({ error: "Batch not found" });

    const student = batch.students.id(studentId);
    if (!student) return res.status(404).json({ error: "Student not found" });

    Object.keys(updates).forEach(key => {
      student[key] = updates[key];
    });

    await batch.save();

    // <-- IMPORTANT: return the full updated batch object (fixes frontend edit flow)
    res.json(batch);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// delete student
app.delete('/api/batches/:batchId/students/:studentId', requireAuth, async (req,res) => {
  try {
    const { batchId, studentId } = req.params;
    const b = await Batch.findById(batchId);
    if (!b) return res.status(404).json({ error: 'Batch not found' });
    const sdoc = b.students.id(studentId);
    if (!sdoc) return res.status(404).json({ error: 'Student not found' });
    sdoc.deleteOne();
    await b.save();
    res.json(b);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// search (simple)
app.get('/api/batches/:id/search', requireAuth, async (req,res) => {
  try {
    const q = (req.query.q || '').toLowerCase();
    const b = await Batch.findById(req.params.id);
    if (!b) return res.status(404).json({ error: 'Batch not found' });
    if (!q) return res.json(b.students);
    const matches = b.students.filter(s => JSON.stringify(s).toLowerCase().includes(q));
    res.json(matches);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// -------- Import students from Excel into an existing batch --------
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 } // 10MB
});

app.post('/api/batches/:id/import', requireAuth, upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: 'file required (.xlsx)' });

    const batch = await Batch.findById(req.params.id);
    if (!batch) return res.status(404).json({ error: 'Batch not found' });

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(req.file.buffer);
    const ws = workbook.worksheets[0];
    if (!ws) return res.status(400).json({ error: 'No worksheet found' });

    const headerRow = ws.getRow(1);
    let headers = (headerRow.values || []).slice(1).map(v => (v && v.text) ? v.text : (v ?? ''))
      .map(String).map(s => s.trim()).filter(s => s.length);
    if (!headers.length) return res.status(400).json({ error: 'Header row is empty' });

    // Merge headers into columns (case-insensitive)
    const lowerExisting = new Set((batch.columns || []).map(c => c.toLowerCase()));
    headers.forEach(h => { if (!lowerExisting.has(h.toLowerCase())) batch.columns.push(h); });

    // Ensure all existing students have keys for any new columns
    const ensuredCols = batch.columns;
    batch.students = batch.students.map(s => {
      const obj = s.toObject ? s.toObject() : { ...s };
      ensuredCols.forEach(c => { if (obj[c] === undefined) obj[c] = ''; });
      return obj;
    });

    // Read data rows and append students
    for (let r = 2; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      if (!row || row.cellCount === 0) continue;
      const student = {};
      let hasValue = false;
      headers.forEach((h, i) => {
        const cell = row.getCell(i + 1).value;
        const val = (cell && cell.text) ? cell.text : (cell && cell.result !== undefined ? cell.result : cell);
        if (val !== null && val !== undefined && String(val).trim() !== '') hasValue = true;
        student[h] = val ?? '';
      });
      if (hasValue) {
        // Ensure all columns exist
        ensuredCols.forEach(c => { if (student[c] === undefined) student[c] = ''; });
        batch.students.push(student);
      }
    }

    await batch.save();
    res.json(batch);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});
// export a batch to Excel
app.get('/api/batches/:id/export', requireAuth, async (req, res) => {
  try {
    const batch = await Batch.findById(req.params.id);
    if (!batch) return res.status(404).json({ error: 'Batch not found' });

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet(batch.name || 'Batch');

    // Header row
    worksheet.addRow(batch.columns);

    // Data rows
    batch.students.forEach(student => {
      const row = (batch.columns || []).map(col => student[col] ?? '');
      worksheet.addRow(row);
    });

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    const safeName = String(batch.name || 'batch').replace(/\s+/g, '_');
    res.setHeader('Content-Disposition', `attachment; filename="${safeName}.xlsx"`);

    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// --- static UI (after API) ---
app.use(express.static(path.join(__dirname)));

app.get(/.*/, (req,res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

// Util
function escapeRegExp(string) {
  return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// Start
const PORT = process.env.PORT || 5000;
app.listen(PORT, ()=>console.log(`Server listening on ${PORT}`));

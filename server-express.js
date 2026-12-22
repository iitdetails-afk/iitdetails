const express = require('express');
const fs = require('fs');
const path = require('path');
const https = require('https');
const crypto = require('crypto');
const os = require('os');
const zlib = require('zlib');
const excelDb = require('./excel-db');
const GoogleSheetsSync = require('./google-sheets-sync');

const app = express();
const port = process.env.PORT || 5000;
// On Vercel, only /tmp is writable. Use it for data files in production.
const isVercel = !!process.env.VERCEL;
const dataDir = isVercel ? '/tmp/data' : path.join(__dirname, 'data');
const submissionsFile = path.join(dataDir, 'submissions.json');
const detailsFile = path.join(dataDir, 'details.json');
const adminConfigFile = path.join(dataDir, 'admin_config.json');
const staffFile = path.join(dataDir, 'staff.json');
const leavesFile = path.join(dataDir, 'leaves.json');
const tasksFile = path.join(dataDir, 'tasks.json');
const notificationsFile = path.join(dataDir, 'notifications.json');
const addressesFile = path.join(dataDir, 'addresses.json');
const historyFile = path.join(dataDir, 'submission_history.json');
const syncStateFile = path.join(dataDir, 'sync_state.json');
const deletedIdsFile = path.join(dataDir, 'deleted_ids.json');
const excelDatabaseFile = path.join(dataDir, 'database.xlsx');
const excelDatabasePublicFile = path.join(__dirname, 'database.xlsx');
const googleSheetsConfigFile = path.join(dataDir, 'google_sheets_config.json');
const backendPortFile = path.join(__dirname, '.backend-port');

// Seed config from project data directory if running in ephemeral /tmp (e.g. Vercel or cloud container)
const projectDataDir = path.join(__dirname, 'data');
if (!fs.existsSync(dataDir)) {
  try { fs.mkdirSync(dataDir, { recursive: true }); } catch (e) {}
}
if (dataDir !== projectDataDir && fs.existsSync(projectDataDir)) {
  ['google_sheets_config.json', 'database.xlsx', 'admin_config.json', 'submissions.json', 'staff.json', 'addresses.json', 'submission_history.json'].forEach(f => {
    const src = path.join(projectDataDir, f);
    const dest = path.join(dataDir, f);
    if (fs.existsSync(src) && !fs.existsSync(dest)) {
      try { fs.copyFileSync(src, dest); } catch (e) {}
    }
  });
}

const googleSheetsSync = new GoogleSheetsSync(googleSheetsConfigFile);

// ── Single admin session (in-memory) ──────────────────────────────────
let adminSession = { token: null, loginAt: null };

function generateToken() {
  return crypto.randomBytes(32).toString('hex');
}

const TOKEN_SECRET = 'iit_super_secret_token_key_2026';

function hashPassword(password, salt) {
  return crypto.pbkdf2Sync(password, salt, 1000, 64, 'sha512').toString('hex');
}

function generateSessionToken(payload) {
  const header = Buffer.from(JSON.stringify({ alg: 'HS256', typ: 'JWT' })).toString('base64').replace(/=/g, '');
  const body = Buffer.from(JSON.stringify(payload)).toString('base64').replace(/=/g, '');
  const signature = crypto.createHmac('sha256', TOKEN_SECRET).update(`${header}.${body}`).digest('base64').replace(/=/g, '').replace(/\+/g, '-').replace(/\//g, '_');
  return `${header}.${body}.${signature}`;
}

function verifySessionToken(token) {
  if (!token) return null;
  const parts = token.split('.');
  if (parts.length !== 3) return null;
  const [header, body, signature] = parts;
  const expectedSig = crypto.createHmac('sha256', TOKEN_SECRET).update(`${header}.${body}`).digest('base64').replace(/=/g, '').replace(/\+/g, '-').replace(/\//g, '_');
  if (signature !== expectedSig) return null;
  try {
    return JSON.parse(Buffer.from(body, 'base64').toString('utf8'));
  } catch {
    return null;
  }
}

function getAdminConfig() {
  return readJson(adminConfigFile, { pin: '1234', officeStartTime: '10:00', officeEndTime: '18:30' });
}

function getAdminPin() {
  const cfg = getAdminConfig();
  return cfg.pin || '1234';
}

function isValidToken(token) {
  if (!token) return false;
  const payload = verifySessionToken(token);
  return payload && payload.role === 'admin';
}

function getAuthToken(req) {
  const auth = req.headers['authorization'] || '';
  if (auth.startsWith('Bearer ')) return auth.slice(7).trim();
  return '';
}

function requireAdmin(req, res, next) {
  const token = getAuthToken(req);
  if (!isValidToken(token)) {
    return res.status(401).json({ success: false, error: 'Unauthorized — admin login required' });
  }
  next();
}

function requireStaff(req, res, next) {
  const token = getAuthToken(req);
  const payload = verifySessionToken(token);
  if (!payload || payload.role !== 'staff') {
    return res.status(401).json({ success: false, error: 'Unauthorized — staff login required' });
  }
  req.staffId = payload.staffId;
  next();
}

app.use(express.json({ limit: '50mb' }));

// ── Lightweight Gzip Compression for API JSON & HTML > 1KB ──
app.use((req, res, next) => {
  const accept = String(req.headers['accept-encoding'] || '');
  if (!accept.includes('gzip') || req.path === '/api/events') return next();
  const origJson = res.json.bind(res);
  res.json = (body) => {
    const str = JSON.stringify(body);
    if (str.length < 1024) return origJson(body);
    zlib.gzip(Buffer.from(str, 'utf8'), (err, gz) => {
      if (err || res.headersSent) return origJson(body);
      res.setHeader('Content-Encoding', 'gzip');
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.setHeader('Vary', 'Accept-Encoding');
      res.end(gz);
    });
    return res;
  };
  next();
});

app.use(express.static(__dirname, { maxAge: isVercel ? '5m' : 0 }));

// ── Rate Limiting (120 API requests / min per IP) with periodic leak-free cleanup ──
const apiRateMap = new Map();
setInterval(() => {
  const cutoff = Date.now() - 60000;
  for (const [k, v] of apiRateMap.entries()) {
    if (v.start < cutoff) apiRateMap.delete(k);
  }
}, 300000).unref();
app.use('/api/', (req, res, next) => {
  const ip = req.ip || req.connection?.remoteAddress || 'unknown';
  const now = Date.now();
  let rec = apiRateMap.get(ip);
  if (!rec || now - rec.start > 60000) {
    rec = { start: now, count: 1 };
    apiRateMap.set(ip, rec);
  } else {
    rec.count += 1;
  }
  if (rec.count > 120) {
    return res.status(429).json({ success: false, error: 'Too many requests. Please slow down.' });
  }
  next();
});

// ── Real-Time Server-Sent Events (SSE) for Multi-Device Auto-Refresh ──
const sseClients = new Set();
app.get('/api/events', (req, res) => {
  res.setHeader('Content-Type', 'text/event-stream');
  res.setHeader('Cache-Control', 'no-cache');
  res.setHeader('Connection', 'keep-alive');
  res.flushHeaders?.();
  res.write(`data: ${JSON.stringify({ type: 'connected', ts: Date.now() })}\n\n`);
  sseClients.add(res);
  req.on('close', () => sseClients.delete(res));
});

function broadcastDataChange(entityType, action, recordId) {
  const payload = JSON.stringify({ type: 'data-changed', entityType, action, recordId, ts: Date.now() });
  sseClients.forEach(client => {
    try {
      client.write(`data: ${payload}\n\n`);
    } catch (e) {
      sseClients.delete(client);
    }
  });
}

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

app.get('/details', (req, res) => {
  res.redirect('/details.html');
});

app.get('/form', (req, res) => {
  res.redirect('/form.html');
});

app.get('/ss', (req, res) => {
  res.redirect('/ss.html');
});

function syncDatabaseToExcel() {
  try {
    const submissions = readJson(submissionsFile, []);
    const staff = readJson(staffFile, []);
    const addresses = readJson(addressesFile, []);
    excelDb.saveToExcelFile(excelDatabaseFile, submissions, staff, addresses);
    if (excelDatabaseFile !== excelDatabasePublicFile) {
      try { excelDb.saveToExcelFile(excelDatabasePublicFile, submissions, staff, addresses); } catch(e) {}
    }
  } catch (err) {
    console.error('[ExcelDB] Error in syncDatabaseToExcel:', err);
  }
}

let excelSyncTimer = null;
function scheduleDatabaseToExcel(delay = 400) {
  if (excelSyncTimer) clearTimeout(excelSyncTimer);
  excelSyncTimer = setTimeout(() => {
    excelSyncTimer = null;
    syncDatabaseToExcel();
  }, delay);
}

let isBackgroundPulling = false;
let lastPullTimestamp = 0;

function triggerBackgroundPull() {
  const now = Date.now();
  if (isBackgroundPulling || (now - lastPullTimestamp < 30000) || !googleSheetsSync.isConfigured()) {
    return;
  }
  // Never pull over unsynced local edits/deletes; wait for retryPendingCloudSync to push first
  const history = readJson(historyFile, []);
  if (history.some(h => h.syncStatus === 'Pending' || h.syncStatus === 'Failed')) {
    return;
  }
  isBackgroundPulling = true;
  setImmediate(async () => {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets();
      lastPullTimestamp = Date.now();
      if (pulled && pulled.success) {
        let updated = false;
        if (Array.isArray(pulled.students) && pulled.students.length > 0) {
          const local = readJson(submissionsFile, []);
          const cleanRemote = filterNotDeleted('students', pulled.students, 'submissionId');
          const merged = local.length === 0 ? cleanRemote : mergeById(local, cleanRemote, 'submissionId');
          writeJson(submissionsFile, merged, { skipCloudSync: true });
          updated = true;
        }
        if (Array.isArray(pulled.staff) && pulled.staff.length > 0) {
          const local = readJson(staffFile, []);
          const cleanRemote = filterNotDeleted('staff', pulled.staff, 'staffId');
          const merged = local.length === 0 ? cleanRemote : mergeById(local, cleanRemote, 'staffId');
          writeJson(staffFile, merged, { skipCloudSync: true });
          updated = true;
        }
        if (Array.isArray(pulled.addresses) && pulled.addresses.length > 0) {
          const local = readJson(addressesFile, []);
          const cleanRemote = filterNotDeleted('addresses', pulled.addresses, 'id');
          const merged = local.length === 0 ? cleanRemote : mergeById(local, cleanRemote, 'id');
          writeJson(addressesFile, merged, { skipCloudSync: true });
          updated = true;
        }
        if (updated) {
          scheduleDatabaseToExcel(200);
          console.log(`[GoogleSheets] Live background sync pulled ${pulled.students?.length || 0} students, ${pulled.staff?.length || 0} staff, ${pulled.addresses?.length || 0} addresses.`);
        }
      }
    } catch (e) {
      console.warn('[GoogleSheets] Background pull warning:', e.message);
    } finally {
      isBackgroundPulling = false;
    }
  });
}

function getDeletedTypeForKey(idKey) {
  if (idKey === 'submissionId') return 'students';
  if (idKey === 'staffId') return 'staff';
  return 'addresses';
}

function getDeletedMap(type) {
  const data = readJson(deletedIdsFile, { students: [], staff: [], addresses: [] });
  const map = new Map();
  (data[type] || []).forEach(entry => {
    if (typeof entry === 'string') {
      map.set(entry.trim().toLowerCase(), 0);
    } else if (entry && entry.id) {
      map.set(String(entry.id).trim().toLowerCase(), Date.parse(entry.deletedAt || '') || 0);
    }
  });
  return map;
}

function isRecordTombstoned(deletedMap, item) {
  if (!item || !deletedMap || deletedMap.size === 0) return false;
  const key = item.submissionId || item.staffId || item.id;
  if (!key) return false;
  const k = String(key).trim().toLowerCase();
  if (!deletedMap.has(k)) return false;
  const deletedAtMs = deletedMap.get(k) || 0;
  const itemTs = Date.parse(item.updatedAt || item.submittedAt || item.createdAt || '') || 0;
  // If the remote record was created/updated AFTER the deletion, it is a new record reusing the ID
  if (deletedAtMs > 0 && itemTs > deletedAtMs) return false;
  return true;
}

function recordDeletedId(type, id) {
  if (!id) return;
  const data = readJson(deletedIdsFile, { students: [], staff: [], addresses: [] });
  const list = Array.isArray(data[type]) ? data[type] : [];
  const norm = String(id).trim().toLowerCase();
  const filtered = list.filter(x => (typeof x === 'string' ? x : x && x.id ? x.id : '').trim().toLowerCase() !== norm);
  filtered.push({ id: String(id).trim(), deletedAt: new Date().toISOString() });
  if (filtered.length > 500) filtered.splice(0, filtered.length - 500);
  data[type] = filtered;
  writeJson(deletedIdsFile, data, { skipCloudSync: true });
}

function clearDeletedId(type, id) {
  if (!id) return;
  const data = readJson(deletedIdsFile, { students: [], staff: [], addresses: [] });
  const list = Array.isArray(data[type]) ? data[type] : [];
  const norm = String(id).trim().toLowerCase();
  const next = list.filter(x => (typeof x === 'string' ? x : x && x.id ? x.id : '').trim().toLowerCase() !== norm);
  if (next.length !== list.length) {
    data[type] = next;
    writeJson(deletedIdsFile, data, { skipCloudSync: true });
  }
}

function filterNotDeleted(type, list, idKey) {
  if (!Array.isArray(list)) return [];
  const deletedMap = getDeletedMap(type);
  if (deletedMap.size === 0) return list;
  return list.filter(item => {
    const key = item && item[idKey];
    if (!key) return true;
    return !isRecordTombstoned(deletedMap, { ...item, [idKey]: key });
  });
}

function mergeById(localList, remoteList, idKey) {
  const deletedMap = getDeletedMap(getDeletedTypeForKey(idKey));
  const map = new Map();
  if (Array.isArray(remoteList)) {
    remoteList.forEach(item => {
      const key = item[idKey];
      if (key && !isRecordTombstoned(deletedMap, item)) {
        map.set(String(key).trim().toLowerCase(), item);
      }
    });
  }
  if (Array.isArray(localList)) {
    localList.forEach(item => {
      const key = item[idKey];
      if (key) {
        const k = String(key).trim().toLowerCase();
        const existing = map.get(k);
        if (!existing) {
          map.set(k, item);
        } else {
          const localTs = Date.parse(item.updatedAt || '') || 0;
          const remoteTs = Date.parse(existing.updatedAt || '') || 0;
          if (remoteTs > localTs && localTs > 0) {
            map.set(k, { ...item, ...existing });
          } else {
            map.set(k, { ...existing, ...item });
          }
        }
      } else {
        map.set('TEMP_' + Math.random(), item);
      }
    });
  }
  return Array.from(map.values());
}

async function autoRestoreFromGoogleSheets() {
  if (!googleSheetsSync.isConfigured()) return;
  try {
    const pulled = await googleSheetsSync.pullFromGoogleSheets();
    if (pulled.success) {
      if (pulled.students && pulled.students.length > 0) {
        const localSubs = readJson(submissionsFile, []);
        const cleanRemote = filterNotDeleted('students', pulled.students, 'submissionId');
        const merged = localSubs.length === 0 ? cleanRemote : mergeById(localSubs, cleanRemote, 'submissionId');
        writeJson(submissionsFile, merged, { skipCloudSync: true });
      }
      if (pulled.staff && pulled.staff.length > 0) {
        const localStaff = readJson(staffFile, []);
        const cleanRemote = filterNotDeleted('staff', pulled.staff, 'staffId');
        const merged = localStaff.length === 0 ? cleanRemote : mergeById(localStaff, cleanRemote, 'staffId');
        writeJson(staffFile, merged, { skipCloudSync: true });
      }
      if (pulled.addresses && pulled.addresses.length > 0) {
        const localAddr = readJson(addressesFile, []);
        const cleanRemote = filterNotDeleted('addresses', pulled.addresses, 'id');
        const merged = localAddr.length === 0 ? cleanRemote : mergeById(localAddr, cleanRemote, 'id');
        writeJson(addressesFile, merged, { skipCloudSync: true });
      }
      scheduleDatabaseToExcel(300);
      console.log(`[GoogleSheets] Live auto-restore successful: ${pulled.students?.length || 0} students, ${pulled.staff?.length || 0} staff, ${pulled.addresses?.length || 0} addresses.`);
    }
  } catch (err) {
    console.warn('[GoogleSheets] Auto-restore warning:', err.message);
  }
}

function ensureDataFiles() {
  if (!fs.existsSync(dataDir)) fs.mkdirSync(dataDir, { recursive: true });
  if (!fs.existsSync(submissionsFile)) fs.writeFileSync(submissionsFile, '[]', 'utf8');
  if (!fs.existsSync(detailsFile)) fs.writeFileSync(detailsFile, '{}', 'utf8');
  if (!fs.existsSync(adminConfigFile)) fs.writeFileSync(adminConfigFile, JSON.stringify({ pin: '1234' }, null, 2), 'utf8');
  if (!fs.existsSync(staffFile)) fs.writeFileSync(staffFile, '[]', 'utf8');
  if (!fs.existsSync(leavesFile)) fs.writeFileSync(leavesFile, '[]', 'utf8');
  if (!fs.existsSync(tasksFile)) fs.writeFileSync(tasksFile, '[]', 'utf8');
  if (!fs.existsSync(notificationsFile)) fs.writeFileSync(notificationsFile, '[]', 'utf8');
  if (!fs.existsSync(addressesFile)) fs.writeFileSync(addressesFile, '[]', 'utf8');
  if (!fs.existsSync(historyFile)) fs.writeFileSync(historyFile, '[]', 'utf8');
  if (!fs.existsSync(syncStateFile)) fs.writeFileSync(syncStateFile, JSON.stringify({ status: 'Synced', lastSyncAt: null, lastError: null }, null, 2), 'utf8');
  if (!fs.existsSync(deletedIdsFile)) fs.writeFileSync(deletedIdsFile, JSON.stringify({ students: [], staff: [], addresses: [] }, null, 2), 'utf8');

  // Check if permanent Excel database exists to restore empty files
  const excelTarget = fs.existsSync(excelDatabaseFile) ? excelDatabaseFile : (fs.existsSync(excelDatabasePublicFile) ? excelDatabasePublicFile : null);
  const currentSubmissions = readJson(submissionsFile, []);
  const currentStaff = readJson(staffFile, []);
  const currentAddresses = readJson(addressesFile, []);

  if (excelTarget && currentSubmissions.length === 0 && currentStaff.length === 0 && currentAddresses.length === 0) {
    const restored = excelDb.readFromExcelFile(excelTarget);
    if (restored) {
      if (restored.staff && restored.staff.length > 0) fs.writeFileSync(staffFile, JSON.stringify(restored.staff, null, 2), 'utf8');
      if (restored.submissions && restored.submissions.length > 0) fs.writeFileSync(submissionsFile, JSON.stringify(restored.submissions, null, 2), 'utf8');
      if (restored.addresses && restored.addresses.length > 0) fs.writeFileSync(addressesFile, JSON.stringify(restored.addresses, null, 2), 'utf8');
      console.log(`[ExcelDB] Auto-restored data from Excel database (${restored.staff.length} staff, ${restored.submissions.length} students, ${restored.addresses.length} addresses)`);
    }
  }

  // Ensure Excel database is synced with current data
  syncDatabaseToExcel();

  // If Google Sheets is configured, trigger auto-restore in background on startup
  if (googleSheetsSync.isConfigured()) {
    autoRestoreFromGoogleSheets();
  }
}

const jsonCache = new Map();

function readJson(filePath, fallback) {
  if (jsonCache.has(filePath)) {
    return jsonCache.get(filePath);
  }
  try {
    const parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
    jsonCache.set(filePath, parsed);
    return parsed;
  } catch {
    return fallback;
  }
}

function writeJson(filePath, data, options = {}) {
  jsonCache.set(filePath, data);
  fs.writeFileSync(filePath, JSON.stringify(data, null, 2), 'utf8');
  if (filePath === submissionsFile || filePath === staffFile || filePath === addressesFile) {
    scheduleDatabaseToExcel(400);
    if (!options.skipCloudSync && !isVercel) {
      try {
        googleSheetsSync.triggerAutoSync(
          () => readJson(submissionsFile, []),
          () => readJson(staffFile, []),
          () => readJson(addressesFile, [])
        );
      } catch (e) {
        console.warn('[GoogleSheets] AutoSync error:', e);
      }
    }
  }
}

function getSyncState() {
  return readJson(syncStateFile, { status: 'Synced', lastSyncAt: null, lastError: null });
}

function updateSyncState(patch) {
  try {
    const next = { ...getSyncState(), ...patch };
    fs.writeFileSync(syncStateFile, JSON.stringify(next, null, 2), 'utf8');
    return next;
  } catch (e) {
    return getSyncState();
  }
}

function recordSubmissionHistory({ recordType, referenceId, action, summary, syncStatus = 'Pending', submittedBy = 'System', previousData = null, updatedData = null }) {
  try {
    const list = readJson(historyFile, []);
    const now = new Date();
    const idNum = list.length + 1;
    const entry = {
      id: `HIST-${String(idNum).padStart(4, '0')}`,
      recordType: recordType || 'System',
      referenceId: referenceId || '',
      action: action || 'Created',
      summary: summary || '',
      previousData: previousData || null,
      updatedData: updatedData || null,
      submissionDate: now.toISOString().slice(0, 10),
      submissionTime: now.toTimeString().slice(0, 8),
      createdAt: now.toISOString(),
      updatedAt: now.toISOString(),
      syncStatus,
      submittedBy: submittedBy || 'Admin / User'
    };
    list.push(entry);
    fs.writeFileSync(historyFile, JSON.stringify(list, null, 2), 'utf8');
    return entry;
  } catch (e) {
    console.warn('[History] Could not record submission history:', e.message);
    return null;
  }
}

function updateHistorySyncStatus(historyId, syncStatus) {
  if (!historyId) return;
  try {
    const list = readJson(historyFile, []);
    const idx = list.findIndex(h => h.id === historyId);
    if (idx !== -1) {
      list[idx].syncStatus = syncStatus;
      list[idx].updatedAt = new Date().toISOString();
      fs.writeFileSync(historyFile, JSON.stringify(list, null, 2), 'utf8');
    }
  } catch (e) {}
}

function sendIfFileExists(res, fileName) {
  const safePath = path.join(__dirname, fileName);
  if (fs.existsSync(safePath) && fs.statSync(safePath).isFile()) {
    res.sendFile(safePath);
    return true;
  }
  return false;
}

ensureDataFiles();

app.get('/api/health', (req, res) => {
  res.json({ status: 'ok' });
});

app.get('/api/sync/status', (req, res) => {
  const cfg = googleSheetsSync.getConfig();
  res.json({
    success: true,
    configured: googleSheetsSync.isConfigured(),
    spreadsheetName: cfg.spreadsheetName || 'IIT Database Master',
    spreadsheetUrl: cfg.spreadsheetUrl || '',
    autoSync: !!cfg.autoSync,
    lastSyncTime: cfg.lastSyncTime || null,
    lastSyncStatus: cfg.lastSyncStatus || null,
    lastSyncCounts: cfg.lastSyncCounts || null
  });
});

app.post('/api/details', (req, res) => {
  writeJson(detailsFile, req.body);
  res.json({ success: true, saved: req.body });
});

app.get('/api/details', (req, res) => {
  res.json(readJson(detailsFile, {}));
});

function getNextSubmissionId(submissions) {
  let maxId = 0;
  submissions.forEach(s => {
    if (s.submissionId && s.submissionId.startsWith('ID-')) {
      const num = parseInt(s.submissionId.substring(3), 10);
      if (!isNaN(num) && num > maxId) {
        maxId = num;
      }
    }
  });
  return `ID-${String(maxId + 1).padStart(4, '0')}`;
}



// Fast lookup endpoint for student user panel to find and alter existing submissions (cross-device via Google Sheets)
app.get('/api/submission-lookup', async (req, res) => {
  const q = (req.query.q || '').trim();
  if (!q) return res.status(400).json({ error: 'Query parameter q is required' });
  let submissions = readJson(submissionsFile, []);
  const cleanQ = q.replace(/\D/g, '');
  const lowerQ = q.toLowerCase();

  const findMatch = (list) => list.find(s => {
    if (s.submissionId && s.submissionId.toLowerCase() === lowerQ) return true;
    if (s.email && s.email.trim().toLowerCase() === lowerQ) return true;
    if (s.mobile1 && s.mobile1.trim() === q) return true;
    if (cleanQ.length >= 10) {
      const s1 = (s.mobile1 || '').replace(/\D/g, '');
      const s2 = (s.mobile2 || '').replace(/\D/g, '');
      if (s1.endsWith(cleanQ.slice(-10)) || s2.endsWith(cleanQ.slice(-10))) return true;
    }
    return false;
  });

  let found = findMatch(submissions);

  // If not found locally (or on Vercel serverless), pull live from Google Sheets across all devices
  if ((!found || isVercel) && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: !found || isVercel });
      if (pulled.success && Array.isArray(pulled.students) && pulled.students.length > 0) {
        submissions = mergeById(submissions, pulled.students, 'submissionId');
        writeJson(submissionsFile, submissions, { skipCloudSync: true });
        found = findMatch(submissions);
      }
    } catch (e) {
      console.warn('[GoogleSheets] Lookup pull warning:', e.message);
    }
  }

  if (found) {
    res.json({ success: true, submission: found });
  } else {
    res.json({ success: false, message: 'No matching submission found' });
  }
});

app.post('/api/submit', async (req, res) => {
  let submissions = readJson(submissionsFile, []);
  const payload = req.body || {};

  // On Vercel serverless, merge with live Google Sheets before checking duplicates or assigning ID-XXXX
  if (isVercel && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: true });
      if (pulled.success && Array.isArray(pulled.students) && pulled.students.length > 0) {
        submissions = mergeById(submissions, pulled.students, 'submissionId');
      }
    } catch (e) {}
  }
  
  // Find if record already exists by submissionId, or by email, or by name + phone
  let targetIndex = -1;
  if (payload.submissionId && payload.submissionId !== 'N/A' && payload.submissionId !== '') {
    targetIndex = submissions.findIndex(s => s.submissionId === payload.submissionId);
  }
  if (targetIndex === -1 && payload.email && payload.email.trim()) {
    targetIndex = submissions.findIndex(s => s.email && s.email.trim().toLowerCase() === payload.email.trim().toLowerCase());
  }
  if (targetIndex === -1 && payload.name && payload.mobile1 && payload.name.trim() && payload.mobile1.trim()) {
    targetIndex = submissions.findIndex(s => 
      s.name && s.name.trim().toLowerCase() === payload.name.trim().toLowerCase() && 
      s.mobile1 && s.mobile1.trim() === payload.mobile1.trim()
    );
  }
  if (targetIndex === -1 && payload.mobile1 && payload.mobile1.trim()) {
    const cleanPhone = payload.mobile1.trim().replace(/\D/g, '');
    if (cleanPhone.length >= 10) {
      targetIndex = submissions.findIndex(s => s.mobile1 && s.mobile1.trim().replace(/\D/g, '').endsWith(cleanPhone.slice(-10)));
    }
  }

  let savedRecord = null;
  let actionTaken = 'created';

  if (targetIndex !== -1) {
    if (!isValidToken(getAuthToken(req))) {
      return res.status(403).json({ success: false, error: 'Forbidden — only Admin can edit existing student records.' });
    }
    const origId = submissions[targetIndex].submissionId;
    savedRecord = {
      ...submissions[targetIndex],
      ...payload,
      submissionId: origId,
      submittedAt: payload.submittedAt || submissions[targetIndex].submittedAt || new Date().toLocaleString()
    };
    submissions[targetIndex] = savedRecord;
    actionTaken = 'updated';
  } else {
    const generatedId = getNextSubmissionId(submissions);
    savedRecord = { 
      ...payload, 
      submissionId: payload.submissionId && payload.submissionId !== 'N/A' && payload.submissionId !== '' ? payload.submissionId : generatedId,
      submittedAt: payload.submittedAt || new Date().toLocaleString() 
    };
    submissions.push(savedRecord);
    actionTaken = 'created';
  }

  // 1. Permanently save to submissions.json (instant write in < 1ms)
  clearDeletedId('students', savedRecord.submissionId);
  writeJson(submissionsFile, submissions, { skipCloudSync: true });
  broadcastDataChange('student', actionTaken, savedRecord.submissionId);

  // 2. Schedule Excel Database sync in background (non-blocking, instant response)
  scheduleDatabaseToExcel(100);

  // 3. Notify admin & record immutable submission history
  const histEntry = recordSubmissionHistory({
    recordType: 'Student',
    referenceId: savedRecord.submissionId,
    action: actionTaken === 'updated' ? 'Updated' : 'Created',
    summary: `${savedRecord.name || 'Unnamed'} · ${savedRecord.title || 'Course N/A'} · ${savedRecord.mobile1 || 'No Phone'}`,
    syncStatus: 'Pending',
    submittedBy: payload.submittedBy || savedRecord.name || 'Student / User'
  });
  try {
    const notifications = readJson(notificationsFile, []);
    notifications.push({
      id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
      staffId: 'admin',
      message: `${actionTaken === 'updated' ? 'Updated' : 'New'} student application for "${savedRecord.name || 'Unnamed'}" (ID: ${savedRecord.submissionId})`,
      type: 'submission',
      read: false,
      createdAt: new Date().toISOString()
    });
    writeJson(notificationsFile, notifications);
  } catch (err) {
    console.error('Failed to create admin notification for submission', err);
  }

  // 4. On Vercel serverless, await Google Sheets push before responding so lambda doesn't kill it
  if (isVercel && googleSheetsSync.isConfigured()) {
    try {
      const sRes = await googleSheetsSync.upsertStudent(savedRecord);
      const ok = !!(sRes && sRes.success);
      updateHistorySyncStatus(histEntry?.id, ok ? 'Synced' : 'Failed');
      updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (sRes?.error || 'Sync failed') });
    } catch (e) {
      updateHistorySyncStatus(histEntry?.id, 'Failed');
      updateSyncState({ status: 'Failed', lastError: e.message });
      console.warn('[GoogleSheets] Student upsert warning:', e.message);
    }
    return res.json({ success: true, saved: savedRecord, liveSynced: true, action: actionTaken });
  }

  // 5. Locally: Return instant response to client in < 10ms, push to Google Sheets in background
  res.json({ success: true, saved: savedRecord, liveSynced: true, action: actionTaken });

  if (googleSheetsSync.isConfigured()) {
    setImmediate(async () => {
      try {
        const sRes = await googleSheetsSync.upsertStudent(savedRecord);
        const ok = !!(sRes && sRes.success);
        updateHistorySyncStatus(histEntry?.id, ok ? 'Synced' : 'Failed');
        updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (sRes?.error || 'Sync failed') });
        console.log(`[GoogleSheets AutoPush] Successfully pushed student (${savedRecord.submissionId} - ${savedRecord.name}) to live Google Sheet.`);
      } catch (e) {
        updateHistorySyncStatus(histEntry?.id, 'Failed');
        updateSyncState({ status: 'Failed', lastError: e.message });
        console.warn('[GoogleSheets AutoPush] Direct upsert warning:', e.message);
      }
    });
  } else {
    updateHistorySyncStatus(histEntry?.id, 'Synced');
  }
});

app.post('/api/delete', requireAdmin, async (req, res) => {
  const { submissionId } = req.body;
  const submissions = readJson(submissionsFile, []);
  const target = submissions.find(s => s.submissionId === submissionId);
  if (!target) {
    return res.status(404).json({ success: false, error: 'Student record not found.' });
  }
  const filtered = submissions.filter(s => s.submissionId !== submissionId);
  recordDeletedId('students', submissionId);
  writeJson(submissionsFile, filtered, { skipCloudSync: true });
  scheduleDatabaseToExcel(100);
  broadcastDataChange('student', 'deleted', submissionId);

  const histEntry = recordSubmissionHistory({
    recordType: 'Student',
    referenceId: submissionId,
    action: 'Deleted',
    summary: `Deleted student record: ${target?.name || submissionId}`,
    syncStatus: 'Pending',
    submittedBy: 'Admin'
  });

  if (googleSheetsSync.isConfigured()) {
    try {
      const dRes = await googleSheetsSync.deleteStudent(submissionId);
      const ok = !!(dRes && dRes.success);
      updateHistorySyncStatus(histEntry?.id, ok ? 'Synced' : 'Failed');
      updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (dRes?.error || 'Delete sync failed') });
    } catch (e) {
      updateHistorySyncStatus(histEntry?.id, 'Failed');
      updateSyncState({ status: 'Failed', lastError: e.message });
    }
  } else {
    updateHistorySyncStatus(histEntry?.id, 'Synced');
  }

  res.json({ success: true, id: submissionId });
});

// ── Staff Management Endpoints ──
function getNextStaffId(staff) {
  let maxId = 0;
  const year = new Date().getFullYear();
  const prefix = `STF${year}`;
  staff.forEach(s => {
    if (s.staffId && s.staffId.startsWith(prefix)) {
      const num = parseInt(s.staffId.substring(prefix.length), 10);
      if (!isNaN(num) && num > maxId) {
        maxId = num;
      }
    }
  });
  return `${prefix}${String(maxId + 1).padStart(4, '0')}`;
}

app.get('/api/staff', async (req, res) => {
  const forceRefresh = req.query.refresh === 'true';
  let staffList = readJson(staffFile, []);
  const mustBlock = forceRefresh || (isVercel && staffList.length === 0);

  if (mustBlock && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: forceRefresh });
      if (pulled.success && Array.isArray(pulled.staff) && pulled.staff.length > 0) {
        staffList = mergeById(staffList, pulled.staff, 'staffId');
        writeJson(staffFile, staffList, { skipCloudSync: true });
      }
    } catch (e) {
      console.warn('[GoogleSheets] Fetch staff from live sheet failed:', e.message);
    }
  } else if (googleSheetsSync.isConfigured() && (staffList.length === 0 || googleSheetsSync.shouldRefresh())) {
    triggerBackgroundPull();
  }

  // Strip sensitive salt/hash from response
  const publicList = staffList.map(s => {
    const { passwordHash, salt, ...publicData } = s;
    return publicData;
  });

  res.json(publicList);
});

// Register or edit staff (Normal users can submit NEW staff; only Admin can edit existing staff)
app.post('/api/staff', async (req, res) => {
  const staffList = readJson(staffFile, []);
  const payload = req.body;
  const { staffId, name, mobile, email, department, role, password, status, photo, docName, docBase64, isEdit } = payload;

  if (isEdit && !isValidToken(getAuthToken(req))) {
    return res.status(403).json({ success: false, error: 'Forbidden — only Admin can edit existing staff records.' });
  }
  
  if (!name || !mobile || !email || !role || !department) {
    return res.status(400).json({ success: false, error: 'Name, Mobile, Email, Department, and Role/Designation are required fields.' });
  }

  // Email unique check
  const emailIndex = staffList.findIndex(s => s.email.toLowerCase() === email.toLowerCase() && s.staffId !== staffId);
  if (emailIndex !== -1) {
    return res.status(400).json({ success: false, error: 'A staff member with this Email already exists.' });
  }
  
  // Mobile unique check
  const mobileIndex = staffList.findIndex(s => s.mobile === mobile && s.staffId !== staffId);
  if (mobileIndex !== -1) {
    return res.status(400).json({ success: false, error: 'A staff member with this Mobile number already exists.' });
  }

  if (isEdit) {
    const existingIndex = staffList.findIndex(s => s.staffId === staffId);
    if (existingIndex === -1) {
      return res.status(404).json({ success: false, error: 'Staff member to edit was not found.' });
    }
    const existing = staffList[existingIndex];
    let updatedHash = existing.passwordHash;
    let updatedSalt = existing.salt;
    
    if (password && password.trim() !== '') {
      updatedSalt = crypto.randomBytes(16).toString('hex');
      updatedHash = hashPassword(password, updatedSalt);
    }
    
    staffList[existingIndex] = {
      ...existing,
      name,
      mobile,
      email,
      department,
      role,
      status: status || existing.status,
      photo: photo !== undefined ? photo : existing.photo,
      docName: docName !== undefined ? docName : existing.docName,
      docBase64: docBase64 !== undefined ? docBase64 : existing.docBase64,
      passwordHash: updatedHash,
      salt: updatedSalt,
      updatedAt: new Date().toLocaleString()
    };
    
    writeJson(staffFile, staffList, { skipCloudSync: true });
    scheduleDatabaseToExcel(100);

    // Notify admin & create permanent history log
    const staffEditHist = recordSubmissionHistory({
      recordType: 'Staff',
      referenceId: staffId,
      action: 'Updated',
      summary: `${name} · ${role} · ${department} · ${mobile}`,
      syncStatus: 'Pending',
      submittedBy: 'Admin'
    });
    try {
      const notifications = readJson(notificationsFile, []);
      notifications.push({
        id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
        staffId: 'admin',
        message: `Updated staff profile for "${name}" (ID: ${staffId}, Role: ${role}, Dept: ${department})`,
        type: 'staff',
        read: false,
        createdAt: new Date().toISOString()
      });
      writeJson(notificationsFile, notifications);
    } catch (err) {
      console.error('Failed to create notification for staff edit', err);
    }

    if (googleSheetsSync.isConfigured()) {
      if (isVercel) {
        await googleSheetsSync.upsertStaff(staffList[existingIndex])
          .then(r => updateHistorySyncStatus(staffEditHist?.id, r?.success ? 'Synced' : 'Failed'))
          .catch(e => {
            updateHistorySyncStatus(staffEditHist?.id, 'Failed');
            console.warn('[GoogleSheets] Staff edit sync warning:', e.message);
          });
      } else {
        setImmediate(async () => {
          try {
            const r = await googleSheetsSync.upsertStaff(staffList[existingIndex]);
            updateHistorySyncStatus(staffEditHist?.id, r?.success ? 'Synced' : 'Failed');
            console.log(`[GoogleSheets AutoPush] Successfully updated staff (${staffId} - ${name}) in live Google Sheet.`);
          } catch (e) {
            updateHistorySyncStatus(staffEditHist?.id, 'Failed');
            console.warn('[GoogleSheets] Staff edit sync warning:', e.message);
          }
        });
      }
    } else {
      updateHistorySyncStatus(staffEditHist?.id, 'Synced');
    }

    const { passwordHash, salt, ...publicData } = staffList[existingIndex];
    return res.json({ success: true, saved: publicData });
  }

  // Create new staff member
  if (!staffId || staffId.trim() === '') {
    return res.status(400).json({ success: false, error: 'Staff ID is required.' });
  }

  const idExists = staffList.some(s => s.staffId.toUpperCase() === staffId.trim().toUpperCase());
  if (idExists) {
    return res.status(400).json({ success: false, error: 'A staff member with this Staff ID already exists.' });
  }

  if (!password || password.trim() === '') {
    return res.status(400).json({ success: false, error: 'Password is required for new registration.' });
  }
  
  const salt = crypto.randomBytes(16).toString('hex');
  const passwordHash = hashPassword(password, salt);
  
  const newStaff = {
    staffId: staffId.trim(),
    name,
    mobile,
    email,
    department,
    role,
    status: status || 'Active',
    photo: photo || '',
    docName: docName || '',
    docBase64: docBase64 || '',
    passwordHash,
    salt,
    createdAt: new Date().toLocaleString()
  };
  
  staffList.push(newStaff);
  writeJson(staffFile, staffList, { skipCloudSync: true });
  scheduleDatabaseToExcel(100);

  // Notify admin & create permanent history log
  const staffCreateHist = recordSubmissionHistory({
    recordType: 'Staff',
    referenceId: newStaff.staffId,
    action: 'Created',
    summary: `${name} · ${role} · ${department} · ${mobile}`,
    syncStatus: 'Pending',
    submittedBy: 'Admin'
  });
  try {
    const notifications = readJson(notificationsFile, []);
    notifications.push({
      id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
      staffId: 'admin',
      message: `Registered new staff member "${name}" (ID: ${newStaff.staffId}, Role: ${role}, Dept: ${department})`,
      type: 'staff',
      read: false,
      createdAt: new Date().toISOString()
    });
    writeJson(notificationsFile, notifications);
  } catch (err) {
    console.error('Failed to create notification for new staff', err);
  }

  if (googleSheetsSync.isConfigured()) {
    if (isVercel) {
      await googleSheetsSync.upsertStaff(newStaff)
        .then(r => updateHistorySyncStatus(staffCreateHist?.id, r?.success ? 'Synced' : 'Failed'))
        .catch(e => {
          updateHistorySyncStatus(staffCreateHist?.id, 'Failed');
          console.warn('[GoogleSheets] New staff sync warning:', e.message);
        });
    } else {
      setImmediate(async () => {
        try {
          const r = await googleSheetsSync.upsertStaff(newStaff);
          updateHistorySyncStatus(staffCreateHist?.id, r?.success ? 'Synced' : 'Failed');
          console.log(`[GoogleSheets AutoPush] Successfully pushed new staff (${newStaff.staffId} - ${name}) to live Google Sheet.`);
        } catch (e) {
          updateHistorySyncStatus(staffCreateHist?.id, 'Failed');
          console.warn('[GoogleSheets] New staff sync warning:', e.message);
        }
      });
    }
  } else {
    updateHistorySyncStatus(staffCreateHist?.id, 'Synced');
  }
  
  const { passwordHash: ph, salt: st, ...publicData } = newStaff;
  res.json({ success: true, saved: publicData });
});

// Admin toggle status
app.post('/api/staff/toggle', requireAdmin, (req, res) => {
  const { staffId, status } = req.body;
  const staffList = readJson(staffFile, []);
  const index = staffList.findIndex(s => s.staffId === staffId);
  if (index === -1) return res.status(404).json({ success: false, error: 'Staff not found.' });
  
  staffList[index].status = status;
  writeJson(staffFile, staffList);
  res.json({ success: true, status });
});

// Admin reset password
app.post('/api/staff/reset-password', requireAdmin, (req, res) => {
  const { staffId, newPassword } = req.body;
  const staffList = readJson(staffFile, []);
  const index = staffList.findIndex(s => s.staffId === staffId);
  if (index === -1) return res.status(404).json({ success: false, error: 'Staff not found.' });
  
  const salt = crypto.randomBytes(16).toString('hex');
  staffList[index].salt = salt;
  staffList[index].passwordHash = hashPassword(newPassword, salt);
  writeJson(staffFile, staffList);
  res.json({ success: true });
});

app.post('/api/staff/delete', requireAdmin, async (req, res) => {
  const { staffId } = req.body;
  const staffList = readJson(staffFile, []);
  const target = staffList.find(s => s.staffId === staffId);
  if (!target) return res.status(404).json({ success: false, error: 'Staff member not found.' });
  const filtered = staffList.filter(s => s.staffId !== staffId);
  recordDeletedId('staff', staffId);
  writeJson(staffFile, filtered, { skipCloudSync: true });
  scheduleDatabaseToExcel(100);
  broadcastDataChange('staff', 'deleted', staffId);
  const hist = recordSubmissionHistory({
    recordType: 'Staff',
    referenceId: staffId,
    action: 'Deleted',
    summary: `Deleted staff record: ${target?.name || staffId}`,
    syncStatus: 'Pending',
    submittedBy: 'Admin'
  });
  if (googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: true }).catch(() => ({}));
      const resSync = await googleSheetsSync.pushToGoogleSheets(pulled.students || readJson(submissionsFile, []), filtered, pulled.addresses || readJson(addressesFile, []), { force: true });
      const ok = !!(resSync && resSync.success);
      updateHistorySyncStatus(hist?.id, ok ? 'Synced' : 'Failed');
      updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (resSync?.error || 'Staff delete sync failed') });
    } catch (e) {
      updateHistorySyncStatus(hist?.id, 'Failed');
      updateSyncState({ status: 'Failed', lastError: e.message });
    }
  } else {
    updateHistorySyncStatus(hist?.id, 'Synced');
  }
  res.json({ success: true, id: staffId });
});

app.put('/api/staff/:id', requireAdmin, async (req, res) => {
  const staffId = req.params.id;
  const staffList = readJson(staffFile, []);
  const idx = staffList.findIndex(s => s.staffId === staffId);
  if (idx === -1) return res.status(404).json({ success: false, error: 'Staff member not found.' });
  const existing = staffList[idx];
  const updated = {
    ...existing,
    ...req.body,
    staffId: existing.staffId,
    updatedAt: new Date().toLocaleString()
  };
  staffList[idx] = updated;
  writeJson(staffFile, staffList, { skipCloudSync: true });
  scheduleDatabaseToExcel(100);
  broadcastDataChange('staff', 'updated', staffId);
  const hist = recordSubmissionHistory({
    recordType: 'Staff',
    referenceId: staffId,
    action: 'Updated',
    summary: `${updated.name} · ${updated.role} · ${updated.department}`,
    syncStatus: 'Pending',
    submittedBy: 'Admin'
  });
  if (googleSheetsSync.isConfigured()) {
    try {
      const r = await googleSheetsSync.upsertStaff(updated);
      const ok = !!(r && r.success);
      updateHistorySyncStatus(hist?.id, ok ? 'Synced' : 'Failed');
      updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (r?.error || 'Staff update sync failed') });
    } catch (e) {
      updateHistorySyncStatus(hist?.id, 'Failed');
      updateSyncState({ status: 'Failed', lastError: e.message });
    }
  } else {
    updateHistorySyncStatus(hist?.id, 'Synced');
  }
  const { passwordHash, salt, ...publicData } = updated;
  res.json({ success: true, saved: publicData });
});

app.delete('/api/staff/:id', requireAdmin, async (req, res) => {
  const staffId = req.params.id;
  const staffList = readJson(staffFile, []);
  const target = staffList.find(s => s.staffId === staffId);
  if (!target) return res.status(404).json({ success: false, error: 'Staff member not found.' });
  const filtered = staffList.filter(s => s.staffId !== staffId);
  recordDeletedId('staff', staffId);
  writeJson(staffFile, filtered, { skipCloudSync: true });
  scheduleDatabaseToExcel(100);
  broadcastDataChange('staff', 'deleted', staffId);
  const hist = recordSubmissionHistory({
    recordType: 'Staff',
    referenceId: staffId,
    action: 'Deleted',
    summary: `Deleted staff record: ${target.name || staffId}`,
    syncStatus: 'Pending',
    submittedBy: 'Admin'
  });
  if (googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: true }).catch(() => ({}));
      const resSync = await googleSheetsSync.pushToGoogleSheets(pulled.students || readJson(submissionsFile, []), filtered, pulled.addresses || readJson(addressesFile, []), { force: true });
      const ok = !!(resSync && resSync.success);
      updateHistorySyncStatus(hist?.id, ok ? 'Synced' : 'Failed');
      updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (resSync?.error || 'Staff delete sync failed') });
    } catch (e) {
      updateHistorySyncStatus(hist?.id, 'Failed');
      updateSyncState({ status: 'Failed', lastError: e.message });
    }
  } else {
    updateHistorySyncStatus(hist?.id, 'Synced');
  }
  res.json({ success: true, id: staffId });
});

// Admin login as staff (without password)
app.post('/api/admin/login-as-staff', requireAdmin, (req, res) => {
  const { staffId } = req.body;
  if (!staffId) return res.status(400).json({ success: false, error: 'Staff ID is required.' });
  
  const staffList = readJson(staffFile, []);
  const staff = staffList.find(s => s.staffId.toUpperCase() === staffId.trim().toUpperCase());
  if (!staff) {
    return res.status(404).json({ success: false, error: 'Staff member not found.' });
  }
  
  if (staff.status === 'Inactive' || staff.status === 'Disabled') {
    return res.status(403).json({ success: false, error: 'This staff account is inactive or disabled.' });
  }
  
  const token = generateSessionToken({ staffId: staff.staffId, role: 'staff', name: staff.name });
  res.json({ success: true, token, name: staff.name, staffId: staff.staffId });
});


// Staff Authentication Login
app.post('/api/staff/login', (req, res) => {
  const { staffId, password } = req.body;
  if (!staffId || !password) return res.status(400).json({ success: false, error: 'Staff ID and password are required.' });
  
  const staffList = readJson(staffFile, []);
  const staff = staffList.find(s => s.staffId.toUpperCase() === staffId.trim().toUpperCase());
  
  if (!staff) {
    return res.status(401).json({ success: false, error: 'Incorrect Staff ID or password.' });
  }
  
  if (staff.status === 'Inactive' || staff.status === 'Disabled') {
    return res.status(403).json({ success: false, error: 'Your account is disabled. Contact Admin.' });
  }
  
  const calculatedHash = hashPassword(password, staff.salt);
  if (calculatedHash !== staff.passwordHash) {
    return res.status(401).json({ success: false, error: 'Incorrect Staff ID or password.' });
  }
  
  // Generate signed session token
  const token = generateSessionToken({ staffId: staff.staffId, role: 'staff', name: staff.name });
  res.json({ success: true, token, name: staff.name, staffId: staff.staffId });
});

// Fetch Profile
app.get('/api/staff/profile', requireStaff, (req, res) => {
  const staffList = readJson(staffFile, []);
  const staff = staffList.find(s => s.staffId === req.staffId);
  if (!staff) return res.status(404).json({ success: false, error: 'Staff not found.' });
  const { passwordHash, salt, ...profile } = staff;
  res.json(profile);
});

// ── Leave & OD Management Endpoints ──
app.post('/api/staff/leave', requireStaff, (req, res) => {
  const { type, startDate, endDate, reason, docName, docBase64 } = req.body;
  if (!type || !startDate || !endDate || !reason) {
    return res.status(400).json({ success: false, error: 'Leave type, start date, end date, and reason are required.' });
  }

  const leaves = readJson(leavesFile, []);
  const newRequest = {
    id: 'REQ-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
    staffId: req.staffId,
    type, // 'Leave' or 'On-Duty'
    startDate,
    endDate,
    reason,
    docName: docName || '',
    docBase64: docBase64 || '',
    status: 'Pending',
    remarks: '',
    createdAt: new Date().toISOString()
  };

  leaves.push(newRequest);
  writeJson(leavesFile, leaves);

  // Notify admin
  try {
    const staffList = readJson(staffFile, []);
    const staff = staffList.find(s => s.staffId === req.staffId) || {};
    const staffName = staff.name || req.staffId;

    const notifications = readJson(notificationsFile, []);
    notifications.push({
      id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
      staffId: 'admin',
      message: `New ${type} request from ${staffName} (Reason: ${reason.slice(0, 30)}${reason.length > 30 ? '...' : ''})`,
      type: 'leave',
      read: false,
      createdAt: new Date().toISOString()
    });
    writeJson(notificationsFile, notifications);
  } catch (err) {
    console.error('Failed to create admin notification for leave request', err);
  }

  res.json({ success: true, request: newRequest });
});

// Fetch leaves for staff
app.get('/api/staff/leaves', requireStaff, (req, res) => {
  const leaves = readJson(leavesFile, []);
  const filtered = leaves.filter(l => l.staffId === req.staffId);
  res.json(filtered);
});

// Fetch leaves for admin
app.get('/api/admin/leaves', requireAdmin, (req, res) => {
  const leaves = readJson(leavesFile, []);
  const staffList = readJson(staffFile, []);
  
  const detailed = leaves.map(item => {
    const s = staffList.find(x => x.staffId === item.staffId) || {};
    return {
      ...item,
      staffName: s.name || 'Unknown',
      staffRole: s.role || 'N/A',
      staffDept: s.department || 'N/A'
    };
  });
  res.json(detailed);
});

// Admin approve/reject leave or OD
app.post('/api/admin/leaves/action', requireAdmin, (req, res) => {
  const { id, status, remarks } = req.body;
  if (!id || !status) return res.status(400).json({ success: false, error: 'Request ID and action status are required.' });
  
  const leaves = readJson(leavesFile, []);
  const index = leaves.findIndex(l => l.id === id);
  if (index === -1) return res.status(404).json({ success: false, error: 'Request not found.' });

  leaves[index].status = status; // 'Approved' or 'Rejected'
  leaves[index].remarks = remarks || '';
  writeJson(leavesFile, leaves);

  // Add notification for staff
  const notifications = readJson(notificationsFile, []);
  notifications.push({
    id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
    staffId: leaves[index].staffId,
    message: `Your ${leaves[index].type} request from ${leaves[index].startDate} has been ${status.toLowerCase()}.${remarks ? ' Remarks: ' + remarks : ''}`,
    type: 'leave',
    read: false,
    createdAt: new Date().toISOString()
  });
  writeJson(notificationsFile, notifications);

  res.json({ success: true });
});

// ── Work Assignment / Task Endpoints ──
// Admin assign task
app.post('/api/admin/tasks', requireAdmin, (req, res) => {
  const { title, description, priority, dueDate, department, assignedStaffId, attachmentName, attachmentBase64 } = req.body;
  if (!title || !description || !priority || !dueDate || !assignedStaffId) {
    return res.status(400).json({ success: false, error: 'Title, description, priority, due date, and assigned staff are required.' });
  }

  const tasks = readJson(tasksFile, []);
  const staffList = readJson(staffFile, []);
  const s = staffList.find(x => x.staffId === assignedStaffId);
  if (!s) return res.status(400).json({ success: false, error: 'Assigned staff member not found.' });

  const newTask = {
    id: 'TSK-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
    title,
    description,
    priority, // 'Low', 'Medium', 'High'
    assignedDate: new Date().toLocaleDateString('en-IN'),
    dueDate,
    department: department || s.department || 'N/A',
    assignedStaffId,
    assignedStaffName: s.name,
    attachmentName: attachmentName || '',
    attachmentBase64: attachmentBase64 || '',
    status: 'Pending', // 'Pending', 'In Progress', 'Completed'
    completionTime: '',
    comments: '',
    progress: 0,
    progressUpdates: [] // array of updates
  };

  tasks.push(newTask);
  writeJson(tasksFile, tasks);

  // Add notification
  const notifications = readJson(notificationsFile, []);
  notifications.push({
    id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
    staffId: assignedStaffId,
    message: `New task assigned: "${title}" (Due: ${dueDate})`,
    type: 'task',
    read: false,
    createdAt: new Date().toISOString()
  });
  writeJson(notificationsFile, notifications);

  res.json({ success: true, task: newTask });
});

// Fetch tasks for admin
app.get('/api/admin/tasks', requireAdmin, (req, res) => {
  res.json(readJson(tasksFile, []));
});

// Fetch tasks for staff
app.get('/api/staff/tasks', requireStaff, (req, res) => {
  const tasks = readJson(tasksFile, []);
  const filtered = tasks.filter(t => t.assignedStaffId === req.staffId);
  res.json(filtered);
});

// Staff update task status
app.post('/api/staff/tasks/status', requireStaff, (req, res) => {
  const { id, status, comments } = req.body;
  if (!id || !status) return res.status(400).json({ success: false, error: 'Task ID and status are required.' });

  const tasks = readJson(tasksFile, []);
  const index = tasks.findIndex(t => t.id === id && t.assignedStaffId === req.staffId);
  if (index === -1) return res.status(404).json({ success: false, error: 'Task not found.' });

  tasks[index].status = status;
  if (comments !== undefined) tasks[index].comments = comments;
  
  if (status === 'Completed') {
    tasks[index].completionTime = new Date().toLocaleString();
    tasks[index].progress = 100;
  } else if (status === 'In Progress' && tasks[index].progress === 0) {
    tasks[index].progress = 10;
  }
  
  writeJson(tasksFile, tasks);

  // Notify admin
  try {
    const staffList = readJson(staffFile, []);
    const staff = staffList.find(s => s.staffId === req.staffId) || {};
    const staffName = staff.name || req.staffId;

    const notifications = readJson(notificationsFile, []);
    notifications.push({
      id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
      staffId: 'admin',
      message: `${staffName} updated task status for "${tasks[index].title}": ${status}.`,
      type: 'task',
      read: false,
      createdAt: new Date().toISOString()
    });
    writeJson(notificationsFile, notifications);
  } catch (err) {
    console.error('Failed to create admin notification for task status', err);
  }

  res.json({ success: true, task: tasks[index] });
});

// Staff post progress update
app.post('/api/staff/tasks/progress', requireStaff, (req, res) => {
  const { id, progress, comments, fileName, fileBase64 } = req.body;
  if (!id || progress === undefined) return res.status(400).json({ success: false, error: 'Task ID and progress percentage are required.' });

  const tasks = readJson(tasksFile, []);
  const index = tasks.findIndex(t => t.id === id && t.assignedStaffId === req.staffId);
  if (index === -1) return res.status(404).json({ success: false, error: 'Task not found.' });

  const progressPct = parseInt(progress, 10);
  tasks[index].progress = progressPct;
  if (progressPct === 100) {
    tasks[index].status = 'Completed';
    tasks[index].completionTime = new Date().toLocaleString();
  }

  const updateRecord = {
    progress: progressPct,
    comments: comments || '',
    fileName: fileName || '',
    fileBase64: fileBase64 || '',
    timestamp: new Date().toLocaleString()
  };

  tasks[index].progressUpdates.push(updateRecord);
  writeJson(tasksFile, tasks);

  // Notify admin
  try {
    const staffList = readJson(staffFile, []);
    const staff = staffList.find(s => s.staffId === req.staffId) || {};
    const staffName = staff.name || req.staffId;

    const notifications = readJson(notificationsFile, []);
    notifications.push({
      id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
      staffId: 'admin',
      message: `${staffName} updated task progress for "${tasks[index].title}": ${progressPct}%.`,
      type: 'task',
      read: false,
      createdAt: new Date().toISOString()
    });
    writeJson(notificationsFile, notifications);
  } catch (err) {
    console.error('Failed to create admin notification for task progress', err);
  }

  res.json({ success: true, task: tasks[index] });
});

// Staff notifications list
app.get('/api/staff/notifications', requireStaff, (req, res) => {
  const list = readJson(notificationsFile, []);
  const filtered = list.filter(n => n.staffId === req.staffId);
  res.json(filtered.reverse());
});

// Staff mark notification read
app.post('/api/staff/notifications/read', requireStaff, (req, res) => {
  const { id } = req.body;
  const list = readJson(notificationsFile, []);
  const index = list.findIndex(n => n.id === id && n.staffId === req.staffId);
  if (index !== -1) {
    list[index].read = true;
    writeJson(notificationsFile, list);
  }
  res.json({ success: true });
});

// ── Admin Endpoints ──
// Admin immutable submission history (with search, type/status/date-range filters & pagination)
app.get('/api/admin/history', requireAdmin, (req, res) => {
  const { type = '', status = '', q = '', from = '', to = '', page = '1', limit = '20' } = req.query;
  let list = readJson(historyFile, []);

  // Seed history from existing notifications if historyFile is brand new
  if (list.length === 0) {
    const notifs = readJson(notificationsFile, []).filter(n => n.staffId === 'admin');
    if (notifs.length > 0) {
      list = notifs.map((n, idx) => {
        const dt = n.createdAt ? new Date(n.createdAt) : new Date();
        let recType = 'System';
        if (n.type === 'submission') recType = 'Student';
        else if (n.type === 'staff') recType = 'Staff';
        else if (n.type === 'address') recType = 'Address';
        return {
          id: `HIST-${String(idx + 1).padStart(4, '0')}`,
          recordType: recType,
          referenceId: n.id || '',
          action: (n.message || '').toLowerCase().includes('updated') ? 'Updated' : 'Created',
          summary: n.message || '',
          submissionDate: dt.toISOString().slice(0, 10),
          submissionTime: dt.toTimeString().slice(0, 8),
          createdAt: dt.toISOString(),
          updatedAt: dt.toISOString(),
          syncStatus: 'Synced',
          submittedBy: 'Admin / User'
        };
      });
      try { fs.writeFileSync(historyFile, JSON.stringify(list, null, 2), 'utf8'); } catch (e) {}
    }
  }

  let filtered = list.slice().reverse(); // Newest first
  if (type && type !== 'All') {
    filtered = filtered.filter(h => String(h.recordType).toLowerCase() === type.toLowerCase());
  }
  if (status && status !== 'All') {
    filtered = filtered.filter(h => String(h.syncStatus).toLowerCase() === status.toLowerCase());
  }
  if (from) {
    filtered = filtered.filter(h => (h.submissionDate || '') >= from);
  }
  if (to) {
    filtered = filtered.filter(h => (h.submissionDate || '') <= to);
  }
  if (q && q.trim()) {
    const lq = q.trim().toLowerCase();
    filtered = filtered.filter(h =>
      (h.id || '').toLowerCase().includes(lq) ||
      (h.referenceId || '').toLowerCase().includes(lq) ||
      (h.summary || '').toLowerCase().includes(lq) ||
      (h.submittedBy || '').toLowerCase().includes(lq) ||
      (h.recordType || '').toLowerCase().includes(lq)
    );
  }

  const pageNum = Math.max(1, parseInt(page, 10) || 1);
  const pageSize = Math.min(100, Math.max(1, parseInt(limit, 10) || 20));
  const total = filtered.length;
  const totalPages = Math.max(1, Math.ceil(total / pageSize));
  const items = filtered.slice((pageNum - 1) * pageSize, pageNum * pageSize);

  res.json({
    success: true,
    total,
    allTotal: list.length,
    page: pageNum,
    limit: pageSize,
    totalPages,
    items
  });
});

// Admin sync status (Synced / Pending / Failed)
app.get('/api/admin/sync-status', requireAdmin, (req, res) => {
  const state = getSyncState();
  const history = readJson(historyFile, []);
  const pendingCount = history.filter(h => h.syncStatus === 'Pending' || h.syncStatus === 'Failed').length;
  const submissions = readJson(submissionsFile, []);
  const staff = readJson(staffFile, []);
  const addresses = readJson(addressesFile, []);
  res.json({
    success: true,
    status: pendingCount > 0 && state.status === 'Synced' ? 'Pending' : state.status,
    lastSyncAt: state.lastSyncAt,
    lastError: state.lastError,
    pendingCount,
    counts: {
      students: submissions.length,
      staff: staff.length,
      addresses: addresses.length,
      history: history.length
    }
  });
});

// Admin manual Sync Now (syncs Excel workbook + retries any Pending/Failed cloud syncs)
app.post('/api/admin/sync-now', requireAdmin, async (req, res) => {
  try {
    syncDatabaseToExcel();
    const submissions = readJson(submissionsFile, []);
    const staff = readJson(staffFile, []);
    const addresses = readJson(addressesFile, []);

    let cloudResult = { success: true };
    if (googleSheetsSync.isConfigured()) {
      cloudResult = await googleSheetsSync.pushToGoogleSheets(submissions, staff, addresses);
    }

    if (cloudResult && cloudResult.success) {
      const history = readJson(historyFile, []);
      let changed = false;
      history.forEach(h => {
        if (h.syncStatus === 'Pending' || h.syncStatus === 'Failed') {
          h.syncStatus = 'Synced';
          h.updatedAt = new Date().toISOString();
          changed = true;
        }
      });
      if (changed) fs.writeFileSync(historyFile, JSON.stringify(history, null, 2), 'utf8');
      const state = updateSyncState({ status: 'Synced', lastSyncAt: new Date().toISOString(), lastError: null });
      return res.json({ success: true, status: 'Synced', state, counts: { students: submissions.length, staff: staff.length, addresses: addresses.length } });
    } else {
      const errMsg = (cloudResult && cloudResult.error) || 'Cloud sync failed';
      const state = updateSyncState({ status: 'Failed', lastError: errMsg });
      return res.status(502).json({ success: false, status: 'Failed', error: errMsg, state });
    }
  } catch (err) {
    const state = updateSyncState({ status: 'Failed', lastError: err.message });
    res.status(500).json({ success: false, status: 'Failed', error: err.message, state });
  }
});

// Alias for submission-history
app.get('/api/admin/submission-history', requireAdmin, (req, res) => {
  const url = '/api/admin/history' + (req.url.includes('?') ? req.url.slice(req.url.indexOf('?')) : '');
  req.url = url;
  app.handle(req, res);
});

// Centralized Admin Dashboard endpoint (fast < 15ms response + background cloud sync)
app.get('/api/admin/dashboard', requireAdmin, async (req, res) => {
  let students = readJson(submissionsFile, []);
  let staff = readJson(staffFile, []);
  let addresses = readJson(addressesFile, []);
  const history = readJson(historyFile, []);

  if ((req.query.refresh === 'true' || (isVercel && students.length === 0 && addresses.length === 0)) && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: req.query.refresh === 'true' });
      if (pulled.success) {
        if (Array.isArray(pulled.students) && pulled.students.length > 0) students = mergeById(students, pulled.students, 'submissionId');
        if (Array.isArray(pulled.staff) && pulled.staff.length > 0) staff = mergeById(staff, pulled.staff, 'staffId');
        if (Array.isArray(pulled.addresses) && pulled.addresses.length > 0) addresses = mergeById(addresses, pulled.addresses, 'id');
      }
    } catch (e) {}
  } else if (googleSheetsSync.isConfigured() && googleSheetsSync.shouldRefresh()) {
    triggerBackgroundPull();
  }

  const publicStaff = staff.map(({ passwordHash, salt, ...rest }) => rest);
  const syncState = getSyncState();
  const pendingCount = history.filter(h => h.syncStatus === 'Pending' || h.syncStatus === 'Failed').length;

  res.json({
    success: true,
    counts: {
      students: students.length,
      staff: publicStaff.length,
      addresses: addresses.length,
      history: history.length
    },
    syncStatus: {
      status: pendingCount > 0 && syncState.status === 'Synced' ? 'Pending' : syncState.status,
      lastSyncAt: syncState.lastSyncAt,
      lastError: syncState.lastError,
      pendingCount
    },
    students,
    staff: publicStaff,
    addresses,
    recentSubmissions: history.slice(-10).reverse()
  });
});

// Admin notifications list
app.get('/api/admin/notifications', requireAdmin, (req, res) => {
  const list = readJson(notificationsFile, []);
  const filtered = list.filter(n => n.staffId === 'admin');
  res.json(filtered.reverse());
});

// Admin mark notification read
app.post('/api/admin/notifications/read', requireAdmin, (req, res) => {
  const { id } = req.body;
  const list = readJson(notificationsFile, []);
  const index = list.findIndex(n => n.id === id && n.staffId === 'admin');
  if (index !== -1) {
    list[index].read = true;
    writeJson(notificationsFile, list);
  }
  res.json({ success: true });
});

// Admin mark all notifications read
app.post('/api/admin/notifications/read-all', requireAdmin, (req, res) => {
  const list = readJson(notificationsFile, []);
  list.forEach(n => {
    if (n.staffId === 'admin') n.read = true;
  });
  writeJson(notificationsFile, list);
  res.json({ success: true });
});

// Fetch admin config (Office Timings and details)
app.get('/api/admin/config', requireAdmin, (req, res) => {
  const config = getAdminConfig();
  res.json(config);
});

// Update admin config
app.post('/api/admin/config', requireAdmin, (req, res) => {
  const { pin, officeStartTime, officeEndTime } = req.body;
  const config = getAdminConfig();
  
  if (pin) config.pin = pin;
  if (officeStartTime) config.officeStartTime = officeStartTime;
  if (officeEndTime) config.officeEndTime = officeEndTime;
  
  writeJson(adminConfigFile, config);
  res.json({ success: true, config });
});

app.post('/api/admin/login', (req, res) => {
  const { pin } = req.body;
  const correctPin = getAdminPin();
  if (!pin || pin !== correctPin) {
    return res.status(401).json({ success: false, error: 'Incorrect PIN' });
  }
  const token = generateSessionToken({ role: 'admin' });
  console.log(`[Admin] New JWT session started at ${new Date().toISOString()}`);
  res.json({ success: true, token });
});

app.post('/api/admin/logout', (req, res) => {
  console.log('[Admin] Session logout');
  res.json({ success: true });
});

app.get('/api/admin/check', (req, res) => {
  const token = getAuthToken(req);
  res.json({ valid: isValidToken(token) });
});

app.post('/api/admin/pin', requireAdmin, (req, res) => {
  const { currentPin, newPin } = req.body;
  if (currentPin !== getAdminPin()) {
    return res.status(401).json({ success: false, error: 'Current PIN is incorrect' });
  }
  if (!newPin || !/^\d{4}$/.test(newPin)) {
    return res.status(400).json({ success: false, error: 'New PIN must be 4 digits' });
  }
  writeJson(adminConfigFile, { pin: newPin });
  res.json({ success: true });
});

// Admin restore data endpoint (to sync localStorage data back to server & Google Sheets)
app.post('/api/admin/restore-data', requireAdmin, async (req, res) => {
  const { type, data } = req.body;
  if (!type || !Array.isArray(data)) {
    return res.status(400).json({ success: false, error: 'Invalid restore payload.' });
  }

  let filePath;
  switch (type) {
    case 'submissions':
      filePath = submissionsFile;
      break;
    case 'staff':
      filePath = staffFile;
      break;
    case 'leaves':
      filePath = leavesFile;
      break;
    case 'tasks':
      filePath = tasksFile;
      break;
    case 'notifications':
      filePath = notificationsFile;
      break;
    default:
      return res.status(400).json({ success: false, error: 'Unknown data type.' });
  }

  // Merge non-destructively with existing records
  let finalData = data;
  if (type === 'submissions') {
    finalData = mergeById(data, readJson(submissionsFile, []), 'submissionId');
  } else if (type === 'staff') {
    finalData = mergeById(data, readJson(staffFile, []), 'staffId');
  }

  writeJson(filePath, finalData, { skipCloudSync: true });
  scheduleDatabaseToExcel(100);
  if ((type === 'submissions' || type === 'staff') && googleSheetsSync.isConfigured()) {
    googleSheetsSync.pushToGoogleSheets(
      readJson(submissionsFile, []),
      readJson(staffFile, []),
      readJson(addressesFile, [])
    ).catch(() => {});
  }
  console.log(`[Admin] Restored ${finalData.length} records for ${type}`);
  res.json({ success: true, count: finalData.length });
});

app.get('/api/submissions', async (req, res) => {
  const forceRefresh = req.query.refresh === 'true';
  let submissions = readJson(submissionsFile, []);
  const mustBlock = forceRefresh || (isVercel && submissions.length === 0);

  if (mustBlock && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: forceRefresh });
      if (pulled.success && Array.isArray(pulled.students) && pulled.students.length > 0) {
        submissions = mergeById(submissions, pulled.students, 'submissionId');
        writeJson(submissionsFile, submissions, { skipCloudSync: true });
      }
    } catch (e) {
      console.warn('[GoogleSheets] Fetch submissions from live sheet failed:', e.message);
    }
  } else if (googleSheetsSync.isConfigured() && (submissions.length === 0 || googleSheetsSync.shouldRefresh())) {
    triggerBackgroundPull();
  }

  res.json(submissions);
});

// ── RESTful Student Endpoints (/api/students) ─────────────────────────
app.get('/api/students', async (req, res) => {
  const { q = '', department = '', year = '', refresh = '', blocking = '' } = req.query;
  let submissions = readJson(submissionsFile, []);
  if ((blocking === 'true' || isVercel || refresh === 'true' || submissions.length === 0 || googleSheetsSync.shouldRefresh()) && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: blocking === 'true' || refresh === 'true' || isVercel });
      if (pulled.success && Array.isArray(pulled.students) && pulled.students.length > 0) {
        submissions = mergeById(submissions, pulled.students, 'submissionId');
        writeJson(submissionsFile, submissions, { skipCloudSync: true });
      }
    } catch (e) {}
  }
  let filtered = submissions;
  if (department) {
    const ld = department.toLowerCase();
    filtered = filtered.filter(s => (s.yearDept || '').toLowerCase().includes(ld) || (s.title || '').toLowerCase().includes(ld));
  }
  if (year) {
    const ly = year.toLowerCase();
    filtered = filtered.filter(s => (s.yearDept || '').toLowerCase().includes(ly));
  }
  if (q && q.trim()) {
    const lq = q.trim().toLowerCase();
    filtered = filtered.filter(s =>
      (s.submissionId || '').toLowerCase().includes(lq) ||
      (s.name || '').toLowerCase().includes(lq) ||
      (s.email || '').toLowerCase().includes(lq) ||
      (s.mobile1 || '').toLowerCase().includes(lq) ||
      (s.yearDept || '').toLowerCase().includes(lq) ||
      (s.title || '').toLowerCase().includes(lq)
    );
  }
  res.json({ success: true, total: filtered.length, students: filtered });
});

app.post('/api/students', (req, res) => {
  req.url = '/api/submit';
  return app.handle(req, res);
});

app.put('/api/students/:id', requireAdmin, async (req, res) => {
  const id = req.params.id;
  let submissions = readJson(submissionsFile, []);
  let idx = submissions.findIndex(s => s.submissionId === id);
  if (idx === -1 && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: true });
      if (pulled.success && Array.isArray(pulled.students)) {
        submissions = mergeById(submissions, pulled.students, 'submissionId');
        idx = submissions.findIndex(s => s.submissionId === id);
      }
    } catch (e) {}
  }
  if (idx === -1) return res.status(404).json({ success: false, error: 'Student record not found.' });

  const updated = { ...submissions[idx], ...req.body, submissionId: submissions[idx].submissionId, updatedAt: new Date().toISOString() };
  submissions[idx] = updated;
  writeJson(submissionsFile, submissions, { skipCloudSync: true });
  scheduleDatabaseToExcel(100);
  broadcastDataChange('student', 'updated', updated.submissionId);
  const hist = recordSubmissionHistory({
    recordType: 'Student',
    referenceId: updated.submissionId,
    action: 'Updated',
    summary: `${updated.name || 'Unnamed'} · ${updated.title || ''} · ${updated.mobile1 || ''}`,
    syncStatus: 'Pending',
    submittedBy: req.body.submittedBy || 'Admin'
  });
  if (googleSheetsSync.isConfigured()) {
    try {
      const r = await googleSheetsSync.upsertStudent(updated);
      const ok = !!(r && r.success);
      updateHistorySyncStatus(hist?.id, ok ? 'Synced' : 'Failed');
      updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (r?.error || 'Student update sync failed') });
    } catch (e) {
      updateHistorySyncStatus(hist?.id, 'Failed');
      updateSyncState({ status: 'Failed', lastError: e.message });
    }
  } else {
    updateHistorySyncStatus(hist?.id, 'Synced');
  }
  res.json({ success: true, saved: updated });
});

app.delete('/api/students/:id', requireAdmin, async (req, res) => {
  const id = req.params.id;
  const submissions = readJson(submissionsFile, []);
  const target = submissions.find(s => s.submissionId === id);
  const filtered = submissions.filter(s => s.submissionId !== id);
  if (filtered.length === submissions.length) {
    return res.status(404).json({ success: false, error: 'Student record not found.' });
  }
  recordDeletedId('students', id);
  writeJson(submissionsFile, filtered, { skipCloudSync: true });
  scheduleDatabaseToExcel(100);
  broadcastDataChange('student', 'deleted', id);
  const hist = recordSubmissionHistory({
    recordType: 'Student',
    referenceId: id,
    action: 'Deleted',
    summary: `Deleted student record: ${target?.name || id}`,
    syncStatus: 'Pending',
    submittedBy: 'Admin'
  });
  if (googleSheetsSync.isConfigured()) {
    try {
      const r = await googleSheetsSync.deleteStudent(id);
      const ok = !!(r && r.success);
      updateHistorySyncStatus(hist?.id, ok ? 'Synced' : 'Failed');
      updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (r?.error || 'Student delete sync failed') });
    } catch (e) {
      updateHistorySyncStatus(hist?.id, 'Failed');
      updateSyncState({ status: 'Failed', lastError: e.message });
    }
  } else {
    updateHistorySyncStatus(hist?.id, 'Synced');
  }
  res.json({ success: true, id });
});

app.get('/api/pages', (req, res) => {
  res.json(['details.html', 'form.html', 'ss.html']);
});

app.get('/details.html', (req, res) => {
  if (!sendIfFileExists(res, 'details.html')) {
    res.status(404).send('Not found');
  }
});

app.get('/form.html', (req, res) => {
  if (!sendIfFileExists(res, 'form.html')) {
    res.status(404).send('Not found');
  }
});

app.get('/ss.html', (req, res) => {
  if (!sendIfFileExists(res, 'ss.html')) {
    res.status(404).send('Not found');
  }
});

// ── Address Management API Endpoints ─────────────────────────────────
app.get('/api/addresses', async (req, res) => {
  const forceRefresh = req.query.refresh === 'true';
  let addresses = readJson(addressesFile, []);
  const mustBlock = forceRefresh || (isVercel && addresses.length === 0);

  if (mustBlock && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: forceRefresh });
      if (pulled.success && Array.isArray(pulled.addresses)) {
        if (pulled.addresses.length > 0) {
          addresses = mergeById(addresses, pulled.addresses, 'id');
          writeJson(addressesFile, addresses, { skipCloudSync: true });
        }
        return res.json({ success: true, addresses, cloudSynced: true });
      }
    } catch (e) {
      console.warn('[GoogleSheets] Fetch addresses from live sheet failed:', e.message);
    }
  }

  res.json({ success: true, addresses, cloudSynced: true });
  if (!mustBlock && googleSheetsSync.isConfigured() && (addresses.length === 0 || googleSheetsSync.shouldRefresh())) {
    triggerBackgroundPull();
  }
});

function getNextAddressId(addresses) {
  let maxId = 0;
  if (Array.isArray(addresses)) {
    addresses.forEach(a => {
      if (a && a.id) {
        const m = String(a.id).trim().match(/^ADDR-(\d+)$/i);
        if (m) {
          const num = parseInt(m[1], 10);
          if (!isNaN(num) && num > maxId) {
            maxId = num;
          }
        }
      }
    });
  }
  return `ADDR-${String(maxId + 1).padStart(4, '0')}`;
}

app.post('/api/addresses', async (req, res) => {
  const payload = req.body;
  let addresses = readJson(addressesFile, []);

  // On Vercel serverless, pull latest addresses before generating a sequential ID so all devices stay in sequence
  if (isVercel && googleSheetsSync.isConfigured() && (!payload.id || !String(payload.id).trim())) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: true });
      if (pulled.success && Array.isArray(pulled.addresses)) {
        addresses = pulled.addresses;
      }
    } catch (e) {}
  }

  const enteredBy = (payload.enteredBy || '').trim() || 'Admin / Staff';

  let recordToSave;
  if (payload.to && payload.from) {
    const to = payload.to;
    if (!to.name || !to.line1 || !to.city || !to.pincode || !to.phone) {
      return res.status(400).json({ success: false, error: 'Recipient Name, Address Line 1, City, Pincode, and Phone are required.' });
    }
    const recordId = (payload.id && String(payload.id).trim()) ? String(payload.id).trim() : getNextAddressId(addresses);
    recordToSave = {
      id: recordId,
      dateTime: payload.dateTime || new Date().toLocaleString('en-IN', { dateStyle: 'medium', timeStyle: 'short' }),
      enteredBy,
      to: payload.to,
      from: payload.from,
      createdAt: payload.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString()
    };
  } else {
    // Flat address structure support
    const { name, city, pincode, contactPerson, phone, email, addressLine1, addressLine2, state, category, notes, title } = payload;
    if (!name || !city || !pincode) {
      return res.status(400).json({ success: false, error: 'Name, City, and Pincode are required.' });
    }
    const recordId = (payload.id && String(payload.id).trim()) ? String(payload.id).trim() : getNextAddressId(addresses);
    recordToSave = {
      id: recordId,
      dateTime: new Date().toLocaleString('en-IN', { dateStyle: 'medium', timeStyle: 'short' }),
      enteredBy,
      to: {
        name: name.trim(),
        line1: (addressLine1 || '').trim(),
        line2: (addressLine2 || '').trim(),
        line3: '',
        pincode: (pincode || '').trim(),
        phone: (phone || '').trim(),
        extraPhone: '',
        city: (city || '').trim(),
        state: (state || '').trim(),
        country: 'India'
      },
      from: {
        name: 'Indian Info Tech',
        line1: '101-C, KM Complex,',
        line2: 'Amma Unavagam Back Side,',
        line3: '',
        pincode: '637001',
        phone: '9003446612',
        extraPhone: '',
        city: 'Namakkal',
        state: 'Tamilnadu',
        country: 'India'
      },
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString()
    };
  }

  // Smart Duplicate Detection: Match by exact ID, or by Recipient Name + Phone / Line 1
  const toSaveName = (recordToSave.to?.name || '').trim().toLowerCase();
  const toSavePhone = (recordToSave.to?.phone || '').replace(/\D/g, '');
  const toSaveLine1 = (recordToSave.to?.line1 || '').trim().toLowerCase();

  const existingIdx = addresses.findIndex(a => {
    if (!a) return false;
    if (a.id && a.id === recordToSave.id) return true;
    const aTo = a.to || {};
    const aName = (aTo.name || a.name || '').trim().toLowerCase();
    const aPhone = (aTo.phone || a.phone || '').replace(/\D/g, '');
    const aLine1 = (aTo.line1 || a.addressLine1 || '').trim().toLowerCase();

    // Match if same Name and same Phone
    if (toSaveName && aName === toSaveName && toSavePhone && aPhone === toSavePhone) return true;
    // Or if same Name and same Address Line 1
    if (toSaveName && aName === toSaveName && toSaveLine1 && aLine1 === toSaveLine1) return true;
    return false;
  });

  if (existingIdx !== -1) {
    if (!isValidToken(getAuthToken(req))) {
      return res.status(403).json({ success: false, error: 'Forbidden — only Admin can edit existing address records.' });
    }
    // Retain original ID and update in-place to prevent repeated duplicate entries
    const origId = addresses[existingIdx].id || recordToSave.id;
    recordToSave.id = origId;
    recordToSave.updatedAt = new Date().toISOString();
    addresses[existingIdx] = recordToSave;
  } else {
    addresses.unshift(recordToSave);
  }

  writeJson(addressesFile, addresses, { skipCloudSync: true });
  broadcastDataChange('address', existingIdx !== -1 ? 'updated' : 'created', recordToSave.id);
  scheduleDatabaseToExcel(100);

  // Notify admin & create permanent history log
  const addrHist = recordSubmissionHistory({
    recordType: 'Address',
    referenceId: recordToSave.id,
    action: existingIdx !== -1 ? 'Updated' : 'Created',
    summary: `${(recordToSave.to && recordToSave.to.name) || 'Recipient'} · ${(recordToSave.to && recordToSave.to.city) || ''} · ${(recordToSave.to && recordToSave.to.phone) || ''}`,
    syncStatus: 'Pending',
    submittedBy: enteredBy
  });
  try {
    const toName = (recordToSave.to && recordToSave.to.name) || 'Recipient';
    const city = (recordToSave.to && recordToSave.to.city) || '';
    const notifications = readJson(notificationsFile, []);
    notifications.push({
      id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
      staffId: 'admin',
      message: `${existingIdx !== -1 ? 'Updated' : 'New'} courier address saved for "${toName}" (${recordToSave.id}${city ? ', ' + city : ''}) by ${enteredBy}`,
      type: 'address',
      read: false,
      createdAt: new Date().toISOString()
    });
    writeJson(notificationsFile, notifications);
  } catch (err) {
    console.error('Failed to create notification for address save', err);
  }

  if (isVercel) {
    let cloudSynced = false;
    if (googleSheetsSync.isConfigured()) {
      try {
        const syncRes = await googleSheetsSync.upsertAddress(recordToSave);
        cloudSynced = !!(syncRes && syncRes.success);
        updateHistorySyncStatus(addrHist?.id, cloudSynced ? 'Synced' : 'Failed');
        updateSyncState({ status: cloudSynced ? 'Synced' : 'Failed', lastSyncAt: cloudSynced ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: cloudSynced ? null : (syncRes?.error || 'Sync failed') });
        console.log(`[GoogleSheets] Address (${recordToSave.id}) permanent cloud sync:`, cloudSynced);
      } catch (e) {
        updateHistorySyncStatus(addrHist?.id, 'Failed');
        updateSyncState({ status: 'Failed', lastError: e.message });
        console.warn('[GoogleSheets] Address upsert warning:', e.message);
      }
    } else {
      updateHistorySyncStatus(addrHist?.id, 'Synced');
    }
    return res.json({ success: true, address: recordToSave, cloudSynced });
  }

  // Local server: instant < 5ms response, push to Google Sheets in background
  res.json({ success: true, address: recordToSave, cloudSynced: true });

  if (googleSheetsSync.isConfigured()) {
    setImmediate(async () => {
      try {
        const syncRes = await googleSheetsSync.upsertAddress(recordToSave);
        const ok = !!(syncRes && syncRes.success);
        updateHistorySyncStatus(addrHist?.id, ok ? 'Synced' : 'Failed');
        updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (syncRes?.error || 'Sync failed') });
        console.log(`[GoogleSheets AutoPush] Address (${recordToSave.id}) synced to live Google Sheet.`);
      } catch (e) {
        updateHistorySyncStatus(addrHist?.id, 'Failed');
        updateSyncState({ status: 'Failed', lastError: e.message });
        console.warn('[GoogleSheets] Address upsert warning:', e.message);
      }
    });
  } else {
    updateHistorySyncStatus(addrHist?.id, 'Synced');
  }
});

app.post('/api/addresses/clean-duplicates', requireAdmin, async (req, res) => {
  let addresses = readJson(addressesFile, []);
  const initialLen = addresses.length;
  const seen = new Set();
  const cleaned = [];

  for (const a of addresses) {
    if (!a) continue;
    const to = a.to || {};
    const name = (to.name || a.name || '').trim().toLowerCase();
    const phone = (to.phone || a.phone || '').replace(/\D/g, '');
    const line1 = (to.line1 || a.addressLine1 || '').trim().toLowerCase();
    const sig = phone ? `${name}::${phone}` : `${name}::${line1}`;

    if (!sig || sig === '::') {
      cleaned.push(a);
      continue;
    }
    if (!seen.has(sig)) {
      seen.add(sig);
      cleaned.push(a);
    }
  }

  const removedCount = initialLen - cleaned.length;
  if (removedCount > 0) {
    writeJson(addressesFile, cleaned, { skipCloudSync: true });
    if (googleSheetsSync.isConfigured()) {
      await googleSheetsSync.pushAddressesOnly(cleaned).catch(() => {});
    }
  }
  res.json({ success: true, removed: removedCount, total: cleaned.length, addresses: cleaned });
});

app.put('/api/addresses/:id', requireAdmin, async (req, res) => {
  const { id } = req.params;
  let addresses = readJson(addressesFile, []);
  let index = addresses.findIndex(a => a.id === id);
  if (index === -1 && isVercel && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: true });
      if (pulled.success && Array.isArray(pulled.addresses)) {
        addresses = pulled.addresses;
        index = addresses.findIndex(a => a.id === id);
      }
    } catch (e) {}
  }
  if (index === -1) {
    return res.status(404).json({ success: false, error: 'Address record not found.' });
  }

  const existing = addresses[index];
  const enteredBy = (req.body.enteredBy || existing.enteredBy || '').trim() || 'Admin / Staff';
  const updated = {
    ...existing,
    ...req.body,
    id: existing.id,
    enteredBy,
    updatedAt: new Date().toISOString()
  };

  addresses[index] = updated;
  writeJson(addressesFile, addresses, { skipCloudSync: true });
  broadcastDataChange('address', 'updated', updated.id);
  scheduleDatabaseToExcel(100);

  const addrUpdateHist = recordSubmissionHistory({
    recordType: 'Address',
    referenceId: updated.id,
    action: 'Updated',
    summary: `${(updated.to && updated.to.name) || 'Recipient'} · ${(updated.to && updated.to.city) || ''} · ${(updated.to && updated.to.phone) || ''}`,
    syncStatus: 'Pending',
    submittedBy: enteredBy
  });

  // Notify admin & create permanent history log
  try {
    const toName = (updated.to && updated.to.name) || 'Recipient';
    const notifications = readJson(notificationsFile, []);
    notifications.push({
      id: 'NTF-' + crypto.randomBytes(4).toString('hex').toUpperCase(),
      staffId: 'admin',
      message: `Updated courier address for "${toName}" (${updated.id}) by ${enteredBy}`,
      type: 'address',
      read: false,
      createdAt: new Date().toISOString()
    });
    writeJson(notificationsFile, notifications);
  } catch (err) {
    console.error('Failed to create notification for address update', err);
  }

  if (isVercel) {
    let cloudSynced = false;
    if (googleSheetsSync.isConfigured()) {
      try {
        const syncRes = await googleSheetsSync.upsertAddress(updated);
        cloudSynced = !!(syncRes && syncRes.success);
        updateHistorySyncStatus(addrUpdateHist?.id, cloudSynced ? 'Synced' : 'Failed');
        updateSyncState({ status: cloudSynced ? 'Synced' : 'Failed', lastSyncAt: cloudSynced ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: cloudSynced ? null : (syncRes?.error || 'Address update sync failed') });
        console.log(`[GoogleSheets] Updated address (${updated.id}) permanent cloud sync:`, cloudSynced);
      } catch (e) {
        updateHistorySyncStatus(addrUpdateHist?.id, 'Failed');
        updateSyncState({ status: 'Failed', lastError: e.message });
        console.warn('[GoogleSheets] Address update warning:', e.message);
      }
    } else {
      updateHistorySyncStatus(addrUpdateHist?.id, 'Synced');
    }
    return res.json({ success: true, address: updated, cloudSynced });
  }

  // Local server: instant < 5ms response, push update to Google Sheets in background
  res.json({ success: true, address: updated, cloudSynced: true });

  if (googleSheetsSync.isConfigured()) {
    setImmediate(async () => {
      try {
        const syncRes = await googleSheetsSync.upsertAddress(updated);
        const ok = !!(syncRes && syncRes.success);
        updateHistorySyncStatus(addrUpdateHist?.id, ok ? 'Synced' : 'Failed');
        updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (syncRes?.error || 'Address update sync failed') });
        console.log(`[GoogleSheets AutoPush] Updated address (${updated.id}) synced to live Google Sheet.`);
      } catch (e) {
        updateHistorySyncStatus(addrUpdateHist?.id, 'Failed');
        updateSyncState({ status: 'Failed', lastError: e.message });
        console.warn('[GoogleSheets] Address update warning:', e.message);
      }
    });
  } else {
    updateHistorySyncStatus(addrUpdateHist?.id, 'Synced');
  }
});

app.delete('/api/addresses/:id', requireAdmin, async (req, res) => {
  const { id } = req.params;
  let addresses = readJson(addressesFile, []);
  if (isVercel && googleSheetsSync.isConfigured()) {
    try {
      const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: true });
      if (pulled.success && Array.isArray(pulled.addresses)) {
        addresses = pulled.addresses;
      }
    } catch (e) {}
  }
  const initialLen = addresses.length;
  const targetAddr = addresses.find(a => a.id === id);
  addresses = addresses.filter(a => a.id !== id);

  if (addresses.length === initialLen) {
    return res.status(404).json({ success: false, error: 'Address record not found.' });
  }

  recordDeletedId('addresses', id);
  writeJson(addressesFile, addresses, { skipCloudSync: true });
  scheduleDatabaseToExcel(100);
  broadcastDataChange('address', 'deleted', id);
  const delAddrHist = recordSubmissionHistory({
    recordType: 'Address',
    referenceId: id,
    action: 'Deleted',
    summary: `Deleted address record: ${(targetAddr?.to && targetAddr.to.name) || id}`,
    syncStatus: 'Pending',
    submittedBy: 'Admin / User'
  });
  if (googleSheetsSync.isConfigured()) {
    try {
      const r = await googleSheetsSync.pushAddressesOnly(addresses, { isDelete: true });
      const ok = !!(r && r.success);
      updateHistorySyncStatus(delAddrHist?.id, ok ? 'Synced' : 'Failed');
      updateSyncState({ status: ok ? 'Synced' : 'Failed', lastSyncAt: ok ? new Date().toISOString() : getSyncState().lastSyncAt, lastError: ok ? null : (r?.error || 'Address delete sync failed') });
    } catch (e) {
      updateHistorySyncStatus(delAddrHist?.id, 'Failed');
      updateSyncState({ status: 'Failed', lastError: e.message });
      console.warn('[GoogleSheets] Delete address cloud sync warning:', e.message);
    }
  } else {
    updateHistorySyncStatus(delAddrHist?.id, 'Synced');
  }
  res.json({ success: true, id });
});

// ── Master Excel Database API Endpoints (3 Sheets: Staff, Students, Addresses) ──
app.get('/api/excel/download', async (req, res) => {
  try {
    let submissions = readJson(submissionsFile, []);
    let staff = readJson(staffFile, []);
    let addresses = readJson(addressesFile, []);

    // Always merge with live Google Sheets so User Details, Staff, and Addresses from all devices are included
    if (googleSheetsSync.isConfigured()) {
      try {
        const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: true });
        if (pulled.success) {
          if (Array.isArray(pulled.students) && pulled.students.length > 0) {
            submissions = mergeById(submissions, pulled.students, 'submissionId');
            writeJson(submissionsFile, submissions, { skipCloudSync: true });
          }
          if (Array.isArray(pulled.staff) && pulled.staff.length > 0) {
            staff = mergeById(staff, pulled.staff, 'staffId');
            writeJson(staffFile, staff, { skipCloudSync: true });
          }
          if (Array.isArray(pulled.addresses) && pulled.addresses.length > 0) {
            addresses = mergeById(addresses, pulled.addresses, 'id');
            writeJson(addressesFile, addresses, { skipCloudSync: true });
          }
        }
      } catch (e) {
        console.warn('[ExcelDB] Cloud pull before Excel download warning:', e.message);
      }
    }

    const buffer = excelDb.getExcelBuffer(submissions, staff, addresses);
    if (!buffer) {
      return res.status(500).json({ success: false, error: 'Failed to generate Excel database' });
    }
    const timestamp = new Date().toISOString().slice(0, 10);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="IIT_Database_Staff_Students_Addresses_${timestamp}.xlsx"`);
    res.send(buffer);
  } catch (err) {
    console.error('[ExcelDB] Download error:', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

app.get('/api/excel/status', async (req, res) => {
  try {
    let submissions = readJson(submissionsFile, []);
    let staff = readJson(staffFile, []);
    let addresses = readJson(addressesFile, []);

    if (googleSheetsSync.isConfigured() && (isVercel || req.query.refresh === 'true' || googleSheetsSync.shouldRefresh())) {
      try {
        const pulled = await googleSheetsSync.pullFromGoogleSheets({ force: isVercel || req.query.refresh === 'true' });
        if (pulled.success) {
          if (Array.isArray(pulled.students) && pulled.students.length > 0) {
            submissions = mergeById(submissions, pulled.students, 'submissionId');
          }
          if (Array.isArray(pulled.staff) && pulled.staff.length > 0) {
            staff = mergeById(staff, pulled.staff, 'staffId');
          }
          if (Array.isArray(pulled.addresses) && pulled.addresses.length > 0) {
            addresses = mergeById(addresses, pulled.addresses, 'id');
          }
        }
      } catch (e) {}
    }

    let fileSize = 0;
    let lastModified = null;
    const excelTarget = fs.existsSync(excelDatabaseFile) ? excelDatabaseFile : (fs.existsSync(excelDatabasePublicFile) ? excelDatabasePublicFile : null);
    if (excelTarget) {
      const stat = fs.statSync(excelTarget);
      fileSize = stat.size;
      lastModified = stat.mtime;
    }
    res.json({
      success: true,
      fileSize,
      lastModified,
      counts: {
        staff: staff.length,
        students: submissions.length,
        addresses: addresses.length
      },
      sheets: ['Staff', 'Students', 'Addresses']
    });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/excel/upload', requireAdmin, (req, res) => {
  try {
    const { base64 } = req.body;
    if (!base64) {
      return res.status(400).json({ success: false, error: 'Excel file base64 data is required.' });
    }
    const buffer = Buffer.from(base64, 'base64');
    const parsed = excelDb.readFromExcelFile(buffer);
    if (!parsed) {
      return res.status(400).json({ success: false, error: 'Could not parse Excel database file.' });
    }

    let updatedStaffCount = 0;
    let updatedSubmissionsCount = 0;
    let updatedAddressesCount = 0;

    if (parsed.staff && parsed.staff.length > 0) {
      writeJson(staffFile, parsed.staff);
      updatedStaffCount = parsed.staff.length;
    }
    if (parsed.submissions && parsed.submissions.length > 0) {
      writeJson(submissionsFile, parsed.submissions);
      updatedSubmissionsCount = parsed.submissions.length;
    }
    if (parsed.addresses && parsed.addresses.length > 0) {
      writeJson(addressesFile, parsed.addresses);
      updatedAddressesCount = parsed.addresses.length;
    }

    syncDatabaseToExcel();

    res.json({
      success: true,
      imported: {
        staff: updatedStaffCount,
        students: updatedSubmissionsCount,
        addresses: updatedAddressesCount
      }
    });
  } catch (err) {
    console.error('[ExcelDB] Upload error:', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/excel/sync', requireAdmin, (req, res) => {
  syncDatabaseToExcel();
  res.json({ success: true, message: 'Excel database synchronized successfully.' });
});

// ── Google Sheets / Google Drive Integration Endpoints ──
app.get('/api/google-sheets/config', requireAdmin, (req, res) => {
  try {
    const config = googleSheetsSync.getConfig();
    res.json({ success: true, config });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/google-sheets/config', requireAdmin, async (req, res) => {
  try {
    const { webAppUrl, spreadsheetUrl, autoSync, enabled } = req.body;
    const updated = googleSheetsSync.saveConfig({
      webAppUrl: (webAppUrl !== undefined) ? webAppUrl.trim() : undefined,
      spreadsheetUrl: (spreadsheetUrl !== undefined) ? spreadsheetUrl.trim() : undefined,
      autoSync: autoSync !== undefined ? !!autoSync : true,
      enabled: enabled !== undefined ? !!enabled : true
    });

    let testResult = null;
    let initialSync = null;

    if (updated.webAppUrl) {
      testResult = await googleSheetsSync.testConnection(updated.webAppUrl, updated.spreadsheetUrl);
      if (testResult.success) {
        // Automatically pull existing data into site
        const pullRes = await googleSheetsSync.pullFromGoogleSheets();
        if (pullRes.success) {
          if (pullRes.students && pullRes.students.length > 0) {
            const localSubs = readJson(submissionsFile, []);
            const merged = localSubs.length === 0 ? pullRes.students : mergeById(localSubs, pullRes.students, 'submissionId');
            fs.writeFileSync(submissionsFile, JSON.stringify(merged, null, 2), 'utf8');
          }
          if (pullRes.staff && pullRes.staff.length > 0) {
            const localStaff = readJson(staffFile, []);
            const merged = localStaff.length === 0 ? pullRes.staff : mergeById(localStaff, pullRes.staff, 'staffId');
            fs.writeFileSync(staffFile, JSON.stringify(merged, null, 2), 'utf8');
          }
          if (pullRes.addresses && pullRes.addresses.length > 0) {
            const localAddr = readJson(addressesFile, []);
            const merged = localAddr.length === 0 ? pullRes.addresses : mergeById(localAddr, pullRes.addresses, 'id');
            fs.writeFileSync(addressesFile, JSON.stringify(merged, null, 2), 'utf8');
          }
          syncDatabaseToExcel();
        }

        // Push combined dataset to Google Sheets so both have full master data
        const finalSubs = readJson(submissionsFile, []);
        const finalStaff = readJson(staffFile, []);
        const finalAddr = readJson(addressesFile, []);
        initialSync = await googleSheetsSync.pushToGoogleSheets(finalSubs, finalStaff, finalAddr);
      }
    }

    res.json({ success: true, config: updated, testResult, initialSync });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/google-sheets/test', requireAdmin, async (req, res) => {
  try {
    const { webAppUrl, spreadsheetUrl } = req.body;
    const result = await googleSheetsSync.testConnection(webAppUrl, spreadsheetUrl);
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/google-sheets/sync', requireAdmin, async (req, res) => {
  try {
    const submissions = readJson(submissionsFile, []);
    const staff = readJson(staffFile, []);
    const addresses = readJson(addressesFile, []);
    const result = await googleSheetsSync.pushToGoogleSheets(submissions, staff, addresses);
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/google-sheets/pull', requireAdmin, async (req, res) => {
  try {
    const result = await googleSheetsSync.pullFromGoogleSheets();
    if (!result.success) {
      return res.status(400).json(result);
    }

    let updatedStaffCount = 0;
    let updatedSubmissionsCount = 0;
    let updatedAddressesCount = 0;

    if (result.staff && result.staff.length > 0) {
      writeJson(staffFile, result.staff);
      updatedStaffCount = result.staff.length;
    }
    if (result.students && result.students.length > 0) {
      writeJson(submissionsFile, result.students);
      updatedSubmissionsCount = result.students.length;
    }
    if (result.addresses && result.addresses.length > 0) {
      writeJson(addressesFile, result.addresses);
      updatedAddressesCount = result.addresses.length;
    }

    syncDatabaseToExcel();

    res.json({
      success: true,
      message: 'Successfully pulled and restored data from Google Sheets',
      spreadsheetName: result.spreadsheetName,
      imported: {
        staff: updatedStaffCount,
        students: updatedSubmissionsCount,
        addresses: updatedAddressesCount
      }
    });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.get('/api/google-sheets/script-code', requireAdmin, (req, res) => {
  res.json({ success: true, scriptCode: googleSheetsSync.getScriptCode() });
});

app.get('/address', (req, res) => {
  res.redirect('/address.html');
});

app.get('/address.html', (req, res) => {
  if (!sendIfFileExists(res, 'address.html')) {
    res.status(404).send('Address Manager page not found');
  }
});

function writeBackendPort(portNumber) {
  try {
    fs.writeFileSync(backendPortFile, String(portNumber), 'utf8');
  } catch (e) {
    // Ignore write errors (e.g. read-only filesystem on Vercel)
  }
}

function getLocalIpAddresses() {
  const interfaces = os.networkInterfaces();
  const addresses = [];
  for (const name of Object.keys(interfaces)) {
    for (const iface of interfaces[name]) {
      if (iface.family === 'IPv4' && !iface.internal) {
        addresses.push(iface.address);
      }
    }
  }
  return addresses;
}

let isRetryingCloudSync = false;
async function retryPendingCloudSync() {
  if (isRetryingCloudSync || !googleSheetsSync.isConfigured()) return;
  const history = readJson(historyFile, []);
  const hasPending = history.some(h => h.syncStatus === 'Pending' || h.syncStatus === 'Failed');
  const state = getSyncState();
  if (!hasPending && state.status === 'Synced') return;

  isRetryingCloudSync = true;
  try {
    const submissions = readJson(submissionsFile, []);
    const staff = readJson(staffFile, []);
    const addresses = readJson(addressesFile, []);
    const resSync = await googleSheetsSync.pushToGoogleSheets(submissions, staff, addresses);
    if (resSync && resSync.success) {
      let changed = false;
      const latestHist = readJson(historyFile, []);
      latestHist.forEach(h => {
        if (h.syncStatus === 'Pending' || h.syncStatus === 'Failed') {
          h.syncStatus = 'Synced';
          h.updatedAt = new Date().toISOString();
          changed = true;
        }
      });
      if (changed) fs.writeFileSync(historyFile, JSON.stringify(latestHist, null, 2), 'utf8');
      updateSyncState({ status: 'Synced', lastSyncAt: new Date().toISOString(), lastError: null });
      broadcastDataChange('sync', 'synced', 'auto-retry');
      console.log('[GoogleSheets AutoRetry] Pending/Failed records synchronized cleanly.');
    }
  } catch (e) {
    console.warn('[GoogleSheets AutoRetry] Retry deferred:', e.message);
  } finally {
    isRetryingCloudSync = false;
  }
}

function startServer(currentPort) {
  const server = app.listen(currentPort, '0.0.0.0', () => {
    writeBackendPort(currentPort);
    const ips = getLocalIpAddresses();
    console.log('========================================================');
    console.log('   INDIAN INFO TECH - SERVER RUNNING');
    console.log(`   Local Machine Access   : http://localhost:${currentPort}`);
    ips.forEach(ip => {
      console.log(`   Other Devices / Wi-Fi  : http://${ip}:${currentPort}`);
    });
    console.log('   Excel Database         : database.xlsx (Active)');
    console.log('   Google Sheets Status   : ' + (googleSheetsSync.isConfigured() ? 'LIVE SYNC ACTIVE' : 'Configure in Admin -> Google Sheets'));
    console.log('========================================================');
    setInterval(() => { retryPendingCloudSync(); }, 30000);
  });

  server.on('error', (error) => {
    if (error.code === 'EADDRINUSE') {
      const nextPort = currentPort + 1;
      console.warn(`Port ${currentPort} is busy. Trying ${nextPort}...`);
      startServer(nextPort);
    } else {
      throw error;
    }
  });
}

// Only start the server when run directly (e.g. node server-express.js)
// When imported by Vercel serverless, just export the app
if (require.main === module) {
  startServer(process.env.PORT || 5000);
}

module.exports = app;
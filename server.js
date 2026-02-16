const http = require('http');
const fs = require('fs');
const fsp = fs.promises;
const path = require('path');
const url = require('url');

const PORT = process.env.PORT || 3000;
const ROOT_DIR = __dirname;
const PUBLIC_DIR = path.join(ROOT_DIR, 'public');
const DATA_DIR = path.join(ROOT_DIR, 'data');
const XLSX_MIN_PATH = path.join(ROOT_DIR, 'node_modules', 'xlsx', 'dist', 'xlsx.full.min.js');

async function ensureDataDir() {
  await fsp.mkdir(DATA_DIR, { recursive: true });
}

function sendJson(res, status, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': Buffer.byteLength(body)
  });
  res.end(body);
}

function sendText(res, status, text) {
  res.writeHead(status, { 'Content-Type': 'text/plain; charset=utf-8' });
  res.end(text);
}

async function readBody(req, limitBytes) {
  return new Promise((resolve, reject) => {
    let total = 0;
    const chunks = [];

    req.on('data', (chunk) => {
      total += chunk.length;
      if (total > limitBytes) {
        reject(new Error('Body too large'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });

    req.on('end', () => {
      resolve(Buffer.concat(chunks));
    });

    req.on('error', (err) => {
      reject(err);
    });
  });
}

function parseJsonBuffer(buffer) {
  try {
    return JSON.parse(buffer.toString('utf8'));
  } catch (error) {
    return null;
  }
}

function sanitizeName(fileName) {
  const base = path.basename(fileName || 'sheet.xlsx');
  return base.replace(/[^a-zA-Z0-9._-]/g, '_');
}

function generateId() {
  const now = Date.now().toString(36);
  const random = Math.random().toString(36).slice(2, 8);
  return now + random;
}

function colName(index) {
  let n = index;
  let name = '';
  while (n >= 0) {
    name = String.fromCharCode((n % 26) + 65) + name;
    n = Math.floor(n / 26) - 1;
  }
  return name;
}

function normalizeRows(rows) {
  if (!Array.isArray(rows)) {
    return [];
  }
  let maxCols = 0;
  for (let r = 0; r < rows.length; r += 1) {
    const row = Array.isArray(rows[r]) ? rows[r] : [];
    if (row.length > maxCols) {
      maxCols = row.length;
    }
  }

  const normalized = [];
  for (let r = 0; r < rows.length; r += 1) {
    const source = Array.isArray(rows[r]) ? rows[r] : [];
    const row = [];
    for (let c = 0; c < maxCols; c += 1) {
      row.push(source[c] === undefined || source[c] === null ? '' : String(source[c]));
    }
    normalized.push(row);
  }
  return normalized;
}

function normalizeHeaders(headers, colCount) {
  const source = Array.isArray(headers) ? headers : [];
  const count = Math.max(colCount || 0, source.length);
  const used = new Set();
  const out = [];

  for (let i = 0; i < count; i += 1) {
    const raw = source[i] === undefined || source[i] === null ? '' : String(source[i]).trim();
    let key = raw || ('COL_' + colName(i));

    if (used.has(key)) {
      let suffix = 2;
      while (used.has(key + '_' + suffix)) {
        suffix += 1;
      }
      key = key + '_' + suffix;
    }

    used.add(key);
    out.push(key);
  }

  return out;
}

function rowArraysToObjects(headers, rowArrays) {
  const normalized = normalizeRows(rowArrays);
  const rows = [];

  for (let r = 0; r < normalized.length; r += 1) {
    const obj = {};
    for (let c = 0; c < headers.length; c += 1) {
      obj[headers[c]] = normalized[r][c] === undefined ? '' : String(normalized[r][c]);
    }
    rows.push(obj);
  }

  return rows;
}

function rowObjectsToArrays(headers, rows) {
  const source = Array.isArray(rows) ? rows : [];
  const out = [];

  for (let r = 0; r < source.length; r += 1) {
    const obj = source[r] && typeof source[r] === 'object' ? source[r] : {};
    const row = [];
    for (let c = 0; c < headers.length; c += 1) {
      const value = obj[headers[c]];
      row.push(value === undefined || value === null ? '' : String(value));
    }
    out.push(row);
  }

  return out;
}

function normalizeRowArrayToCols(row, colCount) {
  const source = Array.isArray(row) ? row : [];
  const out = [];
  for (let i = 0; i < colCount; i += 1) {
    const v = source[i];
    out.push(v === undefined || v === null ? '' : String(v));
  }
  return out;
}

function legacyToCurrentRecord(record) {
  const source = record && typeof record === 'object' ? record : {};

  if (Array.isArray(source.headers) && Array.isArray(source.rows) && (source.rows.length === 0 || typeof source.rows[0] === 'object')) {
    const headers = normalizeHeaders(source.headers, source.headers.length);
    const rows = rowArraysToObjects(headers, rowObjectsToArrays(headers, source.rows));
    return { ...source, headers, rows };
  }

  const matrix = normalizeRows(source.rows);
  if (matrix.length === 0) {
    return { ...source, headers: [], rows: [] };
  }

  const headers = normalizeHeaders(matrix[0], matrix[0].length);
  const rowArrays = matrix.slice(1);
  const rows = rowArraysToObjects(headers, rowArrays);
  return { ...source, headers, rows };
}

function toClientItem(record) {
  const headers = Array.isArray(record.headers) ? record.headers : [];
  const rowArrays = rowObjectsToArrays(headers, record.rows);
  const rows = [headers].concat(rowArrays);

  return {
    id: record.id,
    fileName: record.fileName,
    sheetName: record.sheetName || '',
    rows,
    createdAt: record.createdAt,
    updatedAt: record.updatedAt
  };
}

async function writeSheetFile(sheet) {
  const filePath = path.join(DATA_DIR, sheet.id + '.json');
  await fsp.writeFile(filePath, JSON.stringify(sheet, null, 2), 'utf8');
}

async function readSheetFile(id) {
  const filePath = path.join(DATA_DIR, id + '.json');
  const text = await fsp.readFile(filePath, 'utf8');
  const parsed = JSON.parse(text);
  const converted = legacyToCurrentRecord(parsed);
  return converted;
}

async function listSheets() {
  const names = await fsp.readdir(DATA_DIR);
  const result = [];
  for (let i = 0; i < names.length; i += 1) {
    if (!names[i].endsWith('.json')) {
      continue;
    }
    const filePath = path.join(DATA_DIR, names[i]);
    const text = await fsp.readFile(filePath, 'utf8');
    const parsed = legacyToCurrentRecord(JSON.parse(text));
    result.push({
      id: parsed.id,
      fileName: parsed.fileName,
      sheetName: parsed.sheetName || '',
      updatedAt: parsed.updatedAt,
      rowCount: Array.isArray(parsed.rows) ? parsed.rows.length : 0,
      colCount: Array.isArray(parsed.headers) ? parsed.headers.length : 0
    });
  }
  result.sort((a, b) => (a.updatedAt < b.updatedAt ? 1 : -1));
  return result;
}

function getMimeType(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.html') return 'text/html; charset=utf-8';
  if (ext === '.css') return 'text/css; charset=utf-8';
  if (ext === '.js') return 'application/javascript; charset=utf-8';
  if (ext === '.json') return 'application/json; charset=utf-8';
  return 'application/octet-stream';
}

async function serveXlsxMin(res) {
  try {
    const data = await fsp.readFile(XLSX_MIN_PATH);
    res.writeHead(200, { 'Content-Type': 'application/javascript; charset=utf-8' });
    res.end(data);
  } catch (err) {
    sendText(res, 500, 'xlsx.min.js not found. Run npm install first.');
  }
}

async function serveStatic(reqPath, res) {
  if (reqPath === '/xlsx.min.js') {
    await serveXlsxMin(res);
    return;
  }

  const safePath = reqPath === '/' ? '/index.html' : reqPath;
  const normalized = path.normalize(safePath).replace(/^([.][.][/\\])+/, '');
  const target = path.join(PUBLIC_DIR, normalized);

  if (!target.startsWith(PUBLIC_DIR)) {
    sendText(res, 403, 'Forbidden');
    return;
  }

  try {
    const data = await fsp.readFile(target);
    res.writeHead(200, { 'Content-Type': getMimeType(target) });
    res.end(data);
  } catch (err) {
    if (err && err.code === 'ENOENT') {
      sendText(res, 404, 'Not found');
      return;
    }
    sendText(res, 500, 'Server error');
  }
}

async function handleApi(req, res, parsedUrl) {
  if (req.method === 'GET' && parsedUrl.pathname === '/api/files') {
    const items = await listSheets();
    sendJson(res, 200, { items });
    return;
  }

  if (req.method === 'POST' && parsedUrl.pathname === '/api/upload') {
    const body = await readBody(req, 10 * 1024 * 1024);
    const payload = parseJsonBuffer(body);

    if (!payload || !Array.isArray(payload.rows)) {
      sendJson(res, 400, { error: 'Invalid upload payload' });
      return;
    }

    const fileName = sanitizeName(payload.fileName || 'sheet.xlsx');
    const ext = path.extname(fileName).toLowerCase();
    if (ext !== '.xlsx' && ext !== '.xls') {
      sendJson(res, 400, { error: 'Only .xlsx/.xls files are supported' });
      return;
    }

    const matrix = normalizeRows(payload.rows);
    const headers = matrix.length > 0 ? normalizeHeaders(matrix[0], matrix[0].length) : [];
    const rowArrays = matrix.length > 1 ? matrix.slice(1) : [];
    const rowObjects = rowArraysToObjects(headers, rowArrays);

    const now = new Date().toISOString();
    const record = {
      id: generateId(),
      fileName,
      sheetName: typeof payload.sheetName === 'string' ? payload.sheetName : 'Sheet1',
      headers,
      rows: rowObjects,
      createdAt: now,
      updatedAt: now
    };

    await writeSheetFile(record);
    sendJson(res, 200, { item: toClientItem(record) });
    return;
  }

  const segments = parsedUrl.pathname.split('/').filter(Boolean);
  if (segments.length >= 3 && segments[0] === 'api' && segments[1] === 'files') {
    const id = segments[2];
    if (!id || !/^[a-z0-9]+$/i.test(id)) {
      sendJson(res, 400, { error: 'Invalid id' });
      return;
    }

    if (req.method === 'GET' && segments.length === 3) {
      try {
        const item = await readSheetFile(id);
        sendJson(res, 200, { item: toClientItem(item) });
      } catch (err) {
        if (err && err.code === 'ENOENT') {
          sendJson(res, 404, { error: 'File not found' });
          return;
        }
        throw err;
      }
      return;
    }

    if (req.method === 'PUT' && segments.length === 4 && segments[3] === 'rows') {
      const body = await readBody(req, 20 * 1024 * 1024);
      const payload = parseJsonBuffer(body);
      if (!payload || !Array.isArray(payload.updates)) {
        sendJson(res, 400, { error: 'Invalid rows patch payload' });
        return;
      }

      try {
        const item = await readSheetFile(id);

        const currentRows = rowObjectsToArrays(item.headers, item.rows);
        const nextHeaders = Array.isArray(payload.headers)
          ? normalizeHeaders(payload.headers, payload.headers.length)
          : item.headers.slice();

        let workingRows = currentRows.slice();
        if (nextHeaders.length !== item.headers.length) {
          const resized = [];
          for (let i = 0; i < workingRows.length; i += 1) {
            resized.push(normalizeRowArrayToCols(workingRows[i], nextHeaders.length));
          }
          workingRows = resized;
        }

        for (let i = 0; i < payload.updates.length; i += 1) {
          const u = payload.updates[i];
          if (!u || typeof u !== 'object') {
            continue;
          }
          const idx = Number(u.index);
          if (!Number.isInteger(idx) || idx < 0) {
            continue;
          }

          while (workingRows.length <= idx) {
            workingRows.push(normalizeRowArrayToCols([], nextHeaders.length));
          }
          workingRows[idx] = normalizeRowArrayToCols(u.row, nextHeaders.length);
        }

        item.headers = nextHeaders;
        item.rows = rowArraysToObjects(nextHeaders, workingRows);
        item.updatedAt = new Date().toISOString();

        await writeSheetFile(item);
        sendJson(res, 200, { item: toClientItem(item) });
      } catch (err) {
        if (err && err.code === 'ENOENT') {
          sendJson(res, 404, { error: 'File not found' });
          return;
        }
        throw err;
      }
      return;
    }

    if (req.method === 'PUT' && segments.length === 3) {
      const body = await readBody(req, 20 * 1024 * 1024);
      const payload = parseJsonBuffer(body);
      if (!payload || !Array.isArray(payload.rows)) {
        sendJson(res, 400, { error: 'Invalid rows payload' });
        return;
      }

      try {
        const item = await readSheetFile(id);
        const matrix = normalizeRows(payload.rows);
        item.headers = matrix.length > 0 ? normalizeHeaders(matrix[0], matrix[0].length) : [];
        item.rows = matrix.length > 1 ? rowArraysToObjects(item.headers, matrix.slice(1)) : [];
        item.updatedAt = new Date().toISOString();
        await writeSheetFile(item);
        sendJson(res, 200, { item: toClientItem(item) });
      } catch (err) {
        if (err && err.code === 'ENOENT') {
          sendJson(res, 404, { error: 'File not found' });
          return;
        }
        throw err;
      }
      return;
    }
  }

  sendJson(res, 404, { error: 'Unknown API route' });
}

async function requestHandler(req, res) {
  const parsedUrl = url.parse(req.url || '/');

  try {
    if (parsedUrl.pathname.startsWith('/api/')) {
      await handleApi(req, res, parsedUrl);
      return;
    }
    await serveStatic(parsedUrl.pathname, res);
  } catch (err) {
    sendJson(res, 500, { error: 'Internal server error', details: err.message });
  }
}

async function start() {
  await ensureDataDir();
  const server = http.createServer((req, res) => {
    requestHandler(req, res);
  });

  server.listen(PORT, () => {
    console.log('Server started: http://localhost:' + PORT);
  });
}

start();

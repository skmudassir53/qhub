/**
 * SharePoint client using Azure AD App Registration (client credentials flow).
 *
 * No user interaction needed — the app authenticates directly with client ID + secret.
 * Reads config from .env file.
 *
 * Files accessed:
 *   - QHUB DATA.xlsx
 *   - QHub Product Database.xlsx
 */

require('dotenv').config();
const fs   = require('fs');
const path = require('path');

const GRAPH = 'https://graph.microsoft.com/v1.0';

// Azure AD credentials from .env
const TENANT_ID     = process.env.AZURE_TENANT_ID;
const CLIENT_ID     = process.env.AZURE_CLIENT_ID;
const CLIENT_SECRET = process.env.AZURE_CLIENT_SECRET;

// SharePoint file locations from .env (with defaults)
const SP_HOSTNAME  = process.env.SP_HOSTNAME   || 'danfoss.sharepoint.com';
const SP_SITE_PATH = process.env.SP_SITE_PATH  || '/sites/FCRHHFPune';
const SP_DRIVE     = process.env.SP_DRIVE_NAME || 'Documents';
const QHUB_PATH    = process.env.QHUB_DATA_PATH   || 'General/QHub/QHUB DATA.xlsx';
const PRODUCT_PATH = process.env.PRODUCT_DB_PATH_SP || 'General/QHub/QHub Product Database.xlsx';

// ─── Token management (client credentials — no user login) ─────────────────

let _token = null, _expiresAt = 0;

async function getToken() {
  if (_token && Date.now() < _expiresAt) return _token;

  const r = await fetch(`https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: [
      `client_id=${CLIENT_ID}`,
      `client_secret=${encodeURIComponent(CLIENT_SECRET)}`,
      `scope=${encodeURIComponent('https://graph.microsoft.com/.default')}`,
      `grant_type=client_credentials`,
    ].join('&'),
  });

  const j = await r.json();
  if (j.error) throw new Error(`Token error: ${j.error_description || j.error}`);

  _token = j.access_token;
  _expiresAt = Date.now() + ((j.expires_in || 3600) - 60) * 1000;
  console.log('SharePoint: token acquired (client credentials)');
  return _token;
}

// ─── Graph helpers ─────────────────────────────────────────────────────────

async function graphGet(p, retries = 3) {
  for (let attempt = 1; attempt <= retries; attempt++) {
    const r = await fetch(`${GRAPH}${p}`, { headers: { Authorization: `Bearer ${await getToken()}` } });
    if (r.ok) return r;
    const body = await r.text();
    // Retry on 409 (eTag / resourceModified) and 429 (throttling)
    if ((r.status === 409 || r.status === 429) && attempt < retries) {
      const wait = r.status === 429
        ? (parseInt(r.headers.get('Retry-After') || '2', 10) * 1000)
        : (500 * attempt);           // 500ms, 1000ms back-off for 409
      console.warn(`Graph GET ${p}: ${r.status} — retrying in ${wait}ms (attempt ${attempt}/${retries})`);
      await new Promise(ok => setTimeout(ok, wait));
      continue;
    }
    throw new Error(`Graph GET ${p}: ${r.status} ${body}`);
  }
}
async function graphJson(p) { return (await graphGet(p)).json(); }
async function graphPut(p, buf) {
  const r = await fetch(`${GRAPH}${p}`, { method: 'PUT', headers: { Authorization: `Bearer ${await getToken()}`, 'Content-Type': 'application/octet-stream' }, body: buf });
  if (!r.ok) throw new Error(`Graph PUT ${p}: ${r.status} ${await r.text()}`);
}
async function graphPost(p, body) {
  const r = await fetch(`${GRAPH}${p}`, { method: 'POST', headers: { Authorization: `Bearer ${await getToken()}`, 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  if (!r.ok) throw new Error(`Graph POST ${p}: ${r.status} ${await r.text()}`);
  return r.json();
}

// ─── Resolve site & drive (cached) ─────────────────────────────────────────

let _siteId = null, _driveId = null;

async function getDriveId() {
  if (_driveId) return _driveId;
  if (!_siteId) {
    const site = await graphJson(`/sites/${SP_HOSTNAME}:${SP_SITE_PATH}?$select=id`);
    _siteId = site.id;
    console.log('SharePoint site:', _siteId);
  }
  const drives = await graphJson(`/sites/${_siteId}/drives?$select=id,name`);
  const d = drives.value.find(d => d.name.toLowerCase() === SP_DRIVE.toLowerCase());
  if (!d) throw new Error(`Drive "${SP_DRIVE}" not found. Available: ${drives.value.map(d => d.name)}`);
  _driveId = d.id;
  console.log('SharePoint drive:', _driveId);
  return _driveId;
}

// ─── Download / Upload (with request coalescing + buffer cache) ─────────

const _inflight = new Map();   // key → Promise<Buffer>  — deduplicates concurrent downloads
const _cache    = new Map();   // key → { buf, ts }       — time-limited buffer cache
const CACHE_TTL = 5 * 60 * 1000;  // 5 minutes

async function download(filePath) {
  // Return cached buffer if still fresh
  const cached = _cache.get(filePath);
  if (cached && (Date.now() - cached.ts) < CACHE_TTL) {
    console.log(`SharePoint download (cached): ${filePath}`);
    return cached.buf;
  }

  // If a download for the same file is already in-flight, reuse its promise
  if (_inflight.has(filePath)) {
    console.log(`SharePoint download (coalesced): ${filePath}`);
    return _inflight.get(filePath);
  }

  const promise = (async () => {
    const id = await getDriveId();
    const enc = encodeURIComponent(filePath).replace(/%2F/g, '/');
    console.log(`SharePoint download: ${filePath}`);
    const buf = Buffer.from(await (await graphGet(`/drives/${id}/root:/${enc}:/content`)).arrayBuffer());
    _cache.set(filePath, { buf, ts: Date.now() });
    return buf;
  })();

  _inflight.set(filePath, promise);
  try   { return await promise; }
  finally { _inflight.delete(filePath); }
}

async function upload(filePath, buf) {
  const id = await getDriveId();
  const enc = encodeURIComponent(filePath).replace(/%2F/g, '/');
  if (buf.length <= 4 * 1024 * 1024) {
    console.log(`SharePoint upload: ${filePath} (${buf.length} bytes)`);
    await graphPut(`/drives/${id}/root:/${enc}:/content`, buf);
  } else {
    console.log(`SharePoint upload (large): ${filePath} (${buf.length} bytes)`);
    const sess = await graphPost(`/drives/${id}/root:/${enc}:/createUploadSession`, {
      item: { '@microsoft.graph.conflictBehavior': 'replace' },
    });
    let off = 0;
    while (off < buf.length) {
      const end = Math.min(off + 10485760, buf.length);
      await fetch(sess.uploadUrl, {
        method: 'PUT',
        headers: { 'Content-Length': String(end - off), 'Content-Range': `bytes ${off}-${end - 1}/${buf.length}` },
        body: buf.slice(off, end),
      });
      off = end;
    }
  }
  console.log(`SharePoint upload done: ${filePath}`);
}

// ─── Warm-up (call once at server start to pre-cache token + site + drive) ──

async function warmUp() {
  if (!isSharePointConfigured()) return;
  try {
    console.log('SharePoint warm-up: acquiring token + resolving site/drive …');
    await getDriveId();            // chains: getToken → site → drive
    // Pre-download files so the first user request is instant
    console.log('SharePoint warm-up: pre-downloading product database …');
    await download(PRODUCT_PATH);
    console.log('SharePoint warm-up: pre-downloading QHUB data …');
    await download(QHUB_PATH);
    console.log('SharePoint warm-up: complete — all files cached, ready for requests');
  } catch (err) {
    console.error('SharePoint warm-up failed (will retry on first request):', err.message);
  }
}

// ─── Exports ───────────────────────────────────────────────────────────────

function isSharePointConfigured() {
  return !!(TENANT_ID && CLIENT_ID && CLIENT_SECRET);
}

module.exports = {
  isSharePointConfigured,
  warmUp,
  downloadQhubData:        () => download(QHUB_PATH),
  uploadQhubData:          (buf) => upload(QHUB_PATH, buf),
  downloadProductDatabase: () => download(PRODUCT_PATH),
};

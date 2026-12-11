import express from 'express';
import fs from 'fs';
import path from 'path';
import { createServer as createViteServer } from 'vite';

const DEFAULT_SCRIPT_URL =
  'https://script.google.com/macros/s/AKfycbzn33HXnlNFDfDn_SduppPVuLCmj5HfLc3ZbrghtTU8X-g4XaGdZ8nR41rRrN0EIvjdRg/exec';
const CACHE_FILE_PATH = path.resolve('.', 'cached_sync.json');

// Column indices used by the frontend Examiner table & modals
const KEEP_INDICES = new Set([
  0, 1, 3, 4, 5, 6, 7, 8, 9, 10, 11, 16, 22, 30, 31, 34, 35, 36, 37, 38, 60,
  61, 64, 67, 70, 73, 76, 79, 82, 83, 88, 92,
]);

let cachedSyncData: any = null;
let lastUpstreamSyncTime = 0;
let isRefreshingUpstream = false;

function slimSyncPayload(raw: any): any {
  const sourceRows = raw?.rows || raw?.data;
  if (!Array.isArray(sourceRows)) return raw;
  const slimRows = sourceRows.map((r: any[]) => {
    if (!Array.isArray(r)) return r;
    const arr = new Array(93).fill('');
    for (const idx of KEEP_INDICES) {
      if (r[idx] !== undefined && r[idx] !== null && r[idx] !== '') {
        arr[idx] = r[idx];
      }
    }
    return arr;
  });
  return {
    success: true,
    ok: true,
    rowCount: raw.rowCount || slimRows.length,
    rows: slimRows,
    allow: raw.allow || {
      ENGLISH: 55,
      BANGLA: 48,
      PHYSICS: 48,
      CHEMISTRY: 48,
      MATH: 48,
      BIOLOGY: 48,
      ICT: 48,
    },
    timestamp: Date.now(),
  };
}

// Load initial disk cache if present
try {
  if (fs.existsSync(CACHE_FILE_PATH)) {
    const rawText = fs.readFileSync(CACHE_FILE_PATH, 'utf8');
    const parsed = JSON.parse(rawText);
    if (parsed && (parsed.success || parsed.ok) && Array.isArray(parsed.rows)) {
      cachedSyncData = slimSyncPayload(parsed);
      lastUpstreamSyncTime = Date.now();
      console.log(
        `Loaded ${cachedSyncData.rows.length} examiner records from disk cache.`
      );
    }
  }
} catch (err: any) {
  console.warn('Could not load initial disk cache:', err?.message);
}

async function fetchUpstreamWithTimeout(url: string, timeoutMs = 90000) {
  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const response = await fetch(url, {
      headers: {
        'User-Agent':
          'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        Accept: 'application/json, text/plain, */*',
      },
      signal: controller.signal,
      redirect: 'follow',
    });
    clearTimeout(timeoutId);
    return response;
  } catch (err) {
    clearTimeout(timeoutId);
    throw err;
  }
}

async function refreshUpstreamSync(targetBaseUrl?: string): Promise<any> {
  if (isRefreshingUpstream && cachedSyncData) {
    return cachedSyncData;
  }
  isRefreshingUpstream = true;
  const baseUrl = (targetBaseUrl || DEFAULT_SCRIPT_URL).split('?')[0];

  try {
    // Try action=filterOptions first (supported by deployed Apps Script, takes ~42s for 47k rows)
    const actionsToTry = ['filterOptions', 'sync'];
    for (const action of actionsToTry) {
      const url = `${baseUrl}?action=${action}&_t=${Date.now()}`;
      try {
        const res = await fetchUpstreamWithTimeout(url, 90000);
        if (res.ok) {
          const text = await res.text();
          try {
            const json = JSON.parse(text);
            const rows = json?.rows || json?.data;
            if (json && (json.success || json.ok) && Array.isArray(rows) && rows.length > 0) {
              const slimmed = slimSyncPayload(json);
              cachedSyncData = slimmed;
              lastUpstreamSyncTime = Date.now();
              fs.promises
                .writeFile(CACHE_FILE_PATH, JSON.stringify(slimmed))
                .catch(() => {});
              isRefreshingUpstream = false;
              return slimmed;
            }
          } catch {
            // Not JSON, try next action
          }
        }
      } catch {
        // Try next action
      }
    }
  } finally {
    isRefreshingUpstream = false;
  }

  return cachedSyncData;
}

async function startServer() {
  const app = express();
  const PORT = Number(process.env.PORT) || 3000;

  app.use(express.json({ limit: '50mb' }));

  // Fast Sync Endpoint (uses memory/disk cache + non-blocking background refresh)
  app.get('/api/sync', async (req, res) => {
    const targetUrl = (req.query.url as string) || DEFAULT_SCRIPT_URL;
    const force = req.query.force === '1' || req.query.force === 'true';

    // If we already have cachedSyncData, return it immediately for 0ms latency
    // and trigger a background refresh if stale (> 60s) or forced
    if (cachedSyncData && Array.isArray(cachedSyncData.rows) && cachedSyncData.rows.length > 0) {
      const ageMs = Date.now() - lastUpstreamSyncTime;
      if (force || ageMs > 60 * 1000) {
        refreshUpstreamSync(targetUrl).catch(() => {});
      }
      return res.json({
        ...cachedSyncData,
        timestamp: Date.now(),
      });
    }

    // No cache yet — await upstream sync (up to 90s)
    const freshData = await refreshUpstreamSync(targetUrl);
    if (freshData) {
      return res.json(freshData);
    }

    return res.json({
      success: false,
      error: 'Google Sheet Sync is currently offline or unreachable.',
    });
  });

  // Fast accurate lookup endpoint using server memory cache
  app.get('/api/lookup', async (req, res) => {
    const query = String(req.query.query || req.query.q || '').trim();
    if (!query) {
      return res.json({ success: true, found: false });
    }

    if (cachedSyncData && Array.isArray(cachedSyncData.rows) && cachedSyncData.rows.length > 0) {
      const normTpin = (v: any) => String(v ?? '').trim().replace(/\.0$/, '').toUpperCase();
      const normPhone = (v: any) => {
        const s = String(v ?? '').trim().replace(/\.0$/, '');
        if (!s || /[a-zA-Z]/.test(s)) return '';
        let digits = s.replace(/\D/g, '');
        if (digits.length < 9) return '';
        if (digits.startsWith('88') && digits.length >= 12) digits = digits.slice(2);
        digits = digits.replace(/^0+/, '');
        return digits.length >= 9 ? digits : '';
      };
      const isValidRow = (r: any[]) =>
        Array.isArray(r) && Boolean(String(r[1] ?? '').trim() || String(r[9] ?? '').trim() || String(r[0] ?? '').trim());

      const qTpin = normTpin(query);
      const qPhone = normPhone(query);
      const rows: any[][] = cachedSyncData.rows;

      let matchedRow: any[] | undefined;

      // 1. Exact T-Pin
      if (qTpin) {
        matchedRow = rows.find(r => isValidRow(r) && normTpin(r[3]) === qTpin);
      }
      // 2. Exact Mobile 1
      if (!matchedRow && qPhone) {
        matchedRow = rows.find(r => isValidRow(r) && normPhone(r[9]) === qPhone);
      }
      // 3. Exact Alternate Mobile
      if (!matchedRow && qPhone) {
        matchedRow = rows.find(r =>
          isValidRow(r) && String(r[10] ?? '').split(/[,/;\n]+/).some(p => normPhone(p) === qPhone)
        );
      }
      // 4. Exact Nagad Number
      if (!matchedRow && qPhone) {
        matchedRow = rows.find(r =>
          isValidRow(r) && String(r[11] ?? '').split(/[,/;\n]+/).some(p => normPhone(p) === qPhone)
        );
      }

      if (matchedRow) {
        return res.json({
          success: true,
          found: true,
          rawRow: matchedRow,
          allow: cachedSyncData.allow,
        });
      }
    }

    return res.json({ success: true, found: false });
  });

  // API proxy endpoint to bypass CORS and handle Google Apps Script redirects
  app.get('/api/proxy', async (req, res) => {
    const targetUrl = req.query.url as string;
    if (!targetUrl) {
      return res.status(400).json({ success: false, error: 'Missing url parameter' });
    }

    // Intercept sync / filterOptions requests and serve from fast cache when available
    if (
      targetUrl.includes('action=sync') ||
      targetUrl.includes('action=filterOptions')
    ) {
      if (cachedSyncData && Array.isArray(cachedSyncData.rows) && cachedSyncData.rows.length > 0) {
        const ageMs = Date.now() - lastUpstreamSyncTime;
        if (ageMs > 60 * 1000) {
          refreshUpstreamSync(targetUrl).catch(() => {});
        }
        return res.json({
          ...cachedSyncData,
          timestamp: Date.now(),
        });
      }

      const freshData = await refreshUpstreamSync(targetUrl);
      if (freshData) {
        return res.json(freshData);
      }
    }

    try {
      const response = await fetchUpstreamWithTimeout(targetUrl, 90000);

      if (!response.ok) {
        return res.status(response.status).json({
          success: false,
          error: `Upstream HTTP ${response.status}: ${response.statusText}`,
        });
      }

      const contentType = response.headers.get('content-type') || '';
      if (contentType.includes('application/json')) {
        const json = await response.json();
        return res.json(json);
      } else {
        const text = await response.text();
        try {
          const json = JSON.parse(text);
          return res.json(json);
        } catch {
          return res.send(text);
        }
      }
    } catch (err: any) {
      return res.status(502).json({
        success: false,
        error:
          err.name === 'AbortError'
            ? 'Upstream request timed out'
            : err.message || 'Failed to fetch upstream',
      });
    }
  });

  // Mount Vite middleware in development
  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static('dist'));
    app.get('*', (_req, res) => {
      res.sendFile('dist/index.html', { root: '.' });
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${PORT}`);
    // Trigger background refresh periodically on server
    setInterval(() => {
      refreshUpstreamSync().catch(() => {});
    }, 3 * 60 * 1000);
  });
}

startServer();

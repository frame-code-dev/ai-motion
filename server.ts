import 'dotenv/config';
import http from 'node:http';
import path from 'node:path';
import express, { type Request, type Response } from 'express';
import { createServer as createViteServer } from 'vite';
import { z } from 'zod';
import {
  CONTENT_CATEGORIES,
  MOTION_STYLES,
  type MotionStyle,
} from './src/shared/types';
import {
  isSafeContentId,
  normalizeAppsScriptWebAppUrl,
  queueRowsToCsv,
  queueRowToScriptRecord,
  validateScriptForQueue,
} from './src/shared/scriptLogic';
import { generateVideoScript, regenerateStoryboardScene } from './server/geminiService';
import { createRateLimiter } from './server/rateLimiter';
import {
  getLocalStudioDb,
  LocalDbError,
  type LocalStudioDb,
} from './server/localDb';
import {
  appendSheetQueueRow,
  AppsScriptBridgeError,
  deleteSheetEligibleRow,
  listSheetQueueRows,
  pingAppsScript,
  updateSheetPendingRow,
  type FetchLike,
} from './server/appsScriptBridge';

const PORT = Number(process.env.PORT || 3000);

const generateScriptSchema = z
  .object({
    title: z.string().trim().min(3, 'Title must be at least 3 characters').max(200).optional(),
    topic: z.string().trim().min(3, 'Topic must be at least 3 characters').max(200).optional(),
    description: z.string().trim().max(1500).optional(),
    category: z.enum(CONTENT_CATEGORIES).optional(),
    targetAudience: z.string().trim().min(2).max(160).optional(),
    language: z.string().trim().min(2).max(60).optional(),
    tone: z.string().trim().min(2).max(120).optional(),
    duration: z.coerce.number().int().min(15).max(180).optional(),
    motionStyle: z.enum(MOTION_STYLES).optional(),
    createdBy: z.string().trim().max(120).optional(),
  })
  .refine((data) => Boolean((data.title || data.topic || '').trim().length >= 3), {
    message: 'Title must be at least 3 characters',
    path: ['title'],
  });

const workerStatusSchema = z.object({
  status: z.string().trim().min(2).max(32),
  video_path: z.string().max(1000).optional(),
  youtube_url: z.string().max(1000).optional(),
  error_message: z.string().max(2000).optional(),
});

function handleApiError(res: Response, err: unknown, fallbackMessage: string) {
  if (err instanceof LocalDbError) {
    return res.status(err.statusCode).json({ error: err.message });
  }
  if (err instanceof AppsScriptBridgeError) {
    return res.status(err.statusCode).json({ error: err.message });
  }
  const message = err instanceof Error ? err.message : fallbackMessage;
  return res.status(500).json({ error: message });
}

function resolveSheetWebAppUrl(db: LocalStudioDb, req?: Request): string {
  const fromBody = typeof req?.body?.webAppUrl === 'string' ? req.body.webAppUrl.trim() : '';
  const fromHeader =
    typeof req?.headers?.['x-sheets-webapp-url'] === 'string'
      ? req.headers['x-sheets-webapp-url'].trim()
      : '';
  const fromQuery = typeof req?.query?.webAppUrl === 'string' ? req.query.webAppUrl.trim() : '';
  const explicit = fromBody || fromHeader || fromQuery;
  if (explicit) return explicit;

  const saved = db.getSettings().sheetsWebAppUrl;
  if (saved) return saved;

  return normalizeAppsScriptWebAppUrl(process.env.SHEETS_WEBAPP_URL || '');
}

export function createApp(options?: { db?: LocalStudioDb; fetchImpl?: FetchLike }) {
  const db = options?.db ?? getLocalStudioDb();
  const fetchImpl = options?.fetchImpl ?? fetch;
  const app = express();
  app.disable('x-powered-by');
  app.set('trust proxy', 1);

  app.use((_req, res, next) => {
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
    next();
  });

  app.use(express.json({ limit: '4mb' }));

  const apiLimiter = createRateLimiter({ windowMs: 60_000, maxRequests: 240 });
  const aiLimiter = createRateLimiter({ windowMs: 60_000, maxRequests: 30 });
  app.use('/api', apiLimiter);

  // ---- Health & Local DB Info ----
  app.get('/api/health', (_req, res) => {
    const settings = db.getSettings();
    res.json({
      status: 'ok',
      service: 'AI Motion Content Factory',
      mode: 'LOCAL_SQLITE_PLUS_GOOGLE_SHEETS',
      dbPath: db.getDbInfo().dbPath,
      sheetsConnected: Boolean(settings.sheetsWebAppUrl),
      timestamp: new Date().toISOString(),
    });
  });

  app.get('/api/db/info', (_req, res) => {
    try {
      return res.json({ info: db.getDbInfo() });
    } catch (err) {
      return handleApiError(res, err, 'Failed to read local SQLite database info.');
    }
  });

  // ---- Studio Settings (Persisted in Local SQLite) ----
  app.get('/api/settings', (_req, res) => {
    try {
      return res.json({ settings: db.getSettings() });
    } catch (err) {
      return handleApiError(res, err, 'Failed to load studio settings.');
    }
  });

  app.put('/api/settings', (req, res) => {
    if (!req.body || typeof req.body !== 'object') {
      return res.status(400).json({ error: 'Settings payload is required.' });
    }
    try {
      const settings = db.updateSettings(req.body);
      return res.json({ settings });
    } catch (err) {
      return handleApiError(res, err, 'Failed to update studio settings.');
    }
  });

  // ---- Optional Google Sheets Apps Script Sync (Zero Cloud Project) ----
  app.post('/api/sheets/connect', async (req, res) => {
    const webAppUrl = resolveSheetWebAppUrl(db, req);
    if (!webAppUrl) {
      return res.status(400).json({
        error: 'Paste your Google Apps Script Web App URL (https://script.google.com/macros/s/.../exec).',
      });
    }

    try {
      const connection = await pingAppsScript(webAppUrl, fetchImpl);
      const settings = db.updateSettings({
        sheetsWebAppUrl: connection.webAppUrl,
        spreadsheetTitle: connection.spreadsheetTitle,
        spreadsheetUrl: connection.spreadsheetUrl,
      });
      return res.json({ connection, settings });
    } catch (err) {
      return handleApiError(res, err, 'Failed to verify Google Sheets Web App connection.');
    }
  });

  app.post('/api/sheets/disconnect', (_req, res) => {
    try {
      const settings = db.updateSettings({
        sheetsWebAppUrl: '',
        spreadsheetTitle: '',
        spreadsheetUrl: '',
      });
      return res.json({ ok: true, settings });
    } catch (err) {
      return handleApiError(res, err, 'Failed to disconnect spreadsheet.');
    }
  });

  app.post('/api/sheets/sync', async (req, res) => {
    const webAppUrl = resolveSheetWebAppUrl(db, req);
    if (!webAppUrl) {
      return res.status(400).json({
        error: 'Connect a Google Spreadsheet Apps Script Web App URL first.',
      });
    }

    try {
      const sheetRes = await listSheetQueueRows(webAppUrl, fetchImpl);
      const sheetIds = new Set(sheetRes.rows.map((r) => r.content_id.toLowerCase()));

      // 1. Pull spreadsheet rows & worker status updates into local SQLite
      const merge = db.syncFromSheetRows(sheetRes.rows);

      // 2. Push any local SQLite PENDING rows missing from the spreadsheet
      const localRows = db.listQueueRows();
      const settingsNow = db.getSettings();
      let pushedToSheet = 0;

      for (const row of localRows) {
        if (row.status === 'PENDING' && !sheetIds.has(row.content_id.toLowerCase())) {
          const asScript = queueRowToScriptRecord(row, {
            defaultCategory: settingsNow.defaultCategory,
            defaultMotionStyle: settingsNow.defaultMotionStyle,
            defaultAudience: settingsNow.defaultAudience,
            defaultTone: settingsNow.defaultTone,
          });
          try {
            await appendSheetQueueRow(webAppUrl, asScript, fetchImpl);
            pushedToSheet += 1;
          } catch {
            // Skip duplicate or individual row errors while keeping local DB intact
          }
        }
      }

      const updatedSettings = db.updateSettings({
        sheetsWebAppUrl: webAppUrl,
        spreadsheetTitle: sheetRes.spreadsheetTitle,
        spreadsheetUrl: sheetRes.spreadsheetUrl,
      });

      const syncedAt = new Date().toISOString();
      return res.json({
        summary: {
          importedFromSheet: merge.imported,
          updatedFromSheet: merge.updated,
          pushedToSheet,
          spreadsheetTitle: sheetRes.spreadsheetTitle,
          spreadsheetUrl: sheetRes.spreadsheetUrl,
          syncedAt,
        },
        rows: db.listQueueRows(),
        scripts: db.listScripts(),
        info: db.getDbInfo(),
        settings: updatedSettings,
      });
    } catch (err) {
      return handleApiError(res, err, 'Failed to synchronize with Google Sheets.');
    }
  });

  // ---- Saved Scripts & Drafts (Persisted in Local SQLite) ----
  app.get('/api/scripts', (_req, res) => {
    try {
      return res.json({
        scripts: db.listScripts(),
        fetchedAt: new Date().toISOString(),
      });
    } catch (err) {
      return handleApiError(res, err, 'Failed to load scripts from local SQLite database.');
    }
  });

  app.post('/api/scripts', (req, res) => {
    const script = req.body?.script;
    if (!script || typeof script !== 'object') {
      return res.status(400).json({ error: 'Script payload is required.' });
    }
    if (script.content_id && !isSafeContentId(String(script.content_id))) {
      return res.status(400).json({ error: 'Invalid content_id format.' });
    }
    try {
      const saved = db.saveScript(script);
      return res.status(201).json({ script: saved, info: db.getDbInfo() });
    } catch (err) {
      return handleApiError(res, err, 'Failed to save script to local SQLite database.');
    }
  });

  app.delete('/api/scripts/:contentId', (req, res) => {
    const contentId = String(req.params.contentId || '').trim();
    if (!isSafeContentId(contentId)) {
      return res.status(400).json({ error: 'Invalid content_id.' });
    }
    try {
      const deleted = db.deleteScript(contentId);
      if (!deleted) {
        return res.status(404).json({ error: `Saved script "${contentId}" not found.` });
      }
      return res.json({ ok: true, deletedContentId: contentId, info: db.getDbInfo() });
    } catch (err) {
      return handleApiError(res, err, 'Failed to delete saved script.');
    }
  });

  // ---- Gemini AI Script & Storyboard Generation (Auto-Persisted to Local SQLite) ----
  app.post('/api/ai/generate-script', aiLimiter, async (req, res) => {
    const parsed = generateScriptSchema.safeParse(req.body);
    if (!parsed.success) {
      return res.status(400).json({
        error: 'Validation failed',
        details: parsed.error.issues.map((i) => `${i.path.join('.')}: ${i.message}`).join('; '),
      });
    }

    try {
      const { title, topic, ...rest } = parsed.data;
      const generated = await generateVideoScript({
        ...rest,
        title: (title || topic || '').trim(),
      });
      const saved = db.saveScript({ ...generated, source: 'db' });
      return res.json({ script: saved, info: db.getDbInfo() });
    } catch (err: any) {
      return res.status(502).json({ error: err?.message || 'Gemini script generation failed.' });
    }
  });

  app.post('/api/ai/regenerate-scene', aiLimiter, async (req, res) => {
    const { topic, language, motionStyle, scene, instruction } = req.body || {};
    if (!topic || !scene || typeof scene.scene_id !== 'number') {
      return res.status(400).json({ error: 'Topic and target scene are required.' });
    }
    try {
      const regenerated = await regenerateStoryboardScene({
        topic: String(topic),
        language: String(language || 'Indonesian'),
        motionStyle: (motionStyle || 'Mixed Motion Graphics') as MotionStyle,
        scene,
        instruction: instruction ? String(instruction) : undefined,
      });
      return res.json({ scene: regenerated });
    } catch (err: any) {
      return res.status(502).json({ error: err?.message || 'Failed to regenerate scene.' });
    }
  });

  // ---- Production Queue (Local SQLite Primary + Optional Auto-Mirror to Google Sheets) ----
  app.get('/api/queue', (_req, res) => {
    try {
      const rows = db.listQueueRows();
      return res.json({
        rows,
        info: db.getDbInfo(),
        fetchedAt: new Date().toISOString(),
      });
    } catch (err) {
      return handleApiError(res, err, 'Failed to read production queue from local SQLite database.');
    }
  });

  app.post('/api/queue', async (req, res) => {
    const script = req.body?.script;
    if (!script || typeof script !== 'object') {
      return res.status(400).json({ error: 'Script payload is required.' });
    }

    const validation = validateScriptForQueue(script);
    if (!validation.valid) {
      return res.status(400).json({
        error: 'Script validation failed before saving to production queue.',
        details: validation.errors.join(' '),
      });
    }

    try {
      // 1. Always save locally in SQLite first (guaranteed persistence)
      const result = db.appendQueueRow(script);

      // 2. Also mirror to Google Sheets CONTENT_QUEUE if configured
      let sheetSynced = false;
      let sheetWarning: string | undefined;
      const sheetUrl = resolveSheetWebAppUrl(db, req);
      if (sheetUrl) {
        try {
          await appendSheetQueueRow(sheetUrl, script, fetchImpl);
          sheetSynced = true;
        } catch (sheetErr: any) {
          sheetWarning =
            sheetErr?.message ||
            'Saved locally in SQLite, but Google Sheets mirror failed. Use Sync Spreadsheet later.';
        }
      }

      return res.status(201).json({
        ok: true,
        row: result.row,
        syncedAt: result.syncedAt,
        sheetSynced,
        sheetWarning,
        info: db.getDbInfo(),
      });
    } catch (err) {
      return handleApiError(res, err, 'Failed to save script to local production queue.');
    }
  });

  app.put('/api/queue/:contentId', async (req, res) => {
    const contentId = String(req.params.contentId || '').trim();
    if (!isSafeContentId(contentId)) {
      return res.status(400).json({ error: 'Invalid content_id.' });
    }
    const script = req.body?.script;
    if (!script || typeof script !== 'object') {
      return res.status(400).json({ error: 'Updated script payload is required.' });
    }

    try {
      const updated = db.updatePendingRow(contentId, script);

      let sheetSynced = false;
      let sheetWarning: string | undefined;
      const sheetUrl = resolveSheetWebAppUrl(db, req);
      if (sheetUrl) {
        try {
          await updateSheetPendingRow(sheetUrl, contentId, script, fetchImpl);
          sheetSynced = true;
        } catch (sheetErr: any) {
          sheetWarning =
            sheetErr?.message ||
            'Updated in local SQLite, but Google Sheets mirror failed. Use Sync Spreadsheet later.';
        }
      }

      return res.json({
        ok: true,
        row: updated,
        sheetSynced,
        sheetWarning,
        info: db.getDbInfo(),
      });
    } catch (err) {
      return handleApiError(res, err, 'Failed to update PENDING row in local production queue.');
    }
  });

  app.delete('/api/queue/:contentId', async (req, res) => {
    const contentId = String(req.params.contentId || '').trim();
    if (!isSafeContentId(contentId)) {
      return res.status(400).json({ error: 'Invalid content_id.' });
    }

    try {
      const deleted = db.deleteEligibleRow(contentId);

      let sheetSynced = false;
      let sheetWarning: string | undefined;
      const sheetUrl = resolveSheetWebAppUrl(db, req);
      if (sheetUrl) {
        try {
          await deleteSheetEligibleRow(sheetUrl, contentId, fetchImpl);
          sheetSynced = true;
        } catch (sheetErr: any) {
          sheetWarning =
            sheetErr?.message ||
            'Deleted from local SQLite, but Google Sheets mirror could not remove the row.';
        }
      }

      return res.json({
        ok: true,
        ...deleted,
        sheetSynced,
        sheetWarning,
        info: db.getDbInfo(),
      });
    } catch (err) {
      return handleApiError(res, err, 'Failed to delete row from local production queue.');
    }
  });

  // ---- Direct Exports (JSON & 18-Column CSV) ----
  app.get('/api/queue/export.json', (_req, res) => {
    try {
      const rows = db.listQueueRows();
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.setHeader('Content-Disposition', 'attachment; filename="content_queue.json"');
      return res.send(JSON.stringify(rows, null, 2));
    } catch (err) {
      return handleApiError(res, err, 'Failed to export production queue JSON.');
    }
  });

  app.get('/api/queue/export.csv', (_req, res) => {
    try {
      const rows = db.listQueueRows();
      const csv = queueRowsToCsv(rows);
      res.setHeader('Content-Type', 'text/csv; charset=utf-8');
      res.setHeader('Content-Disposition', 'attachment; filename="content_queue.csv"');
      return res.send(csv);
    } catch (err) {
      return handleApiError(res, err, 'Failed to export production queue CSV.');
    }
  });

  // ---- Local Linux Renderer Worker API ----
  app.get('/api/worker/next', (_req, res) => {
    try {
      const job = db.getNextPendingJob();
      return res.json({ job });
    } catch (err) {
      return handleApiError(res, err, 'Failed to fetch next pending job.');
    }
  });

  app.post('/api/worker/claim/:contentId', (req, res) => {
    const contentId = String(req.params.contentId || '').trim();
    if (!isSafeContentId(contentId)) {
      return res.status(400).json({ error: 'Invalid content_id.' });
    }
    try {
      const job = db.claimPendingJob(contentId);
      return res.json({ ok: true, job });
    } catch (err) {
      return handleApiError(res, err, 'Failed to claim pending job.');
    }
  });

  app.patch('/api/worker/status/:contentId', (req, res) => {
    const contentId = String(req.params.contentId || '').trim();
    if (!isSafeContentId(contentId)) {
      return res.status(400).json({ error: 'Invalid content_id.' });
    }
    const parsed = workerStatusSchema.safeParse(req.body);
    if (!parsed.success) {
      return res.status(400).json({
        error: 'Invalid worker status payload.',
        details: parsed.error.issues.map((i) => `${i.path.join('.')}: ${i.message}`).join('; '),
      });
    }
    try {
      const job = db.updateWorkerJobStatus(contentId, {
        status: parsed.data.status,
        video_path: parsed.data.video_path,
        youtube_url: parsed.data.youtube_url,
        error_message: parsed.data.error_message,
      });
      return res.json({ ok: true, job });
    } catch (err) {
      return handleApiError(res, err, 'Failed to update worker job status.');
    }
  });

  return app;
}

async function startServer() {
  const db = getLocalStudioDb();
  const app = createApp({ db });
  const httpServer = http.createServer(app);
  const isProd = process.env.NODE_ENV === 'production';

  if (isProd) {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*splat', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  } else {
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        allowedHosts: true,
        hmr: false,
        ws: {
          server: httpServer,
        },
      },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  }

  httpServer.listen(PORT, '0.0.0.0', () => {
    const info = db.getDbInfo();
    console.log(
      `AI Motion Content Factory listening on http://0.0.0.0:${PORT} (SQLite DB: ${info.dbPath})`
    );
  });
}

const isDirectExecution =
  process.argv[1] &&
  (process.argv[1].endsWith('server.ts') || process.argv[1].endsWith('server.js'));

if (isDirectExecution) {
  startServer().catch((err) => {
    console.error('Failed to start server:', err);
    process.exit(1);
  });
}

/**
 * routes.mjs — 设置面板 / 立即抓取 / 简历上传 的 HTTP 路由。
 * prefix: /api/plugins/dsh-jobhunt
 *
 * 契约：
 *   GET  /state            -> { ok, config, status, profile }
 *   POST /config           -> 保存设置（白名单字段）
 *   POST /run              -> 立即抓取一次，返回 { ok, result }
 *   POST /profile          -> 保存简历/专业画像（graduate/undergrad/exclude）
 *   POST /upload-resume    -> 上传简历并解析为画像草案（base64 或纯文本）
 *   GET  /outputs          -> 列出已生成 Excel
 *   GET  /download?name=   -> 下载指定 Excel
 *   GET  /ui/panel.css     -> 面板样式
 */
import { readFileSync, existsSync, readdirSync, statSync } from 'node:fs';
import { join } from 'node:path';

function readBody(req) {
  return new Promise((resolveBody, reject) => {
    const chunks = [];
    req.on('data', (c) => chunks.push(c));
    req.on('end', () => resolveBody(Buffer.concat(chunks).toString('utf8')));
    req.on('error', reject);
  });
}

function makeGuard(connection, logger) {
  return function reject(req) {
    if (!connection || typeof connection.requestRejection !== 'function') return 0;
    try {
      return connection.requestRejection(req) || 0;
    } catch (e) {
      logger(`访问检查异常：${String(e?.message ?? e)}`);
      return 403;
    }
  };
}

export function createRoutes({ getConfig, saveConfig, saveProfile, core, log, uiDir, connection }) {
  const logger = log ?? (() => {});
  const reject = makeGuard(connection, logger);
  return async function handler(req, res) {
    const send = (code, obj) => {
      res.writeHead(code, { 'content-type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify(obj));
    };
    try {
      const denied = reject(req);
      if (denied) {
        res.writeHead(denied, { 'content-type': 'text/plain; charset=utf-8' });
        res.end('forbidden');
        return;
      }
      const url = new URL(req.url ?? '/', 'http://localhost');
      const path = url.pathname.replace('/api/plugins/dsh-jobhunt', '') || '/';
      const method = req.method ?? 'GET';

      if (method === 'GET' && path === '/ui/panel.css') {
        const p = join(uiDir, 'panel.css');
        const css = existsSync(p) ? readFileSync(p, 'utf8') : '';
        res.writeHead(200, { 'content-type': 'text/css; charset=utf-8', 'cache-control': 'no-cache' });
        res.end(css);
        return;
      }

      if (method === 'GET' && path === '/state') {
        const cfg = getConfig();
        return send(200, { ok: true, config: cfg, status: core.status(), profile: cfg.profile || {} });
      }

      if (method === 'POST' && path === '/config') {
        const body = JSON.parse((await readBody(req)) || '{}');
        const allowed = ['scheduleEnabled', 'scheduleTime', 'maxAnnouncements', 'expandMajors', 'cities', 'degrees', 'dateFrom', 'dateTo', 'outputDir', 'enabled'];
        const patch = {};
        for (const k of allowed) if (body[k] !== undefined) patch[k] = body[k];
        const next = saveConfig(patch);
        return send(200, { ok: true, config: next });
      }

      if (method === 'POST' && path === '/profile') {
        const body = JSON.parse((await readBody(req)) || '{}');
        const next = saveProfile(body);
        return send(200, { ok: true, config: next });
      }

      if (method === 'POST' && path === '/upload-resume') {
        const body = JSON.parse((await readBody(req)) || '{}');
        const draft = await core.parseResume({ text: body.text, base64: body.base64, filename: body.filename });
        return send(200, { ok: true, draft });
      }

      if (method === 'POST' && path === '/run') {
        const result = await core.runOnce();
        return send(200, { ok: true, result });
      }

      if (method === 'GET' && path === '/outputs') {
        return send(200, { ok: true, outputs: core.listOutputs() });
      }

      if (method === 'GET' && path === '/download') {
        const name = url.searchParams.get('name') || '';
        const file = core.resolveOutput(name);
        if (!file) return send(404, { ok: false, error: 'not found' });
        const data = readFileSync(file);
        res.writeHead(200, {
          'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          'content-disposition': `attachment; filename="${encodeURIComponent(name)}"`,
        });
        res.end(data);
        return;
      }

      return send(404, { ok: false, error: 'not found' });
    } catch (error) {
      logger(`路由异常：${String(error instanceof Error ? error.message : error)}`);
      return send(200, { ok: false, error: String(error instanceof Error ? error.message : error) });
    }
  };
}

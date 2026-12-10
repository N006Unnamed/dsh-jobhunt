/**
 * dsh-jobhunt — 考公考编岗位采集插件（DSH 插件）。
 *
 * 做什么：从各省人事考试 / 人社厅公告里抓岗位表（xlsx/docx），按用户的
 * 双身份报岗画像（研究生=人工智能硕士 / 本科=计算机科学与技术）过滤，
 * 输出分地区 Excel；支持设置面板里手动抓取、设置每日抓取时间、上传简历。
 *
 * 对外三样东西（照 dsh-toutiao 契约）：
 *   1) 模型工具：jobhunt_run / jobhunt_status / jobhunt_list
 *   2) 跨插件服务：ctx.provide('jobhunt', {...})
 *   3) 设置面板：client.js 注册到 settings.section
 *
 * 真正的抓取/解析/匹配在 Python（src/core.py），Node 侧只调度。
 */
import { readFileSync, writeFileSync, existsSync, renameSync, mkdirSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { homedir } from 'node:os';

import { loadHostDeps } from './hostdeps.mjs';
import { createCore } from '../src/core.mjs';
import { createRoutes } from './routes.mjs';
import { jobhuntConfigSchema } from './config-schema.mjs';

const PLUGIN_ID = 'dsh-jobhunt';
const PLUGIN_DIR = join(dirname(fileURLToPath(import.meta.url)), '..');

const hostDeps = await loadHostDeps();
const z = hostDeps.z;
const defineTool = hostDeps.defineTool;

export const name = PLUGIN_ID;
export const inject = ['webServer', 'tools', 'connection'];
export const optional = [];
export const Config = z === null ? undefined : jobhuntConfigSchema(z);

function deepMerge(base, over) {
  const isObj = (v) => v !== null && typeof v === 'object' && !Array.isArray(v);
  if (!isObj(base)) return isObj(over) ? { ...over } : over === undefined ? base : over;
  const out = { ...base };
  if (!isObj(over)) return out;
  for (const [k, v] of Object.entries(over)) {
    if (v === undefined) continue;
    out[k] = isObj(v) && isObj(out[k]) ? deepMerge(out[k], v) : v;
  }
  return out;
}

function configPath() {
  const home = process.env.DSH_HOME || join(homedir(), '.dsh');
  return join(home, PLUGIN_ID, 'config.json');
}

function readConfigFile(path = configPath()) {
  if (!existsSync(path)) return { ok: true, value: {} };
  let text;
  try {
    text = readFileSync(path, 'utf8');
  } catch (error) {
    return { ok: false, error: String(error) };
  }
  text = text.replace(/^\uFEFF/, '');
  if (text.trim() === '') return { ok: true, value: {} };
  try {
    const value = JSON.parse(text);
    if (value === null || typeof value !== 'object' || Array.isArray(value)) return { ok: false, error: '最外层不是 {}' };
    return { ok: true, value };
  } catch (error) {
    return { ok: false, error: String(error) };
  }
}

function saveConfigFile(patch, path = configPath()) {
  const cur = readConfigFile(path);
  if (!cur.ok) throw new Error(`${PLUGIN_ID} 配置格式不对，没保存（${cur.error}）。先修好再设置`);
  const next = deepMerge(cur.value, patch);
  mkdirSync(dirname(path), { recursive: true });
  const tmp = `${path}.tmp`;
  writeFileSync(tmp, JSON.stringify(next, null, 2), 'utf8');
  renameSync(tmp, path);
  return next;
}

function objectSchema(props) {
  const properties = {};
  const required = [];
  for (const [k, v] of Object.entries(props)) {
    const { required: req, ...rest } = v;
    properties[k] = rest;
    if (req === true) required.push(k);
  }
  return { type: 'object', properties, required, additionalProperties: false };
}

export async function apply(ctx, hostConfig) {
  const log = (msg) => {
    try {
      ctx.logger?.('info')?.('[dsh-jobhunt]', String(msg));
    } catch {
      /* ignore */
    }
  };
  for (const n of hostDeps.notes) log(n);

  const fileCfg = readConfigFile();
  let current = deepMerge(hostConfig ?? {}, fileCfg.ok ? fileCfg.value : {});

  const getConfig = () => current;
  const saveConfig = (patch) => {
    current = deepMerge(current, patch);
    try {
      saveConfigFile(patch);
    } catch (e) {
      log(`保存配置失败：${e?.message ?? e}`);
      throw e;
    }
    reschedule();
    return current;
  };
  const saveProfile = (profile) => saveConfig({ profile });

  const core = createCore({ getConfig, log });

  // —— 每日定时抓取（按 scheduleTime HH:MM）——
  let timer = null;
  let lastFiredDay = '';
  function stopTimer() {
    if (timer) {
      clearInterval(timer);
      timer = null;
    }
  }
  function reschedule() {
    stopTimer();
    if (current.scheduleEnabled === false) {
      log('定时抓取：关闭');
      return;
    }
    // 每分钟检查一次是否到点（HH:MM），当天只触发一次
    timer = setInterval(async () => {
      const now = new Date();
      const hhmm = `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
      const day = now.toISOString().slice(0, 10);
      const target = String(current.scheduleTime || '08:00').trim();
      if (hhmm === target && lastFiredDay !== day) {
        lastFiredDay = day;
        try {
          const res = await core.runOnce();
          log(`定时抓取完成：${JSON.stringify(res.counts || {})}`);
          if (typeof current.onFetched === 'function') current.onFetched(res);
        } catch (e) {
          log(`定时抓取失败：${e?.message ?? e}`);
        }
      }
    }, 60_000);
    if (timer.unref) timer.unref();
    log(`定时抓取已启用：每天 ${current.scheduleTime || '08:00'}`);
  }
  ctx.effect(() => {
    reschedule();
    return () => stopTimer();
  }, 'dsh-jobhunt: schedule');

  // —— HTTP 路由（设置面板 / 立即抓取）——
  ctx.effect(
    () =>
      ctx.webServer.register({
        kind: 'prefix',
        path: `/api/plugins/${PLUGIN_ID}`,
        handler: createRoutes({
          getConfig,
          saveConfig,
          saveProfile,
          core,
          log,
          uiDir: join(PLUGIN_DIR, 'lib'),
          connection: ctx.connection,
        }),
      }),
    'dsh-jobhunt: api',
  );

  // —— 跨插件服务 ——
  ctx.provide('jobhunt', {
    run: () => core.runOnce(),
    status: () => core.status(),
    outputs: () => core.listOutputs(),
    profile: () => current.profile || {},
  });

  // —— 模型工具 ——
  const textOutput = {
    schema: { type: 'string' },
    render: (_args, value) => [{ type: 'text', text: String(value) }],
  };

  ctx.effect(
    () =>
      ctx.tools.register(
        defineTool({
          name: 'jobhunt_run',
          description: '立即抓取一次考公考编岗位公告，按双身份画像过滤并输出 Excel。返回可报岗位数与文件路径。',
          parameters: objectSchema({}),
          output: textOutput,
          async execute() {
            const res = await core.runOnce();
            const c = res.counts || {};
            return `抓取完成：研究生 ${c.graduate ?? '-'} / 本科 ${c.undergrad ?? '-'}（原始 ${c.raw ?? '-'}，排除 ${c.excluded ?? '-'}）。\nExcel：${res.outputPath ?? '-'}`;
          },
        }),
        'dsh-jobhunt: jobhunt_run',
      ),
  );

  ctx.effect(
    () =>
      ctx.tools.register(
        defineTool({
          name: 'jobhunt_status',
          description: '查看考公岗位抓取插件的状态：上次运行结果、已生成的 Excel 列表。',
          parameters: objectSchema({}),
          output: textOutput,
          async execute() {
            const s = core.status();
            const outs = (s.outputs || []).map((o) => `- ${o.name} (${(o.size / 1024).toFixed(0)} KB)`).join('\n') || '（暂无）';
            return `Python: ${s.python}\n上次运行: ${s.lastRun ? new Date(s.lastRun.at).toLocaleString() : '未运行'}\n已生成 Excel:\n${outs}`;
          },
        }),
        'dsh-jobhunt: jobhunt_status',
      ),
  );

  ctx.effect(
    () =>
      ctx.tools.register(
        defineTool({
          name: 'jobhunt_list',
          description: '列出已生成的考公岗位 Excel 文件。',
          parameters: objectSchema({}),
          output: textOutput,
          async execute() {
            const outs = core.listOutputs();
            if (!outs.length) return '还没有生成过 Excel。';
            return outs.map((o) => `${o.name} — ${(o.size / 1024).toFixed(0)} KB — ${new Date(o.mtime).toLocaleString()}`).join('\n');
          },
        }),
        'dsh-jobhunt: jobhunt_list',
      ),
  );

  log('就绪');
}

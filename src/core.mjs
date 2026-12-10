/**
 * src/core.mjs — Node 侧核心：把真正的抓取/解析/匹配交给 Python (src/core.py)。
 *
 * 为什么不纯 Node：岗位表是 xlsx/docx，解析需要 openpyxl/python-docx，
 * 且本机已验证 Python urllib 能连 gov 站（PowerShell TLS 不行）。Node 侧只做
 * 调度、写 config、调进程、读结果。
 */
import { spawn } from 'node:child_process';
import { existsSync, mkdirSync, readdirSync, statSync, writeFileSync, readFileSync } from 'node:fs';
import { join, dirname, basename } from 'node:path';
import { fileURLToPath } from 'node:url';
import { homedir } from 'node:os';

const HERE = dirname(fileURLToPath(import.meta.url));
const PLUGIN_DIR = join(HERE, '..');
const CORE_PY = join(PLUGIN_DIR, 'src', 'core.py');
const RESUME_PY = join(PLUGIN_DIR, 'src', 'resume.py');

// 本机 Python 解释器：优先环境变量，其次已知运行时路径，最后 PATH 上的 python
const PY_CANDIDATES = [
  process.env.DSH_JOBHUNT_PYTHON,
  'C:\\Users\\lenovo\\.dsh\\dsh-runtimes\\dsh-primary-runtime\\dependencies\\python\\python.exe',
].filter(Boolean);

function pickPython() {
  for (const p of PY_CANDIDATES) if (p && existsSync(p)) return p;
  return process.platform === 'win32' ? 'python' : 'python3';
}

// 读插件自带的完整信息源清单（data/sources.json）。
// 配置里的 sources 若为空/缺失，就用这份默认全量源，避免“只抓一两个源”。
function loadDefaultSources() {
  try {
    const f = join(PLUGIN_DIR, 'data', 'sources.json');
    if (!existsSync(f)) return [];
    const raw = JSON.parse(readFileSync(f, 'utf8'));
    const list = Array.isArray(raw) ? raw : (raw.sources || []);
    return list.filter((s) => s && s.enabled !== false);
  } catch {
    return [];
  }
}

function dataDir(getConfig) {
  const cfg = getConfig();
  if (cfg.outputDir && String(cfg.outputDir).trim()) return String(cfg.outputDir).trim();
  return join(PLUGIN_DIR, 'data', 'output');
}

function runPy(script, args, { env = {}, timeoutMs = 15 * 60_000 } = {}) {
  return new Promise((resolve, reject) => {
    const py = pickPython();
    const child = spawn(py, [script, ...args], {
      env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUTF8: '1', ...env },
      windowsHide: true,
    });
    let out = '';
    let err = '';
    const timer = setTimeout(() => {
      try { child.kill(); } catch {}
      reject(new Error(`python 超时 ${timeoutMs}ms`));
    }, timeoutMs);
    child.stdout.on('data', (d) => { out += d.toString(); });
    child.stderr.on('data', (d) => { err += d.toString(); });
    child.on('error', (e) => { clearTimeout(timer); reject(e); });
    child.on('close', (code) => {
      clearTimeout(timer);
      if (code !== 0) return reject(new Error(`python exit ${code}\n${err.slice(-2000)}`));
      resolve({ stdout: out, stderr: err });
    });
  });
}

export function createCore({ getConfig, log, dataDirResolver }) {
  let lastRun = null;
  const outDir = () => (dataDirResolver ? dataDirResolver() : dataDir(getConfig));

  async function runOnce() {
    const cfg = getConfig();
    const dir = outDir();
    mkdirSync(dir, { recursive: true });
    // 信息源：配置里的 sources 优先；若为空（或误配成残缺的少数源），
    // 回退到插件自带的完整源清单 data/sources.json（默认全量 24 个启用源）。
    let useSources = Array.isArray(cfg.sources) ? cfg.sources.filter(Boolean) : [];
    if (useSources.length === 0) useSources = loadDefaultSources();
    // 把当前 config 写到一个临时文件给 python 读（避免太长命令行参数）
    const cfgFile = join(PLUGIN_DIR, 'data', '.run-config.json');
    mkdirSync(dirname(cfgFile), { recursive: true });
    const pyCfg = {
      profile: cfg.profile || {},
      sources: useSources,
      maxAnnouncements: cfg.maxAnnouncements,
      expandMajors: cfg.expandMajors === true,
      cities: Array.isArray(cfg.cities) ? cfg.cities : [],
      degrees: Array.isArray(cfg.degrees) ? cfg.degrees : [],
      dateFrom: typeof cfg.dateFrom === 'string' ? cfg.dateFrom : '',
      dateTo: typeof cfg.dateTo === 'string' ? cfg.dateTo : '',
      outputDir: dir,
    };
    writeFileSync(cfgFile, JSON.stringify(pyCfg), 'utf8');
    log(`运行抓取：${(pyCfg.sources || []).length} 个来源`);
    const { stdout } = await runPy(CORE_PY, [cfgFile]);
    // core.py 最后打印一段 JSON 结果
    const jsonStart = stdout.lastIndexOf('{\n  "ok"');
    let result;
    try {
      result = JSON.parse(stdout.slice(jsonStart >= 0 ? jsonStart : 0));
    } catch {
      result = { ok: false, raw: stdout.slice(-1500) };
    }
    lastRun = { at: Date.now(), result };
    log(`抓取完成：${JSON.stringify(result.counts || {})}`);
    return result;
  }

  async function parseResume({ text, base64, filename }) {
    const dir = join(PLUGIN_DIR, 'data');
    mkdirSync(dir, { recursive: true });
    let inFile = join(dir, '.resume.json');
    const payload = { text: text || '', base64: base64 || '', filename: filename || '' };
    writeFileSync(inFile, JSON.stringify(payload), 'utf8');
    const { stdout } = await runPy(RESUME_PY, [inFile], { timeoutMs: 60_000 });
    try {
      return JSON.parse(stdout.slice(stdout.indexOf('{')));
    } catch {
      return { ok: false, raw: stdout.slice(-1000) };
    }
  }

  function listOutputs() {
    const dir = outDir();
    if (!existsSync(dir)) return [];
    return readdirSync(dir)
      .filter((f) => f.toLowerCase().endsWith('.xlsx'))
      .map((f) => {
        const st = statSync(join(dir, f));
        return { name: f, size: st.size, mtime: st.mtimeMs };
      })
      .sort((a, b) => b.mtime - a.mtime);
  }

  function resolveOutput(name) {
    if (!name || name.includes('/') || name.includes('\\') || name.includes('..')) return null;
    const f = join(outDir(), basename(name));
    return existsSync(f) ? f : null;
  }

  function status() {
    return {
      running: false,
      lastRun,
      outputs: listOutputs().slice(0, 20),
      python: pickPython(),
    };
  }

  return { runOnce, parseResume, listOutputs, resolveOutput, status };
}

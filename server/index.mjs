import fs from 'node:fs';
// Never let third-party libraries (e.g. pdfjs-dist) pollute MCP JSON-RPC stdout
console.log = (...args) => console.error(...args);
console.warn = (...args) => console.error(...args);
console.info = (...args) => console.error(...args);
import fsp from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import crypto from 'node:crypto';
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';
import { fileURLToPath } from 'node:url';
import { DatabaseSync } from 'node:sqlite';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import * as pdfjsWorker from 'pdfjs-dist/legacy/build/pdf.worker.mjs';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  registerAppTool,
  registerAppResource,
  RESOURCE_MIME_TYPE,
} from '@modelcontextprotocol/ext-apps/server';
import { z } from 'zod';
import { getEditionInfo, registerProExtensions } from './pro-bridge.mjs';

// Enable in-process worker for bundled zero-dependency server.mjs
globalThis.pdfjsWorker = pdfjsWorker;

const execFileAsync = promisify(execFile);
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, '..');

function getDataDir() {
  for (const arg of process.argv.slice(2)) {
    if (arg.startsWith('--data-dir=')) {
      const val = arg.slice('--data-dir='.length).trim();
      if (val && !val.includes('${PLUGIN_DATA}')) return val;
    }
  }
  return path.join(os.homedir(), '.citepane', 'data');
}

function getAppDataDir() {
  if (process.env.ANTIGRAVITY_APP_DATA_DIR) {
    return path.resolve(process.env.ANTIGRAVITY_APP_DATA_DIR);
  }
  return path.join(os.homedir(), '.gemini', 'antigravity');
}

const DATA_DIR = getDataDir();
const APP_DATA_DIR = getAppDataDir();
const BRAIN_ROOT = path.join(APP_DATA_DIR, 'brain');
const ANNOTATIONS_DIR = path.join(APP_DATA_DIR, 'annotations');
const SUMMARIES_DB_PATH = path.join(APP_DATA_DIR, 'conversation_summaries.db');
const RECENT_PATH = path.join(DATA_DIR, 'recent.json');
const OPEN_TABS_PATH = path.join(DATA_DIR, 'open-tabs.json');
const PINNED_DIRS_PATH = path.join(DATA_DIR, 'pinned-dirs.json');
const CACHE_DIR = path.join(DATA_DIR, 'cache');
const APP_URI = 'ui://citepane/app.html';
const MAX_FILE_BYTES = 35 * 1024 * 1024; // 35 MiB (supports figure-heavy academic PDFs)
const PDFJS_CMAPS_DIR = path.join(PLUGIN_ROOT, 'assets', 'pdfjs', 'cmaps');
const PDFJS_FONTS_DIR = path.join(PLUGIN_ROOT, 'assets', 'pdfjs', 'standard_fonts');
const SAMPLE_PDF_PATH = path.join(PLUGIN_ROOT, 'assets', 'samples', 'CitePane-QuickStart.pdf');
const SAFE_ASSET_NAME_RE = /^[A-Za-z0-9._-]+$/;

const DOC_EXTS = new Map([
  ['.pdf', 'pdf'],
  ['.md', 'markdown'],
  ['.markdown', 'markdown'],
  ['.mdx', 'markdown'],
  ['.txt', 'markdown'],
  ['.docx', 'word'],
  ['.doc', 'word'],
  ['.xlsx', 'excel'],
  ['.xls', 'excel'],
  ['.xlsm', 'excel'],
  ['.csv', 'excel'],
  ['.tsv', 'excel'],
  ['.ods', 'excel'],
  ['.pptx', 'ppt'],
  ['.ppt', 'ppt'],
]);

const SUPPORTED_EXTENSIONS = Array.from(DOC_EXTS.keys());
const EXT_REGEX_GROUP = '(?:pdf|md|markdown|mdx|txt|docx|doc|xlsx|xls|xlsm|csv|tsv|ods|pptx|ppt)';

const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const WIN_DOC_PATH_RE = new RegExp(
  `(?:file:\\/\\/\\/)?([A-Za-z]:[\\\\/][^"'\`<>\\r\\n|*?\\t]+?\\.${EXT_REGEX_GROUP})(?=$|[\\s"'\`<>()\\[\\]{},;：，。！？])`,
  'gi'
);
const POSIX_DOC_PATH_RE = new RegExp(
  `(?:file:\\/\\/)?(\\/[^"'\`<>\\r\\n|*?\\t]+?\\.${EXT_REGEX_GROUP})(?=$|[\\s"'\`<>()\\[\\]{},;：，。！？])`,
  'gi'
);

function getCategory(ext) {
  return DOC_EXTS.get(ext.toLowerCase()) || null;
}

function isConversationNoisePath(filePath) {
  if (!filePath) return true;
  const norm = path.normalize(filePath).replace(/\\/g, '/').toLowerCase();
  const base = path.basename(norm);
  const ext = path.extname(base);
  // Skip plain .txt logs/notes in automatic discovery (explicit manual open still works)
  if (ext === '.txt') return true;
  // Skip internal Antigravity / agent skills, plugins, MCP schemas, dependency trees, VCS
  if (
    norm.includes('/.gemini/antigravity/builtin/') ||
    norm.includes('/.gemini/antigravity/mcp/') ||
    norm.includes('/.gemini/antigravity/knowledge/') ||
    norm.includes('/.gemini/config/plugins/') ||
    norm.includes('/.gemini/config/skills/') ||
    norm.includes('/.system_generated/') ||
    norm.includes('/node_modules/') ||
    norm.includes('/.git/') ||
    norm.includes('/dist-pkg/')
  ) {
    return true;
  }
  if (norm.includes('/.gemini/') && (base === 'skill.md' || base === 'agents.md' || base === 'claude.md')) {
    return true;
  }
  return false;
}

function isNoiseConversation(c) {
  if (!c) return true;
  const pid = String(c.projectId || '').toLowerCase();
  const ws = String(c.workspaceDir || '').replace(/\\/g, '/').toLowerCase();
  if (pid === 'default-cli-project') return true;
  if (ws.includes('/appdata/local/temp/') || ws.includes('/zusia-job-')) return true;
  return false;
}

async function ensureDataDirs() {
  await fsp.mkdir(CACHE_DIR, { recursive: true });
}

// ---------- Conversation Discovery (Antigravity-aware, graceful no-op on other MCP hosts) ----------

function parseWorkspaceUris(raw) {
  if (!raw || typeof raw !== 'string') return '';
  try {
    const arr = JSON.parse(raw);
    if (!Array.isArray(arr) || !arr.length) return '';
    const uri = String(arr[0] || '');
    if (uri.startsWith('file:///')) {
      let p = decodeURIComponent(uri.slice('file:///'.length));
      if (process.platform === 'win32') {
        p = p.replace(/\//g, '\\');
      } else if (!p.startsWith('/')) {
        p = '/' + p;
      }
      return p;
    }
  } catch {
    // ignore
  }
  return '';
}

function readAnnotationMeta(convId) {
  const annPath = path.join(ANNOTATIONS_DIR, `${convId}.pbtxt`);
  try {
    const raw = fs.readFileSync(annPath, 'utf-8');
    let title = '';
    const titleMatch = raw.match(/title:\s*"((?:\\.|[^"\\])*)"/);
    if (titleMatch) {
      try {
        title = JSON.parse(`"${titleMatch[1]}"`);
      } catch {
        title = titleMatch[1];
      }
    }
    let lastViewMs = 0;
    const viewMatch = raw.match(
      /last_user_view_time:\s*\{\s*seconds:\s*(\d+)(?:\s+nanos:\s*(\d+))?/
    );
    if (viewMatch) {
      const sec = Number(viewMatch[1]) * 1000;
      const ms = viewMatch[2] ? Math.floor(Number(viewMatch[2]) / 1e6) : 0;
      lastViewMs = sec + ms;
    }
    return { title, lastViewMs };
  } catch {
    return { title: '', lastViewMs: 0 };
  }
}

function listConversationsFromSummariesDb() {
  if (!fs.existsSync(SUMMARIES_DB_PATH)) return null;
  let db;
  try {
    db = new DatabaseSync(SUMMARIES_DB_PATH, { readOnly: true });
    const rows = db
      .prepare(
        `SELECT conversation_id, title, workspace_uris, project_id, status, last_modified_time
         FROM conversation_summaries
         WHERE parent_conversation_id = ''
         ORDER BY last_modified_time DESC
         LIMIT 40`
      )
      .all();

    return rows
      .map((r) => {
        const id = String(r.conversation_id || '');
        const projectId = String(r.project_id || '');
        const isProject = Boolean(projectId && projectId !== 'outside-of-project');
        const ann = readAnnotationMeta(id);
        const workspaceDir = parseWorkspaceUris(r.workspace_uris);
        const projectName = isProject && workspaceDir ? path.basename(workspaceDir) : '';
        const updateMs = Date.parse(String(r.last_modified_time || '')) || 0;
        const title = ann.title || String(r.title || '').trim() || id.slice(0, 8);
        return {
          id,
          title,
          projectId,
          projectName,
          isProject,
          workspaceDir,
          runState: String(r.status || ''),
          updateTime: updateMs ? new Date(updateMs).toISOString() : '',
          updateMs,
          lastViewMs: ann.lastViewMs || 0,
        };
      })
      .filter((c) => !isNoiseConversation(c));
  } catch {
    return null;
  } finally {
    if (db) {
      try {
        db.close();
      } catch {
        // ignore
      }
    }
  }
}

async function fetchConversationsFromService() {
  const addr = process.env.ANTIGRAVITY_LS_ADDRESS;
  const csrf = process.env.ANTIGRAVITY_CSRF_TOKEN;
  if (!addr || !csrf) return null;

  try {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 1600);
    const res = await fetch(
      `http://${addr}/product.v1.ConversationService/ListConversations`,
      {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Connect-Protocol-Version': '1',
          'x-antigravity-csrf-token': csrf,
        },
        body: JSON.stringify({ pageSize: 30, includeArchived: false }),
        signal: controller.signal,
      }
    );
    clearTimeout(timer);
    if (!res.ok) return null;
    const data = await res.json();
    if (!Array.isArray(data.conversations)) return null;
    return data.conversations
      .map((c) => {
        const projectId = c.metadata?.projectId || '';
        const isProject = Boolean(projectId && projectId !== 'outside-of-project');
        const ann = readAnnotationMeta(c.id);
        const title =
          c.annotations?.title?.trim() ||
          ann.title ||
          c.state?.summary?.trim()?.slice(0, 48) ||
          c.id.slice(0, 8);
        return {
          id: c.id,
          title,
          projectId,
          isProject,
          workspaceDir: '',
          runState: c.state?.runState || '',
          updateTime: c.state?.updateTime || c.metadata?.createTime || '',
          updateMs: Date.parse(c.state?.updateTime || c.metadata?.createTime || '') || 0,
          lastViewMs: ann.lastViewMs || 0,
        };
      })
      .filter((c) => !isNoiseConversation(c));
  } catch {
    return null;
  }
}

function readTitleFromTranscript(transcriptPath) {
  try {
    const fd = fs.openSync(transcriptPath, 'r');
    const buf = Buffer.alloc(16384);
    const bytesRead = fs.readSync(fd, buf, 0, buf.length, 0);
    fs.closeSync(fd);
    const chunk = buf.toString('utf-8', 0, bytesRead);
    const lines = chunk.split('\n');
    for (const line of lines) {
      if (!line.trim()) continue;
      try {
        const obj = JSON.parse(line);
        if (obj.type === 'USER_INPUT' && typeof obj.content === 'string') {
          const m = obj.content.match(/<USER_REQUEST>\s*([\s\S]*?)\s*<\/USER_REQUEST>/);
          const txt = (m ? m[1] : obj.content).replace(/\s+/g, ' ').trim();
          if (txt) return txt.slice(0, 46);
        }
      } catch {
        // skip
      }
    }
  } catch {
    // ignore
  }
  return '';
}

async function listConversationsFromDisk() {
  if (!fs.existsSync(BRAIN_ROOT)) return [];
  const results = [];
  try {
    const entries = await fsp.readdir(BRAIN_ROOT, { withFileTypes: true });
    for (const d of entries) {
      if (!d.isDirectory() || !UUID_RE.test(d.name)) continue;
      const brainDir = path.join(BRAIN_ROOT, d.name);
      const tPath = path.join(brainDir, '.system_generated', 'logs', 'transcript.jsonl');
      let updateMs = 0;
      let updateTime = '';
      const ann = readAnnotationMeta(d.name);
      let title = ann.title;
      try {
        const st = await fsp.stat(tPath);
        updateMs = Math.floor(st.mtimeMs);
        updateTime = st.mtime.toISOString();
        if (!title) title = readTitleFromTranscript(tPath);
      } catch {
        try {
          const st = await fsp.stat(brainDir);
          updateMs = Math.floor(st.mtimeMs);
          updateTime = st.mtime.toISOString();
        } catch {
          continue;
        }
      }
      results.push({
        id: d.name,
        title: title || `Chat ${d.name.slice(0, 8)}`,
        projectId: '',
        isProject: false,
        workspaceDir: '',
        runState: '',
        updateTime,
        updateMs,
        lastViewMs: ann.lastViewMs || 0,
      });
    }
  } catch {
    // ignore
  }
  results.sort((a, b) => b.updateMs - a.updateMs);
  return results.slice(0, 30);
}

async function getConversationList() {
  const fromDb = listConversationsFromSummariesDb();
  const fromService = await fetchConversationsFromService();
  const fromDisk = await listConversationsFromDisk();

  if (fromDb && fromDb.length) {
    const svcMap = new Map((fromService || []).map((c) => [c.id, c]));
    const diskMap = new Map(fromDisk.map((c) => [c.id, c]));
    const merged = fromDb.map((c) => {
      const svc = svcMap.get(c.id);
      const disk = diskMap.get(c.id);
      const updateMs = Math.max(c.updateMs, svc?.updateMs || 0, disk?.updateMs || 0);
      return {
        ...c,
        title: svc?.title || c.title,
        runState: svc?.runState || c.runState,
        updateMs,
        updateTime: updateMs ? new Date(updateMs).toISOString() : c.updateTime,
      };
    });
    merged.sort((a, b) => b.updateMs - a.updateMs);
    return merged.slice(0, 30);
  }

  if (fromService && fromService.length) {
    const diskMap = new Map(fromDisk.map((c) => [c.id, c]));
    const merged = fromService.map((c) => {
      const disk = diskMap.get(c.id);
      const updateMs = Math.max(c.updateMs, disk?.updateMs || 0);
      return {
        ...c,
        updateMs,
        updateTime: updateMs ? new Date(updateMs).toISOString() : c.updateTime,
      };
    });
    merged.sort((a, b) => b.updateMs - a.updateMs);
    return merged.slice(0, 30);
  }

  return fromDisk;
}

const RELEVANT_FILE_TOOLS = new Set([
  'write_file',
  'edit_file',
  'read_file',
  'open_citepane',
  'open_office_file',
  'call_mcp_tool',
]);

function walkStrings(val, out) {
  if (typeof val === 'string') {
    out.push(val);
  } else if (Array.isArray(val)) {
    for (const item of val) walkStrings(item, out);
  } else if (val && typeof val === 'object') {
    for (const v of Object.values(val)) walkStrings(v, out);
  }
}

function collectConversationStepStrings(obj) {
  const out = [];
  if (!obj || typeof obj !== 'object') return out;
  if (obj.type === 'USER_INPUT') {
    if (typeof obj.content === 'string') out.push(obj.content);
    return out;
  }
  if (obj.type === 'PLANNER_RESPONSE') {
    if (typeof obj.content === 'string') out.push(obj.content);
    if (Array.isArray(obj.tool_calls)) {
      for (const tc of obj.tool_calls) {
        if (!tc || !RELEVANT_FILE_TOOLS.has(tc.name)) continue;
        if (tc.name === 'call_mcp_tool') {
          const toolName = String(tc.args?.ToolName || tc.args?.toolName || '');
          if (!toolName.includes('open_citepane') && !toolName.includes('open_office_file')) {
            continue;
          }
        }
        walkStrings(tc.args, out);
      }
    }
    return out;
  }
  return out;
}

async function scanBrainSubdirForDocs(dirPath, accMap, depth = 0) {
  if (depth > 2) return;
  try {
    const entries = await fsp.readdir(dirPath, { withFileTypes: true });
    for (const d of entries) {
      if (d.name.startsWith('~$') || d.name === '.system_generated') continue;
      const full = path.join(dirPath, d.name);
      if (d.isDirectory()) {
        await scanBrainSubdirForDocs(full, accMap, depth + 1);
      } else if (d.isFile()) {
        const ext = path.extname(d.name).toLowerCase();
        const category = getCategory(ext);
        if (!category) continue;
        try {
          const st = await fsp.stat(full);
          const resolved = path.resolve(full);
          const key = resolved.toLowerCase();
          if (!accMap.has(key)) {
            accMap.set(key, {
              filePath: resolved,
              fileName: path.basename(resolved),
              ext,
              category,
              size: st.size,
              mtimeMs: Math.floor(st.mtimeMs),
              modifiedAt: st.mtime.toISOString(),
              lastStep: -1,
              lastSeenAt: st.mtime.toISOString(),
              lastSeenMs: Math.floor(st.mtimeMs),
            });
          }
        } catch {
          // skip
        }
      }
    }
  } catch {
    // ignore
  }
}

function inferProjectRoot(docs, brainDir) {
  const normBrain = path.normalize(brainDir).toLowerCase();
  const dirs = [];
  for (const d of docs) {
    const dir = path.dirname(d.filePath);
    if (dir.toLowerCase().startsWith(normBrain)) continue;
    dirs.push(dir);
  }
  if (!dirs.length) return '';

  const splitDirs = dirs.map((d) => path.resolve(d).split(path.sep));
  const first = splitDirs[0];
  let commonLen = first.length;
  for (let i = 1; i < splitDirs.length; i++) {
    const cur = splitDirs[i];
    let j = 0;
    while (j < commonLen && j < cur.length && cur[j].toLowerCase() === first[j].toLowerCase()) {
      j++;
    }
    commonLen = j;
  }
  if (commonLen >= 2) {
    return first.slice(0, commonLen).join(path.sep);
  }
  return dirs[0];
}

async function getConversationContext(convId, explicitWorkspaceDir = '') {
  const conversations = await getConversationList();
  let active = null;

  if (convId && UUID_RE.test(convId)) {
    active =
      conversations.find((c) => c.id === convId) || {
        id: convId,
        title: `Chat ${convId.slice(0, 8)}`,
        projectId: '',
        isProject: false,
        updateTime: '',
        updateMs: 0,
      };
  } else if (conversations.length) {
    const sortedByActivity = [...conversations].sort(
      (a, b) =>
        Math.max(b.lastViewMs || 0, b.updateMs || 0) -
        Math.max(a.lastViewMs || 0, a.updateMs || 0)
    );
    active = sortedByActivity[0];
  }

  if (!active) {
    return {
      conversation: null,
      conversations: [],
      docs: [],
      defaultDirectory: explicitWorkspaceDir && fs.existsSync(explicitWorkspaceDir)
        ? path.resolve(explicitWorkspaceDir)
        : getQuickDirs()[0]?.path || os.homedir(),
      projectRoot: explicitWorkspaceDir && fs.existsSync(explicitWorkspaceDir)
        ? path.resolve(explicitWorkspaceDir)
        : '',
      transcriptMtimeMs: 0,
    };
  }

  const brainDir = path.join(BRAIN_ROOT, active.id);
  const transcriptPath = path.join(brainDir, '.system_generated', 'logs', 'transcript.jsonl');
  const map = new Map();
  let transcriptMtimeMs = 0;

  if (fs.existsSync(transcriptPath)) {
    try {
      const tStat = await fsp.stat(transcriptPath);
      transcriptMtimeMs = Math.floor(tStat.mtimeMs);
      const raw = await fsp.readFile(transcriptPath, 'utf-8');
      const lines = raw.split('\n');
      const pathRe = process.platform === 'win32' ? WIN_DOC_PATH_RE : POSIX_DOC_PATH_RE;

      for (const line of lines) {
        if (!line.trim()) continue;
        let obj;
        try {
          obj = JSON.parse(line);
        } catch {
          continue;
        }

        const strs = collectConversationStepStrings(obj);
        if (!strs.length) continue;
        const stepIdx = typeof obj.step_index === 'number' ? obj.step_index : 0;
        const seenAt = typeof obj.created_at === 'string' ? obj.created_at : '';
        const seenMs = seenAt ? Date.parse(seenAt) || 0 : 0;

        for (const s of strs) {
          if (!new RegExp(`\\.${EXT_REGEX_GROUP}`, 'i').test(s)) continue;
          const cleanStr = s.replace(/\\\\/g, '\\');
          pathRe.lastIndex = 0;
          let m;
          while ((m = pathRe.exec(cleanStr)) !== null) {
            let candidate = m[1];
            try {
              candidate = decodeURIComponent(candidate);
            } catch {
              // keep raw
            }
            if (process.platform === 'win32') {
              candidate = candidate.replace(/\//g, '\\');
            }
            if (candidate.includes('\\n') || candidate.includes('\\r')) continue;

            const resolved = path.resolve(candidate);
            const ext = path.extname(resolved).toLowerCase();
            const category = getCategory(ext);
            if (!category || path.basename(resolved).startsWith('~$') || isConversationNoisePath(resolved)) continue;

            try {
              const st = fs.statSync(resolved);
              if (!st.isFile()) continue;
              const key = resolved.toLowerCase();
              const prev = map.get(key);
              const effSeenMs = seenMs || Math.floor(st.mtimeMs);
              if (!prev || stepIdx > prev.lastStep || (stepIdx === prev.lastStep && effSeenMs >= prev.lastSeenMs)) {
                map.set(key, {
                  filePath: resolved,
                  fileName: path.basename(resolved),
                  ext,
                  category,
                  size: st.size,
                  mtimeMs: Math.floor(st.mtimeMs),
                  modifiedAt: st.mtime.toISOString(),
                  lastStep: stepIdx,
                  lastSeenAt: seenAt || st.mtime.toISOString(),
                  lastSeenMs: effSeenMs,
                });
              }
            } catch {
              // file no longer exists
            }
          }

          if (active.workspaceDir && fs.existsSync(active.workspaceDir)) {
            const relRe = new RegExp(
              `(?:^|[\\s"'\`(\\[])([A-Za-z0-9_\\-\\u4e00-\\u9fa5][^\\s"'\`<>\\r\\n|*?\\t()\\[\\]]*?\\.${EXT_REGEX_GROUP})(?=$|[\\s"'\`<>()\\[\\]{},;：，。！？])`,
              'gi'
            );
            let rm;
            while ((rm = relRe.exec(cleanStr)) !== null) {
              const rel = rm[1];
              if (/^[A-Za-z]:/.test(rel) || rel.startsWith('http') || rel.startsWith('file:')) continue;
              const resolved = path.resolve(active.workspaceDir, rel);
              const ext = path.extname(resolved).toLowerCase();
              const category = getCategory(ext);
              if (!category || path.basename(resolved).startsWith('~$') || isConversationNoisePath(resolved)) continue;
              try {
                const st = fs.statSync(resolved);
                if (!st.isFile()) continue;
                const key = resolved.toLowerCase();
                const prev = map.get(key);
                const effSeenMs = seenMs || Math.floor(st.mtimeMs);
                if (!prev || stepIdx > prev.lastStep || (stepIdx === prev.lastStep && effSeenMs >= prev.lastSeenMs)) {
                  map.set(key, {
                    filePath: resolved,
                    fileName: path.basename(resolved),
                    ext,
                    category,
                    size: st.size,
                    mtimeMs: Math.floor(st.mtimeMs),
                    modifiedAt: st.mtime.toISOString(),
                    lastStep: stepIdx,
                    lastSeenAt: seenAt || st.mtime.toISOString(),
                    lastSeenMs: effSeenMs,
                  });
                }
              } catch {
                // skip
              }
            }
          }
        }
      }
    } catch {
      // ignore
    }
  }

  await scanBrainSubdirForDocs(path.join(brainDir, '.user_uploaded'), map, 0);
  await scanBrainSubdirForDocs(path.join(brainDir, 'scratch'), map, 0);

  const docs = Array.from(map.values()).sort((a, b) => {
    if (b.lastStep !== a.lastStep) return b.lastStep - a.lastStep;
    if (b.lastSeenMs !== a.lastSeenMs) return b.lastSeenMs - a.lastSeenMs;
    return b.mtimeMs - a.mtimeMs;
  });

  const cleanExplicitWs =
    explicitWorkspaceDir && fs.existsSync(explicitWorkspaceDir)
      ? path.resolve(explicitWorkspaceDir)
      : active.workspaceDir && fs.existsSync(active.workspaceDir)
        ? path.resolve(active.workspaceDir)
        : '';

  const projectRoot = cleanExplicitWs || inferProjectRoot(docs, brainDir);

  let defaultDirectory = '';
  if (docs.length > 0) {
    defaultDirectory = path.dirname(docs[0].filePath);
  } else if (cleanExplicitWs) {
    defaultDirectory = cleanExplicitWs;
  } else if (fs.existsSync(brainDir)) {
    defaultDirectory = brainDir;
  } else {
    defaultDirectory = getQuickDirs()[0]?.path || os.homedir();
  }

  return {
    conversation: {
      ...active,
      brainDir: fs.existsSync(brainDir) ? brainDir : '',
      defaultDirectory,
      projectRoot,
    },
    conversations,
    docs: docs.slice(0, 100),
    defaultDirectory,
    projectRoot,
    transcriptMtimeMs,
  };
}

// ---------- Recent & Quick Dirs ----------

async function readRecent() {
  try {
    const raw = await fsp.readFile(RECENT_PATH, 'utf-8');
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    const alive = [];
    for (const item of parsed) {
      if (item && typeof item.filePath === 'string' && fs.existsSync(item.filePath)) {
        alive.push(item);
      }
    }
    return alive.slice(0, 30);
  } catch {
    return [];
  }
}

async function recordRecent(meta) {
  await ensureDataDirs();
  const list = await readRecent();
  const norm = path.normalize(meta.filePath).toLowerCase();
  const filtered = list.filter(
    (item) => path.normalize(item.filePath).toLowerCase() !== norm
  );
  const next = [
    {
      filePath: meta.filePath,
      fileName: meta.fileName,
      ext: meta.ext,
      category: meta.category,
      size: meta.size,
      modifiedAt: meta.modifiedAt,
      openedAt: new Date().toISOString(),
    },
    ...filtered,
  ].slice(0, 30);
  try {
    await fsp.writeFile(RECENT_PATH, JSON.stringify(next, null, 2), 'utf-8');
  } catch {
    // ignore
  }
  return next;
}

async function removeRecent(filePath) {
  await ensureDataDirs();
  if (!filePath) {
    await fsp.writeFile(RECENT_PATH, '[]', 'utf-8').catch(() => {});
    return [];
  }
  const list = await readRecent();
  const norm = path.normalize(filePath).toLowerCase();
  const next = list.filter(
    (item) => path.normalize(item.filePath).toLowerCase() !== norm
  );
  await fsp.writeFile(RECENT_PATH, JSON.stringify(next, null, 2), 'utf-8').catch(() => {});
  return next;
}

async function readOpenTabs() {
  try {
    const raw = await fsp.readFile(OPEN_TABS_PATH, 'utf-8');
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    const alive = [];
    const seen = new Set();
    for (const item of parsed) {
      if (!item || typeof item.filePath !== 'string') continue;
      const key = path.normalize(item.filePath).toLowerCase();
      if (seen.has(key) || !fs.existsSync(item.filePath)) continue;
      seen.add(key);
      alive.push(item);
    }
    return alive.slice(0, 20);
  } catch {
    return [];
  }
}

async function saveOpenTabs(tabs) {
  await ensureDataDirs();
  const clean = [];
  const seen = new Set();
  for (const item of Array.isArray(tabs) ? tabs : []) {
    if (!item || typeof item.filePath !== 'string' || !item.filePath) continue;
    const key = path.normalize(item.filePath).toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    clean.push({
      filePath: item.filePath,
      fileName: item.fileName || path.basename(item.filePath),
      ext: item.ext || path.extname(item.filePath).toLowerCase(),
      category: item.category || getCategory(path.extname(item.filePath).toLowerCase()) || 'markdown',
      size: Number(item.size || 0),
      mtimeMs: Number(item.mtimeMs || 0),
      pdfPage: Number(item.pdfPage || 0) || undefined,
      scrollTop: Number(item.scrollTop || 0) || undefined,
    });
  }
  try {
    await fsp.writeFile(OPEN_TABS_PATH, JSON.stringify(clean.slice(0, 20), null, 2), 'utf-8');
  } catch {
    // ignore
  }
  return clean.slice(0, 20);
}

async function readPinnedDirs() {
  try {
    const raw = await fsp.readFile(PINNED_DIRS_PATH, 'utf-8');
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    const alive = [];
    const seen = new Set();
    for (const item of parsed) {
      const p = typeof item === 'string' ? item : item?.path;
      if (!p || typeof p !== 'string') continue;
      const resolved = path.resolve(p);
      const key = resolved.toLowerCase();
      if (seen.has(key)) continue;
      try {
        if (fs.statSync(resolved).isDirectory()) {
          seen.add(key);
          alive.push({
            path: resolved,
            name: (typeof item === 'object' && item.name) || path.basename(resolved) || resolved,
          });
        }
      } catch {
        // skip deleted dirs
      }
    }
    return alive.slice(0, 20);
  } catch {
    return [];
  }
}

async function savePinnedDirs(dirs) {
  await ensureDataDirs();
  const clean = [];
  const seen = new Set();
  for (const item of Array.isArray(dirs) ? dirs : []) {
    const p = typeof item === 'string' ? item : item?.path;
    if (!p || typeof p !== 'string') continue;
    const resolved = path.resolve(p);
    const key = resolved.toLowerCase();
    if (seen.has(key)) continue;
    try {
      if (fs.statSync(resolved).isDirectory()) {
        seen.add(key);
        clean.push({
          path: resolved,
          name: (typeof item === 'object' && item.name) || path.basename(resolved) || resolved,
        });
      }
    } catch {
      // skip invalid
    }
  }
  const finalList = clean.slice(0, 20);
  try {
    await fsp.writeFile(PINNED_DIRS_PATH, JSON.stringify(finalList, null, 2), 'utf-8');
  } catch {
    // ignore
  }
  return finalList;
}

function getQuickDirs(convCtx = null) {
  const home = os.homedir();
  const list = [];
  const seen = new Set();

  const pushDir = (key, label, dirPath, extra = {}) => {
    if (!dirPath) return;
    const resolved = path.resolve(dirPath);
    const normKey = resolved.toLowerCase();
    if (seen.has(normKey)) return;
    try {
      if (fs.statSync(resolved).isDirectory()) {
        seen.add(normKey);
        list.push({ key, label, path: resolved, ...extra });
      }
    } catch {
      // skip
    }
  };

  if (convCtx?.defaultDirectory) {
    pushDir('convDir', 'Chat Dir', convCtx.defaultDirectory, { isPrimary: true });
  }
  if (convCtx?.projectRoot) {
    pushDir('projectDir', 'Project', convCtx.projectRoot, { isPrimary: true });
  }

  pushDir('desktop', 'Desktop', path.join(home, 'Desktop'));
  pushDir('documents', 'Documents', path.join(home, 'Documents'));
  pushDir('downloads', 'Downloads', path.join(home, 'Downloads'));
  pushDir('home', 'Home', home);

  if (process.platform === 'win32') {
    for (let code = 67; code <= 90; code++) {
      const letter = String.fromCharCode(code);
      const root = `${letter}:\\`;
      try {
        if (fs.existsSync(root)) {
          list.push({ key: `drive_${letter}`, label: `${letter}:`, path: root, isDrive: true });
        }
      } catch {
        // skip
      }
    }
  }
  return list;
}

async function getFileMeta(rawPath) {
  const cleaned = rawPath.trim().replace(/^["']|["']$/g, '');
  const resolved = path.resolve(cleaned);
  const stat = await fsp.stat(resolved);
  if (!stat.isFile()) {
    throw new Error(`Path is not a file: ${resolved}`);
  }
  const ext = path.extname(resolved).toLowerCase();
  const category = getCategory(ext);
  if (!category) {
    throw new Error(
      `Unsupported file type "${ext || '(none)'}". Supported: ${SUPPORTED_EXTENSIONS.join(', ')}`
    );
  }
  return {
    filePath: resolved,
    fileName: path.basename(resolved),
    ext,
    category,
    size: stat.size,
    modifiedAt: stat.mtime.toISOString(),
    mtimeMs: Math.floor(stat.mtimeMs),
  };
}

function decodeTextBuffer(buf) {
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(buf.subarray(3));
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(buf);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(buf);
    } catch {
      return buf.toString('utf-8');
    }
  }
}

async function convertLegacyOffice(meta) {
  await ensureDataDirs();
  const targetExt = meta.ext === '.doc' ? '.docx' : '.pptx';
  const hash = crypto
    .createHash('sha1')
    .update(`${meta.filePath}|${meta.mtimeMs}|${meta.size}`)
    .digest('hex')
    .slice(0, 16);
  const outPath = path.join(CACHE_DIR, `${hash}${targetExt}`);

  if (fs.existsSync(outPath)) {
    const outStat = await fsp.stat(outPath);
    if (outStat.size > 0) {
      return { convertedPath: outPath, renderExt: targetExt };
    }
  }

  if (process.platform === 'win32') {
    const psScript =
      meta.ext === '.doc'
        ? `
$ErrorActionPreference = 'Stop'
$src = $env:CP_SRC
$dst = $env:CP_DST
$app = $null
foreach ($progId in @('KWPS.Application', 'Word.Application')) {
  try { $app = New-Object -ComObject $progId; break } catch {}
}
if (-not $app) { throw 'NO_OFFICE_COM' }
try {
  $app.Visible = $false
  $app.DisplayAlerts = 0
  $doc = $app.Documents.Open($src, $false, $true)
  try { $doc.SaveAs2($dst, 16) } catch { $doc.SaveAs($dst, 16) }
  $doc.Close($false)
} finally {
  if ($app) { try { $app.Quit() } catch {} }
}
`
        : `
$ErrorActionPreference = 'Stop'
$src = $env:CP_SRC
$dst = $env:CP_DST
$app = $null
foreach ($progId in @('KWPP.Application', 'PowerPoint.Application')) {
  try { $app = New-Object -ComObject $progId; break } catch {}
}
if (-not $app) { throw 'NO_OFFICE_COM' }
try {
  $pres = $app.Presentations.Open($src, -1, 0, 0)
  $pres.SaveAs($dst, 24)
  $pres.Close()
} finally {
  if ($app) { try { $app.Quit() } catch {} }
}
`;
    try {
      await execFileAsync(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-Command', psScript],
        {
          timeout: 30000,
          env: { ...process.env, CP_SRC: meta.filePath, CP_DST: outPath },
        }
      );
      if (fs.existsSync(outPath) && (await fsp.stat(outPath)).size > 0) {
        return { convertedPath: outPath, renderExt: targetExt };
      }
    } catch {
      // Fall through to soffice
    }
  }

  try {
    const fmt = meta.ext === '.doc' ? 'docx' : 'pptx';
    await execFileAsync(
      'soffice',
      ['--headless', '--convert-to', fmt, '--outdir', CACHE_DIR, meta.filePath],
      { timeout: 30000 }
    );
    const loOut = path.join(
      CACHE_DIR,
      `${path.basename(meta.filePath, meta.ext)}${targetExt}`
    );
    if (fs.existsSync(loOut)) {
      await fsp.rename(loOut, outPath).catch(() => {});
      const finalPath = fs.existsSync(outPath) ? outPath : loOut;
      return { convertedPath: finalPath, renderExt: targetExt };
    }
  } catch {
    // ignore
  }

  throw new Error(
    `Failed to convert legacy binary format (${meta.ext}). Please save as ${targetExt} in Word/WPS/LibreOffice.`
  );
}

const NOISE_DIR_NAMES = new Set([
  // Windows OS / system / user profile noise
  'appdata',
  'windows',
  'program files',
  'program files (x86)',
  'programdata',
  'recovery',
  'perflogs',
  'msocache',
  'config.msi',
  'system volume information',
  '$recycle.bin',
  '$winreagent',
  '$getcurrent',
  '$sysreset',
  'intel',
  'amd',
  'nvidia',
  'boot',
  'efi',
  'documents and settings',
  'default',
  'default user',
  'public',
  'all users',
  'application data',
  'local settings',
  'cookies',
  'nethood',
  'printhood',
  'recent',
  'sendto',
  'start menu',
  'templates',
  'my documents',
  'searches',
  'contacts',
  'favorites',
  'links',
  'saved games',
  '3d objects',
  'onedrivetemp',
  'ntuser.dat',
  // Developer / build / dependency / cache noise
  'node_modules',
  '.git',
  '.hg',
  '.svn',
  'dist',
  'dist-pkg',
  'build',
  'out',
  'target',
  'bin',
  'obj',
  '__pycache__',
  'venv',
  'env',
  'coverage',
  'vendor',
  'bower_components',
  'jspm_packages',
  'cmake-build-debug',
  'cmake-build-release',
  'logs',
  'tmp',
  'temp',
  'cache',
  'caches',
]);

function isNoiseDirName(name, showAll = false) {
  if (!name) return true;
  if (
    name.startsWith('~$') ||
    name === 'System Volume Information' ||
    name === '$RECYCLE.BIN'
  ) {
    return true;
  }
  if (showAll) return false;
  if (name.startsWith('.') || name.startsWith('$')) return true;
  return NOISE_DIR_NAMES.has(name.toLowerCase());
}

function isTreeReadableFile(name, showAll = false) {
  if (!name || name.startsWith('~$')) return false;
  if (!showAll && name.startsWith('.')) return false;
  const ext = path.extname(name).toLowerCase();
  if (!showAll && ext === '.txt') return false;
  return Boolean(getCategory(ext));
}

async function folderHasReadableDocs(dirPath, depth, budget) {
  if (budget.checksLeft <= 0) return true;
  budget.checksLeft--;
  let entries;
  try {
    entries = await fsp.readdir(dirPath, { withFileTypes: true });
  } catch {
    // Permission denied / broken Windows junction -> hide cleanly
    return false;
  }

  const subDirs = [];
  for (const d of entries) {
    if (d.isFile()) {
      if (isTreeReadableFile(d.name, false)) return true;
    } else if (d.isDirectory()) {
      if (!isNoiseDirName(d.name, false)) {
        subDirs.push(path.join(dirPath, d.name));
      }
    }
  }

  if (subDirs.length === 0) return false;
  if (depth >= 2 || budget.checksLeft <= 0) return true;

  for (const sub of subDirs) {
    if (budget.checksLeft <= 0) return true;
    if (await folderHasReadableDocs(sub, depth + 1, budget)) return true;
  }
  return false;
}

async function listDirectory(dirPath, { showAll = false } = {}) {
  const defaultDir = getQuickDirs()[0]?.path || os.homedir();
  const target =
    dirPath && dirPath.trim()
      ? path.resolve(dirPath.trim().replace(/^["']|["']$/g, ''))
      : defaultDir;

  const stat = await fsp.stat(target);
  if (!stat.isDirectory()) {
    throw new Error(`Path is not a directory: ${target}`);
  }

  const parsed = path.parse(target);
  const isDriveRoot = target === parsed.root;
  const dirents = await fsp.readdir(target, { withFileTypes: true });
  const folders = [];
  const files = [];

  for (const d of dirents) {
    const full = path.join(target, d.name);
    if (d.isDirectory()) {
      if (isNoiseDirName(d.name, showAll)) continue;
      if (!showAll && !isDriveRoot) {
        const hasDocs = await folderHasReadableDocs(full, 0, { checksLeft: 40 });
        if (!hasDocs) continue;
      }
      folders.push({ name: d.name, path: full, isDir: true });
    } else if (d.isFile()) {
      if (!isTreeReadableFile(d.name, showAll)) continue;
      const ext = path.extname(d.name).toLowerCase();
      const category = getCategory(ext);
      if (category) {
        try {
          const st = await fsp.stat(full);
          files.push({
            name: d.name,
            path: full,
            ext,
            category,
            size: st.size,
            modifiedAt: st.mtime.toISOString(),
            mtimeMs: Math.floor(st.mtimeMs),
            isDir: false,
          });
        } catch {
          // skip
        }
      }
    }
  }

  folders.sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
  files.sort((a, b) => b.mtimeMs - a.mtimeMs);

  const parent = target !== parsed.root ? path.dirname(target) : null;

  return {
    directory: target,
    parent,
    showAll,
    folders: folders.slice(0, 300),
    files: files.slice(0, 300),
    totalFolders: folders.length,
    totalFiles: files.length,
  };
}

async function buildSiblingTabs(primaryFilePath, relatedFiles = []) {
  const map = new Map();
  const addItem = (meta) => {
    const key = path.normalize(meta.filePath || meta.path).toLowerCase();
    if (!map.has(key)) {
      map.set(key, {
        filePath: meta.filePath || meta.path,
        fileName: meta.fileName || meta.name,
        ext: meta.ext,
        category: meta.category,
        size: meta.size,
        mtimeMs: meta.mtimeMs || 0,
      });
    }
  };

  if (Array.isArray(relatedFiles)) {
    for (const rf of relatedFiles) {
      try {
        const m = await getFileMeta(rf);
        addItem(m);
      } catch {
        // skip
      }
    }
  }

  if (primaryFilePath) {
    try {
      const dir = path.dirname(primaryFilePath);
      const listing = await listDirectory(dir);
      for (const f of listing.files.slice(0, 40)) {
        addItem(f);
      }
    } catch {
      // ignore
    }
  }

  const list = Array.from(map.values());
  list.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return list.slice(0, 30);
}

function extractConvIdFromExtra(extra) {
  const meta = extra?._meta || extra?.requestInfo?._meta;
  if (!meta || typeof meta !== 'object') return '';
  for (const key of [
    'conversationId',
    'com.google.antigravity/conversationId',
    'antigravity/conversationId',
  ]) {
    if (typeof meta[key] === 'string' && UUID_RE.test(meta[key])) {
      return meta[key];
    }
  }
  return '';
}

async function readAppHtml() {
  const customPath = process.env.CITEPANE_APP_HTML;
  const htmlPath = customPath || path.join(PLUGIN_ROOT, 'dist', 'app.html');
  return fsp.readFile(htmlPath, 'utf-8');
}

function fileUriToLocalPath(uri) {
  if (!uri || typeof uri !== 'string') return '';
  if (!/^file:\/\//i.test(uri)) return '';
  try {
    const normalized = uri.replace(/^file:\/\/\/([A-Za-z])%3A/i, 'file:///$1:');
    return fileURLToPath(normalized);
  } catch {
    try {
      let p = decodeURIComponent(uri.replace(/^file:\/\/(?:localhost)?\/?/i, ''));
      if (process.platform === 'win32') {
        p = p.replace(/\//g, '\\');
        if (/^\\[A-Za-z]:/.test(p)) p = p.slice(1);
      } else if (!p.startsWith('/')) {
        p = '/' + p;
      }
      return p;
    } catch {
      return '';
    }
  }
}

async function extractPdfTextServer(filePath, { startPage = 1, endPage = 0 } = {}) {
  const buf = await fsp.readFile(filePath);
  const cMapUrl = fs.existsSync(PDFJS_CMAPS_DIR) ? `${PDFJS_CMAPS_DIR}${path.sep}` : undefined;
  const standardFontDataUrl = fs.existsSync(PDFJS_FONTS_DIR) ? `${PDFJS_FONTS_DIR}${path.sep}` : undefined;
  const doc = await pdfjsLib.getDocument({
    data: new Uint8Array(buf),
    cMapUrl,
    cMapPacked: Boolean(cMapUrl),
    standardFontDataUrl,
    verbosity: 0,
    isEvalSupported: false,
  }).promise;

  try {
    const totalPages = doc.numPages || 0;
    const from = Math.max(1, Math.min(totalPages, Number(startPage) || 1));
    const to = endPage && endPage > 0 ? Math.max(from, Math.min(totalPages, Number(endPage))) : totalPages;
    const parts = [];
    for (let p = from; p <= to; p++) {
      const page = await doc.getPage(p);
      const tc = await page.getTextContent();
      let line = '';
      for (const item of tc.items || []) {
        if (typeof item.str !== 'string') continue;
        line += item.str;
        line += item.hasEOL ? '\n' : ' ';
      }
      const cleaned = line
        .replace(/([A-Za-z])-\s*\n\s*([a-z])/g, '$1$2')
        .replace(/[ \t]+\n/g, '\n')
        .replace(/\n{3,}/g, '\n\n')
        .trim();
      parts.push(`## Page ${p} / ${totalPages}\n${cleaned}`);
    }
    return {
      format: 'pdf',
      pageCount: totalPages,
      pageRange: [from, to],
      text: parts.join('\n\n'),
    };
  } finally {
    await doc.destroy().catch(() => {});
  }
}

async function extractDocumentText(meta, opts = {}) {
  if (meta.category === 'markdown') {
    const buf = await fsp.readFile(meta.filePath);
    return {
      format: 'markdown',
      text: decodeTextBuffer(buf).trim(),
    };
  }

  if (meta.category === 'pdf') {
    return extractPdfTextServer(meta.filePath, opts);
  }

  let readPath = meta.filePath;
  let renderExt = meta.ext;
  if (meta.ext === '.doc' || meta.ext === '.ppt') {
    const converted = await convertLegacyOffice(meta);
    readPath = converted.convertedPath;
    renderExt = converted.renderExt;
  }
  const buf = await fsp.readFile(readPath);

  if (meta.category === 'word') {
    const res = await mammoth.extractRawText({ buffer: buf });
    return { format: 'word', text: (res.value || '').trim() };
  }

  if (meta.category === 'excel') {
    const wb =
      renderExt === '.csv' || renderExt === '.tsv'
        ? XLSX.read(decodeTextBuffer(buf), { type: 'string' })
        : XLSX.read(buf, { type: 'buffer', cellDates: true });
    const parts = [];
    for (const name of wb.SheetNames) {
      const sheet = wb.Sheets[name];
      const csv = XLSX.utils.sheet_to_csv(sheet, { blankrows: false });
      parts.push(`## Sheet: ${name}\n${csv.trim()}`);
    }
    return { format: 'excel', sheets: wb.SheetNames, text: parts.join('\n\n') };
  }

  if (meta.category === 'ppt') {
    const zip = await JSZip.loadAsync(buf);
    const slideFiles = Object.keys(zip.files)
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
      .sort((a, b) => Number(a.match(/(\d+)\.xml$/)?.[1] || 0) - Number(b.match(/(\d+)\.xml$/)?.[1] || 0));
    const slides = [];
    for (let i = 0; i < slideFiles.length; i++) {
      const xml = await zip.files[slideFiles[i]].async('string');
      const texts = [...xml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)].map((m) =>
        m[1].replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
      );
      let notes = '';
      const noteKey = `ppt/notesSlides/notesSlide${i + 1}.xml`;
      if (zip.files[noteKey]) {
        const nXml = await zip.files[noteKey].async('string');
        notes = [...nXml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)]
          .map((m) => m[1].replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>'))
          .join(' ')
          .trim();
      }
      slides.push(`## Slide ${i + 1}\n${texts.join(' ').trim()}${notes ? `\n[Notes]: ${notes}` : ''}`);
    }
    return { format: 'ppt', slideCount: slides.length, text: slides.join('\n\n') };
  }

  throw new Error(`Unsupported category: ${meta.category}`);
}

const server = new McpServer({
  name: 'citepane',
  version: '1.1.0',
});

// 0. Native File-Tab Entrypoint
registerAppTool(
  server,
  'view_citepane_file',
  {
    title: 'CitePane',
    description:
      'Open a local PDF, Markdown, Word, Excel, or PowerPoint file directly in CitePane for reading and passage quoting.',
    inputSchema: z.object({
      file: z
        .object({
          name: z.string(),
          resourceUri: z.string(),
        })
        .optional(),
    }),
    _meta: {
      ui: { resourceUri: APP_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          {
            type: 'file',
            title: 'CitePane',
            extensions: SUPPORTED_EXTENSIONS,
          },
        ],
      },
    },
  },
  async ({ file } = {}) => {
    const name = file?.name || '';
    const resourceUri = file?.resourceUri || '';
    const localPath = fileUriToLocalPath(resourceUri);
    const hasLocal = Boolean(localPath && fs.existsSync(localPath));
    let meta = null;
    let siblings = [];
    let recent = [];
    if (hasLocal) {
      try {
        meta = await getFileMeta(localPath);
        recent = await recordRecent(meta);
        siblings = await buildSiblingTabs(meta.filePath);
      } catch {
        // fallback to host readServerResource
      }
    }
    return {
      content: [
        {
          type: 'text',
          text: name ? `Opened ${name} in CitePane.` : 'Opened CitePane.',
        },
      ],
      structuredContent: {
        mode: 'file_entrypoint',
        edition: getEditionInfo(),
        fileEntry: file || null,
        localPath: meta?.filePath || '',
        file: meta,
        directory: meta ? path.dirname(meta.filePath) : '',
        siblings,
        recent,
      },
    };
  }
);

// 1. Main UI Tool (side pane "+" menu, left sidebar, & agent auto-preview — SEP-1865 + Antigravity entrypoints)
registerAppTool(
  server,
  'open_citepane',
  {
    title: 'CitePane',
    description:
      'Open CitePane in the side pane to read a local PDF paper, Markdown note, Word manuscript (with equations), Excel table, or PowerPoint deck and quote exact passages into the AI prompt.',
    inputSchema: z.object({
      filePath: z
        .string()
        .optional()
        .describe('Absolute path to the local PDF, Markdown, Word, Excel, or PowerPoint file to preview.'),
      relatedFiles: z
        .array(z.string())
        .optional()
        .describe('Optional companion file paths to show in the quick-switch bar.'),
      directory: z
        .string()
        .optional()
        .describe('Optional folder path to open in the CitePane file browser.'),
      conversationId: z
        .string()
        .optional()
        .describe('Optional host conversation ID to scope documents to the current conversation.'),
      workspaceDir: z
        .string()
        .optional()
        .describe('Optional active workspace root directory.'),
    }),
    _meta: {
      ui: { resourceUri: APP_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: 'CitePane' },
          { type: 'global', title: 'CitePane' },
        ],
      },
    },
  },
  async (args = {}, extra) => {
    const convId = args?.conversationId || extractConvIdFromExtra(extra);
    const convCtx = await getConversationContext(convId, args?.workspaceDir || '');
    const quickDirs = getQuickDirs(convCtx);
    const pinnedDirs = await readPinnedDirs();
    const edition = getEditionInfo();

    if (args?.filePath && args.filePath.trim()) {
      try {
        const meta = await getFileMeta(args.filePath);
        const recent = await recordRecent(meta);
        const dir = path.dirname(meta.filePath);
        const relatedMetas = [];
        for (const rf of args.relatedFiles || []) {
          try {
            const rm = await getFileMeta(rf);
            if (rm.filePath.toLowerCase() !== meta.filePath.toLowerCase()) relatedMetas.push(rm);
          } catch { /* skip */ }
        }
        const openTabs = await readOpenTabs();
        const convDocs = [
          {
            ...meta,
            lastStep: Number.MAX_SAFE_INTEGER,
            lastSeenAt: new Date().toISOString(),
            lastSeenMs: Date.now(),
          },
          ...convCtx.docs.filter(
            (d) => d.filePath.toLowerCase() !== meta.filePath.toLowerCase()
          ),
        ];
        return {
          content: [
            {
              type: 'text',
              text: `Opened ${meta.fileName} (${meta.category.toUpperCase()}, ${(meta.size / 1024).toFixed(1)} KB) in CitePane.`,
            },
          ],
          structuredContent: {
            mode: 'file',
            edition,
            file: meta,
            relatedFiles: relatedMetas,
            openTabs,
            directory: dir,
            conversation: convCtx.conversation,
            conversations: convCtx.conversations,
            conversationDocs: convDocs,
            transcriptMtimeMs: convCtx.transcriptMtimeMs,
            quickDirs,
            pinnedDirs,
            recent,
          },
        };
      } catch (err) {
        const recent = await readRecent();
        return {
          isError: true,
          content: [{ type: 'text', text: `Failed to open file: ${err.message}` }],
          structuredContent: {
            mode: 'error',
            edition,
            error: err.message,
            conversation: convCtx.conversation,
            conversations: convCtx.conversations,
            conversationDocs: convCtx.docs,
            transcriptMtimeMs: convCtx.transcriptMtimeMs,
            quickDirs,
            pinnedDirs,
            recent,
          },
        };
      }
    }

    const recent = await readRecent();
    const targetDir = args?.directory || convCtx.defaultDirectory;
    let dirListing = null;
    try {
      dirListing = await listDirectory(targetDir);
    } catch {
      dirListing = await listDirectory().catch(() => null);
    }

    const openTabs = await readOpenTabs();
    return {
      content: [
        {
          type: 'text',
          text: `CitePane opened (browsing ${dirListing?.directory || targetDir}).`,
        },
      ],
      structuredContent: {
        mode: 'browse',
        edition,
        openTabs,
        directory: dirListing?.directory || targetDir,
        listing: dirListing,
        conversation: convCtx.conversation,
        conversations: convCtx.conversations,
        conversationDocs: convCtx.docs,
        transcriptMtimeMs: convCtx.transcriptMtimeMs,
        quickDirs,
        pinnedDirs,
        recent,
      },
    };
  }
);

// 2. App-only tool: load document content
registerAppTool(
  server,
  'app_load_file',
  {
    title: 'Load Document Content',
    description: 'Reads a PDF, Markdown, or Office file from disk for rendering inside CitePane.',
    inputSchema: z.object({
      filePath: z.string().describe('Absolute path to the file'),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ filePath }) => {
    try {
      const meta = await getFileMeta(filePath);
      if (meta.size > MAX_FILE_BYTES) {
        return {
          isError: true,
          content: [
            {
              type: 'text',
              text: `File too large (${(meta.size / 1024 / 1024).toFixed(1)} MB), exceeds 35 MB preview cap.`,
            },
          ],
        };
      }

      let readPath = meta.filePath;
      let renderExt = meta.ext;
      let convertedFromLegacy = false;

      if (meta.ext === '.doc' || meta.ext === '.ppt') {
        const converted = await convertLegacyOffice(meta);
        readPath = converted.convertedPath;
        renderExt = converted.renderExt;
        convertedFromLegacy = true;
      }

      const buf = await fsp.readFile(readPath);
      const recent = await recordRecent(meta);
      const siblings = await buildSiblingTabs(meta.filePath);

      const payload = {
        filePath: meta.filePath,
        fileName: meta.fileName,
        ext: meta.ext,
        renderExt,
        category: meta.category,
        size: meta.size,
        modifiedAt: meta.modifiedAt,
        mtimeMs: meta.mtimeMs,
        directory: path.dirname(meta.filePath),
        convertedFromLegacy,
        siblings,
        recent,
      };

      if (meta.category === 'markdown') {
        payload.textContent = decodeTextBuffer(buf);
      } else if (renderExt === '.csv' || renderExt === '.tsv') {
        payload.csvText = decodeTextBuffer(buf);
      } else {
        payload.base64 = buf.toString('base64');
      }

      return {
        content: [{ type: 'text', text: `Loaded ${meta.fileName}` }],
        structuredContent: payload,
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err.message }],
      };
    }
  }
);

// 3. App-only tool: edition & Open-Core capabilities
registerAppTool(
  server,
  'app_get_edition_info',
  {
    title: 'Get CitePane Edition Info',
    description: 'Returns CitePane edition (free/pro) and enabled extension capabilities.',
    inputSchema: z.object({}),
    _meta: { ui: { visibility: ['app'] } },
  },
  async () => {
    const edition = getEditionInfo();
    return {
      content: [{ type: 'text', text: `CitePane ${edition.edition}` }],
      structuredContent: edition,
    };
  }
);

// 4. App-only tool: conversation context
registerAppTool(
  server,
  'app_get_conversation',
  {
    title: 'Get Conversation Documents',
    description: 'Returns supported documents from a conversation and its default directory listing.',
    inputSchema: z.object({
      conversationId: z.string().optional(),
      workspaceDir: z.string().optional(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ conversationId, workspaceDir } = {}) => {
    const convCtx = await getConversationContext(conversationId, workspaceDir || '');
    const quickDirs = getQuickDirs(convCtx);
    const pinnedDirs = await readPinnedDirs();
    const recent = await readRecent();
    let listing = null;
    try {
      listing = await listDirectory(convCtx.defaultDirectory);
    } catch {
      listing = await listDirectory().catch(() => null);
    }
    return {
      content: [{ type: 'text', text: 'Conversation context loaded' }],
      structuredContent: {
        edition: getEditionInfo(),
        conversation: convCtx.conversation,
        conversations: convCtx.conversations,
        conversationDocs: convCtx.docs,
        transcriptMtimeMs: convCtx.transcriptMtimeMs,
        directory: listing?.directory || convCtx.defaultDirectory,
        listing,
        quickDirs,
        pinnedDirs,
        recent,
      },
    };
  }
);

// 5. App-only tool: poll updates
registerAppTool(
  server,
  'app_poll_updates',
  {
    title: 'Poll Directory, File & Conversation Updates',
    description: 'Checks for live file edits, new files in directory, or conversation updates.',
    inputSchema: z.object({
      filePath: z.string().optional(),
      directory: z.string().optional(),
      conversationId: z.string().optional(),
      knownMtimeMs: z.number().optional(),
      knownLatestMtimeMs: z.number().optional(),
      knownTranscriptMtimeMs: z.number().optional(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({
    filePath,
    directory,
    conversationId,
    knownMtimeMs = 0,
    knownLatestMtimeMs = 0,
    knownTranscriptMtimeMs = 0,
  } = {}) => {
    try {
      let fileModified = false;
      let currentMtimeMs = knownMtimeMs;

      if (filePath && fs.existsSync(filePath)) {
        const st = await fsp.stat(filePath);
        currentMtimeMs = Math.floor(st.mtimeMs);
        if (knownMtimeMs > 0 && currentMtimeMs > knownMtimeMs) {
          fileModified = true;
        }
      }

      const watchDir = directory || (filePath ? path.dirname(filePath) : '');
      let siblings = [];
      let newestFile = null;

      if (watchDir && fs.existsSync(watchDir)) {
        siblings = await buildSiblingTabs(filePath || path.join(watchDir, '_'));
        if (siblings.length > 0) {
          const top = siblings[0];
          const sameAsCurrent =
            filePath &&
            path.normalize(top.filePath).toLowerCase() ===
              path.normalize(filePath).toLowerCase();
          if (!sameAsCurrent && knownLatestMtimeMs > 0 && top.mtimeMs > knownLatestMtimeMs) {
            newestFile = top;
          }
        }
      }

      let conversationDocs = null;
      let transcriptMtimeMs = knownTranscriptMtimeMs;
      if (conversationId && UUID_RE.test(conversationId)) {
        const tPath = path.join(BRAIN_ROOT, conversationId, '.system_generated', 'logs', 'transcript.jsonl');
        if (fs.existsSync(tPath)) {
          const tStat = await fsp.stat(tPath);
          const curTMtime = Math.floor(tStat.mtimeMs);
          if (curTMtime > knownTranscriptMtimeMs) {
            const convCtx = await getConversationContext(conversationId);
            conversationDocs = convCtx.docs;
            transcriptMtimeMs = convCtx.transcriptMtimeMs;
          }
        }
      }

      return {
        content: [{ type: 'text', text: 'ok' }],
        structuredContent: {
          fileModified,
          currentMtimeMs,
          newestFile,
          latestMtimeMs: siblings[0]?.mtimeMs || knownLatestMtimeMs,
          siblings,
          conversationDocs,
          transcriptMtimeMs,
        },
      };
    } catch {
      return {
        content: [{ type: 'text', text: 'ok' }],
        structuredContent: { fileModified: false },
      };
    }
  }
);

// 6. App-only tool: list directory
registerAppTool(
  server,
  'app_list_dir',
  {
    title: 'List Directory',
    description: 'Lists folders and supported academic/Office documents inside a directory.',
    inputSchema: z.object({
      dirPath: z.string().optional(),
      showAll: z.boolean().optional(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ dirPath, showAll = false } = {}) => {
    try {
      const listing = await listDirectory(dirPath, { showAll });
      return {
        content: [{ type: 'text', text: `Listed ${listing.directory}` }],
        structuredContent: listing,
      };
    } catch (err) {
      return { isError: true, content: [{ type: 'text', text: err.message }] };
    }
  }
);

// 7. App-only tool: home data
registerAppTool(
  server,
  'app_get_home',
  {
    title: 'Get Home Data',
    description: 'Returns quick-access directories, edition metadata, and recent files.',
    inputSchema: z.object({}),
    _meta: { ui: { visibility: ['app'] } },
  },
  async () => {
    const convCtx = await getConversationContext();
    const quickDirs = getQuickDirs(convCtx);
    const pinnedDirs = await readPinnedDirs();
    const recent = await readRecent();
    const openTabs = await readOpenTabs();
    return {
      content: [{ type: 'text', text: 'Home loaded' }],
      structuredContent: {
        edition: getEditionInfo(),
        openTabs,
        conversation: convCtx.conversation,
        conversations: convCtx.conversations,
        conversationDocs: convCtx.docs,
        transcriptMtimeMs: convCtx.transcriptMtimeMs,
        defaultDirectory: convCtx.defaultDirectory,
        quickDirs,
        pinnedDirs,
        recent,
      },
    };
  }
);

// 8. App-only tool: open externally
registerAppTool(
  server,
  'app_open_external',
  {
    title: 'Open File Externally',
    description: 'Opens a local file in the OS default application.',
    inputSchema: z.object({ filePath: z.string() }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ filePath }) => {
    try {
      const meta = await getFileMeta(filePath);
      if (process.platform === 'win32') {
        spawn('cmd.exe', ['/c', 'start', '', meta.filePath], {
          detached: true,
          stdio: 'ignore',
          windowsHide: true,
        }).unref();
      } else if (process.platform === 'darwin') {
        spawn('open', [meta.filePath], { detached: true, stdio: 'ignore' }).unref();
      } else {
        spawn('xdg-open', [meta.filePath], { detached: true, stdio: 'ignore' }).unref();
      }
      return {
        content: [{ type: 'text', text: `Opened ${meta.fileName} externally` }],
        structuredContent: { ok: true },
      };
    } catch (err) {
      return { isError: true, content: [{ type: 'text', text: err.message }] };
    }
  }
);

// 9. App-only tool: reveal in explorer
registerAppTool(
  server,
  'app_reveal_in_explorer',
  {
    title: 'Reveal File in File Manager',
    description: 'Highlights the file in Windows Explorer / macOS Finder / Linux file manager.',
    inputSchema: z.object({ filePath: z.string() }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ filePath }) => {
    try {
      const meta = await getFileMeta(filePath);
      if (process.platform === 'win32') {
        spawn('explorer.exe', [`/select,${meta.filePath}`], {
          detached: true,
          stdio: 'ignore',
        }).unref();
      } else if (process.platform === 'darwin') {
        spawn('open', ['-R', meta.filePath], { detached: true, stdio: 'ignore' }).unref();
      } else {
        spawn('xdg-open', [path.dirname(meta.filePath)], {
          detached: true,
          stdio: 'ignore',
        }).unref();
      }
      return {
        content: [{ type: 'text', text: `Revealed ${meta.fileName}` }],
        structuredContent: { ok: true },
      };
    } catch (err) {
      return { isError: true, content: [{ type: 'text', text: err.message }] };
    }
  }
);

// 10. Model tool: read structured text (including page-range PDF extraction!)
server.registerTool(
  'read_document_text',
  {
    title: 'Read Document Text',
    description:
      'Extracts readable text from local PDF (.pdf, with optional startPage/endPage), Markdown (.md/.txt), Word (.docx/.doc), Excel (.xlsx/.xls/.csv), and PowerPoint (.pptx/.ppt) files.',
    inputSchema: z.object({
      filePath: z.string().describe('Absolute path to the local document.'),
      startPage: z
        .number()
        .int()
        .positive()
        .optional()
        .describe('Optional 1-indexed first page to extract (PDF only).'),
      endPage: z
        .number()
        .int()
        .positive()
        .optional()
        .describe('Optional 1-indexed last page to extract (PDF only).'),
      maxChars: z
        .number()
        .int()
        .positive()
        .optional()
        .describe('Optional max character limit (default 60000).'),
    }),
  },
  async ({ filePath, startPage, endPage, maxChars = 60000 }) => {
    try {
      const meta = await getFileMeta(filePath);
      const extracted = await extractDocumentText(meta, { startPage, endPage });
      const truncated = extracted.text.length > maxChars;
      const body = truncated
        ? `${extracted.text.slice(0, maxChars)}\n\n...[truncated at ${maxChars} chars, total ${extracted.text.length}]`
        : extracted.text;
      return {
        content: [{ type: 'text', text: body || '(Document is empty)' }],
        structuredContent: {
          fileName: meta.fileName,
          filePath: meta.filePath,
          format: extracted.format,
          pageCount: extracted.pageCount,
          pageRange: extracted.pageRange,
          sheets: extracted.sheets,
          slideCount: extracted.slideCount,
          truncated,
        },
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: `Failed to read document: ${err.message}` }],
      };
    }
  }
);

// 10b. App-only tool: on-demand offline PDF CMap & standard font loader (keeps UI HTML slim & CJK PDFs crisp!)
registerAppTool(
  server,
  'app_load_pdf_asset',
  {
    title: 'Load Offline PDF CMap or Standard Font',
    description: 'Serves bundled pdfjs-dist cmaps and standard fonts offline for CJK and legacy Type1 PDFs.',
    inputSchema: z.object({
      kind: z.enum(['cmap', 'font']),
      name: z.string(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ kind, name }) => {
    try {
      if (!SAFE_ASSET_NAME_RE.test(name) || name.includes('..')) {
        throw new Error(`Invalid PDF asset name: ${name}`);
      }
      const baseDir = kind === 'cmap' ? PDFJS_CMAPS_DIR : PDFJS_FONTS_DIR;
      const target = path.resolve(baseDir, name);
      if (!target.startsWith(path.resolve(baseDir))) {
        throw new Error('Asset path out of bounds');
      }
      const buf = await fsp.readFile(target);
      return {
        content: [{ type: 'text', text: `Loaded ${kind}/${name}` }],
        structuredContent: {
          name,
          kind,
          base64: buf.toString('base64'),
        },
      };
    } catch (err) {
      return { isError: true, content: [{ type: 'text', text: err.message }] };
    }
  }
);

// 10c. App-only tool: load built-in QuickStart Sample PDF for 3-second first-run onboarding
registerAppTool(
  server,
  'app_get_sample_pdf',
  {
    title: 'Load Built-in QuickStart Sample Paper',
    description: 'Loads CitePane built-in 2-page academic sample PDF for instant quote-to-prompt testing.',
    inputSchema: z.object({}),
    _meta: { ui: { visibility: ['app'] } },
  },
  async () => {
    try {
      const meta = await getFileMeta(SAMPLE_PDF_PATH);
      const buf = await fsp.readFile(meta.filePath);
      return {
        content: [{ type: 'text', text: `Loaded sample paper ${meta.fileName}` }],
        structuredContent: {
          filePath: meta.filePath,
          fileName: meta.fileName,
          ext: '.pdf',
          renderExt: '.pdf',
          category: 'pdf',
          size: meta.size,
          modifiedAt: meta.modifiedAt,
          mtimeMs: meta.mtimeMs,
          directory: path.dirname(meta.filePath),
          base64: buf.toString('base64'),
          isSample: true,
        },
      };
    } catch (err) {
      return { isError: true, content: [{ type: 'text', text: err.message }] };
    }
  }
);

// 11. App-only tool: locate local file by filename
registerAppTool(
  server,
  'app_locate_file',
  {
    title: 'Locate Local Document',
    description: 'Searches recent files, conversation docs, and common directories by filename.',
    inputSchema: z.object({ fileName: z.string() }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ fileName }) => {
    const target = path.basename(fileName || '').toLowerCase();
    if (!target) return { content: [{ type: 'text', text: 'not found' }], structuredContent: { filePath: '' } };

    const recent = await readRecent();
    for (const item of recent) {
      if (item.fileName?.toLowerCase() === target && fs.existsSync(item.filePath)) {
        return { content: [{ type: 'text', text: item.filePath }], structuredContent: { filePath: item.filePath } };
      }
    }

    const convs = await getConversationList();
    for (const c of convs.slice(0, 6)) {
      const ctx = await getConversationContext(c.id);
      for (const d of ctx.docs) {
        if (d.fileName?.toLowerCase() === target && fs.existsSync(d.filePath)) {
          return { content: [{ type: 'text', text: d.filePath }], structuredContent: { filePath: d.filePath } };
        }
      }
      if (ctx.projectRoot && fs.existsSync(ctx.projectRoot)) {
        const direct = path.join(ctx.projectRoot, fileName);
        if (fs.existsSync(direct)) {
          return { content: [{ type: 'text', text: direct }], structuredContent: { filePath: direct } };
        }
      }
    }

    for (const qd of getQuickDirs().slice(0, 4)) {
      const direct = path.join(qd.path, fileName);
      if (fs.existsSync(direct)) {
        return { content: [{ type: 'text', text: direct }], structuredContent: { filePath: direct } };
      }
    }

    return { content: [{ type: 'text', text: 'not found' }], structuredContent: { filePath: '' } };
  }
);

// 12. App-only tool: remove recent
registerAppTool(
  server,
  'app_remove_recent',
  {
    title: 'Remove Recent File',
    description: 'Removes one or all items from recent history.',
    inputSchema: z.object({ filePath: z.string().optional() }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ filePath } = {}) => {
    const recent = await removeRecent(filePath);
    return {
      content: [{ type: 'text', text: 'Updated recent list' }],
      structuredContent: { recent },
    };
  }
);

// 13. App-only tools: persistent cross-directory open document tabs
registerAppTool(
  server,
  'app_get_open_tabs',
  {
    title: 'Get Persistent Open Document Tabs',
    description: 'Returns previously opened cross-directory document tabs that still exist on disk.',
    inputSchema: z.object({}),
    _meta: { ui: { visibility: ['app'] } },
  },
  async () => {
    const tabs = await readOpenTabs();
    return {
      content: [{ type: 'text', text: `Loaded ${tabs.length} open tabs` }],
      structuredContent: { tabs },
    };
  }
);

registerAppTool(
  server,
  'app_save_open_tabs',
  {
    title: 'Save Persistent Open Document Tabs',
    description: 'Persists the user open cross-directory tabs and scroll/page positions across reloads.',
    inputSchema: z.object({
      tabs: z.array(z.any()).max(25),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ tabs }) => {
    const saved = await saveOpenTabs(tabs);
    return {
      content: [{ type: 'text', text: `Saved ${saved.length} tabs` }],
      structuredContent: { ok: true, tabs: saved },
    };
  }
);

// 14. App-only tools: persistent pinned / starred favorite directories
registerAppTool(
  server,
  'app_get_pinned_dirs',
  {
    title: 'Get Pinned Directories',
    description: 'Returns user-starred favorite folders persisted across sessions.',
    inputSchema: z.object({}),
    _meta: { ui: { visibility: ['app'] } },
  },
  async () => {
    const pinnedDirs = await readPinnedDirs();
    return {
      content: [{ type: 'text', text: `Loaded ${pinnedDirs.length} pinned dirs` }],
      structuredContent: { pinnedDirs },
    };
  }
);

registerAppTool(
  server,
  'app_save_pinned_dirs',
  {
    title: 'Save Pinned Directories',
    description: 'Persists user-starred favorite folders.',
    inputSchema: z.object({
      dirs: z.array(z.any()).max(25),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ dirs }) => {
    const pinnedDirs = await savePinnedDirs(dirs);
    return {
      content: [{ type: 'text', text: `Saved ${pinnedDirs.length} pinned dirs` }],
      structuredContent: { ok: true, pinnedDirs },
    };
  }
);

// Open-Core Pro extension hook
registerProExtensions(server, {
  dataDir: DATA_DIR,
  pluginRoot: PLUGIN_ROOT,
  getFileMeta,
  ensureDataDirs,
});

// UI Resource
registerAppResource(
  server,
  'CitePane UI',
  APP_URI,
  {
    description:
      'Interactive academic side-pane reader & context quoter for PDF, Markdown, Word, Excel, and PowerPoint.',
    mimeType: RESOURCE_MIME_TYPE,
    _meta: { ui: { prefersBorder: false } },
  },
  async () => {
    const html = await readAppHtml();
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: RESOURCE_MIME_TYPE,
          text: html,
          _meta: { ui: { prefersBorder: false } },
        },
      ],
    };
  }
);

const transport = new StdioServerTransport();
await server.connect(transport);

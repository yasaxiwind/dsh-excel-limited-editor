/**
 * dsh-excel-limited-editor — Host half.
 *
 * Serves the sidebar renderer's actions:
 *   POST /excel-edit/api/read  { sessionId, path }            -> workbook
 *   POST /excel-edit/api/save  { sessionId, path, expectedVersion, edits }
 *   POST /excel-edit/api/save-as { sessionId, path, expectedVersion, targetPath, edits }
 *   POST /excel-edit/api/pick-save-path { sessionId, path, suggestedName }
 *
 * Both actions are admitted by the Host's own Connection service (Host/Origin
 * fence + browser session cookie). A relative path resolves inside the Session
 * workspace only; an absolute path is the document the Sidebar opened outside
 * it. Cell mutation is delegated to the surgical xlsx sidecar; this module owns
 * version guards, atomicity hints, and the wire contract.
 */

import { spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync } from 'node:fs';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

/** Plugin identity for cordis rows. */
export const name = 'dsh-excel-limited-editor';

/** Routes, sessions for the workspace root, and the shared request admission. */
export const inject = ['webServer', 'sessions', 'connection', 'workingDirectory'];

const HERE = path.dirname(fileURLToPath(import.meta.url));
const PYTHON_SCRIPT = path.join(HERE, 'lib', 'xlsx_cells.py');
const API_PREFIX = '/excel-edit/api';
const MAX_BODY_BYTES = 4 * 1024 * 1024;
const MAX_FILE_BYTES = 128 * 1024 * 1024;
const MAX_EDITS = 5000;
const MAX_CELLS = 20000;
const PYTHON_TIMEOUT_MS = 60_000;

/** One client-visible failure with its HTTP status and stable code. */
class RequestError extends Error {
  constructor(status, code, message) {
    super(message);
    this.status = status;
    this.code = code;
  }
}

function sendJson(res, status, value) {
  const body = JSON.stringify(value);
  res.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'cache-control': 'no-store',
    'content-length': Buffer.byteLength(body),
  });
  res.end(body);
}

function requireString(value, field) {
  if (typeof value !== 'string' || value === '') {
    throw new RequestError(400, 'bad-request', `"${field}" must be a non-empty string`);
  }
  return value;
}

async function readJsonBody(req) {
  const chunks = [];
  let total = 0;
  for await (const chunk of req) {
    total += chunk.length;
    if (total > MAX_BODY_BYTES) {
      throw new RequestError(413, 'too-large', 'request body is too large');
    }
    chunks.push(chunk);
  }
  const text = Buffer.concat(chunks).toString('utf8');
  if (text.trim() === '') return {};
  try {
    const value = JSON.parse(text);
    if (value === null || typeof value !== 'object' || Array.isArray(value)) {
      throw new Error('not an object');
    }
    return value;
  } catch {
    throw new RequestError(400, 'bad-request', 'request body is not a JSON object');
  }
}

/** Candidate interpreters, most specific first. */
function pythonCandidates() {
  const candidates = [];
  if (typeof process.env.DSH_EXCEL_EDITOR_PYTHON === 'string' && process.env.DSH_EXCEL_EDITOR_PYTHON !== '') {
    candidates.push(process.env.DSH_EXCEL_EDITOR_PYTHON);
  }
  if (typeof process.env.DSH_HOME === 'string' && process.env.DSH_HOME !== '') {
    candidates.push(path.join(process.env.DSH_HOME, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', 'python.exe'));
  }
  candidates.push('python', 'python3');
  return candidates;
}

let resolvedPython;

function resolvePython() {
  if (resolvedPython !== undefined) return resolvedPython;
  for (const candidate of pythonCandidates()) {
    if (path.isAbsolute(candidate)) {
      if (existsSync(candidate)) {
        resolvedPython = candidate;
        return candidate;
      }
      continue;
    }
    resolvedPython = candidate;
    return candidate;
  }
  resolvedPython = 'python';
  return resolvedPython;
}

/**
 * Run one surgical xlsx command, feeding `stdinText` and parsing the JSON reply.
 * @param {string} command - read | save | save-as
 * @param {string} filePath - absolute workbook path
 * @param {string} [stdinText] - JSON payload for save/save-as
 */
export function runPython(command, filePath, stdinText) {
  return new Promise((resolve, reject) => {
    const child = spawn(resolvePython(), [PYTHON_SCRIPT, command, filePath], {
      windowsHide: true,
      env: { ...process.env, PYTHONUTF8: '1', PYTHONIOENCODING: 'utf-8' },
      stdio: ['pipe', 'pipe', 'pipe'],
    });
    const out = [];
    const err = [];
    let bytes = 0;
    let settled = false;
    const finish = (fn, value) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      fn(value);
    };
    const timer = setTimeout(() => {
      child.kill();
      finish(reject, new RequestError(504, 'timeout', 'document operation timed out'));
    }, PYTHON_TIMEOUT_MS);
    child.on('error', (error) => {
      finish(reject, new RequestError(500, 'python-missing',
        `cannot start the python interpreter (${error.message}); set DSH_EXCEL_EDITOR_PYTHON to a Python 3 interpreter`));
    });
    child.stdout.on('data', (chunk) => {
      bytes += chunk.length;
      if (bytes > 64 * 1024 * 1024) {
        child.kill();
        finish(reject, new RequestError(500, 'too-large', 'document preview is too large'));
        return;
      }
      out.push(chunk);
    });
    child.stderr.on('data', (chunk) => {
      if (err.length < 64) err.push(chunk);
    });
    child.on('close', (code) => {
      const stdout = Buffer.concat(out).toString('utf8').trim();
      const stderr = Buffer.concat(err).toString('utf8').trim();
      let parsed;
      try {
        parsed = JSON.parse(stdout);
      } catch {
        finish(reject, new RequestError(500, 'python-failed',
          `the xlsx reader did not answer (exit ${code})${stderr === '' ? '' : `: ${stderr.slice(0, 300)}`}`));
        return;
      }
      if (parsed.ok === true) {
        finish(resolve, parsed);
        return;
      }
      const error = parsed.error ?? {};
      const message = typeof error.message === 'string' ? error.message : 'workbook operation failed';
      const status = error.code === 'refused' ? 422
        : error.code === 'control-character' ? 422
          : error.code === 'invalid-number' ? 422
            : error.code === 'empty-cell' ? 422
              : error.code === 'formula' ? 422
                : error.code === 'merged-cell' ? 422
                  : error.code === 'rich-text' ? 422
                    : error.code === 'date-cell' ? 422
                      : error.code === 'unsupported-type' ? 422
                        : error.code === 'sheet-protected' ? 422
                          : error.code === 'outside-view' ? 422
                          : error.code === 'structural-change' ? 422
                            : error.code === 'stale-block' ? 409
                              : error.code === 'file-locked' ? 423
                                : error.code === 'not-found' ? 404
                                  : error.code === 'target-exists' ? 409
                                    : error.code === 'same-path' ? 400
                                      : 500;
      finish(reject, new RequestError(status, typeof error.code === 'string' ? error.code : 'python-error', message));
    });
    // A child that exits before reading stdin makes the write fail with EPIPE.
    // Without a listener Node raises it as an uncaught exception and DSH's
    // fail-loud handler exits the whole Host; `close` already reports the real
    // failure, so the write error itself only needs to be absorbed here.
    child.stdin.on('error', () => {});
    try {
      child.stdin.end(stdinText ?? '', 'utf8');
    } catch {
      // The stream may already be destroyed; `close` still settles the request.
    }
  });
}

/** The Session's authoritative workspace directory. */
export async function sessionCwdOf(ctx, sessionId) {
  const sessions = ctx.get('sessions');
  if (sessions !== undefined && typeof sessions.get === 'function') {
    const session = sessions.get(sessionId);
    if (session === undefined) {
      throw new RequestError(400, 'unknown-session', 'no session with this id');
    }
    const workingDirectory = ctx.get('workingDirectory');
    const cwd = workingDirectory?.get?.(session) ?? session.header?.cwd;
    if (typeof cwd === 'string' && cwd !== '') return cwd;
  }
  const fallback = ctx.get('workingDirectory')?.defaultDirectory;
  if (typeof fallback === 'string' && fallback !== '') return fallback;
  throw new RequestError(400, 'no-workspace', 'this session has no workspace directory');
}

/**
 * Resolve the document path a renderer asked for.
 *
 * A relative path stays inside the Session workspace and a `..` escape is
 * refused. An absolute path is taken as given: the Sidebar preview can open a
 * file outside the workspace through a Session-scoped absolute address, and the
 * editor is expected to edit exactly that file. Either way only an existing
 * regular `.xlsx` passes, and the editor never creates, moves or deletes any
 * other file (Save As writes the copy the user chooses).
 * @param {string} cwd - the Session workspace root.
 * @param {string} requested - workspace-relative or absolute path from the client.
 * @returns {string} the absolute path to edit.
 */
export function resolveTarget(cwd, requested) {
  const normalized = requested.replace(/\\/g, '/');
  if (!/\.xlsx$/iu.test(normalized)) {
    throw new RequestError(415, 'unsupported-type', 'only .xlsx files can be edited here');
  }
  if (path.isAbsolute(normalized)) {
    return path.resolve(normalized);
  }
  const absolute = path.resolve(cwd, normalized);
  const root = path.resolve(cwd);
  const fold = value => (process.platform === 'win32' ? value.toLowerCase() : value);
  const inside = fold(absolute) === fold(root) || fold(absolute).startsWith(`${fold(root)}${path.sep}`);
  if (!inside) {
    throw new RequestError(403, 'outside-workspace', 'a relative path must stay inside this session workspace');
  }
  return absolute;
}

/** Content identity used to detect a file changed outside the editor. */
async function versionOf(target) {
  const data = await fs.readFile(target);
  return `sha256:${createHash('sha256').update(data).digest('hex')}`;
}

function sanitizeEdits(value) {
  if (!Array.isArray(value)) {
    throw new RequestError(400, 'bad-request', '"edits" must be an array');
  }
  if (value.length > MAX_EDITS) {
    throw new RequestError(413, 'too-many-edits', `at most ${MAX_EDITS} edits per save`);
  }
  const edits = [];
  for (const item of value) {
    if (item === null || typeof item !== 'object') continue;
    const sheet = item.sheet;
    const ref = item.ref;
    const text = item.text;
    const kind = item.kind === 'number' ? 'number' : 'text';
    if (typeof sheet !== 'string' || sheet === '') continue;
    if (typeof ref !== 'string' || ref === '') continue;
    if (typeof text !== 'string') continue;
    edits.push({ sheet, ref: ref.toUpperCase(), text, kind });
  }
  return edits;
}

async function resolveDocument(ctx, body) {
  const sessionId = requireString(body.sessionId, 'sessionId');
  const requested = requireString(body.path, 'path');
  const cwd = await sessionCwdOf(ctx, sessionId);
  const target = resolveTarget(cwd, requested);
  let info;
  try {
    info = await fs.stat(target);
  } catch {
    throw new RequestError(404, 'not-found', 'the file does not exist');
  }
  if (!info.isFile()) throw new RequestError(400, 'not-a-file', 'the path is not a regular file');
  if (info.size > MAX_FILE_BYTES) {
    throw new RequestError(413, 'too-large', 'the document is larger than this editor supports');
  }
  return target;
}

async function handleRead(ctx, body) {
  const target = await resolveDocument(ctx, body);
  const version = await versionOf(target);
  const result = await runPython('read', target);
  if ((result.stats?.cells ?? 0) > MAX_CELLS) {
    throw new RequestError(413, 'too-many-cells', `the workbook has more than ${MAX_CELLS} visible cells`);
  }
  return {
    ok: true,
    version,
    workbook: result.workbook,
    stats: result.stats,
    limits: result.limits,
    absolutePath: target,
  };
}

/**
 * Resolve the Save As target: relative paths are taken from the source
 * directory, absolute paths are used as given. The target must be a `.xlsx`
 * different from the source.
 */
function resolveCopyPath(source, requested) {
  const normalized = requested.trim().replace(/\\/g, '/');
  if (normalized === '') throw new RequestError(400, 'bad-request', '"targetPath" must not be empty');
  const absolute = path.isAbsolute(normalized) ? path.resolve(normalized) : path.resolve(path.dirname(source), normalized);
  if (!/\.xlsx$/iu.test(absolute)) {
    throw new RequestError(415, 'unsupported-type', 'the target must be a .xlsx file');
  }
  const fold = value => (process.platform === 'win32' ? value.toLowerCase() : value);
  if (fold(absolute) === fold(source)) {
    throw new RequestError(400, 'same-path', 'the target must differ from the source document');
  }
  return absolute;
}

/** PowerShell script that shows a native Save As dialog and prints the choice. */
const SAVE_DIALOG_SCRIPT = `
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$dialog = New-Object System.Windows.Forms.SaveFileDialog
$dialog.Title = $env:EXCEL_EDITOR_TITLE
$dialog.Filter = 'Excel workbooks (*.xlsx)|*.xlsx'
$dialog.DefaultExt = 'xlsx'
$dialog.AddExtension = $true
$dialog.OverwritePrompt = $true
$dialog.ShowHelp = $false
if ($env:EXCEL_EDITOR_INITIAL_DIR) { $dialog.InitialDirectory = $env:EXCEL_EDITOR_INITIAL_DIR }
if ($env:EXCEL_EDITOR_NAME) { $dialog.FileName = $env:EXCEL_EDITOR_NAME }
$result = $dialog.ShowDialog()
if ($result -eq [System.Windows.Forms.DialogResult]::OK) { [Console]::Out.WriteLine($dialog.FileName) }
`;

const MAX_DIALOG_MS = 10 * 60 * 1000;

/**
 * Open the Windows Save As dialog; resolves to the chosen path, or null when
 * the user cancels.
 * @param {string} initialDirectory - folder shown first.
 * @param {string} suggestedName - default file name.
 * @param {string} title - dialog title.
 */
function showSaveDialog(initialDirectory, suggestedName, title) {
  return new Promise((resolve, reject) => {
    let child;
    try {
      child = spawn('powershell.exe', ['-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-Command', SAVE_DIALOG_SCRIPT], {
        env: {
          ...process.env,
          EXCEL_EDITOR_INITIAL_DIR: initialDirectory,
          EXCEL_EDITOR_NAME: suggestedName,
          EXCEL_EDITOR_TITLE: title,
        },
        windowsHide: false,
      });
    } catch (error) {
      reject(new RequestError(500, 'dialog-unavailable', `cannot start the save dialog: ${error.message}`));
      return;
    }
    let stdout = '';
    let stderr = '';
    child.stdout.setEncoding('utf8');
    child.stderr.setEncoding('utf8');
    child.stdout.on('data', chunk => { stdout += chunk; });
    child.stderr.on('data', chunk => { stderr += chunk; });
    const timer = setTimeout(() => {
      child.kill();
      reject(new RequestError(504, 'dialog-timeout', 'the save dialog did not close in time'));
    }, MAX_DIALOG_MS);
    child.on('error', error => {
      clearTimeout(timer);
      reject(new RequestError(500, 'dialog-unavailable', `cannot open the save dialog: ${error.message}`));
    });
    child.on('close', code => {
      clearTimeout(timer);
      if (code !== 0) {
        const detail = stderr.trim().split(/\r?\n/u).filter(Boolean).slice(-1)[0] || `exit code ${code}`;
        reject(new RequestError(500, 'dialog-unavailable', `cannot open the save dialog: ${detail}`));
        return;
      }
      const line = stdout.split(/\r?\n/u).map(value => value.trim()).filter(Boolean).pop();
      resolve(line ?? null);
    });
  });
}

/** Documents with a save in flight; one write per file at a time. */
const savingDocuments = new Set();
/** Whether the native Save As dialog is already open. */
let saveDialogOpen = false;

async function handlePickSavePath(ctx, body) {
  if (process.platform !== 'win32') {
    throw new RequestError(501, 'dialog-unavailable', 'the native save dialog is only available on Windows');
  }
  const source = await resolveDocument(ctx, body);
  const rawName = typeof body.suggestedName === 'string' ? body.suggestedName.trim() : '';
  const suggestedName = rawName !== ''
    ? path.basename(rawName)
    : `${path.basename(source, path.extname(source))} (copy).xlsx`;
  const title = typeof body.title === 'string' && body.title.trim() !== ''
    ? body.title.trim().slice(0, 80)
    : 'Save a copy';
  if (saveDialogOpen) {
    throw new RequestError(409, 'dialog-busy', 'the save dialog is already open');
  }
  saveDialogOpen = true;
  try {
    const chosen = await showSaveDialog(path.dirname(source), suggestedName, title);
    if (chosen === null) return { ok: true, canceled: true };
    return { ok: true, targetPath: resolveCopyPath(source, chosen) };
  } finally {
    saveDialogOpen = false;
  }
}

async function handleSave(ctx, body) {
  const target = await resolveDocument(ctx, body);
  if (savingDocuments.has(target)) {
    throw new RequestError(409, 'save-busy', 'another save is already running for this document');
  }
  savingDocuments.add(target);
  try {
    const expected = requireString(body.expectedVersion, 'expectedVersion');
    const current = await versionOf(target);
    if (current !== expected) {
      throw new RequestError(409, 'conflict', 'the file changed on disk; reload before saving');
    }
    const edits = sanitizeEdits(body.edits);
    if (edits.length === 0) {
      return { ok: true, applied: [], changed: [], version: current };
    }
    const result = await runPython('save', target, JSON.stringify({ edits }));
    const version = await versionOf(target);
    return { ok: true, applied: result.applied ?? [], changed: result.changed ?? [], version };
  } finally {
    savingDocuments.delete(target);
  }
}

async function handleSaveAs(ctx, body) {
  const source = await resolveDocument(ctx, body);
  const target = resolveCopyPath(source, requireString(body.targetPath, 'targetPath'));
  const expected = requireString(body.expectedVersion, 'expectedVersion');
  const current = await versionOf(source);
  if (current !== expected) {
    throw new RequestError(409, 'conflict', 'the file changed on disk; reload before saving');
  }
  try {
    await fs.stat(target);
    if (body.overwrite !== true) {
      throw new RequestError(409, 'target-exists', 'the target file already exists');
    }
  } catch (error) {
    if (error instanceof RequestError) throw error;
  }
  let directory;
  try {
    directory = await fs.stat(path.dirname(target));
  } catch {
    throw new RequestError(400, 'target-missing', 'the target directory does not exist');
  }
  if (!directory.isDirectory()) {
    throw new RequestError(400, 'target-missing', 'the target directory does not exist');
  }
  const edits = sanitizeEdits(body.edits);
  const result = await runPython('save-as', source, JSON.stringify({
    target,
    edits,
    overwrite: body.overwrite === true,
  }));
  return {
    ok: true,
    target: result.target ?? target,
    applied: result.applied ?? [],
    changed: result.changed ?? [],
  };
}

function createHandler(ctx) {
  return async (req, res) => {
    try {
      const pathname = new URL(req.url ?? '/', 'http://dsh.internal').pathname;
      const rejection = ctx.connection.requestRejection(req);
      if (rejection !== undefined) {
        res.writeHead(rejection, { 'content-type': 'text/plain; charset=utf-8', 'cache-control': 'no-store' });
        res.end(rejection === 401 ? 'unauthorized' : 'forbidden');
        return;
      }
      if (req.method !== 'POST') {
        res.writeHead(405, { allow: 'POST', 'cache-control': 'no-store' });
        res.end();
        return;
      }
      const action = pathname === `${API_PREFIX}/read` ? 'read'
        : pathname === `${API_PREFIX}/save` ? 'save'
          : pathname === `${API_PREFIX}/save-as` ? 'save-as'
            : pathname === `${API_PREFIX}/pick-save-path` ? 'pick-save-path'
              : undefined;
      if (action === undefined) {
        sendJson(res, 404, { ok: false, error: { code: 'not-found', message: 'unknown action' } });
        return;
      }
      const body = await readJsonBody(req);
      const result = action === 'read' ? await handleRead(ctx, body)
        : action === 'save-as' ? await handleSaveAs(ctx, body)
          : action === 'pick-save-path' ? await handlePickSavePath(ctx, body)
            : await handleSave(ctx, body);
      sendJson(res, 200, result);
    } catch (error) {
      const status = error instanceof RequestError ? error.status : 500;
      const code = error instanceof RequestError ? error.code : 'internal';
      const message = error instanceof Error ? error.message : String(error);
      if (status === 500) ctx.logger?.warn?.('excel-limited-editor: %s', message);
      sendJson(res, status, { ok: false, error: { code, message } });
    }
  };
}

/**
 * Register the actions under one prefix route.
 * @param {object} ctx - Host plugin context.
 */
export function apply(ctx) {
  ctx.effect(
    () => ctx.webServer.register({ kind: 'prefix', path: API_PREFIX, handler: createHandler(ctx) }),
    'excel-limited-editor: api routes',
  );
}

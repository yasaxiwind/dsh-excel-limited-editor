#!/usr/bin/env node
/**
 * Verify the package is release-ready: metadata, version consistency, BOM-free
 * text, an exact packed-file allowlist, and a scan for secrets or local paths.
 *
 * Exit code 0 means every check passed; 1 lists every failure.
 */
import { execSync } from 'node:child_process';
import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs';
import { join, relative, sep } from 'node:path';

const root = process.cwd();
const failures = [];
const warnings = [];

const fail = message => failures.push(message);
const warn = message => warnings.push(message);
const check = (condition, message) => { if (!condition) fail(message); };
const rel = absolute => relative(root, absolute).split(sep).join('/');

const readJson = file => JSON.parse(readFileSync(join(root, file), 'utf8'));

// ---------------------------------------------------------------- metadata
const pkg = readJson('package.json');

check(pkg.name === 'dsh-excel-limited-editor', 'package name must be dsh-excel-limited-editor');
check(/^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/u.test(String(pkg.version)),
  `package version must be semver, got ${String(pkg.version)}`);
check(pkg.type === 'module', 'package must be type: module');
check(pkg.license === 'MIT', 'license must be MIT');
check(typeof pkg.description === 'string' && pkg.description.length > 20, 'description must be a real one-liner');
check(Array.isArray(pkg.keywords) && pkg.keywords.includes('dsh-plugin'), 'keywords must include dsh-plugin');
check(pkg.engines && typeof pkg.engines.dsh === 'string', 'engines.dsh is required');
check(pkg.publishConfig && pkg.publishConfig.access === 'public', 'publishConfig.access must be public');
check(pkg.dsh && pkg.dsh.bundle && pkg.dsh.bundle.patch === './cordis.patch.yml', 'dsh.bundle.patch must point at cordis.patch.yml');
check(pkg.dsh && pkg.dsh.client && pkg.dsh.client.platform === 'web', 'dsh.client.platform must be web');
check(Array.isArray(pkg.dsh?.client?.inject) && pkg.dsh.client.inject.includes('@deepseek-ai/dsh-client-ui-sidebar-documentpreview'),
  'dsh.client.inject must list the document preview package');
check(Array.isArray(pkg.files) && pkg.files.length > 0, 'files whitelist is required');

if (!pkg.repository || typeof pkg.repository.url !== 'string') {
  warn('repository.url is missing: the awesome-dsh-plugin npm mapping needs it (blocked until the GitHub repo is known)');
}
if (!pkg.author) warn('author is missing from package.json');

// --------------------------------------------------------------- exports
for (const [key, target] of Object.entries(pkg.exports ?? {})) {
  if (typeof target !== 'string' || target.includes('*')) continue;
  check(existsSync(join(root, target)), `exports["${key}"] points at a missing file: ${target}`);
}

// ------------------------------------------------- runtime files present
const required = [
  'index.js',
  'client.js',
  'cordis.patch.yml',
  'package.json',
  'README.md',
  'LICENSE',
  'CHANGELOG.md',
  'SECURITY.md',
  'icon.svg',
  'lib/xlsx_cells.py',
  'locale/en.json',
  'locale/zh.json',
  'docs/DETAIL.md',
  'market/index.json',
];
for (const file of required) check(existsSync(join(root, file)), `missing required file: ${file}`);

// ------------------------------------------------------- client and patch
const client = readFileSync(join(root, 'client.js'), 'utf8');
check(client.includes('window.__ModuleLoader__.load('), 'client.js must register a ModuleLoader module');
check(client.includes(`id: '${pkg.name}'`), `client.js module id must equal the package name (${pkg.name})`);
check(client.includes('documentPreviews.register('), 'client.js must register a document renderer');
check(client.includes('ctx.slots.register('), 'client.js must register the renderer body');

const patch = readFileSync(join(root, 'cordis.patch.yml'), 'utf8');
check(patch.includes(`'${pkg.name}'`), 'cordis.patch.yml must insert the package by name');

const host = readFileSync(join(root, 'index.js'), 'utf8');
check(/export function apply\(/.test(host), 'index.js must export apply()');
check(host.includes('webServer.register('), 'index.js must register its HTTP actions');

// ------------------------------------------------------------- locales
for (const locale of ['en', 'zh']) {
  const dictionary = readJson(`locale/${locale}.json`);
  check(dictionary.meta && typeof dictionary.meta.title === 'string' && dictionary.meta.title !== '',
    `locale/${locale}.json needs meta.title`);
  check(dictionary.meta && typeof dictionary.meta.description === 'string' && dictionary.meta.description.length > 20,
    `locale/${locale}.json needs meta.description`);
  if (dictionary.meta?.detail) {
    check(existsSync(join(root, dictionary.meta.detail)), `locale/${locale}.json meta.detail is missing: ${dictionary.meta.detail}`);
  }
}

// ------------------------------------------------------------------ icon
const iconBytes = readFileSync(join(root, 'icon.svg'));
check(iconBytes.toString('utf8').includes('<svg'), 'icon.svg must be SVG markup');
check(iconBytes.byteLength < 256 * 1024, 'icon.svg must stay under 256 KiB');

// ------------------------------------------------------- version lockstep
const changelog = readFileSync(join(root, 'CHANGELOG.md'), 'utf8');
check(changelog.includes(`## ${pkg.version}`), `CHANGELOG.md needs a "## ${pkg.version}" entry`);

const verification = readFileSync(join(root, 'VERIFICATION.md'), 'utf8');
check(verification.includes(pkg.version), `VERIFICATION.md must record version ${pkg.version}`);

const market = readJson('market/index.json');
check(market.format === 1, 'market/index.json format must be 1');
check(market.plugins?.[0]?.name === pkg.name, 'market/index.json must name the package');
check(market.plugins?.[0]?.versions?.[0]?.version === pkg.version, 'market/index.json version must match package.json');
check(typeof market.plugins?.[0]?.icon === 'string' && market.plugins[0].icon.startsWith('data:image/svg+xml;base64,'),
  'market/index.json needs the inline SVG icon');

// -------------------------------------------------- packed-file allowlist
const ALLOWED = new Set([
  'package.json',
  'VERIFICATION.md',
  'index.js',
  'client.js',
  'cordis.patch.yml',
  'README.md',
  'LICENSE',
  'CHANGELOG.md',
  'SECURITY.md',
  'icon.svg',
  'lib/xlsx_cells.py',
  'locale/en.json',
  'locale/zh.json',
  'docs/DETAIL.md',
  'docs/DSH-0.3-COMPATIBILITY.md',
  'market/index.json',
]);

function expand(entry) {
  if (entry.includes('*')) {
    const directory = entry.slice(0, entry.lastIndexOf('/'));
    const suffix = entry.slice(entry.lastIndexOf('/') + 1).replace('*', '');
    if (!existsSync(join(root, directory))) return [];
    return readdirSync(join(root, directory))
      .filter(name => name.endsWith(suffix))
      .map(name => `${directory}/${name}`);
  }
  const absolute = join(root, entry);
  if (!existsSync(absolute)) return [];
  if (statSync(absolute).isDirectory()) {
    const out = [];
    for (const name of readdirSync(absolute)) {
      const child = join(absolute, name);
      if (statSync(child).isDirectory()) {
        if (name === '__pycache__' || name === '.venv') continue;
        out.push(...readdirSync(child).filter(inner => !inner.endsWith('.pyc')).map(inner => `${entry}/${name}/${inner}`));
      } else if (!name.endsWith('.pyc')) {
        out.push(`${entry}/${name}`);
      }
    }
    return out;
  }
  return [entry];
}

const packed = new Set(['package.json', ...pkg.files.flatMap(expand)]);
for (const file of packed) {
  if (!ALLOWED.has(file)) fail(`unexpected packed file: ${file} (add it to the allowlist only when it must ship)`);
}
for (const file of ALLOWED) {
  if (!packed.has(file)) fail(`allowlisted file is not packed: ${file}`);
}

// ------------------------------------------------- BOM and secret scan
const TEXT_SUFFIX = /\.(json|js|mjs|yml|yaml|md|py|svg|txt)$/;
const SECRETS = [
  /npm_[A-Za-z0-9]{20,}/,
  /ghp_[A-Za-z0-9]{20,}/,
  /github_pat_[A-Za-z0-9_]{20,}/,
  /sk-[A-Za-z0-9]{20,}/,
  /AKIA[0-9A-Z]{16}/,
  /-----BEGIN [A-Z ]*PRIVATE KEY-----/,
  /C:\\Users\\[^\\\s]+/,
  /D:\\[A-Za-z][^\\\s]*/,
  /\/Users\/[^/\s]+/,
  /\/home\/[^/\s]+/,
];
const scanned = new Set([...packed, 'VERIFICATION.md', 'RELEASE.md', '.gitignore']);
for (const file of scanned) {
  if (!existsSync(join(root, file))) continue;
  const data = readFileSync(join(root, file));
  if (data[0] === 0xef && data[1] === 0xbb && data[2] === 0xbf) {
    fail(`${file} starts with a UTF-8 BOM`);
    continue;
  }
  if (!TEXT_SUFFIX.test(file)) continue;
  const text = data.toString('utf8');
  for (const pattern of SECRETS) {
    if (pattern.test(text)) fail(`${file} matches a forbidden pattern: ${pattern}`);
  }
}

// ---------------------------------------------------------------- report
for (const message of warnings) console.warn(`warning: ${message}`);
if (failures.length > 0) {
  console.error(`verify-package: ${failures.length} failure(s)`);
  for (const message of failures) console.error(`  - ${message}`);
  process.exit(1);
}
console.log(`verify-package: ok 鈥?${packed.size} packed files, version ${pkg.version}`);

// A final cross-check with the real packer when npm can answer.
try {
  const output = execSync('npm pack --dry-run --json --silent', {
    cwd: root,
    encoding: 'utf8',
    stdio: ['ignore', 'pipe', 'ignore'],
    timeout: 120_000,
  });
  const parsed = JSON.parse(output);
  const listed = parsed[0]?.files?.map(entry => entry.path).sort() ?? [];
  const expected = [...packed].sort();
  if (JSON.stringify(listed) !== JSON.stringify(expected)) {
    console.error('verify-package: npm pack lists a different file set');
    console.error('  npm :', JSON.stringify(listed));
    console.error('  want:', JSON.stringify(expected));
    process.exit(1);
  }
  console.log(`verify-package: npm pack agrees (${listed.length} files)`);
} catch (error) {
  console.warn(`warning: npm pack cross-check unavailable (${error.message.split('\n')[0]})`);
}

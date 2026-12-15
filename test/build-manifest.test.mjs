import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildManifest, validateBaseUrl } from '../tools/build-manifest.mjs';

const root = fileURLToPath(new URL('..', import.meta.url));
const template = await readFile(new URL('../manifest.template.xml', import.meta.url), 'utf8');
const testing = { allowReservedForTests: true };
const ok = input => validateBaseUrl(input, testing);
const build = (tpl, base) => buildManifest(tpl, base, testing);
const files = ['icons/64.png', 'icons/128.png', 'taskpane.html', 'icons/16.png', 'icons/32.png', 'icons/80.png', 'commands.html', 'taskpane.html'];

test('HTTPS-Basis wird als Ordner normalisiert', () => {
  assert.equal(ok('https://addins.example.com/produktantwort/'), 'https://addins.example.com/produktantwort/');
  assert.equal(ok('https://addins.example.com/produktantwort'), 'https://addins.example.com/produktantwort/');
  assert.equal(ok('https://Addins.Example.COM'), 'https://addins.example.com/');
  assert.equal(ok('https://addins.example.com:443/a/b-c_d.e~f/'), 'https://addins.example.com/a/b-c_d.e~f/');
  assert.equal(ok('https://addins.example.com:8443/pilot'), 'https://addins.example.com:8443/pilot/');
});

test('localhost, IP-Loopback, IP-Adressen und ungültige Eingaben werden abgelehnt', () => {
  for (const input of [undefined, '', ' https://addins.example.com/', 'https://addins.example.com/ ', 'http://addins.example.com/',
    'HTTP://addins.example.com/', 'ftp://addins.example.com/', 'javascript:alert(1)', '//addins.example.com/', 'addins.example.com/',
    'https://localhost/', 'https://LOCALHOST:3000/', 'https://localhost:3000/', 'https://pilot.localhost/', 'https://localhost./',
    'https://127.0.0.1/', 'https://127.1/', 'https://0x7f000001/', 'https://2130706433/', 'https://[::1]/', 'https://[::ffff:127.0.0.1]/',
    'https://10.0.0.5/', 'https://[2001:db8::1]/', 'https://intranet/', 'https://-bad.example.com/', 'https://bad_host.example.com/',
    'https://user:pw@addins.example.com/', 'https://addins.example.com/?a=1', 'https://addins.example.com/#x',
    'https://addins.example.com/a/../b/', 'https://addins.example.com/./a/', 'https://addins.example.com/%2e%2e/',
    'https://addins.example.com/a//b/', 'https://addins.example.com\\a\\', 'https://addins.example.com/a b/',
    'https://ädd.example.com/', 'https://addins.example.com/taskpane.html', 'https://addins.example.com/manifest.xml',
    'https://addins.example.com/{{BASE_URL}}', 'https://addins.example.com/a"b/', 'https://addins.example.com/a&b/',
    `https://addins.example.com/${'a'.repeat(1100)}/`]) {
    assert.throws(() => ok(input), Error, String(input));
  }
});

test('reservierte Beispiel- und lokale Domains sind ohne Testschalter verboten', () => {
  for (const input of ['https://addins.example.com/', 'https://example.org/', 'https://pilot.test/', 'https://mac.local/',
    'https://srv.internal/', 'https://x.invalid/', 'https://router.home.arpa/']) {
    assert.throws(() => validateBaseUrl(input), /Reservierter|localhost/u, input);
  }
});

test('Manifest ersetzt alle Icon-, Befehls- und Aufgabenbereich-URLs und behält Identität und Berechtigung', () => {
  const base = ok('https://addins.example.com/outlook/produktantwort');
  const { manifest, urls } = build(template, base);
  assert.deepEqual(urls, files.map(file => base + file));
  assert.equal(manifest, template.split('{{BASE_URL}}').join(base));
  assert.match(manifest, /<Id>7f2df0ed-3e4d-4413-8df6-91ab14b89541<\/Id>/u);
  assert.match(manifest, /<Version>1\.0\.0\.2<\/Version>/u);
  assert.match(manifest, /<Permissions>ReadItem<\/Permissions>/u);
  assert.doesNotMatch(manifest, /localhost|\{\{|ReadWrite/u);
  assert.throws(() => build(template.replace('{{BASE_URL}}commands.html', 'https://other.example.com/commands.html'), base), /Platzhalter|HTTPS/u);
  assert.throws(() => build(template, 'https://addins.example.com/../'), Error, 'nur validierte Basis verwenden');
  assert.throws(() => build(template, 'https://addins.example.com/x'), /normalisiert/u);
  assert.throws(() => buildManifest(template, base), /Reservierter/u);
});

test('erzeugtes Manifest besteht die XML-Prüfung', async t => {
  if (spawnSync('python3', ['--version']).status !== 0) return t.skip('python3 nicht verfügbar');
  const dir = await mkdtemp(join(root, '.pruefung-'));
  try {
    const file = join(dir, 'manifest.xml');
    await writeFile(file, build(template, ok('https://addins.example.com/produktantwort/')).manifest);
    const output = execFileSync('python3', [join(root, 'test/check_manifest.py'), file], { encoding: 'utf8' });
    assert.match(output, /^OK \(https:\/\/addins\.example\.com\/produktantwort\/\)/u);
    await writeFile(file, build(template, ok('https://addins.example.com/produktantwort/')).manifest.replace('/commands.html', '/fehlt.html'));
    assert.notEqual(spawnSync('python3', [join(root, 'test/check_manifest.py'), file]).status, 0);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('Kommandozeile schreibt bei localhost, IP oder Platzhalterdomain kein Manifest', async () => {
  const existing = join(root, 'dist/manifest.xml');
  const before = await readFile(existing, 'utf8').catch(() => null);
  for (const input of ['https://localhost:3000/', 'https://127.0.0.1/', 'https://[::1]/', 'https://addins.example.com/', 'http://x.y.de/']) {
    const run = spawnSync(process.execPath, [join(root, 'tools/build-manifest.mjs'), input], { encoding: 'utf8' });
    assert.equal(run.status, 1, input);
    assert.match(run.stderr, /FEHLER: .*\nEs wurde kein Manifest geschrieben/u);
  }
  assert.equal(spawnSync(process.execPath, [join(root, 'tools/build-manifest.mjs')]).status, 2);
  assert.equal(await readFile(existing, 'utf8').catch(() => null), before, 'dist/manifest.xml darf nicht verändert werden');
});

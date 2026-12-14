// Erzeugt offline dist/manifest.xml aus manifest.template.xml und der freigegebenen HTTPS-Basis-URL.
// Kein Netzwerkzugriff, keine Installation, kein Upload.
import { readFile, writeFile, mkdir, access } from 'node:fs/promises';
import { isIP } from 'node:net';
import { fileURLToPath } from 'node:url';

const ROOT = new URL('..', import.meta.url);
const PLACEHOLDER = '{{BASE_URL}}';
const EXPECTED_FILES = ['icons/64.png', 'icons/128.png', 'taskpane.html', 'icons/16.png', 'icons/32.png', 'icons/80.png', 'commands.html', 'taskpane.html'];
const RESERVED_SUFFIXES = ['localhost', 'local', 'localdomain', 'internal', 'test', 'example', 'invalid', 'onion', 'home.arpa',
  'example.com', 'example.net', 'example.org'];
const FILE_LIKE = /\.(?:html?|xml|mjs|js|css|png|json)$/iu;

export function validateBaseUrl(input, { allowReservedForTests = false } = {}) {
  if (typeof input !== 'string' || input.length === 0) throw new Error('Keine Basis-URL angegeben.');
  if (input.length > 1024) throw new Error('Basis-URL ist zu lang.');
  if (!/^[\x21-\x7e]+$/u.test(input)) throw new Error('Basis-URL enthält Leer-, Steuer- oder Nicht-ASCII-Zeichen.');
  if (!/^https:\/\//iu.test(input)) throw new Error('Nur https:// ist erlaubt.');
  if (/[\\%?#@'"<>&{}|^`]/u.test(input)) throw new Error('Basis-URL darf keine Zugangsdaten, Parameter, Fragmente, Kodierungen oder Sonderzeichen enthalten.');
  const rawPath = input.replace(/^https:\/\/[^/]*/iu, '');
  if (rawPath.split('/').some(segment => segment === '.' || segment === '..')) throw new Error('Basis-URL darf keine ./- oder ../-Segmente enthalten.');
  if (rawPath.includes('//')) throw new Error('Basis-URL enthält einen leeren Pfadabschnitt (//).');
  let url;
  try {
    url = new URL(input);
  } catch {
    throw new Error('Basis-URL ist keine gültige URL.');
  }
  if (url.protocol !== 'https:' || url.username || url.password || url.search || url.hash) throw new Error('Nur eine reine https://-Adresse ohne Zugangsdaten, Parameter oder Fragment ist erlaubt.');
  const host = url.hostname.toLowerCase();
  if (isIP(host.replace(/^\[|\]$/gu, '')) || /^[0-9.]+$/u.test(host)) throw new Error('IP-Adressen sind nicht erlaubt; einen freigegebenen DNS-Namen mit gültigem Zertifikat verwenden.');
  if (host === 'localhost' || host.endsWith('.localhost')) throw new Error('localhost ist nicht erlaubt; dieses Paket ist für einen Firmen-HTTPS-Host.');
  if (!/^(?=.{1,253}$)(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z][a-z0-9-]{0,61}[a-z0-9]$/u.test(host)) {
    throw new Error('Hostname ist ungültig oder nicht vollständig qualifiziert (z. B. addins.firma.tld).');
  }
  if (!allowReservedForTests && RESERVED_SUFFIXES.some(suffix => host === suffix || host.endsWith(`.${suffix}`))) {
    throw new Error(`Reservierter oder lokaler Hostname „${host}“ ist nicht erlaubt; die tatsächlich freigegebene Firmenadresse verwenden.`);
  }
  let path = url.pathname;
  if (!path.endsWith('/')) path += '/';
  if (!/^\/(?:[A-Za-z0-9._~-]+\/)*$/u.test(path)) throw new Error('Pfad darf nur Buchstaben, Ziffern und . _ ~ - enthalten.');
  const last = path.split('/').at(-2);
  if (last && FILE_LIKE.test(last)) throw new Error(`Bitte den Ordner angeben, nicht die Datei „${last}“.`);
  return `https://${url.host.toLowerCase()}${path}`;
}

export function buildManifest(template, base, options = {}) {
  if (validateBaseUrl(base, options) !== base) throw new Error('Basis-URL ist nicht normalisiert validiert.');
  const occurrences = template.split(PLACEHOLDER).length - 1;
  if (occurrences !== EXPECTED_FILES.length) throw new Error(`Vorlage enthält ${occurrences} statt ${EXPECTED_FILES.length} Platzhalter.`);
  if (/https:\/\//u.test(template)) throw new Error('Vorlage enthält bereits feste HTTPS-Adressen.');
  const manifest = template.split(PLACEHOLDER).join(base);
  const urls = [...manifest.matchAll(/DefaultValue="(https:\/\/[^"]*)"/gu)].map(match => match[1]);
  const files = urls.map(url => {
    if (!url.startsWith(base)) throw new Error(`Unerwartete URL im Ergebnis: ${url}`);
    return url.slice(base.length);
  });
  if (JSON.stringify(files) !== JSON.stringify(EXPECTED_FILES)) throw new Error(`Unerwartete Manifest-URLs: ${files.join(', ')}`);
  if (manifest.includes('{{') || /localhost/iu.test(manifest)) throw new Error('Ergebnis enthält noch Platzhalter oder localhost.');
  return { manifest, urls };
}

async function main() {
  const [input, ...extra] = process.argv.slice(2);
  if (!input || extra.length) {
    console.error('Aufruf: node tools/build-manifest.mjs https://<freigegebener-host>/<ordner>/');
    process.exit(2);
  }
  try {
    const base = validateBaseUrl(input);
    const template = await readFile(new URL('manifest.template.xml', ROOT), 'utf8');
    const { manifest, urls } = buildManifest(template, base);
    for (const url of new Set(urls)) await access(new URL(`public/${url.slice(base.length)}`, ROOT));
    await mkdir(new URL('dist/', ROOT), { recursive: true });
    const out = new URL('dist/manifest.xml', ROOT);
    await writeFile(out, manifest, 'utf8');
    console.log(`OK: ${fileURLToPath(out)} erzeugt für ${base}`);
    console.log('Vor der Verteilung jede dieser Adressen im Browser ohne Zertifikatswarnung prüfen:');
    for (const url of new Set(urls)) console.log(`  ${url}`);
  } catch (error) {
    console.error(`FEHLER: ${error.message}`);
    console.error('Es wurde kein Manifest geschrieben.');
    process.exit(1);
  }
}

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) await main();

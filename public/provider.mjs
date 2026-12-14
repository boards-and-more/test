import { demoLookup, isArticle, validateLiveProduct } from './core.mjs';

export class LookupError extends Error {}

export function isLiveConfigured(config, origin) {
  if (config.mode !== 'live' || config.enableLivePim !== true ||
      typeof config.lookupPath !== 'string' ||
      !/^\/api\/[a-z0-9-]+(?:\/[a-z0-9-]+)*$/u.test(config.lookupPath)) return false;
  try {
    const url = new URL(origin);
    return url.protocol === 'https:' && origin === url.origin &&
      !['localhost', '127.0.0.1', '[::1]'].includes(url.hostname);
  } catch {
    return false;
  }
}

async function readSmallJson(response) {
  if (!/^application\/json(?:\s*;|$)/iu.test(response.headers.get('content-type') || '') ||
      !response.body) throw new LookupError('PIM hat keine gültige JSON-Antwort geliefert.');
  const reader = response.body.getReader();
  const decoder = new TextDecoder('utf-8', { fatal: true });
  let json = '';
  let bytes = 0;
  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      bytes += value.byteLength;
      if (bytes > 8192) {
        void reader.cancel().catch(() => {});
        throw new LookupError('PIM-Antwort überschreitet die zulässige Größe.');
      }
      json += decoder.decode(value, { stream: true });
    }
    return JSON.parse(json + decoder.decode());
  } finally {
    reader.releaseLock();
  }
}

export async function lookupProduct(config, origin, article, signal, fetcher = globalThis.fetch) {
  if (!isArticle(article)) throw new LookupError('Ungültige Artikelnummer.');
  if (signal?.aborted) throw new LookupError('Abfrage abgebrochen.');
  if (config.mode === 'demo') return demoLookup(article);
  if (!isLiveConfigured(config, origin)) throw new LookupError('Live-PIM ist nicht korrekt freigegeben.');
  const request = new AbortController();
  const abort = () => request.abort();
  signal?.addEventListener('abort', abort, { once: true });
  const timeout = setTimeout(abort, 8000);
  try {
    const response = await fetcher(new URL(config.lookupPath, origin), {
      method: 'POST', mode: 'same-origin', credentials: 'same-origin',
      cache: 'no-store', redirect: 'error', referrerPolicy: 'no-referrer',
      headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
      body: JSON.stringify({ articleNumber: article }), signal: request.signal,
    });
    if (response.status === 404) return null;
    if (response.status === 401 || response.status === 403) {
      throw new LookupError('Die Firmensitzung fehlt oder ist nicht für PIM berechtigt.');
    }
    if (response.status !== 200) throw new LookupError('PIM ist derzeit nicht verfügbar.');
    const product = validateLiveProduct(await readSmallJson(response), article);
    if (!product) throw new LookupError('PIM-Treffer ist unvollständig oder die Marke wurde nicht bestätigt.');
    return product;
  } catch (error) {
    if (error instanceof LookupError) throw error;
    throw new LookupError('PIM-Abfrage fehlgeschlagen oder Zeitlimit erreicht.');
  } finally {
    clearTimeout(timeout);
    signal?.removeEventListener('abort', abort);
  }
}

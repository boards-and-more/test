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
      !response.body) throw new LookupError('PIM did not return a valid JSON response.');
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
        throw new LookupError('PIM response exceeds the allowed size.');
      }
      json += decoder.decode(value, { stream: true });
    }
    return JSON.parse(json + decoder.decode());
  } finally {
    reader.releaseLock();
  }
}

export async function lookupProduct(config, origin, article, signal, fetcher = globalThis.fetch) {
  if (!isArticle(article)) throw new LookupError('Invalid article number.');
  if (signal?.aborted) throw new LookupError('Lookup cancelled.');
  if (config.mode === 'demo') return demoLookup(article);
  if (!isLiveConfigured(config, origin)) throw new LookupError('Live PIM is not correctly enabled.');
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
      throw new LookupError('You are not signed in or not allowed to use PIM.');
    }
    if (response.status !== 200) throw new LookupError('PIM is not available right now. Please try again later.');
    const product = validateLiveProduct(await readSmallJson(response), article);
    if (!product) throw new LookupError('PIM result is incomplete or the brand was not confirmed.');
    return product;
  } catch (error) {
    if (error instanceof LookupError) throw error;
    throw new LookupError('PIM lookup failed or timed out. Please try again.');
  } finally {
    clearTimeout(timeout);
    signal?.removeEventListener('abort', abort);
  }
}

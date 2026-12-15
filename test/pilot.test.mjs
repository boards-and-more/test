import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { analyzeBody, buildReply, demoLookup, hasDemoMarker, isArticle, validateLiveProduct } from '../public/core.mjs';
import { CONFIG } from '../public/config.mjs';
import { isLiveConfigured, lookupProduct } from '../public/provider.mjs';
import { officeHost } from '../public/office.mjs';
import { createFlow } from '../public/flow.mjs';

const first = '44222-5211';
const second = '12345-6789';
const origin = 'https://pim.pilot.example.invalid';
const live = { ...CONFIG, mode: 'live', enableLivePim: true };
const marcoBody = 'BNM-PILOT-TEST\n\nHoi Herman,\n\nKun je me de productnaam, het merk en de categorie van artikel 44222-5211 doorgeven?\n\nAlvast bedankt!\nJan';
const fixture = (await readFile(new URL('./pilot-message.eml', import.meta.url), 'utf8')).split(/\r?\n\r?\n/u).slice(1).join('\n\n');
const liveRecord = {
  articleNumber: first, name: 'Muster & <svg>', category: 'Kategorie "Test"',
  brand: "Pilotmarke 'Muster'", brandVerified: true,
};
const response = (record = liveRecord) => new Response(JSON.stringify(record), {
  headers: { 'content-type': 'application/json; charset=utf-8' },
});
const deferred = () => {
  let finish;
  const promise = new Promise(resolve => { finish = resolve; });
  return { promise, finish };
};

function mock({ body = fixture, lookup = demoLookup, reply = {}, confirmTimeoutMs } = {}) {
  const calls = { reads: [], openings: [], lookups: [] };
  const { async: asyncMode = 'ok', sync: syncMode = 'ok' } = reply;
  let onChange;
  let latest;
  const makeMail = (id, text, customRead) => {
    const mail = {
      itemType: 'message', itemId: id,
      body: { getAsync(coercion, callback) {
        calls.reads.push({ id, coercion });
        if (customRead) customRead(callback);
        else callback({ status: 'succeeded', value: text });
      } },
    };
    if (asyncMode !== 'missing') {
      mail.displayReplyFormAsync = (html, callback) => {
        calls.openings.push({ id, html, api: 'async' });
        if (asyncMode === 'throw') throw new Error('async API threw');
        if (asyncMode === 'fail') callback({ status: 'failed', error: { message: 'Async reply blocked.' } });
        else if (asyncMode === 'ok') callback({ status: 'succeeded' });
      };
    }
    if (syncMode !== 'missing') {
      mail.displayReplyForm = html => {
        calls.openings.push({ id, html, api: 'sync' });
        if (syncMode === 'throw') throw new Error('Sync reply blocked by Outlook.');
      };
    }
    return mail;
  };
  const mailbox = {
    item: makeMail('test-a', body),
    addHandlerAsync(event, handler, callback) {
      assert.equal(event, 'itemChanged');
      onChange = handler;
      callback({ status: 'succeeded' });
    },
  };
  const host = officeHost({
    context: { mailbox }, CoercionType: { Text: 'text' }, AsyncResultStatus: { Succeeded: 'succeeded' },
    EventType: { ItemChanged: 'itemChanged' }, MailboxEnums: { ItemType: { Message: 'message' } },
  }, confirmTimeoutMs ? { confirmTimeoutMs } : undefined);
  const flow = createFlow(host, (article, signal) => {
    calls.lookups.push({ article, signal });
    return lookup(article, signal);
  }, state => { latest = state; });
  return { calls, flow, state: () => latest, mailbox, makeMail, change: () => onChange() };
}

async function toPreview(h) {
  await h.flow.scan();
  await h.flow.confirm();
  assert.equal(h.state().phase, 'preview');
}

test('exact ASCII article tokens, in order with deduplication; embedded or variant values are not guessed', () => {
  assert.deepEqual(analyzeBody(`Artikel (${first}), "${second}" und ${first}.`).articles, [first, second]);
  for (const input of [`A${first}`, `${first}A`, `9${first}`, `${first}1`, `${first}-1`, `${first}.1`,
    `é${first}`, `${first}@example.invalid`, `abc/${first}`, '44222–5211', '４４２２２-５２１１', '44222 - 5211']) {
    assert.deepEqual(analyzeBody(input).articles, [], input);
  }
  assert.equal(isArticle(`${first}\n`), false);
  assert.equal(analyzeBody('x'.repeat(250001)), null);
});

test('test marker is found despite leading blank lines, indentation, NBSP, zero-width characters, BOM or a short banner', () => {
  for (const body of [
    marcoBody, `\n\n${marcoBody}`, `\r\n  \r\n    BNM-PILOT-TEST\r\n\r\nHoi`, `\u00A0\u00A0BNM-PILOT-TEST\u00A0\nHoi`,
    `\uFEFFBNM-PILOT-TEST`, `\u200B BNM-PILOT-TEST \u200D\n${first}`, `\tBNM-PILOT-TEST\t`, 'BNM-PILOT-TEST \nx',
    `External sender. Be careful with links.\n\nBNM-PILOT-TEST\n\n${first}`, `a\nb\nc\nd\nBNM-PILOT-TEST`,
  ]) {
    assert.equal(hasDemoMarker(body), true, JSON.stringify(body));
    assert.equal(analyzeBody(body).demoMarked, true, JSON.stringify(body));
  }
  for (const body of [
    `Artikel ${first}`, `> BNM-PILOT-TEST\n${first}`, `BNM-PILOT-TEST-EXTRA\n${first}`, 'bnm-pilot-test',
    'Please see BNM-PILOT-TEST', 'BNM PILOT TEST', 'a\nb\nc\nd\ne\nBNM-PILOT-TEST', '', null,
  ]) assert.equal(hasDemoMarker(body), false, JSON.stringify(body));
});

test('no Outlook read until explicitly requested, no lookup or reply with no valid candidate', async () => {
  const h = mock({ body: 'Ihre Referenz: 44222 – 5211.' });
  assert.deepEqual(h.calls.reads, []);
  assert.equal(h.state().phase, 'idle');
  await h.flow.scan();
  h.flow.choose(first);
  await h.flow.confirm();
  await h.flow.openReply();
  assert.equal(h.state().phase, 'none');
  assert.equal(h.state().tone, 'error');
  assert.match(h.state().status, /12345-6789/u);
  assert.deepEqual(h.calls, { reads: [{ id: 'test-a', coercion: 'text' }], openings: [], lookups: [] });
});

test('a single article number is preselected but still needs “Use this article”', async () => {
  const h = mock();
  await h.flow.scan();
  assert.equal(h.state().phase, 'select');
  assert.equal(h.state().selected, first);
  assert.match(h.state().status, /Use this article/u);
  assert.equal(h.calls.lookups.length, 0);
  await h.flow.openReply();
  assert.equal(h.calls.openings.length, 0);
  await h.flow.confirm();
  assert.deepEqual(h.calls.lookups.map(x => x.article), [first]);
  assert.equal(h.state().phase, 'preview');
});

test('multiple candidates stay unselected, invalid manual value is ignored, no product fallback', async () => {
  const h = mock({ body: `Artikel: ${second}, ${first}, ${first}` });
  await h.flow.scan();
  assert.deepEqual(h.state().articles, [second, first]);
  assert.equal(h.state().selected, '');
  assert.match(h.state().status, /Found 2 article numbers/u);
  await h.flow.confirm();
  h.flow.choose('99999-9999');
  await h.flow.confirm();
  assert.equal(h.calls.lookups.length, 0);
  h.flow.choose(second);
  assert.equal(h.calls.lookups.length, 0);
  await h.flow.confirm();
  assert.deepEqual(h.calls.lookups.map(x => x.article), [second]);
  assert.equal(h.state().phase, 'select');
  assert.match(h.state().status, /No product details found for 12345-6789/u);
  assert.equal(h.state().reply, null);
  assert.equal(h.calls.openings.length, 0);
});

test('marked test mail opens exactly one normal reply via the async API, synchronously within the click', async () => {
  const h = mock();
  await toPreview(h);
  assert.equal(h.state().product.source, 'demo');
  assert.match(h.state().reply.text, /FICTIEVE PRODUCTGEGEVENS — NIET VERZENDEN/u);
  assert.equal(h.state().canOpen, true);
  const pending = [h.flow.openReply(), h.flow.openReply()];
  assert.equal(h.calls.openings.length, 1, 'Outlook API must be called before the first await');
  await Promise.all(pending);
  assert.equal(h.calls.openings.length, 1);
  assert.deepEqual([h.calls.openings[0].id, h.calls.openings[0].api], ['test-a', 'async']);
  assert.match(h.calls.openings[0].html, /<p>Beste klant,<\/p>/u);
  assert.doesNotMatch(h.calls.openings[0].html, /Kunt u de productgegevens/u);
  assert.equal(h.state().phase, 'done');
  assert.equal(h.state().tone, 'success');
  assert.equal(h.state().status, 'Reply draft opened below the email – review it, then send it yourself.');
  assert.equal(h.state().canOpen, false);
  await h.flow.openReply();
  assert.equal(h.calls.openings.length, 1);
});

test('Marco’s indented plain-text Gmail test mail now reaches an open reply draft', async () => {
  const h = mock({ body: `\r\n    ${marcoBody.replace(/\n/gu, '\r\n    ')}\r\n` });
  await toPreview(h);
  assert.equal(h.state().marked, true);
  assert.equal(h.state().selected, first);
  await h.flow.openReply();
  assert.equal(h.calls.openings.length, 1);
  assert.equal(h.state().phase, 'done');
});

test('without the test marker, demo data is shown but the reply stays locked with a plain explanation', async () => {
  for (const body of [`Artikel ${first}`, `> BNM-PILOT-TEST\n${first}`, `BNM-PILOT-TEST-EXTRA\n${first}`,
    `a\nb\nc\nd\ne\nBNM-PILOT-TEST\n${first}`]) {
    const h = mock({ body });
    await toPreview(h);
    assert.equal(h.state().canOpen, false);
    assert.equal(h.state().tone, 'warn');
    assert.match(h.state().status, /only work on test emails that start with the line BNM-PILOT-TEST/u);
    await h.flow.openReply();
    assert.equal(h.calls.openings.length, 0);
  }
});

test('falls back to the synchronous API when the async API fails, throws or is missing', async () => {
  for (const mode of ['fail', 'throw', 'missing']) {
    const h = mock({ reply: { async: mode } });
    await toPreview(h);
    await h.flow.openReply();
    assert.deepEqual(h.calls.openings.map(x => x.api), mode === 'missing' ? ['sync'] : ['async', 'sync'], mode);
    assert.equal(h.state().phase, 'done', mode);
    assert.match(h.calls.openings.at(-1).html, /<p>Beste klant,<\/p>/u);
  }
});

test('if both APIs fail, a clear English error with Outlook’s message is shown and retry stays possible', async () => {
  const h = mock({ reply: { async: 'fail', sync: 'throw' } });
  await toPreview(h);
  await h.flow.openReply();
  assert.equal(h.state().phase, 'preview');
  assert.equal(h.state().tone, 'error');
  assert.match(h.state().status, /^Outlook could not open the reply draft \(Outlook says: Sync reply blocked by Outlook\)\. Close the email/u);
  assert.equal(h.state().canOpen, true);
  const none = mock({ reply: { async: 'fail', sync: 'missing' } });
  await toPreview(none);
  await none.flow.openReply();
  assert.match(none.state().status, /Outlook says: Async reply blocked/u);
});

test('an Outlook callback that never arrives does not freeze the panel', async () => {
  const h = mock({ reply: { async: 'silent' }, confirmTimeoutMs: 10 });
  await toPreview(h);
  await h.flow.openReply();
  assert.deepEqual(h.calls.openings.map(x => x.api), ['async']);
  assert.equal(h.state().phase, 'preview');
  assert.equal(h.state().tone, 'warn');
  assert.match(h.state().status, /did not confirm/u);
});

test('active message is checked again just before opening, even if Outlook did not emit a change event', async () => {
  const h = mock();
  await toPreview(h);
  h.mailbox.item = h.makeMail('test-b', fixture);
  await h.flow.openReply();
  assert.equal(h.calls.openings.length, 0);
  assert.equal(h.state().reply, null);
  assert.match(h.state().status, /different email/u);
});

test('same message with a late, missing or differently encoded itemId is not treated as a switch', async () => {
  const h = mock();
  h.mailbox.item = h.makeMail('AAMk+abc/def=', fixture);
  await toPreview(h);
  h.mailbox.item.itemId = undefined;
  h.change();
  assert.equal(h.state().phase, 'preview');
  h.mailbox.item.itemId = 'AAMk_abc-def=';
  h.change();
  await h.flow.openReply();
  assert.equal(h.calls.openings.length, 1);
  assert.equal(h.state().phase, 'done');
  const late = mock();
  late.mailbox.item.itemId = undefined;
  await toPreview(late);
  late.mailbox.item.itemId = 'test-a';
  await late.flow.openReply();
  assert.equal(late.calls.openings.length, 1);
});

test('validated live data can open a reply on an unmarked message only after preview', async () => {
  const h = mock({ body: `Synthetic unmarked inquiry: ${first}`, lookup: () => validateLiveProduct(liveRecord, first) });
  await h.flow.scan();
  await h.flow.openReply();
  assert.equal(h.calls.openings.length, 0);
  await h.flow.confirm();
  assert.equal(h.state().product.source, 'pim');
  assert.equal(h.state().canOpen, true);
  await h.flow.openReply();
  assert.equal(h.calls.openings.length, 1);
  assert.match(h.calls.openings[0].html, /Muster &amp; &lt;svg&gt;/u);
  assert.doesNotMatch(h.calls.openings[0].html, /Synthetic unmarked inquiry|FICTIEVE PRODUCTGEGEVENS/u);
});

test('pending read from a superseded scan cannot overwrite a subsequent scan, even for the same item', async () => {
  const h = mock();
  let finish;
  h.mailbox.item = h.makeMail('test-a', null, callback => { finish = callback; });
  const stale = h.flow.scan();
  h.mailbox.item = h.makeMail('test-a', second);
  await h.flow.scan();
  finish({ status: 'succeeded', value: fixture });
  await stale;
  assert.deepEqual(h.state().articles, [second]);
  assert.equal(h.state().marked, false);
});

test('item change cancels pending lookup and ignores a response that arrives despite cancellation', async () => {
  const gate = deferred();
  const h = mock({ lookup: () => gate.promise });
  await h.flow.scan();
  h.flow.choose(first);
  const pending = h.flow.confirm();
  h.mailbox.item = h.makeMail('test-b', second);
  h.change();
  assert.equal(h.calls.lookups[0].signal.aborted, true);
  assert.equal(h.calls.reads.length, 1);
  gate.finish(demoLookup(first));
  await pending;
  assert.equal(h.state().reply, null);
  assert.deepEqual(h.state().articles, []);
});

test('changing candidate cancels pending lookup and late result does not restore old preview', async () => {
  const gate = deferred();
  const h = mock({ body: `${first} ${second}`, lookup: () => gate.promise });
  await h.flow.scan();
  h.flow.choose(first);
  const pending = h.flow.confirm();
  h.flow.choose(second);
  gate.finish(demoLookup(first));
  await pending;
  assert.equal(h.calls.lookups[0].signal.aborted, true);
  assert.equal(h.state().selected, second);
  assert.equal(h.state().reply, null);
});

test('all dynamic fields are escaped in reply HTML; plain preview stays plain', () => {
  const record = validateLiveProduct(liveRecord, first);
  const reply = buildReply(record);
  assert.match(reply.text, /Muster & <svg>/u);
  assert.match(reply.html, /Muster &amp; &lt;svg&gt;/u);
  assert.match(reply.html, /Kategorie &quot;Test&quot;/u);
  assert.match(reply.html, /Pilotmarke &#39;Muster&#39;/u);
  assert.match(reply.html, /Artikelnummer: 44222-5211/u);
  assert.doesNotMatch(reply.html, /<svg>|FICTIEVE PRODUCTGEGEVENS/u);
  assert.match(buildReply({ ...record, articleNumber: '<>"&' }).html, /&lt;&gt;&quot;&amp;/u);
});

test('invalid or incomplete PIM results fail closed, including absent or raw brand and wrong article', () => {
  for (const patch of [
    { brand: undefined }, { brand: '' }, { brand: '1234' }, { brand: 'brand_102' },
    { brand: '80baef4f-04ef-40bd-8829-34494f3b20e4' }, { brandVerified: false },
    { brandVerified: 'true' }, { articleNumber: second }, { name: ' ' }, { name: 'X'.repeat(181) },
    { category: 'x\nz' }, { brand: '\u202Ewrong' }, { extra: 'not permitted' },
  ]) assert.equal(validateLiveProduct({ ...liveRecord, ...patch }, first), null, JSON.stringify(patch));
});

test('by default and under unsafe live configurations no HTTP lookup is made', async () => {
  const noFetch = () => assert.fail('Unexpected request');
  assert.equal(isLiveConfigured(CONFIG, origin), false);
  assert.equal((await lookupProduct(CONFIG, origin, first, null, noFetch)).source, 'demo');
  assert.equal(await lookupProduct(CONFIG, origin, second, null, noFetch), null);
  const refused = [
    [origin, { ...live, enableLivePim: false }], ['http://pim.example.invalid', live],
    ['https://localhost:3000', live], [origin, { ...live, lookupPath: 'https://other.example.invalid/api/pim' }],
    [origin, { ...live, lookupPath: '//other.example.invalid/api/pim' }],
    [origin, { ...live, lookupPath: '/api/../pim?extra=1' }],
  ];
  for (const [target, config] of refused) {
    assert.equal(isLiveConfigured(config, target), false);
    await assert.rejects(lookupProduct(config, target, first, null, noFetch), /not correctly enabled/u);
  }
  await assert.rejects(lookupProduct(live, origin, `${first}\n`, null, noFetch), /Invalid article number/u);
});

test('approved live contract posts only exact article and prevents redirects and cross-origin transport', async () => {
  let captured;
  const result = await lookupProduct(live, origin, first, null, async (url, opts) => {
    captured = { url: url.href, ...opts };
    return response();
  });
  assert.equal(captured.url, `${origin}/api/pim/product-summary`);
  assert.equal(captured.method, 'POST');
  assert.equal(captured.body, '{"articleNumber":"44222-5211"}');
  assert.equal(captured.mode, 'same-origin');
  assert.equal(captured.credentials, 'same-origin');
  assert.equal(captured.redirect, 'error');
  assert.equal(captured.cache, 'no-store');
  assert.equal(captured.referrerPolicy, 'no-referrer');
  assert.deepEqual(result, validateLiveProduct(liveRecord, first));
});

test('HTTP not found, auth, invalid JSON/body limit, and abort have no demo fallback', async () => {
  assert.equal(await lookupProduct(live, origin, first, null, async () => new Response(null, { status: 404 })), null);
  await assert.rejects(lookupProduct(live, origin, first, null, async () => new Response(null, { status: 403 })), /not signed in/u);
  await assert.rejects(lookupProduct(live, origin, first, null, async () => new Response('<h1>Sign in</h1>')), /JSON/u);
  await assert.rejects(lookupProduct(live, origin, first, null, async () => response({ brand: 'p'.repeat(8200) })), /size/u);
  await assert.rejects(lookupProduct(live, origin, first, null, async () => response({ ...liveRecord, brand: undefined })), /incomplete/u);
  const controller = new AbortController();
  const pending = lookupProduct(live, origin, first, controller.signal, async (_url, { signal }) => {
    return new Promise((_resolve, reject) => signal.addEventListener('abort', () => reject(new Error('abort')), { once: true }));
  });
  controller.abort();
  await assert.rejects(pending, /failed or timed out/u);
});

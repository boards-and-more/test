import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { analyzeBody, buildReply, demoLookup, isArticle, validateLiveProduct } from '../public/core.mjs';
import { CONFIG } from '../public/config.mjs';
import { isLiveConfigured, lookupProduct } from '../public/provider.mjs';
import { officeHost } from '../public/office.mjs';
import { createFlow } from '../public/flow.mjs';

const first = '44222-5211';
const second = '12345-6789';
const origin = 'https://pim.pilot.example.invalid';
const live = { ...CONFIG, mode: 'live', enableLivePim: true };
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

function mock({ body = fixture, lookup = demoLookup } = {}) {
  const calls = { reads: [], openings: [], lookups: [] };
  let onChange;
  let latest;
  const makeMail = (id, text, customRead) => ({
    itemType: 'message', itemId: id,
    body: { getAsync(coercion, callback) {
      calls.reads.push({ id, coercion });
      if (customRead) customRead(callback);
      else callback({ status: 'succeeded', value: text });
    } },
    displayReplyFormAsync(html, callback) {
      calls.openings.push({ id, html });
      callback({ status: 'succeeded' });
    },
  });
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
  });
  const flow = createFlow(host, (article, signal) => {
    calls.lookups.push({ article, signal });
    return lookup(article, signal);
  }, state => { latest = state; });
  return { calls, flow, state: () => latest, mailbox, makeMail, change: onChange };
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

test('no Outlook read until explicitly requested, no lookup or reply with no valid candidate', async () => {
  const h = mock({ body: 'Ihre Referenz: 44222 – 5211.' });
  assert.deepEqual(h.calls.reads, []);
  await h.flow.scan();
  h.flow.choose(first);
  await h.flow.confirm();
  await h.flow.openReply();
  assert.equal(h.state().phase, 'none');
  assert.deepEqual(h.calls, { reads: [{ id: 'test-a', coercion: 'text' }], openings: [], lookups: [] });
});

test('multiple candidates stay unselected, invalid manual value is ignored, no product fallback', async () => {
  const h = mock({ body: `Artikel: ${second}, ${first}, ${first}` });
  await h.flow.scan();
  assert.deepEqual(h.state().articles, [second, first]);
  assert.equal(h.state().selected, '');
  await h.flow.confirm();
  h.flow.choose('99999-9999');
  await h.flow.confirm();
  assert.equal(h.calls.lookups.length, 0);
  h.flow.choose(second);
  assert.equal(h.calls.lookups.length, 0);
  await h.flow.confirm();
  assert.deepEqual(h.calls.lookups.map(x => x.article), [second]);
  assert.equal(h.state().phase, 'select');
  assert.equal(h.state().reply, null);
  assert.equal(h.calls.openings.length, 0);
});

test('only marked synthetic mail plus explicit acknowledgement can open a single Outlook reply', async () => {
  const h = mock();
  await h.flow.scan();
  assert.equal(h.state().selected, '');
  h.flow.choose(first);
  await h.flow.confirm();
  assert.equal(h.state().product.source, 'demo');
  assert.match(h.state().reply.text, /FICTIEVE PRODUCTGEGEVENS — NIET VERZENDEN/u);
  assert.equal(h.state().canOpen, false);
  await h.flow.openReply();
  assert.equal(h.calls.openings.length, 0);
  h.flow.confirmDemo(true);
  assert.equal(h.state().canOpen, true);
  await Promise.all([h.flow.openReply(), h.flow.openReply()]);
  assert.equal(h.calls.openings.length, 1);
  assert.equal(h.calls.openings[0].id, 'test-a');
  assert.match(h.calls.openings[0].html, /<p>Beste klant,<\/p>/u);
  assert.doesNotMatch(h.calls.openings[0].html, /Kunt u de productgegevens/u);
  assert.equal(h.state().product, null);
});

test('demo reply is blocked for unmarked mail, quoted or inexact markers even after acknowledgement attempts', async () => {
  for (const body of [`Artikel ${first}`, `> BNM-PILOT-TEST\n${first}`,
    `Graag info\nBNM-PILOT-TEST\n${first}`, `BNM-PILOT-TEST-EXTRA\n${first}`, `BNM-PILOT-TEST \n${first}`]) {
    const h = mock({ body });
    await h.flow.scan();
    h.flow.choose(first);
    await h.flow.confirm();
    assert.equal(h.state().phase, 'preview');
    h.flow.confirmDemo(true);
    await h.flow.openReply();
    assert.equal(h.state().canOpen, false);
    assert.equal(h.calls.openings.length, 0);
  }
});

test('active message is checked again just before opening, even if Outlook did not emit a change event', async () => {
  const h = mock();
  await h.flow.scan();
  h.flow.choose(first);
  await h.flow.confirm();
  h.flow.confirmDemo(true);
  h.mailbox.item = h.makeMail('test-b', fixture);
  await h.flow.openReply();
  assert.equal(h.calls.openings.length, 0);
  assert.equal(h.state().reply, null);
  assert.match(h.state().status, /gewechselt/u);
});

test('validated live data can open a reply on an unmarked message only after preview', async () => {
  const h = mock({ body: `Synthetic unmarked inquiry: ${first}`, lookup: () => validateLiveProduct(liveRecord, first) });
  await h.flow.scan();
  h.flow.choose(first);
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
    await assert.rejects(lookupProduct(config, target, first, null, noFetch), /nicht korrekt freigegeben/u);
  }
  await assert.rejects(lookupProduct(live, origin, `${first}\n`, null, noFetch), /Ungültige Artikelnummer/u);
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
  await assert.rejects(lookupProduct(live, origin, first, null, async () => new Response(null, { status: 403 })), /Firmensitzung/u);
  await assert.rejects(lookupProduct(live, origin, first, null, async () => new Response('<h1>Sign in</h1>')), /JSON/u);
  await assert.rejects(lookupProduct(live, origin, first, null, async () => response({ brand: 'p'.repeat(8200) })), /Größe/u);
  await assert.rejects(lookupProduct(live, origin, first, null, async () => response({ ...liveRecord, brand: undefined })), /unvollständig/u);
  const controller = new AbortController();
  const pending = lookupProduct(live, origin, first, controller.signal, async (_url, { signal }) => {
    return new Promise((_resolve, reject) => signal.addEventListener('abort', () => reject(new Error('abort')), { once: true }));
  });
  controller.abort();
  await assert.rejects(pending, /fehlgeschlagen/u);
});

import { DEMO_MARKER, analyzeBody, buildReply, mayOpenReply } from './core.mjs';
import { LookupError } from './provider.mjs';
import { sameItemId } from './office.mjs';

export const MESSAGES = Object.freeze({
  start: '',
  switched: 'You opened a different email. Start again with step 1.',
  gone: 'The email is no longer open. Open the customer email and start again.',
  noItem: 'Open the customer email first, then click “Find article number”.',
  reading: 'Reading the email …',
  unreadable: 'The email text could not be read. Close the email, open it again and try once more.',
  tooLarge: 'This email is too long to check. Please look up the article manually.',
  none: 'No article number found. Article numbers look like 12345-6789 (5 digits, a dash, 4 digits). Check the email, then try again.',
  one: article => `Found article ${article}. Check that it matches the email, then click “Use this article”.`,
  many: count => `Found ${count} article numbers. Choose the one the customer asks about.`,
  pick: 'Choose an article number from the list.',
  lookup: 'Looking up product details …',
  notFound: article => `No product details found for ${article}. In this demo, only article 44222-5211 has data.`,
  lookupFailed: 'Product details could not be loaded. Please try again in a moment.',
  ready: 'Check the product details and the reply text. Then click “Open reply draft”.',
  needsMarker: `Demo replies only work on test emails that start with the line ${DEMO_MARKER}. Open such a test email and start again.`,
  opening: 'Opening the reply draft …',
  opened: 'Reply draft opened below the email – review it, then send it yourself.',
  failed: detail => `Outlook could not open the reply draft${detail ? ` (Outlook says: ${detail.replace(/[.\s]+$/u, '')})` : ''}. Close the email, open it again and try once more.`,
  unconfirmed: 'Outlook did not confirm the reply draft. If you see it below the email, review it and send it yourself. If not, click “Open reply draft” again.',
});

export function createFlow(host, lookup, render) {
  let lease = null;
  const state = {
    phase: 'idle', articles: [], selected: '', marked: false,
    product: null, reply: null, status: '', tone: 'info',
  };
  const show = (phase, status = '', tone = 'info') => {
    Object.assign(state, { phase, status, tone });
    render({ ...state, canOpen: phase === 'preview' && mayOpenReply(state.product, state.marked) });
  };
  const reset = (status = MESSAGES.switched, tone = 'info') => {
    lease?.request?.abort();
    lease = null;
    Object.assign(state, { articles: [], selected: '', marked: false, product: null, reply: null });
    show('idle', status, tone);
  };
  // Returns the still-open Outlook item for this run, or resets when the user really switched emails.
  // A missing itemId (Outlook on the web can report it late) is not treated as a switch.
  const boundItem = token => {
    if (!token || lease !== token) return null;
    const active = host.current();
    if (!active) {
      reset(MESSAGES.gone);
      return null;
    }
    if (!token.itemId || !active.itemId || sameItemId(active.itemId, token.itemId)) return active;
    reset();
    return null;
  };
  const clearPreview = () => Object.assign(state, { product: null, reply: null });
  host.onItemChanged(() => { if (lease) boundItem(lease); });
  reset(MESSAGES.start);

  return {
    reset,
    restart() { reset(MESSAGES.start); },
    async scan() {
      reset(MESSAGES.start);
      const item = host.current();
      if (!item) return show('idle', MESSAGES.noItem, 'error');
      const token = lease = { itemId: typeof item.itemId === 'string' && item.itemId ? item.itemId : null, request: null };
      show('reading', MESSAGES.reading);
      try {
        const body = await host.readText(item);
        if (!boundItem(token)) return;
        const result = analyzeBody(body);
        if (!result) return show('idle', MESSAGES.tooLarge, 'error');
        state.articles = result.articles;
        state.marked = result.demoMarked;
        if (!result.articles.length) return show('none', MESSAGES.none, 'error');
        if (result.articles.length === 1) {
          state.selected = result.articles[0];
          return show('select', MESSAGES.one(state.selected));
        }
        show('select', MESSAGES.many(result.articles.length));
      } catch {
        if (boundItem(token)) show('idle', MESSAGES.unreadable, 'error');
      }
    },
    choose(article) {
      if (!['select', 'lookup', 'preview'].includes(state.phase) || !boundItem(lease)) return;
      lease.request?.abort();
      lease.request = null;
      clearPreview();
      state.selected = state.articles.includes(article) ? article : '';
      show('select', state.selected ? MESSAGES.one(state.selected) : MESSAGES.pick);
    },
    async confirm() {
      const token = lease;
      const article = state.selected;
      if (state.phase !== 'select' || !state.articles.includes(article) || !boundItem(token)) return;
      const request = token.request = new AbortController();
      clearPreview();
      show('lookup', MESSAGES.lookup);
      const current = () => token.request === request && !request.signal.aborted && boundItem(token);
      try {
        const product = await lookup(article, request.signal);
        if (!current()) return;
        if (!product || product.articleNumber !== article) return show('select', MESSAGES.notFound(article), 'error');
        state.product = product;
        state.reply = buildReply(product);
        if (product.source === 'demo' && !state.marked) return show('preview', MESSAGES.needsMarker, 'warn');
        show('preview', MESSAGES.ready);
      } catch (error) {
        if (current()) show('select', error instanceof LookupError ? error.message : MESSAGES.lookupFailed, 'error');
      } finally {
        if (token.request === request) token.request = null;
      }
    },
    // Keep this path free of awaits before host.displayReply so the click's user gesture is preserved.
    async openReply() {
      const token = lease;
      if (state.phase !== 'preview' || !state.reply || !mayOpenReply(state.product, state.marked)) return;
      const item = boundItem(token);
      if (!item) return;
      const html = state.reply.html;
      show('opening', MESSAGES.opening);
      let pending;
      try {
        pending = host.displayReply(item, html);
      } catch (error) {
        pending = Promise.reject(error);
      }
      try {
        await pending;
        if (lease === token) show('done', MESSAGES.opened, 'success');
      } catch (error) {
        if (lease !== token) return;
        if (error?.unconfirmed) show('preview', MESSAGES.unconfirmed, 'warn');
        else show('preview', MESSAGES.failed(typeof error?.message === 'string' ? error.message : ''), 'error');
      }
    },
  };
}

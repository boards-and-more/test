import { analyzeBody, buildReply, mayOpenReply } from './core.mjs';
import { LookupError } from './provider.mjs';

export function createFlow(host, lookup, render) {
  let lease = null;
  const state = {
    phase: 'idle', articles: [], selected: '', marked: false,
    demoConfirmed: false, product: null, reply: null, status: '',
  };
  const show = (phase, status) => {
    Object.assign(state, { phase, status });
    render({ ...state, canOpen: phase === 'preview' &&
      mayOpenReply(state.product, state.marked, state.demoConfirmed) });
  };
  const reset = (status = 'Nachricht gewechselt. Bitte erneut prüfen.') => {
    lease?.request?.abort();
    lease = null;
    Object.assign(state, { articles: [], selected: '', marked: false, demoConfirmed: false, product: null, reply: null });
    show('idle', status);
  };
  const boundItem = token => {
    if (!token || lease !== token) return null;
    const active = host.current();
    if (active?.itemId === token.itemId) return active;
    reset();
    return null;
  };
  const clearPreview = () => Object.assign(state, { product: null, reply: null, demoConfirmed: false });
  host.onItemChanged(() => reset());
  reset('Die geöffnete Nachricht wird erst nach Ihrem Klick lokal geprüft.');

  return {
    reset,
    async scan() {
      reset();
      const item = host.current();
      if (!item) return show('idle', 'Keine unterstützte geöffnete Nachricht.');
      const token = lease = { itemId: item.itemId, request: null };
      show('reading', 'Nachricht wird lokal geprüft …');
      try {
        const body = await host.readText(item);
        if (!boundItem(token)) return;
        const result = analyzeBody(body);
        if (!result) return show('idle', 'Nachricht zu groß oder nicht als Text lesbar. Keine Antwort vorbereitet.');
        state.articles = result.articles;
        state.marked = result.demoMarked;
        if (!result.articles.length) {
          return show('none', 'Keine Artikelnummer im exakten Pilotformat gefunden. Keine Antwort vorbereitet.');
        }
        show('select', result.articles.length === 1
          ? 'Ein Kandidat gefunden. Bitte auswählen und bestätigen.'
          : `${result.articles.length} Kandidaten gefunden. Bitte genau einen auswählen und bestätigen.`);
      } catch {
        if (boundItem(token)) show('idle', 'Nachrichtentext konnte nicht gelesen werden.');
      }
    },
    choose(article) {
      if (!['select', 'lookup', 'preview'].includes(state.phase) || !boundItem(lease)) return;
      lease.request?.abort();
      lease.request = null;
      clearPreview();
      state.selected = state.articles.includes(article) ? article : '';
      show('select', state.selected ? 'Artikelnummer mit der Anfrage abgleichen und bestätigen.' : 'Kein Artikel ausgewählt.');
    },
    async confirm() {
      const token = lease;
      const article = state.selected;
      if (state.phase !== 'select' || !state.articles.includes(article) || !boundItem(token)) return;
      const request = token.request = new AbortController();
      clearPreview();
      show('lookup', 'Bestätigter Artikel wird nachgeschlagen …');
      const current = () => token.request === request && !request.signal.aborted && boundItem(token);
      try {
        const product = await lookup(article, request.signal);
        if (!current()) return;
        if (!product || product.articleNumber !== article) {
          return show('select', 'Kein passender Treffer für diesen Artikel. Keine Antwort vorbereitet.');
        }
        state.product = product;
        state.reply = buildReply(product);
        show('preview', product.source === 'demo' && !state.marked
          ? 'Nur Vorschau: Öffnen mit Demodaten ist ohne exakte Testmarkierung gesperrt.'
          : 'Vorschau prüfen. Erst danach die editierbare Antwort in Outlook öffnen.');
      } catch (error) {
        if (current()) show('select', error instanceof LookupError ? error.message : 'Produktdaten konnten nicht geladen werden.');
      } finally {
        if (token.request === request) token.request = null;
      }
    },
    confirmDemo(checked) {
      if (state.phase !== 'preview' || !boundItem(lease)) return;
      state.demoConfirmed = checked === true && state.marked && state.product?.source === 'demo';
      show('preview', state.status);
    },
    async openReply() {
      const token = lease;
      if (state.phase !== 'preview' || !state.reply ||
          !mayOpenReply(state.product, state.marked, state.demoConfirmed)) return;
      const html = state.reply.html;
      clearPreview();
      show('opening', 'Outlook-Antwortfenster wird geöffnet …');
      const item = boundItem(token);
      if (!item) return;
      try {
        // Call synchronously during this click on the just-verified Outlook item.
        await host.displayReply(item, html);
        if (boundItem(token)) reset('Antwort geöffnet. In Outlook prüfen und bei Bedarf bearbeiten. Nicht automatisch versendet.');
      } catch {
        if (boundItem(token)) reset('Outlook hat das Öffnen der Antwort nicht bestätigt. Bitte prüfen, bevor Sie es erneut versuchen.');
      }
    },
  };
}

import { CONFIG } from './config.mjs';
import { isLiveConfigured, lookupProduct } from './provider.mjs';
import { officeHost } from './office.mjs';
import { createFlow } from './flow.mjs';

const $ = id => document.getElementById(id);
const status = $('status');
const office = globalThis.Office;
const configured = CONFIG.mode === 'demo' || isLiveConfigured(CONFIG, location.origin);

$('mode').hidden = false;
$('mode').textContent = CONFIG.mode === 'demo'
  ? 'DEMO – ausschließlich fiktive Produktdaten. Keine PIM-Verbindung. Nicht versenden.'
  : configured ? 'Quelle: freigegebenes Firmen-PIM' : 'Live-PIM ist deaktiviert oder ungültig konfiguriert.';

function render(state) {
  status.textContent = state.status;
  $('scan').disabled = !configured || state.phase === 'opening';
  $('selection').hidden = !['select', 'lookup', 'preview'].includes(state.phase);
  const picker = $('article');
  const options = ['', ...state.articles];
  if (picker.options.length !== options.length || options.some((value, index) => picker.options[index].value !== value)) {
    picker.replaceChildren(...options.map(value => new Option(value || '– Keinen Artikel auswählen –', value)));
  }
  picker.value = state.selected;
  $('confirm').disabled = state.phase !== 'select' || !state.selected;
  $('preview').hidden = state.phase !== 'preview';
  const demo = state.product?.source === 'demo';
  $('source').textContent = state.product ? (demo
    ? 'Quelle: synthetischer lokaler Testdatensatz; kein echtes Produkt.'
    : 'Quelle: Firmen-PIM; Marke durch den Gateway bestätigt.') : '';
  $('reply').textContent = state.reply?.text || '';
  $('demo-check').hidden = !demo || !state.marked;
  $('demo-confirm').checked = state.demoConfirmed;
  $('open').disabled = !state.canOpen;
}

if (!office) {
  status.textContent = 'Office.js konnte nicht geladen werden. Bitte in Outlook öffnen und Verbindung prüfen.';
} else {
  const timeout = setTimeout(() => { status.textContent = 'Outlook-Verbindung nicht bereit. Öffnen Sie das Add-in aus einer Nachricht.'; }, 12000);
  office.onReady(info => {
    clearTimeout(timeout);
    if (info?.host !== office.HostType.Outlook || !office.context.requirements.isSetSupported('Mailbox', '1.9')) {
      status.textContent = 'Für diesen Pilot ist ein unterstützter Outlook-Client mit Mailbox 1.9 erforderlich.';
      return;
    }
    const flow = createFlow(officeHost(office), (article, signal) => lookupProduct(CONFIG, location.origin, article, signal), render);
    $('scan').addEventListener('click', () => void flow.scan());
    $('article').addEventListener('change', event => flow.choose(event.target.value));
    $('confirm').addEventListener('click', () => void flow.confirm());
    $('demo-confirm').addEventListener('change', event => flow.confirmDemo(event.target.checked));
    $('open').addEventListener('click', () => void flow.openReply());
    window.addEventListener('pagehide', () => flow.reset());
  });
}

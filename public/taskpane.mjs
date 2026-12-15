import { CONFIG } from './config.mjs';
import { isLiveConfigured, lookupProduct } from './provider.mjs';
import { officeHost } from './office.mjs';
import { createFlow } from './flow.mjs';

const $ = id => document.getElementById(id);
const office = globalThis.Office;
const configured = CONFIG.mode === 'demo' || isLiveConfigured(CONFIG, location.origin);

$('mode').hidden = false;
$('mode').textContent = CONFIG.mode === 'demo'
  ? 'DEMO – fictitious product data, not connected to PIM'
  : configured ? 'Product data from the company PIM' : 'Live PIM is switched off or not set up correctly.';
$('mode').classList.toggle('banner-live', CONFIG.mode !== 'demo' && configured);

const STEP_OF = { idle: 1, reading: 1, none: 1, select: 1, lookup: 2, preview: 3, opening: 3, done: 4 };
const MSG_OF = { idle: 1, reading: 1, none: 1, select: 1, lookup: 2, preview: 3, opening: 3, done: 3 };

function startup(text, tone = 'info') {
  const node = $('startup');
  node.hidden = !text;
  node.textContent = text;
  node.className = `msg msg-${tone}`;
}

function render(state) {
  const step = STEP_OF[state.phase] ?? 1;
  for (const n of [1, 2, 3]) {
    $(`step-${n}`).dataset.state = n < step ? 'done' : n === step ? 'active' : 'todo';
    const msg = $(`msg-${n}`);
    const own = MSG_OF[state.phase] === n && Boolean(state.status);
    msg.hidden = !own;
    msg.textContent = own ? state.status : '';
    msg.className = `msg msg-${own ? state.tone : 'info'}`;
  }
  if (state.phase === 'preview' || state.phase === 'opening') $('step-2').dataset.state = 'done';

  // Step 1
  const choosing = state.phase === 'select' || state.phase === 'lookup';
  const single = state.articles.length === 1;
  $('help-1').hidden = step > 1;
  $('scan').hidden = choosing || step > 1;
  $('scan').disabled = !configured || state.phase === 'reading';
  $('scan').textContent = state.phase === 'none' ? 'Try again' : 'Find article number';
  $('pick').hidden = !choosing || single;
  const picker = $('article');
  const options = ['', ...state.articles];
  if (picker.options.length !== options.length || options.some((value, index) => picker.options[index].value !== value)) {
    picker.replaceChildren(...options.map(value => new Option(value || 'Choose an article …', value)));
  }
  picker.value = state.selected;
  picker.disabled = state.phase !== 'select';
  const found = (choosing && single) || step > 1 ? state.selected : '';
  $('found').hidden = !found;
  $('found').textContent = found ? `Article ${found}` : '';
  $('use').hidden = !choosing;
  $('use').disabled = state.phase !== 'select' || !state.selected;

  // Step 2
  const product = state.product;
  $('card').hidden = !product;
  $('p-article').textContent = product?.articleNumber ?? '';
  $('p-name').textContent = product?.name ?? '';
  $('p-brand').textContent = product?.brand ?? '';
  $('p-category').textContent = product?.category ?? '';

  // Step 3
  $('reply-box').hidden = !state.reply;
  $('reply').textContent = state.reply?.text ?? '';
  $('open').hidden = !(state.phase === 'preview' || state.phase === 'opening');
  $('open').disabled = !state.canOpen;
  $('open').textContent = state.phase === 'opening' ? 'Opening …' : 'Open reply draft';

  $('restart').hidden = !['none', 'select', 'lookup', 'preview', 'done'].includes(state.phase);
}

if (!office) {
  startup('Could not connect to Outlook. Open an email in Outlook and click “Prepare product reply” again.', 'error');
} else {
  const timeout = setTimeout(() => startup('Outlook is taking long to respond. Close this panel, open the email again and click “Prepare product reply”.', 'error'), 12000);
  office.onReady(info => {
    clearTimeout(timeout);
    if (info?.host !== office.HostType.Outlook || !office.context.requirements.isSetSupported('Mailbox', '1.9')) {
      startup('This version of Outlook is not supported. Please use Outlook on the web or the new Outlook.', 'error');
      return;
    }
    startup(configured ? '' : 'The assistant is not set up yet. Please contact IT.', 'error');
    const flow = createFlow(officeHost(office), (article, signal) => lookupProduct(CONFIG, location.origin, article, signal), render);
    $('scan').addEventListener('click', () => void flow.scan());
    $('article').addEventListener('change', event => flow.choose(event.target.value));
    $('use').addEventListener('click', () => void flow.confirm());
    $('open').addEventListener('click', () => void flow.openReply());
    $('restart').addEventListener('click', () => flow.restart());
    window.addEventListener('pagehide', () => flow.reset(''));
  });
}

import { analyse, FormulaError } from './formula.js';

const $ = (id) => document.getElementById(id);
const pasteEl = $('paste');
const prettyEl = $('pretty');
const errorEl = $('error');
const okEl = $('ok');
const reportEl = $('report');

const SAMPLE = '=IFERROR(SUMIFS(D:D,E:E,1,F:F,"Apple")+1,IF(3*A1>10,20,100))';

function showError(msg) {
  errorEl.hidden = !msg;
  errorEl.textContent = msg || '';
  if (msg) okEl.hidden = true;
}

function escapeHtml(str) {
  return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function render() {
  const raw = pasteEl.value;
  if (!raw.trim()) {
    showError('');
    okEl.hidden = true;
    prettyEl.textContent = '';
    reportEl.hidden = true;
    reportEl.innerHTML = '';
    return;
  }
  try {
    const info = analyse(raw);
    showError('');
    prettyEl.textContent = info.pretty;
    okEl.hidden = false;
    okEl.textContent = info.brackets.message;
    okEl.style.color = info.brackets.ok ? '' : 'var(--danger)';
    const bits = [`<h2>What it is doing</h2><p>${escapeHtml(info.summary)}</p>`];
    if (info.functions.length) {
      bits.push('<h2>Functions</h2><ul class="summary-list">');
      for (const fn of info.functions) {
        bits.push(`<li><strong>${escapeHtml(fn.name)}</strong> — ${escapeHtml(fn.doc)}</li>`);
      }
      bits.push('</ul>');
    }
    if (info.refs.length) {
      bits.push('<h2>Cell references</h2><p>' + info.refs.map(escapeHtml).join(', ') + '</p>');
    }
    reportEl.innerHTML = bits.join('');
    reportEl.hidden = false;
  } catch (err) {
    prettyEl.textContent = '';
    reportEl.hidden = true;
    showError(err && err.message ? err.message : 'Could not read that formula.');
  }
}

let timer = 0;
pasteEl.addEventListener('input', () => {
  clearTimeout(timer);
  timer = setTimeout(render, 120);
});
$('btn-explain').addEventListener('click', render);
$('btn-sample').addEventListener('click', () => { pasteEl.value = SAMPLE; render(); });
$('btn-clear').addEventListener('click', () => { pasteEl.value = ''; render(); });
$('btn-copy').addEventListener('click', async () => {
  const text = prettyEl.textContent;
  if (!text) { showError('Nothing to copy yet.'); return; }
  try {
    await navigator.clipboard.writeText(text);
    okEl.hidden = false;
    okEl.textContent = 'Copied the formatted formula.';
  } catch {
    showError('Select the formatted formula and copy it manually.');
  }
});

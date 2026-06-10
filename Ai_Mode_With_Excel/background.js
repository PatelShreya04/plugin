// ── SheetJS — place xlsx.min.js in C:\shreya\Plugin\ ─────────────────────────
// Download from: https://cdn.sheetjs.com/xlsx-latest/package/dist/xlsx.full.min.js
// Save as:       C:\shreya\Plugin\xlsx.min.js   then reload the extension.
try { importScripts('xlsx.min.js'); }
catch (e) { console.error('[AI Plugin-Test] xlsx.min.js missing:', e.message); }

const TARGET_URL  = 'https://www.google.com/search?q=&rlz=1C1GCEU_enIN1200IN1200&sourceid=chrome&ie=UTF-8&amc=1&udm=50&aep=42&cud=0&qsubts=1780985011895&source=chrome.crn.rb';
const INPUT_FILE  = 'Non_Workable_Records_050626.xlsx';
const OUTPUT_FILE = 'ai_response_1.xls';

let isRunning   = false;
let sessionData = null; // { rows, headers, promptTpl } — survives within one SW lifetime

// ── Click icon → start / resume ───────────────────────────────────────────────
chrome.action.onClicked.addListener(async () => {
  if (isRunning) { console.log('[AI Plugin-Test] Already running.'); return; }
  isRunning = true;
  try {
    sessionData = await loadInput();
    const { currentIndex = 0, outputRows = [] } =
      await chrome.storage.local.get(['currentIndex', 'outputRows']);
    console.log(`[AI Plugin-Test] Starting at row ${currentIndex + 1} / ${sessionData.rows.length}`);
    await dispatchRow(currentIndex, outputRows);
  } catch (err) {
    console.error('[AI Plugin-Test] Startup error:', err.message);
    isRunning = false;
  }
});

// ── Load Excel + prompt template ──────────────────────────────────────────────
async function loadInput() {
  if (!self.XLSX) throw new Error('SheetJS not loaded — place xlsx.min.js in C:\\shreya\\Plugin\\');

  const buf     = await (await fetch(chrome.runtime.getURL(INPUT_FILE))).arrayBuffer();
  const wb      = XLSX.read(new Uint8Array(buf), { type: 'array' });
  const ws      = wb.Sheets[wb.SheetNames[0]];
  const rows    = XLSX.utils.sheet_to_json(ws, { defval: '' });
  const headers = rows.length ? Object.keys(rows[0]) : [];

  const promptTpl = await (await fetch(chrome.runtime.getURL('prompt.txt'))).text();

  console.log('[AI Plugin-Test] Columns found:', headers.join(', '));
  return { rows, headers, promptTpl };
}

// ── Open tab for one row ──────────────────────────────────────────────────────
async function dispatchRow(index, outputRows) {
  if (!sessionData) sessionData = await loadInput();
  const { rows, promptTpl } = sessionData;

  if (index >= rows.length) {
    console.log('[AI Plugin-Test] ✓ All rows processed.');
    await chrome.storage.local.set({ currentIndex: 0 });
    isRunning   = false;
    sessionData = null;
    return;
  }

  const prompt = applyTemplate(promptTpl, rows[index]);
  console.log(`[AI Plugin-Test] Row ${index + 1}/${rows.length}:`, JSON.stringify(rows[index]));

  const tab = await chrome.tabs.create({ url: TARGET_URL });

  // Persist tabId so we can close it even if the service worker restarts
  await chrome.storage.local.set({ currentTabId: tab.id });

  await waitForTabLoad(tab.id);
  await chrome.scripting.executeScript({
    target: { tabId: tab.id },
    func:   injectAutomation,
    args:   [prompt]
  });
}

// ── Message handler ───────────────────────────────────────────────────────────
chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (msg.action === 'ping') {
    // Keepalive from injected script — just reply so the SW stays alive
    sendResponse({ pong: true });
    return true;
  }

  if (msg.action === 'responseReady') {
    // Prefer sender.tab.id, fall back to what we stored in chrome.storage
    const senderTabId = sender.tab && sender.tab.id;
    onResponseReady(msg.response, msg.keyPoints, senderTabId);
    sendResponse({ status: 'ok' });
    return true;
  }
});

async function onResponseReady(response, keyPoints, senderTabId) {
  // Get the persisted tab ID as crash-safe backup
  const { currentTabId: storedTabId } = await chrome.storage.local.get('currentTabId');
  const tabId = senderTabId || storedTabId || null;

  // ── Close tab FIRST, unconditionally ────────────────────────────────────────
  if (tabId) {
    try { await chrome.tabs.remove(tabId); }
    catch (_) { /* already closed */ }
  }
  await chrome.storage.local.remove('currentTabId');

  // ── Reload session data if the SW was restarted ─────────────────────────────
  if (!sessionData) {
    try { sessionData = await loadInput(); }
    catch (err) {
      console.error('[AI Plugin-Test] Cannot reload input:', err.message);
      isRunning = false;
      return;
    }
  }

  const { rows, headers } = sessionData;
  const { currentIndex = 0, outputRows = [] } =
    await chrome.storage.local.get(['currentIndex', 'outputRows']);

  // ── Append row ───────────────────────────────────────────────────────────────
  const inputRow  = rows[currentIndex] || {};
  const outputRow = { ...inputRow, Response: response, 'Key Points': keyPoints };
  const updated   = [...outputRows, outputRow];
  const nextIndex = currentIndex + 1;

  await chrome.storage.local.set({ currentIndex: nextIndex, outputRows: updated });

  // ── Save Excel ───────────────────────────────────────────────────────────────
  saveExcel(updated, [...headers, 'Response', 'Key Points']);

  // ── Next row ─────────────────────────────────────────────────────────────────
  isRunning = true; // keep the flag up between rows
  await dispatchRow(nextIndex, updated);
}

// ── SpreadsheetML Excel builder ───────────────────────────────────────────────
function saveExcel(rows, headers) {
  const esc = s => String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  const cols    = headers.map(() => '<Column ss:Width="160"/>').join('');
  const hdrRow  = '<Row ss:Height="22">' +
    headers.map(h => `<Cell ss:StyleID="h"><Data ss:Type="String">${esc(h)}</Data></Cell>`).join('') +
    '</Row>';
  const dataRows = rows.map(r =>
    '<Row>' +
    headers.map(h => `<Cell ss:StyleID="c"><Data ss:Type="String">${esc(r[h])}</Data></Cell>`).join('') +
    '</Row>'
  ).join('\n    ');

  const xml = `<?xml version="1.0" encoding="UTF-8"?><?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="h"><Font ss:Bold="1" ss:Color="#FFFFFF" ss:Size="11"/><Interior ss:Color="#1a73e8" ss:Pattern="Solid"/><Alignment ss:WrapText="1"/></Style>
  <Style ss:ID="c"><Alignment ss:WrapText="1" ss:Vertical="Top"/></Style>
 </Styles>
 <Worksheet ss:Name="AI Responses">
  <Table>${cols}
    ${hdrRow}
    ${dataRows}
  </Table>
 </Worksheet>
</Workbook>`;

  const uri = 'data:application/vnd.ms-excel;charset=utf-8,' + encodeURIComponent(xml);
  chrome.downloads.download({ url: uri, filename: OUTPUT_FILE, conflictAction: 'overwrite', saveAs: false });
}

// ── Template substitution (handles {{ }} escaping) ────────────────────────────
function applyTemplate(template, row) {
  let s = template.replace(/\{\{/g, '\x00L\x00').replace(/\}\}/g, '\x00R\x00');
  s = s.replace(/\{([^{}]+)\}/g, (match, key) => {
    const col = Object.keys(row).find(k => k.trim().toLowerCase() === key.trim().toLowerCase());
    return col !== undefined ? String(row[col]) : match;
  });
  return s.replace(/\x00L\x00/g, '{').replace(/\x00R\x00/g, '}');
}

// ── Tab load helper ───────────────────────────────────────────────────────────
function waitForTabLoad(tabId) {
  return new Promise(resolve => {
    function listener(id, info) {
      if (id === tabId && info.status === 'complete') {
        chrome.tabs.onUpdated.removeListener(listener);
        resolve();
      }
    }
    chrome.tabs.onUpdated.addListener(listener);
  });
}

// ── Page automation (injected into Google tab) ────────────────────────────────
// Fully self-contained — cannot reference any outer scope.
function injectAutomation(prompt) {
  const TEXTAREA_SEL =
    '#_ra0nauT8Ec6SseMPuMLy0QU_3 > div > div.WzWwpc.vve6Ce.CZntF > div.I6JwNc > div > div > ' +
    'div.VdsLEf > div > div > div.UAbVe.AdSAi.iUTYAe.rn9GPe.YBkage.sk67dc > div.AgWCw > ' +
    'div.esoFne > div.yaj8zd > div.Txyg0d > textarea';
  const BUTTON_SEL =
    '#_Ea4narzlNYCfseMP09jAkAU_3 > div > div.WzWwpc.vve6Ce.CZntF > div.I6JwNc > div > div > ' +
    'div.VdsLEf > div > div > div.UAbVe.AdSAi.usImhc.YBkage.sk67dc > div.AgWCw > div.xm5Wye > ' +
    'div.tcA7pd > div:nth-child(1) > div > div > button';
  const RESPONSE_SEL =
    '#_Ja8napLoIPmdseMP4e7q0Ao_3 > div > div.WzWwpc.vve6Ce.CZntF > div:nth-child(5) > ' +
    'div > div > div:nth-child(4) > div.CKgc1d > div > div > div.pWvJNd > div.mZJni.Dn7Fzd';

  function waitFor(sel, fb, ms) {
    return new Promise((res, rej) => {
      const pick = () => document.querySelector(sel) || (fb && document.querySelector(fb));
      const el = pick(); if (el) { res(el); return; }
      const obs = new MutationObserver(() => { const f = pick(); if (f) { obs.disconnect(); clearTimeout(t); res(f); } });
      obs.observe(document.documentElement, { childList: true, subtree: true });
      const t = setTimeout(() => { obs.disconnect(); rej(new Error('Timeout: ' + sel)); }, ms || 30000);
    });
  }

  function waitForContent(el, minLen, ms) {
    return new Promise((res, rej) => {
      if ((el.innerText || '').length >= minLen) { res(); return; }
      const obs = new MutationObserver(() => {
        if ((el.innerText || '').length >= minLen) { obs.disconnect(); clearTimeout(t); res(); }
      });
      obs.observe(el, { childList: true, subtree: true, characterData: true });
      const t = setTimeout(() => { obs.disconnect(); rej(new Error('Timeout waiting for content')); }, ms || 90000);
    });
  }

  function waitForStable(el, debounce) {
    return new Promise(resolve => {
      let timer = setTimeout(done, debounce);
      function done() { obs.disconnect(); resolve(); }
      const obs = new MutationObserver(() => { clearTimeout(timer); timer = setTimeout(done, debounce); });
      obs.observe(el, { childList: true, subtree: true, characterData: true });
    });
  }

  // Type text character by character at the given WPM with natural jitter
  async function typeCharByChar(el, text, wpm) {
    const msPerChar = 60000 / (wpm * 5); // 200 WPM → 60 ms/char base
    const setter    = Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value').set;

    // Clear any existing value
    setter.call(el, '');
    el.dispatchEvent(new Event('input', { bubbles: true }));
    await new Promise(r => setTimeout(r, 80));

    let typed = '';
    for (const char of text) {
      // ±25% jitter around base delay for natural rhythm
      const delay = msPerChar * (0.75 + Math.random() * 0.5);
      await new Promise(r => setTimeout(r, delay));

      typed += char;
      setter.call(el, typed);

      // Fire the full event chain React expects
      el.dispatchEvent(new KeyboardEvent('keydown',  { key: char, bubbles: true, cancelable: true }));
      el.dispatchEvent(new InputEvent('input', {
        bubbles:     true,
        cancelable:  true,
        inputType:   'insertText',
        data:        char
      }));
      el.dispatchEvent(new KeyboardEvent('keyup', { key: char, bubbles: true }));
    }

    // Final change event so the UI fully registers the completed value
    el.dispatchEvent(new Event('change', { bubbles: true }));
  }

  function extractKeyPoints(text) {
    const lines   = text.split('\n').map(l => l.trim()).filter(Boolean);
    const bullets = lines.filter(l => /^[•●▪\-\*]\s/.test(l) || /^\d+[.)]\s/.test(l));
    if (bullets.length) return bullets.slice(0, 8).join('\n');
    const sents = text.match(/[^.!?\n]{15,}[.!?]/g) || [];
    return sents.slice(0, 3).join(' ').trim() || lines.slice(0, 3).join('\n');
  }

  // Ping every 20 s to keep the service worker alive during long AI responses
  const keepAlive = setInterval(() => {
    try { chrome.runtime.sendMessage({ action: 'ping' }); } catch (_) {}
  }, 20000);

  (async () => {
    try {
      const textarea = await waitFor(TEXTAREA_SEL, 'div.Txyg0d > textarea');
      textarea.focus();
      await typeCharByChar(textarea, prompt, 5000); // 200 WPM ≈ 60 ms/char

      await new Promise(r => setTimeout(r, 300)); // brief pause before submit

      const button = await waitFor(BUTTON_SEL, 'div.tcA7pd div > div > button');
      button.click();
      console.log('[AI Plugin-Test] Submitted. Waiting for response…');

      const container = await waitFor(RESPONSE_SEL, 'div.mZJni.Dn7Fzd', 60000);
      await waitForContent(container, 20, 90000);
      await waitForStable(container, 2500);

      clearInterval(keepAlive);

      const responseText = container.innerText.trim();
      const keyPoints    = extractKeyPoints(responseText);

      chrome.runtime.sendMessage({ action: 'responseReady', response: responseText, keyPoints });
    } catch (err) {
      clearInterval(keepAlive);
      console.error('[AI Plugin-Test]', err);
      chrome.runtime.sendMessage({ action: 'responseReady', response: 'ERROR: ' + err.message, keyPoints: '' });
    }
  })();
}

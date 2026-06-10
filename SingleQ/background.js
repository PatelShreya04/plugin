const TARGET_URL  = 'https://www.google.com/search?q=&rlz=1C1GCEU_enIN1200IN1200&sourceid=chrome&ie=UTF-8&amc=1&udm=50&aep=42&cud=0&qsubts=1780985011895&source=chrome.crn.rb';
const OUTPUT_FILE = 'single_qa_response.xls';

let isRunning = false;

// ── Click icon → run once ─────────────────────────────────────────────────────
chrome.action.onClicked.addListener(async () => {
  if (isRunning) { console.log('[AI Single QA] Already running.'); return; }
  isRunning = true;
  try {
    const prompt = await readPrompt();
    await openAndRun(prompt);
  } catch (err) {
    console.error('[AI Single QA] Startup error:', err.message);
    isRunning = false;
  }
});

async function readPrompt() {
  const resp = await fetch(chrome.runtime.getURL('prompt.txt'));
  const text = (await resp.text()).trim();
  if (!text) throw new Error('prompt.txt is empty');
  return text;
}

async function openAndRun(prompt) {
  const tab = await chrome.tabs.create({ url: TARGET_URL });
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
    sendResponse({ pong: true });
    return true;
  }
  if (msg.action === 'responseReady') {
    const senderTabId = sender.tab && sender.tab.id;
    onResponseReady(msg.question, msg.response, msg.keyPoints, senderTabId);
    sendResponse({ status: 'ok' });
    return true;
  }
});

async function onResponseReady(question, response, keyPoints, senderTabId) {
  // Get stored tab ID as fallback in case service worker restarted
  const { currentTabId: storedTabId } = await chrome.storage.local.get('currentTabId');
  const tabId = senderTabId || storedTabId || null;

  // Close tab first, unconditionally
  if (tabId) {
    try { await chrome.tabs.remove(tabId); } catch (_) {}
  }
  await chrome.storage.local.remove('currentTabId');

  // Append row to accumulated output rows
  const { outputRows = [] } = await chrome.storage.local.get('outputRows');
  const newRow  = { Question: question, Response: response, 'Key Points': keyPoints };
  const updated = [...outputRows, newRow];
  await chrome.storage.local.set({ outputRows: updated });

  // Save / overwrite the single Excel file with all rows so far
  saveExcel(updated);

  isRunning = false;
  console.log('[AI Single QA] Done. Row count:', updated.length);
}

// ── SpreadsheetML Excel builder ───────────────────────────────────────────────
function saveExcel(rows) {
  const HEADERS = ['Question', 'Response', 'Key Points'];
  const esc = s => String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  const hdrXml  = '<Row ss:Height="22">' +
    HEADERS.map(h => `<Cell ss:StyleID="h"><Data ss:Type="String">${esc(h)}</Data></Cell>`).join('') +
    '</Row>';
  const dataXml = rows.map(r =>
    '<Row>' +
    HEADERS.map(h => `<Cell ss:StyleID="c"><Data ss:Type="String">${esc(r[h])}</Data></Cell>`).join('') +
    '</Row>'
  ).join('\n    ');

  const xml = `<?xml version="1.0" encoding="UTF-8"?><?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="h">
   <Font ss:Bold="1" ss:Color="#FFFFFF" ss:Size="11"/>
   <Interior ss:Color="#1a73e8" ss:Pattern="Solid"/>
   <Alignment ss:WrapText="1"/>
  </Style>
  <Style ss:ID="c"><Alignment ss:WrapText="1" ss:Vertical="Top"/></Style>
 </Styles>
 <Worksheet ss:Name="QA Responses">
  <Table>
   <Column ss:Width="220"/>
   <Column ss:Width="420"/>
   <Column ss:Width="220"/>
   <Row ss:Height="22">${hdrXml}</Row>
    ${dataXml}
  </Table>
 </Worksheet>
</Workbook>`;

  const uri = 'data:application/vnd.ms-excel;charset=utf-8,' + encodeURIComponent(xml);
  chrome.downloads.download({
    url:            uri,
    filename:       OUTPUT_FILE,
    conflictAction: 'overwrite',
    saveAs:         false
  });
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

// ── Injected into the Google page ─────────────────────────────────────────────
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
      const obs = new MutationObserver(() => {
        const f = pick(); if (f) { obs.disconnect(); clearTimeout(t); res(f); }
      });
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

  // Human-like typing at 200 WPM (≈ 60 ms/char with ±25% jitter)
  async function typeCharByChar(el, text, wpm) {
    const msPerChar = 60000 / (wpm * 5);
    const setter    = Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value').set;

    setter.call(el, '');
    el.dispatchEvent(new Event('input', { bubbles: true }));
    await new Promise(r => setTimeout(r, 80));

    let typed = '';
    for (const char of text) {
      const delay = msPerChar * (0.75 + Math.random() * 0.5);
      await new Promise(r => setTimeout(r, delay));
      typed += char;
      setter.call(el, typed);
      el.dispatchEvent(new KeyboardEvent('keydown',  { key: char, bubbles: true, cancelable: true }));
      el.dispatchEvent(new InputEvent('input', { bubbles: true, cancelable: true, inputType: 'insertText', data: char }));
      el.dispatchEvent(new KeyboardEvent('keyup',    { key: char, bubbles: true }));
    }
    el.dispatchEvent(new Event('change', { bubbles: true }));
  }

  function extractKeyPoints(text) {
    const lines   = text.split('\n').map(l => l.trim()).filter(Boolean);
    const bullets = lines.filter(l => /^[•●▪\-\*]\s/.test(l) || /^\d+[.)]\s/.test(l));
    if (bullets.length) return bullets.slice(0, 8).join('\n');
    const sents = text.match(/[^.!?\n]{15,}[.!?]/g) || [];
    return sents.slice(0, 3).join(' ').trim() || lines.slice(0, 3).join('\n');
  }

  // Keepalive ping every 20 s so the service worker doesn't get killed
  const keepAlive = setInterval(() => {
    try { chrome.runtime.sendMessage({ action: 'ping' }); } catch (_) {}
  }, 20000);

  (async () => {
    try {
      const textarea = await waitFor(TEXTAREA_SEL, 'div.Txyg0d > textarea');
      textarea.focus();
      await typeCharByChar(textarea, prompt, 200);
      await new Promise(r => setTimeout(r, 300));

      const button = await waitFor(BUTTON_SEL, 'div.tcA7pd div > div > button');
      button.click();
      console.log('[AI Single QA] Submitted. Waiting for response…');

      const container = await waitFor(RESPONSE_SEL, 'div.mZJni.Dn7Fzd', 60000);
      await waitForContent(container, 20, 90000);
      await waitForStable(container, 2500);

      clearInterval(keepAlive);

      const responseText = container.innerText.trim();
      const keyPoints    = extractKeyPoints(responseText);

      chrome.runtime.sendMessage({
        action:   'responseReady',
        question: prompt,
        response: responseText,
        keyPoints
      });
    } catch (err) {
      clearInterval(keepAlive);
      console.error('[AI Single QA]', err);
      chrome.runtime.sendMessage({
        action:   'responseReady',
        question: prompt,
        response: 'ERROR: ' + err.message,
        keyPoints: ''
      });
    }
  })();
}

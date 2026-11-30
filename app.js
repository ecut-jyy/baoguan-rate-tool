const STORAGE_KEY = 'baoguan-tool-v2';

const FIELDS = [
  'sales', 'customs', 'special',
  'weekRate', 'monthSales', 'monthCustoms',
  'cumSales', 'cumCustoms', 'market', 'realMarket', 'monthMarket', 'monthRealMarket',
];

let state = loadState();
let sourceWorkbook = null;

function loadState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const s = JSON.parse(raw);
      if (s && Array.isArray(s.companies) && s.companies.length) return s;
    }
  } catch (e) { /* ignore */ }
  return null;
}

function saveState() {
  try {
    if (state) localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch (e) { /* ignore */ }
}

function num(v) {
  const n = parseFloat(v);
  return Number.isFinite(n) ? n : 0;
}

function fmtMoney(v) {
  if (v == null || !Number.isFinite(v)) return '-';
  return v.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function fmtRate(v) {
  if (v == null || !Number.isFinite(v)) return '-';
  return (v * 100).toFixed(2) + '%';
}

function escapeHtml(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
}

function showToast(message, onConfirm) {
  const backdrop = document.getElementById('toast-backdrop');
  const cancelBtn = document.getElementById('toast-cancel');
  document.getElementById('toast-msg').textContent = message;
  cancelBtn.hidden = !onConfirm;
  backdrop.hidden = false;
  document.getElementById('toast-ok').onclick = () => {
    backdrop.hidden = true;
    if (onConfirm) onConfirm();
  };
  cancelBtn.onclick = () => { backdrop.hidden = true; };
}

function cellVal(ws, addr) {
  const cell = ws && ws[addr];
  return cell ? cell.v : undefined;
}

function parseWorkbook(wb) {
  const rateSheet = wb.SheetNames.find(n => n.replace(/\s/g, '') === '报关率');
  if (!rateSheet) throw new Error('未找到名为“报关率”的工作表');

  const companies = [];
  const blocks = [
    { nameRow: 3, valRow: 4, specialRow: 6, cols: [{ s: 'B', c: 'C' }, { s: 'H', c: 'I' }, { s: 'M', c: 'N' }] },
    { nameRow: 10, valRow: 11, specialRow: 13, cols: [{ s: 'H', c: 'I' }, { s: 'M', c: 'N' }] },
  ];

  const ws = wb.Sheets[rateSheet];
  for (const block of blocks) {
    for (const pair of block.cols) {
      const nameLabel = String(cellVal(ws, pair.s + block.nameRow) || '');
      const name = nameLabel.replace(/外销.*$/, '').trim();
      if (!name) continue;
      companies.push({
        name,
        sales: num(cellVal(ws, pair.s + block.valRow)),
        customs: num(cellVal(ws, pair.c + block.valRow)),
        special: num(cellVal(ws, pair.s + block.specialRow)),
        weekRate: 0, monthSales: 0, monthCustoms: 0,
        cumSales: 0, cumCustoms: 0, market: 0, realMarket: 0, monthMarket: 0, monthRealMarket: 0,
      });
    }
  }

  const resultStart = 18;
  const resultEnd = 30;
  let periodFromResult = '';
  for (let r = resultStart + 1; r <= resultEnd; r++) {
    const a = String(cellVal(ws, 'A' + r) || '').trim();
    if (a && /月/.test(a) && !companies.some(x => x.name === a)) periodFromResult = a;
    const name = String(cellVal(ws, 'A' + r) || '').trim();
    if (!name) continue;
    const company = companies.find(x => x.name === name);
    if (!company) continue;
    const rate = num(cellVal(ws, 'B' + r));
    const specialWan = num(cellVal(ws, 'G' + r));
    const salesWan = num(cellVal(ws, 'H' + r));
    if (salesWan > 0) {
      company.sales = salesWan * 10000;
      company.customs = rate * company.sales;
      company.special = specialWan * 10000;
    }
  }

  for (const company of companies) {
    const sheetName = wb.SheetNames.find(n => n.replace(/\s/g, '').includes('每周数据明细' + company.name));
    if (!sheetName) continue;
    const sws = wb.Sheets[sheetName];
    const ref = sws['!ref'] || 'A1:T30';
    const maxRow = parseInt(ref.match(/\d+$/)?.[0] || '30', 10);

    let lastWeekRow = 0;
    let thisWeekRow = 0;
    let monthEndRows = [];
    for (let r = 3; r <= maxRow; r++) {
      const label = String(cellVal(sws, 'A' + r) || '');
      if (/本周报关率/.test(label)) thisWeekRow = r;
      if (/第\d+周/.test(label)) lastWeekRow = r;
      if (num(cellVal(sws, 'D' + r)) > 0 || num(cellVal(sws, 'E' + r)) > 0) monthEndRows.push(r);
    }

    const pickRow = lastWeekRow || thisWeekRow;
    if (pickRow) {
      company.weekRate = num(cellVal(sws, 'H' + pickRow));
      company.monthSales = num(cellVal(sws, 'B' + pickRow));
      company.monthCustoms = num(cellVal(sws, 'C' + pickRow));
      company.cumSales = num(cellVal(sws, 'L' + pickRow));
      company.cumCustoms = num(cellVal(sws, 'M' + pickRow));
    }
    const monthRow = monthEndRows[monthEndRows.length - 1];
    if (monthRow) {
      company.market = num(cellVal(sws, 'D' + monthRow));
      company.realMarket = num(cellVal(sws, 'E' + monthRow));
      company.monthMarket = num(cellVal(sws, 'O' + monthRow));
      company.monthRealMarket = num(cellVal(sws, 'P' + monthRow));
    }
  }

  const period = String(cellVal(ws, 'A19') || '1月1日--1月10日').trim();
  return { period, companies };
}

function compute(c) {
  const sales = num(c.sales);
  const customs = num(c.customs);
  const special = num(c.special);
  const weekRateRaw = num(c.weekRate);
  const weekRate = weekRateRaw > 0 && weekRateRaw < 1 ? weekRateRaw : 0;
  const monthSales = num(c.monthSales);
  const monthCustoms = num(c.monthCustoms);
  const cumSales = num(c.cumSales);
  const cumCustoms = num(c.cumCustoms);
  const market = num(c.market);
  const realMarket = num(c.realMarket);
  const monthMarket = num(c.monthMarket) || market;
  const monthRealMarket = num(c.monthRealMarket) || realMarket;

  const rate = sales ? customs / sales : null;
  const adjRate = sales - special ? customs / (sales - special) : null;
  const specialValue = special / 10000;
  const totalValue = sales / 10000;
  const totalRate = cumSales ? cumCustoms / cumSales : rate;

  const customsWithMarket = market + customs;
  const rateWithMarket = sales ? customsWithMarket / sales : null;
  const monthlyTotalCustoms = monthMarket + cumCustoms;
  const totalRateWithMarket = cumSales ? monthlyTotalCustoms / cumSales : rateWithMarket;
  const rateWithReal = sales ? (realMarket + customs) / sales : null;
  const monthlyRealTotal = monthRealMarket + cumCustoms;
  const totalRateWithReal = cumSales ? monthlyRealTotal / cumSales : rateWithReal;

  return {
    rate,
    weekRate: rate,
    adjRate,
    specialValue,
    totalValue,
    totalRate,
    market,
    customsWithMarket,
    rateWithMarket,
    monthMarket,
    monthlyTotalCustoms,
    totalRateWithMarket,
    rateWithReal,
    totalRateWithReal,
  };
}

function renderInput() {
  const body = document.getElementById('input-body');
  body.innerHTML = '';
  state.companies.forEach((c, i) => {
    const tr = document.createElement('tr');
    const cell = (key, cls, placeholder) => `
      <td><input type="number" step="any" class="${cls}" data-i="${i}" data-k="${key}"
        value="${c[key] === '' || c[key] == null ? '' : c[key]}" placeholder="${placeholder || '0'}"></td>`;
    tr.innerHTML = `
      <td class="sticky-col"><input type="text" class="company-name" data-i="${i}" data-k="name" value="${escapeHtml(c.name)}"></td>
      ${cell('sales', '', '0')}
      ${cell('customs', '', '0')}
      ${cell('special', '', '0')}
      ${cell('weekRate', 'prior-input', '0')}
      ${cell('monthSales', 'prior-input', '0')}
      ${cell('monthCustoms', 'prior-input', '0')}
      ${cell('cumSales', 'prior-input', '0')}
      ${cell('cumCustoms', 'prior-input', '0')}
      ${cell('market', 'prior-input', '0')}
      ${cell('realMarket', 'prior-input', '0')}
      ${cell('monthMarket', 'prior-input', '0')}
      ${cell('monthRealMarket', 'prior-input', '0')}
    `;
    body.appendChild(tr);
  });
  document.getElementById('period').value = state.period;
  document.getElementById('file-name').textContent = state.fileName || '';
}

function renderResult() {
  const body = document.getElementById('result-body');
  body.innerHTML = '';
  document.getElementById('result-title').textContent = `${state.period || '统计期间'} 报关率统计结果`;
  state.companies.forEach((c, i) => {
    const r = compute(c);
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td class="sticky-col">${escapeHtml(c.name)}</td>
      <td class="rate">${fmtRate(r.rate)}</td>
      <td class="rate">${fmtRate(r.weekRate)}</td>
      <td class="rate">${fmtRate(r.adjRate)}</td>
      <td class="muted">—</td>
      <td class="muted">—</td>
      <td class="blue-cell">${r.specialValue.toFixed(2)}</td>
      <td class="blue-cell">${r.totalValue.toFixed(2)}</td>
      <td class="rate highlight">${fmtRate(r.totalRate)}</td>
      <td>${fmtMoney(r.market)}</td>
      <td>${fmtMoney(r.customsWithMarket)}</td>
      <td class="rate">${fmtRate(r.rateWithMarket)}</td>
      <td>${fmtMoney(r.monthMarket)}</td>
      <td>${fmtMoney(r.monthlyTotalCustoms)}</td>
      <td class="rate highlight">${fmtRate(r.totalRateWithMarket)}</td>
      <td class="rate">${fmtRate(r.rateWithReal)}</td>
      <td class="rate highlight">${fmtRate(r.totalRateWithReal)}</td>
    `;
    body.appendChild(tr);
  });
}

function renderAll() {
  document.getElementById('app-main').hidden = false;
  document.getElementById('upload-card').hidden = true;
  document.getElementById('btn-reset').hidden = false;
  renderInput();
  renderResult();
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function setXmlNumber(xml, addr, value) {
  const v = Number.isFinite(value) ? String(value) : '0';
  const re = new RegExp('(<c r="' + addr + '"[^>]*>)(?:<v>[^<]*</v>)?(</c>)');
  if (re.test(xml)) {
    return xml.replace(re, (m, open, close) => open + '<v>' + v + '</v>' + close);
  }
  const selfClose = new RegExp('<c r="' + addr + '"([^>]*)/>');
  if (selfClose.test(xml)) {
    return xml.replace(selfClose, (m, attrs) => '<c r="' + addr + '"' + attrs + '><v>' + v + '</v></c>');
  }
  return xml;
}

function setXmlText(xml, getStringIndex, addr, text) {
  const v = String(getStringIndex(text));
  const re = new RegExp('<c r="' + addr + '"([^>]*?)(?:/>|>(?:<v>[^<]*</v>)?</c>)');
  if (re.test(xml)) {
    return xml.replace(re, (m, attrs) => {
      const clean = attrs.replace(/\s*t="[^"]*"/g, '').replace(/\s*\/?$/, '');
      return '<c r="' + addr + '"' + clean + ' t="s"><v>' + v + '</v></c>';
    });
  }
  return xml;
}

async function exportFilledTemplate() {
  if (typeof JSZip === 'undefined') { showToast('组件未加载'); return; }
  try {
    const res = await fetch('template.xlsx');
    const buf = await res.arrayBuffer();
    const zip = await JSZip.loadAsync(buf);

    const wbXmlFile = Object.keys(zip.files).find(n => /^xl\/workbook\.xml$/.test(n));
    const wbXml = await zip.file(wbXmlFile).async('string');
    const sheets = [...wbXml.matchAll(/<sheet[^>]*name="([^"]*)"[^>]*r:id="([^"]*)"/g)];
    const relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const relMap = {};
    [...relsXml.matchAll(/<Relationship[^>]*Id="([^"]*)"[^>]*Target="([^"]*)"/g)].forEach(m => { relMap[m[1]] = m[2]; });
    const rateSheet = sheets.find(m => m[1].replace(/\s/g, '') === '报关率');
    const target = relMap[rateSheet[2]].replace(/^\/?xl\//, '');
    const sheetPath = 'xl/' + target;

    let sheetXml = await zip.file(sheetPath).async('string');
    const ssPath = Object.keys(zip.files).find(n => /^xl\/sharedStrings\.xml$/.test(n));
    let ssXml = ssPath ? await zip.file(ssPath).async('string') : '';
    const sharedIndex = {};
    let sharedCount = 0;
    let siMatches = [];
    if (ssXml) {
      siMatches = [...ssXml.matchAll(/<si>[\s\S]*?<\/si>/g)];
      sharedCount = siMatches.length;
      siMatches.forEach((m, i) => {
        const text = [...m[0].matchAll(/<t[^>]*>([^<]*)<\/t>/g)].map(t => t[1]).join('');
        if (!(text in sharedIndex)) sharedIndex[text] = i;
      });
    }
    const getStringIndex = text => {
      if (text in sharedIndex) return sharedIndex[text];
      sharedIndex[text] = sharedCount++;
      return sharedIndex[text];
    };

    sheetXml = setXmlText(sheetXml, getStringIndex, 'A19', state.period || '统计期间');
    const startRow = 20;
    state.companies.forEach((c, i) => {
      const r = compute(c);
      const row = startRow + i;
      const fill = (col, value) => { sheetXml = setXmlNumber(sheetXml, col + row, value); };
      sheetXml = setXmlText(sheetXml, getStringIndex, 'A' + row, c.name);
      fill('B', r.rate); fill('C', r.weekRate); fill('D', r.adjRate);
      fill('G', r.specialValue); fill('H', r.totalValue); fill('I', r.totalRate);
      fill('J', r.market); fill('K', r.customsWithMarket); fill('L', r.rateWithMarket);
      fill('M', r.monthMarket); fill('N', r.monthlyTotalCustoms); fill('O', r.totalRateWithMarket);
      fill('P', r.rateWithReal); fill('Q', r.totalRateWithReal);
    });

    zip.file(sheetPath, sheetXml);
    if (ssPath) {
      const appended = Object.keys(sharedIndex).filter(t => sharedIndex[t] >= siMatches.length);
      if (appended.length) {
        const escape = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
        ssXml = ssXml.replace(/<\/sst>/, appended.map(t => '<si><t>' + escape(t) + '</t></si>').join('') + '</sst>');
        ssXml = ssXml.replace(/<sst([^>]*)count="\d+"/, '<sst$1count="' + sharedCount + '"');
        ssXml = ssXml.replace(/uniqueCount="\d+"/, 'uniqueCount="' + sharedCount + '"');
        zip.file(ssPath, ssXml);
      }
    }
    const out = await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    downloadBlob(out, `报关率统计结果_${state.period || '结果'}.xlsx`);
  } catch (err) {
    showToast('导出失败：' + err.message);
  }
}

function handleFile(file) {
  if (!file) return;
  if (typeof XLSX === 'undefined') {
    showToast('Excel 解析组件未加载，请检查网络后重试');
    return;
  }
  const reader = new FileReader();
  reader.onload = e => {
    try {
      const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
      const parsed = parseWorkbook(wb);
      if (!parsed.companies.length) throw new Error('未识别到公司数据');
      sourceWorkbook = wb;
      state = { period: parsed.period, fileName: file.name, companies: parsed.companies };
      saveState();
      renderAll();
      showToast(`解析成功，共识别 ${parsed.companies.length} 家公司：${parsed.companies.map(c => c.name).join('、')}`);
    } catch (err) {
      showToast('解析失败：' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

document.getElementById('file-input').addEventListener('change', e => handleFile(e.target.files[0]));
const zone = document.getElementById('upload-zone');
zone.addEventListener('click', () => document.getElementById('file-input').click());
zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('dragover'); });
zone.addEventListener('dragleave', () => zone.classList.remove('dragover'));
zone.addEventListener('drop', e => {
  e.preventDefault();
  zone.classList.remove('dragover');
  handleFile(e.dataTransfer.files[0]);
});

document.getElementById('btn-reset').addEventListener('click', () => {
  showToast('重新上传将清空当前数据，确定继续？', () => {
    state = null;
    sourceWorkbook = null;
    localStorage.removeItem(STORAGE_KEY);
    document.getElementById('app-main').hidden = true;
    document.getElementById('upload-card').hidden = false;
    document.getElementById('btn-reset').hidden = true;
    document.getElementById('file-input').value = '';
  });
});

document.getElementById('btn-reparse').addEventListener('click', () => document.getElementById('file-input').click());

document.getElementById('input-body').addEventListener('input', e => {
  const el = e.target;
  if (el.dataset.i == null || !el.dataset.k) return;
  const i = parseInt(el.dataset.i, 10);
  const k = el.dataset.k;
  if (!state.companies[i]) return;
  state.companies[i][k] = k === 'name' ? el.value : el.value;
  saveState();
  renderResult();
});

document.getElementById('period').addEventListener('input', e => {
  state.period = e.target.value;
  saveState();
  renderResult();
});

document.querySelectorAll('.tab').forEach(tab => {
  tab.addEventListener('click', () => {
    document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
    document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
    tab.classList.add('active');
    document.getElementById('panel-' + tab.dataset.tab).classList.add('active');
  });
});

document.getElementById('btn-export-filled').addEventListener('click', exportFilledTemplate);

if (state) renderAll();

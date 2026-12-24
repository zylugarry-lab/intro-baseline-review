import { companySections, selectVariant, COMPANY_LABELS } from './company.js?v=37';
import { composeElements, extractCore, fillPerformanceFee, performanceFeeTier, withoutTierFillPrompt } from './elements.js?v=46';
import { buildElementWorkbook, buildManagerWorkbook, parseManagerWorkbook } from './excel.js';
import {
  buildCcbMetricsValues,
  buildPerformanceValues,
  buildUnitNavValues,
  displayProductName,
  formatCcbSentence,
  formatPerformanceSentence,
  formatUnitNavSentence,
  matchRiskProduct,
  metricsQueryFromParagraphs,
  officialNameForProduct,
  officialNameFromParagraphs,
  officialProductName,
  productCodeFromParagraphs,
  productFitsCurrent,
} from './performance.js';
import { downloadName, readDocxParagraphs, reviewOnePager } from './review.js?v=39';
import { parseRiskMetricsWorkbook } from './risk-excel.js';
import { applySalesRating } from './risk.js';
import { binaryDocText, wordKind } from './word.js';
import { readStored, removeStored, writeStored } from './store.js';
import { refreshBiography, shanghaiToday } from './years.js';
import { buildPoster, posterFileName } from './poster.js?v=33';
import { parseSharedBody, readShared, withLibrary, writeShared } from './sync.js?v=38';

const defaults = {
  managers: { url: './assets/manager-introductions.xlsx', name: '投资经理介绍.xlsx' },
  general: { url: './assets/company-introduction-general.docx?v=37', name: '公司介绍-通用版.docx' },
  ccb: { url: './assets/company-introduction-ccb.docx?v=37', name: '公司介绍-建行版.docx' },
};
const DRAFT_KEY = 'draft';
const RECORD_FIELDS = ['id', 'name', 'biography', 'note', 'workStart', 'investmentStart'];

const state = {
  asOf: localStorage.getItem('intro-as-of') || shanghaiToday(),
  variant: localStorage.getItem('intro-variant') === 'ccb' ? 'ccb' : 'general',
  posterFormat: localStorage.getItem('poster-format') === 'ccb' ? 'ccb' : 'house',
  files: {},
  parsedRecords: [],
  records: [],
  warnings: [],
  company: { general: [], ccb: [] },
  companyParagraphs: { general: [], ccb: [] },
  companyBase: { general: {}, ccb: {} },
  openCard: null,
  onePagers: [],
  riskExcel: null,
  riskProducts: [],
  riskProductId: '',
  riskWarnings: [],
  metricsHint: '',
  officialName: '',
  onePagerCode: '',
  previewKind: '',
  contracts: [],
  activeId: null,
  reviewedContractId: null,
  contractName: '',
  core: null,
  elements: null,
  elementNotes: [],
  manual: { code: '', salesCode: '' },
  nameTouched: false,
  riskTouched: false,
  touchAt: { managers: 0, general: 0, ccb: 0 },
  sharedAt: { managers: '', general: '', ccb: '' },
};

const $ = id => document.getElementById(id);
let saveTimer = 0;

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char]));
}

function saveBlob(bytes, name, type) {
  const blob = new Blob([bytes], { type });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = name;
  link.rel = 'noopener';
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(link.href), 15000);
}

function cloneRecord(record) {
  return {
    id: record.id,
    name: record.name,
    biography: record.biography,
    note: record.note || '',
    workStart: record.workStart || '',
    investmentStart: record.investmentStart || '',
    sheet: record.sheet || '',
    row: record.row || 0,
  };
}

function normalizeRecord(record, index) {
  const date = value => (/^\d{4}-\d{2}-\d{2}$/.test(value || '') ? value : '');
  return {
    id: String(record?.id || `custom-${index}`),
    name: String(record?.name || ''),
    biography: String(record?.biography || '').replace(/\r\n?/g, '\n'),
    note: String(record?.note || ''),
    workStart: date(record?.workStart),
    investmentStart: date(record?.investmentStart),
    sheet: record?.sheet || '网页',
    row: Number(record?.row) || index + 2,
  };
}

const LIBRARY_NAMES = { managers: '经理介绍', general: '通用版公司介绍', ccb: '建行版公司介绍' };
const LIBRARY_KEYS = ['managers', 'general', 'ccb'];

function stamp(value) {
  if (typeof value === 'number') return value;
  const parsed = Date.parse(value || '');
  return Number.isFinite(parsed) ? parsed : 0;
}

function libraryDirty(key) {
  return (state.touchAt[key] || 0) > stamp(state.sharedAt[key]);
}

function markDirty(key) {
  state.touchAt[key] = Date.now();
  scheduleSave();
}

function recordKey(record) {
  return RECORD_FIELDS.map(field => record[field] || '').join('\u0001');
}

function recordsDiffer() {
  if (state.records.length !== state.parsedRecords.length) return true;
  return state.records.some((record, index) => recordKey(record) !== recordKey(state.parsedRecords[index]));
}

function companyDiff(variant) {
  const diff = {};
  for (const paragraph of state.companyParagraphs[variant] || []) {
    if (paragraph.text !== state.companyBase[variant][paragraph.id]) diff[paragraph.id] = paragraph.text;
  }
  return diff;
}

function emptyDraft() {
  return { company: { general: {}, ccb: {} }, records: null, elements: null };
}

function elementPayload() {
  if (!state.contracts.length) return null;
  return {
    activeId: state.activeId,
    contracts: state.contracts.map(contract => ({
      id: contract.id,
      name: contract.name,
      rows: contract.rows,
      core: contract.core,
      manual: contract.manual,
      nameTouched: contract.nameTouched,
      riskTouched: contract.riskTouched,
      notes: contract.notes,
      posterDate: contract.posterDate || '',
      posterWindow: contract.posterWindow || '',
      perfOriginal: contract.perfOriginal || '',
      perfParams: contract.perfParams || { R1: '', R2: '', F1: '', F2: '', "R'": '' },
    })),
  };
}

async function loadDraft() {
  const stored = await readStored(DRAFT_KEY).catch(() => null);
  const touchAt = { managers: 0, general: 0, ccb: 0, ...(stored?.touchAt || {}) };
  const sharedAt = { managers: '', general: '', ccb: '', ...(stored?.sharedAt || {}) };
  return {
    company: {
      general: stored?.company?.general || {},
      ccb: stored?.company?.ccb || {},
    },
    records: Array.isArray(stored?.records) ? stored.records.map(normalizeRecord) : null,
    elements: stored?.elements || null,
    touchAt,
    sharedAt,
  };
}

async function loadBytes(key) {
  const response = await fetch(defaults[key].url);
  if (!response.ok) throw new Error(`读取内置${defaults[key].name}失败。`);
  return { name: defaults[key].name, bytes: new Uint8Array(await response.arrayBuffer()) };
}

function safeRefresh(record) {
  try {
    return refreshBiography(record, state.asOf);
  } catch {
    return { text: record.biography || '', calculations: [] };
  }
}

function meta() {
  $('managers-meta').textContent = `${recordsDiffer() ? '网页上修改' : '内置底稿'} · ${state.records.length} 人`;
  for (const variant of ['general', 'ccb']) {
    const count = Object.keys(companyDiff(variant)).length;
    $(`${variant}-meta`).textContent = count ? `网页上修改 · ${count} 段` : '内置底稿';
  }
  for (const key of LIBRARY_KEYS) {
    const note = $(`sync-${key}`);
    if (!note) continue;
    const sharedAt = stamp(state.sharedAt[key]);
    if (libraryDirty(key)) note.textContent = '有修改，尚未同步';
    else if (sharedAt) note.textContent = `已同步 ${syncClock(sharedAt)}`;
    else note.textContent = '尚未同步';
  }
}

function syncClock(millis) {
  return new Date(millis).toLocaleString('zh-CN', {
    timeZone: 'Asia/Shanghai',
    month: 'numeric',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
    hour12: false,
  });
}

function draftStatus() {
  const dirty = LIBRARY_KEYS.filter(libraryDirty);
  if (dirty.length) return `${dirty.map(key => LIBRARY_NAMES[key]).join('、')}有修改，点保存并同步后其他人才能看到。`;
  if (LIBRARY_KEYS.some(key => state.sharedAt[key])) return '已读到最近一次同步的底稿。';
  return '和内置底稿一致。点保存并同步后，其他人打开网页也能看到。';
}

function saveStatus(text) {
  $('save-state').textContent = text;
}

async function persistDraft() {
  const draft = {
    company: { general: companyDiff('general'), ccb: companyDiff('ccb') },
    records: recordsDiffer() ? state.records.map(cloneRecord) : null,
    elements: elementPayload(),
    touchAt: state.touchAt,
    sharedAt: state.sharedAt,
  };
  const dirty = LIBRARY_KEYS.some(key => state.touchAt[key]);
  const untouched = !dirty && !draft.records && !draft.elements && !Object.keys(draft.company.general).length && !Object.keys(draft.company.ccb).length;
  if (untouched) await removeStored(DRAFT_KEY);
  else await writeStored(DRAFT_KEY, draft);
  meta();
  saveStatus(draftStatus());
}

function scheduleSave() {
  saveStatus('正在保存…');
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => { persistDraft().catch(error => { saveStatus(error.message || '保存失败。'); }); }, 250);
}

function tagCompany(variant) {
  let count = 0;
  for (const section of state.company[variant] || []) {
    for (const column of section.columns) {
      for (const entry of column.entries) entry.uid = `c${count += 1}`;
    }
    for (const note of section.notes) note.uid = `n${count += 1}`;
  }
}

function findTagged(variant, uid) {
  for (const section of state.company[variant] || []) {
    for (const column of section.columns) {
      const entry = column.entries.find(item => item.uid === uid);
      if (entry) return { entry };
    }
    const note = section.notes.find(item => item.uid === uid);
    if (note) return { note };
  }
  return null;
}

function atomsOf(variant) {
  const atoms = [];
  for (const section of state.company[variant] || []) {
    for (const column of section.columns) atoms.push(...column.entries);
    for (const note of section.notes) atoms.push(...note.entries);
  }
  return atoms;
}

function companySnapshot(variant) {
  const sections = state.company[variant] || [];
  return {
    clauses: sections.flatMap(section => section.columns.flatMap(column => column.entries.map(entry => ({ key: entry.key, text: entry.text })))),
    notes: sections.flatMap(section => section.notes.map(note => note.text)),
  };
}

function applyCompanySnapshot(variant, library) {
  const sections = state.company[variant] || [];
  const entries = sections.flatMap(section => section.columns.flatMap(column => column.entries));
  const notes = sections.flatMap(section => section.notes);
  const clauses = Array.isArray(library?.clauses) ? library.clauses : null;
  const noteTexts = Array.isArray(library?.notes) ? library.notes : null;
  if (!clauses || !noteTexts || clauses.length !== entries.length || noteTexts.length !== notes.length) return false;
  if (clauses.some((item, index) => item?.key !== entries[index].key)) return false;
  clauses.forEach((item, index) => {
    if (item.text !== entries[index].text) spliceClause(variant, entries[index], String(item.text ?? ''));
  });
  noteTexts.forEach((text, index) => {
    if (text === notes[index].text) return;
    const paragraph = state.companyParagraphs[variant].find(item => item.id === notes[index].paragraphId);
    if (paragraph) paragraph.text = String(text ?? '');
  });
  state.company[variant] = companySections(selectVariant(state.companyParagraphs[variant], variant));
  return true;
}

async function pullShared() {
  let shared;
  try {
    shared = await readShared();
  } catch {
    saveStatus('暂时读不到已同步的底稿，先用这台浏览器里的版本。');
    return;
  }
  const replaced = [];
  for (const key of LIBRARY_KEYS) {
    const library = shared.libraries?.[key];
    if (!library?.savedAt) continue;
    const sharedAt = stamp(library.savedAt);
    const localAt = state.touchAt[key] || 0;
    state.sharedAt[key] = library.savedAt;
    if (localAt > sharedAt) continue;
    const hadLocalEdits = localAt > 0;
    const applied = key === 'managers'
      ? Array.isArray(library.records)
      : applyCompanySnapshot(key, library);
    if (!applied) continue;
    if (key === 'managers') state.records = library.records.map(normalizeRecord);
    state.touchAt[key] = 0;
    if (hadLocalEdits) replaced.push(LIBRARY_NAMES[key]);
  }
  renderCompany('general');
  renderCompany('ccb');
  renderManagers();
  await persistDraft();
  if (replaced.length) saveStatus(`已改用同事同步的${replaced.join('、')}。本机还没保存的修改被换掉了。`);
}

async function saveShared(key) {
  const button = $(`save-${key}`);
  button.disabled = true;
  saveStatus(`正在同步${LIBRARY_NAMES[key]}…`);
  try {
    const current = await readShared().catch(() => ({ libraries: {} }));
    const savedAt = new Date().toISOString();
    const library = key === 'managers'
      ? { savedAt, records: state.records.map(cloneRecord) }
      : { savedAt, ...companySnapshot(key) };
    await writeShared(withLibrary(current, key, library));
    const confirmed = await readShared().catch(() => null);
    if (confirmed && confirmed.libraries?.[key]?.savedAt !== savedAt) {
      await writeShared(withLibrary(confirmed, key, library));
    }
    state.sharedAt[key] = savedAt;
    state.touchAt[key] = 0;
    await persistDraft();
    saveStatus(`${LIBRARY_NAMES[key]}已同步。其他人打开这个网页就能看到。`);
  } catch (error) {
    saveStatus(error.message || '同步失败。这一版先留在这台浏览器。');
  } finally {
    button.disabled = false;
    meta();
  }
}

function spliceClause(variant, entry, nextText) {
  const paragraph = state.companyParagraphs[variant].find(item => item.id === entry.paragraphId);
  if (!paragraph) return;
  const delta = nextText.length - entry.text.length;
  paragraph.text = paragraph.text.slice(0, entry.start) + nextText + paragraph.text.slice(entry.start + entry.text.length);
  for (const atom of atomsOf(variant)) {
    if (atom.paragraphId === entry.paragraphId && atom.start > entry.start) atom.start += delta;
  }
  entry.text = nextText;
}

async function reload() {
  $('baseline-error').hidden = true;
  const draft = await loadDraft();
  restoreElements(draft.elements);
  try {
    state.files.managers = await loadBytes('managers');
    state.files.general = await loadBytes('general');
    state.files.ccb = await loadBytes('ccb');
    const parsed = await parseManagerWorkbook(state.files.managers.bytes, state.files.managers.name);
    state.parsedRecords = parsed.records.map(cloneRecord);
    state.records = draft.records ? draft.records.map(cloneRecord) : state.parsedRecords.map(cloneRecord);
    state.warnings = parsed.warnings;
    state.touchAt = draft.touchAt;
    state.sharedAt = draft.sharedAt;
    for (const variant of ['general', 'ccb']) {
      const paragraphs = await readDocxParagraphs(state.files[variant].bytes);
      state.companyBase[variant] = Object.fromEntries(paragraphs.map(paragraph => [paragraph.id, paragraph.text]));
      for (const paragraph of paragraphs) {
        if (Object.prototype.hasOwnProperty.call(draft.company[variant], paragraph.id)) paragraph.text = draft.company[variant][paragraph.id];
      }
      state.companyParagraphs[variant] = paragraphs;
      state.company[variant] = companySections(selectVariant(paragraphs, variant));
    }
    meta();
    renderCompany('general');
    renderCompany('ccb');
    renderManagers();
    await pullShared();
    applyOpenCard();
  } catch (error) {
    $('baseline-error').hidden = false;
    $('baseline-error').textContent = error.message || '底稿读取失败。';
    saveStatus('底稿没有读出来。');
  }
}

function applyOpenCard() {
  for (const key of ['managers', 'general', 'ccb']) {
    const open = state.openCard === key;
    const detail = $(`detail-${key}`);
    detail.hidden = !open;
    $(`card-${key}`).classList.toggle('open', open);
    const chevron = $(`card-${key}`).querySelector('.chevron');
    if (chevron) chevron.textContent = open ? '收起' : '展开';
    if (open) detail.scrollIntoView({ block: 'nearest' });
  }
}

function renderCompany(variant) {
  const sections = state.company[variant] || [];
  tagCompany(variant);
  const hint = variant === 'ccb'
    ? '建行版股东介绍不含“全面领先”，也不写“资本实力位居行业最前列”。'
    : '通用版股东介绍保留“全面领先”和“资本实力位居行业最前列”。';
  const columns = sections.flatMap(section => section.columns).filter(column => column.role === 'company' || column.role === 'shareholder');
  const notes = sections.flatMap(section => section.notes);
  $(`detail-${variant}`).innerHTML = `
    <p class="lede">${escapeHtml(hint)}</p>
    <div class="company-columns">
      ${columns.map(column => `<div>${column.entries.map(entry => `
        <label class="clause"><b>${escapeHtml(COMPANY_LABELS[entry.key] || entry.key)}</b>
          <textarea data-uid="${entry.uid}" rows="${Math.min(6, Math.max(2, entry.text.split('\n').length + 1))}">${escapeHtml(entry.text)}</textarea>
        </label>`).join('')}</div>`).join('')}
    </div>
    ${notes.map(note => `<label class="note"><textarea data-uid="${note.uid}" rows="2" aria-label="数据说明">${escapeHtml(note.text)}</textarea></label>`).join('')}
  `;
}

function preparedRecords() {
  return state.records.map(record => ({ record, ...safeRefresh(record) }));
}

function tenureLabel(record) {
  const item = safeRefresh(record);
  const work = item.calculations.find(calc => calc.kind === 'work');
  const investment = item.calculations.find(calc => calc.kind === 'investment');
  return [work ? `从业 ${work.years}` : '', investment ? `投资 ${investment.years}` : ''].filter(Boolean).join(' · ');
}

function renderManagers() {
  const query = $('manager-search').value.trim();
  const rows = preparedRecords().filter(item => !query || item.record.name.includes(query));
  const warning = state.warnings.length ? `<p class="warn">${escapeHtml(state.warnings.slice(0, 4).join(' '))}</p>` : '';
  $('manager-preview').innerHTML = `${warning}<div class="manager-list">
    ${rows.map(item => {
      const record = item.record;
      const work = item.calculations.find(calc => calc.kind === 'work');
      const investment = item.calculations.find(calc => calc.kind === 'investment');
      return `<article class="manager-card" data-id="${escapeHtml(record.id)}">
        <div class="person-side">
          <div class="person-head">
            <div>
              <strong class="who">${escapeHtml(record.name || '未命名')}</strong>
              <span class="tenure">${escapeHtml(tenureLabel(record))}</span>
            </div>
            <button type="button" class="text-button remove-manager" data-remove-manager="${escapeHtml(record.id)}">删除</button>
          </div>
          <label>姓名<input class="cell-input name-input" data-field="name" value="${escapeHtml(record.name)}" aria-label="姓名"></label>
          <div class="date-pair">
            <label>从业日期<input class="cell-input" type="date" data-field="workStart" value="${escapeHtml(record.workStart || '')}" aria-label="从业日期"></label>
            <label>从业年限<strong data-year="work">${work ? escapeHtml(String(work.years)) : '—'}</strong></label>
          </div>
          <div class="date-pair">
            <label>投资起始<input class="cell-input" type="date" data-field="investmentStart" value="${escapeHtml(record.investmentStart || '')}" aria-label="投资起始日期"></label>
            <label>投资年限<strong data-year="investment">${investment ? escapeHtml(String(investment.years)) : '—'}</strong></label>
          </div>
        </div>
        <label class="wide">简介<textarea class="bio-input" data-field="biography" rows="6" aria-label="${escapeHtml(record.name || '经理')}简介">${escapeHtml(item.text)}</textarea></label>
      </article>`;
    }).join('') || '<p class="lede">没有匹配的经理。</p>'}
  </div>`;
}

function paintYears(card, record) {
  const item = safeRefresh(record);
  const work = item.calculations.find(calc => calc.kind === 'work');
  const investment = item.calculations.find(calc => calc.kind === 'investment');
  card.querySelector('[data-year="work"]').textContent = work ? String(work.years) : '—';
  card.querySelector('[data-year="investment"]').textContent = investment ? String(investment.years) : '—';
  card.querySelector('.who').textContent = record.name || '未命名';
  card.querySelector('.tenure').textContent = tenureLabel(record);
  return item;
}

async function buildPlainDocx(paragraphs) {
  const body = paragraphs.map(text => {
    const runs = String(text).split('\n').map((line, index) => `${index ? '<w:br/>' : ''}<w:t xml:space="preserve">${escapeHtml(line)}</w:t>`).join('');
    return `<w:p><w:r>${runs}</w:r></w:p>`;
  }).join('');
  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`;
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/document.xml', document);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

async function downloadCompany(variant) {
  const title = variant === 'ccb' ? '建行版' : '通用版';
  const lines = [title];
  for (const section of state.company[variant] || []) {
    for (const column of section.columns) {
      if (column.role === 'shareholder') lines.push('股东');
      for (const entry of column.entries) lines.push(entry.text);
    }
    for (const note of section.notes) if (note.text.trim()) lines.push(note.text);
  }
  saveBlob(await buildPlainDocx(lines), `公司介绍-${title}.docx`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
}

function channel() {
  return state.variant === 'ccb' ? 'ccb' : 'house';
}

function currentManual() {
  return { code: state.manual.code || '', salesCode: state.manual.salesCode || '', channel: channel(), perfMode: 'auto' };
}

function elementValue(label) {
  return state.elements?.find(row => row.label === label)?.value || '';
}

function readLiveElements() {
  const contract = activeContract();
  if (!contract) return [];
  for (const area of $('element-table').querySelectorAll('[data-element]')) {
    const row = contract.rows.find(item => item.label === area.dataset.element);
    if (row) row.value = area.value;
  }
  state.elements = contract.rows;
  return contract.rows;
}

function nameWithoutCode(value) {
  return String(value || '').replace(/[（(]\s*产品代码[：:][^）)]*[）)]/g, '').trim();
}

function nameWithCode(value, code) {
  const base = nameWithoutCode(value);
  const trimmed = String(code || '').trim();
  return trimmed ? `${base}（产品代码：${trimmed}）` : base;
}

function setElementValue(label, value) {
  const row = state.elements?.find(item => item.label === label);
  if (!row) return;
  row.value = value;
  row.touched = true;
}

function activeContract() {
  return state.contracts.find(contract => contract.id === state.activeId) || null;
}

function contractTitle(contract) {
  const product = contract.rows.find(row => row.label === '产品名称')?.value?.split('\n')[0] || '';
  return product || contract.name.replace(/\.docx?$/i, '');
}

function elementSheetName(contract, index, used) {
  const base = contractTitle(contract).replace(/[\\/?*[\]:]/g, '').replace(/\s+/g, '') || `产品${index + 1}`;
  let name = base.slice(0, 31);
  let suffix = 2;
  while (used.has(name)) {
    const tail = String(suffix);
    name = `${base.slice(0, 31 - tail.length)}${tail}`;
    suffix += 1;
  }
  used.add(name);
  return name;
}

function elementFileStem(contract) {
  return contractTitle(contract).replace(/[\\/:*?"<>|\r\n]/g, '').slice(0, 80) || '产品要素表';
}

function activateContract(id) {
  const contract = state.contracts.find(item => item.id === id);
  if (!contract) {
    state.activeId = null;
    state.contractName = '';
    state.core = null;
    state.elements = null;
    state.elementNotes = [];
    state.manual = { code: '', salesCode: '' };
    state.nameTouched = false;
    state.riskTouched = false;
    autoSelectRiskProduct().then(() => renderRiskExcel());
    return;
  }
  state.activeId = contract.id;
  state.contractName = contract.name;
  state.core = contract.core;
  state.elements = contract.rows;
  state.elementNotes = contract.notes;
  state.manual = contract.manual;
  state.nameTouched = contract.nameTouched;
  state.riskTouched = contract.riskTouched;
  autoSelectRiskProduct().then(() => renderRiskExcel());
}

function refreshContract(contract) {
  if (!contract?.core) return;
  const generated = new Map(composeElements(contract.core, {
    code: contract.manual.code || '',
    salesCode: contract.manual.salesCode || '',
    channel: channel(),
    perfMode: 'auto',
  }));
  const write = (label, value) => {
    const row = contract.rows.find(item => item.label === label);
    if (row && !row.touched) row.value = value || '';
  };
  if (!contract.nameTouched) write('产品名称', generated.get('产品名称'));
  if (!contract.riskTouched) write('产品风险等级', generated.get('产品风险等级'));
}

function applyGeneratedRows() {
  refreshContract(activeContract());
}

function emptyPerfParams() {
  return { R1: '', R2: '', F1: '', F2: '', "R'": '' };
}

function ensurePerfState(contract) {
  if (!contract) return;
  const row = contract.rows.find(item => item.label === '业绩报酬');
  contract.perfParams = { ...emptyPerfParams(), ...(contract.perfParams || {}) };
  if (!String(contract.perfOriginal || '').trim()) {
    contract.perfOriginal = perfParamsFilled(contract.perfParams) ? String(contract.perfOriginal || '') : (row?.value || '');
  }
  contract.perfOriginal = withoutTierFillPrompt(contract.perfOriginal);
  if (row) row.value = withoutTierFillPrompt(row.value);
}

function perfParamsFilled(params) {
  return ['R1', 'R2', 'F1', 'F2', "R'"].some(key => String(params?.[key] || '').trim());
}

function applyPerfFill(contract) {
  ensurePerfState(contract);
  const row = contract.rows.find(item => item.label === '业绩报酬');
  if (!row) return;
  row.value = fillPerformanceFee(contract.perfOriginal, contract.perfParams);
  const area = $('element-table')?.querySelector('[data-element="业绩报酬"]');
  if (area) area.value = row.value;
}

function perfParamControls(contract) {
  ensurePerfState(contract);
  const tier = performanceFeeTier(contract.perfOriginal);
  if (!tier) return '';
  const keys = tier === 'two' ? ['R1', 'R2', 'F1', 'F2'] : tier === 'prime' ? ["R'"] : ['R1', 'F1'];
  return `<div class="perf-fee-params" data-perf-tier="${tier}">${keys.map(key => `
    <label>${key}<input data-perf-param="${key}" type="text" autocomplete="off" value="${escapeHtml(contract.perfParams[key] || '')}"></label>`).join('')}</div>`;
}

function renderElements() {
  const panel = $('element-panel');
  panel.hidden = state.contracts.length === 0;
  const active = activeContract();
  $('contract-name').textContent = state.contracts.length
    ? `已提取 ${state.contracts.length} 份。当前用于一页通的是：${active ? contractTitle(active) : '未选择'}`
    : '';
  $('contract-list').innerHTML = state.contracts.map(contract => `
    <div class="file-entry${contract.id === state.activeId ? ' active' : ''}">
      <button type="button" class="text-button" data-open-contract="${escapeHtml(contract.id)}">${escapeHtml(contractTitle(contract))}</button>
      <button type="button" class="text-button" data-remove-contract="${escapeHtml(contract.id)}">移除</button>
    </div>`).join('');
  if (!active) return;
  ensurePerfState(active);
  if (perfParamsFilled(active.perfParams)) applyPerfFill(active);
  $('product-code').value = active.manual.code || '';
  $('sales-risk').value = active.manual.salesCode || '';
  $('risk-channel-note').textContent = state.variant === 'ccb'
    ? '风险话术目前按建行版。换公司介绍版本会重写还没手改过的风险格。下载 Excel 时，每份合同各占一个工作表。'
    : '风险话术目前按通用版。换公司介绍版本会重写还没手改过的风险格。下载 Excel 时，每份合同各占一个工作表。';
  $('element-notes').innerHTML = active.notes.map(note => `<p class="warn">${escapeHtml(note)}</p>`).join('');
  const tall = new Set(['投资范围', '投资策略', '投资比例', '业绩报酬', '产品风险等级', '开放期']);
  $('element-table').innerHTML = `<table class="element-table"><tbody>${active.rows.map(row => `
    <tr>
      <th>${escapeHtml(row.label)}</th>
      <td><textarea data-element="${escapeHtml(row.label)}" rows="${tall.has(row.label) ? 4 : 2}">${escapeHtml(row.value)}</textarea>${row.label === '业绩报酬' ? perfParamControls(active) : ''}</td>
    </tr>`).join('')}</tbody></table>`;
  renderOnePagers();
  renderPoster();
}

function restoreElements(saved) {
  const source = Array.isArray(saved?.contracts)
    ? saved.contracts
    : saved?.rows
      ? [{ id: 'saved', name: saved.contractName || '合同', rows: saved.rows, core: saved.core, manual: saved.manual, nameTouched: saved.nameTouched, riskTouched: saved.riskTouched, notes: saved.notes }]
      : [];
  state.contracts = source.map((contract, index) => ({
    id: String(contract.id || `contract-${index}`),
    name: contract.name || '合同',
    rows: (contract.rows || []).map(row => ({ label: row.label, value: row.value || '' })),
    core: contract.core || null,
    manual: { code: contract.manual?.code || '', salesCode: contract.manual?.salesCode || '' },
    nameTouched: Boolean(contract.nameTouched),
    riskTouched: Boolean(contract.riskTouched),
    notes: Array.isArray(contract.notes) ? contract.notes : [],
    posterDate: contract.posterDate || '',
    posterWindow: contract.posterWindow || '',
    perfOriginal: typeof contract.perfOriginal === 'string' ? contract.perfOriginal : undefined,
    perfParams: { ...emptyPerfParams(), ...(contract.perfParams || {}) },
  }));
  for (const contract of state.contracts) ensurePerfState(contract);
  const active = state.contracts.find(contract => contract.id === saved?.activeId) || state.contracts[0];
  if (active) activateContract(active.id);
  renderElements();
}

async function contractPlainText(bytes) {
  const kind = wordKind(bytes);
  if (kind === 'docx') {
    const paragraphs = await readDocxParagraphs(bytes);
    return paragraphs.map(paragraph => paragraph.text).join('\n');
  }
  if (kind === 'doc') return binaryDocText(bytes);
  throw new Error('请上传 Word 合同（.doc 或 .docx）。');
}

async function readContracts(files) {
  $('contract-error').hidden = true;
  const errors = [];
  $('contract-name').textContent = `正在读取 ${files.length} 份合同…`;
  for (const file of files) {
    if (!/\.docx?$/i.test(file.name)) {
      errors.push(`${file.name}：请上传 Word 合同（.doc 或 .docx）。`);
      continue;
    }
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const core = extractCore(await contractPlainText(bytes));
      const contract = {
        id: `contract-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        name: file.name,
        core,
        manual: { code: '', salesCode: '' },
        nameTouched: false,
        riskTouched: false,
        notes: core.notes || [],
        posterDate: '',
        posterWindow: '',
        rows: [],
        perfOriginal: '',
        perfParams: emptyPerfParams(),
      };
      contract.rows = composeElements(core, { ...contract.manual, channel: channel(), perfMode: 'auto' }).map(([label, value]) => ({ label, value }));
      contract.perfOriginal = contract.rows.find(row => row.label === '业绩报酬')?.value || '';
      state.contracts.push(contract);
      activateContract(contract.id);
    } catch (error) {
      errors.push(`${file.name}：${error.message || '合同没有读出来。'}`);
    }
  }
  if (errors.length) {
    $('contract-error').hidden = false;
    $('contract-error').textContent = errors.join(' ');
  }
  renderElements();
  await persistDraft();
  followContract();
}

function bindDrop(element, onFiles) {
  element.addEventListener('dragover', event => { event.preventDefault(); element.classList.add('dragging'); });
  element.addEventListener('dragleave', () => element.classList.remove('dragging'));
  element.addEventListener('drop', event => {
    event.preventDefault();
    element.classList.remove('dragging');
    onFiles([...event.dataTransfer.files]);
  });
}

function addOnePagers(files) {
  const accepted = [...files].filter(file => /\.docx?$/i.test(file.name));
  if (files.length && !accepted.length) {
    $('run-error').hidden = false;
    $('run-error').textContent = '一页通请使用 Word 文件（.doc 或 .docx）。';
  }
  state.onePagers.push(...accepted);
  renderOnePagers();
  autoSelectRiskProduct().then(() => renderRiskExcel());
}

function previewProductName(product) {
  const official = officialProductName(elementValue('产品名称')) || state.officialName || '';
  return displayProductName({
    ...product,
    officialName: officialNameForProduct(official, product) || product?.name || '',
  });
}

function performanceQuery() {
  const parts = [];
  const fromElements = officialProductName(elementValue('产品名称'));
  if (fromElements) parts.push(fromElements);
  if (state.officialName) parts.push(state.officialName);
  const code = activeContract()?.manual.code || state.onePagerCode || '';
  if (code) parts.push(code);
  parts.push(...state.onePagers.map(file => file.name));
  if (state.metricsHint) parts.push(state.metricsHint);
  return parts.join(' ');
}

function selectedRiskProduct() {
  return state.riskProducts.find(item => item.id === state.riskProductId) || null;
}

async function refreshMetricsHint() {
  state.metricsHint = '';
  state.officialName = '';
  state.onePagerCode = '';
  state.previewKind = '';
  const file = state.onePagers[0];
  if (!file || !/\.docx?$/i.test(file.name)) return;
  try {
    const bytes = new Uint8Array(await file.arrayBuffer());
    if (wordKind(bytes) !== 'docx') return;
    const paragraphs = await readDocxParagraphs(bytes);
    state.officialName = officialNameFromParagraphs(paragraphs) || '';
    state.onePagerCode = productCodeFromParagraphs(paragraphs) || '';
    state.metricsHint = metricsQueryFromParagraphs(paragraphs, '') || '';
    const text = paragraphs.map(paragraph => paragraph.text || '').join('\n');
    if (/产品截至/.test(text) && /累计增长率/.test(text)) state.previewKind = 'ccb';
    else if (/最新累计净值/.test(text) && /最大回撤/.test(text)) state.previewKind = 'classic';
    else if (/集合计划单位净值/.test(text) && /成立以来年化收益率/.test(text)) state.previewKind = 'unitNav';
  } catch {
    state.metricsHint = '';
    state.officialName = '';
    state.onePagerCode = '';
    state.previewKind = '';
  }
}

async function autoSelectRiskProduct() {
  if (!state.riskProducts.length) {
    state.riskProductId = '';
    return;
  }
  await refreshMetricsHint();
  const matched = matchRiskProduct(state.riskProducts, performanceQuery());
  if (matched) {
    state.riskProductId = matched.id;
    return;
  }
  if (!state.riskProducts.some(item => item.id === state.riskProductId)) {
    state.riskProductId = state.riskProducts.length === 1 ? state.riskProducts[0].id : '';
  }
}

function renderRiskExcel() {
  const meta = $('risk-excel-meta');
  const select = $('risk-product');
  const preview = $('risk-preview');
  const error = $('risk-excel-error');
  if (!meta || !select || !preview || !error) return;
  if (state.riskExcel) {
    meta.hidden = false;
    meta.innerHTML = `<span>${escapeHtml(state.riskExcel.name)} · ${state.riskProducts.length} 只产品</span><button type="button" id="clear-risk-excel" class="text-button">移除</button>`;
    $('clear-risk-excel')?.addEventListener('click', () => {
      state.riskExcel = null;
      state.riskProducts = [];
      state.riskProductId = '';
      state.riskWarnings = [];
      renderRiskExcel();
    });
  } else {
    meta.hidden = true;
    meta.replaceChildren();
  }
  select.disabled = !state.riskProducts.length;
  select.innerHTML = state.riskProducts.length
    ? `<option value="">请选择产品</option>${state.riskProducts.map(item => `<option value="${escapeHtml(item.id)}"${item.id === state.riskProductId ? ' selected' : ''}>${escapeHtml([item.sheet, item.code, item.name].filter(Boolean).join(' · '))}</option>`).join('')}`
    : '<option value="">先上传 Excel</option>';
  const product = selectedRiskProduct();
  const classic = buildPerformanceValues(product);
  const unitNav = buildUnitNavValues(product);
  const ccb = buildCcbMetricsValues(product);
  const fullName = previewProductName(product);
  if (product && (classic || ccb || unitNav)) {
    preview.hidden = false;
    const blocks = [];
    if (state.previewKind === 'ccb' && ccb && (ccb.unitNav || ccb.growth || ccb.annual || ccb.asOfSlash)) {
      blocks.push(`
        <div class="fields">
          <div><span>产品名称</span><strong>${escapeHtml(fullName || '—')}</strong></div>
          <div><span>截至</span><strong>${escapeHtml(ccb.asOfChinese || ccb.asOfSlash || '—')}</strong></div>
          <div><span>成立日</span><strong>${escapeHtml(classic?.inception || '—')}</strong></div>
          <div><span>单位净值</span><strong>${escapeHtml(ccb.unitNav || '—')}</strong></div>
          <div><span>累计增长率</span><strong>${escapeHtml(ccb.growth ? `${ccb.growth}%` : '—')}</strong></div>
          <div><span>年化收益</span><strong>${escapeHtml(ccb.annual ? `${ccb.annual}%` : '—')}</strong></div>
        </div>
        <p class="sentence">建行零售预览：${escapeHtml(ccb.ready ? formatCcbSentence(fullName, ccb) : '（缺字段，见下方提示）')}</p>
      `);
    }
    if ((state.previewKind === 'unitNav' || (!state.previewKind && !classic?.ready)) && unitNav?.ready) {
      blocks.push(`
        <div class="fields">
          <div><span>产品名称</span><strong>${escapeHtml(fullName || '—')}</strong></div>
          <div><span>成立日</span><strong>${escapeHtml(unitNav.inception)}</strong></div>
          <div><span>单位净值</span><strong>${escapeHtml(unitNav.unitNav)}</strong></div>
          <div><span>年化收益</span><strong>${escapeHtml(unitNav.annualReturn)}%</strong></div>
          <div><span>截至</span><strong>${escapeHtml(unitNav.asOfSlash || ccb?.asOfSlash || '—')}</strong></div>
        </div>
        <p class="sentence">产品表现预览：${escapeHtml(formatUnitNavSentence(fullName, unitNav))}</p>
      `);
    } else if (state.previewKind !== 'ccb' && state.previewKind !== 'unitNav' && classic?.ready) {
      blocks.push(`
        <div class="fields">
          <div><span>产品名称</span><strong>${escapeHtml(fullName || '—')}</strong></div>
          <div><span>成立日</span><strong>${escapeHtml(classic.inception)}</strong></div>
          <div><span>累计净值</span><strong>${escapeHtml(classic.nav)}</strong></div>
          <div><span>年化收益</span><strong>${escapeHtml(classic.annualReturn)}%</strong></div>
          <div><span>最大回撤</span><strong>${escapeHtml(classic.maxDrawdown)}%</strong></div>
        </div>
        <p class="sentence">产品表现预览：${escapeHtml(formatPerformanceSentence(fullName, classic))}</p>
      `);
    }
    blocks.push('<p class="lede" style="margin:8px 0 0">写入时使用合同/一页通产品全称，日期与数值做成 Word 修订；建行零售还会改表内累计增长率、年化收益和「数据截至」。</p>');
    preview.innerHTML = blocks.join('');
    if (!blocks.length) preview.hidden = true;
  } else {
    preview.hidden = true;
    preview.replaceChildren();
  }
  const notes = [...state.riskWarnings];
  if (state.riskProducts.length && !product) notes.push('请选择要写入的产品行。');
  if (product && classic && !classic.ready && ccb && !ccb.ready) {
    notes.push(`经典句缺${classic.missing.join('、')}；建行零售缺${ccb.missing.join('、')}。`);
  } else if (product && ccb && !ccb.ready && !(classic && classic.ready)) {
    notes.push(`建行零售缺${ccb.missing.join('、')}，还不能写入同策略表现。`);
  }
  error.hidden = !notes.length;
  error.textContent = notes.join(' ');
}

async function readRiskExcel(file) {
  const error = $('risk-excel-error');
  error.hidden = true;
  if (!file) return;
  if (!/\.xlsx?$/i.test(file.name)) {
    error.hidden = false;
    error.textContent = '风险指标请使用 Excel 文件（.xls 或 .xlsx）。';
    return;
  }
  try {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const parsed = await parseRiskMetricsWorkbook(bytes, file.name);
    state.riskExcel = { name: file.name, bytes };
    state.riskProducts = parsed.products;
    state.riskWarnings = parsed.warnings || [];
    await autoSelectRiskProduct();
    renderRiskExcel();
  } catch (failure) {
    state.riskExcel = null;
    state.riskProducts = [];
    state.riskProductId = '';
    state.riskWarnings = [];
    renderRiskExcel();
    error.hidden = false;
    error.textContent = failure.message || '风险指标 Excel 没有读出来。';
  }
}

function posterFormat() {
  return state.posterFormat === 'ccb' ? 'ccb' : 'house';
}

function renderPoster() {
  const button = $('download-poster');
  if (!button) return;
  const active = activeContract();
  const ready = Boolean(active?.rows?.length);
  button.disabled = !ready;
  const format = $('poster-format');
  if (format) format.value = posterFormat();
  const ccb = posterFormat() === 'ccb';
  const date = $('poster-date');
  if (date && document.activeElement !== date) date.value = active?.posterDate || '';
  if (date) date.placeholder = ccb ? '例如 2026/11/23 起 正式开放' : '例如 9月28日 正式开放';
  const windowWrap = $('poster-window-wrap');
  const windowInput = $('poster-window');
  if (windowWrap) windowWrap.hidden = !ccb;
  if (windowInput && document.activeElement !== windowInput) windowInput.value = active?.posterWindow || '';
  $('poster-hint').textContent = ready
    ? `将用${ccb ? '建行海报' : '通用海报'}，按「${contractTitle(active)}」生成。`
    : '先在第一步上传合同。产品代码用上面填的那一格。';
}

const posterTemplateLoads = new Map();
let posterSaveUrl = '';

function posterTemplateUrl(format) {
  return format === 'ccb' ? './assets/poster-template-ccb.pptx?v=2' : './assets/poster-template.pptx?v=30';
}

function loadPosterTemplate(format) {
  const url = posterTemplateUrl(format);
  if (!posterTemplateLoads.has(url)) {
    posterTemplateLoads.set(url, fetch(url).then(response => {
      if (!response.ok) throw new Error('海报模板没有读出来。');
      return response.arrayBuffer();
    }).catch(error => {
      posterTemplateLoads.delete(url);
      throw error;
    }));
  }
  return posterTemplateLoads.get(url);
}

function offerPoster(bytes, name) {
  if (posterSaveUrl) URL.revokeObjectURL(posterSaveUrl);
  const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
  posterSaveUrl = URL.createObjectURL(blob);
  const box = $('poster-save');
  box.hidden = false;
  box.replaceChildren();
  const link = document.createElement('a');
  link.className = 'primary';
  link.href = posterSaveUrl;
  link.download = name;
  link.textContent = '保存海报';
  box.append('若没有自动开始下载，', link);
  const click = link.cloneNode(true);
  document.body.appendChild(click);
  click.click();
  click.remove();
}

async function downloadPoster() {
  const error = $('poster-error');
  error.hidden = true;
  const active = activeContract();
  if (!active?.rows?.length) {
    error.hidden = false;
    error.textContent = '先在第一步上传合同。';
    return;
  }
  const button = $('download-poster');
  button.disabled = true;
  $('poster-hint').textContent = '正在生成海报…';
  try {
    const format = posterFormat();
    const buffer = await loadPosterTemplate(format);
    readLiveElements();
    const bytes = await buildPoster(new Uint8Array(buffer.slice(0)), {
      elements: active.rows,
      channel: channel(),
      format,
      code: active.manual.code || '',
      date: active.posterDate || '',
      window: active.posterWindow || '',
      salesCode: active.manual.salesCode || '',
    });
    offerPoster(bytes, posterFileName(elementValue('产品名称'), state.asOf, format));
    renderPoster();
  } catch (failure) {
    error.hidden = false;
    error.textContent = failure.message || '海报没有生成。';
    $('poster-hint').textContent = '海报没有生成，请再点一次下载。';
    button.disabled = !activeContract()?.rows?.length;
  }
}

function renderOnePagers() {
  $('onepager-list').innerHTML = state.onePagers.map((file, index) => `
    <div class="file-entry"><span>${escapeHtml(file.name)}</span><button type="button" data-remove="${index}" class="text-button">移除</button></div>
  `).join('');
  $('run').disabled = state.onePagers.length === 0;
  const riskBit = selectedRiskProduct() ? '并写入选中产品的「产品表现」数值。' : (state.riskExcel ? '已上传风险指标表，请选择产品后再写入表现句。' : '');
  $('compare-hint').textContent = state.onePagers.length
    ? `${riskHint()}将用${state.variant === 'ccb' ? '建行版' : '通用版'}公司介绍，按 ${state.asOf} 的经理年限核对 ${state.onePagers.length} 份一页通。${riskBit}`
    : '选择文件后开始核对。';
}

function onePagerDownloadName(fileName) {
  return downloadName(fileName, { productName: elementValue('产品名称'), asOf: state.asOf });
}

function riskHint() {
  const risk = elementValue('产品风险等级');
  if (!risk) return '还没上传合同，这次只核对公司和经理介绍。';
  return '产品要素、投资经理名单和底部风险揭示都会按合同修改。';
}

function renderResults(results) {
  const changed = results.filter(item => item.changed).length;
  const managers = results.reduce((total, item) => total + item.managers.filter(manager => manager.status !== 'unchanged').length, 0);
  const elementsChanged = results.filter(item => item.elementLabels?.length).length;
  $('results').innerHTML = `
    <div class="summary">
      <div><span>一页通</span><strong>${results.length}</strong></div>
      <div><span>有修改</span><strong>${changed}</strong></div>
      <div><span>经理简介已改</span><strong>${managers}</strong></div>
      <div><span>产品要素已改</span><strong>${elementsChanged}</strong></div>
    </div>
    ${changed > 1 ? '<button id="download-zip" class="secondary" type="button">打包下载全部一页通</button>' : ''}
    ${results.map((item, index) => `
      <article class="result">
        <h3>${escapeHtml(item.fileName)}</h3>
        <p>${item.changed ? `写了 ${item.changeCount} 处修改。` : '介绍、产品要素和风险揭示已经一致，原文件没有改。'}
          ${item.companyLabels.length ? `公司介绍改动：${escapeHtml(item.companyLabels.join('、'))}。` : ''}
          ${item.elementLabels?.length ? `产品要素改动：${escapeHtml(item.elementLabels.join('、'))}。` : ''}
          ${item.riskUpdated ? '风险揭示已按要素表修改。' : ''}
          ${item.lockUpdated ? '锁定期天数已按要素表修改。' : ''}
          ${item.performanceUpdated ? '产品表现已按风险指标表修改。' : ''}</p>
        ${item.performancePreview ? `<div class="diff"><del>${escapeHtml(item.performancePreview.before)}</del>\n<ins>${escapeHtml(item.performancePreview.after)}</ins></div>` : ''}
        ${item.managers.map(manager => `<p><span class="badge ${manager.status}">${manager.status === 'updated' ? '已修改' : manager.status === 'inserted' ? '已补入' : manager.status === 'removed' ? '已删除' : '一致'}</span>${escapeHtml(manager.name)} ${(manager.calculations || []).map(calc => `${calc.label} ${calc.years}`).join(' · ')}</p>${manager.status === 'unchanged' ? '' : `<div class="diff"><del>${escapeHtml(manager.before || '（空）')}</del>\n<ins>${escapeHtml(manager.after || '（已删除）')}</ins></div>`}`).join('')}
        ${item.warnings.map(warning => `<p class="warn">${escapeHtml(warning)}</p>`).join('')}
        ${item.changed ? `<button class="primary" type="button" data-download="${index}">下载一页通</button>` : ''}
      </article>
    `).join('')}
  `;
  $('results').querySelectorAll('[data-download]').forEach(button => {
    button.addEventListener('click', () => {
      const item = results[Number(button.dataset.download)];
      saveBlob(item.bytes, onePagerDownloadName(item.fileName), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    });
  });
  $('download-zip')?.addEventListener('click', async () => {
    const zip = new JSZip();
    const used = new Set();
    results.filter(item => item.changed).forEach(item => {
      let name = onePagerDownloadName(item.fileName);
      if (used.has(name)) {
        const stem = name.replace(/\.docx$/i, '');
        let index = 2;
        while (used.has(`${stem}（${index}）.docx`)) index += 1;
        name = `${stem}（${index}）.docx`;
      }
      used.add(name);
      zip.file(name, item.bytes);
    });
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    saveBlob(bytes, `介绍修订-${state.asOf}.zip`, 'application/zip');
  });
}

let reviewGeneration = 0;

function clearResults() {
  $('results').replaceChildren();
}

function followContract() {
  const contract = activeContract();
  if (!contract) {
    state.onePagers = [];
    state.reviewedContractId = null;
    renderOnePagers();
    clearResults();
    $('compare-hint').textContent = '合同已经移除，对应的一页通也清掉了。';
    $('run').disabled = true;
    return;
  }
  if (!state.onePagers.length) {
    state.reviewedContractId = null;
    clearResults();
    return;
  }
  if (state.reviewedContractId === contract.id) return;
  runReview();
}

async function runReview() {
  const generation = ++reviewGeneration;
  const contractId = state.activeId;
  $('run-error').hidden = true;
  $('run').disabled = true;
  $('compare-hint').textContent = '正在按当前合同改一页通…';
  try {
    const paragraphs = state.companyParagraphs[state.variant] || [];
    const companyTextById = Object.fromEntries(paragraphs.map(paragraph => [paragraph.id, paragraph.text]));
    const elements = readLiveElements();
    const results = [];
    for (const file of state.onePagers) {
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        results.push(await reviewOnePager({
          bytes, fileName: file.name, companyBytes: state.files[state.variant].bytes, variant: state.variant,
          records: state.records, asOf: state.asOf, companyTextById,
          elementRisk: elementValue('产品风险等级'),
          elements,
          productCode: activeContract()?.manual.code || '',
          performanceProduct: (() => {
            const selected = selectedRiskProduct();
            if (!selected) return null;
            const official = officialProductName(elementValue('产品名称')) || state.officialName || '';
            const code = activeContract()?.manual.code || state.onePagerCode || '';
            const current = productFitsCurrent(selected, official, code)
              ? selected
              : matchRiskProduct(state.riskProducts, [official, code, performanceQuery()].filter(Boolean).join(' '));
            if (!current) return null;
            if (!productFitsCurrent(current, official, code) && state.previewKind !== 'ccb') return null;
            return { ...current, officialName: previewProductName(current) };
          })(),
        }));
      } catch (error) {
        results.push({
          fileName: file.name, changed: false, bytes: new Uint8Array(), warnings: [error.message || '核对失败。'],
          managers: [], companyLabels: [], elementLabels: [], riskUpdated: false, lockUpdated: false,
          performanceUpdated: false, performancePreview: null, changeCount: 0,
        });
      }
    }
    if (generation !== reviewGeneration || state.activeId !== contractId) return;
    state.reviewedContractId = contractId;
    renderResults(results);
    $('compare-hint').textContent = '核对完成。下载的 Word 带修订痕迹，打开后在「审阅」里选「所有标记」就能看到红字。';
  } catch (error) {
    if (generation !== reviewGeneration) return;
    $('run-error').hidden = false;
    $('run-error').textContent = error.message || '核对失败。';
    $('compare-hint').textContent = '核对没有完成。';
  } finally {
    if (generation === reviewGeneration) $('run').disabled = state.onePagers.length === 0;
  }
}

function refreshVisibleBios() {
  for (const card of $('manager-preview').querySelectorAll('.manager-card[data-id]')) {
    const record = state.records.find(item => item.id === card.dataset.id);
    const area = card.querySelector('[data-field="biography"]');
    if (!record || !area || document.activeElement === area) continue;
    area.value = safeRefresh(record).text;
    paintYears(card, record);
  }
}

function onManagerEdit(target) {
  const card = target.closest('.manager-card');
  if (!card || !target.dataset.field) return;
  const record = state.records.find(item => item.id === card.dataset.id);
  if (!record) return;
  record[target.dataset.field] = target.value;
  paintYears(card, record);
  if (target.dataset.field !== 'biography') {
    const area = card.querySelector('[data-field="biography"]');
    if (area && document.activeElement !== area) area.value = safeRefresh(record).text;
  }
  markDirty('managers');
}

async function resetCompany(variant) {
  const draft = await loadDraft();
  draft.company[variant] = {};
  await writeStored(DRAFT_KEY, { ...draft, records: recordsDiffer() ? state.records.map(cloneRecord) : null });
  for (const paragraph of state.companyParagraphs[variant]) paragraph.text = state.companyBase[variant][paragraph.id];
  state.company[variant] = companySections(selectVariant(state.companyParagraphs[variant], variant));
  renderCompany(variant);
  markDirty(variant);
}

async function resetManagers() {
  state.records = state.parsedRecords.map(cloneRecord);
  renderManagers();
  markDirty('managers');
}

function bind() {
  $('as-of').value = state.asOf;
  $('variant').value = state.variant;
  $('as-of').addEventListener('change', () => {
    if (!$('as-of').value) return;
    state.asOf = $('as-of').value;
    localStorage.setItem('intro-as-of', state.asOf);
    refreshVisibleBios();
    renderOnePagers();
  });
  $('use-today').addEventListener('click', () => {
    state.asOf = shanghaiToday();
    $('as-of').value = state.asOf;
    localStorage.setItem('intro-as-of', state.asOf);
    refreshVisibleBios();
    renderOnePagers();
  });
  $('variant').addEventListener('change', () => {
    state.variant = $('variant').value;
    localStorage.setItem('intro-variant', state.variant);
    state.contracts.forEach(refreshContract);
    renderElements();
    renderOnePagers();
    scheduleSave();
  });
  $('manager-search').addEventListener('input', renderManagers);
  document.querySelector('.cards').addEventListener('click', event => {
    const opener = event.target.closest('[data-open-panel]');
    if (!opener) return;
    const panel = opener.dataset.openPanel;
    state.openCard = state.openCard === panel ? null : panel;
    if (state.openCard === 'general' || state.openCard === 'ccb') {
      state.variant = state.openCard;
      $('variant').value = state.variant;
      localStorage.setItem('intro-variant', state.variant);
      state.contracts.forEach(refreshContract);
      renderElements();
      renderOnePagers();
      scheduleSave();
    }
    applyOpenCard();
  });
  $('add-manager').addEventListener('click', () => {
    const record = normalizeRecord({ id: `custom-${Date.now()}`, name: '', biography: '', sheet: '网页' }, 0);
    state.records.unshift(record);
    $('manager-search').value = '';
    renderManagers();
    $('manager-preview').querySelector(`[data-id="${CSS.escape(record.id)}"] [data-field="name"]`)?.focus();
    markDirty('managers');
  });
  $('baseline').addEventListener('input', event => {
    const panel = event.target.closest('[data-company-variant]');
    const uid = event.target?.dataset?.uid;
    if (!panel || !uid) return;
    const found = findTagged(panel.dataset.companyVariant, uid);
    if (!found) return;
    const variant = panel.dataset.companyVariant;
    if (found.entry) spliceClause(variant, found.entry, event.target.value);
    else {
      const paragraph = state.companyParagraphs[variant].find(item => item.id === found.note.paragraphId);
      if (paragraph) paragraph.text = event.target.value;
      found.note.text = event.target.value;
    }
    markDirty(variant);
  });
  $('manager-preview').addEventListener('input', event => onManagerEdit(event.target));
  $('manager-preview').addEventListener('change', event => {
    if (event.target?.dataset?.field === 'workStart' || event.target?.dataset?.field === 'investmentStart') onManagerEdit(event.target);
  });
  $('manager-preview').addEventListener('click', event => {
    const remove = event.target.closest('[data-remove-manager]');
    if (!remove) return;
    state.records = state.records.filter(record => record.id !== remove.dataset.removeManager);
    renderManagers();
    markDirty('managers');
  });
  $('reset-managers').addEventListener('click', resetManagers);
  $('reset-general').addEventListener('click', () => resetCompany('general'));
  $('reset-ccb').addEventListener('click', () => resetCompany('ccb'));
  for (const key of LIBRARY_KEYS) $(`save-${key}`).addEventListener('click', () => saveShared(key));
  $('download-managers').addEventListener('click', async () => {
    const rows = preparedRecords().map(item => ({
      ...item.record,
      biography: item.text,
      investmentDigits: item.calculations.some(calc => calc.kind === 'investment' && !Number.isInteger(calc.years)) ? 1 : 0,
    }));
    saveBlob(await buildManagerWorkbook(rows), `经理介绍-年限截至${state.asOf}.xlsx`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  });
  $('download-general').addEventListener('click', () => downloadCompany('general'));
  $('download-ccb').addEventListener('click', () => downloadCompany('ccb'));
  $('onepager-file').addEventListener('change', event => { addOnePagers(event.target.files); event.target.value = ''; });
  $('risk-excel-file').addEventListener('change', event => {
    const file = event.target.files?.[0];
    event.target.value = '';
    if (file) readRiskExcel(file);
  });
  $('risk-product').addEventListener('change', () => {
    state.riskProductId = $('risk-product').value || '';
    renderRiskExcel();
    renderOnePagers();
  });
  bindDrop($('risk-excel-drop'), files => {
    const file = files.find(item => /\.xlsx?$/i.test(item.name));
    if (file) readRiskExcel(file);
    else if (files.length) {
      $('risk-excel-error').hidden = false;
      $('risk-excel-error').textContent = '风险指标请使用 Excel 文件（.xls 或 .xlsx）。';
    }
  });
  $('contract-file').addEventListener('change', event => {
    const files = [...(event.target.files || [])];
    event.target.value = '';
    if (files.length) readContracts(files);
  });
  bindDrop($('contract-drop'), files => { if (files.length) readContracts(files); });
  $('contract-list').addEventListener('click', event => {
    const open = event.target.closest('[data-open-contract]');
    const remove = event.target.closest('[data-remove-contract]');
    if (open && open.dataset.openContract !== state.activeId) {
      activateContract(open.dataset.openContract);
      renderElements();
      scheduleSave();
      followContract();
    }
    if (remove) {
      const removedId = remove.dataset.removeContract;
      const reviewed = state.reviewedContractId === removedId;
      state.contracts = state.contracts.filter(contract => contract.id !== removedId);
      if (state.activeId === removedId) activateContract(state.contracts[0]?.id || null);
      renderElements();
      scheduleSave();
      if (!state.contracts.length || reviewed) {
        state.reviewedContractId = null;
        followContract();
      }
    }
  });
  $('product-code').addEventListener('input', () => {
    const code = $('product-code').value.trim();
    state.manual.code = code;
    const contract = activeContract();
    if (contract) {
      contract.manual.code = code;
      const row = contract.rows.find(item => item.label === '产品名称');
      if (row) {
        row.value = nameWithCode(row.value, code);
        const area = $('element-table').querySelector('[data-element="产品名称"]');
        if (area) area.value = row.value;
      }
    }
    renderPoster();
    scheduleSave();
  });
  $('sales-risk').addEventListener('change', () => {
    state.manual.salesCode = $('sales-risk').value;
    if (state.riskTouched) setElementValue('产品风险等级', applySalesRating(elementValue('产品风险等级'), state.manual.salesCode));
    else applyGeneratedRows();
    const risk = $('element-table').querySelector('[data-element="产品风险等级"]');
    if (risk) risk.value = elementValue('产品风险等级');
    renderOnePagers();
    scheduleSave();
  });
  $('reset-risk').addEventListener('click', () => {
    state.riskTouched = false;
    const contract = activeContract();
    if (contract) contract.riskTouched = false;
    applyGeneratedRows();
    renderElements();
    scheduleSave();
  });
  $('download-elements').addEventListener('click', async () => {
    if (!state.contracts.length) return;
    const used = new Set();
    const sheets = state.contracts.map((contract, index) => ({
      name: elementSheetName(contract, index, used),
      rows: contract.rows.map(row => [row.label, row.value]),
    }));
    const bytes = await buildElementWorkbook(sheets);
    const fileName = state.contracts.length === 1
      ? `${elementFileStem(state.contracts[0])}-产品要素表.xlsx`
      : `产品要素表-${state.contracts.length}只.xlsx`;
    saveBlob(bytes, fileName, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  });
  $('element-table').addEventListener('input', event => {
    const param = event.target?.dataset?.perfParam;
    if (param) {
      const contract = activeContract();
      if (!contract) return;
      ensurePerfState(contract);
      contract.perfParams[param] = event.target.value;
      applyPerfFill(contract);
      renderOnePagers();
      renderPoster();
      scheduleSave();
      return;
    }
    const label = event.target?.dataset?.element;
    if (!label) return;
    setElementValue(label, event.target.value);
    if (label === '业绩报酬') {
      const contract = activeContract();
      if (contract) {
        ensurePerfState(contract);
        if (!perfParamsFilled(contract.perfParams)) {
          contract.perfOriginal = event.target.value;
          const next = perfParamControls(contract);
          const current = $('element-table').querySelector('.perf-fee-params');
          if (current && current.outerHTML !== next) {
            if (next) current.outerHTML = next;
            else current.remove();
          } else if (!current && next) {
            event.target.insertAdjacentHTML('afterend', next);
          }
        }
      }
    }
    if (label === '产品名称') {
      state.nameTouched = true;
      const contract = activeContract();
      if (contract) {
        contract.nameTouched = true;
        const found = String(event.target.value || '').match(/[（(]\s*产品代码[：:]\s*([^）)]*?)\s*[）)]/);
        if (found || !/产品代码/.test(event.target.value)) {
          const code = found ? found[1].trim() : '';
          state.manual.code = code;
          contract.manual.code = code;
          if (document.activeElement !== $('product-code')) $('product-code').value = code;
        }
      }
    }
    if (label === '产品风险等级') {
      state.riskTouched = true;
      const contract = activeContract();
      if (contract) contract.riskTouched = true;
    }
    renderOnePagers();
    renderPoster();
    scheduleSave();
  });
  $('poster-format').addEventListener('change', () => {
    state.posterFormat = $('poster-format').value === 'ccb' ? 'ccb' : 'house';
    localStorage.setItem('poster-format', state.posterFormat);
    loadPosterTemplate(state.posterFormat);
    renderPoster();
  });
  loadPosterTemplate('house');
  loadPosterTemplate('ccb');
  $('poster-date').addEventListener('input', () => {
    const contract = activeContract();
    if (contract) contract.posterDate = $('poster-date').value;
    scheduleSave();
  });
  $('poster-window').addEventListener('input', () => {
    const contract = activeContract();
    if (contract) contract.posterWindow = $('poster-window').value;
    scheduleSave();
  });
  $('download-poster').addEventListener('click', downloadPoster);
  $('onepager-list').addEventListener('click', event => {
    const index = event.target?.dataset?.remove;
    if (index == null) return;
    state.onePagers.splice(Number(index), 1);
    renderOnePagers();
  });
  $('run').addEventListener('click', runReview);
  bindDrop($('onepager-drop'), addOnePagers);
}

bind();
reload();

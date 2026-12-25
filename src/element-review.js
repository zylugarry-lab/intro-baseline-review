import { alignLines, textDiff } from './diff.js';

const LABELS = [
  ['产品名称', /^产品名称$/],
  ['管理人', /^(?:集合|资产)?管理人$/],
  ['托管人', /^(?:集合|资产)?托管人$/],
  ['产品类型', /^(?:产品|计划)(?:类型|类别)$/],
  ['投资范围', /^投资范围$/],
  ['投资比例', /^投资比例$/],
  ['投资策略', /^投资策略$/],
  ['存续期', /^存续期(?:限)?$/],
  ['开放期', /^开放(?:期|安排)$/],
  ['参与/退出费率', /^(?:认购[/／]参与费率[，,]退出费率|参与[/／、]?退出(?:费率|费)|认购(?:[/／]参与)?(?:费率|费)|申购(?:费率|费))$/],
  ['首参金额', /^(?:首参金额|首次参与(?:最低)?金额|参与起点|认购起点)$/],
  ['产品费率', /^(?:产品费率|固定管理费率|管理费率)$/],
  ['业绩报酬', /^业绩报酬(?:计提基准|计提)?$/],
  ['产品风险等级', /^(?:产品)?风险(?:等级|评级)$/],
];

export function planElementEdits(paragraphs, rows) {
  const incoming = (rows || []).map(row => ({
    key: canonicalLabel(row?.label),
    value: String(row?.value || '').trim(),
  })).filter(row => row.key);
  if (!incoming.length) return { edits: [], warnings: [], labels: [] };
  const table = findElementTable(paragraphs);
  if (!table) return { edits: [], warnings: ['这份一页通里没有找到产品要素表，要素没有写入正文。'], labels: [] };
  const byKey = new Map();
  for (const row of table.rows) {
    const key = canonicalLabel(row.label);
    if (key && !byKey.has(key)) byKey.set(key, row);
  }
  const edits = [];
  const warnings = [];
  const labels = [];
  for (const item of incoming) {
    const current = byKey.get(item.key);
    if (!item.value) {
      if (current) warnings.push(`要素表里「${item.key}」是空的，一页通这一格没有改。`);
      continue;
    }
    if (!current) {
      warnings.push(`一页通的产品要素里没有「${item.key}」，没有补进表格。`);
      continue;
    }
    const valueParagraphs = current.values.filter(paragraph => paragraph.text.trim());
    if (!valueParagraphs.length) {
      warnings.push(`一页通的「${item.key}」没有可改的正文。`);
      continue;
    }
    const joined = valueParagraphs.map(paragraph => paragraph.text.trim()).join('\n');
    if (compact(joined) === compact(item.value)) continue;
    if (FEE_LABELS.has(item.key)) {
      const feeEdits = planFeeCellEdits(valueParagraphs, item.value, item.key);
      if (!feeEdits.length) continue;
      edits.push(...feeEdits);
      labels.push(item.key);
      continue;
    }
    const [first, ...rest] = valueParagraphs;
    const before = first.text.trim();
    edits.push({
      paragraphId: first.id,
      start: first.text.indexOf(before),
      before,
      after: item.value,
      label: item.key,
      source: 'element',
    });
    for (const paragraph of rest) {
      edits.push({ deleteParagraphId: paragraph.id, label: item.key, source: 'element' });
    }
    labels.push(item.key);
  }
  return { edits, warnings, labels };
}

export function productCodeOf(value) {
  const found = String(value || '').match(/[（(]\s*产品代码[：:]\s*([^）)]+?)\s*[）)]/);
  return found ? found[1].trim() : '';
}

export function planProductCodeEdits(paragraphs, code) {
  const next = String(code || '').trim();
  if (!next) return { edits: [], labels: [] };
  const edits = [];
  for (const paragraph of paragraphs) {
    const before = paragraph.text.trim();
    const match = before.match(/^(产品代码|产品代号)\s*[：:]\s*(\S.*?)\s*$/);
    if (!match) continue;
    const after = `${match[1]}：${next}`;
    if (compact(before) === compact(after)) continue;
    edits.push({
      paragraphId: paragraph.id,
      start: paragraph.text.indexOf(before),
      before,
      after,
      label: '产品代码',
      source: 'element',
    });
  }
  return { edits, labels: edits.length ? ['产品代码'] : [] };
}

export function planCoverNameEdits(paragraphs, productName) {
  const name = productTitle(productName);
  if (!name) return { edits: [], labels: [] };
  const title = [];
  for (const paragraph of paragraphs) {
    if (paragraph.part !== 'word/document.xml' || paragraph.tableId) continue;
    const text = paragraph.text.trim();
    if (!text) {
      if (title.length) break;
      continue;
    }
    if (!isCoverName(text)) break;
    title.push(paragraph);
    if (title.length >= 3) break;
  }
  if (!title.length) return { edits: [], labels: [] };
  const current = title.map(paragraph => paragraph.text.trim()).join('');
  if (compact(current) === compact(name)) return { edits: [], labels: [] };
  const [first, ...rest] = title;
  const before = first.text.trim();
  const edits = [{
    paragraphId: first.id,
    start: first.text.indexOf(before),
    before,
    after: name,
    label: '产品名称',
    source: 'element',
  }];
  for (const paragraph of rest) edits.push({ deleteParagraphId: paragraph.id, label: '产品名称', source: 'element' });
  const oldName = compact(current);
  for (const paragraph of paragraphs) {
    if (paragraph.part === 'word/document.xml' || title.some(item => item.id === paragraph.id)) continue;
    const text = paragraph.text.trim();
    if (!text || compact(text) !== oldName) continue;
    edits.push({
      paragraphId: paragraph.id,
      start: paragraph.text.indexOf(text),
      before: text,
      after: name,
      label: '产品名称',
      source: 'element',
    });
  }
  return { edits, labels: ['产品名称'] };
}

function productTitle(value) {
  return String(value || '').split('\n')[0].replace(/[（(]\s*产品代码[：:][^）)]*[）)]/g, '').trim();
}

const LEGAL_PRODUCT_NAME = /国泰(?:君安|海通)[^，。；\n]{2,60}?集合资产管理计划/g;

/** Replace leftover template legal names. Keep comparable-strategy names that are not the current product. */
export function planProductNameSweep(paragraphs, officialName, keepNames = []) {
  const target = productTitle(officialName);
  if (!target) return { edits: [], labels: [] };
  const keep = new Set([compact(target), ...keepNames.map(name => compact(productTitle(name))).filter(Boolean)]);
  const edits = [];
  for (const paragraph of paragraphs || []) {
    const text = paragraph.text || '';
    if (!text.includes('集合资产管理计划')) continue;
    LEGAL_PRODUCT_NAME.lastIndex = 0;
    let match;
    while ((match = LEGAL_PRODUCT_NAME.exec(text))) {
      const found = match[0];
      if (keep.has(compact(found))) continue;
      edits.push({
        paragraphId: paragraph.id,
        start: match.index,
        before: found,
        after: target,
        label: '产品名称',
        source: 'element',
      });
    }
  }
  return { edits, labels: edits.length ? ['产品名称'] : [] };
}

function isCoverName(text) {
  const value = text.replace(/\s+/g, '');
  if (!value || value.length > 60) return false;
  if (/产品代码|有风险|须谨慎|本产品由|本材料|雄厚|销售机构|代销|披露|股东|注册资本/.test(value)) return false;
  if (value === '集合资产管理计划') return true;
  return /号/.test(value) && /计划|资产|QDII|FOF|债|君/.test(value);
}

function findElementTable(paragraphs) {
  const tables = new Map();
  for (const paragraph of paragraphs) {
    if (!paragraph.tableId || paragraph.rowIndex < 0) continue;
    const table = tables.get(paragraph.tableId) || { part: paragraph.part, rows: new Map() };
    const row = table.rows.get(paragraph.rowIndex) || [];
    row.push(paragraph);
    table.rows.set(paragraph.rowIndex, row);
    tables.set(paragraph.tableId, table);
  }
  let best = null;
  for (const table of tables.values()) {
    const rows = [...table.rows.entries()]
      .sort((left, right) => left[0] - right[0])
      .map(([, items]) => ({
        label: items.filter(item => item.cellIndex === 0).map(item => item.text).join('').trim(),
        values: items.filter(item => item.cellIndex > 0),
      }));
    const keys = rows.map(row => canonicalLabel(row.label)).filter(Boolean);
    if (!keys.includes('产品名称') || keys.length < 4) continue;
    const score = keys.length + (table.part === 'word/document.xml' ? 10 : 0);
    if (!best || score > best.score) best = { rows, score };
  }
  return best;
}

function canonicalLabel(text) {
  const value = String(text || '')
    .replace(/\s+/g, '')
    .replace(/（[^）]*）|\([^)]*\)/g, '')
    .replace(/[：:]/g, '');
  for (const [key, pattern] of LABELS) {
    if (pattern.test(value)) return key;
  }
  return '';
}

function compact(value) {
  return String(value || '').replace(/\s+/g, '').replace(/\(/g, '（').replace(/\)/g, '）');
}

const FEE_LABELS = new Set(['参与/退出费率', '产品费率', '业绩报酬']);

function planFeeCellEdits(paragraphs, value, label) {
  const next = String(value || '').trim();
  if (!next || !paragraphs.length) return [];
  if (label === '产品费率') return planProductFeeEdits(paragraphs, next);
  const targetLines = next.split('\n').map(line => line.trim()).filter(Boolean);
  if (paragraphs.length === 1) return replaceFeeParagraph(paragraphs[0], next, label);
  if (paragraphs.length === targetLines.length) {
    return paragraphs.flatMap((paragraph, index) => paragraphDiffEdits(paragraph, targetLines[index], label));
  }
  return alignFeeParagraphs(paragraphs, targetLines, next, label);
}

function planProductFeeEdits(paragraphs, value) {
  const management = feeRate(value, /(?:固定)?管理费率：\s*([\d.]+)\s*%/);
  const custody = feeRate(value, /托管费率：\s*([\d.]+)\s*%/);
  if (paragraphs.length === 1) {
    const current = paragraphs[0].text.trim();
    if (sameFeeRates(current, value) && compact(current).includes(compact(value))) return [];
    const next = rewriteProductFeeLine(current, management, custody, value);
    return paragraphDiffEdits(paragraphs[0], next, '产品费率');
  }
  const edits = [];
  for (const paragraph of paragraphs) {
    const current = paragraph.text.trim();
    let next = current;
    if (/^[\d.]+%\s*\/\s*年$/.test(current) && custody) {
      next = current.replace(/^[\d.]+%/, `${custody}%`);
    } else {
      next = rewriteProductFeeLine(current, management, custody, current);
    }
    edits.push(...paragraphDiffEdits(paragraph, next, '产品费率'));
  }
  return edits;
}

function rewriteProductFeeLine(current, management, custody, fallback) {
  let next = current;
  if (management) next = next.replace(/((?:固定)?管理费率：\s*)[\d.]+%/, `$1${management}%`);
  if (/托管费/.test(next)) next = next.replace(/托管费率?/, '托管费率');
  if (custody && /托管费率：\s*[\d.]+\s*%/.test(next)) {
    next = next.replace(/(托管费率：\s*)[\d.]+%/, `$1${custody}%`);
  }
  return next || fallback;
}

function alignFeeParagraphs(paragraphs, targetLines, value, label) {
  const pairs = alignLines(paragraphs.map(paragraph => paragraph.text.trim()), targetLines);
  const edits = [];
  let index = 0;
  let lastId = paragraphs[0].id;
  for (const pair of pairs) {
    if (pair.before != null && pair.after != null) {
      const paragraph = paragraphs[index++];
      lastId = paragraph.id;
      edits.push(...paragraphDiffEdits(paragraph, pair.after, label));
      continue;
    }
    if (pair.before != null) {
      const paragraph = paragraphs[index++];
      lastId = paragraph.id;
      if (feeTokensKept(paragraph.text, value)) continue;
      edits.push({ deleteParagraphId: paragraph.id, label, source: 'element' });
      continue;
    }
    if (pair.after) {
      edits.push({ insertAfterId: lastId, text: pair.after, label, source: 'element' });
    }
  }
  return edits;
}

function replaceFeeParagraph(paragraph, value, label) {
  const before = paragraph.text.trim();
  if (!before || compact(before) === compact(value)) return [];
  return [{
    paragraphId: paragraph.id,
    start: paragraph.text.indexOf(before),
    before,
    after: value,
    label,
    source: 'element',
  }];
}

function paragraphDiffEdits(paragraph, next, label) {
  const raw = paragraph.text;
  const before = raw.trim();
  const target = String(next || '').trim();
  if (!before || !target || before === target) return [];
  const startBase = raw.indexOf(before);
  return textDiff(before, target).map(edit => ({
    paragraphId: paragraph.id,
    start: startBase + edit.start,
    before: edit.before,
    after: edit.after,
    label,
    source: 'element',
  })).filter(edit => edit.before || edit.after);
}

function feeRate(text, pattern) {
  const found = String(text || '').match(pattern);
  return found ? found[1] : '';
}

function sameFeeRates(left, right) {
  const rates = text => [...String(text || '').matchAll(/(\d+(?:\.\d+)?)\s*%/g)].map(match => match[1]).join('|');
  return rates(left) === rates(right) && rates(left) !== '';
}

function feeTokensKept(text, value) {
  const tokens = String(text || '').match(/\d+(?:\.\d+)?%|R1|R2|F1|F2|R['’′]/g) || [];
  if (!tokens.length) return false;
  const target = String(value || '');
  return tokens.every(token => target.includes(token.replace(/[’′]/g, "'")) || target.includes(token));
}

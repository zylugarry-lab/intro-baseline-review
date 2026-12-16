/** Fill one-pager performance metrics from a 产品风险指标 / 各产品业绩 Excel row. */

const CLASSIC_PATTERN = /成立于\s*([\d/年月日.\-]+)\s*[，,]\s*最新累计净值为\s*([\d.]+)\s*元[，,]\s*年化收益为\s*([\d.]+)\s*%[，,]\s*最大回撤\s*([\d.]+)\s*%/;
const CCB_SENTENCE_PATTERN = /产品截至\s*([\d/年月日.\-]+)\s*[，,]\s*集合计划单位净值为\s*([\d.]+)\s*元[，,]\s*累计增长率为\s*([\d.]+)\s*%[，,]\s*年化收益[率增长率]*\s*([\d.]+)\s*%/;
const DATA_ASOF_PATTERN = /数据截至\s*([\d/年月日.\-]+)/;
const LABEL_VALUE = {
  inception: /^(?:产品)?成立日期$/,
  growth: /^累计增长率$/,
  annual: /^年化收益(?:率|增长率)?$/,
};

const HEADER_ALIASES = {
  code: [/产品代码/, /组合代码/, /^代码$/],
  name: [/产品名称/, /组合名称/, /计划名称/, /^名称$/],
  inception: [/成立日期/, /成立日/, /成立时间/],
  endDate: [/结束日期/, /净值日期/, /截至日期/, /截止日/],
  annualReturn: [/区间年化收益率/, /年化收益率/, /年化收益/],
  periodReturn: [/区间收益率by复权/, /区间收益率/],
  nav: [/累计单位净值/, /最新累计净值/, /^累计净值$/],
  unitNav: [/^单位净值$/],
  maxDrawdown: [/最大回撤/],
};

function compactHeader(value) {
  return String(value || '').normalize('NFKC').replace(/[\s:：()（）【】[\]]/g, '');
}

export function riskHeaderKey(value) {
  const text = compactHeader(value);
  if (!text) return '';
  for (const [key, patterns] of Object.entries(HEADER_ALIASES)) {
    if (patterns.some(pattern => pattern.test(text))) return key;
  }
  return '';
}

function excelSerialToIso(value) {
  if (!Number.isFinite(value) || value < 20000 || value > 80000) return '';
  const day = Math.floor(value);
  const offset = day - (day >= 60 ? 1 : 0);
  const date = new Date(Date.UTC(1899, 11, 31) + offset * 86400000);
  if (date.getUTCFullYear() < 1900 || date.getUTCFullYear() > 2200) return '';
  return date.toISOString().slice(0, 10);
}

export function parseDateValue(value) {
  if (value == null || value === '') return '';
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${value.getUTCFullYear()}-${String(value.getUTCMonth() + 1).padStart(2, '0')}-${String(value.getUTCDate()).padStart(2, '0')}`;
  }
  if (typeof value === 'number') return excelSerialToIso(value);
  const text = String(value).trim();
  const match = text.match(/^(\d{4})[年/.\-](\d{1,2})[月/.\-](\d{1,2})/);
  if (match) {
    const iso = `${match[1]}-${match[2].padStart(2, '0')}-${match[3].padStart(2, '0')}`;
    const [year, month, day] = iso.split('-').map(Number);
    const parsed = new Date(Date.UTC(year, month - 1, day));
    return parsed.getUTCFullYear() === year && parsed.getUTCMonth() === month - 1 && parsed.getUTCDate() === day ? iso : '';
  }
  if (/^\d{8}$/.test(text)) return `${text.slice(0, 4)}-${text.slice(4, 6)}-${text.slice(6, 8)}`;
  return '';
}

export function endDateFromFileName(name) {
  const match = String(name || '').match(/(?:截止|截至)(\d{4})(\d{2})(\d{1,2})/);
  if (!match) return '';
  return `${match[1]}-${match[2]}-${match[3].padStart(2, '0')}`;
}

function parseNumberValue(value) {
  if (value == null || value === '') return null;
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  const text = String(value).trim().replace(/,/g, '').replace(/%$/, '');
  if (!text || text === '-') return null;
  const number = Number(text);
  return Number.isFinite(number) ? number : null;
}

/** Percent fields in the view are stored as fractions (0.0228 → 2.28%). Accept already-percent values too. */
function asFraction(value) {
  if (value == null || !Number.isFinite(value)) return null;
  if (Math.abs(value) > 1.5) return value / 100;
  return value;
}

export function formatInceptionDate(iso) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso || '')) return '';
  const [year, month, day] = iso.split('-');
  return `${year}/${month}/${day}`;
}

export function formatChineseDate(iso) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso || '')) return '';
  const [year, month, day] = iso.split('-').map(Number);
  return `${year}年${month}月${day}日`;
}

export function formatSlashDate(iso) {
  return formatInceptionDate(iso);
}

export function formatNav(value, digits = 4) {
  if (value == null || !Number.isFinite(value)) return '';
  return trimFixed(value, digits);
}

export function formatUnitNav(value) {
  if (value == null || !Number.isFinite(value)) return '';
  return value.toFixed(4);
}

export function formatPercent(value, digits) {
  const fraction = asFraction(value);
  if (fraction == null) return '';
  return trimFixed(fraction * 100, digits);
}

export function formatPercentFixed(value, digits) {
  const fraction = asFraction(value);
  if (fraction == null) return '';
  return (fraction * 100).toFixed(digits);
}

function trimFixed(value, digits) {
  const fixed = value.toFixed(digits);
  return fixed.replace(/(\.\d*?[1-9])0+$/, '$1').replace(/\.0+$/, '');
}

export function productTokens(query) {
  const text = String(query || '').normalize('NFKC');
  const tokens = new Set();
  const code = text.match(/\b\d{5,6}\b/)?.[0];
  if (code) tokens.add(code);
  for (const match of text.matchAll(/\d{1,2}M\d{2,4}/gi)) tokens.add(match[0].toUpperCase());
  for (const match of text.matchAll(/ALPHA\s*\d+/gi)) tokens.add(match[0].replace(/\s+/g, '').toUpperCase());
  for (const match of text.matchAll(/[A-Za-z]*\d+[A-Za-z]*号?/g)) {
    const token = match[0].replace(/号$/, '');
    if (token.length >= 3) tokens.add(token.toUpperCase());
  }
  const short = text
    .replace(/国泰海通|国泰君安|集合资产管理计划|资产管理计划/g, '')
    .replace(/[（(].*?[）)]/g, '')
    .replace(/【.*?】/g, '')
    .replace(/\s+/g, '');
  if (short.length >= 4) tokens.add(short);
  const nameCore = short.match(/[\u4e00-\u9fffA-Za-z].{1,40}?(?:\d+[A-Za-z]*\d*号?|[A-Za-z]*\d+[A-Za-z]*号?)/)?.[0];
  if (nameCore) tokens.add(nameCore);
  return [...tokens].filter(Boolean);
}

function scoreProduct(product, query) {
  const hay = `${product.code || ''} ${product.name || ''}`.normalize('NFKC');
  const tokens = productTokens(query);
  if (!tokens.length) return 0;
  let score = 0;
  for (const token of tokens) {
    if (product.code && product.code === token) score += 100;
    else if (hay.toUpperCase().includes(String(token).toUpperCase())) score += Math.min(50, String(token).length + 5);
  }
  return score;
}

export function matchRiskProduct(products, query) {
  const list = products || [];
  if (!list.length) return null;
  if (!String(query || '').trim()) return list.length === 1 ? list[0] : null;
  let best = null;
  let bestScore = 0;
  for (const product of list) {
    const score = scoreProduct(product, query);
    if (score > bestScore) {
      best = product;
      bestScore = score;
    }
  }
  return bestScore > 0 ? best : null;
}

/** Prefer the comparable-strategy sentence product (e.g. ALPHA7) when present in the one-pager. */
export function metricsQueryFromParagraphs(paragraphs, fallback = '') {
  for (const paragraph of paragraphs || []) {
    const text = paragraph.text || '';
    const ccb = text.match(/([^\s，,。；;]{4,40})产品截至/);
    if (ccb) return ccb[1];
    const classic = text.match(CLASSIC_PATTERN);
    if (classic) {
      const prefix = text.slice(0, classic.index).replace(/^[Øø]\s*/, '');
      if (prefix.trim()) return prefix.trim();
    }
  }
  return fallback;
}

export function buildPerformanceValues(product) {
  if (!product) return null;
  const inception = formatInceptionDate(product.inception);
  const nav = formatNav(product.nav);
  const annualReturn = formatPercent(product.annualReturn, 2);
  const maxDrawdown = formatPercent(product.maxDrawdown, 4);
  const missing = [];
  if (!inception) missing.push('成立日期');
  if (!nav) missing.push('累计单位净值');
  if (!annualReturn) missing.push('年化收益');
  if (!maxDrawdown) missing.push('最大回撤');
  return {
    inception,
    nav,
    annualReturn,
    maxDrawdown,
    missing,
    ready: missing.length === 0,
  };
}

export function buildCcbMetricsValues(product) {
  if (!product) return null;
  const asOfIso = product.endDate || '';
  const asOfChinese = formatChineseDate(asOfIso);
  const asOfSlash = formatSlashDate(asOfIso);
  const inceptionChinese = formatChineseDate(product.inception);
  const unitNav = formatUnitNav(product.unitNav ?? product.nav);
  const growth = formatPercentFixed(product.periodReturn, 2);
  const annual = formatPercentFixed(product.annualReturn, 2);
  const missing = [];
  if (!asOfIso) missing.push('结束日期');
  if (!unitNav) missing.push('单位净值');
  if (!growth) missing.push('区间收益率');
  if (!annual) missing.push('年化收益');
  return {
    asOfIso,
    asOfChinese,
    asOfSlash,
    inceptionChinese,
    unitNav,
    growth,
    annual,
    missing,
    ready: missing.length === 0,
  };
}

export function formatPerformanceSentence(prefix, values) {
  if (!values?.ready) return '';
  const head = String(prefix || '').replace(/\s+$/, '');
  return `${head}成立于${values.inception}，最新累计净值为${values.nav}元，年化收益为${values.annualReturn}%，最大回撤${values.maxDrawdown}%。`;
}

export function formatCcbSentence(prefix, values) {
  if (!values?.ready) return '';
  const head = String(prefix || '').replace(/\s+$/, '');
  return `${head}产品截至${values.asOfChinese}，集合计划单位净值为${values.unitNav} 元，累计增长率为${values.growth}%，年化收益率${values.annual}%。`;
}

export function findPerformanceParagraph(paragraphs) {
  const body = (paragraphs || []).filter(paragraph => paragraph.part === 'word/document.xml');
  const scored = [];
  for (let index = 0; index < body.length; index += 1) {
    const paragraph = body[index];
    const text = paragraph.text || '';
    if (!CLASSIC_PATTERN.test(text)) continue;
    let score = 1;
    if (/产品表现/.test(text)) score += 5;
    const prev = body[index - 1]?.text || '';
    if (/产品表现/.test(prev)) score += 8;
    scored.push({ paragraph, score });
  }
  scored.sort((a, b) => b.score - a.score);
  return scored[0]?.paragraph || null;
}

function pushReplace(edits, paragraph, before, after, label) {
  if (!paragraph || before == null || after == null || before === after) return;
  const start = paragraph.text.indexOf(before);
  if (start < 0) return;
  edits.push({
    paragraphId: paragraph.id,
    start,
    before,
    after,
    label,
    source: 'performance',
  });
}

function planClassicPerformanceEdits(paragraphs, product) {
  const values = buildPerformanceValues(product);
  if (!values?.ready) return { edits: [], warnings: [], preview: null, values };
  const paragraph = findPerformanceParagraph(paragraphs);
  if (!paragraph) return { edits: [], warnings: [], preview: null, values };
  const match = paragraph.text.match(CLASSIC_PATTERN);
  if (!match) return { edits: [], warnings: [], preview: null, values };
  const prefix = paragraph.text.slice(0, match.index);
  const afterFull = formatPerformanceSentence(prefix, values);
  const before = match[0];
  const nextChunk = afterFull.slice(prefix.length);
  const preview = {
    kind: 'classic',
    productName: product.name || '',
    productCode: product.code || '',
    fields: values,
    before: paragraph.text,
    after: `${prefix}${nextChunk}${paragraph.text.slice(match.index + before.length)}`,
  };
  if (before === nextChunk) return { edits: [], warnings: [], preview, values, unchanged: true };
  return {
    edits: [{
      paragraphId: paragraph.id,
      start: match.index,
      before,
      after: nextChunk,
      label: '产品表现',
      source: 'performance',
    }],
    warnings: [],
    preview,
    values,
  };
}

function valueAfterLabel(paragraphs, labelPattern) {
  const body = (paragraphs || []).filter(paragraph => paragraph.part === 'word/document.xml');
  for (let index = 0; index < body.length; index += 1) {
    if (!labelPattern.test(String(body[index].text || '').trim())) continue;
    const next = body[index + 1];
    if (!next) continue;
    const text = String(next.text || '').trim();
    if (!text || LABEL_VALUE.inception.test(text) || LABEL_VALUE.growth.test(text) || LABEL_VALUE.annual.test(text)) continue;
    return next;
  }
  return null;
}

function planCcbMetricsEdits(paragraphs, product) {
  const values = buildCcbMetricsValues(product);
  if (!values) return { edits: [], warnings: ['还没有选中风险指标行。'], preview: null, values: null };
  if (!values.ready) {
    return {
      edits: [],
      warnings: [`建行零售指标缺${values.missing.join('、')}，同策略表现没有改。`],
      preview: null,
      values,
    };
  }
  const edits = [];
  const body = (paragraphs || []).filter(paragraph => paragraph.part === 'word/document.xml');
  let sentenceBefore = '';
  let sentenceAfter = '';
  for (const paragraph of body) {
    const match = paragraph.text.match(CCB_SENTENCE_PATTERN);
    if (!match) continue;
    const prefix = paragraph.text.slice(0, match.index);
    const nextChunk = formatCcbSentence(prefix, values).slice(prefix.length);
    sentenceBefore = paragraph.text;
    sentenceAfter = `${prefix}${nextChunk}${paragraph.text.slice(match.index + match[0].length)}`;
    pushReplace(edits, paragraph, match[0], nextChunk, '同策略产品表现');
    break;
  }
  const inceptionCell = valueAfterLabel(paragraphs, LABEL_VALUE.inception);
  if (inceptionCell && values.inceptionChinese) {
    pushReplace(edits, inceptionCell, inceptionCell.text, values.inceptionChinese, '产品成立日期');
  }
  const growthCell = valueAfterLabel(paragraphs, LABEL_VALUE.growth);
  if (growthCell) {
    const before = growthCell.text.match(/[\d.]+%?/)?.[0] || growthCell.text;
    pushReplace(edits, growthCell, before, `${values.growth}%`, '累计增长率');
  }
  const annualCell = valueAfterLabel(paragraphs, LABEL_VALUE.annual);
  if (annualCell) {
    const before = annualCell.text.match(/[\d.]+%?/)?.[0] || annualCell.text;
    pushReplace(edits, annualCell, before, `${values.annual}%`, '年化收益');
  }
  for (const paragraph of body) {
    const match = paragraph.text.match(DATA_ASOF_PATTERN);
    if (!match) continue;
    pushReplace(edits, paragraph, match[1], values.asOfSlash, '数据截至');
  }
  if (!sentenceBefore && !edits.length) {
    return {
      edits: [],
      warnings: ['这份一页通里没有找到建行零售「产品截至…单位净值…累计增长率…年化」表述或对应表格，没有改。'],
      preview: null,
      values,
    };
  }
  const preview = {
    kind: 'ccb',
    productName: product.name || '',
    productCode: product.code || '',
    fields: values,
    before: sentenceBefore || edits.map(edit => edit.before).join(' / '),
    after: sentenceAfter || edits.map(edit => edit.after).join(' / '),
  };
  return { edits, warnings: [], preview, values, unchanged: edits.length === 0 };
}

export function planPerformanceEdits(paragraphs, product) {
  if (!product) return { edits: [], warnings: ['还没有选中风险指标行。'], preview: null, values: null };
  const classic = planClassicPerformanceEdits(paragraphs, product);
  const ccb = planCcbMetricsEdits(paragraphs, product);
  const edits = [...classic.edits, ...ccb.edits];
  const warnings = [];
  if (!classic.preview && classic.values && !classic.values.ready && !ccb.edits.length && !ccb.preview) {
    /* classic incomplete is fine when CCB path applies */
  }
  if (ccb.warnings?.length && !ccb.edits.length && !ccb.unchanged && !classic.edits.length && !classic.unchanged) {
    warnings.push(...ccb.warnings);
  }
  if (!edits.length && !classic.unchanged && !ccb.unchanged && !classic.preview && !ccb.preview) {
    const classicMissing = classic.values && !classic.values.ready;
    if (classicMissing && ccb.values && !ccb.values.ready) {
      warnings.push(`风险指标缺字段，产品和建行零售表现都没有改。`);
    } else if (!classic.preview && !ccb.preview) {
      warnings.push('一页通里没有找到可写入的产品表现/同策略表现句式。');
    }
  }
  const preview = ccb.preview || classic.preview;
  const values = {
    classic: classic.values,
    ccb: ccb.values,
  };
  return { edits, warnings, preview, values, unchanged: !edits.length && Boolean(classic.unchanged || ccb.unchanged) };
}

export function productsFromMatrix(matrix, { sheet = '', sheetIndex = 0, defaultEndDate = '' } = {}) {
  const rows = matrix || [];
  let headerRow = -1;
  let header = null;
  for (let index = 0; index < Math.min(rows.length, 40); index += 1) {
    const map = new Map();
    for (let column = 0; column < (rows[index] || []).length; column += 1) {
      const key = riskHeaderKey(rows[index][column]);
      if (key && !map.has(key)) map.set(key, column);
    }
    if (map.has('name') && (map.has('nav') || map.has('unitNav') || map.has('annualReturn') || map.has('periodReturn') || map.has('maxDrawdown'))) {
      headerRow = index;
      header = map;
      break;
    }
  }
  if (!header) return { products: [], warnings: ['没有识别到产品风险指标表头（需要产品名称，以及净值/收益率等列）。'] };
  const products = [];
  const warnings = [];
  for (let index = headerRow + 1; index < rows.length; index += 1) {
    const row = rows[index] || [];
    const name = String(row[header.get('name')] ?? '').trim();
    const code = header.has('code') ? String(row[header.get('code')] ?? '').trim() : '';
    if (!name && !code) continue;
    if (/^指标名称$|^指标说明$/.test(name)) break;
    if (!name) continue;
    const inception = header.has('inception') ? parseDateValue(row[header.get('inception')]) : '';
    const endDate = (header.has('endDate') ? parseDateValue(row[header.get('endDate')]) : '') || defaultEndDate;
    const nav = header.has('nav') ? parseNumberValue(row[header.get('nav')]) : null;
    const unitNav = header.has('unitNav') ? parseNumberValue(row[header.get('unitNav')]) : null;
    const annualReturn = header.has('annualReturn') ? parseNumberValue(row[header.get('annualReturn')]) : null;
    const periodReturn = header.has('periodReturn') ? parseNumberValue(row[header.get('periodReturn')]) : null;
    const maxDrawdown = header.has('maxDrawdown') ? parseNumberValue(row[header.get('maxDrawdown')]) : null;
    if (nav == null && unitNav == null && annualReturn == null && periodReturn == null && maxDrawdown == null) continue;
    products.push({
      id: `${sheetIndex + 1}-${index + 1}`,
      row: index + 1,
      sheet,
      code,
      name,
      inception,
      endDate,
      nav,
      unitNav,
      annualReturn: asFraction(annualReturn),
      periodReturn: asFraction(periodReturn),
      maxDrawdown: asFraction(maxDrawdown),
    });
  }
  if (!products.length) warnings.push('表头下方没有读到产品行。');
  return { products, warnings };
}

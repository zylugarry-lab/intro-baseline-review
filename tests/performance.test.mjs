import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import JSZip from 'jszip';
import {
  buildPerformanceValues,
  formatPercent,
  matchRiskProduct,
  planPerformanceEdits,
  productTokens,
  riskHeaderKey,
} from '../src/performance.js';
import { parseRiskMetricsWorkbook } from '../src/risk-excel.js';
import { readDocxParagraphs, reviewOnePager } from '../src/review.js';

const require = createRequire(import.meta.url);
globalThis.DOMParser = DOMParser;
globalThis.XMLSerializer = XMLSerializer;
globalThis.JSZip = JSZip;
globalThis.XLSX = require('xlsx');

const root = new URL('../', import.meta.url);
const read = name => new Uint8Array(readFileSync(new URL(name, root)));
const AS_OF = '2026-12-15';
let failed = 0;

function check(condition, message) {
  if (condition) console.log(`  ok  ${message}`);
  else {
    failed += 1;
    console.error(`  FAIL ${message}`);
  }
}

check(riskHeaderKey('累计单位净值') === 'nav' && riskHeaderKey('区间年化收益率（365）') === 'annualReturn' && riskHeaderKey('最大回撤') === 'maxDrawdown', '风险指标列名别名识别');
check(riskHeaderKey('最新累计净值') === 'nav' && riskHeaderKey('年化收益') === 'annualReturn' && riskHeaderKey('成立日') === 'inception', '常见别名也可识别');
check(formatPercent(0.0228, 2) === '2.28' && formatPercent(0.013546, 4) === '1.3546', '年化两位小数、回撤四位小数');
check(productTokens('【一页通  202612】国泰君安君享年华定开债12M122号（2）.docx').includes('12M122'), '从文件名抽出 12M122');

const riskFixture = await parseRiskMetricsWorkbook(read('tests/fixtures/risk-metrics-12m122.xlsx'), 'risk-metrics-12m122.xlsx');
check(riskFixture.products.length >= 2, `夹具风险表读到 ${riskFixture.products.length} 只产品`);
const matched122 = matchRiskProduct(riskFixture.products, '君享年华定开债12M122号');
check(matched122?.name.includes('12M122'), '按 12M122 / 君享年华 匹配产品行');
const values122 = buildPerformanceValues(matched122);
check(values122.ready && values122.inception === '2024/12/24' && values122.nav === '1.05' && values122.annualReturn === '3.1' && values122.maxDrawdown === '0.9876', '12M122 字段格式化正确');

const sampleRiskPath = new URL('tests/fixtures/产品风险指标视图_sample.xls', root);
if (existsSync(sampleRiskPath)) {
  const sampleRisk = await parseRiskMetricsWorkbook(read('tests/fixtures/产品风险指标视图_sample.xls'), '产品风险指标视图_sample.xls');
  check(sampleRisk.products.length === 2, `样例 xls 读到 ${sampleRisk.products.length} 只产品`);
  const jia1 = matchRiskProduct(sampleRisk.products, '君享企业嘉1号');
  const jiaValues = buildPerformanceValues(jia1);
  check(jiaValues.inception === '2024/08/13' && jiaValues.nav === '1.0477' && jiaValues.annualReturn === '2.02' && jiaValues.maxDrawdown === '0.2286', '样例 xls 企业嘉1号字段');
}

const perfParas = await readDocxParagraphs(read('tests/fixtures/onepager-performance.docx'));
const planned = planPerformanceEdits(perfParas, matched122);
check(planned.edits.length === 1 && planned.preview.after.includes('最新累计净值为1.05元') && planned.preview.after.includes('年化收益为3.1%') && planned.preview.after.includes('最大回撤0.9876%'), '产品表现预览替换数值');
check(planned.preview.after.includes('Ø君享年华定开债12M122号成立于'), '产品表现保留原文简称');
check(!planned.preview.after.includes('其他章节'), '预览只改表现句');

const perfRun = await reviewOnePager({
  bytes: read('tests/fixtures/onepager-performance.docx'),
  fileName: 'onepager-performance.docx',
  variant: 'general',
  records: [],
  asOf: AS_OF,
  companyBytes: read('assets/company-introduction-general.docx'),
  performanceProduct: matched122,
});
check(perfRun.performanceUpdated, '核对流程写入产品表现');
const perfOut = await readDocxParagraphs(perfRun.bytes);
check(perfOut.some(paragraph => paragraph.text.includes('Ø君享年华定开债12M122号成立于2024/12/24，最新累计净值为1.05元，年化收益为3.1%，最大回撤0.9876%。')), '写出后的产品表现句');
check(perfOut.some(paragraph => paragraph.text === '其他章节保持原样。'), '其他章节未被改写');

const uploadDoc = '/cursor/stores/bc-b08ad689-1d87-4845-ade2-9de5031d077a/uploads/【一页通  202612】国泰君安君享年华定开债12M122号（2）.docx';
if (existsSync(uploadDoc)) {
  const real = await reviewOnePager({
    bytes: new Uint8Array(readFileSync(uploadDoc)),
    fileName: '【一页通  202612】国泰君安君享年华定开债12M122号（2）.docx',
    variant: 'general',
    records: [],
    asOf: AS_OF,
    companyBytes: read('assets/company-introduction-general.docx'),
    performanceProduct: matched122,
  });
  check(real.performanceUpdated, '真实一页通样例写入产品表现');
  const realParas = await readDocxParagraphs(real.bytes);
  const hit = realParas.some(paragraph => paragraph.text.includes('最新累计净值为1.05元') && paragraph.text.includes('年化收益为3.1%') && paragraph.text.includes('最大回撤0.9876%') && /君享年华定开债.*12M122.*号/.test(paragraph.text));
  check(hit, '真实一页通数值已替换且简称仍在');
}

if (failed) {
  console.error(`\n${failed} checks failed`);
  process.exit(1);
}
console.log('\nperformance checks passed');

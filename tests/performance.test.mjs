import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import JSZip from 'jszip';
import {
  buildCcbMetricsValues,
  buildPerformanceValues,
  endDateFromFileName,
  formatPercent,
  matchRiskProduct,
  metricsQueryFromParagraphs,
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

check(riskHeaderKey('累计单位净值') === 'nav' && riskHeaderKey('单位净值') === 'unitNav' && riskHeaderKey('区间收益率by复权单位净值') === 'periodReturn', '净值/区间收益率列识别');
check(riskHeaderKey('区间年化收益率（365）') === 'annualReturn' && riskHeaderKey('最大回撤') === 'maxDrawdown' && riskHeaderKey('结束日期') === 'endDate', '年化/回撤/结束日列识别');
check(riskHeaderKey('最新累计净值') === 'nav' && riskHeaderKey('年化收益') === 'annualReturn' && riskHeaderKey('成立日') === 'inception', '常见别名也可识别');
check(formatPercent(0.0228, 2) === '2.28' && formatPercent(0.013546, 4) === '1.3546', '年化两位小数、回撤四位小数');
check(endDateFromFileName('各产品业绩截止20260930.xls') === '2026-09-30', '文件名截止日解析');
check(productTokens('【一页通  202612】国泰君安君享年华定开债12M122号（2）.docx').includes('12M122'), '从文件名抽出 12M122');
check(productTokens('国泰君安君享多元稳健ALPHA7号').some(token => /ALPHA7/i.test(token)), '抽出 ALPHA7');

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

const ccbExcelPath = '/cursor/stores/bc-b08ad689-1d87-4845-ade2-9de5031d077a/uploads/各产品业绩截止20260930.xls';
const ccbDocPath = '/cursor/stores/bc-b08ad689-1d87-4845-ade2-9de5031d077a/uploads/【建行零售一页通202611】国泰海通福星多元稳.docx';
if (existsSync(ccbExcelPath) && existsSync(ccbDocPath)) {
  const ccbBook = await parseRiskMetricsWorkbook(new Uint8Array(readFileSync(ccbExcelPath)), '各产品业绩截止20260930.xls');
  check(ccbBook.products.length > 10, `建行业绩表读到 ${ccbBook.products.length} 只产品（多工作表）`);
  check(ccbBook.defaultEndDate === '2026-09-30', '建行业绩表默认结束日来自文件名');
  const ccbParas = await readDocxParagraphs(new Uint8Array(readFileSync(ccbDocPath)));
  const hint = metricsQueryFromParagraphs(ccbParas, '');
  check(/ALPHA\s*7/i.test(hint) || hint.includes('多元稳健'), `从建行一页通抽出同策略产品：${hint}`);
  const alpha7 = matchRiskProduct(ccbBook.products, hint || '多元稳健ALPHA7');
  check(alpha7?.name.includes('ALPHA7'), `匹配到 ALPHA7：${alpha7?.name || '无'}`);
  check(alpha7?.endDate === '2026-09-30', 'ALPHA7 带上结束日');
  const ccbValues = buildCcbMetricsValues(alpha7);
  check(ccbValues.ready && ccbValues.unitNav === '1.1830' && ccbValues.growth === '18.30' && ccbValues.annual === '4.09' && ccbValues.asOfChinese === '2026年9月30日', '建行字段格式化与样例句一致');

  const mutated = {
    ...alpha7,
    unitNav: 1.2,
    periodReturn: 0.2,
    annualReturn: 0.05,
    endDate: '2026-10-15',
    inception: '2022-07-22',
  };
  const ccbPlan = planPerformanceEdits(ccbParas, mutated);
  check(ccbPlan.edits.length >= 4, `建行零售计划了 ${ccbPlan.edits.length} 处修订`);
  check(ccbPlan.edits.some(edit => edit.label === '同策略产品表现'), '改同策略表现句');
  check(ccbPlan.edits.some(edit => edit.label === '累计增长率' && edit.after === '20.00%'), '改表内累计增长率');
  check(ccbPlan.edits.some(edit => edit.label === '年化收益' && edit.after === '5.00%'), '改表内年化收益');
  check(ccbPlan.edits.some(edit => edit.label === '数据截至' && edit.after === '2026/10/15'), '改数据截至');
  check(ccbPlan.preview.after.includes('单位净值为1.2000 元') && ccbPlan.preview.after.includes('累计增长率为20.00%'), '建行预览数值');
  check(ccbPlan.preview.after.includes('君享多元稳健ALPHA7号产品截至'), '建行预览保留产品简称');

  const ccbRun = await reviewOnePager({
    bytes: new Uint8Array(readFileSync(ccbDocPath)),
    fileName: '【建行零售一页通202611】国泰海通福星多元稳.docx',
    variant: 'ccb',
    records: [],
    asOf: AS_OF,
    companyBytes: read('assets/company-introduction-ccb.docx'),
    performanceProduct: mutated,
  });
  check(ccbRun.performanceUpdated, '建行零售一页通写入业绩指标');
  const out = await readDocxParagraphs(ccbRun.bytes);
  check(out.some(paragraph => paragraph.text.includes('产品截至2026年10月15日') && paragraph.text.includes('单位净值为1.2000 元') && paragraph.text.includes('累计增长率为20.00%') && paragraph.text.includes('年化收益率5.00%')), '建行同策略句已替换');
  check(out.some(paragraph => paragraph.text === '20.00%'), '建行表内累计增长率已替换');
  check(out.some(paragraph => paragraph.text === '5.00%'), '建行表内年化收益已替换');
  check(out.some(paragraph => paragraph.text.includes('数据截至2026/10/15')), '建行数据截至已替换');
  check(!ccbPlan.edits.some(edit => /资产管理规模/.test(edit.before) || /6月末/.test(edit.before)), '业绩写入不改公司规模截至日');
}

if (failed) {
  console.error(`\n${failed} checks failed`);
  process.exit(1);
}
console.log('\nperformance checks passed');

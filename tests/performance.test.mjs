import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import JSZip from 'jszip';
import {
  buildCcbMetricsValues,
  buildPerformanceValues,
  buildUnitNavValues,
  endDateFromFileName,
  formatPercent,
  matchRiskProduct,
  metricsQueryFromParagraphs,
  officialNameForProduct,
  officialNameFromParagraphs,
  parseDateValue,
  planPerformanceEdits,
  productCodeFromParagraphs,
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
check(productTokens('国泰君安福星君享（信用优享）12个月3号集合资产管理计划').includes('12个月3号'), '抽出 12个月3号');
check(parseDateValue(new Date(2025, 0, 10)) === '2025-01-10', '本地午夜成立日不因时区少一天');
check(parseDateValue(new Date(2026, 11, 15)) === '2026-12-15', '本地午夜结束日不因时区少一天');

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

const fuxingXls = existsSync(new URL('tests/fixtures/产品风险指标视图_20261218.xls', root))
  ? 'tests/fixtures/产品风险指标视图_20261218.xls'
  : '';
const fuxingStoreXls = '/cursor/stores/bc-b08ad689-1d87-4845-ade2-9de5031d077a/uploads/产品风险指标视图_20261218_1657.xls';
const fuxingXlsPath = fuxingXls || (existsSync(fuxingStoreXls) ? fuxingStoreXls : '');
if (fuxingXlsPath) {
  const fuxingBytes = fuxingXlsPath.startsWith('tests/') ? read(fuxingXlsPath) : new Uint8Array(readFileSync(fuxingXlsPath));
  const fuxingBook = await parseRiskMetricsWorkbook(fuxingBytes, '产品风险指标视图_20261218_1657.xls');
  check(fuxingBook.products.length === 3, `福星样例表读到 ${fuxingBook.products.length} 只产品`);
  check(fuxingBook.defaultEndDate === '', '样例文件名日期不拿来当结束日');
  const fullName = '国泰君安福星君享（信用优享）12个月3号集合资产管理计划';
  check(matchRiskProduct(fuxingBook.products, '福星君享') == null, '仅「福星君享」不误配到第一只同系列产品');
  const byFull = matchRiskProduct(fuxingBook.products, fullName);
  check(byFull?.code === '957030', `全称匹配到 12个月3号：${byFull?.code || '无'}`);
  const byFile = matchRiskProduct(fuxingBook.products, '【一页通  202612】国泰君安福星君享（信用优享）12个月3号 (1).docx');
  check(byFile?.code === '957030', '一页通文件名匹配到 12个月3号');
  const byCode = matchRiskProduct(fuxingBook.products, '957030');
  check(byCode?.code === '957030' && byCode.inception === '2025-01-10' && byCode.endDate === '2026-12-15', `957030 成立/结束日：${byCode?.inception} / ${byCode?.endDate}`);
  const other = matchRiskProduct(fuxingBook.products, '957155');
  check(officialNameForProduct(fullName, other) === '', '合同全称不套到另一只福星产品上');
  check(officialNameForProduct(fullName, byCode) === fullName, '合同全称可用于匹配到的 12个月3号');
  check(byCode.nav === 1.0537 && byCode.unitNav === 1.0259, '957030 累计/单位净值');
  const unitValues = buildUnitNavValues(byCode);
  check(unitValues.ready && unitValues.inception === '2025/01/10' && unitValues.unitNav === '1.0259' && unitValues.annualReturn === '2.78' && unitValues.asOfSlash === '2026/12/15', '12个月3号单位净值句字段');
}

const fuxingDoc = '/cursor/stores/bc-b08ad689-1d87-4845-ade2-9de5031d077a/uploads/【一页通  202612】国泰君安福星君享（信用优享）12个月3号 (1).docx';
if (fuxingXlsPath && existsSync(fuxingDoc)) {
  const fuxingBook = await parseRiskMetricsWorkbook(
    fuxingXlsPath.startsWith('tests/') ? read(fuxingXlsPath) : new Uint8Array(readFileSync(fuxingXlsPath)),
    '产品风险指标视图_20261218_1657.xls',
  );
  const fuxingParas = await readDocxParagraphs(new Uint8Array(readFileSync(fuxingDoc)));
  const official = officialNameFromParagraphs(fuxingParas);
  check(official === '国泰君安福星君享（信用优享）12个月3号集合资产管理计划', `一页通全称：${official}`);
  check(productCodeFromParagraphs(fuxingParas) === '957030', '一页通抽出产品代码 957030');
  const query = [official, productCodeFromParagraphs(fuxingParas), '【一页通  202612】国泰君安福星君享（信用优享）12个月3号 (1).docx', metricsQueryFromParagraphs(fuxingParas, '')].join(' ');
  const matched = matchRiskProduct(fuxingBook.products, query);
  check(matched?.code === '957030', `福星一页通匹配 ${matched?.code || '无'}`);
  const plannedFuxing = planPerformanceEdits(fuxingParas, { ...matched, officialName: official });
  check(plannedFuxing.preview?.after.includes(official), '预览使用合同/一页通全称');
  check(!/福星君享产品截至|福星君享成立于/.test(plannedFuxing.preview?.after || ''), '预览不缩成福星君享简称');
  check(plannedFuxing.preview?.after.includes('成立于2025/01/10') && plannedFuxing.preview.after.includes('集合计划单位净值为1.0259元') && plannedFuxing.preview.after.includes('成立以来年化收益率2.78%。') && !plannedFuxing.preview.after.includes('2.78%。。'), '福星产品表现预览数值');
  check(plannedFuxing.edits.some(edit => edit.label === '数据截至' && edit.after === '2026/12/15'), '数据来源截至日改为结束日期');
  check(!plannedFuxing.edits.some(edit => /6月末|资产管理规模/.test(edit.before)), '不改公司规模截至日');

  const fuxingRun = await reviewOnePager({
    bytes: new Uint8Array(readFileSync(fuxingDoc)),
    fileName: '【一页通  202612】国泰君安福星君享（信用优享）12个月3号 (1).docx',
    variant: 'ccb',
    records: [],
    asOf: AS_OF,
    companyBytes: read('assets/company-introduction-ccb.docx'),
    performanceProduct: matched,
  });
  check(fuxingRun.performanceUpdated, '福星一页通写入产品表现');
  const fuxingOut = await readDocxParagraphs(fuxingRun.bytes);
  check(fuxingOut.some(paragraph => paragraph.text.includes(`${official}成立于2025/01/10`) && paragraph.text.includes('集合计划单位净值为1.0259元') && paragraph.text.includes('成立以来年化收益率2.78%')), '写出全称与正确成立日/净值/年化');
  check(fuxingOut.some(paragraph => paragraph.text.includes('截至2026/12/15')), '写出结束日期 2026/12/15');
  check(fuxingOut.some(paragraph => paragraph.text.includes('截至2026年6月末')), '公司规模截至日保持原样');
  check(!fuxingOut.some(paragraph => /17个月1号/.test(paragraph.text) && /成立于/.test(paragraph.text)), '产品表现不再沿用 17个月1号');
  check(!fuxingOut.some(paragraph => /17个月1号/.test(paragraph.text)), '全文不再留 17个月1号模板名');

  const renamedOnly = await reviewOnePager({
    bytes: new Uint8Array(readFileSync(fuxingDoc)),
    fileName: '【一页通  202612】国泰君安福星君享（信用优享）12个月3号 (1).docx',
    variant: 'ccb',
    records: [],
    asOf: AS_OF,
    companyBytes: read('assets/company-introduction-ccb.docx'),
    elements: [{ label: '产品名称', value: `${official}（产品代码：957030）` }],
    productCode: '957030',
  });
  const renamedParas = await readDocxParagraphs(renamedOnly.bytes);
  check(renamedParas.some(paragraph => paragraph.text.includes(`Ø${official}成立于`)), '不上传 Excel 时产品表现也改成当前全称');
  check(!renamedParas.some(paragraph => /17个月1号/.test(paragraph.text)), '不上传 Excel 时全文去掉旧模板名');
  check(renamedParas.some(paragraph => paragraph.text.includes('成立于2025/07/08') && paragraph.text.includes('1.0446')), '不上传 Excel 时不改模板里的旧表现数字');

  const wrong = matchRiskProduct(fuxingBook.products, '957155');
  const guarded = await reviewOnePager({
    bytes: new Uint8Array(readFileSync(fuxingDoc)),
    fileName: '【一页通  202612】国泰君安福星君享（信用优享）12个月3号 (1).docx',
    variant: 'ccb',
    records: [],
    asOf: AS_OF,
    companyBytes: read('assets/company-introduction-ccb.docx'),
    elements: [{ label: '产品名称', value: `${official}（产品代码：957030）` }],
    productCode: '957030',
    performanceProduct: wrong,
  });
  const guardedParas = await readDocxParagraphs(guarded.bytes);
  check(!guardedParas.some(paragraph => paragraph.text.includes('1.0351') || paragraph.text.includes('2025/07/25')), '错配的 18个月7号行不会覆盖当前产品表现');
  check(guarded.warnings.some(text => /不一致/.test(text)), '错配产品行会提示没有覆盖');

  const filled = await reviewOnePager({
    bytes: new Uint8Array(readFileSync(fuxingDoc)),
    fileName: 'fuxing.docx',
    variant: 'ccb',
    records: [],
    asOf: AS_OF,
    companyBytes: read('assets/company-introduction-ccb.docx'),
    elements: [{ label: '产品名称', value: `${official}（产品代码：957030）` }],
    productCode: '957030',
    performanceProduct: matched,
  });
  const again = await reviewOnePager({
    bytes: filled.bytes,
    fileName: 'fuxing-again.docx',
    variant: 'ccb',
    records: [],
    asOf: AS_OF,
    companyBytes: read('assets/company-introduction-ccb.docx'),
    elements: [{ label: '产品名称', value: `${official}（产品代码：957030）` }],
    productCode: '957030',
    performanceProduct: matched,
  });
  const againParas = await readDocxParagraphs(again.bytes);
  check(againParas.some(paragraph => paragraph.text.includes('成立于2025/01/10') && paragraph.text.includes('集合计划单位净值为1.0259元') && paragraph.text.includes('成立以来年化收益率2.78%')), '再次核对仍保留 Excel 新值，不被旧稿数字盖回');
}

if (failed) {
  console.error(`\n${failed} checks failed`);
  process.exit(1);
}
console.log('\nperformance checks passed');

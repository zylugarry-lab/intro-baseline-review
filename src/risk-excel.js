import { productsFromMatrix } from './performance.js';

const MAX_BYTES = 30 * 1024 * 1024;

function sheetJs() {
  const lib = globalThis.XLSX;
  if (!lib?.read) throw new Error('缺少 Excel 解析库，请刷新页面后再试。');
  return lib;
}

function matrixFromWorkbook(workbook) {
  const XLSX = sheetJs();
  const warnings = [];
  for (const name of workbook.SheetNames || []) {
    const sheet = workbook.Sheets[name];
    if (!sheet) continue;
    const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null });
    const parsed = productsFromMatrix(matrix);
    if (parsed.products.length) {
      return {
        sheet: name,
        products: parsed.products,
        warnings: [...warnings, ...parsed.warnings],
      };
    }
    warnings.push(...parsed.warnings.map(item => `${name}：${item}`));
  }
  return { sheet: '', products: [], warnings: warnings.length ? warnings : ['这份 Excel 里没有读到产品风险指标行。'] };
}

export async function parseRiskMetricsWorkbook(bytes, name = '产品风险指标视图.xls') {
  if (!(bytes instanceof Uint8Array) && !(bytes instanceof ArrayBuffer)) throw new Error('风险指标 Excel 内容无效。');
  const source = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (!source.byteLength || source.byteLength > MAX_BYTES) throw new Error('风险指标 Excel 为空或超过 30 MB。');
  const XLSX = sheetJs();
  let workbook;
  try {
    workbook = XLSX.read(source, { type: 'array', cellDates: true });
  } catch (error) {
    throw new Error(`风险指标 Excel 没能打开：${error.message || '未知错误'}`);
  }
  const parsed = matrixFromWorkbook(workbook);
  if (!parsed.products.length) throw new Error(parsed.warnings[0] || '这份 Excel 里没有读到产品风险指标行。');
  return {
    name,
    sheet: parsed.sheet,
    products: parsed.products,
    warnings: parsed.warnings,
  };
}

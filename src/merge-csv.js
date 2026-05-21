import fs from 'node:fs';
import path from 'node:path';
import { parse } from 'csv-parse/sync';
import * as XLSX from 'xlsx';

const ROOT = process.cwd();
const EXPORT_DIR = path.join(ROOT, 'exports');
const inputDir = process.argv[2] ? path.resolve(process.argv[2]) : path.join(EXPORT_DIR, 'csv');

fs.mkdirSync(EXPORT_DIR, { recursive: true });

function stamp() {
  return new Date().toISOString().replace(/[:.]/g, '-').replace('T', '_').slice(0, 19);
}

function readCsv(file) {
  const buffer = fs.readFileSync(file);
  const text = buffer.toString('utf8').replace(/^\uFEFF/, '');
  return parse(text, {
    columns: true,
    skip_empty_lines: true,
    relax_column_count: true,
    bom: true,
  });
}

if (!fs.existsSync(inputDir)) {
  console.error(`CSV 目录不存在：${inputDir}`);
  process.exit(1);
}

const files = fs.readdirSync(inputDir)
  .filter((name) => name.toLowerCase().endsWith('.csv'))
  .map((name) => path.join(inputDir, name))
  .sort((a, b) => a.localeCompare(b, 'zh-Hans-CN'));

if (!files.length) {
  console.error(`没有找到 CSV 文件：${inputDir}`);
  process.exit(1);
}

const rows = [];
const seen = new Set();

for (const file of files) {
  const parsed = readCsv(file);
  let added = 0;

  for (const row of parsed) {
    const key = JSON.stringify(row);
    if (!seen.has(key)) {
      seen.add(key);
      rows.push(row);
      added += 1;
    }
  }

  console.log(`${path.basename(file)}：读取 ${parsed.length} 行，新增 ${added} 行`);
}

const workbook = XLSX.utils.book_new();
const sheet = XLSX.utils.json_to_sheet(rows);
XLSX.utils.book_append_sheet(workbook, sheet, 'orders');

const outFile = path.join(EXPORT_DIR, `merged-csv-${stamp()}.xlsx`);
XLSX.writeFile(workbook, outFile);
console.log(`\n合并完成：${outFile}`);

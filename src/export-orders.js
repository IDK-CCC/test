import fs from 'node:fs';
import path from 'node:path';
import readline from 'node:readline/promises';
import { stdin as input, stdout as output } from 'node:process';
import { chromium } from 'playwright';
import * as XLSX from 'xlsx';

const ORDER_URL = 'https://v3.yingtaoyun.com/order?current=order_center';
const ROOT = process.cwd();
const EXPORT_DIR = path.join(ROOT, 'exports');
const PROFILE_DIR = path.join(ROOT, 'browser-profile');

const MAX_PAGES = Number(process.env.MAX_PAGES || 20000);
const WAIT_AFTER_SCROLL_MS = Number(process.env.WAIT_AFTER_SCROLL_MS || 450);
const WAIT_AFTER_PAGE_MS = Number(process.env.WAIT_AFTER_PAGE_MS || 1400);

fs.mkdirSync(EXPORT_DIR, { recursive: true });
fs.mkdirSync(PROFILE_DIR, { recursive: true });

function stamp() {
  return new Date().toISOString().replace(/[:.]/g, '-').replace('T', '_').slice(0, 19);
}

function clean(value) {
  return String(value ?? '').replace(/\s+/g, ' ').trim();
}

function makeColumnName(name, index) {
  const value = clean(name);
  return value || `列${index + 1}`;
}

function uniqueName(base, used) {
  const first = clean(base) || '列';
  const count = used.get(first) || 0;
  used.set(first, count + 1);
  return count === 0 ? first : `${first}_${count + 1}`;
}

function rowKey(row) {
  const preferred = [
    row['订单号'],
    row['订单ID'],
    row['订单id'],
    row['ID'],
    row['id'],
  ].map(clean).find(Boolean);

  if (preferred) return preferred;

  const nmCode = Object.values(row).map(clean).find((value) => /^NM\d+$/i.test(value));
  if (nmCode) return nmCode;

  return Object.values(row).map(clean).join('\u241f');
}

async function waitForUser(message) {
  const rl = readline.createInterface({ input, output });
  await rl.question(message);
  rl.close();
}

async function launchBrowser() {
  const options = {
    headless: false,
    viewport: { width: 1600, height: 1000 },
    acceptDownloads: true,
  };

  try {
    return await chromium.launchPersistentContext(PROFILE_DIR, { ...options, channel: 'msedge' });
  } catch {
    try {
      return await chromium.launchPersistentContext(PROFILE_DIR, { ...options, channel: 'chrome' });
    } catch {
      return chromium.launchPersistentContext(PROFILE_DIR, options);
    }
  }
}

async function getScrollInfo(page) {
  return page.evaluate(() => {
    const visible = (element) => {
      const style = window.getComputedStyle(element);
      const rect = element.getBoundingClientRect();
      return style.display !== 'none' && style.visibility !== 'hidden' && rect.width > 0 && rect.height > 0;
    };

    const wrappers = [...document.querySelectorAll('.ant-table-wrapper, .ant-table, table')]
      .filter(visible)
      .map((element) => {
        const root = element.closest('.ant-table-wrapper') || element.closest('.ant-table') || element;
        return {
          root,
          score: root.querySelectorAll('tbody td').length + root.querySelectorAll('thead th').length,
        };
      })
      .sort((a, b) => b.score - a.score);

    const wrapper = wrappers[0]?.root || document.body;
    const elements = [wrapper, ...wrapper.querySelectorAll('*')].filter(visible);

    let maxLeft = 0;
    let maxTop = 0;
    let leftStep = Math.max(320, Math.floor(window.innerWidth * 0.55));
    let topStep = Math.max(240, Math.floor(window.innerHeight * 0.55));

    for (const element of elements) {
      const left = Math.max(0, element.scrollWidth - element.clientWidth);
      const top = Math.max(0, element.scrollHeight - element.clientHeight);
      if (left > maxLeft) {
        maxLeft = left;
        leftStep = Math.max(220, Math.floor(element.clientWidth * 0.75));
      }
      if (top > maxTop) {
        maxTop = top;
        topStep = Math.max(180, Math.floor(element.clientHeight * 0.75));
      }
    }

    const pageTop = Math.max(0, document.documentElement.scrollHeight - window.innerHeight);
    maxTop = Math.max(maxTop, pageTop);

    return { maxLeft, maxTop, leftStep, topStep };
  });
}

async function setTableScroll(page, left, top) {
  await page.evaluate(({ left, top }) => {
    const visible = (element) => {
      const style = window.getComputedStyle(element);
      const rect = element.getBoundingClientRect();
      return style.display !== 'none' && style.visibility !== 'hidden' && rect.width > 0 && rect.height > 0;
    };

    const roots = [...document.querySelectorAll('.ant-table-wrapper, .ant-table, table')]
      .filter(visible)
      .map((element) => element.closest('.ant-table-wrapper') || element.closest('.ant-table') || element);

    const root = roots
      .sort((a, b) => b.querySelectorAll('tbody td').length - a.querySelectorAll('tbody td').length)[0] || document.body;

    const elements = [root, ...root.querySelectorAll('*')].filter(visible);
    for (const element of elements) {
      if (element.scrollWidth > element.clientWidth + 3) element.scrollLeft = left;
      if (element.scrollHeight > element.clientHeight + 3) element.scrollTop = top;
    }

    window.scrollTo(window.scrollX, top);
  }, { left, top });
}

async function extractVisibleGrid(page) {
  return page.evaluate(() => {
    const clean = (value) => String(value || '').replace(/\s+/g, ' ').trim();
    const visible = (element) => {
      const style = window.getComputedStyle(element);
      const rect = element.getBoundingClientRect();
      return style.display !== 'none' && style.visibility !== 'hidden' && rect.width > 0 && rect.height > 0;
    };

    const wrappers = [...document.querySelectorAll('.ant-table-wrapper, .ant-table, table')]
      .filter(visible)
      .map((element) => {
        const root = element.closest('.ant-table-wrapper') || element.closest('.ant-table') || element;
        return {
          root,
          score: root.querySelectorAll('tbody td').length + root.querySelectorAll('thead th').length,
        };
      })
      .sort((a, b) => b.score - a.score);

    const root = wrappers[0]?.root || document.body;
    const rootRect = root.getBoundingClientRect();
    const inRoot = (rect) => (
      rect.bottom >= rootRect.top &&
      rect.top <= rootRect.bottom &&
      rect.right >= rootRect.left &&
      rect.left <= rootRect.right
    );

    const headers = [...root.querySelectorAll('thead th')]
      .filter(visible)
      .map((cell) => {
        const rect = cell.getBoundingClientRect();
        return {
          text: clean(cell.innerText),
          left: Math.round(rect.left),
          right: Math.round(rect.right),
          center: Math.round(rect.left + rect.width / 2),
          width: Math.round(rect.width),
        };
      })
      .filter((cell) => inRoot({ left: cell.left, right: cell.right, top: rootRect.top, bottom: rootRect.bottom }))
      .sort((a, b) => a.left - b.left || b.width - a.width);

    const dedupedHeaders = [];
    for (const header of headers) {
      const duplicate = dedupedHeaders.some((item) => Math.abs(item.center - header.center) < 4 && item.text === header.text);
      if (!duplicate) dedupedHeaders.push(header);
    }

    const cells = [...root.querySelectorAll('tbody td')]
      .filter(visible)
      .map((cell) => {
        const rect = cell.getBoundingClientRect();
        return {
          text: clean(cell.innerText),
          left: Math.round(rect.left),
          right: Math.round(rect.right),
          centerX: Math.round(rect.left + rect.width / 2),
          centerY: Math.round(rect.top + rect.height / 2),
          top: Math.round(rect.top),
          bottom: Math.round(rect.bottom),
          width: Math.round(rect.width),
        };
      })
      .filter((cell) => cell.text && inRoot({ left: cell.left, right: cell.right, top: cell.top, bottom: cell.bottom }))
      .sort((a, b) => a.centerY - b.centerY || a.left - b.left);

    const rowBuckets = [];
    for (const cell of cells) {
      let bucket = rowBuckets.find((row) => Math.abs(row.centerY - cell.centerY) <= 5);
      if (!bucket) {
        bucket = { centerY: cell.centerY, cells: [] };
        rowBuckets.push(bucket);
      }
      bucket.cells.push(cell);
    }

    const rows = [];
    for (const bucket of rowBuckets) {
      const row = {};
      const used = new Set();
      const sortedCells = bucket.cells
        .sort((a, b) => a.left - b.left || b.width - a.width)
        .filter((cell, index, list) => !list.slice(0, index).some(
          (prev) => Math.abs(prev.centerX - cell.centerX) < 4 && prev.text === cell.text
        ));

      for (const [index, cell] of sortedCells.entries()) {
        let bestHeader = null;
        let bestScore = -Infinity;
        for (const header of dedupedHeaders) {
          const overlap = Math.min(cell.right, header.right) - Math.max(cell.left, header.left);
          const distance = Math.abs(cell.centerX - header.center);
          const score = overlap > 0 ? overlap * 10 - distance : -distance;
          if (score > bestScore) {
            bestScore = score;
            bestHeader = header;
          }
        }

        const rawName = bestHeader?.text || `列${index + 1}`;
        let name = rawName;
        let suffix = 2;
        while (used.has(name)) {
          name = `${rawName || '列'}_${suffix}`;
          suffix += 1;
        }
        used.add(name);
        row[name] = cell.text;
      }

      if (Object.values(row).some(Boolean)) rows.push(row);
    }

    return {
      headers: dedupedHeaders.map((header, index) => header.text || `列${index + 1}`),
      rows,
    };
  });
}

async function collectCurrentPage(page) {
  await setTableScroll(page, 0, 0);
  await page.waitForTimeout(WAIT_AFTER_SCROLL_MS);

  let info = await getScrollInfo(page);
  const leftPositions = makePositions(info.maxLeft, info.leftStep);
  const topPositions = makePositions(info.maxTop, info.topStep);

  const rows = new Map();
  const headers = [];
  const headerSeen = new Set();

  for (const top of topPositions) {
    for (const left of leftPositions) {
      await setTableScroll(page, left, top);
      await page.waitForTimeout(WAIT_AFTER_SCROLL_MS);

      const snapshot = await extractVisibleGrid(page);
      for (const header of snapshot.headers) {
        const name = clean(header);
        if (name && !headerSeen.has(name)) {
          headerSeen.add(name);
          headers.push(name);
        }
      }

      for (const row of snapshot.rows) {
        const key = rowKey(row);
        if (!key) continue;

        const current = rows.get(key) || {};
        rows.set(key, { ...current, ...row });
      }
    }

    info = await getScrollInfo(page);
  }

  await setTableScroll(page, 0, 0);
  return { headers, rows: [...rows.values()] };
}

function makePositions(max, step) {
  if (max <= 0) return [0];

  const positions = [];
  for (let value = 0; value < max; value += Math.max(1, step)) {
    positions.push(Math.floor(value));
  }
  positions.push(Math.floor(max));
  return [...new Set(positions)];
}

async function findNextButton(page) {
  const selectors = [
    'li.ant-pagination-next:not(.ant-pagination-disabled) button',
    'li.ant-pagination-next:not(.ant-pagination-disabled)',
    '.ant-pagination-next:not(.ant-pagination-disabled) button',
    '.ant-pagination-next:not(.ant-pagination-disabled)',
    'button[aria-label="Next"]:not([disabled])',
    'button:has-text("下一页"):not([disabled])',
    'a:has-text("下一页")',
    'text=下一页',
  ];

  for (const selector of selectors) {
    const locator = page.locator(selector).first();
    if (!(await locator.count().catch(() => 0))) continue;

    const disabled = await locator.evaluate((node) => {
      const element = node instanceof HTMLElement ? node : node.parentElement;
      return Boolean(
        element?.getAttribute('aria-disabled') === 'true' ||
        element?.classList.contains('disabled') ||
        element?.className?.toString().includes('disabled') ||
        element?.closest('[aria-disabled="true"], .ant-pagination-disabled')
      );
    }).catch(() => false);

    if (!disabled) return locator;
  }

  return null;
}

function normalizeRows(allHeaders, rows) {
  const used = new Map();
  const finalHeaders = allHeaders.map((header, index) => uniqueName(makeColumnName(header, index), used));
  const extraHeaders = [];

  for (const row of rows) {
    for (const header of Object.keys(row)) {
      if (!allHeaders.includes(header) && !extraHeaders.includes(header)) extraHeaders.push(header);
    }
  }

  const headers = [...finalHeaders, ...extraHeaders];
  return {
    headers,
    objects: rows.map((row) => Object.fromEntries(headers.map((header) => [header, row[header] ?? '']))),
  };
}

async function saveWorkbook(headers, rows) {
  const normalized = normalizeRows(headers, rows);
  const workbook = XLSX.utils.book_new();
  const sheet = XLSX.utils.json_to_sheet(normalized.objects, { header: normalized.headers });
  XLSX.utils.book_append_sheet(workbook, sheet, 'orders');

  const file = path.join(EXPORT_DIR, `orders-${stamp()}.xlsx`);
  XLSX.writeFile(workbook, file);
  return file;
}

const context = await launchBrowser();
const page = context.pages()[0] || await context.newPage();
await page.goto(ORDER_URL, { waitUntil: 'domcontentloaded', timeout: 60000 });

console.log('\n浏览器已打开。请先登录樱桃云，并把订单筛选条件调整到要导出的范围。');
console.log('建议把右下角页大小设为“100 条/页”，这样总页数更少、导出更快。');
await waitForUser('准备好后，在这里按回车开始导出...');

const allRows = new Map();
const allHeaders = [];
const headerSeen = new Set();
let pageNumber = 1;
let unchangedPages = 0;

while (pageNumber <= MAX_PAGES) {
  await page.waitForTimeout(WAIT_AFTER_PAGE_MS);
  const result = await collectCurrentPage(page);

  for (const header of result.headers) {
    const name = clean(header);
    if (name && !headerSeen.has(name)) {
      headerSeen.add(name);
      allHeaders.push(name);
    }
  }

  let added = 0;
  let updated = 0;
  for (const row of result.rows) {
    const key = rowKey(row);
    if (!key) continue;

    if (allRows.has(key)) {
      allRows.set(key, { ...allRows.get(key), ...row });
      updated += 1;
    } else {
      allRows.set(key, row);
      added += 1;
    }
  }

  console.log(`第 ${pageNumber} 页：本页采集 ${result.rows.length} 条，新增 ${added} 条，补全 ${updated} 条，累计 ${allRows.size} 条。`);

  if (added === 0) unchangedPages += 1;
  else unchangedPages = 0;

  const next = await findNextButton(page);
  if (!next || unchangedPages >= 2) break;

  await Promise.all([
    page.waitForLoadState('networkidle', { timeout: 15000 }).catch(() => {}),
    next.click(),
  ]);
  pageNumber += 1;
}

if (!allRows.size) {
  console.log('没有导出任何订单。请确认当前页面显示的是订单列表。');
  await context.close();
  process.exit(1);
}

const file = await saveWorkbook(allHeaders, [...allRows.values()]);
console.log(`\n导出完成：${file}`);
await context.close();

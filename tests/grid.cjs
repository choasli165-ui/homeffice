// Run after npm ci: node tests/grid.cjs. Set GRID_BROWSER=msedge to test Edge.
const assert = require('node:assert/strict');
const path = require('node:path');
const { build } = require('esbuild');
const { chromium } = require('playwright-core');
const { unzipSync, zipSync, strToU8, strFromU8 } = require('fflate');
const XLSX = require('@e965/xlsx');
const root = path.resolve(__dirname, '..');

function workbook(sheets) {
  const book = XLSX.utils.book_new();
  for (const [name, sheet] of Object.entries(sheets)) XLSX.utils.book_append_sheet(book, sheet, name);
  return XLSX.write(book, { type:'buffer', bookType:'xlsx', cellStyles:true });
}

// Insert the far corner directly to avoid traversing 3.2 billion empty cells.
// Custom row heights also exercise the browser's scroll limit at 200% zoom.
function sparseBook() {
  const parts = unzipSync(workbook({长表:XLSX.utils.aoa_to_sheet([[1]])}));
  const name = 'xl/worksheets/sheet1.xml';
  const rows = Array.from({length:199998}, (_,i) => '<row r="' + (i + 2) + '" ht="90" customHeight="1"/>');
  const xml = strFromU8(parts[name]).replace('ref="A1"', 'ref="A1:XFD200000"')
    .replace('</sheetData>', rows.join('') + '<row r="200000"><c r="XFD200000"><v>3</v></c></row></sheetData>');
  parts[name] = strToU8(xml);
  return Buffer.from(zipSync(parts));
}

async function check(page) {
  const errors = [];
  page.on('pageerror', e => errors.push(e));
  page.setDefaultTimeout(5000);
  const bundle = await build({entryPoints:[path.join(root,'grid.js')], bundle:true, format:'iife', globalName:'Grid', write:false});
  await page.setContent('<!doctype html><html lang="zh-CN"><meta charset="utf-8"><body><div id="app" style="position:absolute;inset:0"></div></body></html>');
  for (const css of ['style.css','grid.css']) await page.addStyleTag({path:path.join(root,css)});
  await page.addScriptTag({content:bundle.outputFiles[0].text});

  const grid = page.locator('.gv-scroll'), address = page.locator('.gv-address');
  const cell = (r,c) => page.locator('[data-r="' + (r-1) + '"][data-c="' + (c-1) + '"]');
  const status = () => page.locator('.gv-status').textContent();
  const press = key => page.keyboard.press(key);
  const locate = async text => { await address.fill(text); await address.press('Enter'); };
  const find = (q, dir=0) => page.evaluate(([q,d]) => window.api.find(q,d), [q,dir]);
  const load = (bytes, ext='xlsx') => page.evaluate(async ([data,ext]) => {
    window.api?.dispose();
    const bytes = Uint8Array.from(atob(data), c => c.charCodeAt(0));
    window.api = await Grid.mountGrid(document.querySelector('#app'), bytes, ext);
  }, [bytes.toString('base64'),ext]);
  // Inspect the data without touching the user's OS clipboard.
  const copy = () => grid.evaluate(el => {
    const clipboardData = new DataTransfer();
    el.dispatchEvent(new ClipboardEvent('copy', {clipboardData, bubbles:true, cancelable:true}));
    return clipboardData.getData('text/plain');
  });

  await load(Buffer.from('项目,点位,样方,备注\n调查,甲,8,"a,b"\n调查,乙,6,"a""b"\n调查,丙,10,完成\n'),'csv');
  await cell(2,3).click();
  await press('Shift+ArrowDown');
  await press('Shift+ArrowDown');
  assert.equal(await address.inputValue(), 'C2:C4');
  assert.match(await status(), /计数 3.*求和 24.*平均值 8/);
  assert.equal(await copy(), '8\r\n6\r\n10');
  await press('Escape');
  assert.equal(await address.inputValue(), 'C2');
  await press('Control+g');
  assert(await address.evaluate(el => document.activeElement === el));
  await locate('$a$2 : d4');
  assert.equal(await address.inputValue(), 'A2:D4');
  assert.equal(await copy(), '调查\t甲\t8\ta,b\r\n调查\t乙\t6\t"a""b"\r\n调查\t丙\t10\t完成');
  await locate('ABC9999');
  assert.equal(await address.getAttribute('aria-invalid'), 'true');
  await press('Escape');
  assert.equal(await address.inputValue(), 'A2:D4');
  await press('Control+a');
  assert.equal(await address.inputValue(), 'A1:D4');
  await press('Control+End');
  assert.equal(await address.inputValue(), 'D4');
  await press('Control+Shift+Home');
  assert.equal(await address.inputValue(), 'A1:D4');
  await locate('C4');
  await cell(2,3).click({modifiers:['Shift']});
  assert.equal(await address.inputValue(), 'C2:C4');
  const from = await cell(4,4).boundingBox(), to = await cell(2,1).boundingBox();
  await page.mouse.move(from.x+5, from.y+5);
  await page.mouse.down();
  await page.mouse.move(to.x+5, to.y+5, {steps:6});
  await page.mouse.up();
  assert.equal(await address.inputValue(), 'A2:D4');
  assert.match(await status(), /计数 12.*求和 24.*平均值 8/);

  await load(Buffer.from('x,y,z\n.25,50%,1e2\n0,"multi\nline","a\tb"\n'),'csv');
  await locate('A2:C3');
  assert.match(await status(), /计数 6.*求和 100.75.*平均值 25.1875/);
  assert.equal(await copy(), '.25\t50%\t1e2\r\n0\t"multi\nline"\t"a\tb"');
  console.log('PASS pointer and keyboard selection, address input, TSV and statistics');

  const s = XLSX.utils.aoa_to_sheet([['合并','隐藏','隐藏',5],['文字','隐藏',42.25,15],['隐藏','隐藏',25,40],['末行','隐藏',5.5,4]]);
  s.C2.f = 'SUM(D2,27.25)';
  s.C2.z = '#,##0.0';
  s.C4.z = 'yyyy-mm-dd';
  s['!merges'] = [XLSX.utils.decode_range('A1:C1')];
  s['!rows'] = [{},{},{hidden:true}];
  s['!cols'] = [{},{hidden:true}];
  await load(workbook({点位安排:s, 第二张表:XLSX.utils.aoa_to_sheet([['第二张','文字']])}));
  await grid.focus();
  await press('ArrowRight');
  assert.equal(await address.inputValue(), 'D1');
  await press('Shift+ArrowLeft');
  assert.equal(await copy(), '合并\t\t5');
  assert.deepEqual(await find('隐藏'), {current:0,total:0});
  assert.deepEqual(await find('文字'), {current:1,total:2});
  assert.equal(await address.inputValue(), 'A2');
  assert.deepEqual(await find('文字',1), {current:2,total:2});
  assert.equal(await address.inputValue(), 'B1');
  assert.deepEqual(await find('文字',1), {current:1,total:2});
  await find('');
  await press('ArrowDown');
  assert.equal(await address.inputValue(), 'A4');
  await press('ArrowRight');
  assert.equal(await address.inputValue(), 'C4');
  await locate('C2');
  assert.equal(await page.locator('.gv-value').textContent(), '=SUM(D2,27.25)');
  assert.equal(await copy(), await cell(2,3).textContent());
  await locate('A2:D4');
  assert.match(await status(), /计数 6.*求和 61.25/);
  const tsv = await copy();
  assert(!tsv.includes('隐藏'));
  assert.equal(tsv.split('\r\n').length,2);
  await locate('A3');
  assert.equal(await address.getAttribute('aria-invalid'),'true');
  await address.press('Escape');
  await page.locator('.gv-tab').nth(1).click();
  await page.locator('.gv-tab').first().click();
  assert.equal(await address.inputValue(), 'A2:D4');
  console.log('PASS hidden rows, columns, merged cells, cached values, dates and cross-sheet search');

  await load(sparseBook());
  await grid.focus();
  await press('Control+a');
  assert.equal(await address.inputValue(), 'A1:XFD200000');
  assert.match(await status(), /计数 2.*求和 4.*平均值 2/);
  assert.equal(await copy(), '');
  assert.match(await status(), /复制范围过大/);
  await press('Control+End');
  assert.equal(await address.inputValue(), 'XFD200000');
  await page.evaluate(() => window.api.zoom(200));
  assert.equal(await page.locator('.gv-selected').textContent(), '3');
  const height = await grid.evaluate(el => el.scrollHeight);
  assert(height >= 30000000 && height < 31000000, 'Unexpected scroll height ' + height);
  await page.evaluate(() => window.api.zoom(100));
  await locate('A1');
  const a1 = await cell(1,1).boundingBox(), view = await grid.boundingBox();
  await page.mouse.move(a1.x+10,a1.y+10);
  await page.mouse.down();
  await page.mouse.move(view.x+40,view.y+view.height+25,{steps:4});
  await page.waitForFunction(() => document.querySelector('.gv-scroll').scrollTop > 20);
  await page.mouse.up();
  assert.match(await address.inputValue(), /^A1:/);

  const csv = '1,2\n'.repeat(200000);
  await load(Buffer.from(csv),'csv');
  await grid.focus();
  await press('Control+a');
  await page.waitForFunction(() => document.querySelector('.gv-status').textContent.includes('600000'));
  assert.match(await status(), /求和 600000.*平均值 1.5/);
  await assert.rejects(load(Buffer.from(csv + ',\n'),'csv'), /表格超出/);
  assert.deepEqual(errors, []);
  console.log('PASS sparse grid at 200% zoom, copy limit, autoscroll, 200000 rows and 400000 values');
}

(async () => {
  const browser = await chromium.launch({channel:process.env.GRID_BROWSER || 'chrome', headless:true});
  try {
    await check(await browser.newPage({viewport:{width:840,height:470}}));
  } finally {
    await browser.close();
  }
})().catch(e => { console.error(e); process.exitCode = 1; });

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { chromium } = require('playwright');
const XLSX = require('../assets/xlsx.full.min.js');
const { PDFDocument, PDFName, decodePDFRawStream } = require('pdf-lib');

const root = path.resolve(__dirname, '..');
const out = path.join(root, 'test-results');
fs.mkdirSync(out, { recursive: true });
function fixture(name, sheets, bookType = 'xlsx') {
  const book = XLSX.utils.book_new();
  for (const [title, rows] of sheets) XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), title);
  const file = path.join(out, name);
  fs.writeFileSync(file, XLSX.write(book, { type: 'buffer', bookType }));
  return file;
}

(async () => {
  const browser = await chromium.launch({ executablePath: process.env.CHROME_PATH || '/usr/bin/google-chrome', headless: true, args: ['--no-sandbox'] });
  try {
    const page = await browser.newPage({ viewport: { width: 1440, height: 1100 } });
    const errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.goto(process.env.TEST_URL || 'http://127.0.0.1:8080');
    await page.waitForFunction(() => !document.getElementById('choose-file').disabled);
    async function upload(file, message) {
      await page.locator('#excel-file').setInputFiles(file);
      await page.waitForFunction(text => document.getElementById('status').textContent.includes(text), message);
      assert.equal(await page.locator('#excel-file').inputValue(), '');
    }
    const realFile = path.join(root, fs.readdirSync(root).filter(name => /^data_santri_.*\.xlsx$/.test(name)).sort().at(-1));
    const realBook = XLSX.read(fs.readFileSync(realFile));
    const realCount = XLSX.utils.sheet_to_json(realBook.Sheets[realBook.SheetNames[0]]).length;
    await upload(realFile, `${realCount} peserta dari file pilihan`);
    assert.equal(await page.locator('#count').textContent(), String(realCount));
    assert.equal(await page.locator('#sheet-picker').isVisible(), false);

    const rows = [['Daftar seleksi'], [], ['Nama Peserta', 'Kolom lain', 'Nomor Pendaftaran']];
    for (let i = 1; i <= 13; i++) rows.push([`Peserta Uji ${i}`, 'Tidak dicetak', String(i).padStart(5, '0')]);
    rows.splice(5, 0, []);
    const multi = fixture('pilihan.xlsx', [
      ['Petunjuk', [['Baca lembar peserta']]], ['Peserta', rows],
      ['Lain', [['Nomor Pendaftaran', 'Nama Peserta'], ['ALT-01', 'Peserta Lembar Lain']]],
      ['Rusak', [['Nama Peserta'], ['Tanpa nomor']]]
    ]);
    await upload(multi, '13 peserta dari file pilihan');
    assert.equal(await page.locator('#count').textContent(), '13');
    assert.equal(await page.locator('#pages').textContent(), '3');
    assert.equal(await page.locator('#sheet').inputValue(), 'Peserta');
    assert.match(await page.locator('#rows').textContent(), /00001/);
    await page.locator('#sheet').selectOption('Lain');
    assert.equal(await page.locator('#count').textContent(), '1');
    await page.locator('#sheet').selectOption('Rusak');
    assert.equal(await page.locator('#sheet').inputValue(), 'Lain');
    assert.equal(await page.locator('#count').textContent(), '1');
    await page.locator('#sheet').selectOption('Peserta');

    const invalids = [
      ['duplicate.xlsx', [['Nomor Pendaftaran','Nama Peserta'],['D-1','Satu'],['D-1','Dua']], 'duplikat'],
      ['missing.xlsx', [['Nomor Pendaftaran','Nama Peserta'],['D-1','']], 'Baris 2'],
      ['empty.xlsx', [['Nomor Pendaftaran','Nama Peserta']], 'belum berisi peserta'],
      ['headers.xlsx', [['Nama','Usia'],['Satu',12]], 'harus memiliki kolom']
    ];
    for (const [name, data, expected] of invalids) {
      await upload(fixture(name, [['Peserta', data]]), expected);
      assert.equal(await page.locator('#count').textContent(), '13');
      assert.match(await page.locator('#data-source').textContent(), /pilihan.xlsx/);
      assert.equal(await page.locator('#export').isEnabled(), true);
    }
    await upload(multi, '13 peserta dari file pilihan'); // Re-selecting the same file must work.
    await page.locator('#search').fill('Peserta Uji 12');
    assert.equal(await page.locator('#rows tr').count(), 1);
    const downloaded = page.waitForEvent('download');
    await page.locator('#export').click();
    const file = path.join(out, 'excel-selected.pdf');
    await (await downloaded).saveAs(file);
    const pdf = await PDFDocument.load(fs.readFileSync(file));
    assert.equal(pdf.getPageCount(), 3);
    for (const p of pdf.getPages()) {
      assert.ok(Math.abs(p.getWidth() - 297 * 72 / 25.4) < .01);
      assert.ok(Math.abs(p.getHeight() - 210 * 72 / 25.4) < .01);
    }
    const streams = pdf.getPages().map(p => {
      const contents=p.node.lookup(PDFName.of('Contents'));
      return Array.from({length:contents.size()},(_,i)=>Buffer.from(decodePDFRawStream(pdf.context.lookup(contents.get(i))).decode()).toString()).join('');
    });
    assert.deepEqual(streams.map(s=>(s.match(/\[2\.2 1\.7\] 0 d/g)||[]).length),[6,6,1]);
    const text = execFileSync('pdftotext', ['-layout', file, '-'], { encoding: 'utf8' });
    for (let i = 1; i <= 13; i++) assert.equal(text.split(String(i).padStart(5, '0')).length - 1, 2);
    assert.equal(text.includes('MD-2728'), false);
    assert.equal(text.includes('Tidak dicetak'), false);

    const legacy = fixture('legacy.xls', [['Peserta', [['No. Pendaftaran','Nama Lengkap'],[{t:'n',v:7,z:'00000'},'Peserta Format Angka']]]], 'biff8');
    await upload(legacy, '1 peserta dari file pilihan');
    assert.match(await page.locator('#rows').textContent(), /00007/);
    const templateDownload = page.waitForEvent('download');
    await page.locator('#template').click();
    const template = path.join(out, 'template.xlsx');
    await (await templateDownload).saveAs(template);
    await upload(template, '1 peserta dari file pilihan');
    await upload(multi, '13 peserta dari file pilihan');
    await page.screenshot({path:path.join(out,'excel-desktop.png'),fullPage:true});
    await page.setViewportSize({width:390,height:844});
    assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth>innerWidth),false);
    await page.screenshot({path:path.join(out,'excel-mobile.png'),fullPage:true});
    await page.locator('#crop').uncheck();
    const noCropDownload=page.waitForEvent('download');
    await page.locator('#export').click();
    const noCropFile=path.join(out,'coupon-no-crop.pdf');
    await (await noCropDownload).saveAs(noCropFile);
    const noCrop=await PDFDocument.load(fs.readFileSync(noCropFile));
    const contents=noCrop.getPage(0).node.lookup(PDFName.of('Contents'));
    const operators=Array.from({length:contents.size()},(_,i)=>Buffer.from(decodePDFRawStream(noCrop.context.lookup(contents.get(i))).decode()).toString()).join('');
    assert.equal((operators.match(/\[2\.2 1\.7\] 0 d/g)||[]).length,6);
    await page.locator('#crop').check();
    await upload(realFile, `${realCount} peserta dari file pilihan`);
    await page.setViewportSize({width:1440,height:1100});
    await page.locator('#preview').screenshot({path:path.join(out,'detachable-card.png')});
    const realDownload=page.waitForEvent('download');
    await page.locator('#export').click();
    const realPDF=path.join(out,'detachable-cards.pdf');
    await (await realDownload).saveAs(realPDF);
    assert.equal((await PDFDocument.load(fs.readFileSync(realPDF))).getPageCount(),Math.ceil(realCount/6));
    assert.deepEqual(errors, []);
    console.log('PASS: actual workbook, XLS/XLSX, sheet selection, blank/title rows, header aliases, validation recovery, leading zeros, template, filtered PDF includes all selected-file participants, mobile layout.');
  } finally { await browser.close(); }
})().catch(error => { console.error(error); process.exit(1); });

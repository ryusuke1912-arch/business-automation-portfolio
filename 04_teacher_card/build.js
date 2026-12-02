#!/usr/bin/env node
// 講師紹介カード（A4・1枚）をPDFで出力する。
// 使い方:
//   node build.js                       … teachers/*.json をすべてPDF化
//   node build.js teachers/xxx.json     … 指定した先生だけPDF化
// 出力: output/<jsonファイル名>.pdf（と確認用の .png）
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');

const ROOT = __dirname;
const MIME = { '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.webp': 'image/webp' };

function loadData(file) {
  const data = JSON.parse(fs.readFileSync(file, 'utf8'));
  if (data.photo) {
    const p = path.resolve(ROOT, data.photo);
    if (!fs.existsSync(p)) throw new Error(`写真が見つかりません: ${p}`);
    const mime = MIME[path.extname(p).toLowerCase()] || 'image/png';
    data.photo = `data:${mime};base64,${fs.readFileSync(p).toString('base64')}`;
  }
  return data;
}

(async () => {
  const args = process.argv.slice(2);
  const files = args.length
    ? args.map(a => path.resolve(a))
    : fs.readdirSync(path.join(ROOT, 'teachers')).filter(f => f.endsWith('.json'))
        .map(f => path.join(ROOT, 'teachers', f));

  const template = fs.readFileSync(path.join(ROOT, 'template.html'), 'utf8');
  fs.mkdirSync(path.join(ROOT, 'output'), { recursive: true });

  const browser = await chromium.launch();
  for (const file of files) {
    const data = loadData(file);
    const html = template.replace('<script>',
      `<script>window.CARD_DATA = ${JSON.stringify(data).replace(/</g, '\\u003c')};</script>\n<script>`);
    const page = await browser.newPage({ viewport: { width: 794, height: 1123 }, deviceScaleFactor: 2 });
    await page.setContent(html, { waitUntil: 'networkidle' });
    await page.evaluate(() => document.fonts.ready);

    // はみ出しチェック（エピソードが長すぎる場合など）
    const overflow = await page.evaluate(() => {
      const p = document.querySelector('.page');
      return p.scrollHeight > p.clientHeight + 1;
    });
    if (overflow) console.warn(`⚠ ${path.basename(file)}: 内容がA4に収まっていません。文章を短くしてください。`);

    const base = path.join(ROOT, 'output', path.basename(file, '.json'));
    await page.pdf({ path: `${base}.pdf`, format: 'A4', printBackground: true, preferCSSPageSize: true });
    await page.screenshot({ path: `${base}.png`, fullPage: false });
    await page.close();
    console.log(`✔ ${base}.pdf`);
  }
  await browser.close();
})().catch(e => { console.error(e.message); process.exit(1); });

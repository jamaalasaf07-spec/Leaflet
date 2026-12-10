// Renders leaflet.html to a print-ready A4 landscape PDF and preview PNGs,
// and reports any column or text box whose content overflows.
// Usage: node render.js            (writes Leaflet.pdf, Leaflet.png, Leaflet@3x.png)
const path = require('path');
const { chromium } = require('playwright');

(async () => {
  const src = 'file://' + path.resolve(__dirname, 'leaflet.html');
  const browser = await chromium.launch();

  // Layout report + 2x preview
  const page = await browser.newPage({ viewport: { width: 1123, height: 794 }, deviceScaleFactor: 2 });
  await page.goto(src);
  await page.evaluate(() => document.fonts.ready);
  const report = await page.evaluate(() => {
    const out = [];
    for (const col of document.querySelectorAll('.col')) {
      const box = col.getBoundingClientRect();
      const kids = [...col.children];
      const used = kids.reduce((a, k) => a + k.getBoundingClientRect().height, 0);
      const spare = box.height - used;
      out.push(`${col.className}: blocks ${Math.round(used)}px in ${Math.round(box.height)}px -> ${Math.round(spare)}px left for ${kids.length - 1} gaps (${(spare / (kids.length - 1)).toFixed(1)}px each)`);
    }
    const head = document.querySelector('.head-text').getBoundingClientRect();
    const goals = document.querySelector('.goals').getBoundingClientRect();
    const title = document.querySelector('.title');
    out.push(`title width ${Math.round(title.scrollWidth)}; head-text right ${Math.round(head.right)}; goals left ${Math.round(goals.left)}`);
    const foot = document.querySelector('.foot').getBoundingClientRect();
    out.push(`footer bottom ${Math.round(foot.bottom)} (page 794)`);
    for (const el of document.querySelectorAll('.page *')) {
      if (el.closest('svg')) continue;
      if (el.scrollWidth > el.clientWidth + 1 && getComputedStyle(el).overflow !== 'visible') out.push('h-overflow: ' + el.className);
    }
    return out;
  });
  console.log(report.join('\n'));
  await page.screenshot({ path: path.resolve(__dirname, 'Leaflet.png') });

  // 3x image for printing from an image viewer
  const hi = await browser.newPage({ viewport: { width: 1123, height: 794 }, deviceScaleFactor: 3 });
  await hi.goto(src);
  await hi.evaluate(() => document.fonts.ready);
  await hi.screenshot({ path: path.resolve(__dirname, 'Leaflet@3x.png') });

  // Vector PDF, exactly one A4 landscape page
  await page.emulateMedia({ media: 'print' });
  await page.pdf({ path: path.resolve(__dirname, 'Leaflet.pdf'), width: '297mm', height: '210mm', printBackground: true, preferCSSPageSize: true });
  await browser.close();
})();

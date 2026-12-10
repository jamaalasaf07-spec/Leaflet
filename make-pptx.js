'use strict';
// make-pptx.js: builds Leaflet.pptx, an editable PowerPoint version of leaflet.html.
//
// Everything on the slide is a native PowerPoint object that can be clicked and
// edited. That includes the text boxes, boxes, circles and bars, and the drawings
// (frying pan, pipeline, icons, molecule diagram), which are grouped shapes.
// Only the QR code is a picture.
//
//   npm install pptxgenjs sharp        (playwright too, as for render.js)
//   node make-pptx.js
//   node make-pptx.js --preview --dump (also saves, in the temp folder, a screenshot
//                                       of the layout it reads and that layout as JSON)
//
// How it works: Chrome lays out leaflet.html with the font settings PowerPoint can
// show (see HEADING_PX). The script reads every box, line of text and SVG shape
// from the page and writes it onto the slide with pptxgenjs. A last pass edits the
// slide XML for the things pptxgenjs cannot write: gradient fills, round line
// ends, bars rounded on one side, groups, kerning and picture fallbacks.

const fs = require('fs');
const os = require('os');
const path = require('path');
const { chromium } = require('playwright');
const PptxGenJS = require('pptxgenjs');
const sharp = require('sharp');
const JSZip = require(require.resolve('jszip', { paths: [require.resolve('pptxgenjs')] }));

const HTML = path.join(__dirname, 'leaflet.html');
const OUT = path.join(__dirname, 'Leaflet.pptx');
const PLAIN = path.join(__dirname, 'Biodiesel leaflet.pptx'); // the same slide, as an ordinary PowerPoint file
const NOTES = path.join(__dirname, 'Presenter-notes.md');

// PowerPoint can only use the standard width and optical size of Bricolage
// Grotesque ("Bricolage Grotesque" + Bold). That sets 8-23% wider than the
// condensed settings in the leaflet, so these headings are a little smaller here.
const HEADING_PX = { '.title': 43, '.h2': 21, '.h3': 14, '.card-title': 12.5, '.tile-num': 20 };
// Big headings are kerned rather than given negative letter-spacing.
const NO_TRACKING = ['.title', '.h2'];

// Names shown in PowerPoint's Selection Pane (Home > Arrange > Selection Pane).
const DRAWINGS = [
  ['.pan', 'Frying pan pouring oil', ['Oil stream', 'Oil drip', 'Oil drip', 'Pan handle', 'Hole in handle', 'Pan body', 'Pan rim', 'Oil in the pan', 'Shine on the oil']],
  ['.pipe', 'Pipeline from pan to pump', ['Pipe (amber to green)', 'Flow arrow', 'Flow arrow', 'Flow arrow', 'Flow arrow', 'Flow arrow', 'Flow arrow', 'Flow arrow', 'Flow arrow', 'Station 1', 'Number 1', 'Station 2', 'Number 2', 'Station 3', 'Number 3', 'Fuel drop', 'Shine on the drop']],
  ['.fork-svg', 'Arrows to the two fates', ['Arrow to the sink', 'Arrowhead', 'Arrow to recycling', 'Arrowhead']],
  ['.card-drain svg', 'Icon: cross'],
  ['.card-rec svg', 'Icon: tick'],
  ['.dyk-ico svg', 'Icon: fuel pump'],
  ['.mol-svg', 'Molecule diagram'],
  ['.scan svg', 'Arrow'],
];
const STEP_ICONS = ['Icon: lorry', 'Icon: filter', 'Icon: flask', 'Icon: reactor', 'Icon: settling tank', 'Icon: fuel pump'];

const THEME = { // the leaflet's palette, so PowerPoint's colour picker offers it
  name: 'Waste oil to biodiesel',
  dk1: '1B2420', lt1: 'FFFFFF', dk2: '1F5A40', lt2: 'FBF7EE',
  accent1: 'E9A21C', accent2: '1F5A40', accent3: '2E8259', accent4: '9A5B00', accent5: '5E544C', accent6: 'D9820B',
  hlink: '1F5A40', folHlink: '6E5A1E',
};

// PowerPoint lays out lines without looking at the font's own metrics: a single-spaced line
// is 1.2 x the font size, with the baseline 1.0 x the size below its top. With exact line
// spacing L the extra room goes above the text, so the first baseline sits L - 0.2 x size
// below the top of the text box. (Checked against LibreOffice's PowerPoint import: within 1px.)
const DESCENT = 0.2;

const IN = (px) => +(px / 96).toFixed(4);   // CSS px -> inches
const PT = (px) => +(px * 0.75).toFixed(3); // CSS px -> points
const EMU = (px) => Math.round(px / 96 * 914400);

// ---------------------------------------------------------------- in the page
function emulatePowerPoint({ HEADING_PX, NO_TRACKING, DRAWINGS, STEP_ICONS }) {
  for (const e of document.querySelectorAll('.page *')) {
    const cs = getComputedStyle(e);
    if (/Bricolage/.test(cs.fontFamily)) {
      e.style.fontVariationSettings = "'opsz' 14, 'wght' 700, 'wdth' 100";
      e.style.fontOpticalSizing = 'none';
      e.style.fontWeight = '700';
      e.style.fontStretch = '100%';
    } else {
      e.style.fontWeight = parseFloat(cs.fontWeight) >= 600 ? '700' : '400'; // Inter Regular / Bold
    }
    // pptxgenjs turns kerning off in letter-spaced text, so do the same here
    if (cs.letterSpacing !== 'normal' && parseFloat(cs.letterSpacing) !== 0) e.style.fontKerning = 'none';
  }
  for (const [sel, px] of Object.entries(HEADING_PX)) document.querySelectorAll(sel).forEach((e) => { e.style.fontSize = px + 'px'; });
  for (const sel of NO_TRACKING) document.querySelectorAll(`${sel}, ${sel} *`).forEach((e) => { e.style.letterSpacing = '0'; e.style.fontKerning = 'normal'; });
  document.querySelector('.title').style.lineHeight = '50px'; // keep the header's spacing
  // Use sizes a person would pick in PowerPoint: font sizes and line spacing in half points,
  // letter spacing in tenths. Every value is read first, so changing a parent changes nothing else.
  const nice = (px, step) => (Math.round((px * 0.75) / step) * step) / 0.75;
  const els = [...document.querySelectorAll('.page *')].filter((e) => !(e instanceof SVGElement) || e.tagName === 'text' || e.tagName === 'tspan');
  const was = els.map((e) => { const cs = getComputedStyle(e); return { fs: parseFloat(cs.fontSize), lh: cs.lineHeight, ls: cs.letterSpacing }; });
  els.forEach((e, i) => {
    const { fs, lh, ls } = was[i];
    if (e instanceof SVGElement) { // SVG text is scaled with its drawing: round the size it is drawn at
      const m = e.getScreenCTM(); const k = Math.hypot(m.a, m.b);
      e.style.fontSize = nice(fs * k, 0.5) / k + 'px';
      return;
    }
    const size = nice(fs, 0.5);
    e.style.fontSize = size + 'px';
    if (lh !== 'normal') e.style.lineHeight = nice((parseFloat(lh) * size) / fs, 0.5) + 'px';
    if (ls !== 'normal' && parseFloat(ls)) e.style.letterSpacing = nice((parseFloat(ls) * size) / fs, 0.1) + 'px';
  });
  for (const [sel, name, parts] of DRAWINGS) {
    document.querySelectorAll(sel).forEach((e) => { e.dataset.pptxName = name; if (parts) e.dataset.pptxParts = parts.join('|'); });
  }
  document.querySelectorAll('.step .ico svg').forEach((e, i) => { e.dataset.pptxName = STEP_ICONS[i] || 'Icon'; });
  const qr = document.querySelector('.qr-tile svg');
  qr.dataset.pptxName = 'QR code (recyclenow.com)';
  qr.dataset.pptxImage = '1';
}

function checkFit() {
  const problems = [];
  const report = [];
  for (const col of document.querySelectorAll('.col')) {
    const c = col.getBoundingClientRect();
    const kids = [...col.children].map((k) => k.getBoundingClientRect());
    const used = kids.reduce((s, r) => s + r.height, 0);
    const spare = (c.height - used) / Math.max(1, kids.length - 1);
    report.push(`${col.className}: ${used.toFixed(0)} of ${c.height.toFixed(0)}px used, ${spare.toFixed(1)}px between blocks`);
    if (spare < 6) problems.push(`${col.className} is too full`);
  }
  const oneLine = ['.title', '.h2', '.h3', '.card-title', '.tile-num', '.step-name', '.kicker', '.colkick', '.fork-lead', '.bar-lab', '.div-lab', '.sdg'];
  for (const sel of oneLine) {
    for (const e of document.querySelectorAll(sel)) {
      const cs = getComputedStyle(e);
      const lines = Math.round((e.getBoundingClientRect().height - parseFloat(cs.paddingTop) - parseFloat(cs.paddingBottom)) / parseFloat(cs.lineHeight));
      if (lines !== 1) problems.push(`${sel} "${e.textContent.trim().slice(0, 30)}" wraps to ${lines} lines`);
      if (e.scrollWidth > e.clientWidth + 0.5 && cs.display !== 'inline') problems.push(`${sel} "${e.textContent.trim().slice(0, 30)}" overflows its box`);
    }
  }
  for (const s of document.querySelectorAll('.sec-head')) {
    const h = s.querySelector('.h3').getBoundingClientRect();
    const chip = s.querySelector('.sdg');
    if (chip && chip.getBoundingClientRect().left - h.right < 6) problems.push(`heading "${s.textContent.trim().slice(0, 30)}" runs into its label`);
  }
  const t = document.querySelector('.title').getBoundingClientRect();
  const g = document.querySelector('.goals').getBoundingClientRect();
  report.push(`title ends at ${t.right.toFixed(0)}px, SDG goals start at ${g.left.toFixed(0)}px`);
  if (g.left - t.right < 20) problems.push('title runs into the SDG goals');
  return { problems, report };
}

function extract() {
  const SVGNS = 'http://www.w3.org/2000/svg';
  const METRICS = { 'Inter': { a: 1984 / 2048, d: 494 / 2048 }, 'Bricolage Grotesque': { a: 0.93, d: 0.27 } };
  const items = [];

  const color = (c) => {
    if (!c || c === 'none' || c === 'transparent') return null;
    const m = c.match(/rgba?\(([^)]+)\)/);
    if (!m) return null;
    const p = m[1].split(/[\s,/]+/).filter(Boolean).map(Number);
    const alpha = p.length > 3 ? p[3] : 1;
    if (alpha === 0) return null;
    return { hex: p.slice(0, 3).map((v) => Math.round(v).toString(16).padStart(2, '0')).join('').toUpperCase(), alpha };
  };
  const fontOf = (cs) => (/Bricolage/.test(cs.fontFamily) ? 'Bricolage Grotesque' : 'Inter');
  const clean = (s) => s.replace(/\s+/g, ' ').trim();

  const NAMES = [
    ['goal', 'SDG badge'], ['card-drain', 'Card: down the sink'], ['card-rec', 'Card: bottled and recycled'],
    ['tile', 'Stat tile'], ['dyk-ico', 'Icon circle'], ['dyk', 'Did you know? box'], ['spine', 'Process line (amber to green)'],
    ['ico', 'Step circle'], ['box-sand', 'Box: molecules'], ['box-mint', 'Box: greenhouse gases'], ['box-forest', 'Box: what can you do?'],
    ['bar', 'Bar'], ['zero', 'Zero line'], ['dot', 'Bullet'], ['num', 'Number circle'], ['qr-tile', 'QR code background'],
    ['sdg', 'Label'], ['foot', 'Footer rule'],
  ];
  const shapeName = (el) => {
    for (const [cls, name] of NAMES) if (el.classList.contains(cls)) return name;
    return 'Shape';
  };

  // ---- boxes (backgrounds and borders)
  function boxShapes(el, cs) {
    const r = el.getBoundingClientRect();
    if (r.width < 0.5 || r.height < 0.5) return [];
    const out = [];
    const fill = color(cs.backgroundColor);
    let grad = null;
    if (/linear-gradient/.test(cs.backgroundImage)) {
      const stops = [...cs.backgroundImage.matchAll(/(rgba?\([^)]+\))\s+([\d.]+)%/g)].map((m) => ({ hex: color(m[1]).hex, pos: parseFloat(m[2]) / 100 }));
      grad = { angle: 90, stops }; // top to bottom
    }
    const sides = ['Top', 'Right', 'Bottom', 'Left'];
    const bw = sides.map((s) => parseFloat(cs[`border${s}Width`]) || 0);
    const bc = sides.map((s) => color(cs[`border${s}Color`]));
    const uniform = bw[0] > 0 && bw.every((w) => w === bw[0]) && bc.every((c) => c && c.hex === bc[0].hex);
    const radius = (v) => (v.endsWith('%') ? (parseFloat(v) / 100) * Math.min(r.width, r.height) : parseFloat(v) || 0);
    const radii = ['TopLeft', 'TopRight', 'BottomRight', 'BottomLeft'].map((k) => Math.min(radius(cs[`border${k}Radius`]), Math.min(r.width, r.height) / 2));
    if (fill || grad || uniform) {
      const it = { kind: 'shape', name: shapeName(el), x: r.left, y: r.top, w: r.width, h: r.height, fill: fill || (grad && { hex: grad.stops[0].hex, alpha: 1 }), grad, line: null };
      let rr = radii;
      if (uniform) { // PowerPoint centres an outline on the shape's edge; CSS draws it inside
        const w = bw[0];
        Object.assign(it, { x: r.left + w / 2, y: r.top + w / 2, w: r.width - w, h: r.height - w });
        it.line = { color: bc[0].hex, alpha: bc[0].alpha, width: w };
        rr = radii.map((v) => Math.max(0, v - w / 2));
      }
      const min = Math.min(it.w, it.h);
      const [tl, tr, br, bl] = rr;
      if (rr.every((v) => v < 0.01)) it.geom = 'rect';
      else if (rr.every((v) => Math.abs(v - tl) < 0.01)) {
        if (tl >= min / 2 - 0.01 && Math.abs(it.w - it.h) < 0.5) it.geom = 'ellipse';
        else { it.geom = 'roundRect'; it.radius = Math.min(tl, min / 2); }
      } else if (tl < 0.01 && bl < 0.01 && Math.abs(tr - br) < 0.01) { it.geom = 'round2'; it.side = 'right'; it.radius = tr; }
      else if (tr < 0.01 && br < 0.01 && Math.abs(tl - bl) < 0.01) { it.geom = 'round2'; it.side = 'left'; it.radius = tl; }
      else { it.geom = 'roundRect'; it.radius = Math.max(...rr); }
      out.push(it);
    } else if (bw[0] > 0 && bc[0] && bw[1] === 0 && bw[2] === 0 && bw[3] === 0) {
      out.push({ kind: 'shape', geom: 'rect', name: shapeName(el), x: r.left, y: r.top, w: r.width, h: bw[0], fill: bc[0], line: null, rule: true });
    }
    return out;
  }

  // ---- text
  const isInlineEl = (n) => n.nodeType === 1 && n.namespaceURI !== SVGNS && n.tagName !== 'BR' && getComputedStyle(n).display === 'inline';
  const isTextBlock = (el) => [...el.childNodes].some((n) => (n.nodeType === 3 && n.textContent.trim()) || (isInlineEl(n) && n.textContent.trim()));

  function styleOf(el) {
    const cs = getComputedStyle(el);
    const font = fontOf(cs);
    const supEl = el.closest('sup');
    const size = supEl ? parseFloat(getComputedStyle(supEl.parentElement).fontSize) : parseFloat(cs.fontSize);
    const ls = cs.letterSpacing === 'normal' ? 0 : parseFloat(cs.letterSpacing);
    return {
      font, size, sup: !!supEl,
      bold: font === 'Bricolage Grotesque' || parseFloat(cs.fontWeight) >= 600,
      italic: cs.fontStyle === 'italic',
      color: (color(cs.color) || { hex: '000000' }).hex,
      spacing: Math.abs(ls) < 0.01 ? 0 : +ls.toFixed(3),
      upper: cs.textTransform === 'uppercase',
      nowrap: cs.whiteSpace === 'nowrap',
    };
  }

  // Every rendered character of a block, in order, with spaces and <br>s as markers.
  function charsOf(block) {
    const list = [];
    const visit = (node) => {
      for (const n of node.childNodes) {
        if (n.nodeType === 3) {
          const st = styleOf(n.parentElement);
          const s = n.textContent;
          for (let i = 0; i < s.length; i++) {
            const ch = s[i];
            if (ch !== '\u00A0' && /\s/.test(ch)) { list.push({ space: 1, st }); continue; }
            const rg = document.createRange();
            rg.setStart(n, i); rg.setEnd(n, i + 1);
            list.push({ ch: st.upper ? ch.toUpperCase() : ch, rg, st });
          }
        } else if (n.nodeType === 1) {
          if (n.tagName === 'BR') list.push({ br: true });
          else if (n.namespaceURI === SVGNS) continue;
          else {
            const gap = Math.round((parseFloat(getComputedStyle(n).marginLeft) || 0) / 3); // a left margin becomes spaces
            if (gap >= 1) list.push({ space: gap, st: styleOf(node.nodeType === 1 ? node : n), margin: true });
            visit(n);
          }
        }
      }
    };
    visit(block);
    return list;
  }

  // Split the characters into the lines Chrome drew.
  function linesOf(list, lh) {
    const lines = [[]];
    const breaks = []; // why each line after the first starts: 'br' | 'space' | 'none'
    const starts = [0]; // index (in `glyphs`) of the first character of each line
    const glyphs = [];
    let prev = null;
    let pending = null; // collapsed whitespace waiting to be written
    for (const it of list) {
      if (it.br) { lines.push([]); breaks.push('br'); starts.push(glyphs.length); prev = null; pending = null; continue; }
      if (it.space) {
        if (!pending) pending = { n: 0, st: it.st };
        pending.n = it.margin ? pending.n + it.space : Math.max(pending.n, 1);
        continue;
      }
      const rc = it.rg.getClientRects()[0];
      if (!rc) continue;
      const cy = (rc.top + rc.bottom) / 2;
      if (prev && rc.left < prev.right - 0.5 && cy > prev.cy + lh * 0.5) {
        lines.push([]); breaks.push(pending ? 'space' : 'none'); starts.push(glyphs.length); pending = null;
      }
      const cur = lines[lines.length - 1];
      if (pending && cur.length) cur.push({ ch: ' '.repeat(pending.n), st: pending.st, space: true });
      pending = null;
      cur.push({ ch: it.ch, st: it.st, rc });
      glyphs.push(it);
      prev = { right: rc.right, cy };
    }
    return { lines, breaks, starts, glyphs };
  }

  function lineWidth(line) {
    const g = line.filter((c) => !c.space);
    return g.length ? g[g.length - 1].rc.right - g[0].rc.left : 0;
  }

  // Widths at which the block keeps exactly the same line breaks, with and
  // without kerning, so PowerPoint can wrap the text itself and still match.
  function safeWidths(el, cs, info, nLines, lh, w0) {
    const pad = (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.paddingBottom) || 0) + (parseFloat(cs.borderTopWidth) || 0) + (parseFloat(cs.borderBottomWidth) || 0);
    const saved = el.getAttribute('style');
    const test = (w, kern) => {
      el.style.setProperty('width', w + 'px', 'important');
      el.style.setProperty('max-width', 'none', 'important');
      el.style.setProperty('min-width', '0', 'important');
      el.style.setProperty('flex', 'none', 'important');
      el.style.setProperty('box-sizing', 'content-box', 'important');
      el.style.setProperty('font-kerning', kern, 'important');
      for (const d of el.querySelectorAll('*')) d.style.setProperty('font-kerning', kern, 'important');
      const h = el.getBoundingClientRect().height - pad;
      if (Math.round(h / lh) !== nLines) return false;
      for (const k of info.starts.slice(1)) {
        const a = info.glyphs[k - 1].rg.getClientRects()[0];
        const b = info.glyphs[k].rg.getClientRects()[0];
        if (!a || !b || !(b.left < a.right - 0.5 && (b.top + b.bottom) / 2 > (a.top + a.bottom) / 2 + lh * 0.5)) return false;
      }
      return true;
    };
    const savedKids = [...el.querySelectorAll('*')].map((d) => [d, d.getAttribute('style')]);
    const ok = [];
    const lo = Math.max(10, Math.floor(w0 - 16));
    const hi = Math.ceil(w0 + 60);
    for (let w = lo; w <= hi; w += 0.5) ok.push([w, test(w, 'normal') && test(w, 'none')]);
    if (saved === null) el.removeAttribute('style'); else el.setAttribute('style', saved);
    for (const [d, s] of savedKids) { if (s === null) d.removeAttribute('style'); else d.setAttribute('style', s); }
    // the run of good widths around w0
    let best = null;
    let run = null;
    for (const [w, good] of ok) {
      if (good) { run = run ? [run[0], w] : [w, w]; } else if (run) { if (!best || run[1] - run[0] > best[1] - best[0]) best = run; run = null; }
    }
    if (run && (!best || run[1] - run[0] >= best[1] - best[0])) best = [...run, 'open'];
    return best;
  }

  // y of the first line's baseline, read from a zero-size inline-block placed just before the
  // first text (inside a flex or grid box the text gets a wrapper, so the probe sits on its line)
  function baselineOf(el) {
    const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, { acceptNode: (n) => (n.textContent.trim() ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP) });
    const t = walk.nextNode();
    const probe = document.createElement('span');
    probe.style.cssText = 'display:inline-block;width:0;height:0;margin:0;padding:0;border:0;vertical-align:baseline';
    const parent = t.parentNode;
    const wrap = /flex|grid/.test(getComputedStyle(parent).display) ? document.createElement('span') : null;
    if (wrap) { parent.insertBefore(wrap, t); wrap.append(probe, t); } else parent.insertBefore(probe, t);
    const y = probe.getBoundingClientRect().bottom;
    if (wrap) { parent.insertBefore(t, wrap); wrap.remove(); } else probe.remove();
    return y;
  }

  function textBlock(el, cs, shape) {
    const r = el.getBoundingClientRect();
    const pl = parseFloat(cs.paddingLeft) + parseFloat(cs.borderLeftWidth);
    const pr = parseFloat(cs.paddingRight) + parseFloat(cs.borderRightWidth);
    const pt = parseFloat(cs.paddingTop) + parseFloat(cs.borderTopWidth);
    const content = { left: r.left + pl, top: r.top + pt, right: r.right - pr, width: r.width - pl - pr };
    const lh = parseFloat(cs.lineHeight);
    const info = linesOf(charsOf(el), lh);
    const { lines, breaks } = info;
    const nLines = lines.length;
    const maxW = Math.max(...lines.map(lineWidth));
    const align = { center: 'center', right: 'right', end: 'right' }[cs.textAlign] || 'left';
    const wraps = !shape && (el.tagName === 'P' || breaks.some((b) => b !== 'br'));

    let mode = 'none';
    let w = maxW * 1.06 + 6;
    if (wraps) {
      const win = safeWidths(el, cs, info, nLines, lh, content.width);
      const margin = Math.max(2, 0.012 * content.width);
      if (win && win[1] - win[0] >= 2 * margin) {
        mode = 'wrap';
        w = win[2] === 'open' ? Math.max(content.width, win[0] + 4 * margin) : (win[0] + win[1]) / 2;
      } else {
        mode = 'forced';
        w = content.width * 1.04 + 4;
      }
    }
    // runs
    const runs = [];
    const key = (st) => JSON.stringify(st);
    lines.forEach((line, li) => {
      let breakBefore = false;
      if (li > 0) {
        const why = breaks[li - 1];
        if (why === 'br' || mode === 'forced') breakBefore = true;
        else if (why === 'space' && runs.length) runs[runs.length - 1].text += ' ';
      }
      for (const c of line) {
        const text = c.space && c.st.nowrap ? c.ch.replace(/ /g, '\u00A0') : c.ch;
        const last = runs[runs.length - 1];
        if (last && !breakBefore && key(last.st) === key(c.st)) last.text += text;
        else { runs.push({ text, st: c.st, breakBefore }); breakBefore = false; }
      }
    });
    let x = content.left;
    if (align === 'center') x = content.left + content.width / 2 - w / 2;
    if (align === 'right') x = content.right - w;
    const first = (lines[0].find((c) => !c.space) || { st: styleOf(el) }).st;
    const text = clean(runs.map((q) => q.text).join(' '));
    const item = { kind: 'text', name: `Text: ${text.slice(0, 40)}`, x, y: content.top, base: baselineOf(el), w, h: nLines * lh, lh, align, wrap: mode !== 'none', mode, runs, font: first.font, size: first.size, lines: nLines };
    if (shape) {
      Object.assign(item, { kind: 'shapeText', shape, name: `${shape.name}: ${text}`, align: 'center' });
    }
    return item;
  }

  // ---- SVG
  function parsePath(d) {
    const tok = d.match(/[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d*\.\d+|\d+\.?)(?:[eE][-+]?\d+)?/g) || [];
    const out = [];
    let i = 0; let cmd = ''; let x = 0; let y = 0; let sx = 0; let sy = 0; let lc = null; let lq = null;
    const num = () => parseFloat(tok[i++]);
    const isCmd = (t) => /^[A-Za-z]$/.test(t);
    while (i < tok.length) {
      if (isCmd(tok[i])) cmd = tok[i++];
      const rel = cmd === cmd.toLowerCase();
      const C = cmd.toUpperCase();
      const ox = rel ? x : 0; const oy = rel ? y : 0;
      if (C === 'Z') { out.push({ t: 'Z' }); x = sx; y = sy; lc = lq = null; continue; }
      if (C === 'M') { x = ox + num(); y = oy + num(); sx = x; sy = y; out.push({ t: 'M', x, y }); cmd = rel ? 'l' : 'L'; lc = lq = null; continue; }
      if (C === 'L') { x = ox + num(); y = oy + num(); out.push({ t: 'L', x, y }); lc = lq = null; continue; }
      if (C === 'H') { x = ox + num(); out.push({ t: 'L', x, y }); lc = lq = null; continue; }
      if (C === 'V') { y = oy + num(); out.push({ t: 'L', x, y }); lc = lq = null; continue; }
      if (C === 'C' || C === 'S') {
        let x1; let y1;
        if (C === 'C') { x1 = ox + num(); y1 = oy + num(); } else { x1 = lc ? 2 * x - lc[0] : x; y1 = lc ? 2 * y - lc[1] : y; }
        const x2 = ox + num(); const y2 = oy + num(); const ex = ox + num(); const ey = oy + num();
        out.push({ t: 'C', x1, y1, x2, y2, x: ex, y: ey }); lc = [x2, y2]; lq = null; x = ex; y = ey; continue;
      }
      if (C === 'Q' || C === 'T') {
        let x1; let y1;
        if (C === 'Q') { x1 = ox + num(); y1 = oy + num(); } else { x1 = lq ? 2 * x - lq[0] : x; y1 = lq ? 2 * y - lq[1] : y; }
        const ex = ox + num(); const ey = oy + num();
        out.push({ t: 'Q', x1, y1, x: ex, y: ey }); lq = [x1, y1]; lc = null; x = ex; y = ey; continue;
      }
      if (C === 'A') {
        const rx = num(); const ry = num(); const rot = num(); const fa = num(); const fs = num();
        const ex = ox + num(); const ey = oy + num();
        out.push(...arcToCubics(x, y, rx, ry, rot, fa, fs, ex, ey)); x = ex; y = ey; lc = lq = null; continue;
      }
      i++; // unknown token
    }
    return out;
  }

  function arcToCubics(x1, y1, rx, ry, phiDeg, fa, fs, x2, y2) {
    if (!rx || !ry) return [{ t: 'L', x: x2, y: y2 }];
    const phi = (phiDeg * Math.PI) / 180; const cos = Math.cos(phi); const sin = Math.sin(phi);
    const dx = (x1 - x2) / 2; const dy = (y1 - y2) / 2;
    const x1p = cos * dx + sin * dy; const y1p = -sin * dx + cos * dy;
    rx = Math.abs(rx); ry = Math.abs(ry);
    const lam = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
    if (lam > 1) { rx *= Math.sqrt(lam); ry *= Math.sqrt(lam); }
    const num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p;
    const den = rx * rx * y1p * y1p + ry * ry * x1p * x1p;
    let coef = Math.sqrt(Math.max(0, num / den));
    if (fa === fs) coef = -coef;
    const cxp = (coef * rx * y1p) / ry; const cyp = (-coef * ry * x1p) / rx;
    const cx = cos * cxp - sin * cyp + (x1 + x2) / 2; const cy = sin * cxp + cos * cyp + (y1 + y2) / 2;
    const ang = (ux, uy, vx, vy) => Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy);
    const t1 = ang(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
    let dt = ang((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry);
    if (!fs && dt > 0) dt -= 2 * Math.PI; else if (fs && dt < 0) dt += 2 * Math.PI;
    const n = Math.max(1, Math.ceil(Math.abs(dt) / (Math.PI / 2) - 1e-9));
    const d = dt / n; const k = (4 / 3) * Math.tan(d / 4);
    const P = (ux, uy) => [cx + cos * rx * ux - sin * ry * uy, cy + sin * rx * ux + cos * ry * uy];
    const out = [];
    for (let j = 0; j < n; j++) {
      const a = t1 + j * d; const b = a + d;
      const c1 = P(Math.cos(a) - k * Math.sin(a), Math.sin(a) + k * Math.cos(a));
      const c2 = P(Math.cos(b) + k * Math.sin(b), Math.sin(b) - k * Math.cos(b));
      const e = j === n - 1 ? [x2, y2] : P(Math.cos(b), Math.sin(b));
      out.push({ t: 'C', x1: c1[0], y1: c1[1], x2: c2[0], y2: c2[1], x: e[0], y: e[1] });
    }
    return out;
  }

  const norm = (deg) => { const v = ((deg % 360) + 360) % 360; return Math.abs(v) < 0.01 || Math.abs(v - 360) < 0.01 ? 0 : +v.toFixed(3); };

  function paint(value, opacity, groupOpacity) {
    const c = color(value);
    if (!c) return null;
    return { hex: c.hex, alpha: c.alpha * (parseFloat(opacity) || 1) * groupOpacity };
  }

  function svgShape(n, tag, cs, op, svg) {
    const m = n.getScreenCTM();
    const s = Math.hypot(m.a, m.b);
    const rot = norm((Math.atan2(m.b, m.a) * 180) / Math.PI);
    const P = (x, y) => [m.a * x + m.c * y + m.e, m.b * x + m.d * y + m.f];
    const fill = paint(cs.fill, cs.fillOpacity, op);
    const stroke = paint(cs.stroke, cs.strokeOpacity, op);
    const sw = parseFloat(cs.strokeWidth) || 0;
    const line = stroke && sw > 0 ? { color: stroke.hex, alpha: stroke.alpha, width: sw * s, cap: cs.strokeLinecap, join: cs.strokeLinejoin } : null;
    const frame = (bx, by, bw, bh) => { const [cx, cy] = P(bx + bw / 2, by + bh / 2); return { x: cx - (bw * s) / 2, y: cy - (bh * s) / 2, w: bw * s, h: bh * s, rot }; };
    const a = (name) => n[name].baseVal.value;
    if (tag === 'circle') return { kind: 'shape', geom: 'ellipse', name: 'Circle', ...frame(a('cx') - a('r'), a('cy') - a('r'), 2 * a('r'), 2 * a('r')), fill, line };
    if (tag === 'ellipse') return { kind: 'shape', geom: 'ellipse', name: 'Oval', ...frame(a('cx') - a('rx'), a('cy') - a('ry'), 2 * a('rx'), 2 * a('ry')), fill, line };
    if (tag === 'rect') {
      const rx = a('rx') || a('ry') || 0;
      const it = { kind: 'shape', name: 'Rectangle', ...frame(a('x'), a('y'), a('width'), a('height')), fill, line };
      if (rx > 0) { it.geom = 'roundRect'; it.radius = Math.min(rx, Math.min(a('width'), a('height')) / 2) * s; } else it.geom = 'rect';
      return it;
    }
    let segs;
    if (tag === 'line') {
      const [x1, y1, x2, y2] = ['x1', 'y1', 'x2', 'y2'].map(a);
      const gm = /url\(["']?#([^"')]+)/.exec(cs.stroke);
      if (gm && y1 === y2 && cs.strokeLinecap === 'round') { // thick round-ended gradient line: a pill
        const g = svg.querySelector(`#${gm[1]}`);
        const left = Math.min(x1, x2) - sw / 2; const width = Math.abs(x2 - x1) + sw;
        const gx1 = g.x1.baseVal.value; const gx2 = g.x2.baseVal.value;
        const stops = [...g.querySelectorAll('stop')].map((st) => {
          const xg = gx1 + st.offset.baseVal * (gx2 - gx1);
          return { hex: color(getComputedStyle(st).stopColor).hex, pos: Math.min(1, Math.max(0, (xg - left) / width)) };
        });
        return { kind: 'shape', geom: 'roundRect', name: 'Pipe', radius: (sw / 2) * s, ...frame(left, y1 - sw / 2, width, sw), fill: { hex: stops[0].hex, alpha: 1 }, grad: { angle: 0, stops }, line: null };
      }
      segs = [{ t: 'M', x: x1, y: y1 }, { t: 'L', x: x2, y: y2 }];
    } else if (tag === 'path') segs = parsePath(n.getAttribute('d'));
    else return null;
    const xs = []; const ys = [];
    for (const g of segs) for (const k of ['x', 'x1', 'x2']) if (g[k] !== undefined) xs.push(g[k]);
    for (const g of segs) for (const k of ['y', 'y1', 'y2']) if (g[k] !== undefined) ys.push(g[k]);
    let bx = Math.min(...xs); let by = Math.min(...ys); let bw = Math.max(...xs) - bx; let bh = Math.max(...ys) - by;
    if (bw < 0.5) { bx -= (0.5 - bw) / 2; bw = 0.5; }
    if (bh < 0.5) { by -= (0.5 - bh) / 2; bh = 0.5; }
    const L = (x, y) => [(x - bx) * s, (y - by) * s];
    const pts = segs.map((g) => {
      if (g.t === 'Z') return { close: true };
      const [x, y] = L(g.x, g.y);
      if (g.t === 'M') return { x, y, moveTo: true };
      if (g.t === 'L') return { x, y };
      if (g.t === 'C') { const [x1, y1] = L(g.x1, g.y1); const [x2, y2] = L(g.x2, g.y2); return { x, y, curve: { type: 'cubic', x1, y1, x2, y2 } }; }
      const [x1, y1] = L(g.x1, g.y1); return { x, y, curve: { type: 'quadratic', x1, y1 } };
    });
    return { kind: 'shape', geom: 'path', name: fill ? 'Shape' : 'Line', ...frame(bx, by, bw, bh), fill, line, points: pts };
  }

  function svgText(n, cs, op) {
    const m = n.getScreenCTM();
    const s = Math.hypot(m.a, m.b);
    const x = n.x.baseVal[0].value; const y = n.y.baseVal[0].value;
    const bx = m.a * x + m.c * y + m.e; const by = m.b * x + m.d * y + m.f;
    const font = fontOf(cs);
    const size = parseFloat(cs.fontSize) * s;
    const fill = paint(cs.fill, cs.fillOpacity, op) || { hex: '000000' };
    const st = { font, size, sup: false, bold: font === 'Bricolage Grotesque' || parseFloat(cs.fontWeight) >= 600, italic: false, color: fill.hex, spacing: 0, upper: false, nowrap: false };
    const lh = Math.round(size * 1.25 * 0.75 * 2) / 2 / 0.75; // in half points
    const met = METRICS[font];
    const top = by - ((lh - (met.a + met.d) * size) / 2 + met.a * size);
    const w = n.getComputedTextLength() * s * 1.15 + 6;
    const anchor = cs.textAnchor;
    const left = anchor === 'middle' ? bx - w / 2 : anchor === 'end' ? bx - w : bx;
    const text = n.textContent.trim();
    return { kind: 'text', name: `Text: ${text}`, x: left, y: top, base: by, w, h: lh, lh, align: anchor === 'middle' ? 'center' : anchor === 'end' ? 'right' : 'left', wrap: false, mode: 'none', runs: [{ text, st }], font, size, lines: 1 };
  }

  function svgDrawing(svg) {
    const name = svg.dataset.pptxName || 'Drawing';
    const r = svg.getBoundingClientRect();
    if (svg.dataset.pptxImage) {
      const clone = svg.cloneNode(true);
      clone.setAttribute('xmlns', SVGNS);
      clone.setAttribute('width', r.width);
      clone.setAttribute('height', r.height);
      for (const k of Object.keys(clone.dataset)) delete clone.dataset[k];
      items.push({ kind: 'image', name, x: r.left, y: r.top, w: r.width, h: r.height, svg: clone.outerHTML, alt: svg.getAttribute('aria-label') || name });
      return;
    }
    const parts = (svg.dataset.pptxParts || '').split('|').filter(Boolean);
    const out = [];
    let k = 0;
    const visit = (node, op) => {
      for (const n of node.children) {
        const tag = n.tagName.toLowerCase();
        if (['defs', 'title', 'desc', 'lineargradient', 'radialgradient'].includes(tag)) continue;
        const cs = getComputedStyle(n);
        if (cs.display === 'none') continue;
        const o = op * parseFloat(cs.opacity);
        if (tag === 'g') { visit(n, o); continue; }
        const part = parts[k++];
        const it = tag === 'text' ? svgText(n, cs, o) : svgShape(n, tag, cs, o, svg);
        if (!it) continue;
        if (part) it.name = part;
        out.push(it);
      }
    };
    visit(svg, 1);
    if (out.length > 1) items.push({ kind: 'groupStart', name }, ...out, { kind: 'groupEnd' });
    else if (out.length === 1) { if (out[0].name === 'Line' || out[0].name === 'Shape') out[0].name = name; items.push(out[0]); }
  }

  // ---- walk the page in paint order
  function walk(el) {
    const cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility === 'hidden') return;
    if (el.namespaceURI === SVGNS) { svgDrawing(el); return; }
    const shapes = boxShapes(el, cs);
    const textual = isTextBlock(el);
    if (textual && shapes.length === 1 && shapes[0].fill && !shapes[0].line && !shapes[0].rule) { // text inside a filled shape: chips, badges, numbers
      items.push(textBlock(el, cs, shapes[0]));
      return;
    }
    items.push(...shapes);
    if (textual) {
      items.push(textBlock(el, cs, null));
      el.querySelectorAll('svg').forEach(svgDrawing);
      return;
    }
    for (const ch of el.children) walk(ch);
  }
  for (const ch of document.querySelector('.page').children) walk(ch);
  return items;
}

// ---------------------------------------------------------------- in Node
function notesText() {
  if (!fs.existsSync(NOTES)) return '';
  const md = fs.readFileSync(NOTES, 'utf8');
  const a = md.indexOf('## 1.');
  const b = md.indexOf('## 3.');
  if (a < 0 || b < 0) return '';
  return md.slice(a, b)
    .replace(/^---$/gm, '')
    .replace(/^#+\s*/gm, '')
    .replace(/^>\s?/gm, '')
    .replace(/\*\*|__|\*/g, '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function buildPptx(items) {
  const pres = new PptxGenJS();
  pres.defineLayout({ name: 'A4_LANDSCAPE', width: 11.6929, height: 8.2677 });
  pres.layout = 'A4_LANDSCAPE';
  pres.title = 'From Waste Cooking Oil to Biodiesel';
  pres.subject = 'Outreach leaflet, A4 landscape';
  pres.author = 'Outreach leaflet';
  pres.theme = { headFontFace: 'Bricolage Grotesque', bodyFontFace: 'Inter' };
  const slide = pres.addSlide();
  slide.background = { color: 'FBF7EE' };

  const meta = {}; // per object index: changes to make in the XML afterwards
  const groups = [];
  const open = [];
  const last = () => slide._slideObjects.length - 1;
  const transparency = (a) => (a === undefined || a >= 0.999 ? 0 : Math.round((1 - a) * 100));

  const geomOpts = (it) => {
    const o = { x: IN(it.x), y: IN(it.y), w: IN(it.w), h: IN(it.h), objectName: it.name };
    if (it.fill) o.fill = { color: it.fill.hex, transparency: transparency(it.fill.alpha) };
    if (it.line) o.line = { color: it.line.color, width: PT(it.line.width), transparency: transparency(it.line.alpha) };
    if (it.rot) o.rotate = it.rot;
    let type = pres.shapes.RECTANGLE;
    const m = {};
    if (it.geom === 'ellipse') type = pres.shapes.OVAL;
    if (it.geom === 'roundRect') { type = pres.shapes.ROUNDED_RECTANGLE; o.rectRadius = IN(Math.min(it.radius, Math.min(it.w, it.h) / 2)); }
    if (it.geom === 'round2') { // round2SameRect rounds its top corners; turn it so they face the side we want
      type = pres.shapes.ROUND_2_SAME_RECTANGLE;
      const cx = it.x + it.w / 2; const cy = it.y + it.h / 2;
      Object.assign(o, { x: IN(cx - it.h / 2), y: IN(cy - it.w / 2), w: IN(it.h), h: IN(it.w), rotate: it.side === 'right' ? 90 : 270 });
      m.adj = Math.min(50000, Math.round((it.radius / Math.min(it.w, it.h)) * 100000));
    }
    if (it.geom === 'path') {
      type = pres.shapes.CUSTOM_GEOMETRY;
      const c = (v) => +(v / 96).toFixed(5);
      o.points = it.points.map((p) => {
        if (p.close) return { close: true };
        const q = { x: c(p.x), y: c(p.y) };
        if (p.moveTo) q.moveTo = true;
        if (p.curve) q.curve = p.curve.type === 'cubic' ? { type: 'cubic', x1: c(p.curve.x1), y1: c(p.curve.y1), x2: c(p.curve.x2), y2: c(p.curve.y2) } : { type: 'quadratic', x1: c(p.curve.x1), y1: c(p.curve.y1) };
        return q;
      });
    }
    if (it.grad) m.grad = it.grad;
    if (it.line) m.line = { cap: it.line.cap, join: it.line.join };
    return { type, o, m };
  };

  const runOpts = (r, first, it) => {
    const st = r.st;
    const o = { fontFace: st.font, fontSize: PT(st.size), color: st.color, lang: 'en-GB' };
    if (st.bold) o.bold = true;
    if (st.italic) o.italic = true;
    if (st.spacing) o.charSpacing = PT(st.spacing);
    if (st.sup) o.superscript = true;
    if (r.breakBefore) o.softBreakBefore = true;
    if (first) { o.align = it.align; o.lineSpacing = PT(it.lh); }
    return o;
  };

  for (const it of items) {
    if (it.kind === 'groupStart') { open.push({ name: it.name, from: slide._slideObjects.length }); continue; }
    if (it.kind === 'groupEnd') { const g = open.pop(); g.to = last(); if (g.to > g.from) groups.push(g); continue; }
    if (it.kind === 'shape') {
      const { type, o, m } = geomOpts(it);
      slide.addShape(type, o);
      meta[last()] = m;
    } else if (it.kind === 'text' || it.kind === 'shapeText') {
      const runs = it.runs.map((r, i) => ({ text: r.text, options: runOpts(r, i === 0, it) }));
      if (it.kind === 'text') {
        const y = it.base - (it.lh - DESCENT * it.size); // keep the leaflet's baselines
        slide.addText(runs, { x: IN(it.x), y: IN(y), w: IN(it.w), h: IN(it.lines * it.lh), margin: 0, valign: 'top', wrap: it.wrap, isTextBox: true, objectName: it.name });
        meta[last()] = { text: true };
      } else { // text inside a badge, chip or circle: single spacing, centred, nudged by one inset
        const { type, o, m } = geomOpts(it.shape);
        // a centred single line has its baseline 0.4 x size below the middle of the shape
        const nudge = 2 * (it.base - (it.shape.y + it.shape.h / 2) - 0.4 * it.size);
        delete runs[0].options.lineSpacing;
        const margin = nudge >= 0 ? [0, 0, 0, PT(nudge)] : [0, 0, PT(-nudge), 0]; // [left, right, bottom, top]
        slide.addText(runs, { ...o, shape: type, margin, valign: 'middle', wrap: false, objectName: it.name });
        meta[last()] = { ...m, text: true };
      }
    } else if (it.kind === 'image') {
      slide.addImage({ data: 'image/svg+xml;base64,' + Buffer.from(it.svg).toString('base64'), x: IN(it.x), y: IN(it.y), w: IN(it.w), h: IN(it.h), altText: it.alt, objectName: it.name });
      meta[last()] = { image: true };
    }
  }
  const notes = notesText();
  if (notes) slide.addNotes(notes);
  return { pres, meta, groups };
}

// ---------------------------------------------------------------- XML fixes
function gradXml(g) {
  const stops = g.stops.map((s) => `<a:gs pos="${Math.round(s.pos * 100000)}"><a:srgbClr val="${s.hex}"/></a:gs>`).join('');
  return `<a:gradFill rotWithShape="1"><a:gsLst>${stops}</a:gsLst><a:lin ang="${Math.round(g.angle * 60000)}" scaled="0"/></a:gradFill>`;
}

function fixBlock(blk, m) {
  let out = blk;
  // a shape with no outline: say so explicitly
  out = out.replace('<a:ln></a:ln>', '<a:ln><a:noFill/></a:ln>');
  if (m.adj !== undefined) {
    out = out.replace('<a:prstGeom prst="round2SameRect"><a:avLst></a:avLst></a:prstGeom>', `<a:prstGeom prst="round2SameRect"><a:avLst><a:gd name="adj1" fmla="val ${m.adj}"/><a:gd name="adj2" fmla="val 0"/></a:avLst></a:prstGeom>`);
  }
  if (m.grad) out = out.replace(/(<\/a:(?:prstGeom|custGeom)>)<a:solidFill>[\s\S]*?<\/a:solidFill>/, (_, g) => g + gradXml(m.grad));
  if (m.line) {
    const cap = { round: 'rnd', square: 'sq', butt: 'flat' }[m.line.cap] || 'flat';
    const join = { round: '<a:round/>', bevel: '<a:bevel/>' }[m.line.join] || '<a:miter lim="800000"/>';
    out = out.replace(/<a:ln w="(\d+)">([\s\S]*?)<\/a:ln>/, (_, w, inner) => `<a:ln w="${w}" cap="${cap}">${inner}${join}</a:ln>`);
  }
  // kern all text (PowerPoint's default only kerns 12pt and above); letter-spaced runs stay unkerned
  out = out.replace(/<a:rPr (?![^>]*\bkern=)/g, '<a:rPr kern="100" ');
  // pptxgenjs repeats <a:pPr> before every run; only the first one in a paragraph is allowed
  // (PowerPoint repeats words at line ends when it meets the extra ones)
  out = out.replace(/(<\/a:r>|<a:br>[\s\S]*?<\/a:br>|<a:br\/>)<a:pPr[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/g, '$1');
  return out;
}

// The same slide as an ordinary PowerPoint file: shapes numbered and named the way
// PowerPoint names them, no speaker notes, and file properties like a new presentation's.
async function plainCopy(src, dest) {
  const zip = await JSZip.loadAsync(fs.readFileSync(src));
  const files = {};
  for (const [name, entry] of Object.entries(zip.files)) if (!entry.dir) files[name] = await entry.async('nodebuffer');
  const get = (n) => files[n].toString('utf8');
  const put = (n, s) => { files[n] = Buffer.from(s, 'utf8'); };

  // no speaker notes
  for (const n of Object.keys(files)) if (n.startsWith('ppt/notesSlides/')) delete files[n];
  put('[Content_Types].xml', get('[Content_Types].xml').replace(/\s*<Override PartName="\/ppt\/notesSlides\/[^"]*"[^>]*\/>/g, ''));
  let rels = get('ppt/slides/_rels/slide1.xml.rels').replace(/<Relationship [^>]*\/relationships\/notesSlide"[^>]*\/>/g, '');

  // pictures named image1, image2, ...
  const media = Object.keys(files).filter((n) => n.startsWith('ppt/media/')).sort();
  media.forEach((old, i) => {
    const nu = `image${i + 1}${path.extname(old)}`;
    const data = files[old]; delete files[old]; files['ppt/media/' + nu] = data;
    rels = rels.split('../media/' + path.basename(old) + '"').join('../media/' + nu + '"');
  });
  put('ppt/slides/_rels/slide1.xml.rels', rels);

  // shapes numbered in order and named by kind ("TextBox 12", "Oval 40", "Group 7")
  const KIND = { rect: 'Rectangle', roundRect: 'Rectangle: Rounded Corners', round2SameRect: 'Rectangle: Top Corners Rounded', ellipse: 'Oval', custGeom: 'Freeform: Shape' };
  let slide = get('ppt/slides/slide1.xml');
  let id = 1;
  slide = slide.replace(/<p:(nvSpPr|nvPicPr|nvGrpSpPr)>(\s*)<p:cNvPr id="(\d+)" name="([^"]*)"/g, (m, nv, gap, oldId, oldName, at) => {
    if (oldId === '1' && oldName === '') return m; // the slide's own shape tree
    let kind = 'Group';
    if (nv === 'nvPicPr') kind = 'Picture';
    if (nv === 'nvSpPr') {
      const rest = slide.slice(at, at + 4000);
      if (/^[^]*?<p:cNvSpPr txBox="1"/.test(rest.slice(0, rest.indexOf('</p:nvSpPr>')))) kind = 'TextBox';
      else { const g = /<a:(?:prstGeom prst="(\w+)"|(custGeom))/.exec(rest); kind = KIND[g && (g[1] || g[2])] || 'Shape'; }
    }
    id += 1;
    return `<p:${nv}>${gap}<p:cNvPr id="${id}" name="${kind} ${id - 1}"`;
  });
  put('ppt/slides/slide1.xml', slide);
  put('ppt/slideLayouts/slideLayout1.xml', get('ppt/slideLayouts/slideLayout1.xml').replace('<p:cSld name="DEFAULT">', '<p:cSld name="Blank">'));

  // theme named as PowerPoint names it; custom colours and fonts as "Custom 1"
  put('ppt/theme/theme1.xml', get('ppt/theme/theme1.xml')
    .replace(/(<a:theme [^>]*name=")[^"]*"/, '$1Office Theme"')
    .replace(/<a:(clrScheme|fontScheme) name="[^"]*"/g, '<a:$1 name="Custom 1"'));

  // file properties: no author or generator, counts that match the slide
  const core = get('docProps/core.xml');
  const created = /<dcterms:created[^>]*>([^<]*)</.exec(core)[1];
  put('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    + `<dc:title>PowerPoint Presentation</dc:title><cp:revision>1</cp:revision><dcterms:created xsi:type="dcterms:W3CDTF">${created}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${created}</dcterms:modified></cp:coreProperties>`);
  const paras = (slide.match(/<a:p>[^]*?<\/a:p>/g) || []).map((p) => (p.match(/<a:t>([^<]*)<\/a:t>/g) || []).map((t) => t.slice(5, -6)).join('')).filter((t) => t.trim());
  const words = paras.reduce((n, p) => n + p.trim().split(/\s+/).length, 0);
  const fonts = [...new Set([...(slide + get('ppt/slideMasters/slideMaster1.xml')).matchAll(/<a:latin typeface="([^"+][^"]*)"/g)].map((m) => m[1]))].sort();
  const theme = /<a:theme [^>]*name="([^"]*)"/.exec(get('ppt/theme/theme1.xml'))[1];
  const parts = [...fonts, theme, 'PowerPoint Presentation'].map((t) => `<vt:lpstr>${t}</vt:lpstr>`).join('');
  put('docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    + `<TotalTime>0</TotalTime><Words>${words}</Words><Application>Microsoft Office PowerPoint</Application><PresentationFormat>Custom</PresentationFormat><Paragraphs>${paras.length}</Paragraphs><Slides>1</Slides><Notes>0</Notes><HiddenSlides>0</HiddenSlides><MMClips>0</MMClips><ScaleCrop>false</ScaleCrop>`
    + `<HeadingPairs><vt:vector size="6" baseType="variant"><vt:variant><vt:lpstr>Fonts Used</vt:lpstr></vt:variant><vt:variant><vt:i4>${fonts.length}</vt:i4></vt:variant><vt:variant><vt:lpstr>Theme</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant><vt:variant><vt:lpstr>Slide Titles</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>`
    + `<TitlesOfParts><vt:vector size="${fonts.length + 2}" baseType="lpstr">${parts}</vt:vector></TitlesOfParts><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>`);

  const out = new JSZip();
  for (const [name, data] of Object.entries(files)) out.file(name, data, { createFolders: false });
  fs.writeFileSync(dest, await out.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

function frameOf(blk) {
  const m = /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(blk);
  return m ? m.slice(1).map(Number) : null;
}

async function postProcess(file, meta, groups) {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const slidePath = 'ppt/slides/slide1.xml';
  let xml = await zip.file(slidePath).async('string');

  // 1. per-shape fixes
  const blocks = [];
  xml = xml.replace(/<p:(sp|pic)>[\s\S]*?<\/p:\1>/g, (blk) => {
    const id = Number(/<p:cNvPr id="(\d+)"/.exec(blk)[1]);
    const fixed = fixBlock(blk, meta[id - 2] || {});
    blocks.push({ idx: id - 2, xml: fixed });
    return `\u0000${id - 2}\u0000`;
  });
  // 2. groups
  const byIdx = new Map(blocks.map((b) => [b.idx, b.xml]));
  const grouped = new Map();
  let gid = 5000;
  for (const g of groups) {
    const members = [];
    for (let i = g.from; i <= g.to; i++) members.push(byIdx.get(i));
    const fr = members.map(frameOf).filter(Boolean);
    const x0 = Math.min(...fr.map((f) => f[0])); const y0 = Math.min(...fr.map((f) => f[1]));
    const x1 = Math.max(...fr.map((f) => f[0] + f[2])); const y1 = Math.max(...fr.map((f) => f[1] + f[3]));
    const name = g.name.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
    const head = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${gid++}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${x0}" y="${y0}"/><a:ext cx="${x1 - x0}" cy="${y1 - y0}"/><a:chOff x="${x0}" y="${y0}"/><a:chExt cx="${x1 - x0}" cy="${y1 - y0}"/></a:xfrm></p:grpSpPr>`;
    grouped.set(g.from, head + members.join('') + '</p:grpSp>');
    for (let i = g.from + 1; i <= g.to; i++) grouped.set(i, '');
  }
  xml = xml.replace(/\u0000(\d+)\u0000/g, (_, i) => (grouped.has(Number(i)) ? grouped.get(Number(i)) : byIdx.get(Number(i))));
  zip.file(slidePath, xml);

  // 3. real PNG fallbacks for SVG pictures (pptxgenjs writes a placeholder)
  const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels').async('string');
  const target = (rid) => new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`).exec(rels)[1].replace('../', 'ppt/');
  for (const m of xml.matchAll(/<a:blip r:embed="(rId\d+)"[\s\S]*?<asvg:svgBlip[^>]*r:embed="(rId\d+)"/g)) {
    const png = target(m[1]);
    const svg = await zip.file(target(m[2])).async('nodebuffer');
    const buf = await sharp(svg, { density: 96 * 8 }).png().toBuffer();
    zip.file(png, buf);
  }

  // 4. theme colours and name
  const themePath = 'ppt/theme/theme1.xml';
  let theme = await zip.file(themePath).async('string');
  const slots = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const scheme = `<a:clrScheme name="${THEME.name}">` + slots.map((k) => `<a:${k}><a:srgbClr val="${THEME[k]}"/></a:${k}>`).join('') + '</a:clrScheme>';
  theme = theme.replace(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/, scheme).replace(/(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"/g, `$1${THEME.name}"`);
  zip.file(themePath, theme);

  // repack without folder entries (cloud storage can refuse files that have them)
  const clean = new JSZip();
  for (const [name, entry] of Object.entries(zip.files)) {
    if (!entry.dir) clean.file(name, await entry.async('nodebuffer'), { createFolders: false });
  }
  fs.writeFileSync(file, await clean.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

// ---------------------------------------------------------------- main
(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1123, height: 794 } });
  await page.goto('file://' + HTML);
  await page.evaluate(() => document.fonts.ready);
  await page.evaluate(emulatePowerPoint, { HEADING_PX, NO_TRACKING, DRAWINGS, STEP_ICONS });
  await page.evaluate(() => document.fonts.ready);
  const fit = await page.evaluate(checkFit);
  fit.report.forEach((l) => console.log(l));
  if (fit.problems.length) { console.error('Layout problems:\n  ' + fit.problems.join('\n  ')); await browser.close(); process.exit(1); }
  if (process.argv.includes('--preview')) {
    const file = path.join(os.tmpdir(), 'pptx-preview.png');
    await page.screenshot({ path: file });
    console.log(`Preview: ${file}`);
  }
  const items = await page.evaluate(extract);
  await browser.close();

  const texts = items.filter((i) => i.kind === 'text' || i.kind === 'shapeText');
  const count = (m) => texts.filter((t) => t.mode === m).length;
  console.log(`${items.length} objects: ${texts.length} text (${count('wrap')} wrap freely, ${count('forced')} keep fixed line breaks, ${count('none')} single-line)`);
  if (process.argv.includes('--dump')) {
    const file = path.join(os.tmpdir(), 'pptx-scene.json');
    fs.writeFileSync(file, JSON.stringify(items, null, 1));
    console.log(`Layout: ${file}`);
  }

  const { pres, meta, groups } = buildPptx(items);
  await pres.writeFile({ fileName: OUT });
  await postProcess(OUT, meta, groups);
  console.log(`Wrote ${OUT} (${groups.length} grouped drawings)`);
  await plainCopy(OUT, PLAIN);
  console.log(`Wrote ${PLAIN}`);
})().catch((e) => { console.error(e); process.exit(1); });

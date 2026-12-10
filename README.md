# From Waste Cooking Oil to Biodiesel: outreach leaflet

An A4 landscape, three-column, single-sided leaflet for the SHC4037 *Sustainable Industrial Systems* outreach task (museum audience: general public and students).

| File | What it is |
|---|---|
| `Leaflet.pdf` | **Print this.** Vector PDF, exactly one A4 landscape page. |
| `Leaflet.png` | Preview image (2× resolution) for slides or sharing. |
| `Leaflet@3x.png` | High-resolution image (3369 × 2382 px, about 290 dpi at A4). |
| `Presenter-notes.md` | Introduction, walk-through script, Q&A bank, worked mass balance and sources. |
| `leaflet.html` | The editable source (HTML/CSS with inline SVG graphics). |
| `render.js` | Rebuilds the PDF and PNGs from `leaflet.html` and checks the layout. |
| `fonts/` | Bricolage Grotesque (headings), SIL Open Font License. |

## Printing
- Print `Leaflet.pdf` in **colour**, on A4, landscape, at **actual size (100%)**.
- The cream background runs to the page edge. Most office printers leave a thin white border; that's fine, because all text sits at least 5 mm inside the page. If your printer warns about margins, choose **Fit to printable area**.
- Heavier paper (120–160 gsm, silk or matt) makes it feel like a real museum leaflet.
- The QR code links to <https://www.recyclenow.com/> (Recycle Now's recycling locator). It was tested and decodes from the PDF even at 100 dpi. Scan the printed copy once with your phone before the presentation.

## Editing and re-rendering
1. Edit the text in `leaflet.html`. Each column is a clearly commented block.
2. Run `node render.js` (needs Node.js and Playwright with Chromium).
3. The script prints how much free space each column has. If a number goes negative, the text no longer fits: shorten it.

The body font is **Inter** (free, <https://rsms.me/inter/>). Install it before re-rendering, or the browser falls back to Arial and line breaks may move.

## Design in one paragraph
The page is a journey from **pan to pump**. A frying pan pours oil into a pipeline that runs across the top, past three numbered stops: **the problem**, **the science** and **the impact**. It ends in a green fuel droplet. Amber always means oil, waste or "worse"; green always means fuel, recycling or "better". Charts use direct labels, so there are no legends to decode. Every statistic is footnoted to a primary source, and SDG badges link each section to the UN Sustainable Development Goals (3, 6, 7, 12, 13).

# Alcorium New Year Catalogue

A single-page product catalogue that reads its products, prices and texts from an Excel file. There is no build step: these files can go on any static host as they are.

| File | Purpose |
|---|---|
| `Alcorium-Catalogue.xlsx` | The catalogue's content. Its Guide tab explains every column |
| `Photos/` | Product photos, named in the Excel file's `image` column |
| `index.html`, `styles.css`, `app.js` | The site. Brand colours are at the top of `styles.css` |
| `alcorium-logo-red.png`, `alcorium-logo-white.png` | The Alcorium logo, from the Alcorium Guide Book |
| `config.js` | Names the Excel file the site reads |
| `sample-data.js` | Placeholder content, shown only if no data file is set in `config.js` |

## Changing products or prices

1. Open `Alcorium-Catalogue.xlsx`, edit the Products tab, and save it. Do not rename the tabs or the column headings in row 1.
2. Upload the saved file to the host, in place of the old one. A new product also needs its photo in `Photos/`.

Keep new photos small: at most 600 pixels on the longest side and ideally under 150 KB. Photos print at about 3 inches wide, so anything larger only makes the page and the PDF heavier. A photo straight from a supplier can be several MB, which makes the page slow on phones. Free tools such as squoosh.app or tinypng.com shrink a photo without visible change; keep the file name the Excel file uses.

The page reads the file each time it opens, so a refresh shows the change.

## Page layout

Each product page holds 8 products. Within a category, products are grouped by the `brand` column in row order. A brand with 7 or more products gets its own page(s); smaller brands share a page and are never split across two. To start a new page at a particular product, put an `x` in its `new_page` column; put `row` there instead to start a new row on the same page. Both numbers are at the top of `app.js` (`PER_PAGE`, `BIG_BRAND`).

## Viewing it

The site must be opened through a web address (the host, or a local server); opening `index.html` by double-click cannot read the Excel file. For a local check, run this in the folder and open http://localhost:8765:

```
py -m http.server 8765
```

## PDF

"Download catalogue" opens the browser's print dialog with one 16:9 slide per page. Choose "Save as PDF" as the destination. The PDF uses whichever language is showing.

If the Excel file can't be read, the page shows an error message and never falls back to the sample prices.

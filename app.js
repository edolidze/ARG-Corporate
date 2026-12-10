(function () {
  'use strict';

  var PER_PAGE = 8;  // Every product page holds this many: two rows of four. The grid is in styles.css.
  var PER_ROW = 4;
  var BIG_BRAND = 7; // A brand with this many products or more gets its own page(s), not shared with others.
  var REQUIRED_COLUMNS = { Settings: 'key', Categories: 'category', Products: 'name' };

  var UI = {
    ka: {
      download: 'კატალოგის ჩამოტვირთვა',
      preparing: 'მზადდება…',
      loading: 'კატალოგი იტვირთება…',
      failed: 'კატალოგი ვერ ჩაიტვირთა. გთხოვთ, განაახლოთ გვერდი.',
      sample: 'ნიმუში: ნაჩვენებია სატესტო შინაარსი, ჯერ არ არის დაკავშირებული Google Sheet.',
      onRequest: 'ფასი მოთხოვნით', alc: 'ალკ.', toContents: 'სარჩევი',
      phone: 'ტელეფონი', email: 'ელფოსტა', website: 'ვებგვერდი', address: 'მისამართი'
    },
    en: {
      download: 'Download catalogue',
      preparing: 'Preparing…',
      loading: 'Loading the catalogue…',
      failed: 'The catalogue could not be loaded. Please refresh the page.',
      sample: 'Sample: showing test content because no Google Sheet is connected yet.',
      onRequest: 'Price on request', alc: 'alc.', toContents: 'Contents',
      phone: 'Phone', email: 'Email', website: 'Website', address: 'Address'
    }
  };

  var stage = document.getElementById('stage');
  var notice = document.getElementById('notice');
  var downloadBtn = document.getElementById('download');
  var lang = 'ka';
  var data = null;
  var usingSample = false;

  /* ---------- Reading the data ---------- */

  // Reads CSV, including quoted cells that contain commas or line breaks.
  function parseCSV(text) {
    var rows = [], row = [], cell = '', quoted = false;
    for (var i = 0; i < text.length; i++) {
      var c = text[i];
      if (quoted) {
        if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; }
        else if (c === '"') quoted = false;
        else cell += c;
      } else if (c === '"') quoted = true;
      else if (c === ',') { row.push(cell); cell = ''; }
      else if (c === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
      else if (c !== '\r') cell += c;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows;
  }

  function toObjects(rows) {
    var headers = (rows[0] || []).map(function (h) { return h.trim().toLowerCase(); });
    return rows.slice(1).map(function (r) {
      var o = {};
      headers.forEach(function (h, i) { if (h) o[h] = (r[i] || '').trim(); });
      return o;
    });
  }

  function loadTab(sheetId, tab) {
    var url = 'https://docs.google.com/spreadsheets/d/' + encodeURIComponent(sheetId) +
      '/gviz/tq?tqx=out:csv&headers=1&sheet=' + encodeURIComponent(tab);
    return fetch(url).then(function (res) {
      if (!res.ok) throw new Error(tab + ': HTTP ' + res.status);
      return res.text();
    }).then(function (text) {
      var rows = parseCSV(text);
      // Google returns the first tab when a tab name is wrong, so check the columns.
      var hasColumn = (rows[0] || []).some(function (h) { return h.trim().toLowerCase() === REQUIRED_COLUMNS[tab]; });
      if (!hasColumn) throw new Error('Tab "' + tab + '" is missing or has the wrong columns');
      return toObjects(rows);
    });
  }

  // Reads the Excel file next to the site. The time stamp stops browsers showing an old copy after an update.
  function loadWorkbook(file) {
    if (!window.XLSX) return Promise.reject(new Error('The Excel reader (SheetJS) did not load'));
    return fetch(file + '?t=' + Date.now(), { cache: 'no-store' }).then(function (res) {
      if (!res.ok) throw new Error(file + ': HTTP ' + res.status);
      return res.arrayBuffer();
    }).then(function (buf) {
      var wb = XLSX.read(buf, { type: 'array' });
      function tab(name) {
        var ws = wb.Sheets[name];
        if (!ws) throw new Error('The Excel file has no "' + name + '" tab');
        var rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true, blankrows: false })
          .map(function (r) { return r.map(function (v) { return v == null ? '' : String(v); }); });
        var hasColumn = (rows[0] || []).some(function (h) { return h.trim().toLowerCase() === REQUIRED_COLUMNS[name]; });
        if (!hasColumn) throw new Error('Tab "' + name + '" has the wrong columns');
        return toObjects(rows);
      }
      return { settings: tab('Settings'), categories: tab('Categories'), products: tab('Products') };
    });
  }

  function loadData() {
    var config = window.CATALOGUE_CONFIG || {};
    var dataFile = (config.dataFile || '').trim();
    if (dataFile) return loadWorkbook(dataFile);
    var sheetId = (config.sheetId || '').trim();
    if (!sheetId) {
      usingSample = true;
      return Promise.resolve(window.CATALOGUE_SAMPLE);
    }
    return Promise.all(['Settings', 'Categories', 'Products'].map(function (tab) {
      return loadTab(sheetId, tab);
    })).then(function (r) { return { settings: r[0], categories: r[1], products: r[2] }; });
  }

  function normalize(raw) {
    var settings = {};
    raw.settings.forEach(function (s) { if (s.key) settings[s.key] = s; });

    var categories = raw.categories.filter(function (c) { return c.category; });
    var known = {}, byGeorgianName = {};
    categories.forEach(function (c) {
      known[c.category] = true;
      if (c.category_ka) byGeorgianName[c.category_ka] = c.category;
    });

    var products = raw.products.filter(function (p) { return p.name; });
    products.forEach(function (p) {
      p.name = p.name.replace(/\s+/g, ' ');
      // An abv typed as a number shows as a percentage: 0.43 (a cell formatted as %) or 43 becomes "43%".
      var n = Number(String(p.abv || '').replace(',', '.'));
      if (p.abv && !isNaN(n)) p.abv = String(Math.round((n > 0 && n < 1 ? n * 100 : n) * 10) / 10) + '%';
    });
    // A product's category can be written in English or in Georgian.
    products.forEach(function (p) {
      if (!known[p.category] && byGeorgianName[p.category]) p.category = byGeorgianName[p.category];
    });
    // A category missing from the Categories tab still appears at the end, so no product vanishes silently.
    products.forEach(function (p) {
      if (!known[p.category]) {
        console.warn('"' + p.name + '" uses a category not on the Categories tab: "' + p.category + '"');
        known[p.category] = true;
        categories.push({ category: p.category });
      }
    });
    return { settings: settings, categories: categories, products: products };
  }

  /* ---------- Small helpers ---------- */

  function esc(v) {
    return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  // A setting in the current language, or the other language if this one is blank.
  function s(key) {
    var row = data.settings[key];
    if (!row) return '';
    return row[lang] || row[lang === 'ka' ? 'en' : 'ka'] || '';
  }

  function categoryName(cat) {
    return (lang === 'ka' && cat.category_ka) || cat.category || '—';
  }

  // The contents page shows a category's group name when it has one.
  function contentsName(cat) {
    return (lang === 'ka' && cat.group_ka) || cat.group || categoryName(cat);
  }

  // Accepts web links, Google Drive share links and local paths such as images/a.jpg.
  function imageUrl(v) {
    v = String(v || '').trim();
    var drive = v.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:.*&)?id=)([\w-]+)/);
    if (drive) return 'https://lh3.googleusercontent.com/d/' + drive[1];
    if (/^https?:\/\//i.test(v) || /^[\w][\w ./-]*$/.test(v)) return v;
    return '';
  }

  function webUrl(v) {
    v = String(v || '').trim();
    if (!v) return '';
    if (/^https?:\/\//i.test(v)) return v;
    return /^[\w.-]+\.[a-z]{2,}(\/\S*)?$/i.test(v) ? 'https://' + v : '';
  }

  function formatPrice(v) {
    v = String(v || '').trim();
    if (!v) return UI[lang].onRequest;
    var n = Number(v.replace(/[\s,]/g, ''));
    if (isNaN(n)) return v;
    var digits = Math.round(n * 100) % 100 ? 2 : 0; // 199.9 shows as 199.90, 145 stays 145
    var whole = n.toLocaleString('en-US', { minimumFractionDigits: digits, maximumFractionDigits: digits }).replace(/,/g, ' ');
    return (whole + ' ' + s('currency')).trim();
  }

  // Sale price in red, with the regular price crossed out beside it when it is higher.
  function prices(item) {
    var regular = String(item.price || '').trim(), sale = String(item.sale_price || '').trim();
    if (!sale) return '<span class="price">' + esc(formatPrice(regular)) + '</span>';
    var old = regular && Number(regular) > Number(sale)
      ? '<s class="price-old">' + esc(formatPrice(regular)) + '</s>' : '';
    return old + '<span class="price">' + esc(formatPrice(sale)) + '</span>';
  }

  // Splits one category into pages, keeping each brand's products together (rows are grouped by the brand column).
  // A big brand gets its own page(s); smaller brands share a page, and are never split across two pages.
  function paginate(products) {
    var groups = [];
    products.forEach(function (p) {
      var last = groups[groups.length - 1];
      var brand = String(p.brand || '').trim();
      // The new_page column: "row" (or "ხაზი") starts a new row at that product, any other mark a new page.
      var mark = String(p.new_page || '').trim().toLowerCase();
      var rowBreak = mark === 'row' || mark === 'ხაზი';
      var pageBreak = !!mark && !rowBreak;
      if (last && brand && last.brand === brand && !mark) last.items.push(p);
      else groups.push({ brand: brand, items: [p], breakBefore: pageBreak, rowBefore: rowBreak });
    });
    var pages = [], current = [];
    function flush() { if (current.length) pages.push(current); current = []; }
    groups.forEach(function (g) {
      var items = g.items;
      if (g.breakBefore) flush();
      if (items.length >= BIG_BRAND) {
        // Own page(s), split evenly so no page is left with one stray bottle: 9 becomes 5 + 4, not 8 + 1.
        flush();
        var size = Math.ceil(items.length / Math.ceil(items.length / PER_PAGE));
        for (var i = 0; i < items.length; i += size) pages.push(items.slice(i, i + size));
        return;
      }
      // An empty slot fills out the row so the next product starts on a new one.
      var pad = g.rowBefore && current.length % PER_ROW ? PER_ROW - current.length % PER_ROW : 0;
      if (current.length + pad + items.length > PER_PAGE) { flush(); pad = 0; }
      // On a phone the grid is two wide, so only an odd count needs one filler there.
      for (var k = 0; k < pad; k++) current.push({ gap: true, phone: k === 0 && current.length % 2 === 1 });
      current = current.concat(items);
    });
    flush();
    return pages;
  }

  function photo(src, alt, extra) {
    var url = imageUrl(src);
    var initial = (s('brand_name') || 'A').charAt(0);
    return '<div class="photo"><span class="photo-mark" aria-hidden="true">' + esc(initial) + '</span>' +
      (url ? '<img src="' + esc(url) + '" alt="' + esc(alt) + '" loading="lazy">' : '') + (extra || '') + '</div>';
  }

  // The Alcorium logo ships with the site; a logo link in the sheet still takes priority.
  var DEFAULT_LOGO = { light: 'alcorium-logo-red.png', dark: 'alcorium-logo-white.png' };

  function brand(onDark) {
    var logo = imageUrl(s(onDark ? 'logo_on_dark' : 'logo_on_light')) || DEFAULT_LOGO[onDark ? 'dark' : 'light'];
    return '<img class="logo" src="' + esc(logo) + '" alt="' + esc(s('brand_name') || 'Alcorium') + '">';
  }

  // The chichilaki, the Georgian New Year tree. Colours are set in styles.css.
  var TREE = '<path class="tree-trunk" d="M46 108h8v20h-8z"/><path class="tree-fill" d="M50 62 Q63.2 96 94 112 a4.9 5.6 0 0 1 -9.8 0 a4.9 5.6 0 0 1 -9.8 0 a4.9 5.6 0 0 1 -9.8 0 a4.9 5.6 0 0 1 -9.8 0 a4.9 5.6 0 0 1 -9.8 0 a4.9 5.6 0 0 1 -9.8 0 a4.9 5.6 0 0 1 -9.8 0 a4.9 5.6 0 0 1 -9.8 0 a4.9 5.6 0 0 1 -9.8 0 Q36.8 96 50 62Z"/><path class="tree-line" d="M35.6 87 Q30.7 106 15.8 112 M39.7 87 Q36.2 106 25.6 112 M43.8 87 Q41.7 106 35.3 112 M47.9 87 Q47.2 106 45.1 112 M52.1 87 Q52.8 106 54.9 112 M56.2 87 Q58.3 106 64.7 112 M60.3 87 Q63.8 106 74.4 112 M64.4 87 Q69.3 106 84.2 112"/><path class="tree-fill" d="M50 40 Q60.2 71.3 84 86 a4.9 5.6 0 0 1 -9.7 0 a4.9 5.6 0 0 1 -9.7 0 a4.9 5.6 0 0 1 -9.7 0 a4.9 5.6 0 0 1 -9.7 0 a4.9 5.6 0 0 1 -9.7 0 a4.9 5.6 0 0 1 -9.7 0 a4.9 5.6 0 0 1 -9.7 0 Q39.8 71.3 50 40Z"/><path class="tree-line" d="M39.8 63 Q36.3 80.5 25.7 86 M43.9 63 Q41.8 80.5 35.4 86 M48 63 Q47.3 80.5 45.1 86 M52 63 Q52.7 80.5 54.9 86 M56.1 63 Q58.2 80.5 64.6 86 M60.2 63 Q63.7 80.5 74.3 86"/><path class="tree-fill" d="M50 20 Q57.5 48.6 75 62 a5 5.8 0 0 1 -10 0 a5 5.8 0 0 1 -10 0 a5 5.8 0 0 1 -10 0 a5 5.8 0 0 1 -10 0 a5 5.8 0 0 1 -10 0 Q42.5 48.6 50 20Z"/><path class="tree-line" d="M43.7 41 Q41.5 57 35 62 M47.9 41 Q47.2 57 45 62 M52.1 41 Q52.8 57 55 62 M56.3 41 Q58.5 57 65 62"/><path class="tree-fill" d="M50 4 Q54.8 27.1 66 38 a5.3 6.1 0 0 1 -10.7 0 a5.3 6.1 0 0 1 -10.7 0 a5.3 6.1 0 0 1 -10.7 0 Q45.2 27.1 50 4Z"/><path class="tree-line" d="M47.8 21 Q47 33.9 44.7 38 M52.2 21 Q53 33.9 55.3 38"/>';

  function tree(small) {
    return '<svg class="tree' + (small ? ' tree-small' : '') + '" viewBox="0 0 100 130" aria-hidden="true">' + TREE + '</svg>';
  }

  /* ---------- Working out the pages ---------- */

  function buildPages() {
    var pages = [{ type: 'cover' }];
    if (s('intro_text')) pages.push({ type: 'intro' });
    var contents = { type: 'contents', entries: [] };
    pages.push(contents);

    data.categories.forEach(function (cat) {
      var products = data.products.filter(function (p) { return p.category === cat.category; });
      if (!products.length) return;
      // Categories that share a group (e.g. the four whisky types) show as one line on the contents page.
      var group = String(cat.group || '').trim();
      var last = contents.entries[contents.entries.length - 1];
      if (!(group && last && last.group === group)) {
        contents.entries.push({ cat: cat, group: group, page: pages.length + 1 });
      }
      paginate(products).forEach(function (chunk) {
        pages.push({ type: 'products', cat: cat, products: chunk });
      });
    });

    pages.push({ type: 'contact' });
    return pages;
  }

  /* ---------- Drawing the pages ---------- */

  function footer(number, onDark) {
    // Each item stays on one line, so a phone number never breaks in two when the footer wraps on a phone.
    var bits = [s('brand_name'), s('phone'), s('email'), s('website')].filter(Boolean).map(function (t) {
      return '<span class="folio-bit">' + esc(t) + '</span>';
    });
    return '<footer class="folio' + (onDark ? ' on-dark' : '') + '"><span>' +
      bits.join('<i aria-hidden="true">·</i><wbr>') + '</span><span class="folio-no">' + number + '</span></footer>';
  }

  var render = {
    cover: function () {
      var img = imageUrl(s('cover_image'));
      return '<div class="in cover' + (img ? ' has-img' : '') + '">' +
        (img ? photo(s('cover_image'), s('cover_title')) : '') +
        '<div class="cover-text">' +
          '<div class="cover-brand">' + brand(false) + '</div>' +
          '<div class="cover-main">' + tree() +
            '<h1 class="display">' + esc(s('cover_title')) + '</h1>' +
            '<p class="cover-tagline display">' + esc(s('cover_tagline')) + '</p>' +
          '</div>' +
          '<div class="cover-foot">' +
            '<p class="eyebrow">' + [s('cover_eyebrow'), s('cover_year')].filter(Boolean).map(esc).join(' · ') + '</p>' +
            '<p class="cover-sub">' + esc(s('cover_subtitle')) + '</p>' +
          '</div>' +
        '</div></div>';
    },

    intro: function (p, n) {
      return '<div class="in intro"><div class="intro-text">' + tree() +
        '<h2 class="display">' + esc(s('intro_title')) + '</h2>' +
        '<p class="prose">' + esc(s('intro_text')) + '</p>' +
        '</div>' + footer(n) + '</div>';
    },

    contents: function (p, n) {
      return '<div class="in contents">' +
        '<div class="contents-head">' + tree() + '<h2 class="display">' + esc(s('contents_title')) + '</h2></div>' +
        '<ol class="toc">' + p.entries.map(function (e) {
          return '<li><a href="#p' + e.page + '">' +
            '<span class="toc-name display">' + esc(contentsName(e.cat)) + '</span>' +
            '<span class="toc-page">' + e.page + '</span></a></li>';
        }).join('') + '</ol>' + footer(n) + '</div>';
    },

    products: function (p, n) {
      return '<div class="in products">' +
        '<h2 class="category display"><span>' + esc(categoryName(p.cat)) + '</span>' + tree(true) + '</h2>' +
        '<div class="product-grid">' + p.products.map(function (item) {
          if (item.gap) return '<div class="product product-gap' + (item.phone ? ' gap-phone' : '') + '" aria-hidden="true"></div>';
          // A product whose abv is 0 (e.g. "0%") gets a small alcohol-free sticker on its photo.
          var abv = String(item.abv || '').replace('%', '').replace(',', '.').trim();
          var zero = abv !== '' && parseFloat(abv) === 0 ?
            '<span class="zero-badge"><b>0%</b>' + esc(UI[lang].alc) + '</span>' : '';
          return '<article class="product">' + photo(item.image, item.name, zero) +
            '<div class="product-text">' +
              '<h3>' + esc(item.name) + '</h3>' +
              '<div class="product-meta">' +
                '<span class="volume">' + [item.volume, item.abv].filter(Boolean).map(esc).join(' · ') + '</span>' +
                '<span class="prices">' + prices(item) + '</span>' +
              '</div>' +
            '</div></article>';
        }).join('') + '</div>' + footer(n) + '</div>';
    },

    contact: function (p, n) {
      var phone = s('phone'), email = s('email'), site = s('website'), address = s('address');
      var rows = [];
      function row(label, html) { rows.push('<div><dt>' + esc(label) + '</dt><dd>' + html + '</dd></div>'); }
      if (phone) row(UI[lang].phone, '<a href="tel:' + esc(phone.replace(/[^\d+]/g, '')) + '">' + esc(phone) + '</a>');
      if (email) row(UI[lang].email, '<a href="mailto:' + esc(email) + '">' + esc(email) + '</a>');
      if (webUrl(site)) row(UI[lang].website, '<a href="' + esc(webUrl(site)) + '">' + esc(site) + '</a>');
      if (address) row(UI[lang].address, esc(address));
      var notes = [s('price_note'), s('legal_note')].filter(Boolean).map(function (t) {
        return '<p class="small-note">' + esc(t) + '</p>';
      }).join('');
      return '<div class="in contact">' +
        '<div class="contact-lead">' +
          '<div>' + brand(true) + '</div>' +
          '<div>' + tree() + '<h2 class="display">' + esc(s('contact_title')) + '</h2>' +
          '<p class="prose">' + esc(s('contact_text')) + '</p></div>' +
        '</div>' +
        '<div class="contact-info"><dl>' + rows.join('') + '</dl>' + notes + '</div>' +
        footer(n, true) + '</div>';
    }
  };

  var DARK = { contact: true };

  function draw() {
    var pages = buildPages();
    stage.innerHTML = pages.map(function (p, i) {
      var n = i + 1;
      return '<section class="slide' + (DARK[p.type] ? ' dark' : '') + '" id="p' + n + '">' + render[p.type](p, n) + '</section>';
    }).join('');

    document.documentElement.lang = lang;
    document.title = [s('brand_name'), s('cover_title'), s('cover_year')].filter(Boolean).join(' — ');
    document.getElementById('topbar-brand').innerHTML = brand(false);
    setDownloadLabel(UI[lang].download);
    document.querySelectorAll('.lang button').forEach(function (b) {
      b.setAttribute('aria-pressed', b.dataset.lang === lang ? 'true' : 'false');
    });
    notice.hidden = !usingSample;
    notice.textContent = usingSample ? UI[lang].sample : '';
    revealOnScroll();
    drawContentsLink(pages);
  }

  // A floating "back to contents" button, shown once the reader has scrolled past the contents page.
  var contentsLink;
  function drawContentsLink(pages) {
    var at = -1;
    pages.forEach(function (p, i) { if (at < 0 && p.type === 'contents') at = i; });
    if (at < 0) return;
    if (!contentsLink) {
      contentsLink = document.createElement('a');
      contentsLink.className = 'to-contents';
      document.body.appendChild(contentsLink);
      window.addEventListener('scroll', updateContentsLink, { passive: true });
    }
    contentsLink.href = '#p' + (at + 1);
    contentsLink.innerHTML = '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M8 13V3M3.5 7.5 8 3l4.5 4.5"/></svg>' +
      '<span>' + esc(UI[lang].toContents) + '</span>';
    updateContentsLink();
  }
  function updateContentsLink() {
    var target = contentsLink && document.querySelector(contentsLink.getAttribute('href'));
    if (target) contentsLink.classList.toggle('shown', target.getBoundingClientRect().bottom < 0);
  }

  // Slides ease in once as they arrive. Print and reduced-motion ignore this in the CSS.
  function revealOnScroll() {
    var slides = stage.querySelectorAll('.slide');
    if (!('IntersectionObserver' in window)) {
      slides.forEach(function (el) { el.classList.add('seen'); });
      return;
    }
    var io = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        if (e.isIntersecting) { e.target.classList.add('seen'); io.unobserve(e.target); }
      });
    }, { threshold: 0.05 });
    slides.forEach(function (el) { io.observe(el); });
  }

  /* ---------- Controls ---------- */

  // Phones show the short "PDF" label, as the full one doesn't fit beside the language switch.
  function setDownloadLabel(text) {
    downloadBtn.setAttribute('aria-label', text);
    downloadBtn.innerHTML = '<span class="download-long">' + esc(text) + '</span><span class="download-short">PDF</span>';
  }

  function currentSlide() {
    var slides = stage.querySelectorAll('.slide');
    for (var i = 0; i < slides.length; i++) {
      if (slides[i].getBoundingClientRect().bottom > 80) return i;
    }
    return 0;
  }

  function setLang(next) {
    var at = currentSlide();
    lang = next;
    var url = new URL(window.location.href);
    url.searchParams.set('lang', lang);
    try { history.replaceState(null, '', url); } catch (e) { /* not available on file:// in some browsers */ }
    draw();
    var slide = stage.querySelectorAll('.slide')[at];
    if (at > 0 && slide) slide.scrollIntoView();
  }

  document.querySelectorAll('.lang button').forEach(function (b) {
    b.addEventListener('click', function () { if (data) setLang(b.dataset.lang); });
  });

  // The PDF is the browser's "Save as PDF" of the print layout, so it always matches the sheet.
  downloadBtn.addEventListener('click', function () {
    if (!data) return;
    downloadBtn.disabled = true;
    setDownloadLabel(UI[lang].preparing);
    var images = Array.prototype.slice.call(stage.querySelectorAll('img'));
    images.forEach(function (img) { img.loading = 'eager'; });
    Promise.all(images.map(function (img) {
      return img.decode ? img.decode().catch(function () {}) : null;
    })).then(function () {
      downloadBtn.disabled = false;
      setDownloadLabel(UI[lang].download);
      window.print();
    });
  });

  // A photo that fails to load falls back to the placeholder instead of a broken icon.
  document.addEventListener('error', function (e) {
    if (e.target.tagName === 'IMG' && e.target.closest('.photo')) e.target.remove();
  }, true);

  /* ---------- Start ---------- */

  var requested = new URLSearchParams(window.location.search).get('lang');
  if (UI[requested]) lang = requested;
  stage.innerHTML = '<p class="status">' + UI[lang].loading + '</p>';
  setDownloadLabel(UI[lang].download);

  loadData().then(function (raw) {
    data = normalize(raw);
    if (!UI[requested] && UI[s('default_language')]) lang = s('default_language');
    draw();
    if (window.location.hash) {
      var target = document.querySelector(window.location.hash);
      if (target) target.scrollIntoView();
    }
  }).catch(function (err) {
    console.error(err);
    stage.innerHTML = '<p class="status">' + UI[lang].failed + '</p>';
  });
})();

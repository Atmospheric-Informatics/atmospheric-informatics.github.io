/* Lab gallery: shared by index.html (latest photos) and gallery.html (all photos).
 * Data: data/generated/gallery.csv, generated from data/gallery.xlsx by scripts/build-offline.py
 * (only rows whose photo file exists are included). The page shows 640px thumbnails from
 * assets/gallery/thumbs/; the full image (max 1280px) is loaded only when a photo is opened.
 * Requires PapaParse. */
(function () {
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const thumbOf = p => p.replace(/^(.*\/)?([^/]+)$/, (m, dir, file) => `${dir || ''}thumbs/${file}`);

  function formatDate(d, lang) {
    const m = /^(\d{4})-(\d{1,2})/.exec(d || '');
    if (!m) return d || '';
    return lang === 'ja' ? `${m[1]}年${+m[2]}月`
      : new Date(+m[1], +m[2] - 1).toLocaleDateString('en-US', { year: 'numeric', month: 'short' });
  }

  // Newest first; photos without a date keep their table order at the end.
  function parse(text, lang) {
    if (!text) return [];
    const rows = Papa.parse(text.trim(), { header: true, skipEmptyLines: true }).data;
    return rows
      .map((r, i) => ({
        i,
        photo: (r.photo || '').trim(),
        date: (r.date || '').trim(),
        caption: ((lang === 'ja' ? r.caption_ja : (r.caption_en || r.caption)) || '').trim(),
        on: (r.active || 'TRUE').toUpperCase() !== 'FALSE',
      }))
      .filter(r => r.photo && r.on)
      .sort((a, b) => (a.date && b.date ? b.date.localeCompare(a.date) : a.date ? -1 : b.date ? 1 : 0) || a.i - b.i)
      .map(r => ({ ...r, thumb: thumbOf(r.photo), when: formatDate(r.date, lang) }));
  }

  // One grid of thumbnails; `offset` is the index of the first item in the viewer's list.
  function gridHtml(items, offset = 0) {
    return items.map((it, k) => `<figure class="gallery-item">
      <button class="gallery-thumb" type="button" data-index="${offset + k}" aria-label="${esc(it.caption || 'Photo')}">
        <img src="${esc(it.thumb)}" alt="${esc(it.caption)}" loading="lazy" decoding="async" onerror="this.onerror=null;this.src='${esc(it.photo)}'">
      </button>
      ${it.caption || it.when ? `<figcaption class="gallery-caption">${it.when ? `<span class="gallery-date">${esc(it.when)}</span>` : ''}<span>${esc(it.caption)}</span></figcaption>` : ''}
    </figure>`).join('');
  }

  // ── Viewer (one <dialog>, created on first use) ──
  let list = [], idx = 0, dlg = null;
  const ICON = {
    close: '<path d="M6 6l12 12M18 6 6 18"/>', prev: '<path d="M15 6l-6 6 6 6"/>', next: '<path d="M9 6l6 6-6 6"/>',
  };
  const btn = (cls, label, icon) => `<button class="lb-btn ${cls}" type="button" aria-label="${label}"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">${icon}</svg></button>`;

  function ensureDialog() {
    if (dlg) return dlg;
    dlg = document.createElement('dialog');
    dlg.className = 'lightbox';
    dlg.innerHTML = `<img alt=""><div class="lightbox-caption"></div>${btn('lb-close', 'Close', ICON.close)}${btn('lb-prev', 'Previous', ICON.prev)}${btn('lb-next', 'Next', ICON.next)}`;
    document.body.appendChild(dlg);
    dlg.querySelector('.lb-close').onclick = () => dlg.close();
    dlg.querySelector('.lb-prev').onclick = () => show(idx - 1);
    dlg.querySelector('.lb-next').onclick = () => show(idx + 1);
    dlg.addEventListener('click', e => { if (e.target === dlg) dlg.close(); });   // click on the dark backdrop
    document.addEventListener('keydown', e => {
      if (!dlg.open) return;
      if (e.key === 'ArrowLeft') show(idx - 1);
      if (e.key === 'ArrowRight') show(idx + 1);
    });
    return dlg;
  }

  function show(i) {
    idx = (i + list.length) % list.length;
    const it = list[idx], d = ensureDialog();
    const img = d.querySelector('img');
    img.src = it.photo;
    img.alt = it.caption;
    d.querySelector('.lightbox-caption').innerHTML = `${it.when ? `<span class="gallery-date">${esc(it.when)}</span>` : ''}${esc(it.caption)}`;
    d.querySelectorAll('.lb-prev,.lb-next').forEach(b => b.hidden = list.length < 2);
    // Preload the neighbours so arrow navigation feels instant.
    [idx - 1, idx + 1].forEach(j => { const n = list[(j + list.length) % list.length]; if (n) new Image().src = n.photo; });
  }

  // Clicking any thumbnail inside `root` opens the viewer on `items`.
  function bind(root, items) {
    root.onclick = e => {
      const b = e.target.closest('.gallery-thumb');
      if (!b) return;
      list = items;
      show(+b.dataset.index);
      ensureDialog().showModal();
    };
  }

  window.LabGallery = { parse, gridHtml, bind, formatDate };
})();

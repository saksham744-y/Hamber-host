(() => {
const $ = s => document.querySelector(s);
function toast(msg) { const t = $('#toast'); t.textContent = msg; t.classList.add('show'); setTimeout(() => t.classList.remove('show'), 2200); }

document.querySelectorAll('[data-copy]').forEach(b => b.onclick = () =>
  navigator.clipboard.writeText(b.dataset.copy).then(() => toast('Link copied'), () => toast(b.dataset.copy)));

const search = $('.search');
if (search) search.oninput = () => document.querySelectorAll('.site').forEach(c =>
  c.hidden = !c.dataset.name.includes(search.value.trim().toLowerCase()));

const show = $('[data-show]');
if (show) show.onchange = () => $('[name=password]').type = show.checked ? 'text' : 'password';

document.querySelectorAll('[data-confirm]').forEach(f => f.onsubmit = () => confirm(f.dataset.confirm));

// live "is this name available?" check
const box = $('[data-check]'), avail = $('#avail');
if (box && avail) {
  const input = box.querySelector('input'); let timer, latest = 0;
  const run = async () => {
    const id = ++latest, name = input.value;
    if (!name) { avail.textContent = ''; return; }
    const r = await (await fetch('/api/check?name=' + encodeURIComponent(name))).json();
    if (id !== latest) return;
    avail.className = 'avail ' + (r.available ? 'yes' : 'no');
    avail.textContent = (r.available ? '\u2713 ' : '\u2717 ') + r.message;
    r.suggestions.forEach(s => {
      const b = document.createElement('button'); b.type = 'button'; b.className = 'ghost'; b.textContent = s;
      b.onclick = () => { input.value = s; input.dispatchEvent(new Event('input')); };
      avail.append(' ', b);
    });
  };
  input.addEventListener('input', () => {
    input.value = input.value.toLowerCase();
    const preview = $('#preview');
    if (preview) preview.textContent = (input.value || 'abc') + preview.textContent.slice(preview.textContent.indexOf('.'));
    latest++; clearTimeout(timer); timer = setTimeout(run, 300);
  });
  if (input.value) run();
}

// upload: zips, many files and folders, with a removable list and progress
const drop = $('#drop'), files = $('#files');
if (drop) {
  let queue = [];
  const list = $('#list'), folder = $('#folder');
  const render = () => {
    list.textContent = '';
    queue.forEach((q, i) => {
      if (i >= 8) return;
      const li = document.createElement('li'), x = document.createElement('button');
      li.textContent = q.path + ' (' + Math.ceil(q.file.size / 1024) + ' KB) ';
      x.type = 'button'; x.className = 'link'; x.textContent = 'remove';
      x.setAttribute('aria-label', 'Remove ' + q.path);
      x.onclick = () => { queue.splice(i, 1); render(); };
      li.append(x); list.append(li);
    });
    if (queue.length > 8) { const li = document.createElement('li'); li.textContent = '+ ' + (queue.length - 8) + ' more'; list.append(li); }
    $('#picked').textContent = queue.length ? queue.length + ' file(s) ready' : 'Nothing chosen yet.';
  };
  const add = items => {
    items.forEach(([file, path]) => { queue = queue.filter(q => q.path !== path); queue.push({ file, path }); });
    render();
  };
  [files, folder].forEach(input => input.onchange = () => {
    add([...input.files].map(f => [f, f.webkitRelativePath || f.name])); input.value = '';
  });

  // walk dropped folders
  const walk = async (entry, out) => {
    if (entry.isFile) out.push([await new Promise((ok, no) => entry.file(ok, no)), entry.fullPath.slice(1)]);
    else {
      const reader = entry.createReader(); let batch;
      do {
        batch = await new Promise((ok, no) => reader.readEntries(ok, no));
        for (const e of batch) await walk(e, out);
      } while (batch.length);
    }
  };
  ['dragenter', 'dragover'].forEach(e => drop.addEventListener(e, ev => { ev.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(e => drop.addEventListener(e, () => drop.classList.remove('over')));
  drop.addEventListener('drop', async ev => {
    ev.preventDefault();
    const entries = [...ev.dataTransfer.items].map(i => i.webkitGetAsEntry()).filter(Boolean), out = [];
    for (const e of entries) await walk(e, out);
    add(out);
  });

  const form = $('[data-progress]'), bar = form.querySelector('progress'), btn = form.querySelector('.steps button:not([type])');
  form.onsubmit = ev => {
    if (ev.submitter && ev.submitter.name === 'template') return;  // normal submit
    ev.preventDefault();
    if (!queue.length) return toast('Choose a file first');
    const data = new FormData();
    data.append('csrf', form.elements.csrf.value);
    data.append('name', form.elements.name.value);
    data.append('kind', form.elements.kind.value);
    queue.forEach(q => data.append('files', q.file, q.path));
    const x = new XMLHttpRequest();
    x.open('POST', location.pathname);
    bar.hidden = false; btn.disabled = true;
    x.upload.onprogress = e => { if (e.lengthComputable) bar.value = e.loaded / e.total * 100; };
    x.onload = () => { document.open(); document.write(x.responseText); document.close(); };
    x.onerror = () => { btn.disabled = false; bar.hidden = true; toast('Upload failed. Try again.'); };
    x.send(data);
  };
}

// editor: line numbers, unsaved warning, Ctrl+S, Tab
const ta = $('.code textarea');
if (ta) {
  const nums = $('#nums'); let dirty = false;
  const count = () => nums.textContent = ta.value.split('\n').map((_, i) => i + 1).join('\n');
  count();
  ta.oninput = () => { dirty = true; $('#state').textContent = 'Unsaved changes'; count(); };
  ta.onscroll = () => nums.scrollTop = ta.scrollTop;
  let escaped = false;  // press Esc, then Tab, to leave the editor
  ta.onkeydown = e => {
    if (e.key === 'Escape') { escaped = true; return; }
    if (e.key === 'Tab' && !escaped && !e.shiftKey) { e.preventDefault(); ta.setRangeText('  ', ta.selectionStart, ta.selectionEnd, 'end'); ta.oninput(); }
    escaped = false;
  };
  ta.form.onsubmit = () => { dirty = false; };
  addEventListener('keydown', e => { if ((e.ctrlKey || e.metaKey) && e.key === 's') { e.preventDefault(); ta.form.requestSubmit(); } });
  addEventListener('beforeunload', e => { if (dirty) e.preventDefault(); });
}
})();

(() => {
const q = s => document.querySelector(s);
const calm = matchMedia('(prefers-reduced-motion: reduce)').matches;

// QR codes
document.querySelectorAll('[data-qr]').forEach(b => b.onclick = () => { q('#qrbox img').src = b.dataset.qr; q('#qrbox').showModal(); });

// Ctrl+K quick menu
const pal = q('#palette');
if (pal) {
  const input = pal.querySelector('input'), links = [...pal.querySelectorAll('a')];
  const filter = () => links.forEach(a => a.hidden = !a.textContent.toLowerCase().includes(input.value.toLowerCase()));
  const open = () => { if (pal.open) return; input.value = ''; filter(); pal.showModal(); input.focus(); };
  input.oninput = filter;
  input.onkeydown = e => { if (e.key === 'Enter') { const a = links.find(a => !a.hidden); if (a) a.click(); } };
  links.forEach(a => a.addEventListener('click', () => pal.close()));
  q('[data-palette]').onclick = open;
  addEventListener('keydown', e => { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') { e.preventDefault(); open(); } });
}

// live preview beside the editor
const live = q('#live'), ta = q('.code textarea');
if (live && ta) {
  let t;
  const draw = () => live.srcdoc = '<base href="' + live.dataset.base.replace(/"/g, '') + '">' + ta.value;
  ta.addEventListener('input', () => { clearTimeout(t); t = setTimeout(draw, 300); });
  draw();
}

// count-up numbers
document.querySelectorAll('[data-count]').forEach(el => {
  const end = +el.textContent; if (calm || !end) return;
  let start;
  const step = now => { start ??= now; const p = Math.min((now - start) / 800, 1); el.textContent = Math.round(end * p); if (p < 1) requestAnimationFrame(step); };
  requestAnimationFrame(step);
});

})();

document.querySelector('[data-theme-toggle]').onclick = () => {
  const root = document.documentElement, next = root.dataset.theme === 'light' ? 'dark' : 'light';
  root.dataset.theme = next;
  try { localStorage.theme = next; } catch (e) {}
};

(() => {
const calm = matchMedia('(prefers-reduced-motion: reduce)').matches;
// spotlight follows the pointer over cards
addEventListener('pointermove', e => {
  const card = e.target.closest?.('.card'); if (!card) return;
  const r = card.getBoundingClientRect();
  card.style.setProperty('--x', (e.clientX - r.left) + 'px');
  card.style.setProperty('--y', (e.clientY - r.top) + 'px');
}, { passive: true });
if (calm) return;
// sections slide in while scrolling
const items = document.querySelectorAll('.reveal, .features .card');
if ('IntersectionObserver' in window) {
  items.forEach(el => el.classList.add('reveal'));
  document.documentElement.classList.add('js');
  const seen = new IntersectionObserver(list => list.forEach(i => { if (i.isIntersecting) { i.target.classList.add('seen'); seen.unobserve(i.target); } }), { threshold: .1 });
  items.forEach(el => seen.observe(el));
}
// terminal types itself
const term = document.getElementById('term');
if (term) {
  const text = term.textContent; let i = 0;
  term.textContent = '';
  const type = () => { term.textContent = text.slice(0, ++i); if (i < text.length) setTimeout(type, text[i - 1] === '\n' ? 350 : 28); };
  setTimeout(type, 500);
}
})();

(() => {
const line = document.getElementById('progressline'), top = document.getElementById('totop');
const onScroll = () => {
  const room = document.documentElement.scrollHeight - innerHeight;
  line.style.transform = 'scaleX(' + (room > 0 ? scrollY / room : 0) + ')';
  top.classList.toggle('show', scrollY > 500);
};
addEventListener('scroll', onScroll, { passive: true });
top.onclick = () => scrollTo({ top: 0, behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth' });
const meter = document.getElementById('strength');
if (meter) {
  const field = document.querySelector('[name=password]');
  field.addEventListener('input', () => {
    const v = field.value;
    meter.value = (v.length >= 8) + (v.length >= 12) + /[0-9]/.test(v) + /[^A-Za-z0-9]/.test(v);
  });
}
})();

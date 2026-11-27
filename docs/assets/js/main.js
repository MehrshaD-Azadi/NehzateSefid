(() => {
  const menuBtn = document.querySelector('.menu-btn');
  const nav = document.querySelector('.nav');
  if (menuBtn && nav) {
    menuBtn.addEventListener('click', () => nav.classList.toggle('open'));
    document.addEventListener('click', (e) => {
      if (!nav.contains(e.target) && !menuBtn.contains(e.target)) nav.classList.remove('open');
    });
  }

  // Search
  const input = document.getElementById('site-search');
  const results = document.getElementById('search-results');
  const data = window.SEARCH_INDEX || [];
  function esc(s){ return (s||'').replace(/[&<>"']/g, m=>({"&":"&amp;","<":"&lt;",">":"&gt;","\"":"&quot;","'":"&#39;"}[m])); }
  function norm(s){ return (s||'').toString().toLowerCase().replace(/\u200c/g,' ').replace(/\s+/g,' ').trim(); }
  function runSearch(q){
    if (!results) return;
    const nq = norm(q);
    if (!nq) { results.classList.remove('open'); results.innerHTML=''; return; }
    const terms = nq.split(' ').filter(Boolean);
    const scored = [];
    for (const item of data) {
      const hay = norm(item.hay || '');
      let ok = true, score = 0;
      for (const t of terms) {
        const idx = hay.indexOf(t);
        if (idx === -1) { ok = false; break; }
        score += (idx < 40 ? 3 : 1);
      }
      if (ok) { item._score = score; scored.push(item); }
      if (scored.length > 120) break;
    }
    scored.sort((a,b)=>b._score-a._score);
    const top = scored.slice(0, 12);
    if (!top.length) {
      results.innerHTML = '<div class="sr-empty">نتیجه‌ای برای این جستجو پیدا نشد.</div>';
      results.classList.add('open'); return;
    }
    results.innerHTML = top.map(it => `
      <a class="sr-item" href="${esc(it.url)}">
        <span class="sr-type">${esc(it.typeLabel)}</span>
        <div class="sr-body">
          <div class="sr-title">${esc(it.title)}</div>
          <div class="sr-meta">${esc(it.meta)}</div>
        </div>
      </a>`).join('');
    results.classList.add('open');
  }
  if (input) {
    input.addEventListener('input', e => runSearch(e.target.value));
    document.addEventListener('click', e => { if (results && !results.contains(e.target) && e.target !== input) results.classList.remove('open'); });
  }

  // Lightbox
  const lb = document.getElementById('lightbox');
  if (lb) {
    const lbImg = lb.querySelector('img');
    const lbCap = lb.querySelector('.lb-cap');
    const items = Array.from(document.querySelectorAll('[data-lightbox]'));
    let idx = -1;
    function open(i){ idx=i; const el=items[idx]; lbImg.src=el.getAttribute('href')||el.dataset.src; lbImg.alt=el.dataset.cap||''; lbCap.textContent=el.dataset.cap||''; lb.classList.add('open'); document.body.style.overflow='hidden'; }
    function close(){ lb.classList.remove('open'); document.body.style.overflow=''; lbImg.src=''; }
    function move(d){ if (idx<0) return; idx = (idx + d + items.length) % items.length; open(idx); }
    items.forEach((el,i)=> el.addEventListener('click', e=>{ e.preventDefault(); open(i); }));
    lb.querySelector('.lb-close').addEventListener('click', close);
    lb.querySelector('.lb-prev').addEventListener('click', ()=>move(1)); // RTL: prev on right
    lb.querySelector('.lb-next').addEventListener('click', ()=>move(-1));
    lb.addEventListener('click', e=>{ if(e.target===lb) close(); });
    document.addEventListener('keydown', e=>{
      if(!lb.classList.contains('open')) return;
      if(e.key==='Escape') close();
      if(e.key==='ArrowRight') move(1);
      if(e.key==='ArrowLeft') move(-1);
    });
  }
})();

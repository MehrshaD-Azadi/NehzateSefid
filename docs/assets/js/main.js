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

  // Scroll reveal
  const revealEls = document.querySelectorAll('.reveal, .reveal-left, .reveal-right');
  if ('IntersectionObserver' in window && revealEls.length) {
    const io = new IntersectionObserver((entries) => {
      entries.forEach(en => { if (en.isIntersecting) { en.target.classList.add('revealed'); io.unobserve(en.target); } });
    }, { threshold: 0.12 });
    revealEls.forEach(el => io.observe(el));
  } else {
    revealEls.forEach(el => el.classList.add('revealed'));
  }

  // Lightbox with zoom
  const lb = document.getElementById('lightbox');
  if (lb) {
    const lbImg = lb.querySelector('img');
    const lbCap = lb.querySelector('.lb-cap');
    const items = Array.from(document.querySelectorAll('[data-lightbox]'));
    let idx = -1, scale = 1, tx = 0, ty = 0, dragging = false, sx=0, sy=0, stx=0, sty=0;
    function apply(){ lbImg.style.transform = `translate(${tx}px, ${ty}px) scale(${scale})`; }
    function resetZoom(){ scale=1; tx=0; ty=0; apply(); }
    function open(i){ idx=i; const el=items[idx]; lbImg.src=el.getAttribute('href')||el.dataset.src; lbImg.alt=el.dataset.cap||''; lbCap.textContent=el.dataset.cap||''; resetZoom(); lb.classList.add('open'); document.body.style.overflow='hidden'; }
    function close(){ lb.classList.remove('open'); document.body.style.overflow=''; lbImg.src=''; }
    function move(d){ if (idx<0) return; idx = (idx + d + items.length) % items.length; open(idx); }
    function zoom(delta, cx, cy){
      const prev = scale;
      scale = Math.min(6, Math.max(1, scale * (delta > 0 ? 1.2 : 0.833)));
      if (scale === 1) { tx=0; ty=0; } else if (cx != null && cy != null) {
        const rect = lbImg.getBoundingClientRect();
        const ox = cx - (rect.left + rect.width/2);
        const oy = cy - (rect.top + rect.height/2);
        tx -= ox * (scale/prev - 1);
        ty -= oy * (scale/prev - 1);
      }
      apply();
    }
    items.forEach((el,i)=> el.addEventListener('click', e=>{ e.preventDefault(); open(i); }));
    lb.querySelector('.lb-close').addEventListener('click', close);
    lb.querySelector('.lb-prev').addEventListener('click', ()=>move(1));
    lb.querySelector('.lb-next').addEventListener('click', ()=>move(-1));
    lb.addEventListener('click', e=>{ if(e.target===lb) close(); });
    document.addEventListener('keydown', e=>{
      if(!lb.classList.contains('open')) return;
      if(e.key==='Escape') close();
      if(e.key==='ArrowRight') move(1);
      if(e.key==='ArrowLeft') move(-1);
      if(e.key==='+' || e.key==='=') zoom(1);
      if(e.key==='-') zoom(-1);
      if(e.key==='0') resetZoom();
    });
    // wheel zoom
    lb.addEventListener('wheel', e=>{ if(!lb.classList.contains('open')) return; e.preventDefault(); zoom(e.deltaY < 0 ? 1 : -1, e.clientX, e.clientY); }, {passive:false});
    // drag/pan
    lbImg.addEventListener('pointerdown', e=>{ if(scale<=1) return; dragging=true; lbImg.classList.add('dragging'); sx=e.clientX; sy=e.clientY; stx=tx; sty=ty; lbImg.setPointerCapture(e.pointerId); });
    lbImg.addEventListener('pointermove', e=>{ if(!dragging) return; tx = stx + (e.clientX-sx); ty = sty + (e.clientY-sy); apply(); });
    lbImg.addEventListener('pointerup', ()=>{ dragging=false; lbImg.classList.remove('dragging'); });
    lbImg.addEventListener('pointercancel', ()=>{ dragging=false; lbImg.classList.remove('dragging'); });
    // dblclick toggle
    lbImg.addEventListener('dblclick', e=>{ if(scale>1) resetZoom(); else zoom(1, e.clientX, e.clientY); });
    // touch pinch
    let lastDist = null;
    lb.addEventListener('touchmove', e=>{
      if(!lb.classList.contains('open')) return;
      if(e.touches.length===2){
        e.preventDefault();
        const dx=e.touches[0].clientX-e.touches[1].clientX;
        const dy=e.touches[0].clientY-e.touches[1].clientY;
        const dist=Math.sqrt(dx*dx+dy*dy);
        if(lastDist) zoom(dist>lastDist?1:-1, (e.touches[0].clientX+e.touches[1].clientX)/2, (e.touches[0].clientY+e.touches[1].clientY)/2);
        lastDist=dist;
      }
    }, {passive:false});
    lb.addEventListener('touchend', ()=>{ if(event.touches.length<2) lastDist=null; });
    // controls
    const controls = document.createElement('div');
    controls.className='lb-controls';
    controls.innerHTML = '<button type="button" data-z="in">+</button><button type="button" data-z="out">−</button><button type="button" data-z="reset">↺</button>';
    lb.appendChild(controls);
    controls.addEventListener('click', e=>{ const b=e.target.closest('button'); if(!b) return; const z=b.dataset.z; if(z==='in') zoom(1); if(z==='out') zoom(-1); if(z==='reset') resetZoom(); });
  }
})();

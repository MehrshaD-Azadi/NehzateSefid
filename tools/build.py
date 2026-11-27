import json, os, re, shutil, hashlib, html, sys
from pathlib import Path
from datetime import datetime
from concurrent.futures import ProcessPoolExecutor, as_completed

try:
    from PIL import Image, ImageOps
    Image.MAX_IMAGE_PIXELS = None
except Exception as e:
    print("PIL missing", e); sys.exit(1)
try:
    import docx
except Exception:
    docx = None

ROOT = Path(r"F:\فایل اسناد 8جلدکتاب و فایل های صوتی نهضت سفید و صلح جهانی")
MANIFEST = Path(r"C:\Users\mehrs\OneDrive\Documents\Default Project\book-manifest\manifest.json")
PROJ = Path(r"C:\Users\mehrs\OneDrive\Documents\Default Project\NehzateSefid")
DOCS = PROJ / "docs"
MEDIA = DOCS / "assets" / "media"
DOCH = DOCS / "assets" / "docs"
DOWNLOAD = DOCS / "assets" / "download"
for p in [MEDIA, DOCH, DOWNLOAD]:
    p.mkdir(parents=True, exist_ok=True)

VOL_META = {
    "01": {"slug":"01-jeld-aval","title":"جلد اول","subtitle":"پیشگفتار و فصل‌های نخست زندگی","desc":"زادگاه، خانواده، کودکی، تحصیل، کویت، بازگشت به ایران، سربازی و فعالیت‌های کاری تا پیش از دعوت مجدد به کویت."},
    "02": {"slug":"02-jeld-dovom","title":"جلد دوم","subtitle":"کویت، واقعه آذر ۱۳۷۰ و شرکت الخلیج","desc":"دعوت و مراجعت به کویت، واقعه آذر ۱۳۷۰، و تاسیس شرکت الخلیج والایران و فعالیت‌های اقتصادی."},
    "03": {"slug":"03-jeld-sevom","title":"جلد سوم","subtitle":"مهاجرت به امارات و تاسیس شرکت‌ها","desc":"مهاجرت از کویت به امارات، تاسیس شرکت‌های الولید، ارووم و الولید للسفر و سیاحة و فعالیت‌های اقتصادی مرتبط."},
    "04": {"slug":"04-jeld-chaharom","title":"جلد چهارم","subtitle":"پرونده‌های مرتبط در امارات","desc":"فصل مهاجرت به امارات به همراه پرونده‌های کریم شکوری حاجیلاری، ضیعلی مشکینی ساطح علیا و محمد صدراللهی."},
    "05": {"slug":"05-jeld-panjom","title":"جلد پنجم","subtitle":"پرونده‌های شخصی و حقوقی","desc":"فصل مهاجرت به امارات به همراه پرونده‌های عادل التمیمی-وصالیان، غلامرضا نوریان و محمود مصمامی شریعت."},
    "06": {"slug":"06-jeld-sheshom","title":"جلد ششم","subtitle":"نهضت سفید ایران","desc":"موضوع کل نهضت سفید ایران شامل نامه‌ها، فیلم‌ها، مصاحبه‌ها، اخبار و اسناد مربوطه."},
    "07": {"slug":"07-jeld-haftom","title":"جلد هفتم","subtitle":"زندان، آزادی و هتل نجوم امارات","desc":"فصل نهم با موضوع زندان، آزادی، هتل نجوم امارات، نامه‌ها، دیدارها و اسناد مربوط به مبارزان یمن."},
    "08": {"slug":"08-jeld-hashtom","title":"جلد هشتم","subtitle":"ترکیه، بازگشت و گفتارهای معنوی","desc":"مهاجرت از امارات به ترکیه و مراجعت به ایران، اسناد تاریخی و شخصی، و گفتارهای وقایع معنوی."},
}

def slugify_hash(text, ext):
    h = hashlib.sha1(text.encode('utf-8', 'ignore')).hexdigest()[:12]
    return h + ext

def safe_name(name):
    # keep original for display, create safe ascii-ish filename for storage
    base, ext = os.path.splitext(name)
    h = hashlib.sha1(name.encode('utf-8','ignore')).hexdigest()[:10]
    ext = ext.lower()
    return h + ext

def url_of(p: Path):
    rel = p.relative_to(DOCS).as_posix()
    return './' + rel

def fmt_size(n):
    if n is None: return ''
    n = float(n)
    for u in ['بایت','کیلوبایت','مگابایت','گیگابایت']:
        if n < 1024 or u == 'گیگابایت':
            if u == 'بایت': return f"{int(n)} {u}"
            return f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.1f} گیگابایت"

def read_manifest():
    m = json.loads(MANIFEST.read_text(encoding='utf-8-sig'))
    files = m['files']
    return files

def build_docx_html(src_path, out_path, title):
    if docx is None:
        out_path.write_text(f"<html lang='fa' dir='rtl'><meta charset='utf-8'><body><p>برای نمایش این فایل، python-docx نصب نیست.</p></body></html>", encoding='utf-8')
        return
    try:
        d = docx.Document(str(src_path))
    except Exception as e:
        out_path.write_text(f"<html lang='fa' dir='rtl'><meta charset='utf-8'><body><p>خطا در خواندن فایل: {html.escape(str(e))}</p></body></html>", encoding='utf-8')
        return
    parts = ["<!doctype html><html lang='fa' dir='rtl'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'>",
             "<link href='https://fonts.googleapis.com/css2?family=Vazirmatn:wght@400;500;700&display=swap' rel='stylesheet'>",
             f"<title>{html.escape(title)}</title>",
             "<style>body{margin:0;background:#0b0b0d;color:#f3efe6;font-family:Vazirmatn,Tahoma,sans-serif;line-height:1.9}main{max-width:920px;margin:0 auto;padding:48px 24px 80px}h1{font-size:1.7rem;margin:0 0 8px} .meta{color:#b8b1a3;margin-bottom:32px;font-size:.9rem} p{margin:0 0 1em;color:#ddd6c8} table{width:100%;border-collapse:collapse;margin:1em 0} td,th{border:1px solid #2a2a33;padding:10px 12px} th{background:rgba(200,169,106,.08)} .back{display:inline-block;margin-bottom:24px;color:#ddc48f;text-decoration:none}</style></head><body><main>",
             f"<a class='back' href='javascript:history.back()'>← بازگشت</a><h1>{html.escape(title)}</h1><div class='meta'>نمایش متنی سند</div>"]
    for para in d.paragraphs:
        t = para.text.strip()
        if not t: 
            parts.append("<div style='height:.6em'></div>")
            continue
        style = (para.style.name or '').lower()
        if 'heading 1' in style: parts.append(f"<h2>{html.escape(t)}</h2>")
        elif 'heading' in style: parts.append(f"<h3>{html.escape(t)}</h3>")
        else: parts.append(f"<p>{html.escape(t)}</p>")
    # tables
    for tbl in d.tables:
        parts.append("<table>")
        for ri, row in enumerate(tbl.rows):
            parts.append("<tr>")
            tag = 'th' if ri==0 else 'td'
            for cell in row.cells:
                parts.append(f"<{tag}>{html.escape(cell.text.strip())}</{tag}>")
            parts.append("</tr>")
        parts.append("</table>")
    parts.append("</main></body></html>")
    out_path.write_text('\n'.join(parts), encoding='utf-8')



def _convert_image(args):
    src_str, out_str, max_w, quality, method = args
    try:
        from PIL import Image, ImageOps
        Image.MAX_IMAGE_PIXELS = None
        src = Path(src_str); outp = Path(out_str)
        if outp.exists():
            return ('skip', out_str, outp.stat().st_size, '')
        open_src = ('\\\\?\\' + src_str) if (len(src_str) > 240 and not src_str.startswith('\\\\?\\')) else src_str
        with Image.open(open_src) as im:
            im = ImageOps.exif_transpose(im)
            im = im.convert('RGB')
            if im.width > max_w:
                nh = int(im.height * max_w / im.width)
                im = im.resize((max_w, nh), Image.LANCZOS)
            outp.parent.mkdir(parents=True, exist_ok=True)
            im.save(outp, 'WEBP', quality=quality, method=method)
        return ('ok', out_str, outp.stat().st_size, '')
    except Exception as e:
        return ('err', out_str, 0, str(e))

def process_files(files):
    out = []
    stats = {"img":0,"doc":0,"other":0,"skip_audio":0,"skip_video":0,"skip":0,"img_bytes":0}
    img_jobs = []
    for i, f in enumerate(files):
        status = f.get('status')
        if status == 'hold':
            continue
        ext = (f.get('ext') or '').lower()
        name = os.path.basename(f.get('src',''))
        if name.lower() == 'thumbs.db':
            stats['skip'] += 1; continue
        rec = dict(f)
        rec['published'] = False
        rec['asset'] = None
        rec['kind'] = 'other'
        if ext == '.mp3':
            stats['skip_audio'] += 1; rec['kind']='audio'; out.append(rec); continue
        if ext == '.dat':
            stats['skip_video'] += 1; rec['kind']='video'; out.append(rec); continue
        src = ROOT / f['dest']
        vol = f.get('volume','00') or '00'
        dest_rel = f.get('dest','')
        h = hashlib.sha1(dest_rel.encode('utf-8','ignore')).hexdigest()[:16]
        if ext in ['.jpg','.jpeg','.png','.bmp','.gif','.webp']:
            rec['kind'] = 'image'
            out_name = f"v{vol}-{h}.webp"
            out_path = MEDIA / out_name
            rec['asset'] = url_of(out_path)
            out.append(rec)
            img_jobs.append((len(out)-1, (str(src), str(out_path), 1200, 65, 1), ext, str(src), str(out_path)))
        elif ext == '.docx':
            rec['kind'] = 'doc'
            out_name = f"v{vol}-{h}.html"
            out_path = DOCH / out_name
            if not out_path.exists():
                build_docx_html(src, out_path, os.path.basename(f.get('src','')))
            rec['asset'] = url_of(out_path)
            dl_name = f"v{vol}-{h}.docx"
            dl_path = DOWNLOAD / dl_name
            if not dl_path.exists():
                try: shutil.copy2(src, dl_path)
                except Exception as e: print('DOC COPY ERR', e)
            rec['download'] = url_of(dl_path) if dl_path.exists() else None
            rec['published'] = True
            stats['doc'] += 1
            out.append(rec)
        else:
            rec['kind'] = 'other'
            dl_name = f"v{vol}-{h}{ext}"
            dl_path = DOWNLOAD / dl_name
            if not dl_path.exists():
                try:
                    dl_path.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(src, dl_path)
                except Exception as e:
                    print('OTHER ERR', e)
            if dl_path.exists():
                rec['asset'] = url_of(dl_path)
                rec['download'] = rec['asset']
                rec['published'] = True
                stats['other'] += 1
            out.append(rec)

    print(f'images to process: {len(img_jobs)}', flush=True)
    workers = min(4, os.cpu_count() or 2)
    done = 0
    with ProcessPoolExecutor(max_workers=workers) as ex:
        futs = {ex.submit(_convert_image, job[1]): job for job in img_jobs}
        for fut in as_completed(futs):
            job = futs[fut]
            idx_out, _, ext2, src_s, out_s = job
            try:
                status, out_str, size, err = fut.result()
            except Exception as e:
                status, out_str, size, err = 'err', job[1][1], 0, str(e)
            rec = out[idx_out]
            if status in ('ok','skip'):
                rec['published'] = True
                stats['img'] += 1
                stats['img_bytes'] += size
            else:
                try:
                    fallback = Path(out_s).with_suffix(ext2)
                    ssrc = '\\\\?\\' + src_s if (len(src_s) > 240 and not src_s.startswith('\\\\?\\')) else src_s
                    ddst = '\\\\?\\' + str(fallback) if (len(str(fallback)) > 240 and not str(fallback).startswith('\\\\?\\')) else str(fallback)
                    shutil.copy2(ssrc, ddst)
                    rec['asset'] = url_of(fallback)
                    rec['published'] = True
                    stats['img'] += 1
                    stats['img_bytes'] += fallback.stat().st_size
                except Exception as e2:
                    try:
                        print('IMG FAIL', str(src_s)[:120], str(err)[:80], str(e2)[:80])
                    except Exception:
                        pass
            done += 1
            if done % 200 == 0:
                print(f'images done {done}/{len(img_jobs)}', flush=True)
    print('STATS', stats, flush=True)
    return out, stats

def esc(s): return html.escape(str(s or ''), quote=True)

def page_shell(title, desc, rel, body, nav_active='', search_index_path=None):
    # rel: '' for root, '../' for volumes/
    css = rel + 'assets/css/style.css'
    js = rel + 'assets/js/main.js'
    idx = rel + 'assets/js/search-index.js'
    home = rel + 'index.html'
    nav = f'''
    <header class="topbar">
      <div class="container topbar-inner">
        <a class="brand" href="{home}">
          <span class="brand-mark"><img src="{rel}assets/img/branding/10.jpg" alt="لوگوی نهضت سفید"></span>
          <span class="brand-text">
            <span class="brand-title">نهضت سفید</span>
            <span class="brand-sub">عشق به پروردگار عالم — سعید محمدی دورکی</span>
          </span>
        </a>
        <button class="menu-btn" aria-label="منو">☰</button>
        <nav class="nav">
          <a href="{home}" class="{'active' if nav_active=='home' else ''}">صفحه اصلی</a>
          <a href="{home}#volumes" class="{'active' if nav_active=='volumes' else ''}">جلدها</a>
          <a href="{rel}statements.html" class="{'active' if nav_active=='statements' else ''}">بیانیه‌ها</a>
          <a href="{rel}gallery.html" class="{'active' if nav_active=='gallery' else ''}">گالری تصاویر</a>
          <a href="{rel}social.html" class="{'active' if nav_active=='social' else ''}">شبکه‌های ارتباطی</a>
          <a href="{home}#about">درباره مجموعه</a>
        </nav>
      </div>
    </header>'''
    footer = f'''
    <footer class="footer">
      <div class="container footer-inner">
        <div>
          <div class="footer-brand">نهضت سفید</div>
          <p>مجموعه «عشق به پروردگار عالم — یقین و ایمان به آفریدگار — از صفر تا صد و از صد تا صفر»</p>
          <p style="margin-top:6px">اثر: سعید محمدی دورکی</p>
        </div>
        <div class="footer-links">
          <a href="{home}">صفحه اصلی</a>
          <a href="{home}#volumes">جلدها</a>

        </div>
      </div>
    </footer>'''
    return f'''<!doctype html>
<html lang="fa" dir="rtl">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>{esc(title)}</title>
  <meta name="description" content="{esc(desc)}">
  <meta property="og:title" content="{esc(title)}">
  <meta property="og:description" content="{esc(desc)}">
  <meta property="og:type" content="website">
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Vazirmatn:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <link rel="stylesheet" href="{css}">
</head>
<body>
  <div class="ambient"></div>
  {nav}
  {body}
  {footer}
  <div class="lightbox" id="lightbox" role="dialog" aria-modal="true">
    <button class="lb-close" aria-label="بستن">×</button>
    <button class="lb-prev" aria-label="قبلی">‹</button>
    <button class="lb-next" aria-label="بعدی">›</button>
    <div class="lb-body"><img src="" alt=""><div class="lb-cap"></div></div>
  </div>
  <script src="{idx}"></script>
  <script src="{js}"></script>
</body>
</html>'''


def group_volumes(files):
    vols = {}
    for f in files:
        v = f.get('volume') or '00'
        if v == '00' or v not in VOL_META: continue
        vols.setdefault(v, []).append(f)
    return vols

def chapter_key(f):
    return f.get('chapter') or 'سایر'

def section_key(f):
    s = f.get('section') or ''
    return s

def build_search_index(vols):
    idx = []
    for v, items in sorted(vols.items()):
        meta = VOL_META[v]
        for f in items:
            name = os.path.basename(f.get('src',''))
            kind = f.get('kind','other')
            typeLabel = {'image':'تصویر','doc':'سند','audio':'صوت','video':'ویدئو','other':'فایل'}.get(kind,'فایل')
            url = './volumes/' + meta['slug'] + '.html'
            # anchor to chapter
            ch = f.get('chapter','')
            sec = f.get('section','')
            anchor = hashlib.sha1((ch+'|'+sec).encode('utf-8','ignore')).hexdigest()[:10]
            url = url + '#' + anchor
            hay = ' '.join([name, meta['title'], ch, sec, v])
            idx.append({
                'title': name,
                'meta': f"{meta['title']} — {ch}" + (f" / {sec}" if sec else ''),
                'url': url,
                'typeLabel': typeLabel,
                'hay': hay,
            })
    # also add volume/chapter entries
    for v, meta in VOL_META.items():
        idx.append({'title': meta['title'] + ' — ' + meta['subtitle'], 'meta': meta['desc'], 'url': './volumes/'+meta['slug']+'.html', 'typeLabel':'جلد', 'hay': meta['title']+' '+meta['subtitle']+' '+meta['desc']+' جلد '+v})
    return idx

def render_file_card(f, rel):
    kind = f.get('kind','other')
    name = os.path.basename(f.get('src',''))
    size = fmt_size((f.get('sizeMB') or 0) * 1024 * 1024)
    ext = (f.get('ext') or '').lower().lstrip('.')
    icon_cls = {'image':'img','doc':'doc','audio':'audio','video':'video'}.get(kind,'')
    icon_txt = {'image':'IMG','doc':'DOC','audio':'MP3','video':'VID'}.get(kind, ext.upper()[:4] or 'FILE')
    asset = f.get('asset')
    dl = f.get('download')
    published = f.get('published')
    link = None
    badge = ''
    if kind == 'image' and asset:
        link = asset.replace('./', rel)
    elif kind == 'doc' and asset:
        link = asset.replace('./', rel)
    elif dl:
        link = dl.replace('./', rel)
    if kind == 'audio':
        badge = '<span class="file-badge muted-warn">در مخزن منتشر نشده</span>'
    if kind == 'video':
        badge = '<span class="file-badge muted-warn">در مخزن منتشر نشده</span>'
    title_html = esc(name)
    if link:
        attrs = f'href="{esc(link)}"'
        if kind == 'doc': attrs += ' target="_blank" rel="noopener"'
        if kind == 'image': attrs += f' data-lightbox="1" data-cap="{esc(name)}" data-src="{esc(link)}"'
        if kind not in ('image','doc'): attrs += ' download'
        name_html = f'<a {attrs}>{title_html}</a>'
    else:
        name_html = title_html
    dl_html = ''
    if kind == 'doc' and dl:
        dl_html = f'<a class="file-badge" href="{esc(dl.replace("./",rel))}" download>دانلود DOCX</a>'
    return f'''<div class="file-card">
  <div class="file-icon {icon_cls}">{esc(icon_txt)}</div>
  <div class="file-body">
    <div class="file-name">{name_html}</div>
    <div class="file-meta"><span>{esc(ext.upper())}</span><span>{esc(size)}</span>{badge}{dl_html}</div>
  </div>
</div>'''

def render_gallery(items, rel):
    imgs = [f for f in items if f.get('kind')=='image' and f.get('asset')]
    if not imgs: return ''
    parts = ['<div class="gallery">']
    for f in imgs:
        name = os.path.basename(f.get('src',''))
        src = esc(f['asset'].replace('./', rel))
        cap = esc(name)
        parts.append(f'<a class="gallery-item" href="{src}" data-lightbox="1" data-cap="{cap}"><img loading="lazy" src="{src}" alt="{cap}"><span class="gallery-cap">{cap}</span></a>')
    parts.append('</div>')
    return '\n'.join(parts)



TOC = {
 "01": [
   ("00-پیشگفتار", []),
   ("01-فصل اول - زادگاه، اقوام، خانواده، تولد", []),
   ("02-فصل دوم - دوران کودکی، تحصیل، رفتن به کویت، اخراج از کویت", []),
   ("03-فصل سوم - برگشت به ایران، دوران سربازی", []),
   ("04-فصل چهارم - فعالیت‌های کاری بعد از سربازی تا قبل از دعوت جهت عزیمت مجدد به کویت", []),
 ],
 "02": [
   ("05-فصل پنجم - دعوت و مراجعت به کویت", []),
   ("06-فصل ششم - واقعه آذر سال ۱۳۷۰، جناب علی حسن ابراهیم، جناب شیخ احمد الفهد", []),
   ("07-فصل ششم (موضوع مرتبط) - تاسیس شرکت الخلیج والایران و فعالیت‌های اقتصادی", []),
 ],
 "03": [
   ("08-فصل هشتم - مهاجرت از کویت به امارات", []),
   ("09-تاسیس شرکت الولید الدولی للتجارة العامة والمقاولات", []),
   ("10-تاسیس شرکت ارووم", []),
   ("11-تاسیس شرکت الولید للسفر والسیاحة والشحن", []),
 ],
 "04": [
   ("08-فصل هشتم - مهاجرت از کویت به امارات", []),
   ("12-کریم شکوری حاجیلاری - شرکت ATS", []),
   ("13-ضیعلی مشکینی ساطح علیا", []),
   ("14-محمد صدراللهی - شرکت نیومیدل ایست", []),
 ],
 "05": [
   ("08-فصل هشتم - مهاجرت از کویت به امارات", []),
   ("15-عادل التمیمی - وصالیان", []),
   ("16-غلامرضا نوریان", []),
   ("17-محمود مصمامی شریعت", []),
 ],
 "06": [
   ("18-فصل هشتم - موضوع کل، نهضت سفید ایران", ["نامه‌ها","فیلم‌ها","مصاحبه‌ها"]),
 ],
 "07": [
   ("19-فصل نهم - زندان، آزادی، هتل نجوم امارات", ["نامه‌ها","دیدارها"]),
 ],
 "08": [
   ("20-فصل دهم - مهاجرت از امارات به ترکیه، مراجعت به ایران", ["اسناد و آثار تاریخی","اسناد و مدارک شخصی"]),
   ("21-فصل یازدهم - گفتارهای وقایع معنوی دوران اقامت در ترکیه", []),
 ],
}

def anchor_id(ch, sec=''):
    return hashlib.sha1((ch+'|'+sec).encode('utf-8','ignore')).hexdigest()[:10]

def render_volume(v, items):
    meta = VOL_META[v]
    rel = '../'
    # group by chapter and section
    by_ch = {}
    for f in items:
        ch = f.get('chapter') or 'سایر'
        sec = f.get('section') or ''
        by_ch.setdefault(ch, {}).setdefault(sec, []).append(f)

    # stats
    total = len(items)
    imgs = sum(1 for f in items if f.get('kind')=='image')
    docs = sum(1 for f in items if f.get('kind')=='doc')
    audio = sum(1 for f in items if f.get('kind')=='audio')
    video = sum(1 for f in items if f.get('kind')=='video')
    other = sum(1 for f in items if f.get('kind')=='other')
    mb = sum((f.get('sizeMB') or 0) for f in items)

    # sidebar toc
    toc_html = ['<aside class="sidebar"><div class="side-box"><div class="side-title">فهرست این جلد</div><ul class="toc">']
    for ch, subs in TOC.get(v, []):
        aid = anchor_id(ch,'')
        toc_html.append(f'<li><a href="#{aid}">{esc(ch)}</a></li>')
        # subsections from actual data + defined subs
        seen = set()
        actual_secs = [s for s in sorted(by_ch.get(ch, {}).keys()) if s]
        merged = []
        for s in subs:
            # match by prefix or containment
            for a in actual_secs:
                if a == s or a.startswith(s) or s in a:
                    if a not in seen: merged.append(a); seen.add(a)
        for a in actual_secs:
            if a not in seen: merged.append(a); seen.add(a)
        for s in merged:
            sid = anchor_id(ch,s)
            label = s.split('\\')[-1]
            toc_html.append(f'<li class="toc-sub"><a href="#{sid}">{esc(label)}</a></li>')
    toc_html.append('</ul></div></aside>')

    # main content
    main = ['<div class="main-content">']
    main.append(f'''<div class="notice" style="margin-bottom:28px"><strong>یادداشت انتشار:</strong> فایل‌های صوتی و ویدئویی در این مخزن گیت‌هاب منتشر نشده‌اند؛ ساختار بخش‌ها برای آن‌ها آماده نگه داشته شده است. تصاویر برای انتشار وب بهینه شده‌اند.</div>''')

    for ch, subs in TOC.get(v, []):
        aid = anchor_id(ch,'')
        ch_items = by_ch.get(ch, {})
        ch_count = sum(len(x) for x in ch_items.values())
        main.append(f'<section class="chapter reveal" id="{aid}">')
        main.append(f'<div class="chapter-header"><h2>{esc(ch)}</h2><p>{ch_count} فایل در این بخش</p></div>')
        if not ch_items:
            main.append('<div class="empty">برای این بخش در حال حاضر فایلی در مخزن منتشر نشده است.</div>')
        else:
            # render root section first, then named sections
            ordered_secs = []
            if '' in ch_items: ordered_secs.append('')
            # gather all actual secs
            actual_secs = [s for s in sorted(ch_items.keys()) if s]
            # put defined subs in order
            seen = set()
            for s in subs:
                for a in actual_secs:
                    if (a == s or a.startswith(s) or s in a) and a not in seen:
                        ordered_secs.append(a); seen.add(a)
            for a in actual_secs:
                if a not in seen: ordered_secs.append(a); seen.add(a)

            for sec in ordered_secs:
                sitems = ch_items.get(sec, [])
                if not sitems: continue
                sid = anchor_id(ch,sec)
                sec_label = sec.split('\\')[-1] if sec else 'فایل‌های این بخش'
                main.append(f'<div class="subsection reveal" id="{sid}">')
                main.append(f'<h3>{esc(sec_label)}</h3>')
                # if images exist, show gallery then docs/other
                img_items = [x for x in sitems if x.get('kind')=='image' and x.get('asset')]
                non_img = [x for x in sitems if not (x.get('kind')=='image' and x.get('asset'))]
                if img_items:
                    main.append(render_gallery(img_items, rel))
                if non_img:
                    main.append('<div class="file-grid" style="margin-top:14px">')
                    for f in non_img:
                        main.append(render_file_card(f, rel))
                    main.append('</div>')
                if not img_items and not non_img:
                    main.append('<div class="empty">فایلی برای نمایش وجود ندارد.</div>')
                main.append('</div>')
        main.append('</section>')
    main.append('</div>')

    body = f'''
  <section class="page-hero">
    <div class="container">
      <div class="breadcrumb"><a href="../index.html">صفحه اصلی</a><span class="sep">/</span><a href="../index.html#volumes">جلدها</a><span class="sep">/</span><span>{esc(meta["title"])}</span></div>
      <div class="kicker">{esc(meta["title"])}</div>
      <h1>{esc(meta["subtitle"])}</h1>
      <p class="lead">{esc(meta["desc"])}</p>
      <div class="pill-row">
        <span class="pill">تعداد فایل‌ها: <strong>{total}</strong></span>
        <span class="pill">تصاویر: <strong>{imgs}</strong></span>
        <span class="pill">اسناد متنی: <strong>{docs}</strong></span>
        <span class="pill">صوت (منتشرنشده): <strong>{audio}</strong></span>
        <span class="pill">ویدئو (منتشرنشده): <strong>{video}</strong></span>
        <span class="pill">حجم: <strong>{mb:.1f} MB</strong></span>
      </div>
    </div>
  </section>
  <div class="container content-layout">
    {''.join(toc_html)}
    {''.join(main)}
  </div>'''
    return page_shell(f'{meta["title"]} — {meta["subtitle"]} | نهضت سفید', meta['desc'], rel, body, nav_active='volumes')



def render_index(vols):
    rel = './'
    # aggregate stats
    all_items = [f for v in vols.values() for f in v]
    total_files = len(all_items)
    total_imgs = sum(1 for f in all_items if f.get('kind')=='image')
    total_docs = sum(1 for f in all_items if f.get('kind')=='doc')
    total_vols = len(VOL_META)
    chapters = sum(len(TOC.get(v,[])) for v in VOL_META)

    cards = []
    pano_cards = []
    pano_imgs = [
        './assets/img/branding/Gemini_Generated_Image_ejbjaiejbjaiejbj.jpg',
        './assets/img/branding/Gemini_Generated_Image_u4ks1du4ks1du4ks.jpg',
        './assets/img/branding/Gemini_Generated_Image_w3k51mw3k51mw3k5.jpg',
        './assets/img/branding/Gemini_Generated_Image_y4m1bsy4m1bsy4m1.jpg',
        './assets/img/branding/5785053019522143382.jpg',
        './assets/img/branding/20.jpg',
        './assets/img/branding/5785053019522143410.jpg',
        './assets/img/branding/10.jpg',
    ]
    for i, (v, meta) in enumerate(VOL_META.items()):
        items = vols.get(v, [])
        count = len(items)
        imgs = sum(1 for f in items if f.get('kind')=='image')
        docs = sum(1 for f in items if f.get('kind')=='doc')
        href = './volumes/' + meta['slug'] + '.html'
        pimg = pano_imgs[i % len(pano_imgs)]
        pano_cards.append(f'''
        <a class="pano-card" href="{href}">
          <img src="{pimg}" alt="{esc(meta['title'])}" loading="lazy">
          <div class="pano-overlay"></div>
          <div class="pano-body">
            <div class="pano-num">جلد {esc(v)}</div>
            <div class="pano-title">{esc(meta['subtitle'])}</div>
            <p class="pano-desc">{esc(meta['desc'])}</p>
            <span class="btn btn-primary">ورود به جلد</span>
          </div>
        </a>''')
        cards.append(f'''
        <a class="vol-card reveal" href="{href}">
          <div class="vol-num">جلد {esc(v)}</div>
          <h3>{esc(meta['subtitle'])}</h3>
          <p>{esc(meta['desc'])}</p>
          <div class="vol-meta">
            <span>{count} فایل</span>
            <span>{imgs} تصویر</span>
            <span>{docs} سند</span>
          </div>
          <span class="vol-arrow">مشاهده جلد <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M5 12h14M12 5l7 7-7 7"/></svg></span>
        </a>''')

    body = f'''
  <section class="hero">
    <div class="container hero-grid">
      <div class="reveal-right">
        <div class="kicker">مجموعه کتاب هشت‌جلدی</div>
        <h1>عشق به پروردگار عالم<br><span class="gold">یقین و ایمان به آفریدگار</span></h1>
        <p class="lead">از صفر تا صد و از صد تا صفر — روایت مستند زندگی، ایمان، مهاجرت، فعالیت‌های اقتصادی، نهضت سفید و گفتارهای معنوی سعید محمدی دورکی در هشت جلد.</p>
        <div class="hero-actions">
          <a class="btn btn-primary" href="#volumes">مرور جلدها</a>
          <a class="btn btn-ghost" href="#search">جستجو در مجموعه</a>
        </div>
        <div class="stats">
          <div class="stat reveal"><span class="stat-value">{total_vols}</span><span class="stat-label">جلد کتاب</span></div>
          <div class="stat reveal"><span class="stat-value">{chapters}</span><span class="stat-label">فصل و موضوع</span></div>
          <div class="stat reveal"><span class="stat-value">{total_imgs}</span><span class="stat-label">تصویر منتشرشده</span></div>
          <div class="stat reveal"><span class="stat-value">{total_docs}</span><span class="stat-label">سند متنی</span></div>
        </div>
      </div>
      <div class="hero-visual reveal-left">
        <div class="hero-frame">
          <div class="hero-frame-inner" style="align-items:center;text-align:center;">
            <img class="hero-emblem" src="./assets/img/branding/5785053019522143382.jpg" alt="پرچم نهضت سفید">
            <div>
              <div class="frame-eyebrow">NEHZAT SEFID — DIGITAL ARCHIVE</div>
              <h2 class="frame-title">نهضت سفید<span>آرشیو دیجیتال مجموعه هشت‌جلدی</span></h2>
            </div>
          </div>
        </div>
      </div>
    </div>
  </section>

  <section class="section" id="search" style="padding-top:24px">
    <div class="container search-wrap">
      <div class="section-kicker">جستجو</div>
      <h2 style="font-size:clamp(1.4rem,2.4vw,2rem);margin:0 0 10px">جستجوی سریع در مجموعه</h2>
      <p style="color:var(--muted);margin:0 0 22px;max-width:60ch">نام فصل، موضوع، پرونده، سند یا تصویر را جستجو کنید.</p>
      <div class="search-box">
        <span class="search-icon">⌕</span>
        <input id="site-search" type="search" placeholder="جستجو در جلدها، فصل‌ها، اسناد و تصاویر..." autocomplete="off">
      </div>
      <div class="search-results" id="search-results"></div>
    </div>
  </section>

  <section class="section reveal" style="padding-top:24px;padding-bottom:24px">
    <div class="container">
      <span class="section-kicker">مجموعه هشت‌جلدی</span>
      <h2 style="margin-bottom:10px">سفر از صفر تا صد و از صد تا صفر</h2>
      <p style="max-width:65ch">هشت جلد روایت مستند، از زادگاه و خانواده تا مهاجرت، نهضت سفید، اسناد تاریخی و گفتارهای معنوی.</p>
    </div>
  </section>

  <section class="section" id="volumes">
    <div class="container">
      <div class="section-head reveal">
        <div>
          <span class="section-kicker">مرور جلدها</span>
          <h2>هشت جلد کتاب</h2>
          <p>برای مشاهده هر جلد، کارت مربوطه را انتخاب کنید. هر جلد دارای فهرست فصل‌ها، اسناد خواندنی، گالری تصاویر و ساختار کامل موضوعات است.</p>
        </div>
      </div>
    </div>
    <div class="panorama reveal">
      <div class="panorama-track">
        {''.join(pano_cards)}
      </div>
    </div>
    <div class="container" style="margin-top:28px">
      <div class="volumes-grid">
        {''.join(cards)}
      </div>
    </div>
  </section>

  <section class="section" id="about" style="padding-top:0">
    <div class="container">
      <div class="section-head reveal">
        <div>
          <span class="section-kicker">درباره مجموعه</span>
          <h2>آرشیو دیجیتال نهضت سفید</h2>
          <p>این وب‌سایت برای انتشار ساختارمند، خوانا و دسترس‌پذیر مجموعه هشت‌جلدی «عشق به پروردگار عالم» طراحی شده است.</p>
        </div>
      </div>
      <div class="gallery reveal" style="grid-template-columns:repeat(auto-fit,minmax(220px,1fr));margin-bottom:28px;">
        <a class="gallery-item" href="./assets/img/branding/Gemini_Generated_Image_ejbjaiejbjaiejbj.jpg" data-lightbox="1" data-cap="تصویر مجموعه"><img loading="lazy" src="./assets/img/branding/Gemini_Generated_Image_ejbjaiejbjaiejbj.jpg" alt="تصویر مجموعه"><span class="gallery-cap">تصویر مجموعه</span></a>
        <a class="gallery-item" href="./assets/img/branding/Gemini_Generated_Image_u4ks1du4ks1du4ks.jpg" data-lightbox="1" data-cap="تصویر مجموعه"><img loading="lazy" src="./assets/img/branding/Gemini_Generated_Image_u4ks1du4ks1du4ks.jpg" alt="تصویر مجموعه"><span class="gallery-cap">تصویر مجموعه</span></a>
        <a class="gallery-item" href="./assets/img/branding/Gemini_Generated_Image_w3k51mw3k51mw3k5.jpg" data-lightbox="1" data-cap="تصویر مجموعه"><img loading="lazy" src="./assets/img/branding/Gemini_Generated_Image_w3k51mw3k51mw3k5.jpg" alt="تصویر مجموعه"><span class="gallery-cap">تصویر مجموعه</span></a>
        <a class="gallery-item" href="./assets/img/branding/5785053019522143410.jpg" data-lightbox="1" data-cap="تصویر مجموعه"><img loading="lazy" src="./assets/img/branding/5785053019522143410.jpg" alt="تصویر مجموعه"><span class="gallery-cap">تصویر مجموعه</span></a>
      </div>
      <div class="notice reveal">
        <strong>درباره این آرشیو:</strong> در این نسخه، محتوای نوشتاری و تصویری منتشر شده و فایل‌های صوتی در مخزن بارگذاری نشده‌اند؛ با این حال جایگاه بخش‌های صوتی و ویدئویی در ساختار جلدها حفظ شده است. تصاویر برای مشاهده بهتر وب بهینه شده‌اند و قابلیت بزرگ‌نمایی برای همه تصاویر فعال است.
      </div>
    </div>
  </section>
'''
    return page_shell('نهضت سفید | مجموعه هشت‌جلدی عشق به پروردگار عالم', 'آرشیو دیجیتال مجموعه هشت‌جلدی عشق به پروردگار عالم — سعید محمدی دورکی. مرور جلدها، فصل‌ها، اسناد و تصاویر.', rel, body, nav_active='home')

def main():
    files = read_manifest()
    print(f'manifest: {len(files)} files')
    processed, stats = process_files(files)
    vols = group_volumes(processed)
    for v in sorted(vols.keys()):
        print(f'  vol {v}: {len(vols[v])}')

    # search index
    idx = build_search_index(vols)
    (DOCS / 'assets' / 'js' / 'search-index.js').write_text('window.SEARCH_INDEX = ' + json.dumps(idx, ensure_ascii=False) + ';', encoding='utf-8')
    print('search index:', len(idx))

    # pages
    (DOCS / 'index.html').write_text(render_index(vols), encoding='utf-8')
    vol_dir = DOCS / 'volumes'
    vol_dir.mkdir(parents=True, exist_ok=True)
    for v in VOL_META:
        items = vols.get(v, [])
        html_out = render_volume(v, items)
        (vol_dir / (VOL_META[v]['slug'] + '.html')).write_text(html_out, encoding='utf-8')
        print('wrote', v)

    # .nojekyll
    (DOCS / '.nojekyll').write_text('', encoding='utf-8')
    # CNAME? No, using github pages default. User said "domain NehzateSefid" - repo name gives /NehzateSefid. No custom domain.
    print('done')

if __name__ == '__main__':
    main()

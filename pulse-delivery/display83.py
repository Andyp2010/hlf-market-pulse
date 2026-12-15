"""Display changes for regular, current Pulse pages. Omit embedded and archived material."""
from xml.etree import ElementTree
from pathlib import Path

CONTACT_CSS = r'''/* Pulse pages only. Article embeds have their own layout. */
header>.hlf-enquiry {display:flex;align-items:center;gap:16px;margin-left:auto;font:inherit}
.hlf-enquiry .hlf-invite {font-size:.91rem;font-weight:500;color:#375970}
.hlf-enquiry a.hlf-contact {display:inline-flex;align-items:center;justify-content:center;gap:9px;padding:10px 17px;background:#10657b;color:white;line-height:1.35;min-height:44px;border-radius:11px;text-decoration:none;font-weight:660;font-size:.93rem;box-shadow:0 2px 4px #10355312}
.hlf-enquiry a.hlf-contact:hover {background:#0c4c62;color:#fff}
.hlf-enquiry a.hlf-contact:focus-visible,.hlf-enquiry .hlf-dismiss:focus-visible,.catalogue-chart>summary:focus-visible {outline:3px solid #e39837;outline-offset:3px}
.hlf-enquiry svg {width:19px;height:19px;display:block;flex:none}
.hlf-enquiry .hlf-dismiss {display:none}
@media(max-width:1000px){.hlf-enquiry .hlf-invite {display:none}}
@media(max-width:759px){
 header>.hlf-enquiry {display:none}
 html.hlf-call-visible {scroll-padding-bottom:calc(84px + env(safe-area-inset-bottom,0px))}
 .hlf-call-visible body::after {content:"";display:block;height:calc(84px + env(safe-area-inset-bottom,0px))}
 .hlf-call-visible header>.hlf-enquiry {display:flex;position:fixed;left:max(12px,env(safe-area-inset-left));right:max(12px,env(safe-area-inset-right));bottom:calc(12px + env(safe-area-inset-bottom,0px));width:auto;max-width:440px;margin-inline:auto;padding:4px 5px;gap:2px;border-radius:15px;z-index:120;box-shadow:0 4px 21px #05274239,0 0 0 1px #fff9;background:linear-gradient(103deg,#103651,#116278)}
 .hlf-enquiry a.hlf-contact {flex:1;box-shadow:none;background:none;padding:9px 4px;gap:8px;justify-content:center;min-width:0}
 .hlf-enquiry a.hlf-contact:hover {background:#ffffff16}
 .hlf-enquiry a.hlf-contact:focus-visible,.hlf-enquiry .hlf-dismiss:focus-visible {outline-color:#ffcf80;outline-offset:-2px}
 .hlf-enquiry .hlf-dismiss {position:relative;display:flex;justify-content:center;align-items:center;width:44px;height:44px;padding:0;min-width:44px;border:0;border-radius:10px;box-shadow:none;background:transparent;color:white;cursor:pointer;margin:0}
 .hlf-enquiry .hlf-dismiss:hover {background:#ffffff20}
 .hlf-enquiry .hlf-dismiss::before {content:"";position:absolute;left:0;top:10px;bottom:10px;width:1px;background:#ffffff50}
 html.hlf-call-visible:has(:is(input:not([type=button]),select,textarea,[contenteditable=true]):focus) header>.hlf-enquiry,html.hlf-call-visible:has(dialog[open]) header>.hlf-enquiry {display:none}
}
@media(max-width:759px) and (max-height:395px){.hlf-call-visible header>.hlf-enquiry {display:none}}
@media print{header>.hlf-enquiry,.hlf-call-visible body::after {display:none!important}}
header>.hlf-enquiry[hidden]{display:none!important}
@media(max-width:759px){
 html.hlf-plot-reading header>.hlf-enquiry{display:none}
 .hlf-call-visible :where(a,button,input,summary,select,[tabindex]){scroll-margin-block:12px}
}
@media(max-width:360px){
 .hlf-enquiry a.hlf-contact{font-size:.86rem;gap:6px}
 .hlf-enquiry a.hlf-contact svg:last-child{display:none}
}
'''

CONTACT_HTML = r'''<div class="hlf-enquiry">
<span class="hlf-invite">Questions about your home loan?</span>
<a class="hlf-contact" href="https://www.homeloanfactory.co.nz/contact">
<svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M5 3.5h14a3 3 0 0 1 3 3v8a3 3 0 0 1-3 3h-8l-6 4v-4a3 3 0 0 1-3-3v-8a3 3 0 0 1 3-3Z"/><path d="M7.5 9h9M7.5 12.6h6"/></svg>
<span>Talk to an HLF adviser</span>
<svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M4 12h15m-6-6 6 6-6 6"/></svg>
</a>
<button type="button" class="hlf-dismiss" aria-label="Dismiss adviser link for 30 days"><svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M5 5l14 14m0-14L5 19"/></svg></button>
</div>
'''

CONTACT_JS = r'''(()=>{
 const key='hlf-adviser-hidden-until-v1',root=document.documentElement,
       bar=document.querySelector('header>.hlf-enquiry'),mobile=matchMedia('(max-width:759px)');
 if(!bar||window.self!==window.top){if(bar)bar.hidden=true;return}
 let until=0;
 try{until=Number(localStorage.getItem(key))||0}catch(e){}
 const show=()=>root.classList.toggle('hlf-call-visible',mobile.matches&&Date.now()>=until);
 bar.querySelector('.hlf-dismiss').addEventListener('click',()=>{
   until=Date.now()+30*86400000;
   try{localStorage.setItem(key,String(until))}catch(e){}
   show();
 });
 if(mobile.addEventListener)mobile.addEventListener('change',show);else mobile.addListener(show);
 window.addEventListener('pageshow',show);
 window.addEventListener('storage',e=>{if(e.key===key){until=Number(e.newValue)||0;show()}});
 if("IntersectionObserver" in window){
   const seen=new Set();
   const io=new IntersectionObserver(changes=>{
     for(const item of changes){if(item.isIntersecting&&item.boundingClientRect.height>0)seen.add(item.target);else seen.delete(item.target)}
     root.classList.toggle("hlf-plot-reading",seen.size>0);
   });
   document.querySelectorAll(".plot").forEach(el=>io.observe(el));
 }
 show();
})();
'''

CHART_CSS = r'''.pulse-main .entries .entry>.catalogue-chart>summary {display:flex;align-items:center;gap:9px;list-style:none;padding:9px 11px;background:#eef7fb;color:#125871;border:1px solid #d5eaf3;border-radius:8px;font-weight:650;font-size:.9rem;line-height:1.4;min-height:42px}
.entry>.catalogue-chart>summary::-webkit-details-marker{display:none}
.entry>.catalogue-chart>summary::before{content:"";display:block;width:7px;height:7px;flex:none;border-right:2px solid;border-bottom:2px solid;transform:rotate(-45deg);margin:0 3px 0 0}
.entry>.catalogue-chart[open]>summary::before{transform:rotate(45deg);margin-top:-3px}
.pulse-main .entries .entry>.catalogue-chart>summary:hover,.pulse-main .entries .entry>.catalogue-chart[open]>summary{background:#dff0f6;color:#0e425a;border-color:#a5cedf}
.entry>.catalogue-chart[open]>.plot{margin-top:10px}
@media(min-width:580px){
 .entries>.entry:has(>.catalogue-chart[open]) {grid-column:1 / -1;border-color:#65a9c3;box-shadow:0 3px 12px #10365110;background:#fff}
 .entries>.entry.hlf-chart-wide {grid-column:1 / -1}
 .entries>.entry>.catalogue-chart[open]>.plot{padding:clamp(12px,1.3vw,22px)}
 .entry:has(>.catalogue-chart[open]) .sentence {max-width:85ch}
}
'''

CHART_JS = r'''(()=>{
 const wide=matchMedia('(min-width:580px)'),grid=document.querySelector('.pulse-main .entries');
 if(!grid)return;
 const cached=new WeakMap(),initial=new WeakMap();
 grid.addEventListener('click',e=>{
   const s=e.target.closest('.catalogue-chart>summary');
   if(!s||e.defaultPrevented)return;
   const d=s.parentElement;
   if(!d.open)initial.set(d,s.getBoundingClientRect().top);
   cached.set(d,s.getBoundingClientRect().top);
 },true);
 grid.addEventListener('toggle',e=>{
   const d=e.target;
   if(!d.matches('details.catalogue-chart'))return;
   const entry=d.closest('article'),s=d.querySelector('summary');
   entry.classList.toggle('hlf-chart-wide',d.open);
   if(!s.dataset.closed)s.dataset.closed=s.textContent;
   s.textContent=d.open?'Close chart':s.dataset.closed;
   const before=cached.get(d);
   cached.delete(d);
   if(!wide.matches||before===undefined||entry.hidden)return;
   // Keep the summary in sight as the grid changes row. Never move focus to the graph.
   const target=d.open?Math.min(before,Math.max(60,innerHeight*.20)):initial.get(d)??before;
   const y=s.getBoundingClientRect().top-Math.max(16,Math.min(target,innerHeight-72));
   if(Math.abs(y)>1)window.scrollBy({top:y,behavior:'instant'});
 },true);
})();
'''



def decorate(site, base):
    site = Path(site)
    doc = ElementTree.parse(site / 'sitemap-pages.xml')
    pages = 0
    for loc in doc.iterfind('.//{*}loc'):
        url = loc.text
        if not url.startswith(base) or not url.endswith('/'):
            raise ValueError('Unexpected public location')
        path = site / url[len(base):] / 'index.html'
        if not path.resolve().is_relative_to(site.resolve()):
            raise ValueError('Invalid public location')
        raw = path.read_text(encoding='utf-8')
        home = path == site / 'index.html'
        if url == base+'source-status/' and 'name="description"' not in raw:
            raw = raw.replace('</head>', '<meta name="description" content="Check the observation period and source status for each HLF Pulse dataset. See which series were checked and which figures were retained."></head>', 1)
            path.write_text(raw, encoding='utf-8')
        if 'id="hlf-contact-style"' in raw:
            continue
        if '<header>' not in raw or 'class="pulse-name"' not in raw:
            if home:
                raise ValueError('Catalogue masthead missing')
            continue
        if raw.count('</header>') != 1 or raw.count('</head>') != 1 or raw.count('</body>') != 1:
            raise ValueError('Check header in ' + url)
        styles = CONTACT_CSS + (CHART_CSS if home else '')
        script = CONTACT_JS + (CHART_JS if home else '')
        if home and 'class="catalogue-chart"' not in raw:
            raise ValueError('Catalogue charts missing')
        raw = raw.replace('</header>', CONTACT_HTML + '</header>', 1)
        raw = raw.replace('</head>', '<style id="hlf-contact-style">'+styles+'</style></head>', 1)
        raw = raw.replace('</body>', '<script>'+script+'</script></body>', 1)
        path.write_text(raw, encoding='utf-8')
        pages += 1
    if 'id="hlf-contact-style"' not in (site/'index.html').read_text(encoding='utf-8'):
        raise ValueError('Missing catalogue display changes')
    print('Updated', pages, 'public page layouts')

"""Display changes for regular, current Pulse pages. Omit embedded and archived material."""
from xml.etree import ElementTree
from pathlib import Path

# Team portraits are public Webflow assets. Active membership comes only from
# the calculators' public, names-only export. No authentication or private list.
from html.parser import HTMLParser
from http.client import HTTPException
from html import escape
from urllib.request import Request, urlopen
import re

TEAM_URL = 'https://www.homeloanfactory.co.nz/team'
ADVISERS = 'https://raw.githubusercontent.com/Andyp2010/hlf-advisers/HEAD/dist/hlf-advisers.json'


class Team(HTMLParser):
    def __init__(self):
        super().__init__()
        self.people = {}
        self.profile = None

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        classes = (a.get('class') or '').split()
        if tag == 'a':
            self.profile = None
            href = a.get('href') or ''
            if re.fullmatch(r'/team/[a-z0-9-]+', href):
                self.profile = TEAM_URL + '/' + href.split('/')[-1]
                self.label, self.image, self.capture = '', '', False
        if self.profile:
            if tag == 'img' and 'team_headshot' in classes:
                src = a.get('src') or ''
                if re.fullmatch(r'https://cdn\.prod\.website-files\.com/6a1baf404596ba888865b20e/[\w%.-]+\.(?:avif|png|jpe?g|webp)', src, re.I):
                    self.image = src
            if tag == 'div' and 'heading-style-h5' in classes:
                self.capture = True

    def handle_data(self, data):
        if self.profile and self.capture:
            self.label += data

    def handle_endtag(self, tag):
        if self.profile and tag == 'div':
            self.capture = False
        if tag == 'a' and self.profile:
            name = ' '.join(self.label.split())
            if name and self.image:
                self.people.setdefault(name.split()[0].casefold(), set()).add((name,self.profile,self.image))
            self.profile = None


def portrait_options(body):
    team = Team()
    team.feed(body)
    team.close()
    parts = []
    for key, matches in team.people.items():
        if len(matches) != 1:
            continue
        name, profile, image = next(iter(matches))
        parts.append('<a class="hlf-face" data-name="{}" href="{}" title="{}" aria-label="View {}’s profile" data-photo="{}"></a>'.format(
            *[escape(x, quote=True) for x in (key, profile, name, name, image)]))
    return ''.join(parts)


def public_portraits():
    try:
        with urlopen(Request(TEAM_URL, headers={'User-Agent':'HLF-Pulse/1.0'}), timeout=10) as res:
            if res.url != TEAM_URL or res.status != 200:
                raise ValueError('Unexpected HLF team page')
            body = res.read(2000001)
            if len(body) > 2000000:
                raise ValueError('Oversized HLF team page')
        options = portrait_options(body.decode('utf-8'))
        if not options:
            raise ValueError('No unique team profiles')
        return options
    except (OSError, ValueError, HTTPException) as err:
        print('::warning::Showing the adviser invitation without photos. Check HLF team page.',type(err).__name__)
        return ''


INVITE = '''<div class="hlf-panel" role="region" aria-label="Home Loan Factory advisers">
<strong class="hlf-question">Buying or refixing?</strong>
<p>We can help you work out what these figures mean for your home loan.</p>
<div class="hlf-faces" hidden></div>
<template class="hlf-profiles">{}</template>
<a class="hlf-talk" href="https://www.homeloanfactory.co.nz/contact">Talk to an adviser <span aria-hidden="true">→</span></a>
</div>'''

TEAM_CSS = r'''
.hlf-panel{display:none}
.rail-right .hlf-panel [hidden]{display:none!important}
@media screen and (min-width:1100px) {
 .hlf-enquiry a.hlf-contact{background:linear-gradient(114deg,#041971,#0644d6 84%,#006dbb);border-radius:10px;box-shadow:0 2px 5px #0838931c}
 .hlf-enquiry a.hlf-contact:hover{background:#041971}
 .rail-right .hlf-panel{display:block;margin:18px 0 0;padding:clamp(15px,1.2vw,22px);border-radius:19px;color:#fff;
 background:radial-gradient(ellipse 109% 38% at 100% 108%,#abfff7 0%,#67dcff 45%,#77a6ff4f 78%,transparent 100%),linear-gradient(156deg,#041665 5%,#002cb9 55%,#0077ed 80%,#21c9fa 100%)}
 .hlf-panel .hlf-question{display:block;color:#fff;font-size:clamp(1.16rem,1.37vw,1.47rem);font-weight:700;line-height:1.19;letter-spacing:-.027em;text-wrap:balance}
 .rail-right .hlf-panel p{font-size:.94rem;line-height:1.44;color:#eaf4ff;margin:10px 0 16px;max-width:32ch}
 .hlf-faces:not([hidden]){display:flex;flex-wrap:wrap;align-items:center;padding-left:7px;margin:0 0 15px;row-gap:4px}
 .rail-right .hlf-panel a.hlf-face{position:relative;display:block;flex:0 0 clamp(29px,calc(14.285% + 6px),44px);aspect-ratio:1;padding:0;margin:0 0 0 -7px;border-radius:50%;border:2px solid white;background:#deeeff;overflow:hidden;box-shadow:1px 1px 3px #00227044}
 .hlf-panel .hlf-face img{display:block;height:100%;width:100%;object-fit:cover;object-position:50% 0;transform:scale(1.43);transform-origin:50% 12%}
 .rail-right .hlf-panel a:after{content:none}
 .rail-right .hlf-panel a.hlf-talk{display:inline-flex;align-items:center;justify-content:center;gap:12px;background:#fff;color:#051d57;padding:10px 14px;font-weight:680;font-size:.92rem;line-height:1.25;min-height:42px;border:0;border-radius:8px;box-shadow:0 1px 4px #001a6040}
 .hlf-panel .hlf-talk span{font-size:1.23em;line-height:1}
 .rail-right .hlf-panel a.hlf-talk:hover{background:#eff9ff;text-decoration:underline}
 .rail-right .hlf-panel a.hlf-face:is(:hover,:focus-visible){z-index:1;border-color:#a4ffff;transform:translateY(-2px)}
 .rail-right .hlf-panel a:focus-visible{outline:3px solid #ffc854;outline-offset:2px;z-index:2}
}
@media screen and (min-width:1100px) and (max-height:1090px){
 .pulse-rail.rail-right{padding-block:14px;font-size:.83rem;line-height:1.34}
 .rail-right .related-label{font-size:.93rem}
 .rail-right .hlf-panel .hlf-question{font-size:clamp(1.09rem,1.24vw,1.32rem)}
 .rail-right .hlf-panel p{font-size:.89rem;line-height:1.38;margin:8px 0 13px}
 .rail-right h3{margin-top:15px}
 .rail-right a.hlf-all,.rail-right [data-suggestions] a{padding-block:6px}
 .rail-right [data-suggestions] a:after{top:5px}
 .rail-right [data-suggestions=articles]+h3{margin-top:21px;padding-top:11px}
 .rail-right .hlf-all{margin-top:5px}
 .rail-right .hlf-panel{margin-top:10px;padding:16px}
 .rail-right .hlf-panel a.hlf-talk{padding:9px 12px;font-size:.87rem;gap:8px}
}
@media screen and (min-width:1100px) and (max-height:915px){
 .rail-right .hlf-panel{padding:14px}
 .rail-right [data-suggestions] a{line-height:1.28;padding-block:3px}
 .rail-right [data-suggestions] a:after{top:3px}
 .rail-right [data-suggestions=articles]+h3{margin-top:15px;padding-top:9px}
 .rail-right details summary{padding-block:6px}
 .rail-right .hlf-panel .hlf-faces{margin-bottom:11px}
}
@media screen and (min-width:1100px) and (max-height:830px),screen and (min-width:1100px) and (max-width:1250px) and (max-height:900px){
 .rail-right .hlf-panel p{display:none}
 .rail-right .hlf-panel .hlf-question{margin-bottom:10px}
 .rail-right .hlf-panel a.hlf-face{max-width:37px}
 .rail-right .hlf-panel a.hlf-talk{min-height:38px}
 .rail-right h3{margin-top:10px}
 .pulse-rail.rail-right{padding-block:9px;font-size:.81rem}
 .rail-right .hlf-panel{margin-top:5px}
 .rail-right [data-suggestions=articles]+h3{margin-top:12px}
 .rail-right .hlf-all{margin-top:3px}
}
'''

TEAM_JS = r'''(()=>{
 const rail=document.querySelector('.rail-right .hlf-panel');
 if(!rail)return;
 const people=rail.querySelector('template').content.querySelectorAll('a'),row=rail.querySelector('.hlf-faces');
 if(!people.length)return;
 const desktop=matchMedia('(min-width:1100px)');
 let until=0,request,timer,restart=false;
 function clear(){row.hidden=true;row.replaceChildren();until=0;clearTimeout(timer)}
 async function display(){
   if(!desktop.matches){restart=false;request?.abort();clear();return}
   if(request?.signal.aborted){restart=true;return}
   if(until>Date.now()||request)return;
   clear();
   const controller=request=new AbortController(),abort=setTimeout(()=>controller.abort(),5000);
   try{
     const res=await fetch('FEED_URL',{signal:controller.signal,credentials:'omit',referrerPolicy:'no-referrer',redirect:'error',cache:'no-store'});
     if(!res.ok||!desktop.matches)return;
     const data=await res.json(),stamp=Date.parse(data.publishedAt),now=Date.now();
     if(!Number.isFinite(stamp)||stamp>now+600000||now-stamp>=172800000||!Array.isArray(data.advisers)||data.advisers.length>100||!desktop.matches||controller.signal.aborted)return;
     const names=data.advisers.map(a=>typeof a?.name==='string'?a.name.trim().toLowerCase():'');
     until=stamp+172800000;
     timer=setTimeout(display,until-now+1);
     for(const name of new Set(names)){
       if(!name||names.indexOf(name)!==names.lastIndexOf(name))continue;
       const item=Array.from(people).find(a=>a.dataset.name===name);
       if(!item)continue;
       const a=item.cloneNode(false),img=new Image();
       img.alt='';img.referrerPolicy='no-referrer';img.decoding='async';
       a.hidden=true;
       img.onload=()=>{if(a.isConnected&&Date.now()<until){a.hidden=false;row.hidden=false}};
       img.onerror=()=>a.remove();
       a.append(img);row.append(a);img.src=a.dataset.photo;
     }
   }catch{/* The contact link remains available without portraits. */}
   finally{clearTimeout(abort);request=null;if(controller.signal.aborted&&desktop.matches&&restart){restart=false;display()}}
 }
 desktop.addEventListener('change',display);
 window.addEventListener('pageshow',e=>{if(e.persisted)display()});
 document.addEventListener('visibilitychange',()=>{if(!document.hidden)display()});
 display();
})();
'''.replace('FEED_URL',ADVISERS)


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
    panel = None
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
        styles = CONTACT_CSS + TEAM_CSS + (CHART_CSS if home else '')
        script = CONTACT_JS + (CHART_JS if home else '')
        marker = 'HLF article library →</a></aside>'
        if marker in raw:
            if panel is None:
                panel = INVITE.format(public_portraits())
            raw = raw.replace(marker,marker[:-8]+panel+'</aside>',1)
            script += TEAM_JS
        elif home:
            raise ValueError('Catalogue article library missing')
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

"""Build and validate a complete Pages site, or restore the archived public tree."""
import family22, housing23, economy23, purpose23, msd23, household23, expiry23
import hashlib
import zipfile
import tempfile
import re
import io
import os
import json
from pathlib import Path, PurePosixPath
import shutil
import sys
import tarfile
from xml.etree import ElementTree

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
OUT = ROOT / "_site"
HOST = "pulse-data.homeloanfactory.co.nz"
BASE = "https://" + HOST + "/"
LIMIT = 1_000_000_000
MANIFEST = json.loads((HERE / "manifest.json").read_bytes())


def check(condition, message):
    if not condition:
        raise ValueError(message)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def read(name):
    return json.loads((OUT / name).read_bytes())


def safe(name):
    p = PurePosixPath(name)
    check(name and str(p) == name and not p.is_absolute() and "\\" not in name and ":" not in name,
          "Invalid path " + name)
    check(name in ("CNAME", ".nojekyll") or (p.parts and not any(
        x.startswith(".") or x in ("pulse-delivery", "_site", "__pycache__") for x in p.parts)
        and p.suffix in {".html", ".json", ".xml", ".csv", ".txt", ".ico", ".md",
                         ".webp", ".avif", ".png", ".css", ".svg"}), "Non-site path " + name)
    return name


def previous():
    archive=HERE / "previous.zip"
    check(sha(archive.read_bytes())==MANIFEST['rollback_sha256'],"Previous site checksum mismatch")
    with zipfile.ZipFile(archive) as z:
        check(sorted(z.namelist())==MANIFEST['original'],"Incomplete rollback archive")
        for name in MANIFEST['original']:
            dst=OUT/safe(name)
            dst.parent.mkdir(parents=True,exist_ok=True)
            dst.write_bytes(z.read(name))
    check((OUT / "CNAME").read_text().strip() == HOST, "Unexpected domain")
    check((OUT / "index.html").stat().st_size > 1000, "Missing original home")
    check(len(read("pulse.json")["tickers"]) >= 108, "Incomplete original feed")


def expand():
    data = io.BytesIO()
    for part, digest in sorted(MANIFEST["parts"].items()):
        check(Path(part).name == part and part.startswith("site.tar.gz."), "Unexpected part")
        chunk = (HERE / part).read_bytes()
        check(sha(chunk) == digest, "Corrupt or incomplete release part " + part)
        data.write(chunk)
    data.seek(0)
    seen = set()
    size = 0
    with tarfile.open(fileobj=data, mode="r:gz") as arc:
        for member in arc:
            name = safe(member.name)
            size += member.size
            check(member.isfile() and not member.issparse() and name != "CNAME" and name not in seen
                  and 0 <= member.size < LIMIT and size <= MANIFEST["bytes"] < LIMIT,
                  "Invalid archive entry " + name)
            seen.add(name)
            dst = OUT / name
            dst.parent.mkdir(parents=True, exist_ok=True)
            with arc.extractfile(member) as src, dst.open("wb") as target:
                shutil.copyfileobj(src, target)
            check(dst.stat().st_size == member.size, "Truncated file " + name)
    check(len(seen) == MANIFEST["files"] and size == MANIFEST["bytes"], "Incomplete release")
    # Keep the old URLs reachable but avoid presenting retired pages as up-to-date results.
    for name in set(MANIFEST["original"]) - seen:
        if name.endswith(".html"):
            page = OUT / name
            import re
            text = re.sub(r'<meta\s+[^>]*name=["\']robots["\'][^>]*>', '', page.read_text(), flags=re.I)
            text = re.sub(r'(?i)</head>', '<meta name="robots" content="noindex,follow"></head>', text, count=1)
            text = re.sub(r'(?i)<body\b[^>]*>', lambda m: m[0] +
                '<p style="padding:1rem;background:#fff4dc;color:#123">Archived page. '
                'Figures may be out of date. <a href="/">Browse the current HLF Pulse catalogue</a>.</p>',
                text, count=1)
            page.write_text(text)


def validate(original, rid):
    status = read("release-status.json")
    feed = read("pulse.json")
    cards = read("live/index.json")
    qa = read("qa-report.json")
    check(status["domain"] == BASE and status["release_id"] == rid ==
          cards["release"] == feed["release_id"] == qa["release_id"], "Inconsistent release IDs")
    check(not qa["failed_count"] and not qa["global_failures"] and qa["active_dataset_count"] == 170 + len(family22.SPECS) + len(economy23.SPECS),
          "QA failed")
    check(set(original["tickers"]) <= set(feed["tickers"]) and len(feed["tickers"]) == 193 + len(family22.SPECS) + len(economy23.SPECS),
          "Missing or unexpected ticker")
    check(all((OUT / name).is_file() for name in MANIFEST['original']),"Legacy link lost")
    for key in original["tickers"]:
        check((OUT / safe(key + "/index.html")).is_file(), "Missing original page " + key)
    digest = sha((OUT / "pulse.json").read_bytes())
    for name in ("hlf-market-pulse.json", "nz-mortgage-pulse.json"):
        check(sha((OUT / name).read_bytes()) == digest, "Inconsistent " + name)
    compact=read("article-bubbles.json")
    check(compact["release_id"]==rid and compact['tickers'].keys()==feed['tickers'].keys(),'Compact feed drift')
    for k,d in compact['tickers'].items():
        check(all(feed['tickers'][k][x]==y for x,y in d.items()),"Compact projection "+k)
    economy23.validate_site(read, feed, qa)
    housing23.check_outputs(read, feed)
    entries = {**cards["entries"], **cards.get("tables",{})}
    feed22=read('household-comparisons/data.json')
    check(feed22['release_id']==rid and set(family22.SPECS)<=set(feed22['datasets']), 'Wrong My Stats edition')
    for key in family22.SPECS:
        row=read(key+'/data.json')
        check(key in feed['tickers'] and row['value']==row['history'][row['period']] and row['comparisons'][row['period']] and
              (OUT/key/'breakdowns.csv').stat().st_size>80 and qa['datasets'][key]['acquisition'] in ('checked','retained'),
              'Missing comparison data '+key)
    check(set(cards["aliases"].values()) <= set(cards["entries"]), "Card alias")
    check(not set(status["source_notes"] + status["held_or_expired_article_keys"]) &
          (set(entries) | set(cards["aliases"])), "Held key in current card feed")
    for key, digest in entries.items():
        content = (OUT / safe("live/" + key + ".json")).read_bytes()
        check(sha(content) == digest, "Wrong digest for " + key)
        record=json.loads(content)
        check(record["release"] == rid, "Wrong release for " + key)
        if key in feed['tickers']:
            check(record["date"]==feed['tickers'][key]["as_of"],"Mismatched date "+key)
            check((OUT/"releases"/rid/key/record["date"][:7]/"index.html").is_file(),"Citation missing "+key)
    if 'councils' in entries:check(len(read("live/councils.json")["rows"]) == 67, "Councils")
    check(len(read("mortgage-rate-history/data.json")["rows"])>=67 and
          len(read("mortgage-rate-history/bank-records/data.json")["rows"])>=111, "Rates feed")
    check(len(read("nz-bank-mortgages-quarterly/quarters.json")["rows"])>=35, "Bank history")
    check("Allow: /" in (OUT / "robots.txt").read_text(), "Search access")
    health=read('source-status/data.json')
    check(health['release_id']==rid and set(health['metrics'])==set(status['verified']+status['retained']),"Source health mismatch")
    check((OUT/'article-references/index.html').is_file() and health['article_pages']>0,'No static references')
    for sitemap in ("sitemap.xml", "sitemap-pages.xml"):
        locs = [x.text for x in ElementTree.parse(OUT / sitemap).iterfind(".//{*}loc")]
        check(len(locs)>=(1 if sitemap=="sitemap.xml" else 218), "Sitemap coverage")
        for url in locs:
            check(url.startswith(BASE), "Wrong canonical host")
            target = OUT / safe(url[len(BASE):] + ("index.html" if url.endswith("/") else ""))
            check(target.is_file(), "Missing sitemap target " + url)
            if url.endswith("/"):
                head = target.read_text().split("</head>",1)[0]
                check('noindex' not in head and 'rel="canonical" href="' + url + '"' in head,
                      "Indexing error on " + url)
    print("Validated",len(entries),"Webflow payloads,",len(locs),"search pages and all legacy keys.")
    print("QA warnings:", qa["warning_tickers"])
    check((OUT/'releases'/rid/'release.json').is_file(),'Missing release evidence')


def main(edition,source=None):
    check(edition in ("current","previous"), "Unknown edition")
    OUT.mkdir(exist_ok=False)
    previous()
    if edition=="current":
        original=read('pulse.json')
        expand()
        check(read('live/index.json')['release']==MANIFEST['release'],'Unexpected seed release')
        with tempfile.TemporaryDirectory() as tmp:
            lib=Path(tmp)
            with zipfile.ZipFile(HERE/'engine.zip') as z:
                for name in z.namelist():
                    path=lib/name
                    check(path.resolve().is_relative_to(lib),"Unsafe runtime path")
                    path.parent.mkdir(parents=True,exist_ok=True)
                    path.write_bytes(z.read(name))
            family22.install(lib)
            housing23.install(lib)
            economy23.install(lib)
            purpose23.install(lib)
            msd23.install(lib)
            household23.install(lib)
            expiry23.install(lib)
            initial=Path.cwd()
            sys.path.insert(0,tmp)
            try:
                import run82
                rid=run82.run(OUT,original,HERE/'state',ROOT/'source-review.json',source)
                from display83 import decorate
                decorate(OUT,BASE)
                from compare21 import publish
                publish(OUT)
                validate(original,rid)
            finally:os.chdir(initial)
    total=0
    count=0
    for path in OUT.rglob("*"):
        if path.is_file():
            total+=path.stat().st_size
            count+=1
    check(total<970_000_000,"Site near Pages capacity. Leave current site in place and review archives.")
    if total>740_000_000:print("::warning::Review Pages capacity. Delivery bytes:",total)
    probes=["nz-mortgage-pulse.json","pulse.json"]
    if edition=="current":
        probes+=["source-status/data.json","release-status.json","live/index.json","nz-bank-mortgages-quarterly/quarters.json",
                 "mortgage-rate-history/data.json","mortgage-rate-history/bank-records/data.json"]
        probes+=["live/"+k+".json" for k in ("fhb-low-deposit","councils","first-home-snapshot") if
                 (OUT/"live"/(k+".json")).is_file()]
        if (OUT/'household-comparisons/data.json').is_file():
            probes.append('household-comparisons/data.json')
        # Match every active dataset served by Pages to this validated build.
        # Aliases and article eligibility do not define the catalogue.
        metrics=read('source-status/data.json')['metrics']
        check(len(metrics)==read('qa-report.json')['active_dataset_count'], 'Incomplete public audit list')
        probes.extend(safe(key+'/data.json') for key in sorted(metrics))
        probes.extend(['qa-report.json','article-bubbles.json','hlf-market-pulse.json'])
        print('Public verification includes',len(metrics),'individual dataset files.')
        qa=read("release-status.json")
        report=json.loads((ROOT/'source-review.json').read_bytes())
        checks=report['health']
        for note in checks['warnings']+checks['critical']:
            print('::warning::'+str(note).replace('%','%25').replace(chr(10),'%0A').replace(chr(13),'%0D')[:240])
        if os.getenv('GITHUB_STEP_SUMMARY'):
            with open(os.environ['GITHUB_STEP_SUMMARY'],'a') as f:
                reserve=report.get('reserve',{})
                routes=reserve.get('routes',{})
                open_workbooks=sum(report['files'][k]['status']=='candidate' for k in routes)
                print('## Source health',file=f)
                print(f"Reserve Bank workbooks downloaded and opened **{open_workbooks} of {len(routes)}**. See the series checks below for statistical acceptance.",file=f)
                print("Critical alerts",len(checks['critical']),file=f)
                for w in checks['warnings']+checks['critical']:print('- '+w,file=f)
                print("\n|Series|Outcome|Observation|Review|Article cut-off|\n|---|---|---|---|---|",file=f)
                for k,q in checks['metrics'].items():
                    if q['due_soon'] or q['overdue'] or q['status']=='retained':
                        print('|'+ '|'.join((k,q['reason'] or q['status'],q['observation'],q['review'],q['expires']))+'|',file=f)
                print('\nThe source-review download includes the public status register, request results and article links.',file=f)
        print("Last source check",qa['started_utc'],len(qa['verified']),"series checked,",len(qa['retained']),"retained.")
        if os.getenv("GITHUB_STEP_SUMMARY"):
            with open(os.environ["GITHUB_STEP_SUMMARY"],"a") as f:
                print("## Pulse production checks",file=f)
                print(f"{len(qa['verified'])} checked · {len(qa['updated'])} rebuilt · {len(qa['retained'])} retained · {total/1e6:.1f} MB",file=f)
                print("Monthly RBNZ rates", qa['monthly_rates'], "· HLF bank records", qa['bank_records'],file=f)
                print("See the source-review artifact for retrieval results and held dependencies.",file=f)
    if os.getenv("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"],"a") as f:
            print("probes="+json.dumps({name:sha((OUT/name).read_bytes()) for name in probes}),file=f)
    print(f"{edition} / {count} files / {total:,} bytes / {HOST}")


if __name__=="__main__":
    main(sys.argv[1])

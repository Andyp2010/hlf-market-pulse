"""Retry Housing Register requests on MSD's second official hostname."""
from time import sleep
from urllib.error import HTTPError, URLError
from urllib.parse import urlsplit


HOSTS = ("www.msd.govt.nz", "msd.govt.nz")


def fetch(url, grab):
    address = urlsplit(url)
    if address.scheme != "https" or address.netloc not in HOSTS:
        raise ValueError("Unexpected Housing Register origin")
    try:
        return url, grab(url)
    except HTTPError as exc:
        # The index and both archives have returned HTTP 400 together.
        # Never retry access denials, rate limits or missing releases.
        if exc.code not in (400, 408, 500, 502, 503, 504):
            raise
    except (URLError, TimeoutError, ConnectionError):
        pass
    host = HOSTS[1] if address.netloc == HOSTS[0] else HOSTS[0]
    other = address._replace(netloc=host).geturl()
    sleep(2)
    return other, grab(other)


def register(key, grab):
    from acquire import SOURCES
    from download82 import newest
    import msd62

    if key == msd62.BOOKS[0]:
        # Discover the latest release from a live index even during failover.
        # Never substitute the fixed historical URL for a missing new edition.
        page, body = fetch(msd62.PAGE, grab)
        url = newest(page, r"housing-register-([a-z]+)-(\d{4})\.xlsx", lambda _: body)
    else:
        url = SOURCES[key]["urls"][0]
    return fetch(url, grab)


def install(lib):
    path = lib / "renew84.py"
    source = path.read_text(encoding="utf-8")
    old = r'''    for i,k in enumerate(msd62.BOOKS):
        def register():
            u=S[k]['urls'][0] if i else newest(msd62.PAGE,r'housing-register-([a-z]+)-(\d{4})\.xlsx',grab)
            return u,grab(u)
        job(k,register)'''
    if source.count(old) != 1:
        raise ValueError("Unexpected MSD collection code in renew84.py")
    new = '''    import msd23
    acquire.HOSTS.update(msd23.HOSTS)
    for key in msd62.BOOKS:
        job(key, lambda key=key: msd23.register(key, grab))'''
    path.write_text(source.replace(old, new), encoding="utf-8")

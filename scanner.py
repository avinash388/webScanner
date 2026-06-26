"""
WebsiteScanner — concurrent crawler that searches pages for keyword matches.

Performance notes:
  - Uses a ThreadPoolExecutor so multiple pages are fetched in parallel.
  - URL queue is a deque (O(1) pops) + a seen-set (O(1) membership checks).
  - Search terms are pre-lowercased once at init instead of per page.
  - Uses lxml when available (3-5x faster than html.parser).
  - requests.Session connection pool is sized to match the worker count.
"""

import time
from collections import deque
from concurrent.futures import ThreadPoolExecutor, wait, FIRST_COMPLETED
from urllib.parse import urljoin, urlparse, urldefrag

try:
    import requests
    from bs4 import BeautifulSoup
except ImportError:
    import sys
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install",
                           "requests", "beautifulsoup4"])
    import requests
    from bs4 import BeautifulSoup

# lxml is significantly faster than html.parser — use it when available
try:
    import lxml  # noqa
    _PARSER = "lxml"
except ImportError:
    _PARSER = "html.parser"

from ssl_utils import CA_BUNDLE

DEFAULT_WORKERS = 10


class WebsiteScanner:
    def __init__(self, base_url, search_texts, delay, max_pages,
                 on_progress, on_done, max_workers=DEFAULT_WORKERS):
        self.base_url      = base_url.rstrip("/")
        self.base_domain   = urlparse(base_url).netloc
        self.search_texts  = search_texts
        self._search_lower = [t.lower() for t in search_texts]  # pre-lowercased once
        self.delay         = delay
        self.max_pages     = max_pages
        self.max_workers   = max_workers
        self.on_progress   = on_progress
        self.on_done       = on_done
        self._stop         = False

        # All state below is only touched by the scanner thread (run()),
        # not by worker threads, so no locks are needed.
        self.visited = set()
        self._seen   = {self.base_url}  # visited ∪ queued — prevents duplicates
        self._queue  = deque([self.base_url])
        self.results = []
        self.errors  = []

        # Session with connection pool sized to the worker count
        self.session = requests.Session()
        adapter = requests.adapters.HTTPAdapter(
            pool_connections=max_workers,
            pool_maxsize=max_workers + 4,
            max_retries=1,
        )
        self.session.mount("http://",  adapter)
        self.session.mount("https://", adapter)
        self.session.verify = CA_BUNDLE
        self.session.headers.update({"User-Agent": "WebsiteScanner/2.0"})

    def stop(self):
        self._stop = True

    # ── Internal helpers ──────────────────────────────────────────────────────

    def _is_internal(self, url):
        d = urlparse(url).netloc
        return d == "" or d == self.base_domain

    def _normalize(self, url):
        url, _ = urldefrag(url)
        return url.rstrip("/")

    def _extract_links(self, soup, page_url):
        links = set()
        for tag in soup.find_all("a", href=True):
            href = tag["href"].strip()
            if any(href.startswith(p)
                   for p in ("mailto:", "tel:", "javascript:", "#")):
                continue
            norm = self._normalize(urljoin(page_url, href))
            if self._is_internal(norm) and norm.startswith("http"):
                links.add(norm)
        return links

    # ── Worker (runs in thread pool) ──────────────────────────────────────────

    def _fetch_page(self, url):
        """Fetch and parse one page. Returns (title, matches, links).
        Special sentinel values: title=None → non-HTML, title='ERR' → request error."""
        try:
            resp = self.session.get(url, timeout=10)
            if "text/html" not in resp.headers.get("Content-Type", ""):
                return None, [], set()
            resp.raise_for_status()
        except requests.RequestException as e:
            return "ERR", str(e), set()

        soup    = BeautifulSoup(resp.text, _PARSER)
        title_t = soup.find("title")
        title   = title_t.get_text(strip=True) if title_t else "(no title)"
        body    = soup.get_text(" ", strip=True).lower()

        # Use pre-lowercased terms for faster matching
        matches = [self.search_texts[i]
                   for i, lo in enumerate(self._search_lower)
                   if lo in body]
        links = self._extract_links(soup, url)

        if self.delay > 0:
            time.sleep(self.delay)

        return title, matches, links

    # ── Main loop ─────────────────────────────────────────────────────────────

    def run(self):
        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            active = {}  # future -> url

            while not self._stop:
                # Fill available worker slots from the queue
                while (self._queue
                       and len(active) < self.max_workers
                       and len(self.visited) + len(active) < self.max_pages
                       and not self._stop):
                    url = self._queue.popleft()
                    if url not in self.visited:
                        self.visited.add(url)
                        active[executor.submit(self._fetch_page, url)] = url

                if not active:
                    break

                # Block until at least one worker finishes (poll at 0.2 s)
                done, _ = wait(list(active), timeout=0.2,
                               return_when=FIRST_COMPLETED)

                for future in done:
                    url = active.pop(future)
                    self.on_progress(f"[{len(self.visited)}] Scanning: {url}")

                    try:
                        title, matches, links = future.result()
                    except Exception as e:
                        self.errors.append({"url": url, "error": str(e)})
                        self.on_progress(f"     ⚠  Error: {e}")
                        continue

                    if title == "ERR":
                        self.errors.append({"url": url, "error": matches})
                        self.on_progress(f"     ⚠  Error: {matches}")
                        continue

                    if title is None:  # non-HTML resource (PDF, image, etc.)
                        continue

                    if matches:
                        self.results.append({
                            "url": url, "title": title, "matches": matches,
                        })
                        self.on_progress(
                            f"     ✔  MATCH — {', '.join(matches)}")

                    # Enqueue new links — stay within the page cap
                    remaining = self.max_pages - len(self.visited) - len(active)
                    for link in links:
                        if remaining <= 0:
                            break
                        if link not in self._seen:
                            self._seen.add(link)
                            self._queue.append(link)
                            remaining -= 1

        self.on_done(self.results, self.errors, len(self.visited))

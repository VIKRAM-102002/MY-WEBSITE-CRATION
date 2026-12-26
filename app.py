"""Universal Book Catalogue Exporter.

Paste book page links (or a store/category page link) and download books.zip
containing books.xlsx + downloaded covers.

Install:  pip install flask requests beautifulsoup4 openpyxl pillow
Run:      $env:GEMINI_API_KEY="YOUR_KEY"; python app.py
Open:     http://127.0.0.1:5000
"""
import base64
import io
import json
import os
import re
import time
import zipfile
from urllib.parse import unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from flask import Flask, request, send_file
from openpyxl import Workbook
from PIL import Image

app = Flask(__name__)
web = requests.Session()
web.headers.update({
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
})

EXCEL_COLUMNS = [
    ("book-title", "title"),
    ("author", "author"),
    ("book_url", "url"),
    ("coverpage", "cover"),
    ("genre", "genre"),
    ("date", "date"),
    ("synopsis", "synopsis"),
    ("price", "price"),
    ("book_type", "book_type"),
]
BOOK_FIELDS = ("title", "author", "genre", "date", "synopsis", "price", "book_type")
BOOK_LINK = re.compile(
    r"/(product|products|book|books|read|item|title|book-details|dp)/[^/?#]+",
    re.I,
)
SKIP_PATHS = re.compile(
    r"/(cart|checkout|login|signin|signup|register|account|wishlist|category|"
    r"categories|collection|collections|author|authors|blog|contact|about|"
    r"privacy|terms|faq|search|help|support|tag|tags)\b",
    re.I,
)
BAD_TITLES = {"", "loading", "bluerose one", "book store", "home"}
GEMINI_MODELS = [
    m.strip()
    for m in os.environ.get(
        "GEMINI_MODEL",
        "gemini-3.5-flash-lite,gemini-3.5-flash,gemini-3.8-flash",
    ).split(",")
    if m.strip()
]

notes = {}


def fetch(url, tries=3):
    for attempt in range(tries):
        try:
            r = web.get(url, timeout=30)
            r.raise_for_status()
            return r.content
        except requests.RequestException:
            if attempt == tries - 1:
                raise
            time.sleep(2 * (attempt + 1))


def structured_data(page):
    """Extract Book or Product JSON-LD block if the page provides one."""
    for tag in page.find_all("script", type="application/ld+json"):
        try:
            queue = [json.loads(tag.string or "")]
        except ValueError:
            continue
        while queue:
            node = queue.pop(0)
            if isinstance(node, list):
                queue.extend(node)
            elif isinstance(node, dict):
                raw_type = node.get("@type")
                types = raw_type if isinstance(raw_type, list) else [raw_type]
                if {"Book", "Product"} & {str(t) for t in types if t}:
                    return node
                queue.extend(node.values())
    return {}


def as_text(value):
    if isinstance(value, list):
        return ", ".join(filter(None, map(as_text, value)))
    if isinstance(value, dict):
        return as_text(value.get("name") or value.get("url") or "")
    return str(value or "").strip()


def extract_offer_price(data):
    offers = data.get("offers")
    if isinstance(offers, list) and offers:
        offers = offers[0]
    if isinstance(offers, dict):
        price = offers.get("price") or offers.get("lowPrice")
        if price not in (None, ""):
            return str(price).strip()
    return ""


def get_meta(page, *names):
    for name in names:
        tag = page.find("meta", attrs={"property": name}) or page.find(
            "meta", attrs={"name": name}
        )
        if tag and tag.get("content"):
            return tag["content"].strip()
    return ""


def find_cover(page, url, title, data):
    """Find best cover image URL from JSON-LD, meta tags, or <img> tags."""
    img_data = data.get("image")
    if isinstance(img_data, list) and img_data:
        img_data = img_data[0]
    cover = as_text(img_data)
    if cover:
        return urljoin(url, cover)

    meta_cover = get_meta(page, "og:image", "twitter:image")
    if meta_cover:
        return urljoin(url, meta_cover)

    if title:
        for img in page.find_all("img"):
            src = img.get("data-src") or img.get("src")
            alt = (img.get("alt") or "").strip().lower()
            if src and title.lower() in alt:
                return urljoin(url, src)

    for img in page.find_all("img"):
        src = img.get("data-src") or img.get("src")
        if src and not re.search(r"logo|icon|avatar|banner|sprite", src, re.I):
            return urljoin(url, src)
    return ""


def clean_page_text(page):
    """Remove scripts/styles/menus so Gemini sees the actual book details."""
    soup = BeautifulSoup(str(page), "html.parser")
    for tag in soup(["script", "style", "noscript", "svg", "nav", "footer", "header"]):
        tag.decompose()
    lines = [line.strip() for line in soup.get_text("\n").splitlines() if line.strip()]
    return "\n".join(lines)


def find_book_links(site, limit):
    """Collect book page URLs from a category/store page or sitemap."""
    parsed = urlparse(site)
    root = f"{parsed.scheme}://{parsed.netloc}"
    host = parsed.netloc.lower().removeprefix("www.")
    books = {}

    # 1. Check the pasted page itself first
    page = BeautifulSoup(fetch(site), "html.parser")
    if structured_data(page):
        return [site]

    def collect_from_soup(soup, base_url):
        for loc in soup.find_all("loc"):
            link = loc.get_text(strip=True).split("#")[0]
            p = urlparse(link)
            if host in p.netloc.lower() and BOOK_LINK.search(p.path):
                books[link] = None
        for a in soup.find_all("a", href=True):
            link = urljoin(base_url, a["href"].strip()).split("#")[0]
            p = urlparse(link)
            if host not in p.netloc.lower():
                continue
            path = p.path or ""
            if not path or path == "/" or SKIP_PATHS.search(path):
                continue
            if BOOK_LINK.search(path):
                books[link] = None
        # Fallback: clickable image links on category/listing pages
        if not books:
            for a in soup.find_all("a", href=True):
                if not a.find("img"):
                    continue
                link = urljoin(base_url, a["href"].strip()).split("#")[0]
                p = urlparse(link)
                if host in p.netloc.lower() and p.path.strip("/") and not SKIP_PATHS.search(p.path):
                    books[link] = None

    collect_from_soup(page, site)
    if books and site.rstrip("/") != root:
        return list(books)[:limit]

    # 2. Fall back to sitemap.xml if the pasted page didn't expose book links
    queue = [f"{root}/sitemap.xml", f"{root}/sitemap_index.xml"]
    seen = {site}
    try:
        robots = fetch(f"{root}/robots.txt", tries=1).decode("utf-8", "ignore")
        queue += re.findall(r"(?im)^sitemap:\s*(\S+)", robots)
    except requests.RequestException:
        pass

    while queue and len(books) < limit and len(seen) < 30:
        url = queue.pop(0)
        if url in seen:
            continue
        seen.add(url)
        try:
            soup = BeautifulSoup(fetch(url, tries=1), "html.parser")
        except requests.RequestException:
            continue
        for loc in soup.find_all("loc"):
            link = loc.get_text(strip=True)
            if link.split("?")[0].endswith(".xml") and host in urlparse(link).netloc.lower():
                queue.append(link)
        collect_from_soup(soup, url)

    return list(books)[:limit] or [site]


def ask_gemini(prompt, jpg=None):
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY is not set.")
    parts = [{"text": prompt}]
    if jpg:
        parts.append({
            "inline_data": {
                "mime_type": "image/jpeg",
                "data": base64.b64encode(jpg).decode(),
            }
        })
    last_error = None
    for model in GEMINI_MODELS:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
        for attempt in range(2):
            try:
                reply = requests.post(
                    url,
                    headers={"x-goog-api-key": api_key},
                    json={"contents": [{"role": "user", "parts": parts}]},
                    timeout=60,
                )
                if reply.status_code in (429, 500, 503):
                    last_error = f"{model} HTTP {reply.status_code}: {reply.text[:200]}"
                    time.sleep(2 * (attempt + 1))
                    continue
                if not reply.ok:
                    raise RuntimeError(f"{model} API {reply.status_code}: {reply.text[:300]}")
                candidates = reply.json().get("candidates") or []
                if not candidates:
                    raise RuntimeError(f"{model} returned no candidates")
                return "".join(
                    p.get("text", "") for p in candidates[0]["content"]["parts"]
                ).strip()
            except requests.RequestException as error:
                last_error = f"{model} network error: {error}"
                time.sleep(2 * (attempt + 1))
    raise RuntimeError(f"Gemini unavailable: {last_error}")


def extract_fields_with_gemini(text):
    prompt = (
        "Extract book details from this webpage text and return ONLY valid JSON "
        "with these exact keys: title, author, genre, date, synopsis, price, book_type.\n"
        "- date should be the publication/upload date if shown.\n"
        "- synopsis should be the full book description/summary.\n"
        "- book_type should be format like Paperback, Hardcover, or eBook if shown.\n"
        "- Use an empty string \"\" for any field not stated on the page.\n"
        "- Do not invent or guess values.\n\n"
        + text[:12000]
    )
    answer = ask_gemini(prompt)
    start, end = answer.find("{"), answer.rfind("}")
    if start == -1 or end == -1:
        raise ValueError("Gemini did not return JSON")
    return json.loads(answer[start : end + 1])


def read_book(url):
    page = BeautifulSoup(fetch(url), "html.parser")
    data = structured_data(page)
    heading = page.find("h1")
    candidates = [
        as_text(data.get("name")),
        heading.get_text(" ", strip=True) if heading else "",
        get_meta(page, "og:title", "title"),
    ]
    title = next((c for c in candidates if c.strip().lower() not in BAD_TITLES), "")
    book = {
        "title": title,
        "author": as_text(data.get("author")) or get_meta(page, "author"),
        "url": url,
        "cover": find_cover(page, url, title, data),
        "genre": as_text(data.get("genre") or data.get("category")),
        "date": as_text(data.get("datePublished")) or get_meta(page, "article:published_time"),
        "synopsis": as_text(data.get("description")) or get_meta(page, "og:description", "description"),
        "price": extract_offer_price(data),
        "book_type": "",
    }

    blank = [k for k in BOOK_FIELDS if not book[k]]
    if blank:
        print(f"    asking Gemini to fill: {', '.join(blank)}")
        try:
            answer = extract_fields_with_gemini(clean_page_text(page))
            filled = []
            for key in blank:
                value = as_text(answer.get(key))
                if value:
                    book[key] = value
                    filled.append(key)
            if filled:
                notes[url] = "filled by Gemini, please verify: " + ", ".join(filled)
        except Exception as error:
            notes[url] = f"Gemini could not read page: {error}"

    if book["title"].strip().lower() in BAD_TITLES:
        book["title"] = unquote(url.rstrip("/").split("/")[-1]).replace("-", " ").title()

    book["synopsis"] = book["synopsis"][:32000]
    return book


def cover_as_jpg(cover_url):
    r = web.get(cover_url, timeout=30)
    r.raise_for_status()
    picture = Image.open(io.BytesIO(r.content)).convert("RGB")
    picture.thumbnail((1600, 1600))
    jpg = io.BytesIO()
    picture.save(jpg, "JPEG", quality=90)
    return jpg.getvalue()


def author_from_cover(jpg):
    print("    asking Gemini to read the cover...")
    small = Image.open(io.BytesIO(jpg))
    small.thumbnail((512, 512))
    copy = io.BytesIO()
    small.save(copy, "JPEG", quality=90)
    name = ask_gemini(
        "This is a book cover. Reply with only the author name exactly as printed. "
        "If no author name is clearly readable, reply NONE. Do not guess.",
        copy.getvalue(),
    )
    return "" if name.upper().rstrip(".") == "NONE" else name


def clean_title(title):
    title = re.sub(r"\s*:\s*", " - ", title)
    return " ".join(re.sub(r'[\\/*?"<>|]', " ", title).split()).rstrip(". ")


def cover_name(title, used):
    safe = " ".join(re.sub(r'[\\/:*?"<>|]', " ", title).split()).rstrip(". ")[:150] or "cover"
    name, number = safe + ".jpg", 2
    while name.lower() in used:
        name, number = f"{safe} ({number}).jpg", number + 1
    used.add(name.lower())
    return name


def add_row(sheet, values):
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if cell.data_type == "f":   # text starting with "=" is not a formula
            cell.data_type = "s"


@app.get("/")
def home():
    return send_file("index.html")


@app.post("/export")
def export():
    try:
        limit = max(1, int(request.form.get("limit") or 20))
    except ValueError:
        limit = 20

    links, covers = [], {}
    for line in request.form.get("links", "").splitlines():
        parts = line.split()
        if not parts:
            continue
        url = parts[0]
        if BOOK_LINK.search(url):
            links.append(url)
            if len(parts) > 1:   # optional cover image URL on the same line
                covers[url] = parts[1]
        else:
            try:
                found = find_book_links(url, limit)
                links.extend(found)
            except Exception as error:
                return f"Could not read website {url}: {error}", 400

    links = list(dict.fromkeys(links))[:limit]
    if not links:
        return "No book links found. Paste individual book links instead.", 400

    workbook = Workbook()
    good = workbook.active
    good.title = "Books"
    add_row(good, [col for col, _ in EXCEL_COLUMNS] + ["cover-file-name"])
    check = workbook.create_sheet("Check these")
    add_row(check, ["book_url", "problem"])

    used = set()
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w") as bundle:
        for number, url in enumerate(links, 1):
            print(f"{number}/{len(links)} {url}")
            try:
                item = read_book(url)
            except Exception as error:
                add_row(check, [url, f"failed: {error}"])
                continue

            author_clean = item["author"].strip()
            if (
                author_clean.lower() in ("none", "null", "n/a", "na", "-")
                or re.match(r"^by\b\s*\|", author_clean, re.I)
            ):
                item["author"] = ""

            item["title"] = clean_title(item["title"])
            item["synopsis"] = re.sub(r"\s*Read (More|Less)\s*$", "", item["synopsis"])

            if url in notes:
                add_row(check, [url, notes.pop(url)])

            item["cover"] = covers.get(url, item["cover"])
            jpg, name = None, ""
            try:
                if not item["cover"]:
                    raise ValueError("no cover link found")
                jpg = cover_as_jpg(item["cover"])
                name = cover_name(item["title"], used)
                bundle.writestr("covers/" + name, jpg)
            except Exception as error:
                add_row(check, [url, f"cover not downloaded: {error}"])

            if not item["author"] and jpg:
                try:
                    item["author"] = author_from_cover(jpg)
                    add_row(
                        check,
                        [
                            url,
                            "author read from cover, please verify"
                            if item["author"]
                            else "no author name readable on the cover",
                        ],
                    )
                except Exception as error:
                    print("cover reading failed:", error)
                    add_row(check, [url, f"could not read cover: {error}"])

            row = [item.get(key, "") for _, key in EXCEL_COLUMNS] + [name]
            add_row(good, row)

            missing = [key for key in BOOK_FIELDS if not item.get(key)]
            if missing:
                add_row(check, [url, "missing: " + ", ".join(missing)])

            time.sleep(1)

        sheet_file = io.BytesIO()
        workbook.save(sheet_file)
        bundle.writestr("books.xlsx", sheet_file.getvalue())

    output.seek(0)
    return send_file(output, as_attachment=True, download_name="books.zip")


if __name__ == "__main__":
    print("*** VERSION 17 (Universal + Clean Title/Author) is running ***")
    app.run()
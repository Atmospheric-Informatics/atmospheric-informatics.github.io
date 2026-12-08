#!/usr/bin/env python3
"""Prepare the website data. Run after editing anything in data/.
data/ を編集したら実行してください。

    python3 scripts/build-offline.py
(or double-click preview-site.command, which runs this script /
 preview-site.command をダブルクリックしても実行されます)

What it does / 処理内容:
1. data/members.xlsx, projects.xlsx, gallery.xlsx, news.xlsx -> data/generated/*.csv.
   Members, projects, gallery photos and news are edited in Excel. The website (including GitHub Pages) reads
   the .csv files, so this MUST be run before commit/push.
   メンバー・研究課題・ギャラリー・お知らせは Excel で編集します。サイトは .csv を読むため、
   コミット・プッシュの前に必ず実行してください。
2. Publications: download journal papers from researchmap (needs internet;
   keeps the previous list when offline) and take conference items from a
   Google Scholar CSV export saved as data/scholar.csv -> data/generated/publications.json.
   論文は researchmap から自動取得、学会発表は Google Scholar から書き出した
   CSV（data/scholar.csv）から取り込みます。
3. Shrink images (gallery 1024 px + 480 px thumbnails, member photos 400 px,
   research figures 1280 px on the longest side) and remove photo metadata
   (camera, date, location) for privacy.
   画像を縮小し（ギャラリー 1024px＋サムネイル 480px、メンバー写真 400px、研究図 1280px）、
   撮影日時・機種・位置情報などのメタデータを削除します。
4. Bundle every .csv/.md/.json file in data/ and data/generated/ into data/generated/offline.js so the
   .html files also work when opened by double-click (file://). Browsers block
   fetch() on file:// but still load <script> tags.
   data/ の .csv/.md/.json を data/generated/offline.js にまとめ、.html をダブルクリック
   （file://）で開いても表示できるようにします。

Uses only the Python standard library; nothing to install.
Python 標準ライブラリのみ使用（追加インストール不要）。
"""
import csv
import io
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
GEN = DATA / "generated"          # files written by this script (do not edit by hand)
GEN.mkdir(exist_ok=True)
NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def write_if_changed(path: Path, text: str) -> bool:
    old = path.read_text(encoding="utf-8") if path.exists() else None
    if text == old:
        return False
    path.write_text(text, encoding="utf-8")
    return True


# ── 1. Excel -> CSV ────────────────────────────────────────────────────────
def col_index(ref: str) -> int:
    letters = re.match(r"[A-Z]+", ref).group()
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_xlsx(path: Path, sheet_name: str | None = None) -> list[list[str]]:
    """Read one sheet as a list of string rows (default: the first sheet)."""
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t")))

        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels.findall("rel:Relationship", NS)}
        sheets = wb.find("m:sheets", NS).findall("m:sheet", NS)
        sheet = next((s for s in sheets if s.get("name") == sheet_name), sheets[0])
        target = targets[sheet.get(f"{{{NS['r']}}}id")].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target

        rows = []
        for row in ET.fromstring(z.read(target)).iter(f"{{{NS['m']}}}row"):
            values = {}
            for c in row.findall("m:c", NS):
                t, v = c.get("t"), c.find("m:v", NS)
                if t == "s":
                    val = shared[int(v.text)]
                elif t == "inlineStr":
                    val = "".join(x.text or "" for x in c.iter(f"{{{NS['m']}}}t"))
                elif t == "b":
                    val = "TRUE" if v is not None and v.text == "1" else "FALSE"
                elif v is None:
                    val = ""
                else:
                    val = v.text or ""
                    if t is None and re.fullmatch(r"-?\d+\.0+", val):
                        val = val.split(".")[0]  # 2025.0 -> 2025
                values[col_index(c.get("r"))] = val.strip()
            if values:
                rows.append([values.get(i, "") for i in range(max(values) + 1)])
        return rows


# Readable choices used in the Excel drop-down lists ("Label｜ラベル") -> codes used by the website.
CHOICES = {
    "category": {"Principal investigator": "pi", "Postdoctoral researcher": "postdoc", "Visiting researcher": "visit",
                 "PhD student": "phd", "Master's student": "master", "Undergraduate student": "ug", "Research student": "rs",
                 "Staff": "as", "Alumni": "alumni"},
    "role": {"Principal investigator": "pi", "Co-investigator": "co"},
    "type": {"JSPS KAKENHI": "kakenhi", "Government": "government", "International": "international",
             "Foundation / society": "foundation", "Industry": "industry", "Other": "other"},
    "active": {"Yes": "TRUE", "No": "FALSE"},
    "photo_consent": {"Yes": "TRUE", "No": "FALSE"},
}


def to_code(column: str, value: str) -> str:
    table = CHOICES.get(column)
    if not table or not value:
        return value
    english = value.split("｜")[0].strip()
    return table.get(english, value)


def xlsx_to_csv(name: str, transform=None) -> None:
    src, out = DATA / f"{name}.xlsx", GEN / f"{name}.csv"
    if not src.exists():
        return
    try:
        rows = read_xlsx(src, name)
    except (zipfile.BadZipFile, KeyError) as e:
        sys.exit(f"Could not read {src.name} / 読み込めません: {e}")
    # Vertical layout (one column per person): column A = field keys (hidden), B = label, C = example.
    if rows and rows[0] and rows[0][0] == "field":
        fields = [(i, r[0]) for i, r in enumerate(rows) if i > 0 and r and r[0]]   # rows without a key are section titles
        width = max(len(r) for r in rows)
        people = []
        for c in range(3, width):
            rec = [rows[i][c] if c < len(rows[i]) else "" for i, _ in fields]
            if any(rec):
                people.append(rec)
        rows = [[k for _, k in fields]] + people
    # Row 1 holds the column keys (hidden in Excel); row 2 the readable headings shown to people.
    header = rows[0]
    filled = [c for c in rows[1] if c] if len(rows) > 1 else []
    first = 2 if filled and all("\n" in c for c in filled) else 1
    body = [r + [""] * (len(header) - len(r)) for r in rows[first:] if any(r)]
    body = [[to_code(header[i], v) for i, v in enumerate(r[: len(header)])] for r in body]
    if transform:
        body = transform(header, body)
    buf = io.StringIO()
    csv.writer(buf, lineterminator="\n").writerows([header] + [r[: len(header)] for r in body])
    changed = write_if_changed(out, buf.getvalue())
    print(f"{'Updated  ' if changed else 'Unchanged'} data/generated/{out.name} ({len(body)} rows from {src.name})")


def news_rows(header, body):
    """news.xlsx: "Type" holds "Award｜受賞" -> tag + tag_ja; hidden rows are dropped."""
    k = header.index("tag")
    header.insert(k + 1, "tag_ja")
    a = header.index("active") if "active" in header else None
    out = []
    for r in body:
        if a is not None and r[a - (1 if a > k else 0)].upper() == "FALSE":
            continue
        en, _, ja = r[k].partition("｜")
        r[k:k + 1] = [en.strip(), (ja or en).strip()]
        out.append(r)
    return out


# ── 2. Publications: researchmap (papers) + Google Scholar export (conferences) ──
RESEARCHMAP_ID = "doanquangvan"          # https://researchmap.jp/doanquangvan
SCHOLAR_EXPORT = DATA / "scholar.csv"   # input: Google Scholar export (stays in data/)    # Google Scholar profile > select all > Export > CSV
PUBS_OUT = GEN / "publications.json"
CONF_RE = re.compile(
    r"conference|meeting|congress|symposium|workshop|abstract|proceedings|assembly|colloquium|"
    r"\bagu\b|\begu\b|\baogs\b|\bams\b|\bicuc\b|学会|大会|研究会|講演|シンポジウム", re.I)


def norm_title(t: str) -> str:
    return re.sub(r"[^0-9a-z぀-ヿ一-鿿]", "", (t or "").lower())


def fetch_researchmap() -> list[dict] | None:
    import urllib.request
    url = f"https://api.researchmap.jp/{RESEARCHMAP_ID}/published_papers?limit=1000"
    req = urllib.request.Request(url, headers={"User-Agent": "atmospheric-informatics-website-build"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            items = json.load(r).get("items", [])
    except Exception as e:  # offline, API down...
        print(f"Warning: could not reach researchmap ({e}); keeping the previous publications list.")
        return None
    kinds = {"scientific_journal": "journal", "international_conference_proceedings": "proceedings", "in_book": "chapter"}
    papers = []
    for it in items:
        if it.get("display") != "disclosed":
            continue
        title = it.get("paper_title") or {}
        ids = it.get("identifiers") or {}
        doi = (ids.get("doi") or [""])[0]
        link = f"https://doi.org/{doi}" if doi else next((s["@id"] for s in it.get("see_also") or [] if s.get("label") == "url"), "")
        sp, ep = it.get("starting_page") or "", it.get("ending_page") or ""
        papers.append({
            "type": kinds.get(it.get("published_paper_type"), "journal"),
            "date": it.get("publication_date") or "",
            "title": {"en": title.get("en") or title.get("ja") or "", "ja": title.get("ja") or title.get("en") or ""},
            "authors": {l: [a["name"] for a in (it.get("authors") or {}).get(l, [])] for l in ("en", "ja")},
            "venue": {l: (it.get("publication_name") or {}).get(l, "") for l in ("en", "ja")},
            "volume": it.get("volume") or "", "number": it.get("number") or "",
            "pages": f"{sp}–{ep}" if sp and ep and sp != ep else sp,
            "doi": doi, "url": link, "open_access": bool(it.get("rm:is_open_access")),
        })
    papers.sort(key=lambda p: p["date"], reverse=True)
    return papers


def read_scholar(known_titles: set[str]) -> list[dict]:
    """Conference items from a Google Scholar CSV export (journal papers come from researchmap)."""
    if not SCHOLAR_EXPORT.exists():
        return []
    rows = list(csv.DictReader(io.StringIO(SCHOLAR_EXPORT.read_text(encoding="utf-8-sig"))))
    confs, seen = [], set(known_titles)
    for r in rows:
        title, venue = (r.get("Title") or "").strip(), (r.get("Publication") or "").strip()
        key = norm_title(title)
        if not title or key in seen or not CONF_RE.search(venue):
            continue
        seen.add(key)
        authors = [a.strip() for a in re.split(r";| and ", r.get("Authors") or "") if a.strip()]
        confs.append({"type": "conference", "date": (r.get("Year") or "").strip(), "title": {"en": title, "ja": title},
                      "authors": {"en": authors, "ja": authors}, "venue": {"en": venue, "ja": venue},
                      "volume": "", "number": "", "pages": (r.get("Pages") or "").strip(), "doi": "", "url": "", "open_access": False})
    confs.sort(key=lambda p: p["date"], reverse=True)
    return confs


def build_publications() -> None:
    old = json.loads(PUBS_OUT.read_text(encoding="utf-8")) if PUBS_OUT.exists() else {}
    papers = fetch_researchmap()
    if papers is None:
        papers = old.get("papers", [])
    known = {norm_title(p["title"]["en"]) for p in papers} | {norm_title(p["title"]["ja"]) for p in papers}
    confs = read_scholar(known)
    out = {"source": {"papers": f"https://researchmap.jp/{RESEARCHMAP_ID}", "conferences": "Google Scholar export (data/scholar.csv)"},
           "papers": papers, "conferences": confs}
    changed = write_if_changed(PUBS_OUT, json.dumps(out, ensure_ascii=False, indent=1) + "\n")
    print(f"{'Updated  ' if changed else 'Unchanged'} data/generated/{PUBS_OUT.name} ({len(papers)} papers from researchmap, "
          f"{len(confs)} conference items from {'scholar.csv' if SCHOLAR_EXPORT.exists() else 'none (data/scholar.csv not found)'})")


# ── 3. Shrink large images for the web (macOS `sips`, or Pillow elsewhere, e.g. GitHub Actions) ──
# Longest side in pixels per folder. Images above the limit are resized in place.
# Kept deliberately small: enough for the web, not for re-use (privacy of the people in the photos).
IMAGE_LIMITS = {"assets/gallery": 1024, "assets/photos": 400, "assets/research": 1280}
THUMB_SIZE = 480   # gallery thumbnails shown on the page (assets/gallery/thumbs/)
JPEG_QUALITY = 80


def image_backend():
    import shutil
    if shutil.which("sips"):
        return "sips"
    try:
        import PIL  # noqa: F401
        return "pil"
    except ImportError:
        return None


def img_size(f: Path, backend: str):
    import subprocess
    if backend == "sips":
        out = subprocess.run(["sips", "-g", "pixelWidth", "-g", "pixelHeight", str(f)], capture_output=True, text=True).stdout
        dims = [int(x) for x in re.findall(r"pixel(?:Width|Height): (\d+)", out)]
        return max(dims) if dims else None
    from PIL import Image
    with Image.open(f) as im:
        return max(im.size)


def img_write(src: Path, dst: Path, limit: int, quality: int, backend: str) -> None:
    """Resize so the longest side <= limit and write JPEG (or the source format) to dst."""
    import subprocess
    if backend == "sips":
        cmd = ["sips", "-Z", str(limit)]
        if dst.suffix.lower() in {".jpg", ".jpeg"}:
            cmd += ["-s", "format", "jpeg", "-s", "formatOptions", str(quality)]
        subprocess.run(cmd + [str(src), "--out", str(dst)], capture_output=True)
        return
    from PIL import Image, ImageOps
    with Image.open(src) as im:
        im = ImageOps.exif_transpose(im)            # apply camera rotation; EXIF is not written back
        im.thumbnail((limit, limit))
        if dst.suffix.lower() in {".jpg", ".jpeg"}:
            im.convert("RGB").save(dst, "JPEG", quality=quality, optimize=True)
        else:
            im.save(dst)


def strip_metadata(path: Path) -> bool:
    """Remove EXIF/XMP/IPTC (camera, date, GPS ...) from a JPEG. Rotates the pixels first if needed."""
    import subprocess
    data = path.read_bytes()
    if data[:2] != b"\xff\xd8":
        return False
    if image_backend() == "sips":
        out = subprocess.run(["sips", "-g", "orientation", str(path)], capture_output=True, text=True).stdout
        m = re.search(r"orientation: (\d)", out)
        rotate = {"3": "180", "6": "90", "8": "270"}.get(m.group(1) if m else "")
        if rotate:  # bake the rotation into the pixels before the orientation tag disappears
            subprocess.run(["sips", "-r", rotate, str(path)], capture_output=True)
            data = path.read_bytes()
    elif image_backend() == "pil" and b"Exif" in data[:65536]:
        from PIL import Image, ImageOps
        with Image.open(path) as im:
            if im.getexif().get(0x0112, 1) != 1:   # rotated by the camera: bake it in first
                ImageOps.exif_transpose(im).convert("RGB").save(path, "JPEG", quality=JPEG_QUALITY, optimize=True)
                data = path.read_bytes()
    keep, i, changed = [data[:2]], 2, False
    while i + 4 <= len(data) and data[i] == 0xFF:
        marker = data[i + 1]
        if marker == 0xDA:                      # start of scan: the rest is image data
            break
        size = int.from_bytes(data[i + 2:i + 4], "big")
        segment = data[i:i + 2 + size]
        if marker in (0xE1, 0xED) or (0xE2 <= marker <= 0xEF and not segment[4:15].startswith(b"ICC_PROFILE")):
            changed = True                      # APP1 Exif/XMP, APP13 IPTC, other APPn (keep the colour profile)
        else:
            keep.append(segment)
        i += 2 + size
    if changed:
        path.write_bytes(b"".join(keep) + data[i:])
    return changed


def optimize_images() -> None:
    backend = image_backend()
    if not backend:
        print("Note: images not optimised (needs macOS sips or `pip install pillow`).")
        return
    done = []
    for folder, limit in IMAGE_LIMITS.items():
        d = ROOT / folder
        if not d.is_dir():
            continue
        for f in sorted(d.iterdir()):
            if not f.is_file() or f.suffix.lower() not in {".jpg", ".jpeg", ".png", ".webp"}:
                continue
            size = img_size(f, backend)
            if not size or size <= limit:
                continue
            before = f.stat().st_size
            img_write(f, f, limit, JPEG_QUALITY, backend)
            done.append(f"{f.relative_to(ROOT)} {size}px -> {limit}px, {before // 1024} KB -> {f.stat().st_size // 1024} KB")
    # Gallery thumbnails: the page shows these; the full image opens on click.
    gal, thumbs = ROOT / "assets" / "gallery", ROOT / "assets" / "gallery" / "thumbs"
    if gal.is_dir():
        thumbs.mkdir(exist_ok=True)
        for f in sorted(gal.iterdir()):
            if f.is_file() and f.suffix.lower() in {".jpg", ".jpeg", ".webp"}:
                t = thumbs / f.name
                if not t.exists() or t.stat().st_mtime < f.stat().st_mtime:
                    img_write(f, t, THUMB_SIZE, 75, backend)
                    done.append(f"{t.relative_to(ROOT)} (thumbnail, {t.stat().st_size // 1024} KB)")
        for t in thumbs.iterdir():   # drop thumbnails whose photo was removed
            if not (gal / t.name).exists():
                t.unlink()
    stripped = []
    for folder in IMAGE_LIMITS:
        for f in sorted((ROOT / folder).rglob("*")):
            if f.is_file() and f.suffix.lower() in {".jpg", ".jpeg"} and strip_metadata(f):
                stripped.append(str(f.relative_to(ROOT)))
    for line in done:
        print(f"Resized   {line}")
    for line in stripped:
        print(f"Removed metadata (camera, date, location) from {line}")
    big_png = [f for folder in IMAGE_LIMITS for f in (ROOT / folder).glob("*.png") if f.stat().st_size > 600_000]
    for f in big_png:
        print(f"Tip: {f.relative_to(ROOT)} is {f.stat().st_size // 1024} KB; a .jpg would be much smaller for photos.")


# ── Gallery: photos dropped into assets/gallery/ + one row each in data/gallery.xlsx ──
GALLERY_DIR = ROOT / "assets" / "gallery"


def prepare_gallery() -> None:
    """Convert iPhone .heic / .png photos to .jpg, then build data/generated/gallery.csv from gallery.xlsx."""
    backend = image_backend()
    if GALLERY_DIR.is_dir() and backend:
        for f in sorted(GALLERY_DIR.iterdir()):
            if f.suffix.lower() in {".heic", ".heif", ".png"}:
                if backend == "pil" and f.suffix.lower() in {".heic", ".heif"}:
                    print(f"Note: {f.name} is HEIC; convert it on a Mac (preview-site.command) or export it as .jpg.")
                    continue
                jpg = f.with_suffix(".jpg")
                try:
                    img_write(f, jpg, 100000, JPEG_QUALITY, backend)
                except Exception as e:
                    print(f"Could not convert {f.name}: {e}")
                    continue
                if jpg.exists():
                    f.unlink()
                    print(f"Converted {f.relative_to(ROOT)} -> {jpg.name}")
    listed = set()

    def normalise(header, body):
        if "photo" not in header:
            return body
        k = header.index("photo")
        for r in body:
            name = r[k].strip()
            if not name:
                continue
            if "/" not in name:                      # file name only -> assets/gallery/<name>
                name = f"assets/gallery/{name}"
            stem = Path(name)
            if stem.suffix.lower() in {".heic", ".heif", ".png"} and (ROOT / stem.with_suffix(".jpg")).exists():
                name = str(stem.with_suffix(".jpg"))
            r[k] = name
            listed.add(Path(name).name)
            if not (ROOT / name).exists():
                print(f"Warning: {name} is listed in gallery.xlsx but the file is missing (it will not be shown).")
        # Only rows whose photo exists go to the website, so the page never probes files itself.
        return [r for r in body if r[k].strip() and (ROOT / r[k]).exists()]

    xlsx_to_csv("gallery", normalise)
    if GALLERY_DIR.is_dir():
        for f in sorted(GALLERY_DIR.iterdir()):
            if f.suffix.lower() in {".jpg", ".jpeg", ".webp"} and f.name not in listed:
                print(f"Note: {f.relative_to(ROOT)} is not in gallery.xlsx yet; add a row to show it.")


# ── 4. Bundle data for double-click (file://) viewing ──────────────────────
def build_offline() -> None:
    bundle = {}
    for f in sorted(list(DATA.iterdir()) + list(GEN.iterdir())):
        if f.is_file() and f.suffix in {".csv", ".md", ".json"} and f.name != "README.md":
            bundle[f.relative_to(ROOT).as_posix()] = f.read_text(encoding="utf-8-sig")  # drop BOM like fetch() does
    js = (
        "// GENERATED by scripts/build-offline.py. Do not edit. / 自動生成ファイル（直接編集しないでください）\n"
        "window.OFFLINE_DATA = " + json.dumps(bundle, ensure_ascii=False, indent=1) + ";\n"
    )
    changed = write_if_changed(GEN / "offline.js", js)
    print(f"{'Updated  ' if changed else 'Unchanged'} data/generated/offline.js ({len(bundle)} files)")


if __name__ == "__main__":
    for name in ("members", "projects"):
        xlsx_to_csv(name)
    xlsx_to_csv("news", news_rows)
    build_publications()
    prepare_gallery()
    optimize_images()
    build_offline()

import os
import time
import random
from urllib.parse import urljoin, urlparse
import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from pathlib import Path
import mimetypes

USER_AGENT = "Mozilla/5.0 (compatible; MehromahBot/1.0; +https://yourdomain.example/)"
HEADERS = {"User-Agent": USER_AGENT}

# ---------- تابع‌های اصلی ----------

def fetch_text(url, timeout=15):
    try:
        r = requests.get(url, headers=HEADERS, timeout=timeout)
        r.raise_for_status()
        r.encoding = r.apparent_encoding
        return r.text
    except Exception as e:
        print("Error fetching:", url, e)
        return None

def extract_from_html(html, base_url):
    soup = BeautifulSoup(html, "lxml")

    # ---------- استخراج برچسب‌ها ----------
    tags = set()
    meta_keywords = soup.find("meta", attrs={"name": "keywords"})
    if meta_keywords and meta_keywords.get("content"):
        tags.update([t.strip() for t in meta_keywords.get("content").split(",") if t.strip()])
    meta_tags = soup.find_all("meta", attrs={"property":"article:tag"})
    for mt in meta_tags:
        if mt.get("content"):
            tags.add(mt.get("content").strip())
    a_tags = soup.find_all(["a", "span"], class_=["tag", "category"])
    for t in a_tags:
        text = t.get_text(strip=True)
        if text:
            tags.add(text)
    tags_str = ", ".join(tags) if tags else None

    # ---------- استخراج بقیه محتوا ----------
    def get_meta(prop):
        tag = soup.find("meta", property=prop) or soup.find("meta", attrs={"name": prop})
        return tag["content"].strip() if tag and tag.get("content") else None

    title = get_meta("og:title") or get_meta("twitter:title") or (soup.title.string.strip() if soup.title else None)
    description = get_meta("og:description") or get_meta("description") or get_meta("twitter:description")
    img_url = get_meta("og:image") or get_meta("twitter:image")
    if img_url:
        img_url = urljoin(base_url, img_url)

    article_tag = soup.find("article")
    if article_tag:
        article_text = article_tag.get_text(separator="\n", strip=True)
    else:
        candidates = soup.find_all(["div", "main"], recursive=True)
        best = None
        best_len = 0
        for c in candidates:
            text = c.get_text(" ", strip=True)
            ln = len(text)
            if ln > best_len:
                best_len = ln
                best = text
        article_text = best.strip() if best else None

    if article_text:
        article_text = "\n".join([line for line in article_text.splitlines() if "ad" not in line.lower()])

    return {
        "title": title,
        "description": description,
        "article_text": article_text,
        "image_url": img_url,
        "tags": tags_str
    }

def save_article_to_word(article_text, title, out_dir, index):
    safe_title = "".join(c if c.isalnum() or c in "._- " else "_" for c in title or f"article_{index}")
    filename = os.path.join(out_dir, f"{index:03d}_{safe_title}.docx")
    doc = Document()
    doc.add_heading(title or f"No Title {index}", level=1)

    # راست‌چین واقعی برای کل متن
    style = doc.styles['Normal']
    style.font.name = 'Arial'
    style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
    style.font.size = Pt(12)
    para = doc.add_paragraph(article_text or "")
    para.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT

    doc.save(filename)
    return filename

def download_image(img_url, out_dir):
    if not img_url:
        return None
    try:
        r = requests.get(img_url, headers=HEADERS, stream=True, timeout=15)
        r.raise_for_status()
        content_type = r.headers.get('Content-Type', '')
        ext = mimetypes.guess_extension(content_type.split(';')[0].strip())
        if not ext:
            ext = '.jpg'
        filename = os.path.basename(urlparse(img_url).path)
        if not os.path.splitext(filename)[1]:
            filename += ext
        safe_name = "".join(c if c.isalnum() or c in "._-" else "_" for c in filename)
        local_path = os.path.join(out_dir, safe_name)
        base, ext2 = os.path.splitext(local_path)
        counter = 1
        while os.path.exists(local_path):
            local_path = f"{base}_{counter}{ext2}"
            counter += 1
        with open(local_path, "wb") as f:
            for chunk in r.iter_content(1024):
                f.write(chunk)
        return local_path
    except Exception as e:
        print("Error downloading image:", e)
        return None

# ---------- اجرای اصلی ----------

def interactive_scraper():
    print("===== Final Scraper: Separate Runs + Full Fixes =====")
    print("هر لینک یا گروه لینک یک Run جدا می‌سازد.")
    print("URL ha ro vared kon (yek khat = yek URL). Khat khali baraye payan.")
    urls = []
    while True:
        u = input("URL > ").strip()
        if u == "":
            break
        urls.append(u)

    if not urls:
        print("هیچ لینکی وارد نشده. خروجی.")
        return

    dl_images = input("Ax ha ro download konim? (y/n) > ").strip().lower() == "y"

    desktop = Path.home() / "Desktop"
    main_dir = desktop / "Scraper_Outputs"
    os.makedirs(main_dir, exist_ok=True)
    existing = [d.name for d in main_dir.iterdir() if d.is_dir() and d.name.startswith("Run_")]
    run_number = len(existing) + 1
    run_dir = main_dir / f"Run_{run_number}"
    os.makedirs(run_dir, exist_ok=True)

    word_dir = run_dir / "Word"
    os.makedirs(word_dir, exist_ok=True)
    images_dir = run_dir / "Images" if dl_images else None
    if dl_images:
        os.makedirs(images_dir, exist_ok=True)

    out_xlsx = run_dir / "output.xlsx"

    try:
        dmin = float(input("Min delay between requests (seconds, default 1.0) > ").strip() or 1.0)
        dmax = float(input("Max delay between requests (seconds, default 2.0) > ").strip() or 2.0)
    except:
        dmin, dmax = 1.0, 2.0

    rows = []
    for idx, url in enumerate(urls, 1):
        print(f"[{idx}/{len(urls)}] Processing: {url}")
        html = fetch_text(url)
        if not html:
            print(" -> Unable to fetch, skip.")
            continue
        data = extract_from_html(html, url)

        if dl_images and data.get("image_url"):
            download_image(data.get("image_url"), images_dir)

        word_file = save_article_to_word(data.get("article_text"), data.get("title"), word_dir, idx)

        row = {
            "title": data.get("title"),
            "description": data.get("description"),
            "article_file": str(word_file),
            "image_url": data.get("image_url"),
            "tags": data.get("tags")
        }
        rows.append(row)

        time.sleep(random.uniform(dmin, dmax))

    df = pd.DataFrame(rows)

    try:
        with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
            df.to_excel(writer, index=False)
            ws = writer.sheets['Sheet1']
            for col_cells in ws.columns:
                for cell in col_cells:
                    cell.alignment = Alignment(wrap_text=True)
                    cell.font = Font(name="Arial")
            for i, col in enumerate(df.columns, 1):
                max_length = max(df[col].astype(str).map(len).max(), len(col)) + 2
                ws.column_dimensions[get_column_letter(i)].width = min(max_length, 50)
        print("Khorooji Excel sakhte shod:", out_xlsx)
        print(f"Word files dar: {word_dir}")
        print(f"Run folder: {run_dir}")
    except Exception as e:
        print("Error saving Excel:", e)
        csv_name = run_dir / "output.csv"
        df.to_csv(csv_name, index=False, encoding="utf-8-sig")
        print("CSV saved instead:", csv_name)

    print("Done. Rows collected:", len(rows))

if __name__ == "__main__":
    interactive_scraper()

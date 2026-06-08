#!/usr/bin/env python3
# man.py (или как ты назовёшь файл)
#
# Извлекает из .docx (мужская коллекция) данные и картинки в структуру:
#   output/products/<PART_NO>.<ext>
#   output/colors/<PART_NO>.<ext>
#   output/manifest.json
#   output/manifest.csv
#
# Ожидаемая таблица: Ali Link | Picture | Part No. | Size | Material | Color
# Поддерживает заголовки Tops/Bottoms (ищет по тексту в параграфах над таблицами).
#
# Запуск:
#   python man.py path/to/mens.docx

import csv
import json
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

# Part No. в твоём примере: LU-ME-TOP001, LU-LE-BO001 и т.п.
# Достаточно универсально: любая строка с дефисами и буквами/цифрами.
PART_RE = re.compile(r"\b[A-Z0-9]{2,}(?:-[A-Z0-9]{2,})+\b", re.IGNORECASE)

# URL из текста ячейки (в Word бывает, что URL разбит на куски — но часто всё же есть как текст)
URL_RE = re.compile(r'https?://[^\s<>"]+', re.IGNORECASE)

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "rels": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def ensure_dir(p: Path):
    p.mkdir(parents=True, exist_ok=True)


def norm_header(s: str) -> str:
    s = (s or "").strip().lower()
    s = re.sub(r"\s+", " ", s)
    return s


def cell_text(tc: ET.Element) -> str:
    texts = []
    for t in tc.findall(".//w:t", NS):
        if t.text:
            texts.append(t.text)
    return "".join(texts).strip()


def cell_embed_ids(tc: ET.Element):
    ids = []
    if tc is None:
        return ids
    for blip in tc.findall(".//a:blip", NS):
        rid = blip.attrib.get(f"{{{NS['r']}}}embed")
        if rid:
            ids.append(rid)
    return ids


def load_rels_map(z: zipfile.ZipFile):
    rels_xml = z.read("word/_rels/document.xml.rels")
    root = ET.fromstring(rels_xml)
    out = {}
    for rel in root.findall(".//rels:Relationship", NS):
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rid and target:
            out[rid] = target
    return out


def copy_media_file(z: zipfile.ZipFile, media_target: str, dst_path: Path):
    media_target = (media_target or "").replace("\\", "/")
    if media_target.startswith("../"):
        media_target = media_target[3:]

    # normalize to media/...
    if "media/" in media_target and not media_target.startswith("media/"):
        media_target = "media/" + media_target.split("media/", 1)[-1]
    if not media_target.startswith("media/"):
        media_target = "media/" + media_target.lstrip("/")

    src_in_zip = "word/" + media_target
    with z.open(src_in_zip) as src, open(dst_path, "wb") as out:
        shutil.copyfileobj(src, out)


def safe_part_filename(part_no: str) -> str:
    return re.sub(r"[^A-Za-z0-9\-]+", "_", (part_no or "").strip())


def detect_columns_from_header_row(tr: ET.Element):
    tcs = tr.findall("./w:tc", NS)
    headers = [norm_header(cell_text(tc)) for tc in tcs]

    def find_any(keys):
        for i, h in enumerate(headers):
            for k in keys:
                if k in h:
                    return i
        return None

    ali = find_any(["ali link", "alibaba", "link", "url"])
    pic = find_any(["picture", "photo", "image"])
    part = find_any(["part no", "part#", "part number", "part"])
    size = find_any(["size"])
    material = find_any(["material", "fabric"])
    color = find_any(["color", "colour", "colors", "colours"])

    if pic is None or part is None or color is None:
        return None

    return {
        "ali": ali,
        "picture": pic,
        "part": part,
        "size": size,
        "material": material,
        "color": color,
    }


def guess_section_title_from_text(text: str):
    t = (text or "").strip()
    if not t:
        return None
    low = t.lower()
    if "tops" in low:
        return "Brand men's clothing-Tops"
    if "bottoms" in low:
        return "Brand men's clothing-Bottoms"
    if "men" in low and "clothing" in low:
        return t
    return None


def iter_block_elements(root: ET.Element):
    body = root.find(".//w:body", NS)
    if body is None:
        return
    for child in list(body):
        if child.tag.endswith("}p") or child.tag.endswith("}tbl"):
            yield child


def extract_first_url(text: str) -> str:
    # fallback: даже если regex не нашёл, попробуем по токенам
    m = URL_RE.search(text or "")
    if m:
        return m.group(0)
    for tok in (text or "").split():
        if tok.startswith("http://") or tok.startswith("https://"):
            return tok.strip()
    return ""


def extract(docx_path: Path, out_dir: Path):
    products_dir = out_dir / "products"
    colors_dir = out_dir / "colors"
    ensure_dir(products_dir)
    ensure_dir(colors_dir)

    manifest = []

    with zipfile.ZipFile(docx_path, "r") as z:
        rels = load_rels_map(z)
        doc_xml = z.read("word/document.xml")
        root = ET.fromstring(doc_xml)

        current_group = ""

        for block in iter_block_elements(root):
            # Paragraph: can contain section headers (Tops/Bottoms)
            if block.tag.endswith("}p"):
                txt = "".join([t.text or "" for t in block.findall(".//w:t", NS)]).strip()
                sec = guess_section_title_from_text(txt)
                if sec:
                    current_group = sec
                continue

            # Table
            if not block.tag.endswith("}tbl"):
                continue

            tbl = block
            rows = tbl.findall(".//w:tr", NS)
            if not rows:
                continue

            colmap = None
            for tr in rows[:10]:
                m = detect_columns_from_header_row(tr)
                if m:
                    colmap = m
                    break

            # Fallback to screenshot layout:
            # Ali Link | Picture | Part No. | Size | Material | Color
            if colmap is None:
                colmap = {"ali": 0, "picture": 1, "part": 2, "size": 3, "material": 4, "color": 5}

            for tr in rows:
                tcs = tr.findall("./w:tc", NS)
                if not tcs:
                    continue

                def get_tc(i):
                    return tcs[i] if (i is not None and 0 <= i < len(tcs)) else None

                part_tc = get_tc(colmap.get("part"))
                if part_tc is None:
                    continue

                part_txt = cell_text(part_tc)
                pm = PART_RE.search(part_txt)
                if not pm:
                    continue

                part_no = pm.group(0).upper()
                safe_part = safe_part_filename(part_no)

                ali_link = ""
                ali_tc = get_tc(colmap.get("ali"))
                if ali_tc is not None:
                    ali_link = extract_first_url(cell_text(ali_tc))

                size = ""
                size_tc = get_tc(colmap.get("size"))
                if size_tc is not None:
                    size = cell_text(size_tc)

                material = ""
                mat_tc = get_tc(colmap.get("material"))
                if mat_tc is not None:
                    material = cell_text(mat_tc)

                pic_tc = get_tc(colmap.get("picture"))
                col_tc = get_tc(colmap.get("color"))

                pic_ids = cell_embed_ids(pic_tc)
                col_ids = cell_embed_ids(col_tc)

                product_file = ""
                color_file = ""

                if pic_ids:
                    rid = pic_ids[0]
                    target = rels.get(rid)
                    if target:
                        ext = Path(target).suffix or ".png"
                        product_file = f"{safe_part}{ext}"
                        copy_media_file(z, target, products_dir / product_file)

                if col_ids:
                    rid = col_ids[0]
                    target = rels.get(rid)
                    if target:
                        ext = Path(target).suffix or ".png"
                        color_file = f"{safe_part}{ext}"
                        copy_media_file(z, target, colors_dir / color_file)

                manifest.append({
                    "part_no": part_no,
                    "model_group": current_group,
                    "ali_link": ali_link,
                    "size": size,
                    "material": material,
                    "product_image_file": product_file,
                    "color_image_file": color_file,
                    "source": docx_path.name,
                })

    # Deduplicate by part_no: keep first, fill blanks from later
    by_part = {}
    for r in manifest:
        p = r["part_no"]
        if p not in by_part:
            by_part[p] = r
            continue
        cur = by_part[p]
        for k in ["model_group", "ali_link", "size", "material", "product_image_file", "color_image_file"]:
            if (not cur.get(k)) and r.get(k):
                cur[k] = r[k]

    final = list(by_part.values())
    final.sort(key=lambda x: x.get("part_no", ""))

    ensure_dir(out_dir)
    with open(out_dir / "manifest.json", "w", encoding="utf-8") as f:
        json.dump(final, f, ensure_ascii=False, indent=2)

    with open(out_dir / "manifest.csv", "w", encoding="utf-8", newline="") as f:
        fieldnames = [
            "part_no",
            "model_group",
            "ali_link",
            "size",
            "material",
            "product_image_file",
            "color_image_file",
            "source",
        ]
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(final)

    return final


def main():
    if len(sys.argv) < 2:
        print("Usage: python man.py path/to/mens.docx")
        sys.exit(2)

    docx_path = Path(sys.argv[1]).expanduser().resolve()
    if not docx_path.exists():
        print(f"File not found: {docx_path}")
        sys.exit(1)

    out_dir = Path("output").resolve()
    rows = extract(docx_path, out_dir)

    total = len(rows)
    have_prod = sum(1 for r in rows if r.get("product_image_file"))
    have_col = sum(1 for r in rows if r.get("color_image_file"))

    print("Done.")
    print(f"Items: {total}")
    print(f"Product images saved: {have_prod}/{total} -> {out_dir / 'products'}")
    print(f"Color images saved:   {have_col}/{total} -> {out_dir / 'colors'}")
    print(f"Manifest: {out_dir / 'manifest.json'} and {out_dir / 'manifest.csv'}")


if __name__ == "__main__":
    main()

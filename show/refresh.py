"""Refresh the standalone show from the PDF and PPTX exports of the same Google deck."""
import argparse
import base64
import hashlib
import io
import json
import os
import posixpath
import re
import sys
import tempfile
import urllib.request
import urllib.error
import time
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ID = "1rluvHB69_1N-na8Fw8O3KBktu8vde6jd013Fb6hTAYY"
BASE = f"https://docs.google.com/presentation/d/{ID}/export/"
NS = {"p":"http://schemas.openxmlformats.org/presentationml/2006/main",
      "a":"http://schemas.openxmlformats.org/drawingml/2006/main",
      "r":"http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
R = "{" + NS["r"] + "}"


def fetch(url, label):
    for attempt in range(1, 4):
        print(f"Загрузка: {label} (попытка {attempt}/3)…", flush=True)
        try:
            with urllib.request.urlopen(url, timeout=90) as response:
                return response.read()
        except urllib.error.HTTPError as error:
            if error.code not in (408, 429, 500, 502, 503, 504) or attempt == 3:
                raise ValueError(f"{label}: Google вернул HTTP {error.code}.") from error
        except (TimeoutError, urllib.error.URLError) as error:
            if attempt == 3:
                raise ValueError(f"{label}: после трёх попыток загрузка не завершилась ({error}).") from error
        time.sleep(2 * attempt)


def rels(z, part):
    folder, name = posixpath.split(part)
    relpart = posixpath.join(folder, "_rels", name + ".rels")
    if relpart not in z.namelist():
        return {}
    return {e.get("Id"): (e.get("Target") if e.get("TargetMode") == "External"
            else posixpath.normpath(posixpath.join(folder, e.get("Target"))).lstrip("/"))
            for e in ET.fromstring(z.read(relpart))}


def is_mp4(data):
    return len(data) > 12 and data[4:8] == b"ftyp"


def media_for(z):
    part = "ppt/presentation.xml"
    pres = ET.fromstring(z.read(part))
    size = pres.find("p:sldSz", NS)
    width, height = int(size.get("cx")), int(size.get("cy"))
    ids = rels(z, part)
    assets, pages, skip = {}, [], set(json.loads((ROOT/"show/skip.json").read_text("utf-8")))
    for item in pres.findall("p:sldIdLst/p:sldId", NS):
        slide = ids[item.get(R+"id")]
        xml = ET.fromstring(z.read(slide))
        if xml.get("show") == "0":
            raise ValueError("Перед сборкой уберите скрытие слайдов: порядок PDF должен совпадать с PPTX.")
        links = rels(z, slide)
        placements = []
        pages.append(placements)
        top_level = list(xml.find("p:cSld/p:spTree", NS))
        for pic in xml.findall(".//p:pic", NS):
            prop = pic.find("p:nvPicPr/p:cNvPr", NS)
            link = prop.find("a:hlinkClick", NS)
            url = links.get(link.get(R+"id"), "") if link is not None else ""
            title = prop.get("title", "")
            blip = pic.find("p:blipFill/a:blip", NS)
            target = links.get(blip.get(R+"embed"), "") if blip is not None else ""
            drive = re.match(r"https?://drive\.google\.com/file/d/([\w-]+)/", url)
            video = pic.find(".//a:videoFile", NS)
            if drive and (title.lower().endswith(".mp4") or not title):
                fid = drive[1]
                if fid in skip:
                    print(f"Слайд {len(pages)}: пропуск по списку — {title}")
                    continue
                local = ROOT/"media"/(fid+".mp4")
                if not local.is_file() and title and Path(title).name == title:
                    local = ROOT/"media"/title
                data = local.read_bytes() if local.is_file() else fetch(
                    f"https://drive.usercontent.google.com/download?id={fid}&export=download&confirm=t",
                    f"MP4 со слайда {len(pages)}")
                if not is_mp4(data):
                    raise ValueError(f"Слайд {len(pages)}: скачайте MP4 в media/{fid}.mp4 и повторите сборку.")
                mime = "video/mp4"
            elif video is not None:
                source = links.get(video.get(R+"link"), "")
                if source not in z.namelist() or not is_mp4(data := z.read(source)):
                    raise ValueError(f"Слайд {len(pages)}: нужен встроенный MP4 или ролик из Drive.")
                mime = "video/mp4"
            elif target.lower().endswith(".gif"):
                data, mime = z.read(target), "image/gif"
            else:
                continue
            if pic not in top_level:
                raise ValueError(f"Слайд {len(pages)}: разгруппируйте медиа перед сборкой.")
            tr = pic.find("p:spPr/a:xfrm", NS)
            off, ext = tr.find("a:off", NS), tr.find("a:ext", NS)
            key = hashlib.sha256(data).hexdigest()
            if key not in assets:
                assets[key] = dict(mime=mime, data=base64.b64encode(data).decode())
            placements.append(dict(asset=key, left=int(off.get("x"))/width,
                top=int(off.get("y"))/height, width=int(ext.get("cx"))/width,
                height=int(ext.get("cy"))/height, rotation=int(tr.get("rot","0"))/60000))
    return dict(pages=pages, assets=assets)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--pdf", type=Path)
    parser.add_argument("--pptx", type=Path)
    args = parser.parse_args()
    pdf = args.pdf.read_bytes() if args.pdf else fetch(BASE+"pdf", "PDF из Google Slides")
    pptx = args.pptx.read_bytes() if args.pptx else fetch(BASE+"pptx", "PPTX из Google Slides")
    if not pdf.startswith(b"%PDF-") or b"%%EOF" not in pdf[-1024:]:
        raise ValueError("Не удалось получить полный PDF.")
    with zipfile.ZipFile(io.BytesIO(pptx)) as z:
        media = media_for(z)
    output = ROOT/"Защита.html"
    previous = output.read_text(encoding="utf-8")
    template = (ROOT/"show/commission.template.html").read_text("utf-8")
    for marker, tag in [("LIBRARY","pdfLibrary"), ("WORKER","pdfWorker"), ("LICENSE","license")]:
        template = template.replace("@@"+marker+"@@", re.search(
            rf'<script id="{tag}"[^>]*>(.*?)</script>', previous, re.S)[1])
    config = dict(id=ID, snapshotAt=datetime.now(timezone.utc).isoformat())
    for marker, value in [("PDF",base64.b64encode(pdf).decode()), ("MEDIA",json.dumps(media)),
                          ("CONFIG",json.dumps(config)), ("PLAYER",(ROOT/"show/player.js").read_text("utf-8"))]:
        template = template.replace("@@"+marker+"@@",value)
    with tempfile.NamedTemporaryFile(dir=ROOT, delete=False, mode="w", encoding="utf-8") as tmp:
        tmp.write(template)
    os.replace(tmp.name,output)
    print(f"Готово: {len(media['pages'])} слайдов, встроенных медиафайлов: {len(media['assets'])}.")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        sys.exit(f"Сборка остановлена: {error}")

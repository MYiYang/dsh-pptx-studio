"""Assemble raster pages into a PDF, standard library only.

The default PDF from ``pptx_studio_export(format: 'pdf')`` is an image PDF:
每页一张图，包进 ``/XObject /DCTDecode``。它和画布所见一致，且不需要
LibreOffice、不需要浏览器、不需要 reportlab —— 三平台同一份代码。

Vector PDF（文字可选中）走 LibreOffice 那条可选引擎路径，不在这里做。

CLI
---
    python pdf_from_images.py <deck.json> <out.pdf> --images <dir>
        [--pages 1,3] [--title "..."]
    python pdf_from_images.py <deck.json> <out.pdf> --files a.jpg,b.jpg

Prints one JSON line on stdout.
"""
import json
import os
import sys
import time

JPEG_SOF = set(range(0xC0, 0xD0)) - {0xC4, 0xC8, 0xCC}
DEFAULT_SIZE = {"w": 13.333, "h": 7.5}


def jpeg_size(data):
    """Read (width, height) out of a JPEG without Pillow."""
    if len(data) < 4 or data[0:2] != b"\xff\xd8":
        raise ValueError("不是 JPEG 数据")
    index = 2
    while index + 9 < len(data):
        if data[index] != 0xFF:
            index += 1
            continue
        marker = data[index + 1]
        if marker in (0xD8, 0xD9):
            index += 2
            continue
        length = int.from_bytes(data[index + 2:index + 4], "big")
        if marker in JPEG_SOF:
            height = int.from_bytes(data[index + 5:index + 7], "big")
            width = int.from_bytes(data[index + 7:index + 9], "big")
            return width, height
        index += 2 + length
    raise ValueError("JPEG 里找不到 SOF 段")


def as_jpeg(path):
    """Return JPEG bytes for ``path``; PNG and friends go through Pillow when available."""
    with open(path, "rb") as handle:
        data = handle.read()
    if data[0:2] == b"\xff\xd8":
        return data
    try:
        from PIL import Image
        import io
    except Exception as exc:  # noqa: BLE001
        raise ValueError("图片不是 JPEG 且 Pillow 不可用：%s（%s）" % (os.path.basename(path), exc))
    with Image.open(io.BytesIO(data)) as image:
        buffer = io.BytesIO()
        image.convert("RGB").save(buffer, format="JPEG", quality=90, optimize=True)
        return buffer.getvalue()


def collect(images_dir, files, pages):
    """Pick the image files to assemble, in page order."""
    if files:
        picked = [one.strip() for one in files.split(",") if one.strip()]
    else:
        picked = sorted(
            os.path.join(images_dir, name)
            for name in os.listdir(images_dir)
            if os.path.splitext(name)[1].lower() in (".jpg", ".jpeg", ".png")
        )
    if pages and pages.strip().lower() != "all":
        wanted = set()
        for chunk in pages.split(","):
            chunk = chunk.strip()
            if chunk == "":
                continue
            if "-" in chunk:
                head, _, tail = chunk.partition("-")
                try:
                    wanted.update(range(int(head), int(tail) + 1))
                except ValueError:
                    continue
            else:
                try:
                    wanted.add(int(chunk))
                except ValueError:
                    continue
        picked = [path for index, path in enumerate(picked, start=1) if index in wanted]
    return picked


def build_pdf(image_paths, page_width_pt, page_height_pt, title=""):
    """Write an image PDF and return its bytes."""
    objects = []  # list of (bytes) in 1-based order

    def add(payload):
        objects.append(payload)
        return len(objects)

    catalog = add(b"")  # placeholder, filled after page ids are known
    pages_root = add(b"")
    page_ids = []
    for path in image_paths:
        data = as_jpeg(path)
        width, height = jpeg_size(data)
        image_obj = add(
            b"<< /Type /XObject /Subtype /Image /Width %d /Height %d /ColorSpace /DeviceRGB "
            b"/BitsPerComponent 8 /Filter /DCTDecode /Length %d >>\nstream\n" % (width, height, len(data))
            + data
            + b"\nendstream"
        )
        content = b"q %f 0 0 %f 0 0 cm /Im0 Do Q" % (page_width_pt, page_height_pt)
        content_obj = add(
            b"<< /Length %d >>\nstream\n" % len(content) + content + b"\nendstream"
        )
        page_obj = add(
            b"<< /Type /Page /Parent %d 0 R /MediaBox [0 0 %f %f] "
            b"/Resources << /XObject << /Im0 %d 0 R >> >> /Contents %d 0 R >>"
            % (pages_root, page_width_pt, page_height_pt, image_obj, content_obj)
        )
        page_ids.append(page_obj)
    kids = b" ".join(b"%d 0 R" % one for one in page_ids)
    objects[pages_root - 1] = b"<< /Type /Pages /Kids [%s] /Count %d >>" % (kids, len(page_ids))
    objects[catalog - 1] = b"<< /Type /Catalog /Pages %d 0 R >>" % pages_root
    info_id = None
    if title:
        safe = title.replace("\\", r"\\").replace("(", r"\(").replace(")", r"\)")
        info_id = add(
            b"<< /Title (%s) /Producer (dsh-pptx-studio snapshot) >>"
            % safe.encode("latin-1", "replace")
        )

    out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = []
    for index, payload in enumerate(objects, start=1):
        offsets.append(len(out))
        out += b"%d 0 obj\n" % index + payload + b"\nendobj\n"
    xref_at = len(out)
    out += b"xref\n0 %d\n" % (len(objects) + 1)
    out += b"0000000000 65535 f \n"
    for offset in offsets:
        out += b"%010d 00000 n \n" % offset
    out += b"trailer\n<< /Size %d /Root %d 0 R" % (len(objects) + 1, catalog)
    if info_id:
        out += b" /Info %d 0 R" % info_id
    out += b" >>\nstartxref\n%d\n%%%%EOF\n" % xref_at
    return bytes(out)


def build(deck_path, out_path, images_dir="", files="", pages="all", title=""):
    started = time.time()
    with open(deck_path, "r", encoding="utf-8") as handle:
        deck = json.load(handle)
    size = deck.get("size") or DEFAULT_SIZE
    page_width_pt = float(size.get("w") or DEFAULT_SIZE["w"]) * 72.0
    page_height_pt = float(size.get("h") or DEFAULT_SIZE["h"]) * 72.0
    picked = collect(images_dir, files, pages)
    if not picked:
        return {"ok": False, "engine": "snapshot-pdf", "error": "没有可拼的图片"}
    payload = build_pdf(picked, page_width_pt, page_height_pt, title or str(deck.get("title") or ""))
    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    with open(out_path, "wb") as handle:
        handle.write(payload)
    return {
        "ok": True,
        "engine": "snapshot-pdf",
        "fidelity": "snapshot",
        "path": os.path.abspath(out_path),
        "bytes": os.path.getsize(out_path),
        "pages": len(picked),
        "width": page_width_pt,
        "height": page_height_pt,
        "images": [os.path.basename(one) for one in picked],
        "ms": int((time.time() - started) * 1000),
    }


def main(argv):
    args = argv[1:]
    if len(args) < 2:
        sys.stderr.write("usage: pdf_from_images.py <deck.json> <out.pdf> [--images dir] [--files a,b] [--pages 1,3] [--title t]\n")
        return 2
    deck_path, out_path = args[0], args[1]
    options = {"images_dir": "", "files": "", "pages": "all", "title": ""}
    rest = args[2:]
    index = 0
    while index < len(rest):
        flag = rest[index]
        value = rest[index + 1] if index + 1 < len(rest) else ""
        if flag == "--images":
            options["images_dir"] = value
        elif flag == "--files":
            options["files"] = value
        elif flag == "--pages":
            options["pages"] = value
        elif flag == "--title":
            options["title"] = value
        index += 2
    try:
        report = build(deck_path, out_path, **options)
    except Exception as exc:  # noqa: BLE001 - host parses ok:false
        print(json.dumps({"ok": False, "engine": "snapshot-pdf", "error": str(exc)}, ensure_ascii=False))
        return 1
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))

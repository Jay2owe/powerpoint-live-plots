"""PowerPoint Live Plots: put an interactive HTML plot inside a slide.

The plot's HTML is stored (gzipped, base64, chunked) as the add-in frame's
document settings, so it travels inside the .pptx. The add-in itself is a
generic viewer page with no data in it.

  python liveplots.py manifest --base https://host/path/ --out manifest.xml
  python liveplots.py embed deck.pptx --slide 4 --html plot.html [--out new.pptx]
  python liveplots.py read deck.pptx                    # list embedded plots
  python liveplots.py serve --cert c.cer --key k.key    # local https test server
"""
from __future__ import annotations

import argparse
import base64
import gzip
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
import uuid
from datetime import datetime, timezone
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

HERE = Path(__file__).resolve().parent
ADDIN_ID = "12f3af85-e953-495d-8d32-a4850afd8b2c"
KEY, CHUNK = "livePlot", 262144
EMU_PER_PT = 12700

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WE = "http://schemas.microsoft.com/office/webextensions/webextension/2010/11"
PCA = "http://schemas.microsoft.com/office/powerpoint/2013/contentapp"
REL_WEB = "http://schemas.microsoft.com/office/2011/relationships/webextension"
REL_IMAGE = R + "/image"
TYPE_WEB = "application/vnd.ms-office.webextension+xml"

MANIFEST = """<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xsi:type="ContentApp">
  <Id>{id}</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>Brancaccio Lab</ProviderName>
  <DefaultLocale>en-GB</DefaultLocale>
  <DisplayName DefaultValue="Live plot" />
  <Description DefaultValue="Shows an interactive HTML plot saved inside the presentation." />
  <IconUrl DefaultValue="{base}icon-32.png" />
  <HighResolutionIconUrl DefaultValue="{base}icon-80.png" />
  <SupportUrl DefaultValue="{base}" />
  <Hosts>
    <Host Name="Presentation" />
  </Hosts>
  <DefaultSettings>
    <SourceLocation DefaultValue="{base}index.html" />
    <RequestedWidth>800</RequestedWidth>
    <RequestedHeight>450</RequestedHeight>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <AllowSnapshot>true</AllowSnapshot>
</OfficeApp>
"""


def q(ns: str, name: str) -> str:
    return "{%s}%s" % (ns, name)


def xml_bytes(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def write_manifest(base: str, out: Path) -> Path:
    base = base if base.endswith("/") else base + "/"
    out.write_text(MANIFEST.format(id=ADDIN_ID, base=base), encoding="utf-8")
    return out


# ---------- packing (must match viewer/index.html) ----------

def pack(html: bytes, name: str) -> dict[str, object]:
    packed = base64.b64encode(gzip.compress(html, 9, mtime=0)).decode("ascii")
    chunks = [packed[i:i + CHUNK] for i in range(0, len(packed), CHUNK)]
    meta = {"version": 1, "name": name, "bytes": len(html), "sha256": hashlib.sha256(html).hexdigest(),
            "chunks": len(chunks), "saved": datetime.now(timezone.utc).isoformat(timespec="seconds")}
    values: dict[str, object] = {f"{KEY}.{i}": part for i, part in enumerate(chunks)}
    values[KEY + ".meta"] = meta
    return values


def unpack(props: dict[str, object]) -> tuple[dict, bytes]:
    meta = props[KEY + ".meta"]
    packed = "".join(props[f"{KEY}.{i}"] for i in range(meta["chunks"]))
    html = gzip.decompress(base64.b64decode(packed))
    if hashlib.sha256(html).hexdigest() != meta["sha256"]:
        raise ValueError("embedded plot failed its integrity check")
    return meta, html


# ---------- package helpers ----------

def rels_name(part: str) -> str:
    folder, _, leaf = part.rpartition("/")
    return f"{folder}/_rels/{leaf}.rels"


def resolve(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    parts = source_part.split("/")[:-1]
    for bit in target.split("/"):
        if bit == "..":
            parts.pop()
        elif bit != ".":
            parts.append(bit)
    return "/".join(parts)


def slide_parts(z: ZipFile) -> list[str]:
    pres = etree.fromstring(z.read("ppt/presentation.xml"))
    rels = etree.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    by_id = {r.get("Id"): r.get("Target") for r in rels}
    return [resolve("ppt/presentation.xml", by_id[s.get(q(R, "id"))])
            for s in pres.find(q(P, "sldIdLst"))]


def slide_size(z: ZipFile) -> tuple[int, int]:
    size = etree.fromstring(z.read("ppt/presentation.xml")).find(q(P, "sldSz"))
    return int(size.get("cx")), int(size.get("cy"))


def webextension_props(xml: bytes) -> tuple[str, dict[str, object]]:
    root = etree.fromstring(xml)
    ref = root.find(q(WE, "reference"))
    props = {p.get("name"): json.loads(p.get("value")) for p in root.iter(q(WE, "property"))}
    return (ref.get("id") if ref is not None else ""), props


def snapshot_png(html_path: Path, width_pt: float, height_pt: float) -> bytes:
    """Render the plot headlessly so the fallback image looks like the plot.

    Headless Edge lays the page out in a viewport smaller than --window-size (about
    26 x 93 px on Windows), so measure that gap, enlarge the window by it and crop.
    """
    import io
    from PIL import Image
    edge = Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe")
    width, height = int(width_pt * 4 / 3), int(height_pt * 4 / 3)
    with tempfile.TemporaryDirectory() as tmp:
        base = [str(edge), "--headless=new", "--disable-gpu", "--hide-scrollbars", f"--user-data-dir={tmp}/profile"]
        probe = Path(tmp) / "probe.html"
        probe.write_text('<script>document.write("VIEW "+innerWidth+"x"+innerHeight)</script>', encoding="utf-8")
        dom = subprocess.run(base + [f"--window-size={width},{height}", "--dump-dom", probe.as_uri()],
                             capture_output=True, text=True, timeout=60).stdout
        found = re.search(r"VIEW (\d+)x(\d+)", dom)
        extra_w, extra_h = (width - int(found[1]), height - int(found[2])) if found else (0, 0)
        shot = Path(tmp) / "shot.png"
        subprocess.run(base + [f"--window-size={width + extra_w},{height + extra_h}", "--virtual-time-budget=8000",
                               f"--screenshot={shot}", html_path.resolve().as_uri()],
                       check=True, capture_output=True, timeout=120)
        image = Image.open(shot)
        out = io.BytesIO()
        image.crop((0, 0, width, height)).save(out, format="PNG")
        return out.getvalue()


# ---------- embed ----------

def blank_png() -> bytes:
    """A 1x1 white PNG used as the stand-in image for an empty frame."""
    import struct, zlib
    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    return (bytes.fromhex("89504e470d0a1a0a") + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(bytes([0, 255, 255, 255]))) + chunk(b"IEND", b""))


def embed(deck: Path, slide_no: int, html_path: Path | None, out: Path, box_pt: list[float] | None = None,
          snapshot: Path | None = None) -> Path:
    """Add a live plot frame; with html_path None the frame is empty and the plot is chosen in PowerPoint."""
    values = pack(html_path.read_bytes(), html_path.name) if html_path else {}
    with ZipFile(deck) as z:
        names = set(z.namelist())
        slides = slide_parts(z)
        if not 1 <= slide_no <= len(slides):
            raise SystemExit(f"slide {slide_no} does not exist; the deck has {len(slides)} slides")
        slide_part = slides[slide_no - 1]
        cx, cy = slide_size(z)
        if box_pt:
            left, top, width, height = (int(v * EMU_PER_PT) for v in box_pt)
        else:
            left, top, width, height = int(cx * .05), int(cy * .15), int(cx * .90), int(cy * .80)
        if snapshot:
            image = snapshot.read_bytes()
        elif html_path:
            image = snapshot_png(html_path, width / EMU_PER_PT, height / EMU_PER_PT)
        else:
            image = blank_png()

        token = uuid.uuid4().hex[:12]
        ext_part = f"ppt/webextensions/liveplot-{token}.xml"
        img_part = f"ppt/media/liveplot-{token}.png"
        assert ext_part not in names and img_part not in names
        web_rid, img_rid = "RLP" + token[:8] + "w", "RLP" + token[:8] + "i"

        # webextension part with the plot in its properties
        we = etree.Element(q(WE, "webextension"), nsmap={"we": WE, "r": R}, id="{%s}" % str(uuid.uuid4()).upper())
        etree.SubElement(we, q(WE, "reference"), id=ADDIN_ID, version="1.0.0.0", store="developer",
                         storeType="Registry")
        etree.SubElement(we, q(WE, "alternateReferences"))
        props = etree.SubElement(we, q(WE, "properties"))
        for name, value in values.items():
            etree.SubElement(props, q(WE, "property"), name=name, value=json.dumps(value, separators=(",", ":")))
        etree.SubElement(we, q(WE, "bindings"))
        snap = etree.SubElement(we, q(WE, "snapshot"))
        snap.set(q(R, "embed"), img_rid)
        ext_rels = etree.Element(q(REL, "Relationships"), nsmap={None: REL})
        etree.SubElement(ext_rels, q(REL, "Relationship"), Id=img_rid, Type=REL_IMAGE, Target="/" + img_part)

        # graphic frame on the slide (picture fallback for apps without the add-in)
        slide = etree.fromstring(z.read(slide_part))
        tree = slide.find(f".//{q(P, 'spTree')}")
        shape_id = 1 + max(int(e.get("id")) for e in slide.iter(q(P, "cNvPr")))
        label = html_path.name if html_path else "empty"
        name = f"Live plot {label}"[:120]
        alt = etree.SubElement(tree, q(MC, "AlternateContent"), nsmap={"mc": MC})
        choice = etree.SubElement(alt, q(MC, "Choice"), nsmap={"we": WE, "pca": PCA}, Requires="we pca")
        gf = etree.SubElement(choice, q(P, "graphicFrame"))
        nv = etree.SubElement(gf, q(P, "nvGraphicFramePr"))
        etree.SubElement(nv, q(P, "cNvPr"), id=str(shape_id), name=name, descr=f"Interactive plot: {label}")
        etree.SubElement(etree.SubElement(nv, q(P, "cNvGraphicFramePr")), q(A, "graphicFrameLocks"), noGrp="1")
        etree.SubElement(nv, q(P, "nvPr"))
        xfrm = etree.SubElement(gf, q(P, "xfrm"))
        etree.SubElement(xfrm, q(A, "off"), x=str(left), y=str(top))
        etree.SubElement(xfrm, q(A, "ext"), cx=str(width), cy=str(height))
        data = etree.SubElement(etree.SubElement(gf, q(A, "graphic")), q(A, "graphicData"), uri=WE)
        ref = etree.SubElement(data, q(WE, "webextensionref"))
        ref.set(q(R, "id"), web_rid)
        fallback = etree.SubElement(alt, q(MC, "Fallback"))
        pic = etree.SubElement(fallback, q(P, "pic"))
        nvp = etree.SubElement(pic, q(P, "nvPicPr"))
        etree.SubElement(nvp, q(P, "cNvPr"), id=str(shape_id), name=name)
        etree.SubElement(nvp, q(P, "cNvPicPr"))
        etree.SubElement(nvp, q(P, "nvPr"))
        fill = etree.SubElement(pic, q(P, "blipFill"))
        etree.SubElement(fill, q(A, "blip")).set(q(R, "embed"), img_rid)
        etree.SubElement(etree.SubElement(fill, q(A, "stretch")), q(A, "fillRect"))
        sppr = etree.SubElement(pic, q(P, "spPr"))
        x2 = etree.SubElement(sppr, q(A, "xfrm"))
        etree.SubElement(x2, q(A, "off"), x=str(left), y=str(top))
        etree.SubElement(x2, q(A, "ext"), cx=str(width), cy=str(height))
        etree.SubElement(etree.SubElement(sppr, q(A, "prstGeom"), prst="rect"), q(A, "avLst"))

        srels_name = rels_name(slide_part)
        srels = etree.fromstring(z.read(srels_name))
        etree.SubElement(srels, q(REL, "Relationship"), Id=web_rid, Type=REL_WEB, Target="/" + ext_part)
        etree.SubElement(srels, q(REL, "Relationship"), Id=img_rid, Type=REL_IMAGE, Target="/" + img_part)

        types = etree.fromstring(z.read("[Content_Types].xml"))
        if not any(t.get("Extension", "").lower() == "png" for t in types):
            etree.SubElement(types, q(CT, "Default"), Extension="png", ContentType="image/png")
        etree.SubElement(types, q(CT, "Override"), PartName="/" + ext_part, ContentType=TYPE_WEB)

        updates = {slide_part: xml_bytes(slide), srels_name: xml_bytes(srels), "[Content_Types].xml": xml_bytes(types)}
        added = {ext_part: xml_bytes(we), rels_name(ext_part): xml_bytes(ext_rels), img_part: image}
        tmp_out = out.with_name(out.name + ".tmp")
        with ZipFile(tmp_out, "w", ZIP_DEFLATED) as dst:
            for item in z.infolist():
                dst.writestr(item, updates.get(item.filename, None) or z.read(item.filename))
            for name_, data_ in added.items():
                dst.writestr(name_, data_)
    tmp_out.replace(out)
    return out


def read_plots(deck: Path) -> list[dict]:
    found = []
    with ZipFile(deck) as z:
        for n in z.namelist():
            if n.endswith(".xml") and ("webextension" in n or "/udata/" in n or "liveplot" in n):
                try:
                    addin, props = webextension_props(z.read(n))
                except (etree.XMLSyntaxError, ValueError):
                    continue
                if addin.lower() == ADDIN_ID and KEY + ".meta" in props:
                    meta, html = unpack(props)
                    found.append({"part": n, **meta, "verified_bytes": len(html)})
    return found


# ---------- local https test server ----------

def serve(cert: Path, key: Path, port: int, inject: Path | None) -> None:
    import ssl
    from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
    root = HERE / "viewer"
    log = HERE / "_test" / "server.log"
    log.parent.mkdir(exist_ok=True)

    class Handler(SimpleHTTPRequestHandler):
        def __init__(self, *a, **k):
            super().__init__(*a, directory=str(root), **k)

        def log_message(self, fmt, *args):
            with log.open("a", encoding="utf-8") as fh:
                fh.write(f"[{self.log_date_time_string()}] {fmt % args}\n")

        def end_headers(self):
            self.send_header("Cache-Control", "no-cache")
            super().end_headers()

        def do_GET(self):
            path = self.path.split("?")[0]
            if inject and path in ("/", "/index.html"):
                body = (root / "index.html").read_text(encoding="utf-8").replace(
                    "</body>", f"<script>{inject.read_text(encoding='utf-8')}</script></body>").encode()
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
                return
            super().do_GET()

        def do_POST(self):
            size = int(self.headers.get("Content-Length", 0))
            with log.open("a", encoding="utf-8") as fh:
                fh.write(f"REPORT {self.path} {self.rfile.read(size).decode('utf-8', 'replace')}\n")
            self.send_response(204)
            self.end_headers()

    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    context.load_cert_chain(str(cert), str(key))
    server.socket = context.wrap_socket(server.socket, server_side=True)
    server.serve_forever()


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    m = sub.add_parser("manifest", help="write the add-in manifest for a hosting address")
    m.add_argument("--base", required=True)
    m.add_argument("--out", type=Path, default=HERE / "manifest.xml")
    e = sub.add_parser("embed", help="add a live plot frame to a slide")
    e.add_argument("deck", type=Path)
    e.add_argument("--slide", type=int, required=True, help="1-based slide number")
    e.add_argument("--html", type=Path, help="omit for an empty frame to fill in PowerPoint")
    e.add_argument("--out", type=Path, help="default: overwrite the deck after a .bak copy")
    e.add_argument("--box", type=float, nargs=4, metavar=("LEFT", "TOP", "WIDTH", "HEIGHT"), help="points")
    e.add_argument("--snapshot", type=Path, help="PNG to show where the add-in is missing")
    r = sub.add_parser("read", help="list and verify plots embedded in a deck")
    r.add_argument("deck", type=Path)
    s = sub.add_parser("serve", help="local https test server for viewer/")
    s.add_argument("--cert", type=Path, required=True)
    s.add_argument("--key", type=Path, required=True)
    s.add_argument("--port", type=int, default=54311)
    s.add_argument("--inject", type=Path, help="extra test script added to index.html")
    a = ap.parse_args(argv)

    if a.cmd == "manifest":
        print(write_manifest(a.base, a.out))
    elif a.cmd == "embed":
        out = a.out or a.deck
        if out == a.deck:
            shutil.copy2(a.deck, a.deck.with_suffix(a.deck.suffix + ".bak"))
        print(embed(a.deck, a.slide, a.html, out, a.box, a.snapshot))
    elif a.cmd == "read":
        print(json.dumps(read_plots(a.deck), indent=2))
    elif a.cmd == "serve":
        serve(a.cert, a.key, a.port, a.inject)
    return 0


if __name__ == "__main__":
    sys.exit(main())

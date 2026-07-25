#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从 .docx 提取内嵌图片，并尽量映射到邻近章节标题。

用法:
  python3 scripts/extract_docx_images.py --input PRD.docx --output-dir tmp/prd_images
"""
from __future__ import annotations

import argparse
import json
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def extract(docx: Path, out_dir: Path) -> list[dict]:
    out_dir.mkdir(parents=True, exist_ok=True)
    mapping: list[dict] = []

    with zipfile.ZipFile(docx) as z:
        rels_xml = z.read("word/_rels/document.xml.rels").decode("utf-8", errors="ignore")
        rid_to_media = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="media/([^"]+)"', rels_xml))
        # reverse attribute order
        for media, rid in re.findall(r'Target="media/([^"]+)"[^>]*Id="(rId\d+)"', rels_xml):
            rid_to_media.setdefault(rid, media)

        for name in z.namelist():
            if name.startswith("word/media/"):
                dest = out_dir / Path(name).name
                dest.write_bytes(z.read(name))

        root = ET.fromstring(z.read("word/document.xml"))
        body = root.find(f"{{{W_NS}}}body")
        if body is None:
            return mapping

        def para_text(p) -> str:
            return "".join(
                (t.text or "") for t in p.iter(f"{{{W_NS}}}t")
            ).strip()

        def collect_images(node) -> list[str]:
            imgs = []
            for blip in node.iter(f"{{{A_NS}}}blip"):
                embed = blip.get(f"{{{R_NS}}}embed")
                if embed and embed in rid_to_media:
                    imgs.append(rid_to_media[embed])
            return imgs

        last_heading = ""
        for child in list(body):
            tag = child.tag.split("}")[-1]
            if tag == "p":
                text = para_text(child)
                imgs = collect_images(child)
                if text and not imgs:
                    # short title-like lines become heading context
                    if len(text) <= 80:
                        last_heading = text
                for img in imgs:
                    mapping.append({"section": last_heading or text or "(无标题)", "image": img})
            elif tag == "tbl":
                texts = [para_text(p) for p in child.findall(f".//{{{W_NS}}}p")]
                preview = next((t for t in texts if t), "")
                for img in collect_images(child):
                    mapping.append(
                        {
                            "section": last_heading or preview[:60] or "(表格内图片)",
                            "image": img,
                        }
                    )

    (out_dir / "image_section_map.json").write_text(
        json.dumps(mapping, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return mapping


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract images from docx with section map")
    parser.add_argument("--input", required=True, help="Path to .docx")
    parser.add_argument("--output-dir", required=True, help="Directory to write images")
    args = parser.parse_args()

    docx = Path(args.input).expanduser().resolve()
    out_dir = Path(args.output_dir).expanduser().resolve()
    if not docx.exists():
        raise SystemExit(f"file not found: {docx}")

    mapping = extract(docx, out_dir)
    print(f"extracted_images={len({m['image'] for m in mapping})} mapped={len(mapping)}")
    print(f"output_dir={out_dir}")
    print(f"map_file={out_dir / 'image_section_map.json'}")
    for m in mapping:
        print(f"{m['image']}\t{m['section']}")


if __name__ == "__main__":
    main()

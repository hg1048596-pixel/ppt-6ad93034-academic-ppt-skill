#!/usr/bin/env python3
"""pptkit.py - Deterministic academic PPT inspection, building, export, and verification."""

from __future__ import annotations

import argparse
import copy
import datetime
import difflib
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import traceback
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


# ---------------------------------------------------------------------------
# Dependency bootstrap
# ---------------------------------------------------------------------------

def ensure_pptx() -> Any:
    try:
        import pptx  # type: ignore
        return pptx
    except ImportError:
        pass
    try:
        subprocess.run(
            [sys.executable, "-m", "pip", "install", "--quiet", "python-pptx"],
            check=True,
            timeout=120,
        )
        import pptx  # type: ignore
        return pptx
    except Exception as exc:
        raise RuntimeError(f"python-pptx is required and auto-install failed: {exc}") from exc


def try_import_fitz() -> Optional[Any]:
    if os.environ.get("PPTKIT_NO_FITZ", "").strip() in ("1", "true", "yes"):
        return None
    try:
        import fitz  # type: ignore
        return fitz
    except ImportError:
        return None


def try_import_pil() -> Optional[Any]:
    try:
        from PIL import Image  # type: ignore
        return Image
    except ImportError:
        return None


# ---------------------------------------------------------------------------
# Utilities
# ---------------------------------------------------------------------------

EMU_PER_INCH = 914400.0
EMU_PER_PT = 12700.0
CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff\u3040-\u30ff\uac00-\ud7af]")


def now_iso() -> str:
    return datetime.datetime.now(datetime.timezone.utc).replace(microsecond=0).isoformat()


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def write_json(path: Path, obj: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def c14n_xml_bytes(xml_bytes: bytes) -> bytes:
    try:
        from lxml import etree  # type: ignore
        parser = etree.XMLParser(remove_blank_text=False)
        root = etree.fromstring(xml_bytes, parser=parser)
        return etree.tostring(root, method="c14n")
    except Exception:
        try:
            import xml.etree.ElementTree as ET
            if hasattr(ET, "canonicalize"):
                return ET.canonicalize(xml_bytes.decode("utf-8")).encode("utf-8")
        except Exception:
            pass
    return xml_bytes


def normalize_text(text: str) -> str:
    if not text:
        return ""
    s = re.sub(r"-\s*\n\s*", "", text)
    s = s.lower()
    s = re.sub(r"\s+", " ", s).strip()
    return s


def cjk_char_count(text: str) -> int:
    return len(CJK_RE.findall(text or ""))


def resolve_input_dir(arg_input: Optional[str]) -> Path:
    if arg_input:
        return Path(arg_input)
    for cand in (Path("/input"), Path("/app/input"), Path("./input")):
        if cand.exists():
            return cand
    return Path("/input")


def find_files_recursive(root: Path) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    if not root.exists():
        return out
    for p in sorted(root.rglob("*")):
        if p.is_file():
            try:
                rel = str(p.relative_to(root))
            except ValueError:
                rel = str(p)
            out.append({
                "path": str(p),
                "relpath": rel,
                "size": p.stat().st_size,
                "ext": p.suffix.lower(),
            })
    return out


def extract_json_hints(obj: Any, prefix: str = "") -> Dict[str, Any]:
    hint_keys = (
        "case_id", "mode", "slide", "count", "pages", "audience", "time",
        "duration", "minutes", "language", "template", "footer", "font",
        "preserve", "keep", "output_contract", "base_deck", "starting_deck",
        "target_template", "title", "topic", "requirements",
    )
    hints: Dict[str, Any] = {}

    def walk(node: Any, path: str) -> None:
        if isinstance(node, dict):
            for k, v in node.items():
                kl = str(k).lower()
                cur = f"{path}.{k}" if path else str(k)
                if any(hk in kl for hk in hint_keys):
                    hints[cur] = v
                walk(v, cur)
        elif isinstance(node, list):
            for idx, item in enumerate(node[:20]):
                walk(item, f"{path}[{idx}]")

    walk(obj, prefix)
    return hints


def read_all_input_jsons(input_dir: Path) -> List[Tuple[Path, Any]]:
    res: List[Tuple[Path, Any]] = []
    if not input_dir.exists():
        return res
    for p in sorted(input_dir.rglob("*.json")):
        try:
            res.append((p, read_json(p)))
        except Exception:
            pass
    return res


def detect_case_id(input_dir: Path, plan: Optional[Dict[str, Any]] = None) -> str:
    for _, obj in read_all_input_jsons(input_dir):
        hints = extract_json_hints(obj)
        for k, v in hints.items():
            if k.lower().endswith("case_id") and isinstance(v, str) and v.strip():
                return v.strip()
    if plan and isinstance(plan.get("case_id"), str) and plan["case_id"].strip():
        return plan["case_id"].strip()
    return "UNKNOWN-CASE"


def detect_output_contract(input_dir: Path) -> List[str]:
    for _, obj in read_all_input_jsons(input_dir):
        hints = extract_json_hints(obj)
        for k, v in hints.items():
            if k.lower().endswith("output_contract") and isinstance(v, list):
                return [str(x) for x in v]
    return [
        "case_id",
        "status",
        "editable_source",
        "export_artifact",
        "content_map",
        "compliance_checks",
        "exceptions",
    ]


def collect_text_strings(obj: Any, out: List[str]) -> None:
    if isinstance(obj, str):
        if obj.strip():
            out.append(obj)
    elif isinstance(obj, dict):
        for v in obj.values():
            collect_text_strings(v, out)
    elif isinstance(obj, list):
        for item in obj:
            collect_text_strings(item, out)


# ---------------------------------------------------------------------------
# PPTX inspection & fingerprinting
# ---------------------------------------------------------------------------

def pptx_fingerprint(pptx_path: Path) -> Dict[str, Any]:
    fp: Dict[str, Any] = {
        "path": str(pptx_path),
        "masters": {},
        "layouts": {},
        "themes": {},
        "slides": {},
    }
    with zipfile.ZipFile(pptx_path, "r") as zf:
        for name in sorted(zf.namelist()):
            if not name.endswith(".xml"):
                continue
            raw = zf.read(name)
            digest = sha256_bytes(c14n_xml_bytes(raw))
            if name.startswith("ppt/slideMasters/slideMaster"):
                fp["masters"][name] = digest
            elif name.startswith("ppt/slideLayouts/slideLayout"):
                fp["layouts"][name] = digest
            elif name.startswith("ppt/theme/theme"):
                fp["themes"][name] = digest
            elif name.startswith("ppt/slides/slide"):
                fp["slides"][name] = digest
    return fp


def parse_theme_from_pptx(pptx_path: Path) -> Dict[str, Any]:
    from lxml import etree  # type: ignore

    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    themes: List[Dict[str, Any]] = []
    with zipfile.ZipFile(pptx_path, "r") as zf:
        for name in sorted(zf.namelist()):
            if re.match(r"ppt/theme/theme\d+\.xml$", name):
                root = etree.fromstring(zf.read(name))
                fonts: Dict[str, Dict[str, str]] = {"major": {}, "minor": {}}
                for kind in ("major", "minor"):
                    el = root.find(f".//a:fontScheme/a:{kind}Font", ns)
                    if el is not None:
                        for tag in ("latin", "ea", "cs"):
                            sub = el.find(f"a:{tag}", ns)
                            if sub is not None and sub.get("typeface"):
                                fonts[kind][tag] = sub.get("typeface") or ""
                colors: Dict[str, str] = {}
                clr = root.find(".//a:clrScheme", ns)
                if clr is not None:
                    for child in clr:
                        tag_local = etree.QName(child.tag).localname
                        srgb = child.find(".//a:srgbClr", ns)
                        sysclr = child.find(".//a:sysClr", ns)
                        if srgb is not None and srgb.get("val"):
                            colors[tag_local] = "#" + srgb.get("val", "")
                        elif sysclr is not None and sysclr.get("lastClr"):
                            colors[tag_local] = "#" + sysclr.get("lastClr", "")
                themes.append({"part": name, "fonts": fonts, "colors": colors})
    return {"themes": themes}


def extract_master_default_sizes(prs: Any) -> Dict[str, Optional[float]]:
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
          "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
    sizes: Dict[str, Optional[float]] = {"title_pt": None, "body_pt": None}
    try:
        master = prs.slide_masters[0]
        tx_styles = master._element.find("p:txStyles", ns)
        if tx_styles is not None:
            for key, tag in (("title_pt", "titleStyle"), ("body_pt", "bodyStyle")):
                st = tx_styles.find(f"p:{tag}", ns)
                if st is not None:
                    lvl = st.find("a:lvl1pPr", ns)
                    if lvl is not None:
                        def_rpr = lvl.find("a:defRPr", ns)
                        if def_rpr is not None and def_rpr.get("sz"):
                            sizes[key] = int(def_rpr.get("sz")) / 100.0
    except Exception:
        pass
    return sizes


def inspect_pptx(pptx_path: Path) -> Dict[str, Any]:
    pptx = ensure_pptx()
    prs = pptx.Presentation(str(pptx_path))
    w_emu = int(prs.slide_width)
    h_emu = int(prs.slide_height)
    layouts_info: List[Dict[str, Any]] = []
    for idx, lay in enumerate(prs.slide_layouts):
        phs: List[Dict[str, Any]] = []
        for ph in lay.placeholders:
            ph_type = str(ph.placeholder_format.type)
            def_sz = None
            try:
                lst = ph._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}lvl1pPr/{http://schemas.openxmlformats.org/drawingml/2006/main}defRPr")
                if lst is not None and lst.get("sz"):
                    def_sz = int(lst.get("sz")) / 100.0
            except Exception:
                pass
            phs.append({
                "idx": ph.placeholder_format.idx,
                "type": ph_type,
                "name": ph.name,
                "left_emu": int(ph.left),
                "top_emu": int(ph.top),
                "width_emu": int(ph.width),
                "height_emu": int(ph.height),
                "left_in": round(ph.left / EMU_PER_INCH, 2),
                "top_in": round(ph.top / EMU_PER_INCH, 2),
                "width_in": round(ph.width / EMU_PER_INCH, 2),
                "height_in": round(ph.height / EMU_PER_INCH, 2),
                "default_pt": def_sz,
            })
        layouts_info.append({"index": idx, "name": lay.name, "placeholders": phs})

    slides_info: List[Dict[str, Any]] = []
    footer_candidates: List[str] = []
    for s_idx, slide in enumerate(prs.slides, 1):
        shapes_info: List[Dict[str, Any]] = []
        for sh in slide.shapes:
            kind = str(sh.shape_type)
            ph_idx = None
            ph_type = None
            if sh.is_placeholder:
                ph_idx = sh.placeholder_format.idx
                ph_type = str(sh.placeholder_format.type)
            txt = ""
            if sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if ph_type and "FOOTER" in ph_type.upper() and txt:
                    footer_candidates.append(txt)
                elif sh.top > h_emu * 0.85 and txt and not txt.isdigit():
                    footer_candidates.append(txt)
            shapes_info.append({
                "name": sh.name,
                "kind": kind,
                "ph_idx": ph_idx,
                "ph_type": ph_type,
                "has_table": sh.has_table,
                "text": txt[:300],
            })
        notes_txt = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass
        slides_info.append({
            "slide": s_idx,
            "layout": slide.slide_layout.name,
            "shapes": shapes_info,
            "notes": notes_txt[:500],
        })

    return {
        "path": str(pptx_path),
        "slide_width_emu": w_emu,
        "slide_height_emu": h_emu,
        "slide_width_in": round(w_emu / EMU_PER_INCH, 2),
        "slide_height_in": round(h_emu / EMU_PER_INCH, 2),
        "masters_count": len(prs.slide_masters),
        "master_default_sizes": extract_master_default_sizes(prs),
        "theme": parse_theme_from_pptx(pptx_path),
        "layouts": layouts_info,
        "slide_count": len(prs.slides),
        "slides": slides_info,
        "footer_candidates": list(dict.fromkeys(footer_candidates)),
        "fingerprint": pptx_fingerprint(pptx_path),
    }


def check_fonts_installed(theme_info: Dict[str, Any]) -> Dict[str, Any]:
    fc = shutil.which("fc-list")
    requested: List[str] = []
    for th in theme_info.get("themes", []):
        for kind in ("major", "minor"):
            for _, fname in th.get("fonts", {}).get(kind, {}).items():
                if fname and fname not in requested:
                    requested.append(fname)
    if not fc:
        return {"fc_list_available": False, "requested_fonts": requested, "installed": {}, "missing": []}
    try:
        proc = subprocess.run([fc, ":", "family"], capture_output=True, text=True, timeout=15)
        avail_raw = proc.stdout.lower()
    except Exception:
        return {"fc_list_available": False, "requested_fonts": requested, "installed": {}, "missing": []}
    installed: Dict[str, bool] = {}
    missing: List[str] = []
    for fname in requested:
        ok = fname.lower() in avail_raw
        installed[fname] = ok
        if not ok:
            missing.append(fname)
    return {"fc_list_available": True, "requested_fonts": requested, "installed": installed, "missing": missing}


# ---------------------------------------------------------------------------
# PDF / Document inspection & figure extraction
# ---------------------------------------------------------------------------

SECTION_RE = re.compile(
    r"^(?:\d+(?:\.\d+)*\.?\s+[A-Z\u4e00-\u9fff].{1,80}|"
    r"(?:Abstract|Introduction|Related Work|Background|Method|Methods|Methodology|"
    r"Experiments?|Results?|Discussion|Conclusion|Conclusions|Limitations|References|"
    r"摘要|引言|相关工作|背景|方法|实验|结果|讨论|结论|局限性|参考文献)\s*[:：]?)$"
)
CAPTION_RE = re.compile(
    r"^(Fig\.?|Figure|Table|图|表)\s*(\d+)(?:(?:\s*[:.\-—])|\s+(?!(?:summarizes|shows|presents|illustrates|compares|is|are|was|were|has|have|can|may|will|gives|lists|reports|demonstrates|contains|depicts|provides|also|in|of|and|to|for|with|on|at)\b))(.*)$",
    re.IGNORECASE,
)


def ocr_image_with_tesseract(img_path: Path) -> str:
    tess = shutil.which("tesseract")
    if not tess:
        return ""
    try:
        proc = subprocess.run(
            [tess, str(img_path), "stdout", "--psm", "6"],
            capture_output=True,
            text=True,
            timeout=30,
        )
        return proc.stdout.strip()
    except Exception:
        return ""


def extract_pdf_with_fitz(pdf_path: Path, source_dir: Path, figures_dir: Path, fitz: Any) -> Dict[str, Any]:
    doc = fitz.open(str(pdf_path))
    stem = pdf_path.stem
    out_src = source_dir / stem
    out_src.mkdir(parents=True, exist_ok=True)
    figures_dir.mkdir(parents=True, exist_ok=True)

    full_parts: List[str] = []
    sections: List[Dict[str, Any]] = []
    captions: List[Dict[str, Any]] = []
    extracted_figures: List[Dict[str, Any]] = []
    ocr_pages: List[int] = []

    for p_idx in range(len(doc)):
        page = doc[p_idx]
        p_num = p_idx + 1
        txt = page.get_text("text") or ""
        used_ocr = False
        if len(txt.strip()) < 30 and shutil.which("tesseract"):
            tmp_png = out_src / f"_ocr_p{p_num:03d}.png"
            pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
            pix.save(str(tmp_png))
            ocr_txt = ocr_image_with_tesseract(tmp_png)
            try:
                tmp_png.unlink()
            except Exception:
                pass
            if len(ocr_txt.strip()) > len(txt.strip()):
                txt = ocr_txt
                used_ocr = True
                ocr_pages.append(p_num)

        page_file = out_src / f"page_{p_num:03d}.txt"
        page_file.write_text(txt, encoding="utf-8")
        full_parts.append(f"=== [page {p_num}] ===\n{txt}\n")

        # Parse blocks for sections & captions
        blocks = page.get_text("blocks") or []
        text_blocks = [b for b in blocks if len(b) >= 5 and isinstance(b[4], str) and b[4].strip()]
        text_blocks.sort(key=lambda b: (round(b[1], 1), round(b[0], 1)))

        for line in txt.splitlines():
            ls = line.strip()
            if ls and len(ls) <= 90 and SECTION_RE.match(ls):
                sections.append({"page": p_num, "heading": ls})

        # Detect captions in blocks
        img_infos: List[Dict[str, Any]] = []
        try:
            for info in page.get_image_info(xrefs=True):
                bbox = info.get("bbox")
                w = info.get("width", 0)
                h = info.get("height", 0)
                if bbox:
                    img_infos.append({"bbox": list(bbox), "width": w, "height": h})
        except Exception:
            pass

        draw_rects: List[Any] = []
        try:
            for dr in page.get_drawings():
                r = dr.get("rect")
                if r and r.width > 12 and r.height > 12 and r.width < page.rect.width * 0.96:
                    draw_rects.append(r)
        except Exception:
            pass

        for b_idx, blk in enumerate(text_blocks):
            b_txt = blk[4].strip()
            first_line = b_txt.splitlines()[0].strip() if b_txt else ""
            m = CAPTION_RE.match(first_line)
            if not m:
                continue
            kind_raw, num_str = m.group(1), m.group(2)
            is_table = kind_raw.lower().startswith("tab") or kind_raw == "表"
            cap_rect = fitz.Rect(blk[0], blk[1], blk[2], blk[3])
            cap_entry: Dict[str, Any] = {
                "kind": "table" if is_table else "figure",
                "label": f"{kind_raw} {num_str}",
                "number": num_str,
                "page": p_num,
                "bbox": [round(cap_rect.x0, 1), round(cap_rect.y0, 1), round(cap_rect.x1, 1), round(cap_rect.y1, 1)],
                "text": re.sub(r"\s+", " ", b_txt)[:300],
            }

            # Crop figure or table
            clip_rect = None
            method = "none"
            if not is_table:
                # Prefer image rect above caption (or overlapping horizontally)
                above_imgs = [
                    fitz.Rect(ii["bbox"]) for ii in img_infos
                    if ii["bbox"][3] <= cap_rect.y1 + 20 and ii["bbox"][2] - ii["bbox"][0] >= 50 and ii["bbox"][3] - ii["bbox"][1] >= 40
                ]
                if above_imgs:
                    # Pick nearest above caption
                    above_imgs.sort(key=lambda r: abs(cap_rect.y0 - r.y1))
                    best = above_imgs[0]
                    # Union nearby images in same vertical band
                    band = fitz.Rect(best)
                    for r in above_imgs[1:]:
                        if abs(r.y1 - best.y1) < 120 and r.y0 >= best.y0 - 150:
                            band.include_rect(r)
                    clip_rect = band
                    method = "image_rect"
                else:
                    # Previous text block bottom above caption
                    prev_y1 = 36.0
                    for pb in text_blocks[:b_idx]:
                        if pb[3] <= cap_rect.y0 - 10 and len(pb[4].strip()) > 30:
                            # Same column or full width
                            if pb[2] > cap_rect.x0 and pb[0] < cap_rect.x1:
                                prev_y1 = max(prev_y1, pb[3])
                    cand_draws = [
                        r for r in draw_rects
                        if r.y0 >= prev_y1 - 8 and r.y1 <= cap_rect.y0 + 5
                    ]
                    if cand_draws:
                        union_r = fitz.Rect(cand_draws[0])
                        for r in cand_draws[1:]:
                            union_r.include_rect(r)
                        if union_r.width >= 60 and union_r.height >= 40:
                            clip_rect = union_r
                            method = "drawing_union"
                    if clip_rect is None and cap_rect.y0 - prev_y1 >= 70:
                        clip_rect = fitz.Rect(
                            max(24.0, min(cap_rect.x0, 40.0)),
                            prev_y1 + 4.0,
                            min(page.rect.width - 24.0, max(cap_rect.x1, page.rect.width - 40.0)),
                            cap_rect.y0 - 2.0,
                        )
                        method = "band_heuristic"
                fname = f"fig{num_str}_p{p_num}.png"
            else:
                # Table heuristic: caption top down up to 45% page height
                y0 = max(0.0, cap_rect.y0 - 4.0)
                y1 = min(page.rect.height - 24.0, cap_rect.y1 + page.rect.height * 0.45)
                clip_rect = fitz.Rect(24.0, y0, page.rect.width - 24.0, y1)
                method = "heuristic"
                fname = f"table{num_str}_p{p_num}.png"

            if clip_rect is not None and clip_rect.width > 20 and clip_rect.height > 20:
                pad = 6.0
                bounded = fitz.Rect(
                    max(0.0, clip_rect.x0 - pad),
                    max(0.0, clip_rect.y0 - pad),
                    min(page.rect.width, clip_rect.x1 + pad),
                    min(page.rect.height, clip_rect.y1 + pad),
                )
                out_png = figures_dir / fname
                # Avoid overwrite collision
                if out_png.exists():
                    out_png = figures_dir / f"{out_png.stem}_{b_idx}.png"
                pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), clip=bounded)
                pix.save(str(out_png))
                cap_entry["crop_path"] = str(out_png)
                cap_entry["crop_method"] = method
                extracted_figures.append({
                    "path": str(out_png),
                    "kind": cap_entry["kind"],
                    "label": cap_entry["label"],
                    "page": p_num,
                    "method": method,
                    "pixel_size": [pix.width, pix.height],
                })
            captions.append(cap_entry)

        # Also list large embedded raster images >= 100px
        for idx_i, ii in enumerate(img_infos):
            if ii.get("width", 0) >= 100 and ii.get("height", 0) >= 100:
                extracted_figures.append({
                    "path": None,
                    "kind": "embedded_raster",
                    "label": f"raster_p{p_num}_{idx_i}",
                    "page": p_num,
                    "method": "image_info",
                    "pixel_size": [ii["width"], ii["height"]],
                    "bbox": [round(x, 1) for x in ii["bbox"]],
                })

    fulltext_path = out_src / "fulltext.txt"
    fulltext_path.write_text("\n".join(full_parts), encoding="utf-8")
    return {
        "pdf": str(pdf_path),
        "extractor": "pymupdf",
        "page_count": len(doc),
        "fulltext_path": str(fulltext_path),
        "pages_dir": str(out_src),
        "ocr_pages": ocr_pages,
        "sections": sections,
        "captions": captions,
        "figures": extracted_figures,
    }


def extract_pdf_fallback(pdf_path: Path, source_dir: Path, figures_dir: Path) -> Dict[str, Any]:
    stem = pdf_path.stem
    out_src = source_dir / stem
    out_src.mkdir(parents=True, exist_ok=True)
    figures_dir.mkdir(parents=True, exist_ok=True)

    pdftotext = shutil.which("pdftotext")
    pdftoppm = shutil.which("pdftoppm")
    full_parts: List[str] = []
    pages_txt: List[str] = []
    extractor = "none"

    if pdftotext:
        extractor = "pdftotext"
        try:
            proc = subprocess.run([pdftotext, str(pdf_path), "-"], capture_output=True, text=True, timeout=60)
            raw = proc.stdout or ""
            pages_txt = raw.split("\x0c")
            if pages_txt and not pages_txt[-1].strip():
                pages_txt = pages_txt[:-1]
        except Exception:
            pages_txt = []

    if not pages_txt:
        try:
            import pypdf  # type: ignore
            extractor = "pypdf"
            reader = pypdf.PdfReader(str(pdf_path))
            pages_txt = [pg.extract_text() or "" for pg in reader.pages]
        except Exception:
            pass

    sections: List[Dict[str, Any]] = []
    captions: List[Dict[str, Any]] = []
    for p_num, ptxt in enumerate(pages_txt, 1):
        (out_src / f"page_{p_num:03d}.txt").write_text(ptxt, encoding="utf-8")
        full_parts.append(f"=== [page {p_num}] ===\n{ptxt}\n")
        for line in ptxt.splitlines():
            ls = line.strip()
            if ls and len(ls) <= 90 and SECTION_RE.match(ls):
                sections.append({"page": p_num, "heading": ls})
            m = CAPTION_RE.match(ls)
            if m:
                is_tab = m.group(1).lower().startswith("tab") or m.group(1) == "表"
                captions.append({
                    "kind": "table" if is_tab else "figure",
                    "label": f"{m.group(1)} {m.group(2)}",
                    "number": m.group(2),
                    "page": p_num,
                    "text": ls[:300],
                })

    fulltext_path = out_src / "fulltext.txt"
    fulltext_path.write_text("\n".join(full_parts), encoding="utf-8")

    extracted_figures: List[Dict[str, Any]] = []
    if pdftoppm:
        prefix = figures_dir / f"{stem}_page"
        try:
            subprocess.run([pdftoppm, "-png", "-r", "120", str(pdf_path), str(prefix)], check=True, timeout=120)
            for idx_p, png in enumerate(sorted(figures_dir.glob(f"{stem}_page-*.png")), 1):
                extracted_figures.append({
                    "path": str(png),
                    "kind": "full_page_candidate",
                    "label": f"page_{idx_p}",
                    "page": idx_p,
                    "method": "full page",
                })
        except Exception:
            pass

    return {
        "pdf": str(pdf_path),
        "extractor": extractor,
        "page_count": len(pages_txt),
        "fulltext_path": str(fulltext_path),
        "pages_dir": str(out_src),
        "ocr_pages": [],
        "sections": sections,
        "captions": captions,
        "figures": extracted_figures,
    }


def extract_docx_text(docx_path: Path) -> str:
    try:
        import docx  # type: ignore
        d = docx.Document(str(docx_path))
        return "\n".join(p.text for p in d.paragraphs if p.text.strip())
    except Exception:
        pass
    try:
        from lxml import etree  # type: ignore
        with zipfile.ZipFile(docx_path, "r") as zf:
            xml = zf.read("word/document.xml")
        root = etree.fromstring(xml)
        texts = root.xpath("//*[local-name()='t']/text()")
        return " ".join(texts)
    except Exception:
        return ""


def cmd_inspect(args: argparse.Namespace) -> int:
    input_dir = resolve_input_dir(args.input)
    work_dir = Path(args.work)
    work_dir.mkdir(parents=True, exist_ok=True)
    inputs_copy = work_dir / "inputs"
    inputs_copy.mkdir(parents=True, exist_ok=True)
    source_dir = work_dir / "source"
    source_dir.mkdir(parents=True, exist_ok=True)
    figures_dir = work_dir / "figures"
    figures_dir.mkdir(parents=True, exist_ok=True)

    files = find_files_recursive(input_dir)
    json_records: List[Dict[str, Any]] = []
    all_hints: Dict[str, Any] = {}
    pptx_reports: List[Dict[str, Any]] = []
    pdf_reports: List[Dict[str, Any]] = []
    text_sources: List[Dict[str, Any]] = []
    image_files: List[Dict[str, Any]] = []

    fitz = try_import_fitz()

    for f in files:
        p = Path(f["path"])
        ext = f["ext"]
        if ext == ".json":
            try:
                obj = read_json(p)
                dest = inputs_copy / f["relpath"]
                write_json(dest, obj)
                hints = extract_json_hints(obj, prefix=p.stem)
                all_hints.update(hints)
                json_records.append({"relpath": f["relpath"], "pretty_path": str(dest), "content": obj})
            except Exception as exc:
                json_records.append({"relpath": f["relpath"], "error": str(exc)})
        elif ext == ".pptx":
            try:
                info = inspect_pptx(p)
                pptx_reports.append(info)
            except Exception as exc:
                pptx_reports.append({"path": str(p), "error": str(exc)})
        elif ext == ".pdf":
            try:
                if fitz is not None:
                    pdf_reports.append(extract_pdf_with_fitz(p, source_dir, figures_dir, fitz))
                else:
                    pdf_reports.append(extract_pdf_fallback(p, source_dir, figures_dir))
            except Exception as exc:
                pdf_reports.append({"pdf": str(p), "error": str(exc)})
        elif ext in (".md", ".txt", ".csv", ".tsv"):
            try:
                txt = p.read_text(encoding="utf-8", errors="replace")
                dest = source_dir / f"{p.stem}{ext}"
                dest.parent.mkdir(parents=True, exist_ok=True)
                dest.write_text(txt, encoding="utf-8")
                text_sources.append({"relpath": f["relpath"], "saved_path": str(dest), "chars": len(txt), "preview": txt[:1500]})
            except Exception as exc:
                text_sources.append({"relpath": f["relpath"], "error": str(exc)})
        elif ext == ".docx":
            txt = extract_docx_text(p)
            dest = source_dir / f"{p.stem}.txt"
            dest.write_text(txt, encoding="utf-8")
            text_sources.append({"relpath": f["relpath"], "saved_path": str(dest), "chars": len(txt), "preview": txt[:1500]})
        elif ext in (".png", ".jpg", ".jpeg", ".webp", ".svg"):
            image_files.append(f)

    # Save template fingerprints
    fingerprints = {r["path"]: r["fingerprint"] for r in pptx_reports if "fingerprint" in r}
    write_json(work_dir / "template_fingerprint.json", fingerprints)

    font_checks: Dict[str, Any] = {}
    for r in pptx_reports:
        if "theme" in r:
            font_checks[r["path"]] = check_fonts_installed(r["theme"])

    inspect_data = {
        "input_dir": str(input_dir),
        "inspected_at": now_iso(),
        "files": files,
        "hints": all_hints,
        "json_files": [{"relpath": j["relpath"], "pretty_path": j.get("pretty_path")} for j in json_records],
        "pptx": pptx_reports,
        "font_checks": font_checks,
        "pdfs": pdf_reports,
        "text_sources": text_sources,
        "image_files": image_files,
    }
    write_json(work_dir / "inspect.json", inspect_data)

    # Build human/agent readable summary (<=12k chars)
    lines: List[str] = []
    lines.append(f"# pptkit inspect summary\n- input_dir: `{input_dir}`\n- files: {len(files)}")
    for f in files[:40]:
        lines.append(f"  - `{f['relpath']}` ({f['size']} bytes)")

    lines.append("\n## Extracted Hints")
    lines.append("```json\n" + json.dumps(all_hints, ensure_ascii=False, indent=2)[:3000] + "\n```")

    for j in json_records:
        if any(k in j["relpath"].lower() for k in ("case", "material", "workorder")):
            lines.append(f"\n## JSON: `{j['relpath']}`")
            raw_j = json.dumps(j.get("content", {}), ensure_ascii=False, indent=2)
            lines.append("```json\n" + raw_j[:6000] + "\n```")

    for r in pptx_reports:
        lines.append(f"\n## PPTX: `{r['path']}`")
        if "error" in r:
            lines.append(f"- error: {r['error']}")
            continue
        lines.append(f"- size: {r['slide_width_in']}x{r['slide_height_in']} in, slides: {r['slide_count']}, masters: {r['masters_count']}, master_sizes: {r['master_default_sizes']}")
        lines.append(f"- theme: {json.dumps(r['theme'], ensure_ascii=False)}")
        lines.append(f"- font_check: {json.dumps(font_checks.get(r['path'], {}), ensure_ascii=False)}")
        if r.get("footer_candidates"):
            lines.append(f"- footer_candidates: {r['footer_candidates']}")
        lines.append("- layouts:")
        for lay in r["layouts"]:
            ph_str = ", ".join(f"idx={p['idx']}:{p['type']}({p['width_in']}x{p['height_in']}in)" for p in lay["placeholders"])
            lines.append(f"  - [{lay['index']}] `{lay['name']}`: {ph_str}")
        if r["slides"]:
            lines.append("- existing slides:")
            for s in r["slides"]:
                txts = " | ".join(sh["text"].replace("\n", " ")[:80] for sh in s["shapes"] if sh["text"])
                lines.append(f"  - Slide {s['slide']} ({s['layout']}): {txts[:200]}")

    for pr in pdf_reports:
        lines.append(f"\n## PDF: `{pr['pdf']}`")
        if "error" in pr:
            lines.append(f"- error: {pr['error']}")
            continue
        lines.append(f"- extractor: {pr['extractor']}, pages: {pr['page_count']}, fulltext: `{pr['fulltext_path']}`, pages_dir: `{pr['pages_dir']}`")
        if pr.get("ocr_pages"):
            lines.append(f"- ocr_pages: {pr['ocr_pages']}")
        if pr.get("sections"):
            lines.append("- sections: " + "; ".join(f"p{s['page']}:{s['heading']}" for s in pr["sections"][:30]))
        if pr.get("captions"):
            lines.append("- captions & crops:")
            for c in pr["captions"][:30]:
                lines.append(f"  - p{c['page']} {c['label']}: crop=`{c.get('crop_path', 'none')}` ({c.get('crop_method', '-')}) | {c['text'][:120]}")

    for ts in text_sources:
        lines.append(f"\n## Text: `{ts['relpath']}` -> `{ts.get('saved_path')}` ({ts.get('chars')} chars)")
        lines.append(ts.get("preview", "")[:800])

    summary = "\n".join(lines)
    (work_dir / "inspect_summary.md").write_text(summary, encoding="utf-8")
    print(summary[:12000])
    return 0


# ---------------------------------------------------------------------------
# Build helpers
# ---------------------------------------------------------------------------

def resolve_asset_path(spec: Optional[str], input_dir: Path, work_dir: Path) -> Optional[Path]:
    if not spec:
        return None
    p = Path(spec)
    if p.is_absolute() and p.exists():
        return p
    for base in (input_dir, work_dir, Path.cwd()):
        cand = base / spec
        if cand.exists():
            return cand
    return None


def auto_detect_pptx(input_dir: Path, kind: str) -> Optional[Path]:
    if not input_dir.exists():
        return None
    files = [p for p in sorted(input_dir.rglob("*.pptx"))]
    if kind == "template":
        for pat in ("target-template.pptx", "template.pptx"):
            for p in files:
                if p.name.lower() == pat:
                    return p
        for p in files:
            if "template" in p.name.lower():
                return p
    elif kind == "base_deck":
        for pat in ("starting-deck.pptx", "base-deck.pptx", "base.pptx"):
            for p in files:
                if p.name.lower() == pat:
                    return p
        for p in files:
            if "start" in p.name.lower() or "deck" in p.name.lower():
                return p
    return files[0] if (kind == "template" and len(files) == 1) else None


def resolve_layout(prs: Any, spec: Any, role: str, has_image: bool, has_bullets: bool) -> Tuple[Any, str]:
    layouts = list(prs.slide_layouts)
    if isinstance(spec, int) and 0 <= spec < len(layouts):
        return layouts[spec], f"index:{spec}:{layouts[spec].name}"
    if isinstance(spec, str) and spec.strip():
        sl = spec.strip().lower()
        for lay in layouts:
            if lay.name.lower() == sl:
                return lay, f"exact:{lay.name}"
        for lay in layouts:
            if sl in lay.name.lower():
                return lay, f"substr:{lay.name}"

    def ph_types(lay: Any) -> List[str]:
        return [str(ph.placeholder_format.type).upper() for ph in lay.placeholders]

    role_l = (role or "").lower()
    if role_l == "title":
        for lay in layouts:
            pts = ph_types(lay)
            if any("CENTER_TITLE" in t for t in pts):
                return lay, f"role_title:{lay.name}"
        for lay in layouts:
            pts = ph_types(lay)
            if any("TITLE" in t for t in pts) and any("SUBTITLE" in t for t in pts):
                return lay, f"role_title_sub:{lay.name}"

    if has_image and has_bullets:
        for lay in layouts:
            pts = ph_types(lay)
            bodies = [t for t in pts if "BODY" in t or "OBJECT" in t]
            if len(bodies) >= 2:
                return lay, f"role_two_content:{lay.name}"

    if has_image and not has_bullets:
        for lay in layouts:
            pts = ph_types(lay)
            if any("PICTURE" in t for t in pts):
                return lay, f"role_picture:{lay.name}"
        for lay in layouts:
            if "only" in lay.name.lower() and "title" in lay.name.lower():
                return lay, f"role_title_only:{lay.name}"

    for lay in layouts:
        pts = ph_types(lay)
        if any("TITLE" in t for t in pts) and any("BODY" in t or "OBJECT" in t for t in pts):
            return lay, f"role_content:{lay.name}"
    for lay in layouts:
        pts = ph_types(lay)
        if any("TITLE" in t for t in pts):
            return lay, f"role_title_fallback:{lay.name}"
    return layouts[0], f"fallback_0:{layouts[0].name}"


def get_placeholder_by_types(slide_or_layout: Any, keywords: Tuple[str, ...]) -> Optional[Any]:
    for ph in slide_or_layout.placeholders:
        t = str(ph.placeholder_format.type).upper()
        if any(k in t for k in keywords):
            return ph
    return None


def get_body_placeholders(slide_or_layout: Any) -> List[Any]:
    res = []
    for ph in slide_or_layout.placeholders:
        t = str(ph.placeholder_format.type).upper()
        if ("BODY" in t or "OBJECT" in t) and "TITLE" not in t:
            res.append(ph)
    res.sort(key=lambda p: int(p.left))
    return res


def flatten_bullets(items: Any, level: int = 0) -> List[Tuple[int, str]]:
    out: List[Tuple[int, str]] = []
    if not isinstance(items, list):
        if isinstance(items, str) and items.strip():
            out.append((level, items.strip()))
        return out
    for it in items:
        if isinstance(it, str):
            if it.strip():
                out.append((level, it.strip()))
        elif isinstance(it, list):
            out.extend(flatten_bullets(it, level + 1))
        elif isinstance(it, dict):
            txt = str(it.get("text", "")).strip()
            lvl = int(it.get("level", level))
            if txt:
                out.append((lvl, txt))
            if it.get("children"):
                out.extend(flatten_bullets(it["children"], lvl + 1))
    return out


def estimate_text_overflow(
    paragraphs: List[Tuple[int, str]],
    width_emu: int,
    height_emu: int,
    pt: float,
    para_spacing_pt: float = 4.0,
) -> Tuple[bool, float]:
    width_pt = max(20.0, width_emu / EMU_PER_PT)
    height_pt = max(20.0, height_emu / EMU_PER_PT)
    total_lines = 0
    for lvl, txt in paragraphs:
        indent_pt = lvl * 18.0
        eff_w = max(20.0, width_pt - indent_pt - 10.0)
        for seg in (txt.splitlines() or [""]):
            cjk_n = cjk_char_count(seg)
            other_n = max(0, len(seg) - cjk_n)
            est_w = cjk_n * (1.0 * pt) + other_n * (0.52 * pt)
            total_lines += max(1, math.ceil(est_w / eff_w))
    need_pt = total_lines * (1.22 * pt) + max(0, len(paragraphs) - 1) * para_spacing_pt
    return (need_pt > height_pt * 0.96), round(need_pt / height_pt, 3)


def fill_text_frame_bullets(
    tf: Any,
    paragraphs: List[Tuple[int, str]],
    width_emu: int,
    height_emu: int,
    base_pt: float = 18.0,
    min_pt: float = 14.0,
    master_pt: Optional[float] = None,
) -> Dict[str, Any]:
    tf.word_wrap = True
    chosen_pt = base_pt
    shrunk = False
    overflow = False
    ratio = 0.0
    for cand_pt in range(int(base_pt), int(min_pt) - 1, -2):
        ov, ratio = estimate_text_overflow(paragraphs, width_emu, height_emu, float(cand_pt))
        chosen_pt = float(cand_pt)
        if not ov:
            overflow = False
            break
        overflow = True
    if chosen_pt < base_pt or (master_pt is not None and chosen_pt < master_pt):
        shrunk = True

    # Clear existing paragraphs cleanly
    while len(tf.paragraphs) > 1:
        p_el = tf.paragraphs[-1]._p
        p_el.getparent().remove(p_el)
    for idx, (lvl, txt) in enumerate(paragraphs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = txt
        p.level = min(lvl, 4)
        if shrunk:
            for r in p.runs:
                r.font.size = ensure_pptx().util.Pt(chosen_pt)
    return {
        "chosen_pt": chosen_pt,
        "shrunk": chosen_pt < base_pt,
        "overflow_risk": overflow,
        "fill_ratio": ratio,
    }


def fill_title_text(
    shape: Any,
    text: str,
    base_pt: float = 28.0,
    min_pt: float = 20.0,
    master_pt: Optional[float] = None,
) -> Dict[str, Any]:
    tf = shape.text_frame
    tf.word_wrap = True
    paragraphs = [(0, text)]
    chosen_pt = base_pt
    shrunk = False
    overflow = False
    ratio = 0.0
    for cand_pt in range(int(base_pt), int(min_pt) - 1, -2):
        ov, ratio = estimate_text_overflow(paragraphs, int(shape.width), int(shape.height), float(cand_pt), para_spacing_pt=0.0)
        chosen_pt = float(cand_pt)
        if not ov:
            overflow = False
            break
        overflow = True
    if chosen_pt < base_pt or (master_pt is not None and chosen_pt < master_pt):
        shrunk = True
    tf.text = text
    if shrunk:
        Pt = ensure_pptx().util.Pt
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.size = Pt(chosen_pt)
    return {"chosen_pt": chosen_pt, "shrunk": chosen_pt < base_pt, "overflow_risk": overflow, "fill_ratio": ratio}


def image_dimensions(img_path: Path) -> Tuple[int, int]:
    try:
        from pptx.parts.image import Image as PptxImage  # type: ignore
        im = PptxImage.from_file(str(img_path))
        return int(im.size[0]), int(im.size[1])
    except Exception:
        pass
    pil = try_import_pil()
    if pil is not None:
        with pil.open(str(img_path)) as im:
            return int(im.size[0]), int(im.size[1])
    return 1000, 750


def place_image_contain(
    slide: Any,
    img_path: Path,
    box_left: int,
    box_top: int,
    box_width: int,
    box_height: int,
    shape_name: str = "pptkit_image",
) -> Dict[str, Any]:
    px_w, px_h = image_dimensions(img_path)
    px_w = max(1, px_w)
    px_h = max(1, px_h)
    scale = min(box_width / float(px_w), box_height / float(px_h))
    draw_w = int(px_w * scale)
    draw_h = int(px_h * scale)
    draw_l = int(box_left + (box_width - draw_w) / 2)
    draw_t = int(box_top + (box_height - draw_h) / 2)
    pic = slide.shapes.add_picture(str(img_path), draw_l, draw_t, width=draw_w, height=draw_h)
    pic.name = shape_name
    return {
        "path": str(img_path),
        "pixel_size": [px_w, px_h],
        "box_emu": [box_left, box_top, box_width, box_height],
        "placed_emu": [draw_l, draw_t, draw_w, draw_h],
        "cropped": False,
    }


def add_footer_and_slidenum(slide: Any, layout: Any, footer_text: str, slide_num: int, prs_w: int, prs_h: int) -> None:
    from lxml import etree  # type: ignore

    # Clone footer & slide-number placeholders from layout when available
    ftr_layout_ph = get_placeholder_by_types(layout, ("FOOTER",))
    num_layout_ph = get_placeholder_by_types(layout, ("SLIDE_NUMBER",))

    def ensure_cloned(lay_ph: Any, target_types: Tuple[str, ...]) -> Optional[Any]:
        existing = get_placeholder_by_types(slide, target_types)
        if existing is not None:
            return existing
        if lay_ph is None:
            return None
        try:
            slide.shapes.clone_placeholder(lay_ph)
            return get_placeholder_by_types(slide, target_types)
        except Exception:
            try:
                sp_copy = copy.deepcopy(lay_ph._element)
                slide.shapes._spTree.append(sp_copy)
                return get_placeholder_by_types(slide, target_types)
            except Exception:
                return None

    if footer_text:
        ftr_ph = ensure_cloned(ftr_layout_ph, ("FOOTER",))
        if ftr_ph is not None and ftr_ph.has_text_frame:
            ftr_ph.text_frame.text = footer_text
        else:
            Pt = ensure_pptx().util.Pt
            tb = slide.shapes.add_textbox(int(prs_w * 0.05), int(prs_h * 0.935), int(prs_w * 0.65), int(prs_h * 0.04))
            tb.name = "pptkit_footer"
            tb.text_frame.text = footer_text
            for p in tb.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)

    num_ph = ensure_cloned(num_layout_ph, ("SLIDE_NUMBER",))
    if num_ph is not None and num_ph.has_text_frame:
        tf = num_ph.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p_el = p._p
        for child in list(p_el):
            if child.tag.endswith("}r") or child.tag.endswith("}fld"):
                p_el.remove(child)
        a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        fld = etree.SubElement(
            p_el,
            f"{{{a_ns}}}fld",
            id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}",
            type="slidenum",
        )
        rpr = etree.SubElement(fld, f"{{{a_ns}}}rPr", lang="en-US")
        rpr.set("sz", "1000")
        t_el = etree.SubElement(fld, f"{{{a_ns}}}t")
        t_el.text = str(slide_num)


def remove_unused_placeholders(slide: Any) -> None:
    keep_types = ("FOOTER", "SLIDE_NUMBER", "DATE")
    for ph in list(slide.placeholders):
        t = str(ph.placeholder_format.type).upper()
        if any(k in t for k in keep_types):
            continue
        has_txt = ph.has_text_frame and bool(ph.text_frame.text.strip())
        has_tbl = getattr(ph, "has_table", False)
        if not has_txt and not has_tbl:
            try:
                sp = ph._element
                sp.getparent().remove(sp)
            except Exception:
                pass


def apply_run_preserving_replace(tf: Any, find_str: str, repl_str: str) -> int:
    if not find_str:
        return 0
    hits = 0
    for p in tf.paragraphs:
        if find_str not in p.text:
            continue
        replaced_in_run = False
        for r in p.runs:
            if find_str in r.text:
                r.text = r.text.replace(find_str, repl_str)
                hits += 1
                replaced_in_run = True
        if not replaced_in_run and p.runs:
            full = p.text
            new_full = full.replace(find_str, repl_str)
            if new_full != full:
                p.runs[0].text = new_full
                for r in p.runs[1:]:
                    r.text = ""
                hits += 1
        elif not p.runs:
            p.text = p.text.replace(find_str, repl_str)
            hits += 1
    return hits


def render_custom_pdf_clip(pdf_path: Path, page_num: int, clip: Optional[List[float]], out_png: Path) -> Optional[Path]:
    fitz = try_import_fitz()
    if fitz is None or not pdf_path.exists():
        return None
    doc = fitz.open(str(pdf_path))
    if page_num < 1 or page_num > len(doc):
        return None
    page = doc[page_num - 1]
    out_png.parent.mkdir(parents=True, exist_ok=True)
    mat = fitz.Matrix(2.0, 2.0)
    if clip and len(clip) == 4:
        rect = fitz.Rect(clip[0], clip[1], clip[2], clip[3])
        pix = page.get_pixmap(matrix=mat, clip=rect)
    else:
        pix = page.get_pixmap(matrix=mat)
    pix.save(str(out_png))
    return out_png


def resolve_slide_image(img_spec: Any, slide_id: str, input_dir: Path, work_dir: Path) -> Tuple[Optional[Path], Optional[str]]:
    if not isinstance(img_spec, dict):
        return None, None
    if img_spec.get("path"):
        p = resolve_asset_path(str(img_spec["path"]), input_dir, work_dir)
        if p and p.exists():
            return p, None
        return None, f"missing_figure:{img_spec['path']}"
    if img_spec.get("pdf") and img_spec.get("page"):
        pdf_p = resolve_asset_path(str(img_spec["pdf"]), input_dir, work_dir)
        if pdf_p:
            out_png = work_dir / "figures" / f"custom_{slide_id}_p{img_spec['page']}.png"
            rendered = render_custom_pdf_clip(pdf_p, int(img_spec["page"]), img_spec.get("clip"), out_png)
            if rendered and rendered.exists():
                return rendered, None
        return None, f"missing_figure_pdf:{img_spec.get('pdf')}:p{img_spec.get('page')}"
    return None, "invalid_image_spec"


def build_table_on_slide(slide: Any, table_spec: Dict[str, Any], left: int, top: int, width: int, height: int) -> Dict[str, Any]:
    Pt = ensure_pptx().util.Pt
    header = table_spec.get("header") or []
    rows = table_spec.get("rows") or []
    all_rows = ([header] if header else []) + list(rows)
    if not all_rows:
        return {"rows": 0, "cols": 0, "too_many_rows": False}
    n_rows = len(all_rows)
    n_cols = max(len(r) for r in all_rows)
    row_h = min(int(height / max(1, n_rows)), int(0.48 * EMU_PER_INCH))
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, left, top, width, row_h * n_rows)
    tbl_shape.name = "pptkit_table"
    tbl = tbl_shape.table
    font_pt = 12 if n_rows <= 8 else 11
    for r_i, row in enumerate(all_rows):
        for c_i in range(n_cols):
            val = str(row[c_i]) if c_i < len(row) else ""
            cell = tbl.cell(r_i, c_i)
            cell.text = val
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(font_pt)
                    if header and r_i == 0:
                        run.font.bold = True
    return {"rows": n_rows, "cols": n_cols, "too_many_rows": len(rows) > 12}


def set_slide_notes(slide: Any, notes_text: str, sources: List[Dict[str, Any]]) -> None:
    parts: List[str] = []
    if notes_text and notes_text.strip():
        parts.append(notes_text.strip())
    if sources:
        src_lines = []
        for s in sources:
            loc = s.get("locator", "")
            kind = s.get("kind", "")
            q = s.get("quote", "")
            src_lines.append(f"- [{kind}] {loc}" + (f' | "{q[:140]}"' if q else ""))
        parts.append("[Sources]\n" + "\n".join(src_lines))
    if parts:
        slide.notes_slide.notes_text_frame.text = "\n\n".join(parts)


def slide_text_snapshot(slide: Any) -> List[str]:
    lines: List[str] = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                lines.append(f"[{sh.name}] {t}")
        elif sh.has_table:
            for r in sh.table.rows:
                lines.append(" | ".join(c.text.strip() for c in r.cells))
    return lines


def cmd_build(args: argparse.Namespace) -> int:
    pptx = ensure_pptx()
    Pt = pptx.util.Pt
    input_dir = resolve_input_dir(args.input)
    work_dir = Path(args.work)
    work_dir.mkdir(parents=True, exist_ok=True)
    out_pptx = Path(args.out)
    out_dir = out_pptx.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    plan_path = Path(args.plan)
    plan = read_json(plan_path)
    mode = str(plan.get("mode", "generate")).lower()
    slides_spec = plan.get("slides") or []

    exceptions: List[Dict[str, Any]] = list(plan.get("exceptions") or [])

    # Resolve template / base_deck
    tmpl_path = resolve_asset_path(plan.get("template"), input_dir, work_dir) or auto_detect_pptx(input_dir, "template")
    base_path = resolve_asset_path(plan.get("base_deck"), input_dir, work_dir) or auto_detect_pptx(input_dir, "base_deck")

    if mode == "edit":
        if not base_path or not base_path.exists():
            exceptions.append({"code": "missing_base_deck", "severity": "error", "message": "edit mode requested without valid starting-deck.pptx", "slide": None})
            write_json(work_dir / "build_report.json", {"status": "failed", "exceptions": exceptions})
            print("ERROR: missing_base_deck for edit mode", file=sys.stderr)
            return 2
        prs = pptx.Presentation(str(base_path))
        source_pptx_used = str(base_path)
    else:
        if tmpl_path and tmpl_path.exists():
            prs = pptx.Presentation(str(tmpl_path))
            source_pptx_used = str(tmpl_path)
        else:
            prs = pptx.Presentation()
            prs.slide_width = int(13.333 * EMU_PER_INCH)
            prs.slide_height = int(7.5 * EMU_PER_INCH)
            source_pptx_used = "python-pptx-default-16x9"
            exceptions.append({"code": "missing_template", "severity": "warn", "message": "target-template.pptx not found; used default 16:9 template", "slide": None})

    prs_w = int(prs.slide_width)
    prs_h = int(prs.slide_height)

    # Detect sample footer text from existing slides before deletion (in generate/adapt)
    footer_text = plan.get("footer_text")
    if footer_text is None:
        for s in prs.slides:
            for sh in s.shapes:
                if sh.is_placeholder and "FOOTER" in str(sh.placeholder_format.type).upper() and sh.has_text_frame and sh.text_frame.text.strip():
                    footer_text = sh.text_frame.text.strip()
                    break
            if footer_text:
                break
        if footer_text is None:
            for s in prs.slides:
                for sh in s.shapes:
                    if sh.top > prs_h * 0.85 and sh.has_text_frame:
                        txt = sh.text_frame.text.strip()
                        if txt and not txt.isdigit():
                            footer_text = txt
                            break
                if footer_text:
                    break
    footer_text = footer_text or ""

    master_sizes = extract_master_default_sizes(prs)
    raw_title_pt = float(master_sizes.get("title_pt") or 28.0)
    raw_body_pt = float(master_sizes.get("body_pt") or 18.0)
    default_title_pt = min(30.0, raw_title_pt)
    default_body_pt = min(20.0, raw_body_pt)

    # Snapshot base slides in edit mode
    base_slide_count = len(prs.slides)
    existing_sldIds = list(prs.slides._sldIdLst)
    existing_slides = list(prs.slides)

    if mode != "edit":
        for sldId in existing_sldIds:
            prs.part.drop_rel(sldId.rId)
            prs.slides._sldIdLst.remove(sldId)

    build_slides_report: List[Dict[str, Any]] = []
    change_entries: List[Dict[str, Any]] = []
    kept_1based_used: set = set()

    # In edit mode, remember original sldId objects to reorder/keep/drop
    ordered_sldIds: List[Any] = []

    for out_idx, spec in enumerate(slides_spec, 1):
        sid = str(spec.get("id") or f"S{out_idx}")
        role = str(spec.get("role") or "content")
        keep_num = spec.get("keep_slide")
        edits = spec.get("edits") or []
        sources = spec.get("sources") or []
        show_source_line = plan.get("show_source_line", True)

        if mode == "edit" and keep_num is not None:
            k_idx = int(keep_num)
            if k_idx < 1 or k_idx > base_slide_count:
                exceptions.append({"code": "invalid_keep_slide", "severity": "error", "message": f"keep_slide={k_idx} out of range 1..{base_slide_count}", "slide": out_idx})
                continue
            kept_1based_used.add(k_idx)
            slide = existing_slides[k_idx - 1]
            sldId = existing_sldIds[k_idx - 1]
            ordered_sldIds.append(sldId)

            if not edits:
                # Strictly preserve untouched slide XML
                build_slides_report.append({
                    "slide": out_idx,
                    "id": sid,
                    "role": role,
                    "change": "kept",
                    "keep_slide": k_idx,
                    "layout": slide.slide_layout.name,
                    "layout_reason": "kept_existing",
                    "overflow_risk": False,
                    "shrunk": False,
                    "untouched_xml": True,
                })
                change_entries.append({
                    "slide": out_idx,
                    "id": sid,
                    "change": "kept",
                    "from_slide": k_idx,
                    "change_reason": spec.get("change_reason", "Unchanged from starting deck"),
                })
                continue

            # Apply edits to kept slide
            edit_hits = 0
            title_info: Dict[str, Any] = {}
            body_info: Dict[str, Any] = {}
            img_info: Optional[Dict[str, Any]] = None
            for ed in edits:
                op = str(ed.get("op", "")).lower()
                if op == "replace_text":
                    find_s = str(ed.get("find", ""))
                    repl_s = str(ed.get("replace", ""))
                    for sh in slide.shapes:
                        if sh.has_text_frame:
                            edit_hits += apply_run_preserving_replace(sh.text_frame, find_s, repl_s)
                        elif sh.has_table:
                            for r in sh.table.rows:
                                for c in r.cells:
                                    edit_hits += apply_run_preserving_replace(c.text_frame, find_s, repl_s)
                    if ed.get("include_notes") and slide.has_notes_slide:
                        edit_hits += apply_run_preserving_replace(slide.notes_slide.notes_text_frame, find_s, repl_s)
                elif op == "set_title":
                    t_ph = get_placeholder_by_types(slide, ("TITLE", "CENTER_TITLE"))
                    if t_ph is not None:
                        title_info = fill_title_text(t_ph, str(ed.get("text", "")), base_pt=default_title_pt)
                        edit_hits += 1
                elif op == "set_bullets":
                    paras = flatten_bullets(ed.get("bullets") or [])
                    b_phs = get_body_placeholders(slide)
                    target_sh = b_phs[0] if b_phs else None
                    if target_sh is None:
                        for sh in slide.shapes:
                            if sh.has_text_frame and not sh.is_placeholder and sh.name != "pptkit_source_line":
                                target_sh = sh
                                break
                    if target_sh is not None:
                        body_info = fill_text_frame_bullets(target_sh.text_frame, paras, int(target_sh.width), int(target_sh.height), base_pt=default_body_pt, master_pt=raw_body_pt)
                        edit_hits += 1
                elif op == "set_notes":
                    set_slide_notes(slide, str(ed.get("text", "")), sources)
                    edit_hits += 1
                elif op == "replace_image":
                    img_path, img_err = resolve_slide_image(ed, sid, input_dir, work_dir)
                    if img_err:
                        exceptions.append({"code": "missing_figure", "severity": "warn", "message": img_err, "slide": out_idx})
                    elif img_path is not None:
                        box = [int(prs_w * 0.48), int(prs_h * 0.22), int(prs_w * 0.46), int(prs_h * 0.58)]
                        for sh in list(slide.shapes):
                            if "PICTURE" in str(sh.shape_type).upper():
                                box = [int(sh.left), int(sh.top), int(sh.width), int(sh.height)]
                                sp = sh._element
                                sp.getparent().remove(sp)
                                break
                        img_info = place_image_contain(slide, img_path, box[0], box[1], box[2], box[3])
                        edit_hits += 1

            # Update notes if specified at slide level
            if spec.get("notes"):
                set_slide_notes(slide, str(spec["notes"]), sources)
            # Add source line if sources present and not already present
            if show_source_line and sources and role.lower() != "title":
                loc_str = "; ".join(str(s.get("locator", "")) for s in sources if s.get("locator"))
                if loc_str:
                    existing_src = next((sh for sh in slide.shapes if sh.name == "pptkit_source_line"), None)
                    if existing_src is None:
                        src_top = int(prs_h * 0.885)
                        existing_src = slide.shapes.add_textbox(int(prs_w * 0.05), src_top, int(prs_w * 0.90), int(prs_h * 0.04))
                        existing_src.name = "pptkit_source_line"
                    existing_src.text_frame.text = f"来源/Source: {loc_str}"
                    for p in existing_src.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.size = Pt(9)

            build_slides_report.append({
                "slide": out_idx,
                "id": sid,
                "role": role,
                "change": "edited",
                "keep_slide": k_idx,
                "edit_hits": edit_hits,
                "layout": slide.slide_layout.name,
                "layout_reason": "edited_existing",
                "title_info": title_info,
                "body_info": body_info,
                "image_info": img_info,
                "overflow_risk": bool(title_info.get("overflow_risk") or body_info.get("overflow_risk")),
                "shrunk": bool(title_info.get("shrunk") or body_info.get("shrunk")),
                "untouched_xml": False,
            })
            change_entries.append({
                "slide": out_idx,
                "id": sid,
                "change": "edited",
                "from_slide": k_idx,
                "edit_hits": edit_hits,
                "change_reason": spec.get("change_reason", "Edited per plan"),
            })
            continue

        # New slide (generate/adapt or added in edit mode)
        has_image = bool(spec.get("image"))
        has_bullets = bool(spec.get("bullets"))
        has_table = bool(spec.get("table"))
        layout, layout_reason = resolve_layout(prs, spec.get("layout"), role, has_image, has_bullets)
        slide = prs.slides.add_slide(layout)
        if mode == "edit":
            # Grab the newly appended sldId
            ordered_sldIds.append(prs.slides._sldIdLst[-1])

        # Title & Subtitle
        title_txt = str(spec.get("title") or "").strip()
        title_info = {}
        t_ph = get_placeholder_by_types(slide, ("TITLE", "CENTER_TITLE"))
        if title_txt:
            if t_ph is not None:
                title_info = fill_title_text(t_ph, title_txt, base_pt=default_title_pt, master_pt=raw_title_pt)
            else:
                tb = slide.shapes.add_textbox(int(prs_w * 0.06), int(prs_h * 0.05), int(prs_w * 0.88), int(prs_h * 0.12))
                tb.name = "pptkit_title"
                title_info = fill_title_text(tb, title_txt, base_pt=default_title_pt, master_pt=raw_title_pt)

        sub_txt = str(spec.get("subtitle") or "").strip()
        if sub_txt:
            sub_ph = get_placeholder_by_types(slide, ("SUBTITLE",))
            if sub_ph is not None:
                sub_ph.text_frame.text = sub_txt
            elif role.lower() == "title":
                tb = slide.shapes.add_textbox(int(prs_w * 0.10), int(prs_h * 0.50), int(prs_w * 0.80), int(prs_h * 0.18))
                tb.name = "pptkit_subtitle"
                tb.text_frame.word_wrap = True
                tb.text_frame.text = sub_txt

        # Determine content area geometry
        b_phs = get_body_placeholders(slide)
        if b_phs:
            c_left = min(int(p.left) for p in b_phs)
            c_top = min(int(p.top) for p in b_phs)
            c_right = max(int(p.left + p.width) for p in b_phs)
            c_bottom = max(int(p.top + p.height) for p in b_phs)
            c_width = max(int(prs_w * 0.5), c_right - c_left)
            c_height = max(int(prs_h * 0.4), min(int(prs_h * 0.68), c_bottom - c_top))
        else:
            c_left = int(prs_w * 0.06)
            c_top = int(prs_h * 0.20)
            c_width = int(prs_w * 0.88)
            c_height = int(prs_h * 0.66)

        # Leave room above footer for source line
        max_content_bottom = int(prs_h * 0.87)
        if c_top + c_height > max_content_bottom:
            c_height = max(int(prs_h * 0.35), max_content_bottom - c_top)

        body_info = {}
        img_info = None
        table_info = None
        slot_shortage = False

        # Resolve image if provided
        img_path: Optional[Path] = None
        if has_image:
            img_path, img_err = resolve_slide_image(spec["image"], sid, input_dir, work_dir)
            if img_err:
                exceptions.append({"code": "missing_figure", "severity": "warn", "message": img_err, "slide": out_idx})

        paras = flatten_bullets(spec.get("bullets") or [])

        if has_table:
            tbl_spec = spec["table"]
            if paras:
                # Bullets on top or left, table on right/bottom
                left_w = int(c_width * 0.38)
                right_l = c_left + left_w + int(prs_w * 0.02)
                right_w = c_width - left_w - int(prs_w * 0.02)
                if b_phs:
                    b_phs[0].left, b_phs[0].top, b_phs[0].width, b_phs[0].height = c_left, c_top, left_w, c_height
                    body_info = fill_text_frame_bullets(b_phs[0].text_frame, paras, left_w, c_height, base_pt=min(16.0, default_body_pt), master_pt=raw_body_pt)
                else:
                    slot_shortage = True
                    tb = slide.shapes.add_textbox(c_left, c_top, left_w, c_height)
                    tb.name = "pptkit_body"
                    body_info = fill_text_frame_bullets(tb.text_frame, paras, left_w, c_height, base_pt=min(16.0, default_body_pt), master_pt=raw_body_pt)
                table_info = build_table_on_slide(slide, tbl_spec, right_l, c_top, right_w, c_height)
            else:
                table_info = build_table_on_slide(slide, tbl_spec, c_left, c_top, c_width, c_height)
            if table_info and table_info.get("too_many_rows"):
                exceptions.append({"code": "slot_shortage", "severity": "warn", "message": f"Table has {table_info['rows']} rows (>12)", "slide": out_idx})

        elif img_path is not None and paras:
            # Split area: 45% left bullets, 55% right image (or two-content placeholders)
            gap = int(prs_w * 0.02)
            if len(b_phs) >= 2:
                b_left_ph, b_right_ph = b_phs[0], b_phs[1]
                body_info = fill_text_frame_bullets(b_left_ph.text_frame, paras, int(b_left_ph.width), int(b_left_ph.height), base_pt=default_body_pt, master_pt=raw_body_pt)
                img_box = [int(b_right_ph.left), int(b_right_ph.top), int(b_right_ph.width), int(b_right_ph.height) - int(prs_h * 0.06)]
                # Remove right placeholder so it doesn't sit behind/empty
                sp_r = b_right_ph._element
                sp_r.getparent().remove(sp_r)
            else:
                left_w = int(c_width * 0.44)
                right_l = c_left + left_w + gap
                right_w = c_width - left_w - gap
                if b_phs:
                    b_phs[0].left, b_phs[0].top, b_phs[0].width, b_phs[0].height = c_left, c_top, left_w, c_height
                    body_info = fill_text_frame_bullets(b_phs[0].text_frame, paras, left_w, c_height, base_pt=default_body_pt, master_pt=raw_body_pt)
                else:
                    slot_shortage = True
                    tb = slide.shapes.add_textbox(c_left, c_top, left_w, c_height)
                    tb.name = "pptkit_body"
                    body_info = fill_text_frame_bullets(tb.text_frame, paras, left_w, c_height, base_pt=default_body_pt, master_pt=raw_body_pt)
                img_box = [right_l, c_top, right_w, c_height - int(prs_h * 0.06)]

            img_info = place_image_contain(slide, img_path, img_box[0], img_box[1], img_box[2], img_box[3])
            cap_txt = str(spec["image"].get("caption") or "").strip()
            cap_src = str(spec["image"].get("source") or "").strip()
            full_cap = (cap_txt + (f" ({cap_src})" if cap_src and cap_src not in cap_txt else "")).strip()
            if full_cap:
                cap_top = img_box[1] + img_box[3] + int(prs_h * 0.008)
                cap_tb = slide.shapes.add_textbox(img_box[0], cap_top, img_box[2], int(prs_h * 0.055))
                cap_tb.name = "pptkit_caption"
                cap_tb.text_frame.word_wrap = True
                cap_tb.text_frame.text = full_cap
                for p in cap_tb.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(10)

        elif img_path is not None:
            # Image-only slide
            pic_ph = get_placeholder_by_types(slide, ("PICTURE",))
            if pic_ph is not None:
                img_box = [int(pic_ph.left), int(pic_ph.top), int(pic_ph.width), int(pic_ph.height) - int(prs_h * 0.06)]
                sp_p = pic_ph._element
                sp_p.getparent().remove(sp_p)
            else:
                img_box = [c_left, c_top, c_width, c_height - int(prs_h * 0.06)]
            img_info = place_image_contain(slide, img_path, img_box[0], img_box[1], img_box[2], img_box[3])
            cap_txt = str(spec["image"].get("caption") or "").strip()
            cap_src = str(spec["image"].get("source") or "").strip()
            full_cap = (cap_txt + (f" ({cap_src})" if cap_src and cap_src not in cap_txt else "")).strip()
            if full_cap:
                cap_top = img_box[1] + img_box[3] + int(prs_h * 0.008)
                cap_tb = slide.shapes.add_textbox(img_box[0], cap_top, img_box[2], int(prs_h * 0.055))
                cap_tb.name = "pptkit_caption"
                cap_tb.text_frame.word_wrap = True
                cap_tb.text_frame.text = full_cap
                for p in cap_tb.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(11)

        elif paras:
            if b_phs:
                ph = b_phs[0]
                body_info = fill_text_frame_bullets(ph.text_frame, paras, int(ph.width), int(ph.height), base_pt=default_body_pt, master_pt=raw_body_pt)
            else:
                if role.lower() != "title":
                    slot_shortage = True
                tb = slide.shapes.add_textbox(c_left, c_top, c_width, c_height)
                tb.name = "pptkit_body"
                body_info = fill_text_frame_bullets(tb.text_frame, paras, c_width, c_height, base_pt=default_body_pt, master_pt=raw_body_pt)

        if slot_shortage:
            exceptions.append({"code": "slot_shortage", "severity": "warn", "message": f"Layout '{layout.name}' lacked body placeholder; used content-area textbox", "slide": out_idx})

        remove_unused_placeholders(slide)
        add_footer_and_slidenum(slide, layout, footer_text, out_idx, prs_w, prs_h)

        # Source line above footer on non-title slides
        if show_source_line and role.lower() != "title" and sources:
            loc_str = "; ".join(str(s.get("locator", "")) for s in sources if s.get("locator"))
            if loc_str:
                ftr_ph = get_placeholder_by_types(slide, ("FOOTER", "SLIDE_NUMBER"))
                src_top = (int(ftr_ph.top) - int(prs_h * 0.042)) if ftr_ph is not None else int(prs_h * 0.885)
                src_tb = slide.shapes.add_textbox(int(prs_w * 0.05), src_top, int(prs_w * 0.90), int(prs_h * 0.038))
                src_tb.name = "pptkit_source_line"
                src_tb.text_frame.word_wrap = True
                src_tb.text_frame.text = f"来源/Source: {loc_str}"
                for p in src_tb.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(9)

        set_slide_notes(slide, str(spec.get("notes") or ""), sources)

        build_slides_report.append({
            "slide": out_idx,
            "id": sid,
            "role": role,
            "change": "new",
            "layout": layout.name,
            "layout_reason": layout_reason,
            "title_info": title_info,
            "body_info": body_info,
            "image_info": img_info,
            "table_info": table_info,
            "slot_shortage": slot_shortage,
            "overflow_risk": bool(title_info.get("overflow_risk") or body_info.get("overflow_risk")),
            "shrunk": bool(title_info.get("shrunk") or body_info.get("shrunk")),
        })
        change_entries.append({
            "slide": out_idx,
            "id": sid,
            "change": "new",
            "from_slide": None,
            "change_reason": spec.get("change_reason", "Generated from plan"),
        })

    # Reorder & drop unreferenced slides in edit mode
    deleted_slides: List[int] = []
    if mode == "edit":
        for k_idx in range(1, base_slide_count + 1):
            if k_idx not in kept_1based_used:
                deleted_slides.append(k_idx)
                change_entries.append({
                    "slide": None,
                    "id": f"BASE_{k_idx}",
                    "change": "deleted",
                    "from_slide": k_idx,
                    "change_reason": "Omitted from edited deck plan",
                })
        sldIdLst = prs.slides._sldIdLst
        keep_set = set(ordered_sldIds)
        for sldId in list(sldIdLst):
            if sldId not in keep_set:
                prs.part.drop_rel(sldId.rId)
            sldIdLst.remove(sldId)
        for sldId in ordered_sldIds:
            sldIdLst.append(sldId)

    # Versioning & change_log.jsonl
    versions_dir = out_dir / "versions"
    versions_dir.mkdir(parents=True, exist_ok=True)
    changelog_jsonl = out_dir / "change_log.jsonl"
    existing_log_count = 0
    if changelog_jsonl.exists():
        existing_log_count = len([ln for ln in changelog_jsonl.read_text(encoding="utf-8").splitlines() if ln.strip()])

    if out_pptx.exists():
        prev_v = max(1, existing_log_count)
        prev_pptx_backup = versions_dir / f"presentation_v{prev_v}.pptx"
        while prev_pptx_backup.exists():
            prev_v += 1
            prev_pptx_backup = versions_dir / f"presentation_v{prev_v}.pptx"
        shutil.move(str(out_pptx), str(prev_pptx_backup))
        prev_plan = out_dir / "deck_plan.json"
        if prev_plan.exists():
            shutil.copy2(str(prev_plan), str(versions_dir / f"deck_plan_v{prev_v}.json"))
        cur_version = prev_v + 1
    else:
        cur_version = existing_log_count + 1

    prs.save(str(out_pptx))
    shutil.copy2(str(plan_path), str(out_dir / "deck_plan.json"))

    log_entry = {
        "version": cur_version,
        "time": now_iso(),
        "mode": mode,
        "plan_sha256": sha256_file(plan_path),
        "revision_note": plan.get("revision_note") or f"Build v{cur_version} ({mode})",
        "deleted_base_slides": deleted_slides,
        "changes": change_entries,
    }
    with changelog_jsonl.open("a", encoding="utf-8") as f:
        f.write(json.dumps(log_entry, ensure_ascii=False) + "\n")

    build_report = {
        "status": "completed",
        "built_at": now_iso(),
        "version": cur_version,
        "mode": mode,
        "source_pptx_used": source_pptx_used,
        "output_pptx": str(out_pptx),
        "slide_count": len(prs.slides),
        "deleted_base_slides": deleted_slides,
        "slides": build_slides_report,
        "exceptions": exceptions,
    }
    write_json(work_dir / "build_report.json", build_report)
    print(f"Built {out_pptx} (v{cur_version}, mode={mode}, slides={len(prs.slides)}, exceptions={len(exceptions)})")
    return 0


# ---------------------------------------------------------------------------
# Export (LibreOffice -> PDF -> PNG previews)
# ---------------------------------------------------------------------------

def find_soffice() -> Optional[str]:
    env_p = os.environ.get("PPTKIT_SOFFICE", "").strip()
    if env_p and Path(env_p).exists():
        return env_p
    for cand in ("soffice", "libreoffice"):
        p = shutil.which(cand)
        if p:
            return p
    extra_paths = [
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/Volumes/LibreOffice/LibreOffice.app/Contents/MacOS/soffice",
    ]
    for p in extra_paths:
        if Path(p).exists():
            return p
    for base in Path("/opt").glob("libreoffice*/program/soffice"):
        if base.exists():
            return str(base)
    return None


def cmd_export(args: argparse.Namespace) -> int:
    pptx_path = Path(args.pptx)
    out_dir = Path(args.output)
    work_dir = Path(args.work)
    out_dir.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)
    preview_dir = out_dir / "preview"
    preview_dir.mkdir(parents=True, exist_ok=True)

    # Clear stale previews
    for old in preview_dir.glob("slide_*.png"):
        try:
            old.unlink()
        except Exception:
            pass

    soffice = find_soffice()
    report: Dict[str, Any] = {
        "pptx": str(pptx_path),
        "pdf": None,
        "previews": [],
        "renderer": None,
        "renderer_version": None,
        "status": "failed",
        "error": None,
    }
    if not soffice:
        report["error"] = "LibreOffice (soffice) not found on PATH or standard paths"
        write_json(work_dir / "export_report.json", report)
        print(f"EXPORT WARNING: {report['error']}")
        return 0

    env = os.environ.copy()
    home_dir = Path(env.get("HOME", "/tmp"))
    if not os.access(str(home_dir), os.W_OK):
        env["HOME"] = "/tmp"
    lo_profile = f"file:///tmp/lo_profile_{os.getpid()}"

    try:
        ver_proc = subprocess.run([soffice, "--version"], capture_output=True, text=True, timeout=15, env=env)
        report["renderer"] = soffice
        report["renderer_version"] = (ver_proc.stdout or ver_proc.stderr).strip()
    except Exception:
        report["renderer"] = soffice

    try:
        proc = subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={lo_profile}",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(out_dir),
                str(pptx_path),
            ],
            capture_output=True,
            text=True,
            timeout=240,
            env=env,
        )
        expected_pdf = out_dir / f"{pptx_path.stem}.pdf"
        if proc.returncode != 0 or not expected_pdf.exists():
            report["error"] = f"soffice failed (rc={proc.returncode}): {(proc.stderr or proc.stdout)[:400]}"
            write_json(work_dir / "export_report.json", report)
            print(f"EXPORT WARNING: {report['error']}")
            return 0
        report["pdf"] = str(expected_pdf)
    except Exception as exc:
        report["error"] = f"soffice exception: {exc}"
        write_json(work_dir / "export_report.json", report)
        print(f"EXPORT WARNING: {report['error']}")
        return 0

    # Render PNG previews
    pdf_path = Path(report["pdf"])
    fitz = try_import_fitz()
    previews: List[str] = []
    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
            for i, page in enumerate(doc, 1):
                pix = page.get_pixmap(matrix=fitz.Matrix(1.2, 1.2))
                out_png = preview_dir / f"slide_{i:02d}.png"
                pix.save(str(out_png))
                previews.append(str(out_png))
        except Exception as exc:
            report["preview_error"] = str(exc)
    if not previews:
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            try:
                prefix = preview_dir / "slide"
                subprocess.run([pdftoppm, "-png", "-r", "80", str(pdf_path), str(prefix)], check=True, timeout=120)
                for idx_p, png in enumerate(sorted(preview_dir.glob("slide-*.png")), 1):
                    target = preview_dir / f"slide_{idx_p:02d}.png"
                    png.rename(target)
                    previews.append(str(target))
            except Exception as exc:
                report["preview_error"] = str(exc)

    report["previews"] = previews
    report["status"] = "completed" if previews or pdf_path.exists() else "partial"
    write_json(work_dir / "export_report.json", report)
    print(f"Exported PDF={report['pdf']} previews={len(previews)} renderer={report['renderer_version']}")
    return 0


# ---------------------------------------------------------------------------
# Compliance checks
# ---------------------------------------------------------------------------

def build_source_corpus(input_dir: Path, work_dir: Path) -> str:
    parts: List[str] = []
    src_dir = work_dir / "source"
    if src_dir.exists():
        for txt_f in sorted(src_dir.rglob("*.txt")):
            if txt_f.name == "fulltext.txt" or txt_f.parent == src_dir:
                try:
                    parts.append(txt_f.read_text(encoding="utf-8", errors="replace"))
                except Exception:
                    pass
        for md_f in sorted(src_dir.rglob("*.md")):
            try:
                parts.append(md_f.read_text(encoding="utf-8", errors="replace"))
            except Exception:
                pass
    for _, obj in read_all_input_jsons(input_dir):
        strs: List[str] = []
        collect_text_strings(obj, strs)
        parts.append("\n".join(strs))
    # Include starting deck text if present
    pptx = ensure_pptx()
    if input_dir.exists():
        for p in sorted(input_dir.rglob("*.pptx")):
            try:
                prs = pptx.Presentation(str(p))
                for s in prs.slides:
                    for sh in s.shapes:
                        if sh.has_text_frame:
                            parts.append(sh.text_frame.text)
                        elif sh.has_table:
                            for r in sh.table.rows:
                                for c in r.cells:
                                    parts.append(c.text)
            except Exception:
                pass
    return normalize_text("\n".join(parts))


def quote_matches_corpus(quote: str, corpus_norm: str) -> Tuple[bool, str]:
    qn = normalize_text(quote)
    if not qn:
        return False, "empty_quote"
    if qn in corpus_norm:
        return True, "exact_substring"
    cjk_n = cjk_char_count(qn)
    if cjk_n >= len(qn) * 0.35:
        q_ns = qn.replace(" ", "")
        c_ns = corpus_norm.replace(" ", "")
        if len(q_ns) <= 8:
            return (q_ns in c_ns), "cjk_short"
        shingles = [q_ns[i:i + 8] for i in range(len(q_ns) - 7)]
        hits = sum(1 for sh in shingles if sh in c_ns)
        ratio = hits / max(1, len(shingles))
        return (ratio >= 0.8), f"cjk_shingle:{round(ratio, 2)}"
    words = qn.split()
    if len(words) < 5:
        return (qn in corpus_norm), "short_words"
    shingles = [" ".join(words[i:i + 5]) for i in range(len(words) - 4)]
    hits = sum(1 for sh in shingles if sh in corpus_norm)
    ratio = hits / max(1, len(shingles))
    return (ratio >= 0.8), f"word_shingle:{round(ratio, 2)}"


def number_variants(tok: str) -> List[str]:
    t = tok.strip()
    cands = {t, t.rstrip("%"), t.replace(",", ""), t.replace(",", "").rstrip("%")}
    expanded: set = set()
    for c in cands:
        expanded.add(c)
        if c.startswith("0."):
            expanded.add(c[1:])
        elif c.startswith("."):
            expanded.add("0" + c)
        if c.endswith(".0"):
            expanded.add(c[:-2])
    return [x for x in expanded if x]


def cmd_check(args: argparse.Namespace) -> int:
    pptx = ensure_pptx()
    from lxml import etree  # type: ignore

    pptx_path = Path(args.pptx)
    input_dir = resolve_input_dir(args.input)
    work_dir = Path(args.work)
    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)

    plan = read_json(Path(args.plan)) if args.plan and Path(args.plan).exists() else None
    pdf_path = Path(args.pdf) if args.pdf else (out_dir / f"{pptx_path.stem}.pdf")
    if not pdf_path.exists():
        pdf_path = None

    prs = pptx.Presentation(str(pptx_path))
    prs_w = int(prs.slide_width)
    prs_h = int(prs.slide_height)
    actual_slides = len(prs.slides)
    hints: Dict[str, Any] = {}
    for _, obj in read_all_input_jsons(input_dir):
        hints.update(extract_json_hints(obj))

    checks: Dict[str, Dict[str, Any]] = {}

    # 1. slide_count
    target_sc = plan.get("target_slide_count") if plan else None
    hint_sc = None
    for k, v in hints.items():
        if ("target_slide_count" in k.lower() or "slide_count" in k.lower()) and isinstance(v, int):
            hint_sc = v
            break
    if target_sc is not None:
        ok_plan = (actual_slides == int(target_sc))
        ok_hint = (hint_sc is None or actual_slides == int(hint_sc))
        checks["slide_count"] = {
            "status": "pass" if (ok_plan and ok_hint) else "fail",
            "details": {"actual": actual_slides, "plan_target": target_sc, "workorder_hint": hint_sc},
        }
    else:
        checks["slide_count"] = {
            "status": "warn" if (hint_sc and actual_slides != hint_sc) else "skipped",
            "details": {"actual": actual_slides, "workorder_hint": hint_sc, "reason": "no plan provided"},
        }

    # 2. template_inheritance
    mode = str((plan or {}).get("mode", "generate")).lower()
    ref_pptx = None
    if plan:
        ref_pptx = resolve_asset_path(plan.get("base_deck") if mode == "edit" else plan.get("template"), input_dir, work_dir)
    if ref_pptx is None:
        ref_pptx = auto_detect_pptx(input_dir, "base_deck" if mode == "edit" else "template")

    typeface_overrides = 0
    with zipfile.ZipFile(pptx_path, "r") as zf:
        for name in zf.namelist():
            if re.match(r"ppt/slides/slide\d+\.xml$", name):
                root = etree.fromstring(zf.read(name))
                for el in root.xpath(".//*[@typeface]"):
                    tf = el.get("typeface", "")
                    if tf and not tf.startswith("+mn-") and not tf.startswith("+mj-"):
                        typeface_overrides += 1

    if ref_pptx and ref_pptx.exists():
        ref_fp = pptx_fingerprint(ref_pptx)
        out_fp = pptx_fingerprint(pptx_path)
        ref_m = set(ref_fp["masters"].values())
        out_m = set(out_fp["masters"].values())
        ref_l = set(ref_fp["layouts"].values())
        out_l = set(out_fp["layouts"].values())
        ref_t = set(ref_fp["themes"].values())
        out_t = set(out_fp["themes"].values())
        inherited = ref_m.issubset(out_m) and ref_l.issubset(out_l) and ref_t.issubset(out_t)
        checks["template_inheritance"] = {
            "status": "pass" if (inherited and typeface_overrides == 0) else ("warn" if inherited else "fail"),
            "details": {
                "ref_pptx": str(ref_pptx),
                "masters_preserved": ref_m.issubset(out_m),
                "layouts_preserved": ref_l.issubset(out_l),
                "themes_preserved": ref_t.issubset(out_t),
                "slide_explicit_typeface_overrides": typeface_overrides,
            },
        }
    else:
        checks["template_inheritance"] = {
            "status": "skipped",
            "details": {"reason": "no reference template found", "slide_explicit_typeface_overrides": typeface_overrides},
        }

    # 3. edit_preservation + slide_diff.md
    if mode == "edit" and plan and ref_pptx and ref_pptx.exists():
        base_prs = pptx.Presentation(str(ref_pptx))
        out_fp = pptx_fingerprint(pptx_path)
        ref_fp = pptx_fingerprint(ref_pptx)
        unedited_ok = True
        unedited_results: List[Dict[str, Any]] = []
        diff_lines: List[str] = ["# Slide Diff Report\n"]
        for s_idx, sp in enumerate(plan.get("slides") or [], 1):
            k = sp.get("keep_slide")
            if k is not None and not sp.get("edits"):
                b_key = f"ppt/slides/slide{int(k)}.xml"
                o_key = f"ppt/slides/slide{s_idx}.xml"
                same = (ref_fp["slides"].get(b_key) == out_fp["slides"].get(o_key))
                if not same:
                    unedited_ok = False
                unedited_results.append({"out_slide": s_idx, "base_slide": int(k), "c14n_identical": same})
            elif k is not None and sp.get("edits"):
                b_snap = slide_text_snapshot(base_prs.slides[int(k) - 1]) if 1 <= int(k) <= len(base_prs.slides) else []
                o_snap = slide_text_snapshot(prs.slides[s_idx - 1]) if s_idx <= actual_slides else []
                diff_lines.append(f"## Out Slide {s_idx} (edited from Base Slide {k})")
                diff_lines.extend(difflib.unified_diff(b_snap, o_snap, fromfile=f"base_slide_{k}", tofile=f"out_slide_{s_idx}", lineterm=""))
            else:
                o_snap = slide_text_snapshot(prs.slides[s_idx - 1]) if s_idx <= actual_slides else []
                diff_lines.append(f"## Out Slide {s_idx} (new)")
                diff_lines.extend("+ " + ln for ln in o_snap)

        diff_dir = out_dir / "diff"
        diff_dir.mkdir(parents=True, exist_ok=True)
        diff_path = diff_dir / "slide_diff.md"
        diff_path.write_text("\n".join(diff_lines) + "\n", encoding="utf-8")
        checks["edit_preservation"] = {
            "status": "pass" if unedited_ok else "fail",
            "details": {"unedited_checks": unedited_results, "diff_path": str(diff_path)},
        }
    else:
        checks["edit_preservation"] = {"status": "skipped", "details": {"reason": "not edit mode"}}

    # 4. notes_present
    missing_notes: List[int] = []
    for idx, slide in enumerate(prs.slides, 1):
        role = ""
        if plan and idx <= len(plan.get("slides") or []):
            role = str(plan["slides"][idx - 1].get("role", "")).lower()
        elif idx == 1:
            role = "title"
        if role == "title":
            continue
        ntxt = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                ntxt = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass
        if not ntxt:
            missing_notes.append(idx)
    checks["notes_present"] = {
        "status": "pass" if not missing_notes else "fail",
        "details": {"missing_notes_slides": missing_notes},
    }

    # 5. sources_present & 6. quote_verification
    corpus_norm = build_source_corpus(input_dir, work_dir)
    if plan:
        missing_src: List[int] = []
        quote_issues: List[Dict[str, Any]] = []
        for idx, sp in enumerate(plan.get("slides") or [], 1):
            if str(sp.get("role", "")).lower() == "title":
                continue
            srcs = sp.get("sources") or []
            if not srcs:
                missing_src.append(idx)
            for s in srcs:
                q = str(s.get("quote", "")).strip()
                if q:
                    ok, match_type = quote_matches_corpus(q, corpus_norm)
                    if not ok:
                        quote_issues.append({"slide": idx, "locator": s.get("locator"), "quote": q[:120], "match": match_type})
        checks["sources_present"] = {
            "status": "pass" if not missing_src else "fail",
            "details": {"missing_source_slides": missing_src},
        }
        checks["quote_verification"] = {
            "status": "pass" if not quote_issues else "warn",
            "details": {"unmatched_quotes": quote_issues},
        }
    else:
        checks["sources_present"] = {"status": "fail", "details": {"reason": "no deck_plan provided"}}
        checks["quote_verification"] = {"status": "skipped", "details": {"reason": "no deck_plan provided"}}

    # 7. number_verification (from actual pptx shapes excluding footer/slide_number/pptkit_source_line)
    num_re = re.compile(r"\d+(?:[.,]\d+)*%?")
    unmatched_nums: List[Dict[str, Any]] = []
    total_nums = 0
    for s_idx, slide in enumerate(prs.slides, 1):
        slide_texts: List[str] = []
        for sh in slide.shapes:
            if sh.name in ("pptkit_source_line", "pptkit_footer"):
                continue
            if sh.is_placeholder:
                pt = str(sh.placeholder_format.type).upper()
                if any(k in pt for k in ("FOOTER", "SLIDE_NUMBER", "DATE")):
                    continue
            if sh.has_text_frame:
                slide_texts.append(sh.text_frame.text)
            elif sh.has_table:
                for r in sh.table.rows:
                    for c in r.cells:
                        slide_texts.append(c.text)
        joined = " ".join(slide_texts)
        for m in num_re.finditer(joined):
            tok = m.group(0)
            total_nums += 1
            if not any(v in corpus_norm for v in number_variants(tok)):
                unmatched_nums.append({"slide": s_idx, "token": tok})
    checks["number_verification"] = {
        "status": "pass" if not unmatched_nums else "warn",
        "details": {"total_tokens": total_nums, "unmatched": unmatched_nums},
    }

    # 8. render (PDF checks)
    theme_fonts: List[str] = []
    if ref_pptx and ref_pptx.exists():
        for th in parse_theme_from_pptx(ref_pptx).get("themes", []):
            for k in ("major", "minor"):
                for fn in th.get("fonts", {}).get(k, {}).values():
                    if fn and fn not in theme_fonts:
                        theme_fonts.append(fn)

    fitz = try_import_fitz()
    if pdf_path and pdf_path.exists() and fitz is not None:
        doc = fitz.open(str(pdf_path))
        pdf_pages = len(doc)
        bounds_violations: List[Dict[str, Any]] = []
        title_misses: List[int] = []
        pdf_fonts: set = set()
        for p_idx in range(pdf_pages):
            pg = doc[p_idx]
            pg_txt_norm = normalize_text(pg.get_text("text") or "")
            # Title check
            if p_idx < actual_slides:
                t_ph = get_placeholder_by_types(prs.slides[p_idx], ("TITLE", "CENTER_TITLE"))
                if t_ph is not None and t_ph.has_text_frame and t_ph.text_frame.text.strip():
                    t_norm = normalize_text(t_ph.text_frame.text).replace(" ", "")[:20]
                    if t_norm and t_norm not in pg_txt_norm.replace(" ", ""):
                        title_misses.append(p_idx + 1)
            # Bounds check & fonts
            try:
                tdict = pg.get_text("dict")
                for blk in tdict.get("blocks", []):
                    for ln in blk.get("lines", []):
                        for sp in ln.get("spans", []):
                            if sp.get("font"):
                                pdf_fonts.add(sp["font"])
                            bbox = sp.get("bbox")
                            txt = (sp.get("text") or "").strip()
                            if bbox and txt:
                                if bbox[0] < -2.0 or bbox[1] < -2.0 or bbox[2] > pg.rect.width + 2.0 or bbox[3] > pg.rect.height + 2.0:
                                    bounds_violations.append({"page": p_idx + 1, "text": txt[:50], "bbox": [round(x, 1) for x in bbox]})
            except Exception:
                pass
        font_sub = [tf for tf in theme_fonts if not any(tf.lower() in pf.lower() for pf in pdf_fonts)] if theme_fonts and pdf_fonts else []
        status = "pass"
        if pdf_pages != actual_slides or bounds_violations:
            status = "fail"
        elif title_misses or font_sub:
            status = "warn"
        checks["render"] = {
            "status": status,
            "details": {
                "pdf_path": str(pdf_path),
                "pdf_pages": pdf_pages,
                "slide_count": actual_slides,
                "title_misses": title_misses,
                "bounds_violations": bounds_violations,
                "pdf_fonts": sorted(pdf_fonts),
                "theme_fonts_not_seen_in_pdf": font_sub,
            },
        }
    elif pdf_path and pdf_path.exists():
        checks["render"] = {"status": "warn", "details": {"pdf_path": str(pdf_path), "reason": "PyMuPDF missing for deep PDF inspection"}}
    else:
        checks["render"] = {"status": "warn", "details": {"reason": "no exported PDF found"}}

    # 9. image_integrity
    img_issues: List[Dict[str, Any]] = []
    img_count = 0
    for s_idx, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if "PICTURE" in str(sh.shape_type).upper():
                img_count += 1
                if sh.left < -10000 or sh.top < -10000 or sh.left + sh.width > prs_w + 10000 or sh.top + sh.height > prs_h + 10000:
                    img_issues.append({"slide": s_idx, "shape": sh.name, "issue": "outside_slide_bounds"})
                # Check srcRect crop in XML
                blip = sh._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect")
                if blip is not None and any(blip.get(a) not in (None, "0") for a in ("l", "t", "r", "b")):
                    img_issues.append({"slide": s_idx, "shape": sh.name, "issue": "cropped_srcRect"})
                # Aspect ratio check
                try:
                    px_w, px_h = sh.image.size
                    if px_w > 0 and px_h > 0 and sh.height > 0:
                        nat_ar = px_w / float(px_h)
                        box_ar = sh.width / float(sh.height)
                        if abs(nat_ar - box_ar) / nat_ar > 0.03:
                            img_issues.append({"slide": s_idx, "shape": sh.name, "issue": f"aspect_distortion:{round(nat_ar,3)}vs{round(box_ar,3)}"})
                except Exception:
                    pass
    checks["image_integrity"] = {
        "status": "pass" if not img_issues else "fail",
        "details": {"image_count": img_count, "issues": img_issues},
    }

    # 10. overflow
    build_rep_path = work_dir / "build_report.json"
    overflow_slides: List[int] = []
    shrunk_slides: List[int] = []
    if build_rep_path.exists():
        brep = read_json(build_rep_path)
        for bs in brep.get("slides", []):
            if bs.get("overflow_risk"):
                overflow_slides.append(bs["slide"])
            if bs.get("shrunk"):
                shrunk_slides.append(bs["slide"])
        checks["overflow"] = {
            "status": "warn" if overflow_slides else "pass",
            "details": {"overflow_risk_slides": overflow_slides, "shrunk_slides": shrunk_slides},
        }
    else:
        checks["overflow"] = {"status": "skipped", "details": {"reason": "no build_report.json"}}

    # 11. density
    density_warnings: List[Dict[str, Any]] = []
    for s_idx, slide in enumerate(prs.slides, 1):
        bullet_lines: List[str] = []
        for sh in slide.shapes:
            if sh.name in ("pptkit_source_line", "pptkit_footer", "pptkit_caption", "pptkit_title"):
                continue
            if sh.is_placeholder:
                pt = str(sh.placeholder_format.type).upper()
                if any(k in pt for k in ("TITLE", "SUBTITLE", "FOOTER", "SLIDE_NUMBER", "DATE")):
                    continue
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    t = p.text.strip()
                    if t:
                        bullet_lines.append(t)
        if len(bullet_lines) > 6:
            density_warnings.append({"slide": s_idx, "issue": f"too_many_bullets:{len(bullet_lines)}"})
        for bl in bullet_lines:
            cjk_n = cjk_char_count(bl)
            words_n = len(bl.split())
            if (cjk_n >= 10 and cjk_n > 45) or (cjk_n < 10 and words_n > 25):
                density_warnings.append({"slide": s_idx, "issue": f"long_bullet:words={words_n},cjk={cjk_n}", "text": bl[:80]})
    checks["density"] = {
        "status": "warn" if density_warnings else "pass",
        "details": {"warnings": density_warnings},
    }

    # 12. timing
    if plan and plan.get("duration_min"):
        dur_sec = float(plan["duration_min"]) * 60.0
        total_sec = sum(float(s.get("time_sec", 0)) for s in (plan.get("slides") or []))
        diff_ratio = abs(total_sec - dur_sec) / max(1.0, dur_sec)
        checks["timing"] = {
            "status": "pass" if diff_ratio <= 0.15 else "warn",
            "details": {"planned_total_sec": total_sec, "target_sec": dur_sec, "diff_ratio": round(diff_ratio, 3)},
        }
    else:
        checks["timing"] = {"status": "skipped", "details": {"reason": "no plan duration_min"}}

    summary_counts = {"pass": 0, "warn": 0, "fail": 0, "skipped": 0}
    for v in checks.values():
        st = v.get("status", "skipped")
        summary_counts[st] = summary_counts.get(st, 0) + 1

    out_checks = {
        "checked_at": now_iso(),
        "pptx": str(pptx_path),
        "summary": summary_counts,
        "checks": checks,
    }
    write_json(out_dir / "compliance_checks.json", out_checks)
    print(f"Checks summary: {summary_counts}")
    return 0


# ---------------------------------------------------------------------------
# Finalize
# ---------------------------------------------------------------------------

def cmd_finalize(args: argparse.Namespace) -> int:
    pptx = ensure_pptx()
    input_dir = resolve_input_dir(args.input)
    work_dir = Path(args.work)
    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)

    plan_path = Path(args.plan) if args.plan and Path(args.plan).exists() else (out_dir / "deck_plan.json")
    plan = read_json(plan_path) if plan_path.exists() else {}
    case_id = detect_case_id(input_dir, plan)
    contract_fields = detect_output_contract(input_dir)

    out_pptx = Path(args.pptx) if args.pptx else (out_dir / "presentation.pptx")
    build_rep = read_json(work_dir / "build_report.json") if (work_dir / "build_report.json").exists() else {}
    export_rep = read_json(work_dir / "export_report.json") if (work_dir / "export_report.json").exists() else {}
    checks_rep = read_json(out_dir / "compliance_checks.json") if (out_dir / "compliance_checks.json").exists() else {}

    slide_count = 0
    if out_pptx.exists():
        try:
            prs = pptx.Presentation(str(out_pptx))
            slide_count = len(prs.slides)
        except Exception:
            pass

    # Build content_map and claim_source.md
    corpus_norm = build_source_corpus(input_dir, work_dir)
    content_map: List[Dict[str, Any]] = []
    claim_rows: List[str] = [
        "| Slide | ID | Role | Claim / Title | Evidence Locator | Verbatim Quote (excerpt) | Verified |",
        "|---|---|---|---|---|---|---|",
    ]
    timing_rows: List[str] = [
        "| Slide | ID | Role | Title | Time (sec) | Cumulative (sec) |",
        "|---|---|---|---|---|---|",
    ]
    cum_sec = 0.0
    build_slide_by_num = {bs["slide"]: bs for bs in build_rep.get("slides", []) if "slide" in bs}
    for idx, sp in enumerate(plan.get("slides") or [], 1):
        bs = build_slide_by_num.get(idx, {})
        srcs_out: List[Dict[str, Any]] = []
        for s in (sp.get("sources") or []):
            q = str(s.get("quote", "")).strip()
            ok, mtype = quote_matches_corpus(q, corpus_norm) if q else (False, "no_quote")
            srcs_out.append({
                "kind": s.get("kind"),
                "locator": s.get("locator"),
                "quote": q,
                "verified": ok,
                "match_type": mtype,
            })
            claim_rows.append(
                f"| {idx} | {sp.get('id', f'S{idx}')} | {sp.get('role', '')} | "
                f"{str(sp.get('title', '')).replace('|', '/')} | "
                f"{str(s.get('locator', '')).replace('|', '/')} | "
                f"{q[:80].replace('|', '/').replace(chr(10), ' ')} | "
                f"{'YES' if ok else 'NO'} |"
            )
        if not sp.get("sources"):
            claim_rows.append(f"| {idx} | {sp.get('id', f'S{idx}')} | {sp.get('role', '')} | {str(sp.get('title', '')).replace('|', '/')} | - | - | - |")

        tsec = float(sp.get("time_sec", 0) or 0)
        cum_sec += tsec
        timing_rows.append(f"| {idx} | {sp.get('id', f'S{idx}')} | {sp.get('role', '')} | {str(sp.get('title', '')).replace('|', '/')[:60]} | {int(tsec)} | {int(cum_sec)} |")

        content_map.append({
            "slide": idx,
            "id": sp.get("id", f"S{idx}"),
            "role": sp.get("role", ""),
            "title": sp.get("title", ""),
            "layout": bs.get("layout"),
            "bullets": sp.get("bullets") or [],
            "figures": [bs["image_info"]["path"]] if bs.get("image_info") else ([] if not sp.get("image") else [sp["image"].get("path")]),
            "tables": [sp["table"]] if sp.get("table") else [],
            "sources": srcs_out,
            "notes_present": bool(sp.get("notes")) or bool(bs.get("untouched_xml")),
            "time_sec": tsec,
            "change": bs.get("change", "new"),
        })

    write_json(out_dir / "content_map.json", content_map)
    (out_dir / "claim_source.md").write_text("\n".join(claim_rows) + "\n", encoding="utf-8")
    (out_dir / "timing.md").write_text(
        f"# Talk Timing Plan (Target: {plan.get('duration_min', '?')} min = {int(float(plan.get('duration_min', 0) or 0)*60)} sec)\n\n"
        + "\n".join(timing_rows) + "\n",
        encoding="utf-8",
    )

    # change_log.md from change_log.jsonl
    cl_jsonl = out_dir / "change_log.jsonl"
    cl_md_lines = ["# Presentation Change Log\n"]
    if cl_jsonl.exists():
        for ln in cl_jsonl.read_text(encoding="utf-8").splitlines():
            if not ln.strip():
                continue
            entry = json.loads(ln)
            cl_md_lines.append(f"## Version {entry['version']} ({entry['time']}) — {entry.get('revision_note', '')}")
            cl_md_lines.append(f"- mode: `{entry.get('mode')}`, plan_sha256: `{entry.get('plan_sha256', '')[:12]}`")
            for ch in entry.get("changes", []):
                cl_md_lines.append(f"  - Slide {ch.get('slide')} (`{ch.get('id')}`): **{ch.get('change')}** — {ch.get('change_reason', '')}")
            cl_md_lines.append("")
    (out_dir / "change_log.md").write_text("\n".join(cl_md_lines), encoding="utf-8")

    # Assemble exceptions & uncertainty
    exceptions: List[Dict[str, Any]] = list(build_rep.get("exceptions") or [])
    uncertainty: List[str] = list(plan.get("uncertainty") or [])

    if export_rep.get("status") != "completed":
        exceptions.append({"code": "export_failed", "severity": "warn", "message": export_rep.get("error") or "PDF/PNG export incomplete", "slide": None})

    c_checks = checks_rep.get("checks", {})
    if c_checks.get("number_verification", {}).get("status") == "warn":
        unmatched = c_checks["number_verification"]["details"].get("unmatched", [])
        exceptions.append({"code": "unverified_number", "severity": "warn", "message": f"{len(unmatched)} numeric token(s) not matched verbatim in corpus", "details": unmatched[:10]})
    if c_checks.get("quote_verification", {}).get("status") == "warn":
        uq = c_checks["quote_verification"]["details"].get("unmatched_quotes", [])
        exceptions.append({"code": "unverified_quote", "severity": "warn", "message": f"{len(uq)} quote(s) did not match source corpus", "details": uq[:10]})
    if c_checks.get("overflow", {}).get("status") == "warn":
        ov = c_checks["overflow"]["details"].get("overflow_risk_slides", [])
        exceptions.append({"code": "overflow_risk", "severity": "warn", "message": f"Estimated overflow risk on slides {ov}", "slide": ov})
    font_sub = c_checks.get("render", {}).get("details", {}).get("theme_fonts_not_seen_in_pdf", [])
    if font_sub:
        exceptions.append({"code": "font_substitution", "severity": "warn", "message": f"Theme fonts not embedded/seen in PDF: {font_sub}", "slide": None})

    # Determine overall status
    fail_cnt = checks_rep.get("summary", {}).get("fail", 0)
    if not out_pptx.exists():
        overall_status = "failed"
    elif fail_cnt > 0 or export_rep.get("status") != "completed":
        overall_status = "partial"
    else:
        overall_status = "completed"

    editable_source = {
        "path": str(out_pptx),
        "format": "pptx",
        "sha256": sha256_file(out_pptx) if out_pptx.exists() else None,
        "slide_count": slide_count,
        "mode": plan.get("mode", build_rep.get("mode", "generate")),
        "template": plan.get("template") or build_rep.get("source_pptx_used"),
        "base_deck": plan.get("base_deck"),
    }
    export_artifact = {
        "pdf": export_rep.get("pdf"),
        "previews": export_rep.get("previews", []),
        "renderer": export_rep.get("renderer_version") or export_rep.get("renderer"),
        "fonts_in_pdf": c_checks.get("render", {}).get("details", {}).get("pdf_fonts", []),
        "status": export_rep.get("status", "not_run"),
    }
    compliance_summary = {
        "summary": checks_rep.get("summary", {}),
        "path": str(out_dir / "compliance_checks.json"),
        "checks_status": {k: v.get("status") for k, v in c_checks.items()},
    }

    output_files = [str(p) for p in sorted(out_dir.rglob("*")) if p.is_file()]
    result: Dict[str, Any] = {
        "case_id": case_id,
        "status": overall_status,
        "editable_source": editable_source,
        "export_artifact": export_artifact,
        "content_map": content_map,
        "compliance_checks": compliance_summary,
        "exceptions": exceptions,
        "uncertainty": uncertainty,
        "version": build_rep.get("version", 1),
        "change_log": str(cl_jsonl),
        "files": output_files,
    }
    for req_field in contract_fields:
        if req_field not in result:
            result[req_field] = None
            exceptions.append({"code": "unknown_contract_field", "severity": "warn", "message": f"Contract field '{req_field}' populated as null", "slide": None})

    write_json(out_dir / "result.json", result)
    print(f"Finalized {out_dir / 'result.json'} (case_id={case_id}, status={overall_status}, files={len(output_files)})")
    return 0


# ---------------------------------------------------------------------------
# Run pipeline & helper subcommands
# ---------------------------------------------------------------------------

def cmd_run(args: argparse.Namespace) -> int:
    out_dir = Path(args.output)
    out_pptx = out_dir / "presentation.pptx"
    rc = cmd_build(argparse.Namespace(input=args.input, work=args.work, plan=args.plan, out=str(out_pptx)))
    if rc != 0:
        return rc
    cmd_export(argparse.Namespace(pptx=str(out_pptx), work=args.work, output=args.output))
    cmd_check(argparse.Namespace(pptx=str(out_pptx), input=args.input, work=args.work, output=args.output, plan=args.plan, pdf=None))
    cmd_finalize(argparse.Namespace(input=args.input, work=args.work, output=args.output, plan=args.plan, pptx=str(out_pptx)))

    checks_rep = read_json(out_dir / "compliance_checks.json")
    lines = ["--- pptkit run summary ---"]
    lines.append(f"Summary: {checks_rep.get('summary')}")
    for name, info in checks_rep.get("checks", {}).items():
        st = info.get("status")
        if st in ("fail", "warn"):
            lines.append(f"[{st.upper()}] {name}: {json.dumps(info.get('details', {}), ensure_ascii=False)[:240]}")
    print("\n".join(lines[:60]))
    return 0


def cmd_render_page(args: argparse.Namespace) -> int:
    clip = [float(x) for x in args.clip.split(",")] if args.clip else None
    out = render_custom_pdf_clip(Path(args.pdf), int(args.page), clip, Path(args.out))
    if out is None:
        print("Failed to render PDF page (check PyMuPDF and page index)", file=sys.stderr)
        return 2
    print(f"Rendered {out}")
    return 0


def write_failure_result(args: argparse.Namespace, err_msg: str) -> None:
    out_dir = Path(getattr(args, "output", "/app/output"))
    input_dir = resolve_input_dir(getattr(args, "input", "/input"))
    out_dir.mkdir(parents=True, exist_ok=True)
    case_id = detect_case_id(input_dir)
    res = {
        "case_id": case_id,
        "status": "failed",
        "editable_source": None,
        "export_artifact": None,
        "content_map": [],
        "compliance_checks": None,
        "exceptions": [{"code": "runtime_error", "severity": "error", "message": err_msg, "slide": None}],
    }
    for f in detect_output_contract(input_dir):
        res.setdefault(f, None)
    write_json(out_dir / "result.json", res)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="pptkit.py", description="Academic PPT toolkit for ppt-6ad93034")
    sub = p.add_subparsers(dest="cmd", required=True)

    sp_ins = sub.add_parser("inspect", help="Inspect /input, extract PDFs/figures/templates")
    sp_ins.add_argument("--input", default="/input")
    sp_ins.add_argument("--work", default="/app/work")
    sp_ins.add_argument("--output", default="/app/output")

    sp_bld = sub.add_parser("build", help="Build presentation.pptx from deck_plan.json")
    sp_bld.add_argument("--plan", required=True)
    sp_bld.add_argument("--out", default="/app/output/presentation.pptx")
    sp_bld.add_argument("--input", default="/input")
    sp_bld.add_argument("--work", default="/app/work")
    sp_bld.add_argument("--output", default="/app/output")

    sp_exp = sub.add_parser("export", help="Export PPTX to PDF and PNG previews")
    sp_exp.add_argument("--pptx", default="/app/output/presentation.pptx")
    sp_exp.add_argument("--work", default="/app/work")
    sp_exp.add_argument("--output", default="/app/output")

    sp_chk = sub.add_parser("check", help="Run compliance checks on PPTX/PDF")
    sp_chk.add_argument("--pptx", default="/app/output/presentation.pptx")
    sp_chk.add_argument("--plan", default=None)
    sp_chk.add_argument("--pdf", default=None)
    sp_chk.add_argument("--input", default="/input")
    sp_chk.add_argument("--work", default="/app/work")
    sp_chk.add_argument("--output", default="/app/output")

    sp_fin = sub.add_parser("finalize", help="Write result.json and markdown artifacts")
    sp_fin.add_argument("--plan", default=None)
    sp_fin.add_argument("--pptx", default="/app/output/presentation.pptx")
    sp_fin.add_argument("--input", default="/input")
    sp_fin.add_argument("--work", default="/app/work")
    sp_fin.add_argument("--output", default="/app/output")

    sp_run = sub.add_parser("run", help="Run build + export + check + finalize")
    sp_run.add_argument("--plan", required=True)
    sp_run.add_argument("--input", default="/input")
    sp_run.add_argument("--work", default="/app/work")
    sp_run.add_argument("--output", default="/app/output")

    sp_rp = sub.add_parser("render-page", help="Render custom PDF page/clip PNG")
    sp_rp.add_argument("--pdf", required=True)
    sp_rp.add_argument("--page", required=True, type=int)
    sp_rp.add_argument("--clip", default=None, help="x0,y0,x1,y1 in PDF points")
    sp_rp.add_argument("--out", required=True)

    return p


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.cmd == "inspect":
            return cmd_inspect(args)
        if args.cmd == "build":
            return cmd_build(args)
        if args.cmd == "export":
            return cmd_export(args)
        if args.cmd == "check":
            return cmd_check(args)
        if args.cmd == "finalize":
            return cmd_finalize(args)
        if args.cmd == "run":
            return cmd_run(args)
        if args.cmd == "render-page":
            return cmd_render_page(args)
    except Exception as exc:
        err = f"{exc}\n{traceback.format_exc()}"
        print(err, file=sys.stderr)
        write_failure_result(args, str(exc))
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())

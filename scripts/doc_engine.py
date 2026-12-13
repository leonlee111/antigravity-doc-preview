#!/usr/bin/env python3
"""High-fidelity local document conversion and PDF rendering engine for doc-preview."""

import base64
import hashlib
import io
import json
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

# Ensure UTF-8 stdout/stderr on Windows
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

import fitz  # PyMuPDF

WORD_EXTS = {".docx", ".doc", ".rtf", ".odt"}
PPT_EXTS = {".pptx", ".ppt", ".odp"}
EXCEL_EXTS = {".xlsx", ".xls", ".xlsm", ".ods"}
PDF_EXTS = {".pdf"}
SUPPORTED_EXTS = WORD_EXTS | PPT_EXTS | EXCEL_EXTS | PDF_EXTS


def detect_file_type(ext: str) -> str:
    ext = ext.lower()
    if ext in PDF_EXTS:
        return "pdf"
    if ext in WORD_EXTS:
        return "word"
    if ext in PPT_EXTS:
        return "ppt"
    if ext in EXCEL_EXTS:
        return "excel"
    return "unknown"


def compute_doc_key(file_path: Path) -> str:
    stat = file_path.stat()
    raw = f"{str(file_path.resolve()).lower()}|{stat.st_size}|{stat.st_mtime_ns}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:20]


def find_soffice() -> str | None:
    which = shutil.which("soffice")
    if which:
        return which
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        r"D:\Program Files\LibreOffice\program\soffice.exe",
        r"F:\Program Files\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if os.path.isfile(c):
            return c
    return None


def convert_with_libreoffice(src: Path, out_pdf: Path) -> str:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice soffice.exe not found")
    out_dir = out_pdf.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    # Use a temporary profile dir so LibreOffice never collides with an open instance
    profile_dir = out_dir / "_lo_profile"
    profile_uri = profile_dir.resolve().as_uri()
    cmd = [
        soffice,
        f"-env:UserInstallation={profile_uri}",
        "--headless",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        str(out_dir),
        str(src),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    expected = out_dir / (src.stem + ".pdf")
    if res.returncode != 0 or not expected.exists():
        raise RuntimeError(f"LibreOffice failed ({res.returncode}): {res.stderr or res.stdout}")
    if expected.resolve() != out_pdf.resolve():
        shutil.move(str(expected), str(out_pdf))
    shutil.rmtree(profile_dir, ignore_errors=True)
    return "LibreOffice"


def convert_word_com(src: Path, out_pdf: Path) -> str:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    errors = []
    try:
        for prog_id, label in [("Word.Application", "Microsoft Word"), ("KWPS.Application", "WPS Writer")]:
            app = None
            doc = None
            try:
                app = win32com.client.DispatchEx(prog_id)
                try:
                    app.Visible = False
                except Exception:
                    pass
                try:
                    app.DisplayAlerts = 0
                except Exception:
                    pass
                src_str = str(src.resolve())
                out_str = str(out_pdf.resolve())
                # Open read-only without adding to recent files (positional args for Word + WPS compatibility)
                doc = app.Documents.Open(src_str, False, True, False)
                # 17 = wdExportFormatPDF
                try:
                    doc.ExportAsFixedFormat(
                        OutputFileName=out_str,
                        ExportFormat=17,
                        OpenAfterExport=False,
                        OptimizeFor=0,
                        CreateBookmarks=1,
                    )
                except Exception:
                    doc.SaveAs(out_str, 17)
                if out_pdf.exists() and out_pdf.stat().st_size > 0:
                    return label
                raise RuntimeError("Exported PDF is empty")
            except Exception as exc:
                errors.append(f"{label}: {exc}")
            finally:
                if doc is not None:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
                if app is not None:
                    try:
                        app.Quit()
                    except Exception:
                        pass
    finally:
        pythoncom.CoUninitialize()
    raise RuntimeError("Word COM conversion failed: " + " | ".join(errors))


def convert_ppt_com(src: Path, out_pdf: Path) -> str:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    errors = []
    try:
        for prog_id, label in [("PowerPoint.Application", "Microsoft PowerPoint"), ("KWPP.Application", "WPS Presentation")]:
            app = None
            pres = None
            created_fresh = False
            try:
                # PowerPoint is typically single-instance; check existing open presentations so we never close user's open decks
                try:
                    app = win32com.client.GetActiveObject(prog_id)
                    created_fresh = False
                except Exception:
                    app = win32com.client.DispatchEx(prog_id)
                    created_fresh = True

                try:
                    app.DisplayAlerts = 1  # ppAlertsNone
                except Exception:
                    pass

                src_str = str(src.resolve())
                out_str = str(out_pdf.resolve())
                # Open(FileName, ReadOnly=-1, Untitled=0, WithWindow=0)
                pres = app.Presentations.Open(src_str, -1, 0, 0)
                # 32 = ppSaveAsPDF (most reliable across PowerPoint & WPS versions)
                pres.SaveAs(out_str, 32)
                if out_pdf.exists() and out_pdf.stat().st_size > 0:
                    return label
                raise RuntimeError("Exported PDF is empty")
            except Exception as exc:
                errors.append(f"{label}: {exc}")
            finally:
                if pres is not None:
                    try:
                        pres.Close()
                    except Exception:
                        pass
                if app is not None and created_fresh:
                    try:
                        if app.Presentations.Count == 0:
                            app.Quit()
                    except Exception:
                        pass
    finally:
        pythoncom.CoUninitialize()
    raise RuntimeError("PowerPoint COM conversion failed: " + " | ".join(errors))


def convert_excel_com(src: Path, out_pdf: Path) -> str:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    errors = []
    try:
        for prog_id, label in [("Excel.Application", "Microsoft Excel"), ("KET.Application", "WPS Spreadsheets")]:
            app = None
            wb = None
            try:
                app = win32com.client.DispatchEx(prog_id)
                try:
                    app.Visible = False
                except Exception:
                    pass
                try:
                    app.DisplayAlerts = False
                except Exception:
                    pass
                src_str = str(src.resolve())
                out_str = str(out_pdf.resolve())
                wb = app.Workbooks.Open(src_str, UpdateLinks=0, ReadOnly=True)
                # Fit each sheet neatly to 1 page wide for clean preview
                for sheet in wb.Worksheets:
                    try:
                        sheet.PageSetup.Zoom = False
                        sheet.PageSetup.FitToPagesWide = 1
                        sheet.PageSetup.FitToPagesTall = False
                    except Exception:
                        pass
                # 0 = xlTypePDF
                wb.ExportAsFixedFormat(0, out_str)
                if out_pdf.exists() and out_pdf.stat().st_size > 0:
                    return label
                raise RuntimeError("Exported PDF is empty")
            except Exception as exc:
                errors.append(f"{label}: {exc}")
            finally:
                if wb is not None:
                    try:
                        wb.Close(False)
                    except Exception:
                        pass
                if app is not None:
                    try:
                        app.Quit()
                    except Exception:
                        pass
    finally:
        pythoncom.CoUninitialize()
    raise RuntimeError("Excel COM conversion failed: " + " | ".join(errors))


def convert_to_pdf(src: Path, out_pdf: Path, file_type: str) -> str:
    tmp_pdf = out_pdf.with_suffix(".tmp.pdf")
    if tmp_pdf.exists():
        try:
            tmp_pdf.unlink()
        except Exception:
            pass

    errors = []
    try:
        if file_type == "word":
            engine = convert_word_com(src, tmp_pdf)
        elif file_type == "ppt":
            engine = convert_ppt_com(src, tmp_pdf)
        elif file_type == "excel":
            engine = convert_excel_com(src, tmp_pdf)
        else:
            raise RuntimeError(f"Unsupported type: {file_type}")
    except Exception as exc:
        errors.append(str(exc))
        try:
            engine = convert_with_libreoffice(src, tmp_pdf)
        except Exception as lo_exc:
            errors.append(str(lo_exc))
            raise RuntimeError(" ; ".join(errors))

    shutil.move(str(tmp_pdf), str(out_pdf))
    return engine


def cmd_prepare(file_path_str: str, cache_root_str: str, force: bool = False) -> dict:
    t0 = time.perf_counter()
    src = Path(file_path_str).expanduser().resolve()
    if not src.exists() or not src.is_file():
        return {"ok": False, "error": f"文件不存在: {src}"}

    ext = src.suffix.lower()
    if ext not in SUPPORTED_EXTS:
        return {
            "ok": False,
            "error": f"暂不支持该格式 ({ext})。支持: PDF, Word (.docx/.doc), PPT (.pptx/.ppt), Excel (.xlsx/.xls)",
        }

    file_type = detect_file_type(ext)
    doc_key = compute_doc_key(src)
    cache_dir = Path(cache_root_str) / doc_key
    cache_dir.mkdir(parents=True, exist_ok=True)
    meta_file = cache_dir / "meta.json"

    if force and cache_dir.exists():
        for p in cache_dir.iterdir():
            if p.is_file():
                try:
                    p.unlink()
                except Exception:
                    pass

    if file_type == "pdf":
        pdf_path = src
        engine = "PyMuPDF (Native PDF)"
        cached = True
    else:
        pdf_path = cache_dir / "converted.pdf"
        if pdf_path.exists() and pdf_path.stat().st_size > 0 and not force:
            engine = "Cached PDF"
            cached = True
            if meta_file.exists():
                try:
                    prev = json.loads(meta_file.read_text(encoding="utf-8"))
                    engine = prev.get("engine", engine) + " (缓存)"
                except Exception:
                    pass
        else:
            cached = False
            engine = convert_to_pdf(src, pdf_path, file_type)

    # Inspect PDF with PyMuPDF
    doc = fitz.open(str(pdf_path))
    try:
        page_count = len(doc)
        page_sizes = []
        for page in doc:
            rect = page.rect
            page_sizes.append({"w": round(rect.width, 2), "h": round(rect.height, 2)})

        raw_toc = doc.get_toc(simple=True) or []
        toc = []
        for entry in raw_toc[:400]:
            if len(entry) >= 3:
                level, title, page_num = entry[0], entry[1], entry[2]
                toc.append(
                    {
                        "level": int(level),
                        "title": str(title).strip(),
                        "page": max(1, min(page_count, int(page_num))),
                    }
                )
    finally:
        doc.close()

    stat = src.stat()
    elapsed_ms = int((time.perf_counter() - t0) * 1000)
    is_landscape_first = bool(page_sizes and page_sizes[0]["w"] > page_sizes[0]["h"] * 1.08)

    result = {
        "ok": True,
        "docId": doc_key,
        "fileName": src.name,
        "filePath": str(src),
        "pdfPath": str(pdf_path),
        "ext": ext,
        "fileType": file_type,
        "defaultViewMode": "slide" if (file_type == "ppt" or (file_type == "pdf" and is_landscape_first)) else "scroll",
        "pageCount": page_count,
        "pageSizes": page_sizes,
        "toc": toc,
        "engine": engine,
        "cached": cached,
        "convertedMs": elapsed_ms,
        "sizeBytes": stat.st_size,
        "mtimeMs": int(stat.st_mtime * 1000),
    }

    meta_file.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    return result


def encode_pixmap_adaptive(pix: fitz.Pixmap, quality: str) -> tuple[str, bytes]:
    """Encode pixmap to WebP/JPEG/PNG keeping payload fast and safely under 700 KB."""
    from PIL import Image

    mode = "RGBA" if pix.alpha else "RGB"
    img = Image.frombytes(mode, [pix.width, pix.height], pix.samples)
    if mode == "RGBA":
        bg = Image.new("RGB", img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[3])
        img = bg

    if quality == "thumb":
        buf = io.BytesIO()
        img.save(buf, format="WEBP", quality=75, method=4)
        return "image/webp", buf.getvalue()

    # For normal / hd, WebP gives crisp text at very small byte size
    q_steps = [90, 82, 72] if quality == "hd" else [85, 76, 66]
    max_bytes = 680 * 1024
    last_bytes = b""
    for q in q_steps:
        buf = io.BytesIO()
        img.save(buf, format="WEBP", quality=q, method=4)
        last_bytes = buf.getvalue()
        if len(last_bytes) <= max_bytes:
            return "image/webp", last_bytes
    return "image/webp", last_bytes


def cmd_render(pdf_path_str: str, page_num: int, quality: str, cache_dir_str: str) -> dict:
    pdf_path = Path(pdf_path_str)
    if not pdf_path.exists():
        return {"ok": False, "error": f"PDF 缓存文件不存在: {pdf_path}"}

    quality = quality if quality in {"thumb", "normal", "hd"} else "normal"
    cache_dir = Path(cache_dir_str)
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_img = cache_dir / f"p{page_num}_{quality}.webp"

    if cache_img.exists() and cache_img.stat().st_size > 0:
        data = cache_img.read_bytes()
        doc = fitz.open(str(pdf_path))
        try:
            idx = max(0, min(len(doc) - 1, page_num - 1))
            rect = doc[idx].rect
            w, h = round(rect.width, 2), round(rect.height, 2)
        finally:
            doc.close()
        b64 = base64.b64encode(data).decode("ascii")
        return {
            "ok": True,
            "page": page_num,
            "quality": quality,
            "width": w,
            "height": h,
            "mimeType": "image/webp",
            "dataUrl": f"data:image/webp;base64,{b64}",
            "bytes": len(data),
            "cached": True,
        }

    doc = fitz.open(str(pdf_path))
    try:
        if page_num < 1 or page_num > len(doc):
            return {"ok": False, "error": f"页码越界: {page_num} / {len(doc)}"}
        page = doc[page_num - 1]
        rect = page.rect
        long_edge = max(rect.width, rect.height, 1.0)

        if quality == "thumb":
            scale = min(0.45, 260.0 / long_edge)
        elif quality == "hd":
            scale = min(2.8, 2200.0 / long_edge)
        else:
            scale = min(1.85, 1480.0 / long_edge)

        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        mime, raw = encode_pixmap_adaptive(pix, quality)
        cache_img.write_bytes(raw)
        b64 = base64.b64encode(raw).decode("ascii")
        return {
            "ok": True,
            "page": page_num,
            "quality": quality,
            "width": round(rect.width, 2),
            "height": round(rect.height, 2),
            "pixelWidth": pix.width,
            "pixelHeight": pix.height,
            "mimeType": mime,
            "dataUrl": f"data:{mime};base64,{b64}",
            "bytes": len(raw),
            "cached": False,
        }
    finally:
        doc.close()


def cmd_search(pdf_path_str: str, query: str) -> dict:
    pdf_path = Path(pdf_path_str)
    if not pdf_path.exists():
        return {"ok": False, "error": "PDF not found"}
    q = query.strip()
    if not q:
        return {"ok": True, "query": "", "totalMatches": 0, "pages": []}

    doc = fitz.open(str(pdf_path))
    matches = []
    total = 0
    try:
        for i, page in enumerate(doc):
            rects = page.search_for(q)
            if not rects:
                continue
            pr = page.rect
            pw = max(pr.width, 1.0)
            ph = max(pr.height, 1.0)
            norm_rects = []
            for r in rects[:40]:
                norm_rects.append(
                    [
                        round(max(0.0, r.x0 / pw), 5),
                        round(max(0.0, r.y0 / ph), 5),
                        round(min(1.0, r.x1 / pw), 5),
                        round(min(1.0, r.y1 / ph), 5),
                    ]
                )
            text = page.get_text("text") or ""
            idx = text.lower().find(q.lower())
            if idx >= 0:
                start = max(0, idx - 32)
                end = min(len(text), idx + len(q) + 48)
                snippet = " ".join(text[start:end].split())
            else:
                snippet = " ".join(text[:80].split())
            total += len(rects)
            matches.append(
                {
                    "page": i + 1,
                    "count": len(rects),
                    "snippet": snippet,
                    "rects": norm_rects,
                }
            )
    finally:
        doc.close()

    return {
        "ok": True,
        "query": q,
        "totalMatches": total,
        "pages": matches,
    }


def cmd_text(pdf_path_str: str, page_num: int) -> dict:
    pdf_path = Path(pdf_path_str)
    if not pdf_path.exists():
        return {"ok": False, "error": "PDF not found"}
    doc = fitz.open(str(pdf_path))
    try:
        if page_num < 1 or page_num > len(doc):
            return {"ok": False, "error": f"页码越界: {page_num}"}
        text = doc[page_num - 1].get_text("text") or ""
        return {"ok": True, "page": page_num, "text": text.strip()}
    finally:
        doc.close()


def main():
    if len(sys.argv) < 2:
        print(json.dumps({"ok": False, "error": "Missing command"}, ensure_ascii=False))
        sys.exit(1)

    cmd = sys.argv[1]
    try:
        if cmd == "prepare":
            file_path = sys.argv[2]
            cache_root = sys.argv[3]
            force = len(sys.argv) > 4 and sys.argv[4] in {"1", "true", "force"}
            out = cmd_prepare(file_path, cache_root, force=force)
        elif cmd == "render":
            pdf_path = sys.argv[2]
            page_num = int(sys.argv[3])
            quality = sys.argv[4]
            cache_dir = sys.argv[5]
            out = cmd_render(pdf_path, page_num, quality, cache_dir)
        elif cmd == "search":
            pdf_path = sys.argv[2]
            query = sys.argv[3]
            out = cmd_search(pdf_path, query)
        elif cmd == "text":
            pdf_path = sys.argv[2]
            page_num = int(sys.argv[3])
            out = cmd_text(pdf_path, page_num)
        else:
            out = {"ok": False, "error": f"Unknown command: {cmd}"}
    except Exception as exc:
        out = {"ok": False, "error": str(exc)}

    print(json.dumps(out, ensure_ascii=False))


if __name__ == "__main__":
    main()

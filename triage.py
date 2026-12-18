#!/usr/bin/env python3
"""Self-contained Module 1 workspace triage script (runs inside task container)."""
from __future__ import annotations

import importlib.util
import os
import shutil
import subprocess
import sys
from collections import defaultdict
from pathlib import Path

MAX_CHARS = 6000


def _fmt_size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n}{unit}" if unit == "B" else f"{n:.1f}{unit}"
        n /= 1024
    return f"{n:.1f}GB"


def _pdf_preview(path: Path) -> str:
    try:
        import fitz  # PyMuPDF
        doc = fitz.open(str(path))
        pages = len(doc)
        txt = (doc[0].get_text("text") if pages else "").strip().replace("\n", " ")
        doc.close()
        return f"{pages}p | {txt[:250]}"
    except Exception:
        pass
    try:
        import pypdf
        reader = pypdf.PdfReader(str(path))
        pages = len(reader.pages)
        txt = (reader.pages[0].extract_text() or "" if pages else "").strip().replace("\n", " ")
        return f"{pages}p | {txt[:250]}"
    except Exception:
        pass
    if shutil.which("pdftotext"):
        try:
            pages = "?"
            if shutil.which("pdfinfo"):
                out = subprocess.check_output(["pdfinfo", str(path)], text=True, timeout=5, stderr=subprocess.DEVNULL)
                for line in out.splitlines():
                    if line.startswith("Pages:"):
                        pages = line.split(":", 1)[1].strip()
                        break
            txt = subprocess.check_output(
                ["pdftotext", "-f", "1", "-l", "1", str(path), "-"],
                text=True, timeout=5, stderr=subprocess.DEVNULL,
            ).strip().replace("\n", " ")
            return f"{pages}p | {txt[:250]}"
        except Exception:
            pass
    return "(unreadable PDF)"


def _xlsx_preview(path: Path) -> str:
    try:
        import openpyxl
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        parts = []
        for name in wb.sheetnames[:6]:
            ws = wb[name]
            hdr = []
            for row in ws.iter_rows(max_row=1, values_only=True):
                hdr = [str(c)[:24] for c in row[:8] if c is not None]
                break
            parts.append(f"{name}({ws.max_row}x{ws.max_column}, hdr={hdr})")
        wb.close()
        extra = f" (+{len(wb.sheetnames)-6} more)" if len(wb.sheetnames) > 6 else ""
        return "; ".join(parts) + extra
    except Exception as exc:
        return f"(xlsx err: {exc})"


def _ifc_preview(path: Path) -> str:
    try:
        import ifcopenshell
        from collections import Counter
        f = ifcopenshell.open(str(path))
        counts = Counter(e.is_a() for e in f)
        top = ", ".join(f"{k}:{v}" for k, v in counts.most_common(6))
        return f"schema={f.schema}, total={sum(counts.values())} ({top})"
    except Exception as exc:
        return f"(ifc err: {exc})"


def _dxf_preview(path: Path) -> str:
    try:
        import ezdxf
        doc = ezdxf.readfile(str(path))
        layers = [l.dxf.name for l in doc.layers][:12]
        return f"layers({len(doc.layers)})={layers}"
    except Exception as exc:
        return f"(dxf err: {exc})"


def main() -> None:
    workdir = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("/app")
    if not workdir.exists():
        print(f"[Project Dossier] workdir {workdir} does not exist.")
        return

    by_ext: dict[str, list[tuple[str, int]]] = defaultdict(list)
    for root, dirs, files in os.walk(workdir):
        dirs[:] = sorted(d for d in dirs if not d.startswith("."))
        for fn in sorted(files):
            p = Path(root) / fn
            try:
                sz = p.stat().st_size
            except OSError:
                sz = 0
            rel = str(p.relative_to(workdir))
            ext = p.suffix.lower() or "(no ext)"
            by_ext[ext].append((rel, sz))

    lines = [f"=== PROJECT DOSSIER ({workdir}) ==="]
    lines.append("1) Files by type:")
    for ext in sorted(by_ext, key=lambda k: -len(by_ext[k])):
        items = by_ext[ext]
        total_sz = sum(s for _, s in items)
        sample = ", ".join(f"{r} ({_fmt_size(s)})" for r, s in items[:8])
        more = f" ... +{len(items)-8} more" if len(items) > 8 else ""
        lines.append(f"  {ext} [{len(items)}, {_fmt_size(total_sz)}]: {sample}{more}")

    if ".pdf" in by_ext:
        lines.append("2) PDFs:")
        for rel, _ in by_ext[".pdf"][:12]:
            lines.append(f"  - {rel}: {_pdf_preview(workdir / rel)}")

    if ".xlsx" in by_ext:
        lines.append("3) Excel (.xlsx):")
        for rel, _ in by_ext[".xlsx"][:10]:
            lines.append(f"  - {rel}: {_xlsx_preview(workdir / rel)}")

    if ".ifc" in by_ext:
        lines.append("4) IFC (.ifc):")
        for rel, _ in by_ext[".ifc"][:6]:
            lines.append(f"  - {rel}: {_ifc_preview(workdir / rel)}")

    if ".dxf" in by_ext:
        lines.append("5) DXF (.dxf):")
        for rel, _ in by_ext[".dxf"][:6]:
            lines.append(f"  - {rel}: {_dxf_preview(workdir / rel)}")

    py_libs = [m for m in ("ifcopenshell", "shapely", "openpyxl", "fitz", "ezdxf", "scipy", "pandas")
               if importlib.util.find_spec(m) is not None]
    bins = [b for b in ("pdftoppm", "libreoffice", "pdfinfo") if shutil.which(b) is not None]
    lines.append(f"6) Available tools: python={py_libs}, binaries={bins}")

    out = "\n".join(lines)
    if len(out) > MAX_CHARS:
        out = out[:MAX_CHARS - 24] + "\n... [dossier truncated]"
    print(out)


if __name__ == "__main__":
    main()

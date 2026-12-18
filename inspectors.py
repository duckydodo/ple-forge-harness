#!/usr/bin/env python3
"""Self-contained Module 2 domain inspectors (runs inside task container)."""
from __future__ import annotations

import base64
import json
import os
import shutil
import subprocess
import sys
from collections import Counter
from pathlib import Path
from typing import Any


def cmd_view_pdf_page(args: dict[str, Any]) -> dict[str, Any]:
    path = Path(args["path"])
    page = int(args.get("page", 1))
    dpi = int(args.get("dpi", 150))
    crop_box = args.get("crop_box")
    renders_dir = Path(args["renders_dir"])
    renders_dir.mkdir(parents=True, exist_ok=True)

    if not path.is_file():
        return {"error": f"File not found: {path}"}

    ext = path.suffix.lower()
    out_png = renders_dir / f"{path.stem}_p{page}_{os.getpid()}.png"

    if ext in (".png", ".jpg", ".jpeg", ".webp"):
        try:
            from PIL import Image
            img = Image.open(path).convert("RGB")
            if crop_box and len(crop_box) == 4:
                w, h = img.size
                x0, y0, x1, y1 = [float(v) for v in crop_box]
                img = img.crop((int(x0 * w), int(y0 * h), int(x1 * w), int(y1 * h)))
            if max(img.size) > 1536:
                img.thumbnail((1536, 1536))
            img.save(out_png, format="PNG")
            w, h = img.size
        except Exception as exc:
            return {"error": f"Image load failed: {exc}"}
    elif ext == ".pdf":
        target_dpi = min(280, max(dpi, 220)) if (crop_box and len(crop_box) == 4) else min(280, dpi)
        rendered = False
        try:
            import fitz
            doc = fitz.open(str(path))
            if page < 1 or page > len(doc):
                return {"error": f"Page {page} out of range (1..{len(doc)})"}
            pg = doc[page - 1]
            clip = None
            if crop_box and len(crop_box) == 4:
                r = pg.rect
                x0, y0, x1, y1 = [float(v) for v in crop_box]
                clip = fitz.Rect(
                    r.x0 + x0 * r.width,
                    r.y0 + y0 * r.height,
                    r.x0 + x1 * r.width,
                    r.y0 + y1 * r.height,
                )
            pix = pg.get_pixmap(dpi=target_dpi, clip=clip)
            pix.save(str(out_png))
            doc.close()
            rendered = True
        except Exception:
            pass

        if not rendered and shutil.which("pdftoppm"):
            prefix = renders_dir / f"tmp_{os.getpid()}"
            subprocess.run(
                ["pdftoppm", "-png", "-r", str(target_dpi), "-f", str(page), "-l", str(page), str(path), str(prefix)],
                check=True, capture_output=True, timeout=30,
            )
            matches = sorted(renders_dir.glob(f"{prefix.name}*.png"))
            if not matches:
                return {"error": f"pdftoppm produced no output for page {page}"}
            matches[0].rename(out_png)
            if crop_box and len(crop_box) == 4:
                from PIL import Image
                img = Image.open(out_png)
                w, h = img.size
                x0, y0, x1, y1 = [float(v) for v in crop_box]
                img = img.crop((int(x0 * w), int(y0 * h), int(x1 * w), int(y1 * h)))
                img.save(out_png)
            rendered = True

        if not rendered:
            return {"error": "Neither PyMuPDF (fitz) nor pdftoppm available to render PDF."}

        try:
            from PIL import Image
            img = Image.open(out_png)
            if max(img.size) > 1536:
                img.thumbnail((1536, 1536))
                img.save(out_png, format="PNG")
            w, h = img.size
        except Exception:
            w, h = 0, 0
    else:
        return {"error": f"Unsupported file type: {ext}"}

    b64 = base64.b64encode(out_png.read_bytes()).decode("ascii")
    return {
        "ok": True,
        "path": str(path),
        "page": page,
        "width": w,
        "height": h,
        "crop_box": crop_box,
        "b64": b64,
    }


EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def cmd_inspect_xlsx(args: dict[str, Any]) -> dict[str, Any]:
    path = Path(args["path"])
    recalc = bool(args.get("recalc", False))
    scratch_dir = Path(args["scratch_dir"])
    scratch_dir.mkdir(parents=True, exist_ok=True)
    if not path.is_file():
        return {"error": f"File not found: {path}"}

    target = path
    recalc_note = None
    if recalc:
        if shutil.which("libreoffice"):
            tmp_copy = scratch_dir / path.name
            shutil.copy2(path, tmp_copy)
            recalc_dir = scratch_dir / "recalc_out"
            recalc_dir.mkdir(parents=True, exist_ok=True)
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "xlsx", "--outdir", str(recalc_dir), str(tmp_copy)],
                capture_output=True, timeout=45, check=False,
            )
            candidate = recalc_dir / path.name
            if candidate.is_file():
                target = candidate
                recalc_note = "recalculated via libreoffice in scratch"
            else:
                recalc_note = "libreoffice conversion produced no output; inspected original"
        else:
            recalc_note = "libreoffice not installed; inspected cached values"

    import openpyxl
    wb_val = openpyxl.load_workbook(str(target), data_only=True, read_only=True)
    wb_frm = openpyxl.load_workbook(str(target), data_only=False, read_only=True)

    sheets = []
    errors = []
    for name in wb_val.sheetnames:
        ws_v = wb_val[name]
        ws_f = wb_frm[name]
        formula_count = 0
        non_empty = 0
        preview = []
        for r_idx, (rv, rf) in enumerate(zip(ws_v.iter_rows(values_only=True), ws_f.iter_rows(values_only=True)), 1):
            if r_idx <= 4:
                preview.append([v for v in rv[:8]])
            for c_idx, (vv, ff) in enumerate(zip(rv, rf), 1):
                if vv is not None or ff is not None:
                    non_empty += 1
                if isinstance(ff, str) and ff.startswith("="):
                    formula_count += 1
                if isinstance(vv, str) and any(err in vv for err in EXCEL_ERRORS):
                    errors.append(f"{name}!R{r_idx}C{c_idx}: {vv} (formula={ff})")
        sheets.append({
            "name": name,
            "rows": ws_v.max_row,
            "cols": ws_v.max_column,
            "non_empty_cells": non_empty,
            "formula_cells": formula_count,
            "preview_rows": preview,
        })
    wb_val.close()
    wb_frm.close()
    return {
        "ok": True,
        "path": str(path),
        "recalc_note": recalc_note,
        "sheets": sheets,
        "formula_errors": errors[:50],
        "total_formula_errors": len(errors),
    }


GEOM_SUBPROC = """
import json, sys
import ifcopenshell
import ifcopenshell.geom

f = ifcopenshell.open(sys.argv[1])
settings = ifcopenshell.geom.settings()
boxes = []
errors = []
for prod in f.by_type("IfcProduct"):
    if not getattr(prod, "Representation", None):
        continue
    try:
        shape = ifcopenshell.geom.create_shape(settings, prod)
        verts = shape.geometry.verts
        if not verts:
            continue
        xs = verts[0::3]
        ys = verts[1::3]
        zs = verts[2::3]
        boxes.append({
            "type": prod.is_a(),
            "name": getattr(prod, "Name", None) or prod.GlobalId,
            "min": [round(min(xs), 3), round(min(ys), 3), round(min(zs), 3)],
            "max": [round(max(xs), 3), round(max(ys), 3), round(max(zs), 3)],
        })
    except Exception as exc:
        errors.append(f"{prod.is_a()}({getattr(prod, 'Name', '')}): {exc}")

overlaps = []
for i in range(len(boxes)):
    a = boxes[i]
    for j in range(i + 1, min(len(boxes), i + 200)):
        b = boxes[j]
        if a["type"] == "IfcSite" or b["type"] == "IfcSite":
            continue
        if (a["min"][0] < b["max"][0] - 1e-3 and a["max"][0] > b["min"][0] + 1e-3 and
            a["min"][1] < b["max"][1] - 1e-3 and a["max"][1] > b["min"][1] + 1e-3 and
            a["min"][2] < b["max"][2] - 1e-3 and a["max"][2] > b["min"][2] + 1e-3):
            overlaps.append(f"{a['type']}:{a['name']} <-> {b['type']}:{b['name']}")
print(json.dumps({"shapes_ok": len(boxes), "geom_errors": errors[:20], "boxes": boxes[:25], "overlaps": overlaps[:30]}))
"""


def cmd_inspect_ifc(args: dict[str, Any]) -> dict[str, Any]:
    path = Path(args["path"])
    check_geom = bool(args.get("check_geometry", True))
    if not path.is_file():
        return {"error": f"File not found: {path}"}

    try:
        import ifcopenshell
        f = ifcopenshell.open(str(path))
        counts = Counter(e.is_a() for e in f)
        res: dict[str, Any] = {
            "ok": True,
            "path": str(path),
            "schema": f.schema,
            "total_entities": sum(counts.values()),
            "top_entities": dict(counts.most_common(15)),
        }
    except Exception as exc:
        return {"error": f"IFC parse failed: {exc}"}

    if check_geom:
        try:
            proc = subprocess.run(
                [sys.executable, "-c", GEOM_SUBPROC, str(path)],
                capture_output=True, text=True, timeout=30,
            )
            if proc.returncode != 0:
                res["geometry_check"] = {
                    "ok": False,
                    "returncode": proc.returncode,
                    "stderr": (proc.stderr or "")[-500:],
                }
            else:
                res["geometry_check"] = {"ok": True, **json.loads(proc.stdout)}
        except subprocess.TimeoutExpired:
            res["geometry_check"] = {"ok": False, "error": "Geometry check timed out after 30s"}
        except Exception as exc:
            res["geometry_check"] = {"ok": False, "error": str(exc)}
    return res


def main() -> None:
    cmd = sys.argv[1]
    args = json.loads(sys.stdin.read() or "{}")
    if cmd == "view_pdf_page":
        out = cmd_view_pdf_page(args)
    elif cmd == "inspect_xlsx":
        out = cmd_inspect_xlsx(args)
    elif cmd == "inspect_ifc":
        out = cmd_inspect_ifc(args)
    else:
        out = {"error": f"Unknown command: {cmd}"}
    print(json.dumps(out))


if __name__ == "__main__":
    main()

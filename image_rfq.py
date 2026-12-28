"""Image-based RFQ emails: OCR the inline screenshots -> RFQ lines.

Uses the Windows built-in OCR engine (Windows.Media.Ocr, offline, no subscription)
through a small PowerShell helper (ocr_image.ps1).  The output lines have the same
shape as email_rfq.parse_email_table(): line_no / stk / name / qty / uom.
"""
import json
import os
import re
import shutil
import subprocess
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
OCR_PS1 = os.path.join(HERE, "ocr_image.ps1")

IMAGE_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff")

# small OCR slips seen on the screenshots (2x upscaled)
OCR_FIXES = {
    "MI-I": "ML",
    "IOIL": "OIL",
}

_JUNK = re.compile(r"^[.,;:\u2026]+$")
_NOCOL = re.compile(r"No[.\u2026]+$", re.I)
# ellipsis-only leftovers from the "No..." column (e.g. "i...", "...")
_ELLIPSIS_JUNK = re.compile(r"^[A-Za-z]?[.\u2026]+$")


def ocr_image(img_path, json_path=None, scale=2):
    """Run Windows OCR on an image -> list of {text, words:[{text,x,y,w,h}]}."""
    out = json_path or (os.path.splitext(img_path)[0] + ".ocr.json")
    cmd = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", OCR_PS1,
           "-Path", img_path, "-OutJson", out, "-Scale", str(scale)]
    subprocess.run(cmd, check=True, capture_output=True, text=True)
    with open(out, encoding="utf-8-sig") as f:
        return json.load(f)


def _yc(w):
    return w["y"] + w["h"] / 2.0


def group_rows(ocr_lines, tol=30):
    """Group OCR words into rows by their vertical centre (2x image: row gap ~64px)."""
    words = [w for l in ocr_lines for w in l.get("words", [])]
    words.sort(key=_yc)
    rows = []
    for w in words:
        if rows:
            mean = sum(_yc(x) for x in rows[-1]) / len(rows[-1])
            if abs(_yc(w) - mean) <= tol:
                rows[-1].append(w)
                continue
        rows.append([w])
    return rows


def parse_row(rw):
    """One OCR row -> {line_no, line_type, stk, name, qty, uom} (same shape as email_rfq)."""
    keep = []
    for w in sorted(rw, key=lambda x: x["x"]):
        t = (w.get("text") or "").strip()
        if not t or _JUNK.match(t) or _NOCOL.fullmatch(t) or _ELLIPSIS_JUNK.match(t):
            continue
        keep.append(dict(w, text=t))
    if not keep:
        return None

    m = re.match(r"^(\d{1,4})", keep[0]["text"])
    if not m:
        return None
    line_no = m.group(1)
    rest = keep[1:]

    uom = ""
    if rest and re.fullmatch(r"[A-Za-z]{1,5}\.?", rest[-1]["text"]):
        uom = rest[-1]["text"].rstrip(".").upper()
        rest = rest[:-1]

    qty = ""
    if rest and re.fullmatch(r"\d[\d,.]*", rest[-1]["text"]):
        qty = rest[-1]["text"].replace(",", "")
        rest = rest[:-1]

    stk = ""
    for i, w in enumerate(rest):
        if re.fullmatch(r"\d{5,7}", w["text"]):
            stk = w["text"]
            rest.pop(i)
            break

    name = " ".join(OCR_FIXES.get(w["text"], w["text"]) for w in rest)
    name = re.sub(r"\s+", " ", name).strip()
    if not name:
        return None
    return {"line_no": line_no, "line_type": "", "stk": stk, "name": name,
            "qty": qty, "uom": uom}


def lines_from_ocr(ocr_lines):
    out = []
    for row in group_rows(ocr_lines):
        p = parse_row(row)
        if p:
            out.append(p)
    return out


def lines_from_image(img_path, scale=2):
    return lines_from_ocr(ocr_image(img_path, scale=scale))


def lines_from_message(msg, scale=2):
    """Save the image attachments of an Outlook message to a temp folder, OCR them,
    and return all parsed line dicts (invoice/logo images simply yield no lines)."""
    tmp = tempfile.mkdtemp(prefix="rfq_images_")
    lines = []
    try:
        atts = msg.Attachments
        for i in range(1, atts.Count + 1):
            try:
                att = atts.Item(i)
                name = str(getattr(att, "FileName", "") or "")
                if not name.lower().endswith(IMAGE_EXT):
                    continue
                path = os.path.join(tmp, name)
                att.SaveAsFile(path)
                try:
                    lines.extend(lines_from_image(path, scale=scale))
                except Exception as ex:
                    print("  [image_rfq] OCR failed for", name, ":", ex)
            except Exception:
                continue
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return lines

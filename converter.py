import io
import json
import math
import os
import re
import subprocess
import tempfile
import uuid
import zipfile
from xml.sax.saxutils import escape

import numpy as np
import pymupdf
from fontTools.merge import Merger
from fontTools.ttLib import TTFont
from PIL import Image, ImageFont

from vector_decompose import decompose_page_visuals

PT_TO_EMU = 12700
PT_TO_TWIPS = 20

# Curated substitution table matching verified Canva/Office equivalents
CURATED_FONT_MAP = {
    "TimesNewRomanPSMT": ("Times New Roman", False, False),
    "TimesNewRomanPS-BoldMT": ("Times New Roman", True, False),
    "TimesNewRomanPS-ItalicMT": ("Times New Roman", False, True),
    "TimesNewRomanPS-BoldItalicMT": ("Times New Roman", True, True),
    "Luckybones-Bold": ("Comic Sans MS", True, False),
    "AdigianaToybox": ("Comic Sans MS", True, False),
    "Mommi-ExtraBold": ("Arial Rounded MT Bold", False, False),
    "Mommi-Regular": ("Century Gothic", False, False),
    "CanvaSans-Regular": ("Arial", False, False),
    "NotoSans-Regular": ("Arial", False, False),
    "MrDafoe-Regular": ("Brush Script MT", False, False),
    "CormorantGaramond-Bold": ("Garamond", True, False),
    "CormorantGaramond-BoldIt": ("Garamond", True, True),
    "CormorantGaramond-Regular": ("Garamond", False, False),
    "CormorantGaramond-Italic": ("Garamond", False, True),
    "Mommi-Medium": ("Century Gothic", False, False),
    "Mommi-Italic": ("Century Gothic", False, True),
    "Mommi-BoldItalic": ("Century Gothic", True, True),
    "Mango-Regular": ("Arial Rounded MT Bold", False, False),
    "NF-Lepetitcochon-Regular": ("Arial Rounded MT Bold", False, False),
    "lulu-Regular": ("Comic Sans MS", False, False),
    "RocaOne-Hv": ("Arial Rounded MT Bold", False, False),
    "TANHEADLINE-Regular": ("Times New Roman", True, False),
    "CAGenerated": ("Arial", False, False),
}

# Verified baseline vertical corrections (pt)
FONT_DY_OFFSETS = {
    "Arial": -0.574,
    "Century Gothic": -0.585,
    "Times New Roman": -0.677,
}

# Explicit fast-path font file hints for guaranteed system resolution
KNOWN_FONT_FILES = {
    ("Times New Roman", False, False): "times.ttf",
    ("Times New Roman", True, False): "timesbd.ttf",
    ("Times New Roman", False, True): "timesi.ttf",
    ("Times New Roman", True, True): "timesbi.ttf",
    ("Comic Sans MS", False, False): "comic.ttf",
    ("Comic Sans MS", True, False): "comicbd.ttf",
    ("Comic Sans MS", False, True): "comici.ttf",
    ("Comic Sans MS", True, True): "comicz.ttf",
    ("Arial Rounded MT Bold", False, False): "ARLRDBD.TTF",
    ("Arial Rounded MT Bold", True, False): "ARLRDBD.TTF",
    ("Century Gothic", False, False): "GOTHIC.TTF",
    ("Century Gothic", True, False): "GOTHICB.TTF",
    ("Century Gothic", False, True): "GOTHICI.TTF",
    ("Century Gothic", True, True): "GOTHICBI.TTF",
    ("Arial", False, False): "arial.ttf",
    ("Arial", True, False): "arialbd.ttf",
    ("Arial", False, True): "ariali.ttf",
    ("Arial", True, True): "arialbi.ttf",
    ("Brush Script MT", False, False): "BRUSHSCI.TTF",
    ("Brush Script MT", False, True): "BRUSHSCI.TTF",
    ("Courier New", False, False): "cour.ttf",
    ("Courier New", True, False): "courbd.ttf",
    ("Courier New", False, True): "couri.ttf",
    ("Courier New", True, True): "courbi.ttf",
    ("Dubai", False, False): "DUBAI-REGULAR.TTF",
    ("Dubai", True, False): "DUBAI-BOLD.TTF",
    ("Arabic Typesetting", False, False): "arabtype.ttf",
    ("Garamond", False, False): "GARA.TTF",
    ("Garamond", True, False): "GARABD.TTF",
    ("Garamond", False, True): "GARAIT.TTF",
    ("Garamond", True, True): "GARABD.TTF",
}

_WINRT_OCR_PS = r"""param(
    [string]$ImgPath,
    [string]$LangCsv,
    [string]$OutJsonPath
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType=WindowsRuntime] | Out-Null
[Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime] | Out-Null

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]

function Await-WinRT($WinRtTask, $ResultType) {
    $netTask = $asTaskGeneric.MakeGenericMethod($ResultType).Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    return $netTask.Result
}

$file = Await-WinRT ([Windows.Storage.StorageFile]::GetFileFromPathAsync($ImgPath)) ([Windows.Storage.StorageFile])
$stream = Await-WinRT ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
$decoder = Await-WinRT ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$bitmap = Await-WinRT ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])

$langs = @()
if ($LangCsv -eq 'auto' -or [string]::IsNullOrWhiteSpace($LangCsv)) {
    $langs = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages | ForEach-Object { $_.LanguageTag }
} else {
    $langs = $LangCsv.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }
}

$results = @()
foreach ($tag in $langs) {
    try {
        $lang = [Windows.Globalization.Language]::new($tag)
        $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
        if ($null -eq $engine) { continue }
        $ocrRes = Await-WinRT ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $linesOut = @()
        foreach ($ln in $ocrRes.Lines) {
            $wordsOut = @()
            $minX = [double]::MaxValue
            $minY = [double]::MaxValue
            $maxX = 0.0
            $maxY = 0.0
            foreach ($w in $ln.Words) {
                $r = $w.BoundingRect
                if ($r.X -lt $minX) { $minX = $r.X }
                if ($r.Y -lt $minY) { $minY = $r.Y }
                if (($r.X + $r.Width) -gt $maxX) { $maxX = $r.X + $r.Width }
                if (($r.Y + $r.Height) -gt $maxY) { $maxY = $r.Y + $r.Height }
                $wordsOut += @{
                    text = $w.Text
                    x = [math]::Round($r.X, 2)
                    y = [math]::Round($r.Y, 2)
                    w = [math]::Round($r.Width, 2)
                    h = [math]::Round($r.Height, 2)
                }
            }
            if ($wordsOut.Count -gt 0) {
                $linesOut += @{
                    text = $ln.Text
                    x = [math]::Round($minX, 2)
                    y = [math]::Round($minY, 2)
                    w = [math]::Round(($maxX - $minX), 2)
                    h = [math]::Round(($maxY - $minY), 2)
                    words = $wordsOut
                }
            }
        }
        $results += @{
            lang = $tag
            text = $ocrRes.Text
            lines = $linesOut
        }
    } catch {
        continue
    }
}

$stream.Dispose()
$jsonText = $results | ConvertTo-Json -Depth 6 -Compress
[System.IO.File]::WriteAllText($OutJsonPath, $jsonText, (New-Object System.Text.UTF8Encoding $false))
"""


def _norm_font_key(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", name.lower())


def get_available_ocr_languages() -> list:
    """Query installed Windows WinRT OCR recognizer languages offline."""
    cmd = (
        "[Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType=WindowsRuntime] | Out-Null; "
        "([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages | ForEach-Object { $_.LanguageTag }) -join ','"
    )
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        r = subprocess.run(
            ["powershell", "-NoProfile", "-Command", cmd],
            capture_output=True,
            text=True,
            timeout=15,
            creationflags=creationflags,
        )
        if r.returncode == 0 and r.stdout.strip():
            return [x.strip() for x in r.stdout.strip().split(",") if x.strip()]
    except Exception:
        pass
    return []


def _compute_font_vertical_metrics(tt: TTFont) -> dict:
    upm = max(1, int(tt["head"].unitsPerEm))
    os2 = tt["OS/2"]
    win_asc = int(os2.usWinAscent)
    win_desc = int(os2.usWinDescent)
    fs_sel = int(os2.fsSelection)
    typo_asc = int(getattr(os2, "sTypoAscender", win_asc))
    typo_desc = int(getattr(os2, "sTypoDescender", -win_desc))
    typo_gap = int(getattr(os2, "sTypoLineGap", 0))
    use_typo = bool(fs_sel & 0x80)
    line_asc = float(typo_asc + max(0, typo_gap)) if (use_typo and typo_asc > 0) else float(win_asc)
    font_h_em = max(
        1.5,
        ((win_asc + win_desc) / upm) * 1.18,
        ((typo_asc - typo_desc + max(0, typo_gap)) / upm) * 1.18,
    )
    return {
        "upm": upm,
        "winAscent": win_asc,
        "winDescent": win_desc,
        "lineAscent": line_asc,
        "fontHeightEm": font_h_em,
        "fsSelection": fs_sel,
    }


class FontRegistry:
    """Scans system fonts once and provides metrics + PIL measuring for any PDF font."""

    def __init__(self):
        self.by_key = {}       # (norm_name, bold, italic) -> entry
        self.by_norm = {}      # norm_name -> entry
        self.by_file = {}      # lowercase filename -> entry
        self.migrated = {}     # clean_pdf_font -> entry
        self.migrated_norm = {}  # norm_name -> entry
        self.migrated_by_page = {}  # (page_no, clean_pdf_font) -> entry
        self.pil_cache = {}
        self._scan_fonts()

    def register_migrated_font(self, pdf_name: str, entry: dict, page_no: int = 0):
        if page_no > 0:
            self.migrated_by_page[(page_no, pdf_name)] = entry
            return
        self.migrated[pdf_name] = entry
        if len(pdf_name) > 23:
            self.migrated.setdefault(pdf_name[:23], entry)
        nk = _norm_font_key(pdf_name)
        if nk:
            self.migrated_norm.setdefault(nk, entry)

    def has_system_font(self, fam_name: str) -> bool:
        return _norm_font_key(fam_name) in self.by_norm

    def _font_dirs(self) -> list:
        dirs = [r"C:\Windows\Fonts"]
        local_app = os.environ.get("LOCALAPPDATA", "")
        if local_app:
            user_fonts = os.path.join(local_app, "Microsoft", "Windows", "Fonts")
            if os.path.isdir(user_fonts):
                dirs.append(user_fonts)
        return [d for d in dirs if os.path.isdir(d)]

    def _scan_fonts(self):
        for fdir in self._font_dirs():
            try:
                names = os.listdir(fdir)
            except OSError:
                continue
            for fn in names:
                ext = os.path.splitext(fn)[1].lower()
                if ext not in (".ttf", ".otf", ".ttc"):
                    continue
                fpath = os.path.join(fdir, fn)
                try:
                    kwargs = {"fontNumber": 0} if ext == ".ttc" else {}
                    tt = TTFont(fpath, lazy=True, **kwargs)
                    vmetrics = _compute_font_vertical_metrics(tt)
                    fs_sel = vmetrics["fsSelection"]
                    is_bold = bool(fs_sel & (1 << 5))
                    is_italic = bool(fs_sel & 1)

                    fam_names = set()
                    for rec in tt["name"].names:
                        if rec.nameID in (1, 4, 6, 16):
                            try:
                                val = rec.toUnicode().strip()
                                if val:
                                    fam_names.add(val)
                            except Exception:
                                pass
                    tt.close()

                    entry = {
                        "path": fpath,
                        "filename": fn,
                        **vmetrics,
                        "bold": is_bold,
                        "italic": is_italic,
                        "family": sorted(fam_names, key=len)[0] if fam_names else os.path.splitext(fn)[0],
                    }
                    self.by_file[fn.lower()] = entry
                    for nm in fam_names:
                        nk = _norm_font_key(nm)
                        if not nk:
                            continue
                        self.by_key.setdefault((nk, is_bold, is_italic), entry)
                        self.by_norm.setdefault(nk, entry)
                except Exception:
                    continue

    def resolve(self, pdf_font_raw: str, span_flags: int = 0, page_no: int = 0) -> dict:
        pdf_font = pdf_font_raw.split("+", 1)[1] if "+" in pdf_font_raw else pdf_font_raw
        if page_no > 0 and (page_no, pdf_font) in self.migrated_by_page:
            return self.migrated_by_page[(page_no, pdf_font)]
        if pdf_font in self.migrated:
            return self.migrated[pdf_font]
        nk_raw = _norm_font_key(pdf_font)
        if nk_raw in self.migrated_norm:
            return self.migrated_norm[nk_raw]
        if len(pdf_font) >= 18:
            for k, v in self.migrated.items():
                if k.startswith(pdf_font):
                    return v
        if pdf_font in CURATED_FONT_MAP:
            wfont, bold, italic = CURATED_FONT_MAP[pdf_font]
            return self._get_entry_for_word_font(wfont, bold, italic)

        lower = pdf_font.lower()
        is_bold = bool(span_flags & 16) or any(k in lower for k in ("bold", "black", "heavy", "demi", "semibold", "extrabold"))
        is_italic = bool(span_flags & 2) or any(k in lower for k in ("italic", "oblique", "slant"))

        # Strip style suffixes for matching installed font families
        base = re.sub(r"[-_,]?(bold|italic|oblique|regular|medium|light|semibold|extrabold|black|heavy|psmt|mt|ps)+", "", pdf_font, flags=re.I)
        for cand in (pdf_font, base):
            nk = _norm_font_key(cand)
            if (nk, is_bold, is_italic) in self.by_key:
                e = self.by_key[(nk, is_bold, is_italic)]
                return {**e, "word_font": e["family"], "bold": is_bold, "italic": is_italic}
            if nk in self.by_norm:
                e = self.by_norm[nk]
                return {**e, "word_font": e["family"], "bold": is_bold, "italic": is_italic}

        # Category fallback
        if any(k in lower for k in ("times", "garamond", "georgia", "cambria", "palatino", "minion", "serif", "baskerville")):
            wfont = "Times New Roman"
        elif any(k in lower for k in ("courier", "consolas", "mono", "code", "typewriter")):
            wfont = "Courier New"
        elif any(k in lower for k in ("script", "brush", "dafoe", "hand", "pacifico", "cursive", "callig")):
            wfont = "Brush Script MT"
        elif any(k in lower for k in ("comic", "toy", "bubble", "luck", "chalk", "marker")):
            wfont = "Comic Sans MS"
        else:
            wfont = "Arial"
        return self._get_entry_for_word_font(wfont, is_bold, is_italic)

    def _get_entry_for_word_font(self, word_font: str, bold: bool, italic: bool) -> dict:
        fn = KNOWN_FONT_FILES.get((word_font, bold, italic)) or KNOWN_FONT_FILES.get((word_font, False, False))
        if fn and fn.lower() in self.by_file:
            e = self.by_file[fn.lower()]
            return {**e, "word_font": word_font, "bold": bold, "italic": italic}
        nk = _norm_font_key(word_font)
        e = self.by_key.get((nk, bold, italic)) or self.by_norm.get(nk) or self.by_file.get("arial.ttf")
        if e is None:
            return {
                "path": "",
                "upm": 2048,
                "winAscent": 1854,
                "winDescent": 434,
                "word_font": word_font,
                "bold": bold,
                "italic": italic,
            }
        return {**e, "word_font": word_font, "bold": bold, "italic": italic}

    def measure_text_pt(self, font_entry: dict, size_pt: float, text: str) -> float:
        if not text:
            return 0.0
        ttf_bytes = font_entry.get("ttf_bytes")
        fpath = font_entry.get("path", "")
        if not ttf_bytes and (not fpath or not os.path.exists(fpath)):
            return len(text) * size_pt * 0.5
        sz16 = max(16, int(round(size_pt * 16)))
        cache_src = font_entry.get("cache_id") if ttf_bytes else fpath
        key = (cache_src, sz16)
        if key not in self.pil_cache:
            try:
                src = io.BytesIO(ttf_bytes) if ttf_bytes else fpath
                self.pil_cache[key] = ImageFont.truetype(src, size=sz16)
            except Exception:
                return len(text) * size_pt * 0.5
        return self.pil_cache[key].getlength(text) / 16.0


def emu(pt: float) -> int:
    return int(round(pt * PT_TO_EMU))


def xml_text(s: str) -> str:
    cleaned = "".join(ch for ch in s if ch in ("\t", "\n", "\r") or ord(ch) >= 0x20)
    return escape(cleaned)


def _hide_text_in_stream(data: bytes, type3_refs: set = None) -> bytes:
    text = data.decode("latin1")
    if not type3_refs:
        text = re.sub(r"(?<![A-Za-z0-9_])BT(?![A-Za-z0-9_])", "BT 3 Tr", text)
        text = re.sub(r"(?<![A-Za-z0-9_])[0-7]\s+Tr(?![A-Za-z0-9_])", "3 Tr", text)
        return text.encode("latin1")

    # Preserve Type3 outline/glow fonts in the rendered background while hiding all other text
    def _tf_repl(m):
        fname = m.group(1)
        tr_val = "0 Tr" if fname in type3_refs else "3 Tr"
        return f"{tr_val} {m.group(0)}"

    text = re.sub(r"(?<![A-Za-z0-9_])BT(?![A-Za-z0-9_])", "BT 3 Tr", text)
    text = re.sub(r"(?<![A-Za-z0-9_])[0-7]\s+Tr(?![A-Za-z0-9_])", "3 Tr", text)
    text = re.sub(r"/([A-Za-z0-9_]+)\s+[-+]?\d*\.?\d+\s+Tf(?![A-Za-z0-9_])", _tf_repl, text)
    return text.encode("latin1")


def _is_ocr_garbage(text: str) -> bool:
    non_ws = re.sub(r"\s+", "", text)
    if not non_ws:
        return True
    if not re.search(r"[A-Za-z0-9\u0600-\u06FF]", non_ws):
        return True
    # Reject gibberish containing many Latin-1 symbol/accent noise chars mixed with punctuation
    weird = sum(1 for ch in non_ws if ch in "±§¶¤¦¨ª«¬®¯°²³µ·¹º»¼½¾¿×÷ØøÞþßÆæÅåÄäÜüÖö£¥€")
    punct = sum(1 for ch in non_ws if ch in "[]{}<>|=+~^_`\\")
    if (weird + punct) / float(len(non_ws)) > 0.22:
        return True
    return False


def _srgb_rel_lum(rgb) -> float:
    out = []
    for c in rgb:
        v = float(c) / 255.0
        out.append(v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4)
    return 0.2126 * out[0] + 0.7152 * out[1] + 0.0722 * out[2]


def _wcag_contrast(c1, c2) -> float:
    l1, l2 = _srgb_rel_lum(c1), _srgb_rel_lum(c2)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _ensure_visible_text_color(
    color_hex: str,
    bbox_pt: tuple,
    bg_pil: Image.Image,
    page_size: tuple,
    has_halo: bool = False,
) -> str:
    """Rescue text color when it blends into the backdrop directly behind it."""
    if bg_pil is None or page_size is None:
        return color_hex
    pw, ph = page_size
    if pw <= 0 or ph <= 0:
        return color_hex
    x0, y0, x1, y1 = bbox_pt
    px0 = max(0, int(round(x0 * bg_pil.width / pw)))
    py0 = max(0, int(round(y0 * bg_pil.height / ph)))
    px1 = min(bg_pil.width, int(round(x1 * bg_pil.width / pw)))
    py1 = min(bg_pil.height, int(round(y1 * bg_pil.height / ph)))
    if px1 <= px0 or py1 <= py0:
        return color_hex

    arr = np.asarray(bg_pil.crop((px0, py0, px1, py1)).convert("RGB"), dtype=float).reshape(-1, 3)
    if arr.size == 0:
        return color_hex

    c_int = int(color_hex, 16)
    trgb = np.array([(c_int >> 16) & 255, (c_int >> 8) & 255, c_int & 255], dtype=float)
    bg_med = np.median(arr, axis=0)
    dists = np.linalg.norm(arr - trgb, axis=1)
    med_dist = float(np.linalg.norm(trgb - bg_med))
    p70_dist = float(np.percentile(dists, 70))
    frac_strong_halo = float((dists >= 115.0).mean())
    cr = _wcag_contrast(trgb, bg_med)
    t_lum = _srgb_rel_lum(trgb)
    b_lum = _srgb_rel_lum(bg_med)

    if not has_halo and frac_strong_halo < 0.22:
        same_white = (t_lum > 0.72 and b_lum > 0.72 and p70_dist < 90.0)
        same_dark = (t_lum < 0.08 and b_lum < 0.08 and p70_dist < 90.0)
        low_contrast = (med_dist < 56.0 and cr < 1.55)
        if same_white or same_dark or low_contrast:
            return "000000" if b_lum > 0.179 else "FFFFFF"
    return color_hex


def _obfuscate_odttf(ttf_bytes: bytes, guid_str: str) -> bytes:
    """OOXML EC-376 / MS-DOCX font obfuscation (XOR first 32 bytes with reversed GUID bytes)."""
    hex_str = re.sub(r"[^0-9A-Fa-f]", "", guid_str)
    key = bytes.fromhex(hex_str)[::-1]
    data = bytearray(ttf_bytes)
    for i in range(min(32, len(data))):
        data[i] ^= key[i % 16]
    return bytes(data)


def _merge_ttf_subsets(bufs: list) -> bytes:
    if len(bufs) == 1:
        tt = TTFont(io.BytesIO(bufs[0]))
        tt["OS/2"].fsType = 0
        out = io.BytesIO()
        tt.save(out)
        tt.close()
        return out.getvalue()

    tmp_files = []
    try:
        for b in bufs:
            tt = TTFont(io.BytesIO(b))
            tt["OS/2"].fsType = 0
            for tbl in ("VDMX", "hdmx", "cvt ", "fpgm", "prep"):
                if tbl in tt:
                    del tt[tbl]
            tf = tempfile.NamedTemporaryFile(suffix=".ttf", delete=False)
            tt.save(tf.name)
            tf.close()
            tt.close()
            tmp_files.append(tf.name)
        merged = Merger().merge(tmp_files)
        merged["OS/2"].fsType = 0
        out = io.BytesIO()
        merged.save(out)
        merged.close()
        return out.getvalue()
    finally:
        for p in tmp_files:
            try:
                os.remove(p)
            except OSError:
                pass


def _rewrite_ttf_family_name(ttf_bytes: bytes, new_fam: str, sub: str = "Regular") -> bytes:
    tt = TTFont(io.BytesIO(ttf_bytes))
    ps_name = re.sub(r"[^A-Za-z0-9\-]", "", new_fam)[:40] or "MigratedFont"
    full_name = f"{new_fam} {sub}".strip() if sub and sub != "Regular" else new_fam
    nt = tt["name"]
    for pid, peid, lid in ((3, 1, 0x0409), (1, 0, 0)):
        nt.setName(new_fam, 1, pid, peid, lid)
        nt.setName(sub or "Regular", 2, pid, peid, lid)
        nt.setName(full_name, 4, pid, peid, lid)
        nt.setName(ps_name, 6, pid, peid, lid)
        nt.setName(new_fam, 16, pid, peid, lid)
    tt["OS/2"].fsType = 0
    out = io.BytesIO()
    tt.save(out)
    tt.close()
    return out.getvalue()


def _extract_and_migrate_pdf_fonts(orig_doc: pymupdf.Document, font_reg: FontRegistry) -> dict:
    """Extract, merge, and register PDF-embedded TrueType fonts not installed natively on Windows."""
    raw_by_name = {}
    per_page_by_name = {}  # (pno, bn) -> [bufs] for synthetic per-page fonts like CAGenerated
    for p_idx, page in enumerate(orig_doc):
        pno = p_idx + 1
        for f in page.get_fonts(full=True):
            xref, _, _, name = f[:4]
            bn = name.split("+", 1)[-1] if "+" in name else name
            if not bn or bn.startswith("Type3"):
                continue
            try:
                _, ext2, _, buf = orig_doc.extract_font(xref)
            except Exception:
                continue
            if ext2 == "ttf" and buf:
                if bn == "CAGenerated":
                    per_page_by_name.setdefault((pno, bn), []).append(buf)
                else:
                    raw_by_name.setdefault(bn, []).append(buf)

    font_table_entries = {}  # fam -> {embed_tag: (odttf_bytes, guid)}
    for idx, (bn, bufs) in enumerate(sorted(raw_by_name.items())):
        uniq_bufs = list(dict.fromkeys(bufs))
        try:
            tt0 = TTFont(io.BytesIO(uniq_bufs[0]))
            fam = (tt0["name"].getDebugName(1) or bn).strip() or bn
            sub = (tt0["name"].getDebugName(2) or "Regular").strip()
            tt0.close()
        except Exception:
            continue

        # Skip fonts whose family is already installed natively in full on Windows
        if font_reg.has_system_font(fam) or (
            bn in CURATED_FONT_MAP
            and font_reg.has_system_font(CURATED_FONT_MAP[bn][0])
            and (
                bn.startswith("TimesNewRoman")
                or bn.startswith("Arial")
                or bn.startswith("Calibri")
                or bn.startswith("Cambria")
            )
        ):
            continue

        try:
            merged_bytes = _merge_ttf_subsets(uniq_bufs)
            tt = TTFont(io.BytesIO(merged_bytes))
            cmap = tt.getBestCmap() or {}
            if not cmap:
                tt.close()
                continue
            vmetrics = _compute_font_vertical_metrics(tt)
            tt.close()
        except Exception:
            continue

        sub_l = sub.lower()
        if "bold" in sub_l and "italic" in sub_l:
            embed_tag, bold, italic = "embedBoldItalic", True, True
        elif "bold" in sub_l:
            embed_tag, bold, italic = "embedBold", True, False
        elif "italic" in sub_l or "oblique" in sub_l:
            embed_tag, bold, italic = "embedItalic", False, True
        else:
            embed_tag, bold, italic = "embedRegular", False, False

        # Avoid overwriting an already-claimed (family, slot) from a different PDF font
        if fam in font_table_entries and embed_tag in font_table_entries[fam]:
            fam = bn
            embed_tag, bold, italic = "embedRegular", False, False
            try:
                merged_bytes = _rewrite_ttf_family_name(merged_bytes, fam, "Regular")
            except Exception:
                pass

        guid = "{" + str(uuid.uuid4()).upper() + "}"
        font_table_entries.setdefault(fam, {})[embed_tag] = (_obfuscate_odttf(merged_bytes, guid), guid)
        font_reg.register_migrated_font(
            bn,
            {
                "ttf_bytes": merged_bytes,
                "cache_id": f"mig_{idx}_{bn}",
                **vmetrics,
                "word_font": fam,
                "bold": bold,
                "italic": italic,
            },
        )

    # Migrate per-page synthetic Canva effect fonts (e.g. CAGenerated curved titles) with unique names
    for idx, ((pno, bn), bufs) in enumerate(sorted(per_page_by_name.items())):
        uniq_bufs = list(dict.fromkeys(bufs))
        try:
            merged_bytes = _merge_ttf_subsets(uniq_bufs)
            fam = f"CAFont_p{pno:03d}"
            merged_bytes = _rewrite_ttf_family_name(merged_bytes, fam, "Regular")
            tt = TTFont(io.BytesIO(merged_bytes))
            cmap = tt.getBestCmap() or {}
            if not cmap:
                tt.close()
                continue
            vmetrics = _compute_font_vertical_metrics(tt)
            tt.close()
        except Exception:
            continue

        guid = "{" + str(uuid.uuid4()).upper() + "}"
        font_table_entries.setdefault(fam, {})["embedRegular"] = (_obfuscate_odttf(merged_bytes, guid), guid)
        font_reg.register_migrated_font(
            bn,
            {
                "ttf_bytes": merged_bytes,
                "cache_id": f"mig_p{pno}_{idx}_{bn}",
                **vmetrics,
                "word_font": fam,
                "bold": False,
                "italic": False,
            },
            page_no=pno,
        )
    return font_table_entries


def _line_is_occluded(line_bbox: tuple, line_seqno: int, opaque_rects: list, bg_pil=None, page_size=None) -> bool:
    if line_seqno < 0 or not opaque_rects:
        return False
    lx0, ly0, lx1, ly1 = line_bbox
    l_area = max(1e-3, (lx1 - lx0) * (ly1 - ly0))
    for d_seq, dr, d_fill in opaque_rects:
        if d_seq <= line_seqno:
            continue
        ix0 = max(lx0, dr[0])
        iy0 = max(ly0, dr[1])
        ix1 = min(lx1, dr[2])
        iy1 = min(ly1, dr[3])
        if ix1 > ix0 and iy1 > iy0:
            cov = ((ix1 - ix0) * (iy1 - iy0)) / l_area
            if cov >= 0.85:
                # Pixel-verify against bg_pil (non-Type3 text hidden) so hollow shapes never hide text
                if bg_pil is not None and page_size is not None and d_fill is not None and len(d_fill) >= 3:
                    try:
                        pw, ph = page_size
                        px0 = max(0, int(round(lx0 * bg_pil.width / max(1.0, pw))))
                        py0 = max(0, int(round(ly0 * bg_pil.height / max(1.0, ph))))
                        px1 = min(bg_pil.width, int(round(lx1 * bg_pil.width / max(1.0, pw))))
                        py1 = min(bg_pil.height, int(round(ly1 * bg_pil.height / max(1.0, ph))))
                        if px1 > px0 and py1 > py0:
                            arr = np.asarray(bg_pil.crop((px0, py0, px1, py1)), dtype=np.int16)
                            fc = np.array([int(round(c * 255)) for c in d_fill[:3]], dtype=np.int16)
                            dist = np.abs(arr - fc).max(axis=2)
                            if float((dist <= 32).mean()) < 0.90:
                                continue
                    except Exception:
                        pass
                return True
    return False


def _bbox_iou(b1: tuple, b2: tuple) -> float:
    ix0 = max(b1[0], b2[0])
    iy0 = max(b1[1], b2[1])
    ix1 = min(b1[2], b2[2])
    iy1 = min(b1[3], b2[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0
    inter = (ix1 - ix0) * (iy1 - iy0)
    a1 = max(1e-3, (b1[2] - b1[0]) * (b1[3] - b1[1]))
    a2 = max(1e-3, (b2[2] - b2[0]) * (b2[3] - b2[1]))
    return inter / min(a1, a2)


def clean_pdf_font_is_type3(font_name: str) -> bool:
    f = font_name.split("+", 1)[1] if "+" in font_name else font_name
    return f.startswith("Type3")


def _remove_image_do(data: bytes, img_name: str):
    text = data.decode("latin1")
    pattern = r"/" + re.escape(img_name) + r"(?![A-Za-z0-9_])\s+Do(?![A-Za-z0-9_])"
    text, n = re.subn(pattern, "", text)
    return text.encode("latin1"), n


def _run_winrt_ocr(img_path: str, lang_csv: str = "auto") -> list:
    """Run Windows WinRT OCR completely offline via PowerShell."""
    ps_file = None
    json_file = None
    try:
        with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8") as f:
            f.write(_WINRT_OCR_PS)
            ps_file = f.name
        with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as jf:
            json_file = jf.name
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        r = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_file, img_path, lang_csv, json_file],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            creationflags=creationflags,
        )
        if r.returncode != 0 or not os.path.exists(json_file):
            return []
        with open(json_file, "r", encoding="utf-8") as jf:
            payload = jf.read().strip()
        if not payload:
            return []
        raw = json.loads(payload)
        if isinstance(raw, dict):
            raw = [raw]
        if not raw:
            return []

        # Pick best language result
        def score_result(res):
            txt = res.get("text", "")
            non_ws = re.sub(r"\s+", "", txt)
            ar_chars = len(re.findall(r"[\u0600-\u06FF]", non_ws))
            lat_chars = len(re.findall(r"[A-Za-z0-9]", non_ws))
            # If Arabic script dominates in ar-SA run, strongly prefer it
            if ar_chars > 5 and ar_chars >= lat_chars:
                return (2, ar_chars * 2 + len(non_ws))
            return (1, len(non_ws))

        best = max(raw, key=score_result)
        raw_lines = best.get("lines") or []
        if isinstance(raw_lines, dict):
            raw_lines = [raw_lines]

        cleaned_lines = []
        for ln in raw_lines:
            words = ln.get("words") or []
            if isinstance(words, dict):
                words = [words]
            raw_txt = ln.get("text", "").strip()
            if not raw_txt or _is_ocr_garbage(raw_txt):
                continue
            has_ar = bool(re.search(r"[\u0600-\u06FF]", raw_txt))
            if has_ar and words:
                # WinRT joins words LTR; sort RTL by descending right edge for logical Arabic order
                words_sorted = sorted(words, key=lambda w: -(float(w["x"]) + float(w["w"])))
                fixed_text = " ".join(w["text"] for w in words_sorted)
            else:
                words_sorted = sorted(words, key=lambda w: float(w["x"])) if words else []
                fixed_text = raw_txt
            cleaned_lines.append({
                "text": fixed_text,
                "x": float(ln["x"]),
                "y": float(ln["y"]),
                "w": float(ln["w"]),
                "h": float(ln["h"]),
                "words": words_sorted,
            })
        return cleaned_lines
    except Exception:
        return []
    finally:
        for p in (ps_file, json_file):
            if p and os.path.exists(p):
                try:
                    os.remove(p)
                except OSError:
                    pass


def _erase_ocr_text_and_sample_colors(pil_img: Image.Image, ocr_lines: list) -> tuple:
    """
    Erase recognized word bboxes from pil_img using local border sampling +
    row-wise ±40 px non-masked median fill, returning (cleaned_pil, line_word_colors).
    """
    orig_mode = pil_img.mode
    if orig_mode == "RGBA":
        rgba = np.array(pil_img)
        arr = rgba[:, :, :3].copy()
        alpha = rgba[:, :, 3]
    else:
        arr = np.array(pil_img.convert("RGB"))
        alpha = None

    H, W = arr.shape[:2]
    cleaned = arr.copy()
    line_word_colors = []

    def _local_ring_bg(bx0, by0, bx1, by1):
        ring = 6
        rx0, ry0 = max(0, bx0 - ring), max(0, by0 - ring)
        rx1, ry1 = min(W, bx1 + ring), min(H, by1 + ring)
        ring_pixels = []
        if ry0 < by0:
            ring_pixels.append(arr[ry0:by0, rx0:rx1].reshape(-1, 3))
        if by1 < ry1:
            ring_pixels.append(arr[by1:ry1, rx0:rx1].reshape(-1, 3))
        if rx0 < bx0:
            ring_pixels.append(arr[by0:by1, rx0:bx0].reshape(-1, 3))
        if bx1 < rx1:
            ring_pixels.append(arr[by0:by1, bx1:rx1].reshape(-1, 3))
        if ring_pixels:
            return np.median(np.vstack(ring_pixels), axis=0).astype(float)
        return np.array([255.0, 255.0, 255.0], dtype=float)

    def _sample_box_color(bx0, by0, bx1, by1):
        sub_orig = arr[by0:by1, bx0:bx1]
        if sub_orig.size == 0:
            return "000000"
        bg_med = _local_ring_bg(bx0, by0, bx1, by1)
        flat = sub_orig.reshape(-1, 3).astype(float)
        dists = np.linalg.norm(flat - bg_med, axis=1)
        fg = flat[dists > 36.0]
        if len(fg) < 6:
            fg = flat[dists > 20.0]
        if len(fg) > 0:
            med = np.median(fg, axis=0).astype(int)
            return f"{med[0]:02X}{med[1]:02X}{med[2]:02X}"
        return "000000" if _srgb_rel_lum(bg_med) > 0.179 else "FFFFFF"

    def _erase_box(lx, ly, lw, lh):
        pad = max(2, min(4, int(round(lh * 0.08))))
        x0 = max(0, lx - pad)
        y0 = max(0, ly - pad)
        x1 = min(W, lx + lw + pad)
        y1 = min(H, ly + lh + pad)
        if x1 <= x0 or y1 <= y0:
            return

        bg_med = _local_ring_bg(x0, y0, x1, y1).astype(np.uint8)

        patch = cleaned[y0:y1, x0:x1].copy()
        bg_luma = float(bg_med.mean())
        luma = patch.mean(axis=2)
        diff_bg = np.abs(patch.astype(int) - bg_med.astype(int)).max(axis=2)
        is_text = (np.abs(luma - bg_luma) > 18.0) | (diff_bg > 28)

        mask = np.zeros_like(is_text, dtype=bool)
        ph, pw = is_text.shape
        for dy in range(-2, 3):
            for dx in range(-2, 3):
                ys_dst = slice(max(0, dy), min(ph, ph + dy))
                xs_dst = slice(max(0, dx), min(pw, pw + dx))
                ys_src = slice(max(0, -dy), min(ph, ph - dy))
                xs_src = slice(max(0, -dx), min(pw, pw - dx))
                mask[ys_dst, xs_dst] |= is_text[ys_src, xs_src]

        patch_out = patch.copy()
        for r_idx in range(ph):
            row_m = mask[r_idx]
            xs_bad = np.where(row_m)[0]
            if len(xs_bad) == 0:
                continue
            xs_good = np.where(~row_m)[0]
            if len(xs_good) == 0:
                patch_out[r_idx, xs_bad] = bg_med
                continue
            for xb in xs_bad:
                lo = max(0, xb - 40)
                hi = min(pw, xb + 41)
                win_good = xs_good[(xs_good >= lo) & (xs_good < hi)]
                if len(win_good) > 0:
                    patch_out[r_idx, xb] = np.median(patch[r_idx, win_good], axis=0).astype(np.uint8)
                else:
                    patch_out[r_idx, xb] = bg_med
        cleaned[y0:y1, x0:x1] = patch_out

    for ln in ocr_lines:
        words = ln.get("words") or []
        if words:
            w_cols = []
            for w in words:
                wx0, wy0 = max(0, int(math.floor(w["x"]))), max(0, int(math.floor(w["y"])))
                wx1, wy1 = min(W, int(math.ceil(w["x"] + w["w"]))), min(H, int(math.ceil(w["y"] + w["h"])))
                w_cols.append(_sample_box_color(wx0, wy0, wx1, wy1))
                _erase_box(wx0, wy0, max(1, wx1 - wx0), max(1, wy1 - wy0))
            line_word_colors.append(w_cols)
        else:
            lx0, ly0 = max(0, int(math.floor(ln["x"]))), max(0, int(math.floor(ln["y"])))
            lx1, ly1 = min(W, int(math.ceil(ln["x"] + ln["w"]))), min(H, int(math.ceil(ln["y"] + ln["h"])))
            line_word_colors.append([_sample_box_color(lx0, ly0, lx1, ly1)])
            _erase_box(lx0, ly0, max(1, lx1 - lx0), max(1, ly1 - ly0))

    if alpha is not None:
        out_rgba = np.dstack([cleaned, alpha])
        return Image.fromarray(out_rgba, mode="RGBA"), line_word_colors
    return Image.fromarray(cleaned, mode="RGB"), line_word_colors


def _extract_placed_raster(doc: pymupdf.Document, page: pymupdf.Page, info: dict, imgs_full: dict) -> Image.Image:
    xref = info["xref"]
    smask = imgs_full[xref][1] if xref in imgs_full else 0
    pix = pymupdf.Pixmap(doc, xref)
    if pix.n - pix.alpha > 3:
        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
    if smask != 0:
        mask_pix = pymupdf.Pixmap(doc, smask)
        pix = pymupdf.Pixmap(pix, mask_pix)
    mode = "RGBA" if pix.alpha else "RGB"
    pil_img = Image.frombytes(mode, [pix.width, pix.height], pix.samples)

    t = info["transform"]
    a, b, c, d = t[0], t[1], t[2], t[3]
    if abs(b) < 1e-3 and abs(c) < 1e-3:
        if a < 0:
            pil_img = pil_img.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
        if d < 0:
            pil_img = pil_img.transpose(Image.Transpose.FLIP_TOP_BOTTOM)
    else:
        ang_u = math.degrees(math.atan2(b, a))
        pil_img = pil_img.rotate(-ang_u, expand=True)

    if pil_img.mode != "RGBA":
        pil_img = pil_img.convert("RGBA")
    return pil_img


class _IdGen:
    def __init__(self):
        self.doc_id = 0
        self.rel_id = 0

    def next_doc_id(self) -> int:
        self.doc_id += 1
        return self.doc_id

    def next_rel_id(self) -> str:
        self.rel_id += 1
        return f"rId{self.rel_id}"


def _make_pic_anchor(
    doc_id: int,
    name: str,
    rel_id: str,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    rel_height: int,
    behind_doc: int,
) -> str:
    cx = max(12700, emu(w_pt))
    cy = max(12700, emu(h_pt))
    ox = emu(x_pt)
    oy = emu(y_pt)
    return (
        f'<w:r><w:drawing>'
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="{rel_height}" behindDoc="{behind_doc}" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{ox}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{oy}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'<wp:docPr id="{doc_id}" name="{escape(name)}"/>'
        f'<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
        f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:pic>'
        f'<pic:nvPicPr><pic:cNvPr id="{doc_id}" name="{escape(name)}"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        f'</pic:pic>'
        f'</a:graphicData></a:graphic>'
        f'</wp:anchor>'
        f'</w:drawing></w:r>'
    )


def _make_textbox_anchor(
    doc_id: int,
    name: str,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    rel_height: int,
    paragraphs_xml: str,
    rot_60k: int = 0,
    wrap_mode: str = "none",
    anchor_v: str = "t",
) -> str:
    cx = max(12700, emu(w_pt))
    cy = max(12700, emu(h_pt))
    ox = emu(x_pt)
    oy = emu(y_pt)
    rot_attr = f' rot="{rot_60k}"' if rot_60k != 0 else ""
    return (
        f'<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="{rel_height}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{ox}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{oy}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'<wp:docPr id="{doc_id}" name="{escape(name)}"/>'
        f'<wp:cNvGraphicFramePr/>'
        f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f'<wps:wsp>'
        f'<wps:cNvSpPr txBox="1"/>'
        f'<wps:spPr>'
        f'<a:xfrm{rot_attr}><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'<a:noFill/><a:ln><a:noFill/></a:ln>'
        f'</wps:spPr>'
        f'<wps:txbx><w:txbxContent>{paragraphs_xml}</w:txbxContent></wps:txbx>'
        f'<wps:bodyPr rot="0" spcFirstLastPara="0" vertOverflow="overflow" horzOverflow="overflow" '
        f'vert="horz" wrap="{wrap_mode}" lIns="0" tIns="0" rIns="0" bIns="0" numCol="1" anchor="{anchor_v}" anchorCtr="0">'
        f'<a:noAutofit/>'
        f'</wps:bodyPr>'
        f'</wps:wsp>'
        f'</a:graphicData></a:graphic>'
        f'</wp:anchor>'
        f'</w:drawing></mc:Choice></mc:AlternateContent></w:r>'
    )


def _build_native_line_textbox(
    line: dict,
    font_reg: FontRegistry,
    doc_id: int,
    rel_height: int,
    bg_pil: Image.Image = None,
    page_size: tuple = None,
    page_no: int = 0,
) -> str:
    spans = line.get("spans", [])
    full_text = "".join(s["text"] for s in spans)
    if not full_text.strip():
        return ""

    dx_raw, dy_raw = line["dir"]
    dlen = math.hypot(dx_raw, dy_raw) or 1.0
    dx, dy = dx_raw / dlen, dy_raw / dlen
    is_rotated = (abs(dx - 1.0) > 1e-3) or (abs(dy) > 1e-3)
    is_vertical = is_rotated and (abs(dx) <= 0.05)
    is_oblique = is_rotated and (not is_vertical) and (abs(dy) > 0.05)

    runs_xml = []
    total_scaled_w = 0.0
    non_empty = [s for s in spans if s["text"].strip()]
    ref_span = max(non_empty, key=lambda s: s["size"]) if non_empty else spans[0]
    first_span = spans[0]

    for s in spans:
        txt = s["text"]
        if not txt:
            continue
        fentry = font_reg.resolve(s["font"], int(s.get("flags", 0)), page_no=page_no)
        word_font = fentry["word_font"]
        sz = float(s["size"])
        sz_half = max(2, int(round(sz * 2)))
        sz_word = sz_half / 2.0
        has_halo = bool(line.get("_has_type3_halo", False))
        color_hex = _ensure_visible_text_color(
            f"{s['color']:06X}", tuple(s["bbox"]), bg_pil, page_size, has_halo=has_halo
        )

        # Measure at the exact half-point size Word renders (eliminates overflow on 4-up/small cards)
        meas_w = font_reg.measure_text_pt(fentry, sz_word, txt)
        if is_vertical:
            pdf_len = float(s["bbox"][3] - s["bbox"][1])
        elif not is_rotated:
            pdf_len = float(s["bbox"][2] - s["bbox"][0])
        else:
            # Oblique span bbox mixes length + height projection; scale only by sz / sz_word
            pdf_len = meas_w * (sz / max(0.5, sz_word))

        if not txt.strip() or pdf_len < 3.0 or meas_w < 0.5:
            w_scale = 100
            total_scaled_w += meas_w
        elif is_oblique:
            w_scale = max(80, min(120, int(round(100.0 * sz / max(0.5, sz_word)))))
            total_scaled_w += meas_w * (w_scale / 100.0)
        else:
            raw_ratio = 100.0 * pdf_len / meas_w
            w_scale = max(60, min(150, int(round(raw_ratio))))
            total_scaled_w += meas_w * (w_scale / 100.0)

        bold_xml = "<w:b/><w:bCs/>" if fentry["bold"] else ""
        ital_xml = "<w:i/><w:iCs/>" if fentry["italic"] else ""
        w_xml = f'<w:w w:val="{w_scale}"/>' if w_scale != 100 else ""
        rpr = (
            f'<w:rPr>'
            f'<w:rFonts w:ascii="{escape(word_font)}" w:hAnsi="{escape(word_font)}" w:cs="{escape(word_font)}"/>'
            f'{bold_xml}{ital_xml}'
            f'<w:color w:val="{color_hex}"/>'
            f'<w:sz w:val="{sz_half}"/><w:szCs w:val="{sz_half}"/>'
            f'{w_xml}'
            f'</w:rPr>'
        )
        runs_xml.append(f'<w:r>{rpr}<w:t xml:space="preserve">{xml_text(txt)}</w:t></w:r>')

    p_xml = f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>{"".join(runs_xml)}</w:p>'

    ref_entry = font_reg.resolve(ref_span["font"], int(ref_span.get("flags", 0)), page_no=page_no)
    ref_word_font = ref_entry["word_font"]
    ref_sz = float(ref_span["size"])
    ref_sz_word = max(2, int(round(ref_sz * 2))) / 2.0

    font_h_em = float(ref_entry.get("fontHeightEm", 1.5))
    ox = float(first_span["origin"][0])
    oy = float(first_span["origin"][1])
    ascent_pt = (ref_entry.get("lineAscent", ref_entry["winAscent"]) / max(1, ref_entry["upm"])) * ref_sz_word
    dy_corr = float(FONT_DY_OFFSETS.get(ref_word_font, -0.58))

    if not is_rotated:
        top_pt = oy - ascent_pt + dy_corr
        box_w = max(8.0, total_scaled_w + 6.0)
        box_h = max(10.0, ref_sz_word * font_h_em)
        return _make_textbox_anchor(
            doc_id=doc_id,
            name=f"txt_{doc_id}",
            x_pt=ox,
            y_pt=top_pt,
            w_pt=box_w,
            h_pt=box_h,
            rel_height=rel_height,
            paragraphs_xml=p_xml,
            rot_60k=0,
            wrap_mode="none",
            anchor_v="t",
        )
    else:
        # Exact 2D clockwise rotation anchored so local baseline origin (0, ascent_pt - dy_corr) lands at (ox, oy)
        rot_deg = math.degrees(math.atan2(dy, dx)) % 360.0
        rot_60k = int(round(rot_deg * 60000.0)) % 21600000
        W = max(8.0, total_scaled_w + 6.0)
        H = max(10.0, ref_sz_word * font_h_em)
        lu = -W / 2.0
        lv = (ascent_pt - dy_corr) - H / 2.0
        rx = lu * dx - lv * dy
        ry = lu * dy + lv * dx
        cx_box = ox - rx
        cy_box = oy - ry
        return _make_textbox_anchor(
            doc_id=doc_id,
            name=f"rot_{doc_id}",
            x_pt=cx_box - W / 2.0,
            y_pt=cy_box - H / 2.0,
            w_pt=W,
            h_pt=H,
            rel_height=rel_height,
            paragraphs_xml=p_xml,
            rot_60k=rot_60k,
            wrap_mode="none",
            anchor_v="t",
        )


def _build_ocr_line_textbox(
    text: str,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    word_runs: list,
    font_reg: FontRegistry,
    doc_id: int,
    rel_height: int,
    bg_pil: Image.Image = None,
    page_size: tuple = None,
) -> str:
    has_arabic = bool(re.search(r"[\u0600-\u06FF]", text))
    box_pt = (x_pt, y_pt, x_pt + w_pt, y_pt + h_pt)
    if has_arabic:
        word_font = "Dubai"
        fentry = font_reg._get_entry_for_word_font("Dubai", False, False)
        sz_pt = max(7.0, min(54.0, h_pt * 0.56))
        meas_w = font_reg.measure_text_pt(fentry, sz_pt, text)
        w_scale = max(60, min(150, int(round(100.0 * w_pt / meas_w)))) if meas_w > 1.0 else 100
        sz_half = max(14, int(round(sz_pt * 2)))
        w_xml = f'<w:w w:val="{w_scale}"/>' if w_scale != 100 else ""
        runs_xml = []
        for idx, (w_txt, w_col) in enumerate(word_runs):
            w_col = _ensure_visible_text_color(w_col, box_pt, bg_pil, page_size)
            sep = " " if idx < len(word_runs) - 1 else ""
            rpr = (
                f'<w:rPr>'
                f'<w:rFonts w:ascii="{word_font}" w:hAnsi="{word_font}" w:cs="{word_font}"/>'
                f'<w:color w:val="{w_col}"/>'
                f'<w:sz w:val="{sz_half}"/><w:szCs w:val="{sz_half}"/>'
                f'{w_xml}'
                f'<w:rtl/><w:lang w:bidi="ar-SA"/>'
                f'</w:rPr>'
            )
            runs_xml.append(f'<w:r>{rpr}<w:t xml:space="preserve">{xml_text(w_txt + sep)}</w:t></w:r>')
        p_xml = (
            f'<w:p>'
            f'<w:pPr><w:bidi/><w:jc w:val="center"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            f'{"".join(runs_xml)}'
            f'</w:p>'
        )
        box_w = max(16.0, w_pt + 24.0)
        box_x = (x_pt + w_pt / 2.0) - box_w / 2.0
        box_h = max(12.0, h_pt * 1.25)
        box_y = (y_pt + h_pt / 2.0) - box_h / 2.0
        return _make_textbox_anchor(
            doc_id=doc_id,
            name=f"ocr_ar_{doc_id}",
            x_pt=box_x,
            y_pt=box_y,
            w_pt=box_w,
            h_pt=box_h,
            rel_height=rel_height,
            paragraphs_xml=p_xml,
            rot_60k=0,
            wrap_mode="square",
            anchor_v="ctr",
        )
    else:
        word_font = "Arial"
        fentry = font_reg._get_entry_for_word_font("Arial", False, False)
        sz_pt = max(7.0, min(54.0, h_pt * 0.72))
        meas_w = font_reg.measure_text_pt(fentry, sz_pt, text)
        w_scale = max(60, min(150, int(round(100.0 * w_pt / meas_w)))) if meas_w > 1.0 else 100
        sz_half = max(14, int(round(sz_pt * 2)))
        w_xml = f'<w:w w:val="{w_scale}"/>' if w_scale != 100 else ""
        runs_xml = []
        for idx, (w_txt, w_col) in enumerate(word_runs):
            w_col = _ensure_visible_text_color(w_col, box_pt, bg_pil, page_size)
            sep = " " if idx < len(word_runs) - 1 else ""
            rpr = (
                f'<w:rPr>'
                f'<w:rFonts w:ascii="{word_font}" w:hAnsi="{word_font}" w:cs="{word_font}"/>'
                f'<w:color w:val="{w_col}"/>'
                f'<w:sz w:val="{sz_half}"/><w:szCs w:val="{sz_half}"/>'
                f'{w_xml}'
                f'</w:rPr>'
            )
            runs_xml.append(f'<w:r>{rpr}<w:t xml:space="preserve">{xml_text(w_txt + sep)}</w:t></w:r>')
        p_xml = (
            f'<w:p>'
            f'<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            f'{"".join(runs_xml)}'
            f'</w:p>'
        )
        box_w = max(12.0, w_pt + 10.0)
        box_h = max(10.0, h_pt * 1.3)
        return _make_textbox_anchor(
            doc_id=doc_id,
            name=f"ocr_lat_{doc_id}",
            x_pt=x_pt,
            y_pt=y_pt,
            w_pt=box_w,
            h_pt=box_h,
            rel_height=rel_height,
            paragraphs_xml=p_xml,
            rot_60k=0,
            wrap_mode="none",
            anchor_v="t",
        )


def convert_pdf_to_docx(
    pdf_path: str,
    docx_path: str,
    dpi: int = 300,
    ocr_mode: str = "auto",
    ocr_lang: str = "auto",
    progress_callback=None,
    cancel_event=None,
) -> dict:
    """
    Convert a PDF into a high-fidelity editable DOCX completely offline.
    Returns summary dict: pages, pictures, textboxes, ocr_pages, fonts_used.
    """
    orig_doc = pymupdf.open(pdf_path)
    bg_doc = pymupdf.open(pdf_path)
    total_pages = len(orig_doc)
    font_reg = FontRegistry()
    font_table_entries = _extract_and_migrate_pdf_fonts(orig_doc, font_reg)

    # Collect Type3 font refnames per stream xref so outline/glow Type3 fonts remain visible in bg_doc
    type3_by_stream = {}
    for page in bg_doc:
        for f in page.get_fonts(full=True):
            # tuple: (xref, ext, ftype, basefont, name, encoding, referencer)
            if f[2] == "Type3":
                ref_xref = f[6] if len(f) > 6 and f[6] else 0
                if ref_xref:
                    type3_by_stream.setdefault(ref_xref, set()).add(f[4])
                for cx in page.get_contents():
                    type3_by_stream.setdefault(cx, set()).add(f[4])

    # Pre-strip non-Type3 text rendering on bg_doc; only strip image Do calls on pages needing OCR
    mod_text = set()
    for idx, page in enumerate(bg_doc):
        for xref in page.get_contents():
            if xref not in mod_text:
                s = bg_doc.xref_stream(xref)
                if s:
                    bg_doc.update_stream(xref, _hide_text_in_stream(s, type3_by_stream.get(xref)))
                mod_text.add(xref)
        for xobj in page.get_xobjects():
            xref = xobj[0]
            if xref not in mod_text:
                s = bg_doc.xref_stream(xref)
                if s:
                    bg_doc.update_stream(xref, _hide_text_in_stream(s, type3_by_stream.get(xref)))
                mod_text.add(xref)

        orig_p = orig_doc[idx]
        has_native = bool(orig_p.get_text("text").strip())
        if not has_native and ocr_mode != "off":
            imgs = page.get_images(full=True)
            if imgs:
                containers = [(page.xref, page.get_contents())]
                for xobj in page.get_xobjects():
                    containers.append((xobj[0], [xobj[0]]))
                for im in imgs:
                    img_xref = im[0]
                    img_name = im[7]
                    for owner_xref, stream_xrefs in containers:
                        kt, kv = bg_doc.xref_get_key(owner_xref, f"Resources/XObject/{img_name}")
                        if kt == "xref" and kv == f"{img_xref} 0 R":
                            for sx in stream_xrefs:
                                s = bg_doc.xref_stream(sx)
                                if s:
                                    new_s, cnt = _remove_image_do(s, img_name)
                                    if cnt > 0:
                                        bg_doc.update_stream(sx, new_s)

    id_gen = _IdGen()
    id_gen.next_rel_id()  # rId1 styles
    id_gen.next_rel_id()  # rId2 settings

    media_blobs = []  # (zip_media_path, png_bytes)
    doc_rels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
    ]

    page_entries = []  # (w_pt, h_pt, anchors_xml)
    total_pics = 0
    total_shapes = 0
    total_textboxes = 0
    ocr_pages = []
    fonts_used = set()

    for idx in range(total_pages):
        if cancel_event is not None and cancel_event.is_set():
            raise RuntimeError("Conversion cancelled by user.")

        pno = idx + 1
        if progress_callback:
            progress_callback(pno, total_pages, f"Processing page {pno}/{total_pages}...")

        orig_page = orig_doc[idx]
        bg_page = bg_doc[idx]
        pw = float(orig_page.rect.width)
        ph = float(orig_page.rect.height)

        anchors = []

        # 1. Background image (preserves full PDF layering, opacity, clip paths, and Type3 outlines)
        bg_pix = bg_page.get_pixmap(dpi=dpi, alpha=False)
        bg_pil = Image.frombytes("RGB", [bg_pix.width, bg_pix.height], bg_pix.samples)

        # 2. Extract native lines with seqno, filtering out Type3, occluded text, and stacked duplicates
        text_dict = orig_page.get_text("dict")
        trace_items = []
        try:
            for ti in orig_page.get_texttrace():
                t_chars = "".join(chr(c[0]) for c in ti.get("chars", []))
                if t_chars.strip():
                    trace_items.append((tuple(ti["bbox"]), int(ti.get("seqno", -1)), t_chars))
        except Exception:
            trace_items = []

        opaque_rects = []
        for dr in orig_page.get_drawings():
            if dr.get("type") in ("f", "fs") and dr.get("fill") is not None and (dr.get("fill_opacity") or 0.0) >= 0.95:
                r = dr["rect"]
                if not (r.width >= pw * 0.95 and r.height >= ph * 0.95):
                    opaque_rects.append((int(dr.get("seqno", -1)), (r.x0, r.y0, r.x1, r.y1), dr.get("fill")))

        type3_bboxes = []
        type3_entries = []
        for b in text_dict["blocks"]:
            if b["type"] != 0:
                continue
            for ln in b["lines"]:
                t3_spans = [s for s in ln["spans"] if clean_pdf_font_is_type3(s["font"])]
                if t3_spans:
                    lb_t3 = tuple(ln["bbox"])
                    type3_bboxes.append(lb_t3)
                    t3_txt = "".join(s["text"] for s in t3_spans)
                    t3_nosp = "".join(t3_txt.split())
                    t3_ov = [
                        (tb, sq, "".join(tc.split()))
                        for tb, sq, tc in trace_items
                        if _bbox_iou(lb_t3, tb) > 0.3
                    ]
                    t3_exact = [sq for _, sq, tc in t3_ov if tc == t3_nosp]
                    if not t3_exact:
                        t3_exact = [sq for _, sq, tc in t3_ov if tc and (tc in t3_nosp or t3_nosp in tc)]
                    t3_seq = max(t3_exact) if t3_exact else (max(sq for _, sq, _ in t3_ov) if t3_ov else 0)
                    type3_entries.append((lb_t3, t3_seq))

        raw_native_lines = []
        for order_idx, b in enumerate(text_dict["blocks"]):
            if b["type"] != 0:
                continue
            for ln in b["lines"]:
                # Filter out Type3 spans (outline/glow layers kept in bg_pil)
                non_t3_spans = [s for s in ln["spans"] if not clean_pdf_font_is_type3(s["font"])]
                txt = "".join(s["text"] for s in non_t3_spans)
                if not txt.strip():
                    continue
                lb = tuple(ln["bbox"])
                ln_copy = dict(ln)
                ln_copy["spans"] = non_t3_spans
                ln_copy["_has_type3_halo"] = any(_bbox_iou(lb, t3b) >= 0.4 for t3b in type3_bboxes)
                # Match seqno from overlapping trace items, preferring matching glyph text
                t_nosp = "".join(txt.split())
                overlapping_traces = [
                    (tb, sq, "".join(tc.split()))
                    for tb, sq, tc in trace_items
                    if _bbox_iou(lb, tb) > 0.3
                ]
                exact_txt_seqs = [sq for _, sq, tc in overlapping_traces if tc == t_nosp]
                if not exact_txt_seqs:
                    exact_txt_seqs = [
                        sq for _, sq, tc in overlapping_traces
                        if tc and (tc in t_nosp or t_nosp in tc)
                    ]
                if exact_txt_seqs:
                    line_seq = max(exact_txt_seqs)
                elif overlapping_traces:
                    line_seq = max(sq for _, sq, _ in overlapping_traces)
                else:
                    line_seq = -1
                if _line_is_occluded(lb, line_seq, opaque_rects, bg_pil=bg_pil, page_size=(pw, ph)):
                    continue
                raw_native_lines.append((line_seq, order_idx, txt.strip(), lb, ln_copy))

        # Deduplicate stacked identical text (e.g. black shadow behind colored title at same bbox)
        kept_indices = []
        for i, (seq_i, ord_i, txt_i, lb_i, _) in enumerate(raw_native_lines):
            replaced = False
            for k_idx, j in enumerate(kept_indices):
                seq_j, ord_j, txt_j, lb_j, _ = raw_native_lines[j]
                if txt_i == txt_j and _bbox_iou(lb_i, lb_j) >= 0.70:
                    # Keep the higher seqno (drawn later / on top)
                    if (seq_i, ord_i) >= (seq_j, ord_j):
                        kept_indices[k_idx] = i
                    replaced = True
                    break
            if not replaced:
                kept_indices.append(i)
        native_lines = [raw_native_lines[i][4] for i in kept_indices]

        # 3. Extract placed rasters only for image-only/OCR pages (native pages keep true PDF layering in bg_pil)
        placed_rasters = []
        is_image_only_page = (len(native_lines) == 0)
        need_ocr = (is_image_only_page and ocr_mode != "off") or (ocr_mode == "force" and is_image_only_page)
        if need_ocr:
            imgs_full = {im[0]: im for im in orig_page.get_images(full=True)}
            for r_info in orig_page.get_image_info(xrefs=True):
                if r_info["xref"] == 0:
                    continue
                r_pil = _extract_placed_raster(orig_doc, orig_page, r_info, imgs_full)
                placed_rasters.append((r_info["bbox"], r_pil))

        ocr_boxes_data = []

        if need_ocr:
            if progress_callback:
                progress_callback(pno, total_pages, f"Running offline OCR on page {pno}/{total_pages}...")

            # If a single raster covers >50% of page and no native lines, OCR that raster directly at native res (or upscaled 2x if <1500px wide for higher accuracy)
            page_area = pw * ph
            cover_idx = None
            for r_i, (rbbox, r_pil) in enumerate(placed_rasters):
                r_area = max(0.0, (rbbox[2] - rbbox[0]) * (rbbox[3] - rbbox[1]))
                if r_area > 0.5 * page_area:
                    cover_idx = r_i
                    break

            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
                tmp_ocr_png = tf.name

            try:
                if cover_idx is not None:
                    c_bbox, c_pil = placed_rasters[cover_idx]
                    # Upscale 2x for OCR recognition if width < 1600, keeping exact scale factor
                    ocr_scale = 2.0 if c_pil.width < 1600 else 1.0
                    if ocr_scale != 1.0:
                        c_pil.convert("RGB").resize(
                            (int(c_pil.width * ocr_scale), int(c_pil.height * ocr_scale)),
                            Image.Resampling.LANCZOS,
                        ).save(tmp_ocr_png)
                    else:
                        c_pil.convert("RGB").save(tmp_ocr_png)

                    ocr_lines = _run_winrt_ocr(tmp_ocr_png, ocr_lang)
                    if ocr_lines:
                        ocr_pages.append(pno)
                        # Map OCR coords back to c_pil native pixel coords for clean erasure
                        native_ocr_lines = []
                        for ln in ocr_lines:
                            words_scaled = [
                                {
                                    "text": w["text"],
                                    "x": w["x"] / ocr_scale,
                                    "y": w["y"] / ocr_scale,
                                    "w": w["w"] / ocr_scale,
                                    "h": w["h"] / ocr_scale,
                                }
                                for w in (ln.get("words") or [])
                            ]
                            native_ocr_lines.append({
                                "text": ln["text"],
                                "x": ln["x"] / ocr_scale,
                                "y": ln["y"] / ocr_scale,
                                "w": ln["w"] / ocr_scale,
                                "h": ln["h"] / ocr_scale,
                                "words": words_scaled,
                            })
                        cleaned_pil, line_word_colors = _erase_ocr_text_and_sample_colors(c_pil, native_ocr_lines)
                        placed_rasters[cover_idx] = (c_bbox, cleaned_pil)

                        # Keep bg_pil clean underneath placed raster too
                        bx0, by0, bx1, by1 = c_bbox
                        px0 = max(0, int(round(bx0 * bg_pil.width / pw)))
                        py0 = max(0, int(round(by0 * bg_pil.height / ph)))
                        px1 = min(bg_pil.width, int(round(bx1 * bg_pil.width / pw)))
                        py1 = min(bg_pil.height, int(round(by1 * bg_pil.height / ph)))
                        if px1 > px0 and py1 > py0:
                            bg_patch = cleaned_pil.convert("RGB").resize((px1 - px0, py1 - py0), Image.Resampling.LANCZOS)
                            bg_pil.paste(bg_patch, (px0, py0))

                        sx_pt = (bx1 - bx0) / float(c_pil.width)
                        sy_pt = (by1 - by0) / float(c_pil.height)
                        for nln, w_cols in zip(native_ocr_lines, line_word_colors):
                            words = nln["words"]
                            if words and len(words) == len(w_cols):
                                word_runs = [(w["text"], col) for w, col in zip(words, w_cols)]
                            else:
                                word_runs = [(nln["text"], w_cols[0] if w_cols else "000000")]
                            ocr_boxes_data.append((
                                nln["text"],
                                bx0 + nln["x"] * sx_pt,
                                by0 + nln["y"] * sy_pt,
                                nln["w"] * sx_pt,
                                nln["h"] * sy_pt,
                                word_runs,
                            ))
                else:
                    # OCR full rendered page (including any inline graphics)
                    full_pix = orig_page.get_pixmap(dpi=200, alpha=False)
                    full_pil = Image.frombytes("RGB", [full_pix.width, full_pix.height], full_pix.samples)
                    full_pil.save(tmp_ocr_png)
                    ocr_lines = _run_winrt_ocr(tmp_ocr_png, ocr_lang)
                    if ocr_lines:
                        ocr_pages.append(pno)
                        sx_bg = bg_pil.width / float(full_pil.width)
                        sy_bg = bg_pil.height / float(full_pil.height)
                        bg_scaled_lines = []
                        for ln in ocr_lines:
                            words_scaled = [
                                {
                                    "text": w["text"],
                                    "x": w["x"] * sx_bg,
                                    "y": w["y"] * sy_bg,
                                    "w": w["w"] * sx_bg,
                                    "h": w["h"] * sy_bg,
                                }
                                for w in (ln.get("words") or [])
                            ]
                            bg_scaled_lines.append({
                                "text": ln["text"],
                                "x": ln["x"] * sx_bg,
                                "y": ln["y"] * sy_bg,
                                "w": ln["w"] * sx_bg,
                                "h": ln["h"] * sy_bg,
                                "words": words_scaled,
                            })
                        bg_pil, line_word_colors = _erase_ocr_text_and_sample_colors(bg_pil, bg_scaled_lines)
                        sx_pt = pw / float(full_pil.width)
                        sy_pt = ph / float(full_pil.height)
                        for ln, w_cols in zip(ocr_lines, line_word_colors):
                            words = ln.get("words") or []
                            if words and len(words) == len(w_cols):
                                word_runs = [(w["text"], col) for w, col in zip(words, w_cols)]
                            else:
                                word_runs = [(ln["text"], w_cols[0] if w_cols else "000000")]
                            ocr_boxes_data.append((
                                ln["text"],
                                ln["x"] * sx_pt,
                                ln["y"] * sy_pt,
                                ln["w"] * sx_pt,
                                ln["h"] * sy_pt,
                                word_runs,
                            ))
            finally:
                if os.path.exists(tmp_ocr_png):
                    try:
                        os.remove(tmp_ocr_png)
                    except OSError:
                        pass

        if not need_ocr:
            dec_anchors, dec_pics, dec_shapes = decompose_page_visuals(
                orig_doc=orig_doc,
                orig_page=orig_page,
                bg_page=bg_page,
                page_idx=idx,
                dpi=dpi,
                id_gen=id_gen,
                media_blobs=media_blobs,
                doc_rels=doc_rels,
                extract_raster_fn=_extract_placed_raster,
                make_pic_anchor_fn=_make_pic_anchor,
                remove_image_do_fn=_remove_image_do,
                type3_entries=type3_entries,
            )
            anchors.extend(dec_anchors)
            total_pics += dec_pics
            total_shapes += dec_shapes
        elif placed_rasters:
            dec_anchors, dec_pics, dec_shapes = decompose_page_visuals(
                orig_doc=orig_doc,
                orig_page=orig_page,
                bg_page=bg_page,
                page_idx=idx,
                dpi=dpi,
                id_gen=id_gen,
                media_blobs=media_blobs,
                doc_rels=doc_rels,
                extract_raster_fn=_extract_placed_raster,
                make_pic_anchor_fn=_make_pic_anchor,
                remove_image_do_fn=_remove_image_do,
                type3_entries=type3_entries,
                skip_rasters=True,
            )
            anchors.extend(dec_anchors)
            total_pics += dec_pics
            total_shapes += dec_shapes

            # Save raster anchors (strictly behindDoc=1 so images can never cover editable text)
            for r_idx, (rbbox, r_pil) in enumerate(placed_rasters):
                r_buf = io.BytesIO()
                r_pil.save(r_buf, format="PNG", optimize=True)
                r_fname = f"raster_p{pno:03d}_{r_idx}.png"
                r_rid = id_gen.next_rel_id()
                media_blobs.append((f"word/media/{r_fname}", r_buf.getvalue()))
                doc_rels.append(
                    f'<Relationship Id="{r_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{r_fname}"/>'
                )
                bx0, by0, bx1, by1 = rbbox
                anchors.append(
                    _make_pic_anchor(
                        doc_id=id_gen.next_doc_id(),
                        name=f"img_p{pno:03d}_{r_idx}",
                        rel_id=r_rid,
                        x_pt=bx0,
                        y_pt=by0,
                        w_pt=bx1 - bx0,
                        h_pt=by1 - by0,
                        rel_height=251659264 + r_idx * 1024,
                        behind_doc=1,
                    )
                )
                total_pics += 1
        else:
            # Save background image anchor when OCR page has no standalone xref rasters
            bg_buf = io.BytesIO()
            bg_pil.save(bg_buf, format="PNG", optimize=True)
            bg_fname = f"bg_p{pno:03d}.png"
            bg_rid = id_gen.next_rel_id()
            media_blobs.append((f"word/media/{bg_fname}", bg_buf.getvalue()))
            doc_rels.append(
                f'<Relationship Id="{bg_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{bg_fname}"/>'
            )
            anchors.append(
                _make_pic_anchor(
                    doc_id=id_gen.next_doc_id(),
                    name=f"bg_p{pno:03d}",
                    rel_id=bg_rid,
                    x_pt=0.0,
                    y_pt=0.0,
                    w_pt=pw,
                    h_pt=ph,
                    rel_height=251658240,
                    behind_doc=1,
                )
            )
            total_pics += 1

        # Save text boxes (strictly behindDoc=0 and high relativeHeight=503316480+ so text always stays in front)
        tb_idx = 0
        for ln in native_lines:
            for s in ln.get("spans", []):
                if s["text"].strip():
                    fonts_used.add(font_reg.resolve(s["font"], int(s.get("flags", 0)), page_no=pno)["word_font"])
            tb_xml = _build_native_line_textbox(
                ln, font_reg, id_gen.next_doc_id(), 503316480 + tb_idx * 1024, bg_pil=bg_pil, page_size=(pw, ph), page_no=pno
            )
            if tb_xml:
                anchors.append(tb_xml)
                tb_idx += 1
                total_textboxes += 1

        for txt, ox, oy, ow, oh, word_runs in ocr_boxes_data:
            if re.search(r"[\u0600-\u06FF]", txt):
                fonts_used.add("Dubai")
            else:
                fonts_used.add("Arial")
            tb_xml = _build_ocr_line_textbox(
                txt, ox, oy, ow, oh, word_runs, font_reg, id_gen.next_doc_id(), 503316480 + tb_idx * 1024, bg_pil=bg_pil, page_size=(pw, ph)
            )
            anchors.append(tb_xml)
            tb_idx += 1
            total_textboxes += 1

        page_entries.append((pw, ph, "".join(anchors)))

    # Assemble body paragraphs with mixed page size support
    body_parts = []
    for idx, (pw, ph, anchors_xml) in enumerate(page_entries):
        pno = idx + 1
        pb_xml = "<w:pageBreakBefore/>" if pno > 1 else ""
        # Check if next page has a different page size -> emit section break inside pPr
        next_diff = (idx + 1 < len(page_entries)) and (
            abs(page_entries[idx + 1][0] - pw) > 0.5 or abs(page_entries[idx + 1][1] - ph) > 0.5
        )
        sect_in_p = ""
        if next_diff:
            w_tw = int(round(pw * PT_TO_TWIPS))
            h_tw = int(round(ph * PT_TO_TWIPS))
            orient = ' w:orient="landscape"' if pw > ph else ""
            sect_in_p = (
                f'<w:sectPr>'
                f'<w:pgSz w:w="{w_tw}" w:h="{h_tw}"{orient}/>'
                f'<w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/>'
                f'</w:sectPr>'
            )
            # Clear pageBreakBefore on next page since sectPr already breaks page
        if idx > 0 and (
            abs(page_entries[idx - 1][0] - pw) > 0.5 or abs(page_entries[idx - 1][1] - ph) > 0.5
        ):
            pb_xml = ""

        p_xml = (
            f'<w:p>'
            f'<w:pPr>{pb_xml}<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'
            f'<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>{sect_in_p}</w:pPr>'
            f'{anchors_xml}'
            f'</w:p>'
        )
        body_parts.append(p_xml)

    last_pw, last_ph, _ = page_entries[-1]
    last_w_tw = int(round(last_pw * PT_TO_TWIPS))
    last_h_tw = int(round(last_ph * PT_TO_TWIPS))
    last_orient = ' w:orient="landscape"' if last_pw > last_ph else ""

    meta_title = escape((orig_doc.metadata or {}).get("title") or os.path.splitext(os.path.basename(pdf_path))[0])
    meta_author = escape((orig_doc.metadata or {}).get("author") or "")

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document '
        'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
        'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
        'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" '
        'mc:Ignorable="w14 wp14">'
        '<w:body>'
        f'{"".join(body_parts)}'
        f'<w:sectPr>'
        f'<w:pgSz w:w="{last_w_tw}" w:h="{last_h_tw}"{last_orient}/>'
        f'<w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/>'
        f'</w:sectPr>'
        '</w:body>'
        '</w:document>'
    )

    font_parts = []
    ft_rels_parts = []
    ft_xml_entries = []
    if font_table_entries:
        ft_rid = id_gen.next_rel_id()
        doc_rels.append(
            f'<Relationship Id="{ft_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>'
        )
        f_idx = 0
        for fam, slots in sorted(font_table_entries.items()):
            slot_xml = []
            for embed_tag, (odttf_bytes, guid) in slots.items():
                f_idx += 1
                f_rel_id = f"rId{f_idx}"
                f_name = f"font{f_idx}.odttf"
                font_parts.append((f"word/fonts/{f_name}", odttf_bytes))
                ft_rels_parts.append(
                    f'<Relationship Id="{f_rel_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/{f_name}"/>'
                )
                slot_xml.append(f'<w:{embed_tag} r:id="{f_rel_id}" w:fontKey="{guid}"/>')
            ft_xml_entries.append(f'<w:font w:name="{escape(fam)}">{"".join(slot_xml)}</w:font>')

    odttf_ct = '<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/>' if font_parts else ""
    ft_ct = '<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>' if font_parts else ""

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        f'{odttf_ct}'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        f'{ft_ct}'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        '</Types>'
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        '</Relationships>'
    )

    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        f'<dc:title>{meta_title}</dc:title>'
        f'<dc:creator>{meta_author}</dc:creator>'
        '</cp:coreProperties>'
    )

    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        '<Application>Microsoft Office Word</Application>'
        f'<Pages>{total_pages}</Pages>'
        '</Properties>'
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults>'
        '<w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/>'
        '</w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr>'
        '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        '</w:pPr></w:pPrDefault>'
        '</w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/>'
        '</w:style>'
        '</w:styles>'
    )

    embed_setting_xml = "<w:embedTrueTypeFonts/>" if font_parts else ""
    settings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'{embed_setting_xml}'
        '<w:compat>'
        '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word/2013/wordml" w:val="15"/>'
        '</w:compat>'
        '</w:settings>'
    )

    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'{"".join(doc_rels)}'
        '</Relationships>'
    )

    os.makedirs(os.path.dirname(os.path.abspath(docx_path)), exist_ok=True)
    with zipfile.ZipFile(docx_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))
        zf.writestr("docProps/app.xml", app_xml.encode("utf-8"))
        zf.writestr("word/document.xml", document_xml.encode("utf-8"))
        zf.writestr("word/styles.xml", styles_xml.encode("utf-8"))
        zf.writestr("word/settings.xml", settings_xml.encode("utf-8"))
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml.encode("utf-8"))
        if font_parts:
            font_table_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                f'{"".join(ft_xml_entries)}'
                '</w:fonts>'
            )
            ft_rels_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'{"".join(ft_rels_parts)}'
                '</Relationships>'
            )
            zf.writestr("word/fontTable.xml", font_table_xml.encode("utf-8"))
            zf.writestr("word/_rels/fontTable.xml.rels", ft_rels_xml.encode("utf-8"))
            for zpath, blob in font_parts:
                zf.writestr(zpath, blob)
        for zpath, blob in media_blobs:
            zf.writestr(zpath, blob)

    orig_doc.close()
    bg_doc.close()

    return {
        "pages": total_pages,
        "pictures": total_pics,
        "shapes": total_shapes,
        "textboxes": total_textboxes,
        "ocr_pages": ocr_pages,
        "fonts_used": sorted(fonts_used),
        "fonts_migrated": sorted(font_table_entries.keys()),
        "size_bytes": os.path.getsize(docx_path),
    }

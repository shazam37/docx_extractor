"""
Image detection and removal for DOCX sanitization.

Handles:
  - PitchBook logo detection (alt-text, perceptual hash, brand colours, location)
  - People/headshot detection (OpenCV face detection + contact-info context check)
  - Blanking out matched images while preserving document layout
"""
import io
import re
import logging
from typing import Optional

import numpy as np
from PIL import Image
import cv2
import imagehash
from docx.oxml.ns import qn

logger = logging.getLogger(__name__)

# ── Cascade classifiers (loaded once, reused across calls) ───────────────────

_frontal_cascade: Optional['cv2.CascadeClassifier'] = None
_profile_cascade: Optional['cv2.CascadeClassifier'] = None
_upper_body_cascade: Optional['cv2.CascadeClassifier'] = None


def _get_frontal() -> 'cv2.CascadeClassifier':
    global _frontal_cascade
    if _frontal_cascade is None:
        _frontal_cascade = cv2.CascadeClassifier(
            cv2.data.haarcascades + 'haarcascade_frontalface_default.xml'
        )
    return _frontal_cascade


def _get_profile() -> Optional['cv2.CascadeClassifier']:
    global _profile_cascade
    if _profile_cascade is None:
        cas = cv2.CascadeClassifier(
            cv2.data.haarcascades + 'haarcascade_profileface.xml'
        )
        _profile_cascade = cas if not cas.empty() else None
    return _profile_cascade


def _get_upper_body() -> Optional['cv2.CascadeClassifier']:
    global _upper_body_cascade
    if _upper_body_cascade is None:
        cas = cv2.CascadeClassifier(
            cv2.data.haarcascades + 'haarcascade_upperbody.xml'
        )
        _upper_body_cascade = cas if not cas.empty() else None
    return _upper_body_cascade


# ── Contact-info heuristics ──────────────────────────────────────────────────

_CONTACT_PATTERNS = [
    re.compile(r'\b[\w.+%-]+@[\w.-]+\.[A-Za-z]{2,}\b'),                       # email
    re.compile(r'(\+?\d[\d\s\-.()/]{6,14}\d)'),                                # phone
    re.compile(                                                                  # job titles
        r'\b(VP|Vice\s+President|Director|Manager|Analyst|Associate|Partner|'
        r'CEO|CFO|CTO|CIO|President|Senior|Junior|Head\s+of|Lead|Officer|'
        r'Founder|Principal|Managing\s+Director|MD)\b',
        re.IGNORECASE,
    ),
]

# ── PitchBook brand colours (navy, steel-blue, teal) ─────────────────────────
# Calibrated against measured pixel values from real PitchBook documents.
#
# Navy range: g_min=55 is the key discriminant — PitchBook's standard navy has
#   G≈66, while other dark-navy brand colours (Ascend Elements G≈37, BlueHalo
#   G≈46, Hadean purple G≈32) all fall below 55 and are thus excluded.
# Steel-blue b_minus_r_max=55: PitchBook's muted steel-blue has B−R≈44; more
#   saturated blues used by other brands (Ares B−R≈84) are excluded.
_PB_BLUE_RANGES = [
    # Standard navy  ~RGB(0, 66, 116) — wordmark / bird icon
    # g_min=63: Embody (G=61) excluded; PitchBook (G=66+) included
    # b_max=140: Kraken Sense (B=160) excluded; PitchBook (B=116) included
    # b_gt_g=True: teal-green bullets (B<G) excluded; navy (B>G) included
    dict(r=(0, 45),    g=(63, 115),  b=(85, 140), b_gt_g=True),
    # Light steel blue ~RGB(144, 165, 188) — lighter/faded header variant
    # b_minus_r range [25,55]: Gravity has B-R=23 (excluded); PitchBook has B-R=44 (included)
    dict(r=(115, 215), g=(145, 215), b=(170, 230), b_minus_r_min=25, b_minus_r_max=55),
]
# Dark icon navy ~RGB(5, 28, 56) — PitchBook product/UI icon colour.
# Only applied to tiny images (max_dim < 100 px) to avoid false-positives on
# dark-navy company text-logos which have the same hue but are much larger.
_PB_DARK_ICON_RANGE = dict(r=(0, 20), g=(18, 50), b=(38, 75), b_gt_g=True)
# PitchBook teal ~RGB(64, 194, 200) — decorative cover art
# r_min=50 excludes company teals with R≈5-20 (e.g. DeepSig, X-energy).
# Only applied to images with max dimension ≥ 1000 px (see is_pitchbook_logo).
_PB_TEAL_RANGE = dict(r=(50, 100), g=(165, 235), b=(165, 230))


# ── Public helpers ────────────────────────────────────────────────────────────

def load_reference_logos(logo_paths: list) -> set:
    """Compute perceptual hashes for user-supplied reference logo images."""
    hashes: set = set()
    for path in logo_paths:
        try:
            img = Image.open(path).convert('RGB')
            hashes.add(imagehash.phash(img))
            hashes.add(imagehash.dhash(img))
            hashes.add(imagehash.average_hash(img))
            logger.debug("Loaded logo hash from %s", path)
        except Exception as exc:
            logger.warning("Could not load reference logo %s: %s", path, exc)
    return hashes


def is_pitchbook_logo(
    image_bytes: bytes,
    ref_hashes: set,
    alt_text: str = '',
    is_in_header_footer: bool = False,
    is_behind_doc: bool = False,
) -> bool:
    """
    Return True if the image should be treated as a PitchBook logo.

    Checks (in order of confidence):
    1. Alt-text / description contains "pitchbook" or "morningstar"
    2. Perceptual hash matches a user-supplied reference image
    3. Image is in a header/footer AND has PitchBook brand colours
    4. Image is in a behindDoc=1 page-watermark anchor (brand composite rules)
    5. Regular body-image colour/size heuristics
    """
    lower_alt = alt_text.lower()
    if 'pitchbook' in lower_alt or 'morningstar' in lower_alt:
        return True

    if ref_hashes:
        try:
            img = Image.open(io.BytesIO(image_bytes)).convert('RGB')
            for hash_fn in (imagehash.phash, imagehash.dhash, imagehash.average_hash):
                img_h = hash_fn(img)
                for ref_h in ref_hashes:
                    if img_h - ref_h < 12:          # similarity threshold
                        return True
        except Exception:
            pass

    # Colour heuristic for header/footer images (relaxed — location already
    # limits false positives).
    if is_in_header_footer:
        if _has_pitchbook_colours(image_bytes, threshold=0.12):
            return True
        return False

    # ── behindDoc=1 page-watermark images ─────────────────────────────────────
    # These are anchored behind document content, appearing on every page.
    # PitchBook uses them for brand composites (wordmark + tagline + decoration).
    # Company logos can also appear here (in textboxes), so we only apply narrow
    # rules that cannot match typical company logo dimensions or colours.
    if is_behind_doc:
        try:
            img = Image.open(io.BytesIO(image_bytes))
            w, h = img.size
        except Exception:
            return False

        max_dim = max(w, h)
        min_dim = min(w, h)

        # Standard blue colour check (no teal — avoids company teal logos in
        # behindDoc textboxes, e.g. X-energy 330×116 teal logo).
        if _has_pitchbook_colours(image_bytes, threshold=0.12, check_teal=False):
            return True

        # Tiny teal: company teal logos are never < 30 px; PitchBook uses small
        # teal dots/icons in brand composites.
        if max_dim < 30 and _has_pitchbook_colours(image_bytes, threshold=0.12, check_teal=True):
            return True

        # Text-strip tagline: very thin wide image = "A Morningstar Company" or
        # similar brand sub-text.  Company logos in behindDoc are always ≥ 49 px
        # in their short dimension, so min_dim < 25 is uniquely safe here.
        # The blue-tinted check (B > R for > 30 % of opaque pixels) distinguishes
        # PitchBook charcoal text (9,23,32) from pure-black separator bars (0,0,0).
        if min_dim < 25 and max_dim > 100:
            try:
                img_rgba = img.convert('RGBA')
                data_ts = np.array(img_rgba, dtype=np.uint16)
                opaque_ts = data_ts[:, :, 3] > 30
                if opaque_ts.any():
                    blue_tinted = (data_ts[:, :, 2][opaque_ts] > data_ts[:, :, 0][opaque_ts]).sum()
                    if blue_tinted / opaque_ts.sum() > 0.30:
                        return True
            except Exception:
                pass

        # Large pure-black decoration on transparent background (e.g. the
        # PitchBook curved-wave swoosh, 1654×605).  Company logos in behindDoc
        # are ≤ 330 px wide and never purely black, so both guards are safe.
        if _is_pitchbook_dark_wave(image_bytes, max_dim):
            return True

        # White-on-transparent variant: PB marks also appear in white for use on
        # dark backgrounds (same shape as the navy mark, different fill colour).
        # These are tiny (< 100 px) with predominantly white opaque pixels.
        # Company logos in behindDoc are always ≥ 330 px wide, so max_dim < 100
        # is uniquely safe and cannot match any real company logo.
        if max_dim < 100:
            try:
                img_rgba = img.convert('RGBA')
                data_w = np.array(img_rgba, dtype=np.uint16)
                a_w = data_w[:, :, 3]
                r_w, g_w, b_w = data_w[:, :, 0], data_w[:, :, 1], data_w[:, :, 2]
                opaque_w = a_w > 30
                opaque_cnt = int(opaque_w.sum())
                if opaque_cnt > 0 and opaque_cnt / r_w.size > 0.10:
                    white_px = (
                        (r_w[opaque_w] > 200)
                        & (g_w[opaque_w] > 200)
                        & (b_w[opaque_w] > 200)
                    ).sum()
                    if white_px / opaque_cnt > 0.80:
                        return True
            except Exception:
                pass

        return False

    # ── Regular body-image checks ──────────────────────────────────────────────
    try:
        img = Image.open(io.BytesIO(image_bytes))
        w, h = img.size
    except Exception:
        return False

    max_dim = max(w, h)
    if max_dim >= 2500:
        return False  # large data-chart images — skip entirely

    # Teal: checked for large decoratives (≥ 1000 px) and for tiny icons
    # (< 30 px) where no company logo would be that small.
    # Mid-range teal logos like X-energy (330×116) are excluded by this gate.
    check_teal = (max_dim >= 1000) or (max_dim < 30)
    if _has_pitchbook_colours(image_bytes, threshold=0.20, check_teal=check_teal):
        return True

    # Dark icon navy — only checked for tiny images (< 100 px max dimension).
    # Company logos using dark navy as brand colour are always larger than this.
    if max_dim < 100 and _has_colour_range(image_bytes, _PB_DARK_ICON_RANGE, threshold=0.20):
        return True

    # Cover-page detector: portrait JPEG with heavy dark-navy coverage.
    if _is_pitchbook_cover_jpeg(image_bytes, w, h):
        return True

    return False


def has_face(image_bytes: bytes) -> bool:
    """
    Multi-pass human presence detector.

    Pass 1 – strict frontal (scaleFactor=1.1, minNeighbors=8, minSize=40×40).
             Catches clear 154×154 and larger headshots; strict settings prevent
             false positives on large chart images.

    Pass 2 – profile face (both orientations, minNeighbors=5, minSize=35×35).
             Catches headshots where the subject is turned to one side.

    Pass 3 – lenient frontal (scaleFactor=1.05, minNeighbors=3, minSize=20×20),
             only on images whose longest dimension is ≤ 400 px.
             Catches small analyst bio photos (~200×77) without firing on the
             large chart images (which are 1000–3500 px wide).

    Pass 4 – upper-body silhouette (JPEG only, minNeighbors=6, minSize=50×100).
             PNG charts with rectangular bar regions trigger the upper-body
             cascade; restricting to JPEG avoids those false positives.

    Every pass requires the largest detected region to occupy ≥ 3 % of the
    image area.  Face-like patterns in large infographic images typically land
    at < 2 % area and are thus filtered out.
    """
    try:
        arr = np.frombuffer(image_bytes, dtype=np.uint8)
        bgr = cv2.imdecode(arr, cv2.IMREAD_COLOR)
        if bgr is None:
            return False
        h, w = bgr.shape[:2]
        if w < 30 or h < 30:
            return False

        img_area = w * h
        gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)

        def _max_area_pct(detections) -> float:
            if len(detections) == 0:
                return 0.0
            return max(rw * rh for (_, _, rw, rh) in detections) / img_area

        # Pass 1: strict frontal
        frontal = _get_frontal()
        det = frontal.detectMultiScale(
            gray, scaleFactor=1.1, minNeighbors=8, minSize=(40, 40)
        )
        if _max_area_pct(det) >= 0.03:
            return True

        # Pass 2: profile (both orientations)
        profile = _get_profile()
        if profile is not None:
            for g in (gray, cv2.flip(gray, 1)):
                det = profile.detectMultiScale(
                    g, scaleFactor=1.1, minNeighbors=5, minSize=(35, 35)
                )
                if _max_area_pct(det) >= 0.03:
                    return True

        # Pass 3: lenient frontal — small images only
        if max(w, h) <= 400:
            det = frontal.detectMultiScale(
                gray, scaleFactor=1.05, minNeighbors=3, minSize=(20, 20)
            )
            if _max_area_pct(det) >= 0.03:
                return True

        # Pass 4: upper-body silhouette (JPEG only)
        if image_bytes[:2] == b'\xff\xd8':
            ub = _get_upper_body()
            if ub is not None:
                det = ub.detectMultiScale(
                    gray, scaleFactor=1.1, minNeighbors=6, minSize=(50, 100)
                )
                if _max_area_pct(det) >= 0.04:
                    return True

        return False

    except Exception as exc:
        logger.debug("Face detection failed: %s", exc)
        return False


def has_contact_info(text_chunks: list) -> bool:
    """Return True if any text chunk matches a contact-info pattern."""
    combined = ' '.join(text_chunks)
    return any(p.search(combined) for p in _CONTACT_PATTERNS)


def blank_out_image_part(img_part, drawing_elem=None) -> bool:
    """
    Replace the image content with an invisible image of the same pixel
    dimensions, preserving document layout (no content shift).

    RGBA images (PNGs with transparency channel) are replaced with a fully-
    transparent image so they remain invisible on any background colour.
    RGB/JPEG images are replaced with solid white.

    Falls back to using drawing-element dimensions when PIL cannot decode
    the original format (e.g. EMF/WMF).
    """
    try:
        img = Image.open(io.BytesIO(img_part.blob))
        width, height = img.size
        fmt = (img.format or 'PNG').upper()
        if fmt in ('JPEG', 'JPG'):
            fmt = 'JPEG'
        has_alpha = img.mode in ('RGBA', 'LA', 'PA')
    except Exception:
        width, height = _dimensions_from_drawing(drawing_elem)
        fmt = 'PNG'
        has_alpha = False

    if has_alpha:
        # Fully transparent — invisible on any background without shifting layout
        blank = Image.new('RGBA', (width, height), (0, 0, 0, 0))
        fmt = 'PNG'
    else:
        blank = Image.new('RGB', (width, height), (255, 255, 255))

    buf = io.BytesIO()
    blank.save(buf, format=fmt)
    img_part._blob = buf.getvalue()
    return True


# ── Internal helpers ──────────────────────────────────────────────────────────

def _has_colour_range(image_bytes: bytes, rng: dict, threshold: float) -> bool:
    """Return True if pixels matching a single colour range exceed threshold of opaque pixels."""
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert('RGBA')
        data = np.array(img, dtype=np.uint16)
        r, g, b, a = data[:, :, 0], data[:, :, 1], data[:, :, 2], data[:, :, 3]
        opaque = a > 30
        total = int(opaque.sum()) or r.size
        mask = opaque & (
            (r >= rng['r'][0]) & (r <= rng['r'][1]) &
            (g >= rng['g'][0]) & (g <= rng['g'][1]) &
            (b >= rng['b'][0]) & (b <= rng['b'][1])
        )
        if rng.get('b_gt_g'):
            mask = mask & (b > g)
        return bool(mask.sum() / total > threshold)
    except Exception:
        return False


def _has_pitchbook_colours(
    image_bytes: bytes,
    threshold: float = 0.12,
    check_teal: bool = True,
) -> bool:
    """Return True if PitchBook brand colours make up >threshold of opaque pixels."""
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert('RGBA')
        data = np.array(img, dtype=np.uint16)
        r, g, b, a = data[:, :, 0], data[:, :, 1], data[:, :, 2], data[:, :, 3]
        opaque = a > 30
        total = int(opaque.sum())
        if total == 0:
            total = r.size
            opaque = np.ones(r.shape, dtype=bool)
        for rng in _PB_BLUE_RANGES:
            mask = opaque & (
                (r >= rng['r'][0]) & (r <= rng['r'][1]) &
                (g >= rng['g'][0]) & (g <= rng['g'][1]) &
                (b >= rng['b'][0]) & (b <= rng['b'][1])
            )
            if rng.get('b_gt_g'):
                mask = mask & (b > g)
            if 'b_minus_r_min' in rng or 'b_minus_r_max' in rng:
                b_minus_r = b.astype(np.int32) - r.astype(np.int32)
                if 'b_minus_r_min' in rng:
                    mask = mask & (b_minus_r >= rng['b_minus_r_min'])
                if 'b_minus_r_max' in rng:
                    mask = mask & (b_minus_r <= rng['b_minus_r_max'])
            if mask.sum() / total > threshold:
                return True
        if check_teal:
            t = _PB_TEAL_RANGE
            mask = opaque & (
                (r >= t['r'][0]) & (r <= t['r'][1]) &
                (g >= t['g'][0]) & (g <= t['g'][1]) &
                (b >= t['b'][0]) & (b <= t['b'][1])
            )
            if mask.sum() / total > threshold:
                return True
    except Exception:
        pass
    return False


def _is_pitchbook_dark_wave(image_bytes: bytes, max_dim: int) -> bool:
    """Detect a PitchBook large decorative black-line graphic on transparent background.

    The PitchBook 'swoosh/wave' decoration is a PNG with ~30% opaque pixels that
    are all near-pure black, on a transparent background.  Company logos in
    behindDoc drawings are ≤ 330 px wide and never purely monochrome black.
    """
    if max_dim < 500:
        return False
    if image_bytes[:4] != b'\x89PNG':   # must be PNG (supports transparency)
        return False
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert('RGBA')
        data = np.array(img, dtype=np.uint16)
        r, g, b, a = data[:, :, 0], data[:, :, 1], data[:, :, 2], data[:, :, 3]
        opaque = a > 30
        opaque_count = int(opaque.sum())
        total = r.size
        if opaque_count == 0:
            return False    # already blank
        if opaque_count / total < 0.08:
            return False    # too sparse to be the wave
        # Opaque pixels must be predominantly dark (accounts for anti-aliasing).
        # R,G,B all < 50 covers pure-black core + gray anti-aliased edges.
        near_black = (r[opaque] < 50) & (g[opaque] < 50) & (b[opaque] < 50)
        return bool(near_black.sum() / opaque_count > 0.85)
    except Exception:
        return False


def _is_pitchbook_cover_jpeg(image_bytes: bytes, w: int, h: int) -> bool:
    """Detect a PitchBook-branded cover-page JPEG.

    These are portrait-oriented photographs of PitchBook report covers with a
    characteristic very-dark-navy background.  Checks are format- and size-gated
    so that small company logos in PNG format are never matched.
    """
    if image_bytes[:2] != b'\xff\xd8':  # must be JPEG
        return False
    if w < 200 or h < 200:
        return False
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert('RGB')
        data = np.array(img, dtype=np.uint16)
        r, g, b = data[:, :, 0], data[:, :, 1], data[:, :, 2]
        total = r.size
        # Very dark navy: R<30, G<85, B in [40,130]
        dark_navy = (r < 30) & (g < 85) & (b >= 40) & (b < 130)
        return bool(dark_navy.sum() / total > 0.30)
    except Exception:
        return False


def _dimensions_from_drawing(drawing_elem) -> tuple:
    """Extract (width_px, height_px) from a wp:extent element, or return 100×100."""
    if drawing_elem is None:
        return 100, 100
    try:
        extent = drawing_elem.find('.//' + qn('wp:extent'))
        if extent is not None:
            cx = int(extent.get('cx', 9144000))
            cy = int(extent.get('cy', 9144000))
            # 914400 EMU = 1 inch; assume 96 DPI
            return max(1, int(cx * 96 / 914400)), max(1, int(cy * 96 / 914400))
    except Exception:
        pass
    return 100, 100


def get_surrounding_text(drawing_elem, window: int = 10) -> list:
    """
    Return a list of non-empty text strings from the document context
    surrounding this drawing element.

    The container type determines the search scope:

    • body / txbxContent / sdtContent — collect text from up to `window`
      sibling elements on each side (the original behaviour).

    • tc (table cell) — the image cell itself is often empty; the contact
      info lives in sibling cells of the same row, or in adjacent rows.
      Collect ALL text from every cell in the current row PLUS up to 3
      rows above and below within the same table.
    """
    texts = []
    el = drawing_elem

    for _ in range(10):
        parent = el.getparent()
        if parent is None:
            break
        local = parent.tag.split('}')[-1] if '}' in parent.tag else parent.tag

        if local == 'tc':
            # ── Table-cell path ──────────────────────────────────────────────
            tc = parent
            tr = tc.getparent()   # row
            if tr is None:
                break
            tbl = tr.getparent()  # table
            if tbl is None:
                break

            rows = [r for r in tbl if r.tag.endswith('}tr')]
            try:
                row_idx = rows.index(tr)
            except ValueError:
                break

            # Collect text from cells in this row and neighbouring rows
            for ri in range(max(0, row_idx - 3), min(len(rows), row_idx + 4)):
                for cell in rows[ri].findall('.//' + qn('w:tc')):
                    chunk = ''.join(t.text or '' for t in cell.iter(qn('w:t')))
                    if chunk.strip():
                        texts.append(chunk)
            break

        elif local in ('body', 'txbxContent', 'sdtContent'):
            # ── Non-table body path ──────────────────────────────────────────
            siblings = list(parent)
            try:
                idx = siblings.index(el)
            except ValueError:
                break
            start = max(0, idx - window)
            end = min(len(siblings), idx + window + 1)
            for sib in siblings[start:end]:
                if sib is not el:
                    chunk = ''.join(t.text or '' for t in sib.iter(qn('w:t')))
                    if chunk.strip():
                        texts.append(chunk)
            break

        el = parent

    return texts

"""
Core DOCX sanitization orchestrator.

Steps performed on each document:
  1. Text replacement  – all parts (body, headers, footers, footnotes, endnotes,
                         text boxes, table cells, SDTs)
  2. Logo removal      – PitchBook logo detection and blanking
  3. People removal    – face detection + contact-info context check and blanking
"""
import logging
import os
from typing import Callable, Optional, Set

from docx import Document
from docx.oxml.ns import qn

from .text_replacement import process_element_text
from .image_processing import (
    is_pitchbook_logo,
    has_face,
    has_contact_info,
    blank_out_image_part,
    get_surrounding_text,
)

# DrawingML anchor attribute that marks page-watermark drawings
_BEHIND_DOC = 'behindDoc'

# Markup-compatibility namespace for mc:AlternateContent / mc:Fallback
_MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'

# Minimum image blob size (bytes) to protect from behindDoc=1 group contamination.
# Keeps large content images (cover photos, charts) while still contaminating tiny
# brand elements (< 20 KB) that co-exist in the same composite group.
_PB_CONTENT_MIN_BYTES: int = 20_000

# PitchBook brand hex colors used in vector shapes (watermarks and per-page bird marks).
_PB_VECTOR_COLORS: frozenset = frozenset({'40C2C8', '051C38', '1C5080'})

# Max extent (EMU) for a non-watermark floating shape to be treated as a logo mark.
# 2 cm = 914400 EMU / 2.54 * 2 ≈ 720000 EMU.  Bird marks in this doc are ~0.9x1.0 cm.
_PB_LOGO_MAX_EMU: int = 720000

# Max extent (EMU) for a behindDoc=1 pure-vector drawing to be treated as a brand mark.
# Use same 2 cm threshold as inline/foreground marks — avoids false-removing teal bar
# charts or decorative stripes that coincidentally use PB brand colors.
_PB_BG_MAX_EMU: int = _PB_LOGO_MAX_EMU  # 720000 EMU ≈ 2 cm

# Max total wsp count inside a behindDoc=1+blips drawing to attempt surgical removal.
# Brand composites (e.g. Group 1) have ≤2 wsps; content infographics have 5–83 wsps.
_PB_SURGICAL_WSP_LIMIT: int = 4

logger = logging.getLogger(__name__)

# Relationship type fragments used to identify footnote/endnote parts
_FOOTNOTE_RT  = 'footnotes'
_ENDNOTE_RT   = 'endnotes'
# DrawingML blip embed namespace
_R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def sanitize_document(
    input_path: str,
    output_path: str,
    ref_logo_hashes: Optional[Set] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> None:
    """
    Sanitize a single DOCX file and save to output_path.

    progress_callback(step, total_steps, message) is called at each major step.
    """
    ref_hashes = ref_logo_hashes or set()

    def _report(step, msg):
        logger.debug("[%d/4] %s", step, msg)
        if progress_callback:
            progress_callback(step, 4, msg)

    doc = Document(input_path)

    _report(1, "Replacing text…")
    _replace_text_everywhere(doc)

    _report(2, "Detecting and removing logos…")
    _process_images(doc, ref_hashes, people=False)
    _remove_pb_vector_shapes(doc)

    _report(3, "Detecting and removing people images…")
    _process_images(doc, ref_hashes, people=True)

    _report(4, "Saving…")
    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)
    doc.save(output_path)


# ── Text replacement ──────────────────────────────────────────────────────────

def _replace_text_everywhere(doc: Document) -> None:
    """Apply text replacements to every text-bearing part of the document."""
    # Main body (includes tables, SDTs, text boxes via deep iter)
    process_element_text(doc.element.body)

    # Headers and footers (all sections, all variants)
    for section in doc.sections:
        for attr in (
            'header', 'footer',
            'even_page_header', 'even_page_footer',
            'first_page_header', 'first_page_footer',
        ):
            try:
                hf = getattr(section, attr, None)
                if hf and not hf.is_linked_to_previous:
                    process_element_text(hf._element)
            except Exception as exc:
                logger.debug("Skipping %s: %s", attr, exc)

    # Footnotes and endnotes
    for rel in doc.part.rels.values():
        rt = rel.reltype.lower()
        if _FOOTNOTE_RT in rt or _ENDNOTE_RT in rt:
            try:
                process_element_text(rel.target_part._element)
            except Exception as exc:
                logger.debug("Skipping notes part: %s", exc)


# ── Image processing ──────────────────────────────────────────────────────────

def _process_images(doc: Document, ref_hashes: Set, people: bool) -> None:
    """
    Iterate over all image drawings in body, headers and footers.

    When people=False  → detect and blank PitchBook logos.
    When people=True   → detect and blank person headshots near contact info.
    """
    # Body
    _scan_element(doc.element.body, doc.part, is_header_footer=False,
                  ref_hashes=ref_hashes, people=people)

    # Headers / footers
    for section in doc.sections:
        for attr in (
            'header', 'footer',
            'even_page_header', 'even_page_footer',
            'first_page_header', 'first_page_footer',
        ):
            try:
                hf = getattr(section, attr, None)
                if hf and not hf.is_linked_to_previous:
                    _scan_element(hf._element, hf.part, is_header_footer=True,
                                  ref_hashes=ref_hashes, people=people)
            except Exception as exc:
                logger.debug("Skipping image scan for %s: %s", attr, exc)


def _scan_element(element, doc_part, *, is_header_footer, ref_hashes, people) -> None:
    """Scan a document-part XML element for images and act on them."""
    # blanked_rids tracks images we have already replaced — once an image part
    # is blanked, every subsequent drawing that references it is already handled.
    # We do NOT skip on first visit because the same rId may appear in multiple
    # places: the first occurrence might lack contact-info context, but a later
    # occurrence (e.g. the bio section) will have it.
    blanked_rids: Set[str] = set()

    # Skip drawings / VML imagedatas inside mc:Fallback — those are backward-compat
    # alternatives to mc:Choice content in the same AlternateContent block.
    # Processing Fallback elements re-encounters the same rIds under a different
    # context (e.g. missing behindDoc="1"), causing false logo detection.
    # We use ancestor-walking instead of id()-based sets: lxml proxy objects can
    # be recreated with different memory addresses after GC, making id() unreliable.
    mc_fallback_tag = '{%s}Fallback' % _MC_NS

    def _in_mc_fallback(elem) -> bool:
        p = elem.getparent()
        while p is not None:
            if p.tag == mc_fallback_tag:
                return True
            p = p.getparent()
        return False

    # DrawingML inline/floating images  → <w:drawing><wp:inline|wp:anchor>
    # A single <w:drawing> may contain a wpg:wgp group with multiple a:blip
    # children (each referencing a different image part).  Iterate every blip
    # so grouped brand-asset images are not silently skipped.
    for drawing in element.findall('.//' + qn('w:drawing')):
        if _in_mc_fallback(drawing):
            continue
        # Detect page-watermark anchors (behindDoc="1"): these are brand composites
        # positioned behind document content.  Apply special detection and group
        # contamination so all images in the composite are blanked together.
        anchor = drawing.find('.//' + qn('wp:anchor'))
        is_behind_doc = (
            not is_header_footer
            and anchor is not None
            and anchor.get(_BEHIND_DOC) == '1'
        )

        # Collect all rIds in this drawing (may be multiple in a wpg:wgp group)
        all_rids = []
        for blip in drawing.findall('.//' + qn('a:blip')):
            rid = blip.get('{%s}embed' % _R_NS)
            if rid:
                all_rids.append(rid)

        drawing_has_pb = False  # tracks whether any PB logo was found

        for rid in all_rids:
            if rid in blanked_rids:
                continue
            was_blanked = _handle_image(
                rid, drawing, doc_part, blanked_rids,
                is_header_footer=is_header_footer,
                is_behind_doc=is_behind_doc,
                ref_hashes=ref_hashes,
                people=people,
            )
            if was_blanked and not people:
                drawing_has_pb = True

        # Group contamination: if any PitchBook logo was found in this drawing,
        # blank every remaining image in the same drawing without re-checking.
        # For behindDoc=1 body composites, protect large images (≥ _PB_CONTENT_MIN_BYTES)
        # — those are cover photos / content images that co-exist with brand logos in
        # the same group.  Small images (< threshold) are brand elements and should
        # be contaminated.
        if drawing_has_pb and not people:
            for rid in all_rids:
                if rid not in blanked_rids:
                    if is_behind_doc:
                        img_part = doc_part.related_parts.get(rid)
                        if img_part is not None and len(img_part.blob) >= _PB_CONTENT_MIN_BYTES:
                            continue  # protect large content images
                    _force_blank_rid(rid, drawing, doc_part, blanked_rids)

    # VML images  → <v:shape><v:imagedata r:id="…"/>
    # mc:Fallback blocks use VML as their legacy rendering and reference the same
    # rIds as the mc:Choice DrawingML — skip them via the same ancestor-walk guard.
    for imgdata in element.iter('{urn:schemas-microsoft-com:vml}imagedata'):
        if _in_mc_fallback(imgdata):
            continue
        rid = imgdata.get('{%s}id' % _R_NS)
        if rid is None:
            continue
        if rid in blanked_rids:
            continue
        alt = imgdata.get('alt', '')
        _handle_image(
            rid, imgdata, doc_part, blanked_rids,
            is_header_footer=is_header_footer,
            is_behind_doc=False,
            ref_hashes=ref_hashes,
            people=people,
            alt_text=alt,
        )


def _handle_image(
    rid: str,
    drawing_elem,
    doc_part,
    blanked_rids: Set[str],
    *,
    is_header_footer: bool,
    is_behind_doc: bool = False,
    ref_hashes: Set,
    people: bool,
    alt_text: str = '',
) -> bool:
    """Decide whether to blank an image and do so if needed. Returns True if blanked."""
    try:
        img_part = doc_part.related_parts.get(rid)
        if img_part is None:
            return False
        image_bytes = img_part.blob
    except Exception as exc:
        logger.debug("Cannot access image part %s: %s", rid, exc)
        return False

    if not alt_text:
        alt_text = _get_alt_text(drawing_elem)

    if not people:
        # Logo removal pass
        if is_pitchbook_logo(image_bytes, ref_hashes, alt_text, is_header_footer, is_behind_doc):
            logger.info("Blanking logo (rId=%s, alt=%r)", rid, alt_text)
            blank_out_image_part(img_part, drawing_elem)
            blanked_rids.add(rid)
            return True
    else:
        # People removal pass – skip header/footer (logos already handled)
        if is_header_footer:
            return False
        if has_face(image_bytes):
            # Remove any image containing a detected human face.
            # The face detector is the guard against false positives; we do not
            # also require nearby contact info, because headshots often appear in
            # "who covers what" tables that have no email/phone text nearby.
            logger.info("Blanking person image (rId=%s)", rid)
            blank_out_image_part(img_part, drawing_elem)
            blanked_rids.add(rid)
            return True
    return False


def _force_blank_rid(
    rid: str,
    drawing_elem,
    doc_part,
    blanked_rids: Set[str],
) -> None:
    """Blank an image unconditionally (group contamination path)."""
    try:
        img_part = doc_part.related_parts.get(rid)
        if img_part is None:
            return
        blank_out_image_part(img_part, drawing_elem)
        blanked_rids.add(rid)
        logger.info("Blanking logo (group contamination, rId=%s)", rid)
    except Exception as exc:
        logger.debug("Force-blank failed for %s: %s", rid, exc)


# ── PitchBook vector shape removal ───────────────────────────────────────────

def _remove_pb_vector_shapes(doc: Document) -> None:
    """Remove behindDoc=1 DrawingML vector shapes that carry PitchBook brand colors.

    PitchBook reports embed the bird-mark and branded backgrounds as wps:wsp
    custom-geometry shapes (not image files).  These are invisible to the image
    pipeline, so we scan the XML directly and drop any w:drawing whose anchor
    sits behind the text and whose fill colours match PitchBook brand colours.
    """
    _remove_pb_vector_in(doc.element.body, 'body')

    for section in doc.sections:
        for attr in (
            'header', 'footer',
            'even_page_header', 'even_page_footer',
            'first_page_header', 'first_page_footer',
        ):
            try:
                hf = getattr(section, attr, None)
                if hf and not hf.is_linked_to_previous:
                    _remove_pb_vector_in(hf._element, attr)
            except Exception as exc:
                logger.debug("Skipping vector scan for %s: %s", attr, exc)


def _remove_pb_vector_in(element, label: str) -> None:
    """Walk *element* and remove DrawingML vector shapes that carry PitchBook brand colors.

    Four cases:
    - behindDoc=1 WITH blips and few wsps (<=4): brand composite — surgically remove
      only the wps:wsp sub-shapes with custGeom + PB colors; leave images intact.
    - behindDoc=1 WITHOUT blips, small (<=15cm): pure vector brand backgrounds — remove entire drawing.
    - Foreground floating anchor (behindDoc=0): small (<=2cm) custGeom only.
    - Inline drawing (wp:inline): small (<=2cm) custGeom only.
      The per-page bird marks (~0.94x1cm, #1C5080) are inline, not anchored.
    """
    srgb_tag     = qn('a:srgbClr')
    custgeom_tag = qn('a:custGeom')
    drawing_tag  = qn('w:drawing')
    anchor_tag   = qn('wp:anchor')
    inline_tag   = qn('wp:inline')
    extent_tag   = qn('wp:extent')
    blip_tag     = qn('a:blip')
    wsp_tag      = '{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}wsp'

    for drawing in list(element.findall('.//' + drawing_tag)):
        # ── Determine container type and apply gate ────────────────────────────
        anchor = drawing.find('.//' + anchor_tag)
        inline = drawing.find('.//' + inline_tag)

        if anchor is not None:
            is_behind = (anchor.get(_BEHIND_DOC) == '1')
            if is_behind:
                has_blips = bool(drawing.findall('.//' + blip_tag))
                if has_blips:
                    # Mixed group: only attempt surgical removal when the drawing
                    # has very few wsps (brand composites like Group 1).  Large
                    # infographics with many wsps use PB brand colors as data-series
                    # colors — surgical removal would distort charts.
                    if len(drawing.findall('.//' + wsp_tag)) <= _PB_SURGICAL_WSP_LIMIT:
                        _remove_pb_wsp_subshapes(drawing, label)
                    continue  # never fully remove a drawing that contains image blips
                # Pure-vector behindDoc=1: skip if too large to be a brand mark.
                # PB brand decorations max out at ~12.5cm; charts start at ~17.8cm.
                ext = anchor.find(extent_tag)
                if ext is not None:
                    if max(int(ext.get('cx', '0')), int(ext.get('cy', '0'))) > _PB_BG_MAX_EMU:
                        continue
                # Fall through to color check + removal
            else:
                # Foreground floating anchor: only small custGeom logo marks
                ext = anchor.find(extent_tag)
                if ext is None:
                    continue
                if max(int(ext.get('cx', '0')), int(ext.get('cy', '0'))) > _PB_LOGO_MAX_EMU:
                    continue  # larger than 2 cm — not a logo mark
                if drawing.find('.//' + custgeom_tag) is None:
                    continue  # preset shapes (rect/oval) are not the bird mark
        elif inline is not None:
            # Inline drawing: only small custGeom logo marks
            ext = inline.find(extent_tag)
            if ext is None:
                continue
            if max(int(ext.get('cx', '0')), int(ext.get('cy', '0'))) > _PB_LOGO_MAX_EMU:
                continue
            if drawing.find('.//' + custgeom_tag) is None:
                continue
        else:
            continue  # unknown drawing container

        # ── Check fill colours (a:srgbClr only, not w:shd table shading) ──────
        colors = {
            el.get('val', '').upper()
            for el in drawing.findall('.//' + srgb_tag)
            if el.get('val')
        }
        matched = colors & _PB_VECTOR_COLORS
        if not matched:
            continue

        parent = drawing.getparent()
        if parent is not None:
            parent.remove(drawing)
            logger.info("Removed PitchBook vector shape in %s (colors=%s)", label, matched)


def _remove_pb_wsp_subshapes(drawing, label: str) -> None:
    """Surgically remove wps:wsp sub-shapes that have custGeom + PB brand colors.

    Used for behindDoc=1 drawings that also contain image blips.  Removing the
    whole drawing would destroy content images, so we instead remove only the
    individual brand-mark vector shapes inside the group.
    """
    srgb_tag     = qn('a:srgbClr')
    custgeom_tag = qn('a:custGeom')
    # wps namespace not in python-docx's built-in nsmap — use full URI
    wsp_tag      = '{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}wsp'

    for wsp in list(drawing.findall('.//' + wsp_tag)):
        if wsp.find('.//' + custgeom_tag) is None:
            continue
        colors = {
            el.get('val', '').upper()
            for el in wsp.findall('.//' + srgb_tag)
            if el.get('val')
        }
        matched = colors & _PB_VECTOR_COLORS
        if not matched:
            continue
        parent = wsp.getparent()
        if parent is not None:
            parent.remove(wsp)
            logger.info("Removed PB wsp sub-shape in %s (colors=%s)", label, matched)


# ── XML helpers ───────────────────────────────────────────────────────────────

def _get_alt_text(drawing_elem) -> str:
    """Extract alt/description text from wp:docPr inside a drawing."""
    docPr = drawing_elem.find('.//' + qn('wp:docPr'))
    if docPr is not None:
        title = docPr.get('title', '')
        descr = docPr.get('descr', '')
        return f"{title} {descr}".strip()
    return ''

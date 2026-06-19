"""
Text replacement logic for DOCX sanitization.

Handles the tricky case where target words are split across multiple XML runs,
which happens when Word applies formatting mid-word (e.g. bold on part of a word,
or autocorrect/spellcheck boundaries).
"""
import re
from docx.oxml.ns import qn

XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'

# Patterns ordered from most-specific to least-specific to avoid partial matches.
# morningstar\s*company must come before morningstar.
REPLACEMENT_PATTERNS = [
    (re.compile(r'morningstar\s*company', re.IGNORECASE), 'Subsidiary'),
    (re.compile(r'morningstar',            re.IGNORECASE), 'Subsidiary'),
    (re.compile(r'pitchbook',              re.IGNORECASE), 'Company'),
]


def apply_text_replacements(text: str) -> str:
    if not text:
        return text
    for pattern, replacement in REPLACEMENT_PATTERNS:
        text = pattern.sub(replacement, text)
    return text


def needs_replacement(text: str) -> bool:
    if not text:
        return False
    return any(p.search(text) for p, _ in REPLACEMENT_PATTERNS)


def _get_run_text(run_elem) -> str:
    return ''.join((t.text or '') for t in run_elem.findall(qn('w:t')))


def _set_run_text(run_elem, text: str) -> None:
    t_elems = run_elem.findall(qn('w:t'))
    if not t_elems:
        return
    t_elems[0].text = text
    # xml:space="preserve" is required to keep leading/trailing spaces
    if text and (text[0] == ' ' or text[-1] == ' '):
        t_elems[0].set(XML_SPACE, 'preserve')
    elif XML_SPACE in t_elems[0].attrib:
        del t_elems[0].attrib[XML_SPACE]
    for t in t_elems[1:]:
        t.text = ''


def replace_in_paragraph(para_elem) -> None:
    """
    Replace brand names in a paragraph element.

    Strategy:
    1. Try per-run replacement (fast path, preserves all run formatting).
    2. If a target word is still present after step 1 (it was split across runs),
       merge all w:t elements into the first one and replace there. This loses
       per-character formatting within the merged span but preserves paragraph
       formatting; acceptable for a sanitisation tool.
    """
    runs = para_elem.findall('.//' + qn('w:r'))
    if not runs:
        return

    # Fast path: per-run replacement
    for run in runs:
        text = _get_run_text(run)
        if needs_replacement(text):
            _set_run_text(run, apply_text_replacements(text))

    # Check whether a cross-run match remains
    full_text = ''.join(_get_run_text(r) for r in runs)
    new_full_text = apply_text_replacements(full_text)
    if new_full_text == full_text:
        return

    # Cross-run case: put all text in the first w:t, clear the rest
    all_t = []
    for run in runs:
        all_t.extend(run.findall(qn('w:t')))
    if not all_t:
        return
    all_t[0].text = new_full_text
    if new_full_text and (new_full_text[0] == ' ' or new_full_text[-1] == ' '):
        all_t[0].set(XML_SPACE, 'preserve')
    elif XML_SPACE in all_t[0].attrib:
        del all_t[0].attrib[XML_SPACE]
    for t in all_t[1:]:
        t.text = ''


def process_element_text(element) -> None:
    """
    Walk every paragraph in an element (body, header, footer, footnotes, etc.)
    and apply text replacements.
    """
    for para in element.iter(qn('w:p')):
        replace_in_paragraph(para)

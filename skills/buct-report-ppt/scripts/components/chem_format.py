"""Automatic chemical formula & scientific unit subscript/superscript tokenizer.

Produces typed segments: (text, script) where script in {"normal", "sub", "sup"}.
Rendered via native DrawingML `baseline` in PowerPoint/LibreOffice so fonts stay
strictly Arial / Microsoft YaHei with even point sizes (zero ugly Unicode fallback).

Supports:
1. Explicit markup: `_{...}` (subscript), `^{...}` (superscript)
2. Normalization of existing Unicode sub/superscripts (`CO₂` -> native `CO` + sub `2`)
3. Smart IUPAC-validated auto-detection for chemical formulas, coordination motifs,
   ions, and scientific units (e.g., CO2, H2O, CH4, Fe-N4, Fe1, Fe3O4, g-C3N4,
   H2-D2, Fe3+, SO4^2-, OH-, cm-1, m2, g-1, R2) while avoiding false positives
   on figure labels, years, zeolite/MOF codes (ZSM-5, SBA-15, UiO-66), and DOIs.
"""

from __future__ import annotations

import re
from typing import List, Tuple

Segment = Tuple[str, str]  # (text, "normal" | "sub" | "sup")

# Standard periodic table elements + D (deuterium)
ELEMENTS = {
    "H", "D", "He", "Li", "Be", "B", "C", "N", "O", "F", "Ne",
    "Na", "Mg", "Al", "Si", "P", "S", "Cl", "Ar", "K", "Ca",
    "Sc", "Ti", "V", "Cr", "Mn", "Fe", "Co", "Ni", "Cu", "Zn",
    "Ga", "Ge", "As", "Se", "Br", "Kr", "Rb", "Sr", "Y", "Zr",
    "Nb", "Mo", "Tc", "Ru", "Rh", "Pd", "Ag", "Cd", "In", "Sn",
    "Sb", "Te", "I", "Xe", "Cs", "Ba", "La", "Ce", "Pr", "Nd",
    "Pm", "Sm", "Eu", "Gd", "Tb", "Dy", "Ho", "Er", "Tm", "Yb",
    "Lu", "Hf", "Ta", "W", "Re", "Os", "Ir", "Pt", "Au", "Hg",
    "Tl", "Pb", "Bi", "Po", "At", "Rn", "Fr", "Ra", "Ac", "Th",
    "Pa", "U", "Np", "Pu",
}

# Two-letter metals commonly appearing as single-atom sites (e.g., Fe1, Pt1, Pd1, Ru1)
SINGLE_ATOM_METALS = {
    "Fe", "Co", "Ni", "Cu", "Zn", "Mn", "Cr", "Ti", "Zr", "Mo",
    "Ru", "Rh", "Pd", "Ag", "Cd", "Ir", "Pt", "Au", "Sn", "Bi",
    "Ce", "La", "Ga", "In", "Re", "Os", "Nb", "Ta", "Hf", "Sc",
}

# Homonuclear molecules where single element + digit is valid (avoids P1/S1/C1/B1/N1 false hits)
HOMONUCLEAR_VALID = {
    ("H", "2"), ("D", "2"), ("T", "2"), ("O", "2"), ("O", "3"),
    ("N", "2"), ("F", "2"), ("Cl", "2"), ("Br", "2"), ("I", "2"),
    ("S", "2"), ("S", "8"), ("P", "4"), ("C", "60"), ("C", "70"),
}

# Common non-chemical material/zeolite/MOF/sample codes to keep completely untouched
EXCLUDED_TOKENS = {
    "ZSM-5", "SBA-15", "MCM-41", "MCM-48", "UiO-66", "UiO-67", "ZIF-8", "ZIF-67",
    "MIL-101", "MIL-100", "MIL-53", "MOF-74", "MOF-5", "HKUST-1", "SAPO-34",
    "COF-1", "COF-5", "P25", "F127", "P123", "N20", "C18",
    "1D", "2D", "3D", "4D", "5G", "H1",
}
# Immunology Cluster-of-Differentiation markers (CD3, CD4, CD8, CD206, CD80...) must NOT be parsed as Carbon+Deuterium!
_BIO_MARKER_RE = re.compile(r"^CD\d+$")

# Unicode sub/superscript translation tables -> ASCII + native DrawingML script
_UNI_SUB_MAP = str.maketrans("₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₒₓ", "0123456789+-=()aeox")
_UNI_SUP_MAP = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ", "0123456789+-=()ni")
_UNI_SUB_RE = re.compile(r"[₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₒₓ]+")
_UNI_SUP_RE = re.compile(r"[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ]+")

# Explicit markup: _{...}, ^{...}, or simple ^2-, ^3+, ^-1, ^2
_EXPLICIT_RE = re.compile(
    r"_(?:\{([^}]+)\})"
    r"|\^(?:\{([^}]+)\}|([+-]?\d+[+-]?|[+-]))"
)

# Protected spans (URLs, DOIs, emails) that must NEVER be auto-formatted
_PROTECTED_RE = re.compile(
    r"https?://\S+|10\.\d{4,9}/[-._;()/:A-Za-z0-9]+|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"
)

# Scientific units with numeric exponents: cm-1, g-1, m-2, m2, cm3, s-1, h-1, mol-1, L-1, eV-1, K-1
_UNIT_RE = re.compile(
    r"^(cm|mm|nm|um|μm|m|kg|mg|ug|μg|g|mmol|umol|μmol|mol|mL|uL|μL|L|ms|s|min|h|eV|K|Pa|bar|atm|W|A|V)(-?[1-4])$"
)

# Scientific notation 10-3, 10-5 (only when written with explicit ^ handled earlier, or 10^-3)
# Standalone R2 (coefficient of determination)
_R2_RE = re.compile(r"^R2$")

# Coordination motifs like Fe-N4, Co-N4, M-N4, Fe-N3, Fe1-N4, Fe-O2, Pt-Cl4, M-Nx
_COORD_RE = re.compile(
    r"^([A-Z][a-z]?|M)(\d)?-([A-Z][a-z]?)(\d+|x)$"
)

# Graphitic carbon nitride / prefixed formulas like g-C3N4, α-Fe2O3, β-Mo2C, γ-Al2O3, δ-MnO2
_PREFIX_FORMULA_RE = re.compile(r"^([a-zαβγδημ]|cis|trans|o|m|p)-([A-Z][A-Za-z0-9()]+[+-]?)$")

# Element-number grammar inside a candidate chemical formula
_ELEM_STEP_RE = re.compile(r"([A-Z][a-z]?)(\d*(?:\.\d+)?)|(\()|(\))(\d*)")
# Trailing ionic charge like 2+, 3+, 2-, 3-, +, -
_CHARGE_SUFFIX_RE = re.compile(r"^(.+?)([2-6][+-]|[+-])$")

# Token splitter keeping delimiters intact (separates around CJK, spaces, punctuation, slashes)
_TOKEN_SPLIT_RE = re.compile(r"([A-Za-z0-9αβγδημ*().+-]+)")


def _merge_segments(segs: List[Segment]) -> List[Segment]:
    merged: List[Segment] = []
    for txt, sc in segs:
        if not txt:
            continue
        if merged and merged[-1][1] == sc:
            merged[-1] = (merged[-1][0] + txt, sc)
        else:
            merged.append((txt, sc))
    return merged


def _parse_pure_formula(core: str, allow_single_elem_charge: bool = False) -> List[Segment] | None:
    """Strictly parse a chemical formula body (without trailing charge).

    Returns list of (text, script) if `core` is a genuine chemical formula, else None.
    """
    if not core or len(core) > 40:
        return None

    # Allow optional leading '*' for adsorbed intermediates like *CO2, *HCOO, *CH3O, *OOH
    prefix_star = ""
    work = core
    if work.startswith("*"):
        prefix_star = "*"
        work = work[1:]
        if not work:
            return None

    pos = 0
    n = len(work)
    depth = 0
    elem_count = 0
    has_digit = False
    elems_seen: List[Tuple[str, str]] = []
    segs: List[Segment] = []
    if prefix_star:
        segs.append((prefix_star, "normal"))

    while pos < n:
        m = _ELEM_STEP_RE.match(work, pos)
        if not m or m.end() == pos:
            return None
        elem, num, lparen, rparen, rnum = m.groups()
        if lparen:
            depth += 1
            segs.append(("(", "normal"))
        elif rparen:
            depth -= 1
            if depth < 0:
                return None
            segs.append((")", "normal"))
            if rnum:
                has_digit = True
                segs.append((rnum, "sub"))
        else:
            if elem not in ELEMENTS:
                return None
            elem_count += 1
            elems_seen.append((elem, num))
            segs.append((elem, "normal"))
            if num:
                has_digit = True
                segs.append((num, "sub"))
        pos = m.end()

    if depth != 0 or elem_count == 0:
        return None

    # Must actually need formatting (contain digit, or be a valid ion with charge)
    if not has_digit and not allow_single_elem_charge:
        return None

    # Single-element disambiguation to avoid false positives (P1, S1, B2, F1, V2, C1, N1, etc.)
    if elem_count == 1:
        sym, num = elems_seen[0]
        if not num:
            # Bare element only valid when paired with ionic charge (e.g., H+, Cl-, Fe3+)
            return segs if allow_single_elem_charge else None
        if (sym, num) in HOMONUCLEAR_VALID:
            return segs
        if sym in SINGLE_ATOM_METALS and num == "1":
            return segs
        # Allow multi-atom clusters like Pt3, Fe4, Au25 only if 2-letter metal & not ambiguous?
        # Keep conservative: single-element digits other than homonuclear & single-atom -> require explicit markup
        return None

    return segs


def _strip_outer_parens(tok: str) -> bool:
    """Return True if tok starts with '(' and that '(' matches the final ')'."""
    if not (tok.startswith("(") and tok.endswith(")")):
        return False
    depth = 0
    for i, ch in enumerate(tok):
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth == 0 and i < len(tok) - 1:
                return False
    return depth == 0


def _format_atomic_token(tok: str) -> List[Segment]:
    """Attempt to format a single token (or hyphen-joined sub-tokens) into normal/sub/sup."""
    if not tok or tok in EXCLUDED_TOKENS:
        return [(tok, "normal")]

    # Strip trailing sentence period (e.g., 'H2O.' or 'cm-1.') while keeping decimals intact
    if tok.endswith(".") and len(tok) > 1 and not tok[:-1].isdigit():
        inner = _format_atomic_token(tok[:-1])
        return inner + [(".", "normal")]

    # Unwrap outer parentheses like '(Fe-N4)' without breaking '(NH4)2SO4'
    if _strip_outer_parens(tok):
        return [("(", "normal")] + _format_atomic_token(tok[1:-1]) + [(")", "normal")]

    # Strip unmatched leading '(' or trailing ')' (e.g. '(1580 cm-1)' -> 'cm-1)' or '(Fe-N4')
    if tok.startswith("(") and tok.count("(") > tok.count(")"):
        return [("(", "normal")] + _format_atomic_token(tok[1:])
    if tok.endswith(")") and tok.count(")") > tok.count("("):
        return _format_atomic_token(tok[:-1]) + [(")", "normal")]

    # Pure numbers or plain words without digits/charges
    if tok.isdigit() or _BIO_MARKER_RE.match(tok) or (not any(c.isdigit() for c in tok) and not tok.endswith(("+", "-"))):
        return [(tok, "normal")]

    # MXene shorthand (e.g., Ti3C2Tx, Nb2CTx, V2CTx)
    mx = re.match(r"^([A-Z][a-z]?\d+C\d*T)(x)$", tok)
    if mx:
        base_segs = _parse_pure_formula(mx.group(1)[:-1], allow_single_elem_charge=False)
        if base_segs is not None:
            return base_segs + [("T", "normal"), ("x", "sub")]

    # 1. Standalone R2
    if _R2_RE.match(tok):
        return [("R", "normal"), ("2", "sup")]

    # 2. Scientific unit exponents (cm-1, m2, g-1, s-1, h-1, mol-1, etc.)
    um = _UNIT_RE.match(tok)
    if um:
        return [(um.group(1), "normal"), (um.group(2), "sup")]

    # 3. Coordination complexes like Fe-N4, Co-N4, M-N4, Fe1-N4
    cm = _COORD_RE.match(tok)
    if cm:
        m_sym, m_num, lig_sym, lig_num = cm.groups()
        if (m_sym in ELEMENTS or m_sym == "M") and lig_sym in ELEMENTS:
            out: List[Segment] = [(m_sym, "normal")]
            if m_num:
                out.append((m_num, "sub"))
            out.append((f"-{lig_sym}", "normal"))
            out.append((lig_num, "sub"))
            return out

    # 4. Prefixed polymorph/phase formulas (g-C3N4, α-Fe2O3, γ-Al2O3)
    pm = _PREFIX_FORMULA_RE.match(tok)
    if pm:
        pref, rest = pm.groups()
        sub_segs = _format_atomic_token(rest)
        if any(sc != "normal" for _, sc in sub_segs):
            return [(f"{pref}-", "normal")] + sub_segs

    # 5. Hyphenated reaction/characterization tags like H2-D2, CO2-TPD, NH3-TPD, H2-TPR, Fe1-FeN
    if "-" in tok and not tok.endswith("-") and not tok.startswith("-"):
        parts = tok.split("-")
        # Guard against zeolite/MOF codes like ZSM-5, SBA-15, UiO-66, MIL-101
        if len(parts) == 2 and parts[1].isdigit():
            return [(tok, "normal")]
        rebuilt: List[Segment] = []
        changed = False
        for pi, part in enumerate(parts):
            if pi > 0:
                rebuilt.append(("-", "normal"))
            p_segs = _format_atomic_token(part)
            if any(sc != "normal" for _, sc in p_segs):
                changed = True
            rebuilt.extend(p_segs)
        if changed:
            return rebuilt
        return [(tok, "normal")]

    # 6. Chemical ions with trailing charge (Fe3+, Cu2+, Ce4+, OH-, Cl-, NH4+, NO3-, H+)
    qm = _CHARGE_SUFFIX_RE.match(tok)
    if qm:
        body, charge = qm.groups()
        # Require body to be a genuine chemical formula or element (avoid "C2+" -> wait: C2+ is fine or avoid "3+" alone)
        if body and body[0].isalpha() or body.startswith("*"):
            # Guard against standalone "+/-" on plain English words (e.g., "A+", "B-")
            if body in ("A", "B", "D", "E", "G", "L", "M", "Q", "R", "T", "X", "Y", "Z"):
                return [(tok, "normal")]
            # Avoid turning e.g. "SO42-" without caret into "SO42" + "-" — handle ambiguous trailing digit+charge carefully!
            parsed = _parse_pure_formula(body, allow_single_elem_charge=True)
            if parsed is not None:
                # Special check: if body ends in sub digit AND charge is like '2-' (e.g., 'SO42-'),
                # _CHARGE_SUFFIX_RE already split 'SO4' + '2-'! Verify 'SO4' parsed cleanly!
                return parsed + [(charge, "sup")]

    # 7. Pure neutral chemical formula (CO2, H2O, CH4, Fe3O4, CeO2, H2SO4, Fe1, Pt1, *CO2, etc.)
    parsed = _parse_pure_formula(tok, allow_single_elem_charge=False)
    if parsed is not None:
        return parsed

    return [(tok, "normal")]


def _format_plain_chunk(chunk: str, auto_detect: bool = True) -> List[Segment]:
    """Handle Unicode sub/sup normalization and optional auto-chemistry formatting."""
    if not chunk:
        return []

    # First normalize any existing Unicode subscripts / superscripts into native DrawingML runs
    out: List[Segment] = []
    pos = 0
    uni_re = re.compile(f"({_UNI_SUB_RE.pattern})|({_UNI_SUP_RE.pattern})")
    for m in uni_re.finditer(chunk):
        if m.start() > pos:
            out.extend(_auto_scan_plain(chunk[pos : m.start()], auto_detect))
        if m.group(1):
            out.append((m.group(1).translate(_UNI_SUB_MAP), "sub"))
        else:
            out.append((m.group(2).translate(_UNI_SUP_MAP), "sup"))
        pos = m.end()
    if pos < len(chunk):
        out.extend(_auto_scan_plain(chunk[pos:], auto_detect))
    return out


def _auto_scan_plain(text: str, auto_detect: bool) -> List[Segment]:
    if not text or not auto_detect:
        return [(text, "normal")] if text else []

    out: List[Segment] = []
    pos = 0
    for m in _TOKEN_SPLIT_RE.finditer(text):
        if m.start() > pos:
            out.append((text[pos : m.start()], "normal"))
        out.extend(_format_atomic_token(m.group(0)))
        pos = m.end()
    if pos < len(text):
        out.append((text[pos:], "normal"))
    return out


def parse_chem_segments(text: str, auto_detect: bool = True) -> List[Segment]:
    """Parse text into `(segment_text, script)` tuples with native sub/superscript tags."""
    if not text:
        return [("", "normal")]

    # Step 1: Protect URLs, DOIs, emails verbatim
    out: List[Segment] = []
    p_pos = 0
    for pm in _PROTECTED_RE.finditer(text):
        if pm.start() > p_pos:
            out.extend(_parse_unprotected(text[p_pos : pm.start()], auto_detect))
        out.append((pm.group(0), "normal"))
        p_pos = pm.end()
    if p_pos < len(text):
        out.extend(_parse_unprotected(text[p_pos:], auto_detect))
    return _merge_segments(out)


def _parse_unprotected(text: str, auto_detect: bool) -> List[Segment]:
    """Process explicit `_{...}` / `^{...}` / `^2-` markup first, then auto-detect remaining chunks."""
    out: List[Segment] = []
    pos = 0
    for m in _EXPLICIT_RE.finditer(text):
        if m.start() > pos:
            out.extend(_format_plain_chunk(text[pos : m.start()], auto_detect))
        sub_grp, sup_brace, sup_short = m.groups()
        if sub_grp is not None:
            out.append((sub_grp, "sub"))
        elif sup_brace is not None:
            out.append((sup_brace, "sup"))
        elif sup_short is not None:
            out.append((sup_short, "sup"))
        pos = m.end()
    if pos < len(text):
        out.extend(_format_plain_chunk(text[pos:], auto_detect))
    return out


def strip_chem_markup(text: str) -> str:
    """Return plain readable text without `_{...}` / `^{...}` markup (for width estimation)."""
    return "".join(seg for seg, _ in parse_chem_segments(text or "", auto_detect=False))


if __name__ == "__main__":
    samples = [
        "CO2 加氢制 CH4 与 H2O，在 Fe-N4 与 Fe1/Fe3O4 催化下 220 °C 运行 100 h",
        "g-C3N4 负载 Pt1 与 CeO2，表面 Fe3+ / Cu2+ / SO4^2- / OH- 物种",
        "原位 H2-D2 交换、CO2-TPD、NH3-TPD，比表面积 680 m2 g-1，波数 1580 cm-1",
        "R2 = 0.964，速率 2.4 × 10^{-3} mol g-1 h-1，活化能 E_{a} = 0.28 eV",
        "Fig. 1a-b, Scheme 1, Q1, Q2, ZSM-5, SBA-15, UiO-66, DOI: 10.1021/jacs.2026",
        "已有 Unicode 转换：CO₂ 与 Fe-N₄ 与 Fe³⁺ 与 R²",
    ]
    for s in samples:
        segs = parse_chem_segments(s, auto_detect=True)
        pretty = "".join(f"[{t}:{sc}]" if sc != "normal" else t for t, sc in segs)
        print(pretty)

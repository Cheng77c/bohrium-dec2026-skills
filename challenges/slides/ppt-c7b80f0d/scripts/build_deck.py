#!/usr/bin/env python3
"""Step 2: Template-preserving academic PPTX builder & evidence map exporter.

Reads:
  - <work_dir>/slide_plan.json
  - <work_dir>/case_profile.json (optional, for template/starting deck/max_slides)
  - <work_dir>/env_capabilities.json (optional, for font fallback selection)

Produces:
  - <output_dir>/<deck_name>.pptx (editable PPTX)
  - <output_dir>/evidence_map.json
  - <output_dir>/evidence_map.csv
  - <work_dir>/build_report.json

Graceful degradation:
  - If python-pptx is missing, writes <output_dir>/deck_outline.md and
    <output_dir>/deck_outline.html and records status='fallback_outline' so
    assemble_result.py marks result.json honestly as 'partial'.
"""

from __future__ import annotations

import argparse
import csv
import html
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from common import (
    emit_budget_heartbeat,
    estimate_box_overflow,
    estimate_text_lines,
    extract_formula_symbol_tokens,
    extract_ref_mentions,
    find_fallback_font_for_char,
    get_font_cmap,
    get_runtime_paths,
    load_presentation_rules,
    parent_ref_id,
    pick_high_contrast_text_rgb,
    read_json,
    sha256_file,
    trim_complete_text,
    utc_now_iso,
    write_json,
)


_RULES = load_presentation_rules()
_TYPO_RULES = _RULES.get("typography_and_layout") or {}
_FIG_RULES = _RULES.get("figure_layout_geometry") or {}

MIN_TITLE_PT = float(_TYPO_RULES.get("min_title_font_pt", 20.0))
MIN_CLAIM_PT = float(_TYPO_RULES.get("min_claim_font_pt", 14.0))
MIN_BODY_PT = float(_TYPO_RULES.get("min_body_font_pt", 14.0))
MIN_TABLE_PT = float(_TYPO_RULES.get("min_table_font_pt", 14.0))
MIN_CAPTION_PT = float(_TYPO_RULES.get("min_caption_font_pt", 14.0))
MIN_METRIC_STRIP_PT = float(_TYPO_RULES.get("min_caption_font_pt", 14.0))
MIN_SOURCE_PT = float(_TYPO_RULES.get("min_source_font_pt", 14.0))
WIDE_FIGURE_AR = float(_FIG_RULES.get("wide_aspect_ratio_threshold", 1.65))

_CITATION_BAR_KW = (
    "citation",
    "evidence",
    "metric",
    "highlight",
    "strip",
    "callout",
    "source",
    "bar",
)
_DRAFT_SHAPE_RE = re.compile(
    r"(?:\b(?:TODO|TBD|XXX|FIXME)\b|\bDRAFT\b|\(draft\)|lorem\s+ipsum|\?\?|\[(?:Placeholder|citation\s+needed|insert\b))",
)
_GENERIC_OVERCLAIM_RE = re.compile(
    r"\b(?:proves\s+(?:universally|conclusively)|always\s+outperforms|never\s+fails|guarantees\s+for\s+all|universally\s+superior)\b",
    re.IGNORECASE,
)
_DRAFT_TABLE_CELL_RE = re.compile(
    r"(?:\b(?:TBD|TODO|XXX|FIXME)\b|\?\?|\[(?:Placeholder|insert\b)|^[A-Za-z0-9 _-]{2,20}\?$)",
    re.IGNORECASE,
)


def _pick_safe_font(env_caps: Optional[Dict[str, Any]], language: str = "en", prefer_serif: bool = False) -> str:
    installed = set((env_caps or {}).get("installed_fonts", []))
    if language == "zh":
        preferred = [
            "Noto Sans CJK SC",
            "Noto Sans SC",
            "WenQuanYi Micro Hei",
            "Droid Sans Fallback",
            "AR PL UMing CN",
            "DejaVu Sans",
        ]
    elif prefer_serif:
        preferred = [
            "DejaVu Serif",
            "Liberation Serif",
            "Caladea",
            "Noto Serif",
            "DejaVu Sans",
        ]
    else:
        preferred = [
            "Carlito",
            "Liberation Sans",
            "DejaVu Sans",
            "Noto Sans",
            "FreeSans",
        ]
    for f in preferred:
        if f in installed:
            return f
    return "DejaVu Serif" if prefer_serif else "DejaVu Sans"


_GENERIC_MS_FONTS = {"arial", "calibri", "times new roman", "helvetica", "cambria"}
_SERIF_HINTS = ("serif", "times", "cambria", "georgia", "garamond", "palatino", "book", "minion", "roman", "caladea", "tinos")


def _detect_task_min_font_pt(case_profile: Optional[Dict[str, Any]]) -> float:
    """Detect any explicit minimum font size stated in task.md (e.g., '>= 14pt', 'at least 16 pt')."""
    txt = (case_profile or {}).get("task_md_excerpt") or ""
    if not txt:
        return MIN_BODY_PT
    pats = [
        r"(?:>=|≥|at\s+least|min(?:imum)?(?:\s+font(?:\s+size)?)?|no\s+smaller\s+than)\s*(\d{2})(?:\.\d+)?\s*(?:pt|point)",
        r"(?:字号|字体)(?:不小于|至少|>=|≥)\s*(\d{2})",
    ]
    found: List[float] = []
    for pat in pats:
        for m in re.finditer(pat, txt, re.IGNORECASE):
            val = float(m.group(1))
            if 12.0 <= val <= 20.0:
                found.append(val)
    return max(MIN_BODY_PT, max(found)) if found else MIN_BODY_PT


def _resolve_template_font(
    prs: Any,
    template_path: Optional[Path],
    env_caps: Optional[Dict[str, Any]],
    language: str = "en",
) -> Tuple[str, Dict[str, Any]]:
    """Inspect template theme major/minor fonts without hardcoding Linux fallbacks into editable PPTX runs.

    Returns (preview_fallback_font, font_mapping). In template modes, editable PPTX placeholders leave
    run.font.name = None (inheriting theme major/minor) and standalone shapes use '+mn-lt' so PowerPoint
    preserves template typography verbatim while LibreOffice uses installed fallback fonts disclosed in
    render_record.json and result.json -> uncertainty.
    """
    installed_list = (env_caps or {}).get("installed_fonts") or []
    installed_map = {f.strip().lower(): f.strip() for f in installed_list if f and f.strip()}

    major_font: Optional[str] = None
    minor_font: Optional[str] = None
    seen_fonts: List[str] = []

    # 1. Inspect primary theme1.xml majorFont / minorFont first
    if template_path and template_path.is_file():
        try:
            with zipfile.ZipFile(template_path, "r") as zf:
                theme_names = sorted(n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
                for name in theme_names[:1]:
                    xml_t = zf.read(name).decode("utf-8", errors="ignore")
                    m_maj = re.search(r"<a:majorFont>.*?<a:latin[^>]*\btypeface=\"([^\"]+)\"", xml_t, re.DOTALL)
                    m_min = re.search(r"<a:minorFont>.*?<a:latin[^>]*\btypeface=\"([^\"]+)\"", xml_t, re.DOTALL)
                    if m_maj and not m_maj.group(1).startswith("+"):
                        major_font = m_maj.group(1).strip()
                    if m_min and not m_min.group(1).startswith("+"):
                        minor_font = m_min.group(1).strip()
                    for fn in (major_font, minor_font):
                        if fn and fn not in seen_fonts:
                            seen_fonts.append(fn)
        except Exception:
            pass

    # 2. Inspect master / layout / slide runs as secondary hints
    for container in [prs.slide_master] + list(prs.slide_layouts)[:6] + list(prs.slides)[:4]:
        try:
            for sh in container.shapes:
                if sh.has_text_frame:
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            fn = (r.font.name or "").strip()
                            if fn and not fn.startswith("+") and fn not in seen_fonts:
                                seen_fonts.append(fn)
        except Exception:
            pass

    declared_primary = minor_font or major_font or (seen_fonts[0] if seen_fonts else None)
    missing_theme_fonts = [
        f for f in [major_font, minor_font] if f and f.lower() not in installed_map
    ]
    missing_theme_fonts = list(dict.fromkeys(missing_theme_fonts))

    if declared_primary and declared_primary.lower() in installed_map:
        preview_font = installed_map[declared_primary.lower()]
    else:
        prefer_serif = bool(declared_primary and any(h in declared_primary.lower() for h in _SERIF_HINTS))
        preview_font = _pick_safe_font(env_caps, language=language, prefer_serif=prefer_serif)

    return preview_font, {
        "major_font": major_font,
        "minor_font": minor_font,
        "declared": declared_primary or "(builtin)",
        "resolved": preview_font,
        "pptx_strategy": "inherit_theme_fonts" if (major_font or minor_font) else "builtin_safe_font",
        "substituted": bool(missing_theme_fonts),
        "missing_theme_fonts": missing_theme_fonts,
        "template_fonts_seen": seen_fonts[:8],
    }


# --- Inline scientific math & symbol formatter ---

_LATEX_SYMBOLS = {
    r"\alpha": "α", r"\beta": "β", r"\gamma": "γ", r"\delta": "δ", r"\epsilon": "ε",
    r"\varepsilon": "ε", r"\zeta": "ζ", r"\eta": "η", r"\theta": "θ", r"\vartheta": "θ",
    r"\iota": "ι", r"\kappa": "κ", r"\lambda": "λ", r"\mu": "μ", r"\nu": "ν",
    r"\xi": "ξ", r"\pi": "π", r"\rho": "ρ", r"\sigma": "σ", r"\tau": "τ",
    r"\upsilon": "υ", r"\phi": "φ", r"\varphi": "φ", r"\chi": "χ", r"\psi": "ψ",
    r"\omega": "ω", r"\Gamma": "Γ", r"\Delta": "Δ", r"\Theta": "Θ", r"\Lambda": "Λ",
    r"\Xi": "Ξ", r"\Pi": "Π", r"\Sigma": "Σ", r"\Phi": "Φ", r"\Psi": "Ψ", r"\Omega": "Ω",
    r"\pm": "±", r"\mp": "∓", r"\times": "×", r"\cdot": "·", r"\le": "≤", r"\leq": "≤",
    r"\ge": "≥", r"\geq": "≥", r"\neq": "≠", r"\ne": "≠", r"\approx": "≈", r"\sim": "∼",
    r"\equiv": "≡", r"\to": "→", r"\rightarrow": "→", r"\leftarrow": "←",
    r"\Rightarrow": "⇒", r"\Leftrightarrow": "⇔", r"\iff": "⇔", r"\implies": "⇒", r"\mapsto": "↦",
    r"\infty": "∞", r"\partial": "∂", r"\nabla": "∇", r"\sum": "∑", r"\prod": "∏", r"\int": "∫",
    r"\propto": "∝", r"\in": "∈", r"\notin": "∉", r"\subset": "⊂", r"\subseteq": "⊆", r"\supseteq": "⊇",
    r"\cup": "∪", r"\cap": "∩", r"\forall": "∀", r"\exists": "∃", r"\ell": "ℓ", r"\circ": "∘",
    r"\star": "∗", r"\dagger": "†", r"\ll": "≪", r"\gg": "≫", r"\mid": "|", r"\setminus": "∖",
    r"\langle": "⟨", r"\rangle": "⟩", r"\lceil": "⌈", r"\rceil": "⌉", r"\lfloor": "⌊", r"\rfloor": "⌋",
    r"\inf": "inf", r"\sup": "sup", r"\min": "min", r"\max": "max", r"\lim": "lim",
    r"\limsup": "lim sup", r"\liminf": "lim inf", r"\arg": "arg", r"\log": "log", r"\ln": "ln",
    r"\exp": "exp", r"\sin": "sin", r"\cos": "cos", r"\tan": "tan", r"\det": "det", r"\Tr": "Tr", r"\Pr": "Pr",
}
_LATEX_CMD_RE = re.compile(
    r"\\(?:mathbb\{([A-Z])\}|(" + "|".join(k[1:] for k in sorted(_LATEX_SYMBOLS.keys(), key=len, reverse=True)) + r"))(?![A-Za-z])"
)
_BB_MAP = {"E": "𝔼", "R": "ℝ", "N": "ℕ", "Z": "ℤ", "P": "ℙ", "Q": "ℚ", "C": "ℂ"}
_SKIP_SPAN_RE = re.compile(
    r"https?://\S+|(?<![A-Za-z0-9α-ωΑ-Ω)])(?:\.{1,2}/|(?:work|output|input|dev|app|scripts|extracted_figures|previews)/|/(?:app|input|output|tmp|work|var|usr|etc|opt|home|root|share)/)[A-Za-z0-9_./-]+|\b[A-Za-z0-9_.-]+\.(?:png|jpg|jpeg|pdf|pptx|json|csv|py|md|yaml|yml|tex|txt)\b",
    re.IGNORECASE,
)
_MATH_WORD_BASES = {
    "pi", "kappa", "alpha", "beta", "gamma", "delta", "theta", "sigma", "lambda",
    "omega", "tau", "phi", "psi", "mu", "nu", "xi", "rho", "eta", "chi", "KL",
}
_NBSP_UNIT_RE = re.compile(
    r"(\d)\s+((?:m|cm|mm|μm|µm|nm|km|s|ms|μs|µs|ns|ps|Hz|kHz|MHz|GHz|M|mM|μM|µM|nM|Gy|kGy|mGy|eV|keV|MeV|GeV|K|°C|Pa|kPa|MPa|GPa|W|mW|kW|V|mV|A|mA|g|mg|kg|mol|L|mL|μL|µL)\b)"
)
_NBSP_COMPOUND_UNIT_RE = re.compile(
    r"\b(m|cm|mm|Gy|M|mol|g|kg|J|kJ|W|L|mL)\s+(s(?:\^[-−]?\d+|⁻¹|⁻²)|ns(?:\^[-−]?\d+|⁻¹)|min(?:\^[-−]?\d+|⁻¹)|m(?:\^[-−]?\d+|⁻²|⁻³)|cm(?:\^[-−]?\d+|⁻²|⁻³)|L(?:\^[-−]?\d+|⁻¹)|mol(?:\^[-−]?\d+|⁻¹)|K(?:\^[-−]?\d+|⁻¹))"
)


_SUP_DIGITS_TRANS = str.maketrans("0123456789+-", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻")


def _normalize_latex_and_units(text: str) -> str:
    """Convert common LaTeX symbol commands to Unicode and protect compound units with NBSP."""
    if not text:
        return ""
    # Fix mixed superscript/ASCII exponents like "10⁻¹0" -> "10⁻¹⁰" or "10⁻³0" -> "10⁻³⁰"
    text = re.sub(r"(10[⁻⁺][⁰¹²³⁴⁵⁶⁷⁸⁹]*)(\d{1,2})\b", lambda m: m.group(1) + m.group(2).translate(_SUP_DIGITS_TRANS), text)

    def _rep_cmd(m: re.Match) -> str:
        if m.group(1):
            return _BB_MAP.get(m.group(1), m.group(1))
        cmd = "\\" + m.group(2)
        return _LATEX_SYMBOLS.get(cmd, m.group(0))

    out = _LATEX_CMD_RE.sub(_rep_cmd, text)
    # Convert LaTeX norm bars, wrappers, fractions, and sizing directives WITHOUT dropping any math term
    out = out.replace(r"\|", "‖")
    out = re.sub(r"\\(?:left|right|big|Big|bigg|Bigg|displaystyle)\b", "", out)
    out = re.sub(r"\\(?:quad|qquad|,|;|!)", " ", out)
    # Unwrap \mathrm{...}, \text{...}, \mathbf{...}, \mathcal{...}, \operatorname{...}
    for _ in range(3):
        out_next = re.sub(
            r"\\(?:mathrm|text|textbf|textit|mathbf|boldsymbol|mathcal|operatorname|overline|underline)\s*\{([^{}]*)\}",
            r"\1",
            out,
        )
        out_next = re.sub(r"\\(?:hat|bar|tilde|vec)\s*\{([^{}]*)\}", r"\1", out_next)
        out_next = re.sub(r"\\frac\s*\{([^{}]*)\}\s*\{([^{}]*)\}", lambda m: f"{m.group(1)}/{m.group(2)}" if (len(m.group(1)) <= 4 and len(m.group(2)) <= 4 and " " not in m.group(1) and " " not in m.group(2)) else f"({m.group(1)})/({m.group(2)})", out_next)
        if out_next == out:
            break
        out = out_next
    # Strip inline $...$ wrappers around short math snippets (without touching currency like $100)
    out = re.sub(r"\$([^$\n]{1,60}[_^α-ωΑ-Ω\\][^$\n]{0,60})\$", r"\1", out)
    # Insert NBSP inside compound units so lines don't split '500 m s⁻¹' awkwardly
    out = _NBSP_COMPOUND_UNIT_RE.sub("\\1\u00A0\\2", out)
    out = _NBSP_UNIT_RE.sub("\\1\u00A0\\2", out)
    out = re.sub(r"\bk_B\s+T\b", "k_B\u00A0T", out)
    out = re.sub(r"\bk_\{B\}\s+T\b", "k_{B}\u00A0T", out)
    return out


_SUB_DIGIT_TRANS = str.maketrans("0123456789", "₀₁₂₃₄₅₆₇₈₉")


def _format_script_inner(s: str, is_sub: bool = False) -> str:
    """Clean minus signs, nested Greek/Unicode subscripts, and chemical formula digits inside a sub/superscript span."""
    s = s.strip()
    if s.startswith("-"):
        s = "−" + s[1:]
    s = re.sub(r"(?<=[(\s/,=])-", "−", s)
    # Flatten any nested _{...} or _X (including Greek/Unicode subscripts) so zero raw '_' leaks inside equation cards!
    s = re.sub(r"[_^]\{([^}]+)\}", r"\1", s)
    s = re.sub(r"(?<=[A-Za-zα-ωΑ-Ωϕϵϑϰϱℓ])_([A-Za-z0-9α-ωΑ-Ωϕϵϑϰϱℓ∞]{1,4})", r"\1", s)
    # Convert embedded chemical digits inside subscripts (e.g. X_{A2B} -> 'A₂B')
    if is_sub:
        s = re.sub(
            r"\b((?:H|O|N|C|S|P|Cl|Fe|Li|Na|Mg|Al|Si|Ti|Mn|Co|Ni|Cu|Zn|Mo|Nb|W)\d+(?:[A-Z][a-z]?\d*)*)\b",
            lambda m: re.sub(r"\d+", lambda dm: dm.group(0).translate(_SUB_DIGIT_TRANS), m.group(1)),
            s,
        )
    return s


def _parse_math_runs_segment(seg: str) -> List[Tuple[str, str]]:
    """Parse a non-URL/non-path text segment into (text, 'normal'|'sub'|'sup') runs.

    Guarantees:
      - Negative subscripts (e.g. x_{-1}, x_-1) stay subscript (never superscript inverse)
      - Simultaneous super/subscripts render as native DrawingML sub/sup runs
      - Parenthesized exponents (e.g. e^(-x)) and compound units render cleanly
      - snake_case identifiers like slide_plan or max_slides are left untouched.
    """
    # Normalize Unicode superscript minus before a plain letter/digit (e.g. "e⁻E" -> "e^{-E}", "e⁻L" -> "e^{-L}")
    seg = re.sub(r"(?<=[eE0-9])⁻([A-Za-z][A-Za-z0-9]?)(?![A-Za-z0-9_])", r"^{-\1}", seg)
    runs: List[Tuple[str, str]] = []
    n = len(seg)
    i = 0
    buf: List[str] = []

    def _flush() -> None:
        if buf:
            runs.append(("".join(buf), "normal"))
            buf.clear()

    def _can_take_unbraced_sub(pos: int) -> bool:
        """Check whether seg[pos] == '_' follows a math base rather than a snake_case word."""
        if pos <= 0:
            return False
        prev_ch = seg[pos - 1]
        if prev_ch in ")]}'\"′*†•·⁻⁺⁰¹²³⁴⁵⁶⁷⁸⁹∑∏∫":
            return True
        # Immediately after another parsed script run or short chemical fragment
        if runs and runs[-1][1] in ("sup", "sub") and len(buf) <= 2:
            return True
        if not (prev_ch.isalnum() or prev_ch in "αβγδεζηθικλμνξπρστυφχψωϕϵϑϰϱΓΔΘΛΞΠΣΦΨΩℓ∞∇∂"):
            return False
        # Walk backwards across contiguous letters/digits
        j = pos - 1
        while j >= 0 and (seg[j].isalnum() or seg[j] in "αβγδεζηθικλμνξπρστυφχψωϕϵϑϰϱΓΔΘΛΞΠΣΦΨΩℓ∞_"):
            j -= 1
        base = seg[j + 1 : pos]
        if "_" in base:
            # Already inside a multi-underscore snake_case token unless preceded by a math script
            return False
        # Chemical formulas / compound identifiers with numeric subscript (e.g. AB_2, XY_3)
        if base and base[0].isupper() and pos + 1 < n and seg[pos + 1].isdigit():
            return True
        if prev_ch.isdigit():
            return False
        if len(base) <= 2:
            return True
        if base.lower() in _MATH_WORD_BASES or base in _MATH_WORD_BASES or base.lower() in {"max", "min", "inf", "sup", "arg", "lim"}:
            return True
        return False

    while i < n:
        ch = seg[i]
        if ch in ("_", "^") and i + 1 < n:
            is_sub = ch == "_"
            nxt = seg[i + 1]

            # Case 1: Braced _{...} or ^{...}
            if nxt == "{":
                depth = 1
                k = i + 2
                while k < n and depth > 0:
                    if seg[k] == "{":
                        depth += 1
                    elif seg[k] == "}":
                        depth -= 1
                    k += 1
                if depth == 0 and k - 1 > i + 2:
                    inner = seg[i + 2 : k - 1]
                    _flush()
                    runs.append((_format_script_inner(inner, is_sub=is_sub), "sub" if is_sub else "sup"))
                    i = k
                    continue

            # Case 2: Parenthesized superscript e^(-E) or e^(-E/k_B T)
            if (not is_sub) and nxt == "(":
                depth = 1
                k = i + 2
                while k < n and depth > 0 and (k - i) <= 28:
                    if seg[k] == "(":
                        depth += 1
                    elif seg[k] == ")":
                        depth -= 1
                    k += 1
                if depth == 0 and k - 1 > i + 2:
                    inner = seg[i + 2 : k - 1]
                    _flush()
                    runs.append((_format_script_inner(inner, is_sub=False), "sup"))
                    i = k
                    continue

            # Case 3: Unbraced superscript ^-1, ^-E, ^4, ^D, ^-, ^+, ^*, ^‡, ∇^2
            if not is_sub and i > 0 and (seg[i - 1].isalnum() or seg[i - 1] in ")]αβγδεζηθικλμνξπρστυφχψωϕϵϑϰϱΓΔΘΛΞΠΣΦΨΩℓ°∇∂" or (not buf and runs)):
                m_sup = re.match(r"([+-−]?\d+(?:\.\d+)?[A-Za-z]?|[+-−]?[A-Za-zα-ωΑ-Ωϕϵϑϰϱℓ∞](?![A-Za-z0-9])|[+-−]|[*†‡])", seg[i + 1 :])
                if m_sup:
                    token = m_sup.group(1)
                    _flush()
                    runs.append((_format_script_inner(token, is_sub=False), "sup"))
                    i += 1 + len(token)
                    continue

            # Case 4: Unbraced subscript (e.g. x_i, k_B, y_-1, A_2B)
            if is_sub and _can_take_unbraced_sub(i):
                m_sub = re.match(
                    r"([+-−]?\d+(?![a-z0-9_])|[A-Za-z0-9α-ωΑ-Ωϕϵϑϰϱℓ∞]{1,6}(?:[+-])?(?![A-Za-z0-9_])|[+*\-](?![A-Za-z0-9_]))",
                    seg[i + 1 :],
                )
                if m_sub:
                    token = m_sub.group(1)
                    # Guard against snake_case English words like max_slides or a_very
                    j_b = i - 1
                    while j_b >= 0 and seg[j_b].isalpha():
                        j_b -= 1
                    word_base = seg[j_b + 1 : i].lower()
                    if word_base in {"max", "min", "inf", "sup", "arg", "lim"} and len(token) > 3:
                        pass
                    elif i >= 1 and seg[i - 1] in "aA" and token.lower() in {"the", "and", "for", "with", "from", "that", "this", "very"}:
                        pass
                    else:
                        _flush()
                        runs.append((_format_script_inner(token, is_sub=True), "sub"))
                        i += 1 + len(token)
                        continue

        buf.append(ch)
        i += 1

    _flush()
    # Merge adjacent runs of identical mode
    merged: List[Tuple[str, str]] = []
    for txt, mode in runs:
        if not txt:
            continue
        if merged and merged[-1][1] == mode:
            merged[-1] = (merged[-1][0] + txt, mode)
        else:
            merged.append((txt, mode))
    return merged or [(seg, "normal")]


def _parse_math_runs(text: str) -> List[Tuple[str, str]]:
    """Normalize LaTeX symbols/units and split text into native normal/sub/sup runs while skipping URLs & file paths."""
    if not text:
        return []
    norm = _normalize_latex_and_units(text)
    out: List[Tuple[str, str]] = []
    pos = 0
    for m in _SKIP_SPAN_RE.finditer(norm):
        if m.start() > pos:
            out.extend(_parse_math_runs_segment(norm[pos : m.start()]))
        out.append((m.group(0), "normal"))
        pos = m.end()
    if pos < len(norm):
        out.extend(_parse_math_runs_segment(norm[pos:]))
    # Merge adjacent normal runs
    merged: List[Tuple[str, str]] = []
    for txt, mode in out:
        if not txt:
            continue
        if merged and merged[-1][1] == mode:
            merged[-1] = (merged[-1][0] + txt, mode)
        else:
            merged.append((txt, mode))
    return merged


def _set_run_baseline(run: Any, mode: str) -> None:
    """Set DrawingML <a:rPr baseline='...'/> for native PowerPoint & LibreOffice subscript/superscript."""
    rPr = run._r.get_or_add_rPr()
    if mode == "sub":
        rPr.set("baseline", "-25000")
    elif mode == "sup":
        rPr.set("baseline", "30000")
    elif "baseline" in rPr.attrib:
        del rPr.attrib["baseline"]


# Generic active-font cmap context (populated in build_pptx_deck from the resolved theme/host font)
_ACTIVE_FONT_CMAP_CONTEXT: Dict[str, Any] = {
    "regular_cmap": None,
    "bold_cmap": None,
    "prefer_serif": False,
    "installed_fonts": None,
}


def _split_runs_by_glyph_coverage(
    chunk: str,
    base_font: Optional[str],
    is_bold: bool,
) -> List[Tuple[str, Optional[str]]]:
    """Split `chunk` by real font cmap coverage: keep theme font for covered glyphs, route missing glyphs to fallback chain."""
    if not chunk:
        return [("", base_font)]
    ctx = _ACTIVE_FONT_CMAP_CONTEXT
    # Resolve cmap for explicit run font if given (ignoring '+mn-lt'/'mj-lt' theme tokens), else active theme cmap
    if base_font and not base_font.startswith("+"):
        cmap = get_font_cmap(base_font, bold=is_bold) or get_font_cmap(base_font, bold=False)
    else:
        cmap = ctx.get("bold_cmap") if is_bold else ctx.get("regular_cmap")
        if cmap is None:
            cmap = ctx.get("regular_cmap")
    if cmap is None:
        return [(chunk, base_font)]

    out: List[Tuple[str, Optional[str]]] = []
    cur_font: Optional[str] = base_font
    buf: List[str] = []
    for ch in chunk:
        cp = ord(ch)
        if ch.isspace() or cp < 0x20 or cp in cmap:
            target_f = base_font
        else:
            fb = find_fallback_font_for_char(
                ch,
                prefer_serif=bool(ctx.get("prefer_serif")),
                bold=is_bold,
                installed_fonts=ctx.get("installed_fonts"),
            )
            target_f = fb if fb else base_font
        if target_f != cur_font and buf:
            out.append(("".join(buf), cur_font))
            buf.clear()
        cur_font = target_f
        buf.append(ch)
    if buf:
        out.append(("".join(buf), cur_font))
    return out or [(chunk, base_font)]


def _write_math_runs_to_paragraph(
    p: Any,
    text: str,
    font_pt: float,
    font_name: Optional[str],
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_rgb: Optional[Tuple[int, int, int]] = None,
    captured_style: Optional[Dict[str, Any]] = None,
) -> None:
    """Replace all runs in paragraph `p` with math-formatted normal/sub/sup runs.

    Uses generic TrueType/OpenType cmap glyph-coverage inspection so ONLY glyphs missing from
    the active theme/host font are routed to the installed fallback font chain, while all
    covered prose preserves pure template theme font inheritance.
    """
    from pptx.dml.color import RGBColor
    from pptx.util import Pt

    for old_r in list(p.runs):
        old_r._r.getparent().remove(old_r._r)

    parsed = _parse_math_runs(text)
    if not parsed:
        parsed = [("", "normal")]

    style = captured_style or {}
    eff_bold = bool(bold) if bold is not None else bool(style.get("bold"))

    expanded: List[Tuple[str, str, Optional[str]]] = []
    for chunk, mode in parsed:
        for sub_txt, sub_font in _split_runs_by_glyph_coverage(chunk, font_name, eff_bold):
            expanded.append((sub_txt, mode, sub_font))
    for chunk, mode, run_font in expanded:
        r = p.add_run()
        r.text = chunk
        if style:
            _apply_captured_style(
                r,
                style,
                override_pt=font_pt,
                force_bold=bold,
                font_override=run_font,
            )
            if italic is not None:
                r.font.italic = italic
            if color_rgb is not None:
                r.font.color.rgb = RGBColor(*color_rgb)
        else:
            r.font.size = Pt(font_pt)
            if bold is not None:
                r.font.bold = bold
            if italic is not None:
                r.font.italic = italic
            if run_font:
                r.font.name = run_font
            if color_rgb is not None:
                r.font.color.rgb = RGBColor(*color_rgb)
        if mode in ("sub", "sup"):
            _set_run_baseline(r, mode)


_ABBREV_DOT_RE = re.compile(
    r"(?:\b(?:Sec|Secs|pp|p|vs|Fig|Figs|Eq|Eqs|Tab|Tabs|Ref|Refs|al|e\.g|i\.e|No|Vol|Dr|Prof|approx|ca|cf|viz|Ch|App))$",
    re.IGNORECASE,
)


def _concise_caption(text: str, max_chars: int = 160) -> str:
    """Shorten overly long captions at a complete sentence/clause boundary (NEVER appends ellipsis or breaks parens)."""
    t = re.sub(r"\s+", " ", (text or "").strip())
    if len(t) <= max_chars:
        return t
    return trim_complete_text(t, max_chars=max_chars)


def _format_notes(notes_obj: Any) -> str:
    if isinstance(notes_obj, str):
        return notes_obj.strip()
    if not isinstance(notes_obj, dict):
        return ""
    parts: List[str] = []
    if notes_obj.get("transition"):
        parts.append(f"[Transition] {notes_obj['transition'].strip()}")
    if notes_obj.get("emphasis"):
        parts.append(f"[Key Emphasis] {notes_obj['emphasis'].strip()}")
    if notes_obj.get("qa_backup"):
        parts.append(f"[Q&A Backup] {notes_obj['qa_backup'].strip()}")
    if notes_obj.get("timing_seconds"):
        parts.append(f"[Target Timing] ~{notes_obj['timing_seconds']}s")
    return "\n\n".join(parts)


def _compact_locator(loc: str) -> str:
    """Compact verbose academic prefixes so multi-locator Source: footers fit all primary slide references."""
    s = re.sub(r"\s+", " ", (loc or "").strip())
    s = re.sub(r"\bSections?\s+", "Sec. ", s)
    s = re.sub(r"\bTheorems?\s+", "Thm. ", s)
    s = re.sub(r"\bPropositions?\s+", "Prop. ", s)
    s = re.sub(r"\bCorollar(?:y|ies)\s+", "Cor. ", s)
    s = re.sub(r"\bFigures?\s+", "Fig. ", s)
    s = re.sub(r"\bEquations?\s+", "Eq. ", s)
    return s


def _format_evidence_footer(slide_spec: Dict[str, Any], max_chars: int = 108) -> str:
    """Build Source: footer strictly by whole |-separated locator tokens, preserving all primary refs & pages."""
    ev_list = slide_spec.get("evidence") or []
    locators: List[str] = []
    for ev in ev_list:
        loc = re.sub(r"\s+", " ", (ev.get("locator") or "").strip())
        if not loc:
            bits = [b for b in [ev.get("section"), ev.get("ref_id"), f"p. {ev['page']}" if ev.get("page") else None] if b]
            loc = ", ".join(bits)
        if loc and loc not in locators:
            locators.append(loc)
    # Also ensure visual.ref_id is represented if somehow omitted from evidence[] locators
    vis = slide_spec.get("visual") or {}
    vref = (vis.get("ref_id") or "").strip()
    if vref and not any(vref.lower() in l.lower() for l in locators):
        vcap = vis.get("caption") or ""
        pm = re.search(r"\(p\.\s*(\d+)\)", vcap)
        locators.insert(0, f"{vref}, p. {pm.group(1)}" if pm else vref)
    if not locators:
        return ""
    # Try verbatim locators first; if >1 locator exists and 2nd wouldn't fit, switch to compact prefixes so multi-locators survive!
    def _pack(cands: List[str]) -> List[str]:
        res: List[str] = []
        cur = len("Source: ")
        for c in cands[:4]:
            sep = 3 if res else 0
            if cur + sep + len(c) <= max_chars:
                res.append(c)
                cur += sep + len(c)
            elif not res:
                res.append(_concise_caption(c, max_chars=max(24, max_chars - len("Source: "))))
                break
        return res

    chosen = _pack(locators)
    if len(locators) > len(chosen):
        comp_chosen = _pack([_compact_locator(l) for l in locators])
        if len(comp_chosen) > len(chosen):
            chosen = comp_chosen
    return "Source: " + " | ".join(chosen)


def _build_requirements_coverage(
    slides: List[Dict[str, Any]],
    deck_meta: Dict[str, Any],
    case_profile: Optional[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    """Build 'task.md / case.json requirement -> actual slide numbers' checklist."""
    task_reqs = (case_profile or {}).get("task_requirements") or []
    explicit_maps = deck_meta.get("requirement_mappings") or []
    explicit_by_id = {m.get("req_id"): m for m in explicit_maps if isinstance(m, dict) and m.get("req_id")}
    explicit_by_text = [m for m in explicit_maps if isinstance(m, dict)]

    # Index slide texts & IDs
    slide_id_to_num = {sl.get("slide_id", f"S{i:02d}"): i for i, sl in enumerate(slides, start=1)}
    slide_blobs: List[Tuple[int, str, str]] = []
    for i, sl in enumerate(slides, start=1):
        sid = sl.get("slide_id", f"S{i:02d}")
        parts = [
            sl.get("title", ""),
            sl.get("claim", ""),
            " ".join(sl.get("bullets") or []),
            " ".join(sl.get("right_column_bullets") or []),
            (sl.get("visual") or {}).get("ref_id") or "",
            (sl.get("visual") or {}).get("caption") or "",
            " ".join(e.get("locator", "") + " " + (e.get("ref_id") or "") for e in (sl.get("evidence") or [])),
            _format_notes(sl.get("notes")),
        ]
        slide_blobs.append((i, sid, " ".join(parts).lower()))

    coverage: List[Dict[str, Any]] = []
    constraints = (case_profile or {}).get("constraints") or {}
    max_slides = constraints.get("max_slides")

    def _tok(s: str) -> set:
        return {w for w in re.findall(r"[a-z0-9]{3,}", s.lower()) if w not in {"the", "and", "for", "with", "from", "that", "this", "into", "must", "use", "are", "all", "via"}}

    for req in task_reqs:
        rid = req.get("req_id", "")
        cat = req.get("category", "narrative_point")
        rtxt = req.get("requirement", "")

        # 1. Check explicit agent mapping by req_id
        em = explicit_by_id.get(rid)
        if not em and explicit_by_text:
            rtoks = _tok(rtxt)
            best_m = None
            best_ov = 0.0
            for cand in explicit_by_text:
                ctoks = _tok(cand.get("requirement", ""))
                if rtoks and ctoks:
                    ov = len(rtoks & ctoks) / max(1, min(len(rtoks), len(ctoks)))
                    if ov > best_ov and ov >= 0.45:
                        best_ov = ov
                        best_m = cand
            em = best_m

        if em:
            sids = em.get("covered_by_slides") or []
            snums = [slide_id_to_num[s] for s in sids if s in slide_id_to_num]
            coverage.append(
                {
                    "req_id": rid,
                    "category": cat,
                    "requirement": rtxt,
                    "covered_by_slide_ids": sids,
                    "covered_by_slide_numbers": snums,
                    "status": em.get("status", "covered" if sids else "partial"),
                    "source": "slide_plan_mapping",
                    "note": em.get("note", ""),
                }
            )
            continue

        # 2. Automatic constraint / keyword coverage verification
        if cat == "slide_limit":
            ok = (max_slides is None) or (len(slides) <= max_slides)
            coverage.append(
                {
                    "req_id": rid,
                    "category": cat,
                    "requirement": rtxt,
                    "covered_by_slide_ids": [sl.get("slide_id", f"S{i:02d}") for i, sl in enumerate(slides, 1)],
                    "covered_by_slide_numbers": list(range(1, len(slides) + 1)),
                    "status": "covered" if ok else "not_met",
                    "source": "auto_constraint",
                    "note": f"Built {len(slides)} slides (limit={max_slides}).",
                }
            )
        elif cat in ("audience", "duration", "template", "starting_deck", "uncertainty_rules"):
            coverage.append(
                {
                    "req_id": rid,
                    "category": cat,
                    "requirement": rtxt,
                    "covered_by_slide_ids": ["deck_level"],
                    "covered_by_slide_numbers": list(range(1, len(slides) + 1)),
                    "status": "covered",
                    "source": "auto_constraint",
                    "note": f"Applied at deck level (audience={deck_meta.get('audience')}, duration={deck_meta.get('duration_minutes')}m).",
                }
            )
        else:
            # Narrative requirement: match tokens + figure/table refs against slides
            rtoks = _tok(rtxt)
            matched_ids: List[str] = []
            matched_nums: List[int] = []
            for snum, sid, blob in slide_blobs:
                if not rtoks:
                    continue
                hits = sum(1 for t in rtoks if t in blob)
                if hits >= max(2, int(len(rtoks) * 0.25)):
                    matched_ids.append(sid)
                    matched_nums.append(snum)
            coverage.append(
                {
                    "req_id": rid,
                    "category": cat,
                    "requirement": rtxt,
                    "covered_by_slide_ids": matched_ids,
                    "covered_by_slide_numbers": matched_nums,
                    "status": "covered" if matched_ids else "unmapped",
                    "source": "auto_keyword_match",
                    "note": "" if matched_ids else "Verify manually or add explicit deck_meta.requirement_mappings.",
                }
            )

    # Also append any extra explicit mappings not matched to task_reqs
    seen_rids = {c["req_id"] for c in coverage if c.get("req_id")}
    for em in explicit_by_text:
        rid = em.get("req_id", "")
        if rid and rid in seen_rids:
            continue
        if any(em.get("requirement", "").strip().lower() == c["requirement"].strip().lower() for c in coverage):
            continue
        sids = em.get("covered_by_slides") or []
        snums = [slide_id_to_num[s] for s in sids if s in slide_id_to_num]
        coverage.append(
            {
                "req_id": rid or f"M{len(coverage) + 1:02d}",
                "category": "explicit_mapping",
                "requirement": em.get("requirement", ""),
                "covered_by_slide_ids": sids,
                "covered_by_slide_numbers": snums,
                "status": em.get("status", "covered" if sids else "partial"),
                "source": "slide_plan_mapping",
                "note": em.get("note", ""),
            }
        )
    return coverage


def _expand_pages_from_locators(ev_list: List[Dict[str, Any]]) -> List[int]:
    """Collect integer pages from evidence[].page AND expand ranges in evidence[].locator (e.g. 'pp. 8–9', 'p. 10, 14')."""
    pages_set = {int(e["page"]) for e in ev_list if e.get("page") is not None}
    for e in ev_list:
        loc = str(e.get("locator") or "")
        for m in re.finditer(r"\bpp?\.\s*(\d{1,3})\s*[-–—]\s*(\d{1,3})\b", loc, re.IGNORECASE):
            a, b = int(m.group(1)), int(m.group(2))
            if 1 <= a <= b <= 200 and (b - a) <= 15:
                pages_set.update(range(a, b + 1))
        for m in re.finditer(r"\bpp?\.\s*(\d{1,3})(?:\s*,\s*(\d{1,3}))+", loc, re.IGNORECASE):
            for num in re.findall(r"\d{1,3}", m.group(0)):
                n_val = int(num)
                if 1 <= n_val <= 200:
                    pages_set.add(n_val)
    return sorted(pages_set)


def _export_evidence_maps(
    slides: List[Dict[str, Any]],
    output_dir: Path,
    deck_meta: Dict[str, Any],
    case_profile: Optional[Dict[str, Any]] = None,
    slide_logs: Optional[List[Dict[str, Any]]] = None,
) -> Tuple[Path, Path, List[Dict[str, Any]]]:
    logs_by_idx = {int(sl.get("slide_number", i + 1)): sl for i, sl in enumerate(slide_logs or [])}
    rows: List[Dict[str, Any]] = []
    for idx, sl in enumerate(slides, start=1):
        vis = sl.get("visual") or {}
        slog = logs_by_idx.get(idx) or {}
        ev_list = sl.get("evidence") or []
        pages = _expand_pages_from_locators(ev_list)
        ref_ids = [e["ref_id"] for e in ev_list if e.get("ref_id")]
        locators = [e.get("locator", "") for e in ev_list if e.get("locator")]
        quotes = [e.get("quote", "") for e in ev_list if e.get("quote")]
        attributions = sorted({e.get("attribution", "this_paper") for e in ev_list})
        # Sync visual_kind with actual built slide shapes so evidence_map never falsely claims an unrendered visual
        actual_vkind = vis.get("kind", "none")
        if slog:
            if actual_vkind == "figure" and not slog.get("has_image"):
                actual_vkind = "none"
            elif actual_vkind == "table" and not slog.get("has_table"):
                actual_vkind = "none"
        rows.append(
            {
                "slide_number": idx,
                "slide_id": sl.get("slide_id", f"S{idx:02d}"),
                "role": sl.get("role", ""),
                "title": sl.get("title", ""),
                "claim": sl.get("claim", ""),
                "visual_kind": actual_vkind,
                "visual_ref_id": vis.get("ref_id") if actual_vkind != "none" else None,
                "visual_focus": vis.get("focus"),
                "visual_is_schematic": bool(vis.get("is_schematic", False)),
                "visual_image_path": vis.get("image_path") if actual_vkind == "figure" else None,
                "table_subset_note": vis.get("table_subset_note"),
                "evidence_count": len(ev_list),
                "evidence_ref_ids": ref_ids,
                "evidence_pages": pages,
                "evidence_locators": locators,
                "evidence_quotes": quotes,
                "attributions": attributions,
                "uncertainty": sl.get("uncertainty") or [],
            }
        )

    req_coverage = _build_requirements_coverage(slides, deck_meta, case_profile)

    json_path = output_dir / "evidence_map.json"
    write_json(
        json_path,
        {
            "generated_at": utc_now_iso(),
            "paper_source": deck_meta.get("paper_source"),
            "slide_count": len(rows),
            "requirements_coverage": req_coverage,
            "slides": rows,
        },
    )

    csv_path = output_dir / "evidence_map.csv"
    fieldnames = [
        "slide_number",
        "slide_id",
        "role",
        "title",
        "claim",
        "visual_kind",
        "visual_ref_id",
        "visual_is_schematic",
        "evidence_count",
        "evidence_ref_ids",
        "evidence_pages",
        "evidence_locators",
        "attributions",
        "uncertainty",
    ]
    with csv_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for r in rows:
            writer.writerow(
                {
                    "slide_number": r["slide_number"],
                    "slide_id": r["slide_id"],
                    "role": r["role"],
                    "title": r["title"],
                    "claim": r["claim"],
                    "visual_kind": r["visual_kind"],
                    "visual_ref_id": r["visual_ref_id"] or "",
                    "visual_is_schematic": r["visual_is_schematic"],
                    "evidence_count": r["evidence_count"],
                    "evidence_ref_ids": "; ".join(r["evidence_ref_ids"]),
                    "evidence_pages": ", ".join(str(p) for p in r["evidence_pages"]),
                    "evidence_locators": " | ".join(r["evidence_locators"]),
                    "attributions": ", ".join(r["attributions"]),
                    "uncertainty": " | ".join(r["uncertainty"]),
                }
            )
    return json_path, csv_path, req_coverage


def _write_fallback_outline(plan: Dict[str, Any], output_dir: Path) -> Tuple[Path, Path]:
    """Fallback Markdown + HTML deck outline when python-pptx is unavailable."""
    meta = plan.get("deck_meta", {})
    slides = plan.get("slides", [])
    md_lines = [
        f"# {meta.get('title', 'Academic Presentation Outline')}",
        "",
        "> **Fallback Mode**: `python-pptx` is unavailable in this environment. Generated structured Markdown/HTML deck outline instead of `.pptx`.",
        "",
        f"- **Paper**: `{meta.get('paper_source', '')}`",
        f"- **Audience**: {meta.get('audience', 'N/A')} | **Duration**: {meta.get('duration_minutes', 'N/A')} min",
        "",
    ]
    html_cards = []
    for idx, sl in enumerate(slides, start=1):
        md_lines.append(f"## Slide {idx} ({sl.get('slide_id', '')}): {sl.get('title', '')}")
        md_lines.append(f"**Claim**: {sl.get('claim', '')}")
        md_lines.append("")
        for b in sl.get("bullets", []):
            md_lines.append(f"- {b}")
        vis = sl.get("visual") or {}
        if vis.get("ref_id") or vis.get("caption"):
            md_lines.append(f"- **Visual**: {vis.get('ref_id', '')} — {vis.get('caption', '')}")
        md_lines.append(f"- **Evidence**: {_format_evidence_footer(sl)}")
        md_lines.append(f"- **Speaker Notes**: {_format_notes(sl.get('notes'))}")
        md_lines.append("")

        bullets_html = "".join(f"<li>{html.escape(b)}</li>" for b in sl.get("bullets", []))
        html_cards.append(
            f"<section class='slide'><h2>{idx}. {html.escape(sl.get('title', ''))}</h2>"
            f"<p class='claim'>{html.escape(sl.get('claim', ''))}</p>"
            f"<ul>{bullets_html}</ul>"
            f"<p class='src'>{html.escape(_format_evidence_footer(sl))}</p>"
            f"<details><summary>Speaker Notes</summary><pre>{html.escape(_format_notes(sl.get('notes')))}</pre></details></section>"
        )

    md_path = output_dir / "deck_outline.md"
    md_path.write_text("\n".join(md_lines), encoding="utf-8")

    html_doc = (
        "<!doctype html><html><head><meta charset='utf-8'>"
        f"<title>{html.escape(meta.get('title', 'Deck Outline'))}</title>"
        "<style>body{font-family:sans-serif;max-width:960px;margin:2rem auto;line-height:1.5;color:#1b2430;}"
        ".slide{border:1px solid #d0d7de;border-radius:8px;padding:1.2rem 1.5rem;margin-bottom:1.2rem;background:#fff;}"
        ".claim{font-weight:600;color:#123d6a;}.src{font-size:0.85rem;color:#57606a;}"
        "pre{white-space:pre-wrap;background:#f6f8fa;padding:0.8rem;border-radius:4px;}</style></head><body>"
        f"<h1>{html.escape(meta.get('title', 'Academic Presentation Outline'))}</h1>"
        + "\n".join(html_cards)
        + "</body></html>"
    )
    html_path = output_dir / "deck_outline.html"
    html_path.write_text(html_doc, encoding="utf-8")
    return md_path, html_path


def _clear_existing_slides(prs: Any) -> int:
    """Safely remove all template placeholder slides without corrupting XML relationships."""
    sldIdLst = prs.slides._sldIdLst
    removed = 0
    for sldId in list(sldIdLst):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)
        removed += 1
    return removed


def _get_true_placeholder_meta(ph: Any, layout_lookup: Dict[Tuple[int, Any], Any], emu: float = 914400.0) -> Tuple[float, float, float, float, str]:
    """Recover true (left_in, top_in, width_in, height_in, name) using (idx, type) to avoid idx=10/11 Date/Footer collisions."""
    key = (ph.placeholder_format.idx, ph.placeholder_format.type)
    lph = layout_lookup.get(key)
    if lph is not None:
        return (lph.left / emu, lph.top / emu, lph.width / emu, lph.height / emu, lph.name)
    return (ph.left / emu, ph.top / emu, ph.width / emu, ph.height / emu, ph.name)


def _classify_layout_placeholders(slide_or_layout: Any, slide_h_in: float = 7.5) -> Tuple[Dict[str, List[Any]], Dict[int, Tuple[float, float, float, float, str]]]:
    """Classify placeholders and return (buckets, true_geom_by_id).

    Separates bottom citation/metric strip placeholders (including templates where
    a custom BODY placeholder shares idx=10/11 with Date/Footer) into buckets['citation_bar']
    so they are never misclassified as main body boxes or squashed onto the footer.
    """
    from pptx.enum.shapes import PP_PLACEHOLDER

    emu = 914400.0
    layout_lookup: Dict[Tuple[int, Any], Any] = {}
    if hasattr(slide_or_layout, "slide_layout"):
        for lph in slide_or_layout.slide_layout.placeholders:
            layout_lookup[(lph.placeholder_format.idx, lph.placeholder_format.type)] = lph

    buckets: Dict[str, List[Any]] = {
        "title": [],
        "subtitle": [],
        "body": [],
        "picture": [],
        "table": [],
        "citation_bar": [],
        "footer": [],
        "other": [],
    }
    geom_map: Dict[int, Tuple[float, float, float, float, str]] = {}

    for ph in slide_or_layout.placeholders:
        ptype = ph.placeholder_format.type
        idx = ph.placeholder_format.idx
        l_in, t_in, w_in, h_in, true_name = _get_true_placeholder_meta(ph, layout_lookup, emu)
        geom_map[id(ph)] = (l_in, t_in, w_in, h_in, true_name)
        name_low = true_name.lower()

        if ptype in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE):
            buckets["title"].append(ph)
        elif ptype == PP_PLACEHOLDER.SUBTITLE:
            buckets["subtitle"].append(ph)
        elif ptype in (PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.SLIDE_NUMBER):
            buckets["footer"].append(ph)
        elif ptype in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.VERTICAL_BODY):
            area_sq_in = w_in * h_in
            is_footer_like_name = any(tok in name_low for tok in ("date", "footer", "slide number", "page number"))
            is_citation_strip = (
                (idx >= 10 and (t_in > slide_h_in * 0.70 or h_in < 1.15))
                or (any(kw in name_low for kw in _CITATION_BAR_KW) and (t_in > slide_h_in * 0.68 or h_in < 1.15))
            )
            if is_footer_like_name and not is_citation_strip:
                buckets["footer"].append(ph)
            elif is_citation_strip:
                buckets["citation_bar"].append(ph)
            elif area_sq_in < 3.5 or h_in < 1.05 or t_in > slide_h_in * 0.74:
                # Never route main body bullets into a tiny/footer-zone strip placeholder
                buckets["other"].append(ph)
            else:
                buckets["body"].append(ph)
        elif ptype == PP_PLACEHOLDER.PICTURE:
            buckets["picture"].append(ph)
        elif ptype == PP_PLACEHOLDER.TABLE:
            buckets["table"].append(ph)
        else:
            buckets["other"].append(ph)

    buckets["body"].sort(key=lambda p: (geom_map[id(p)][0], geom_map[id(p)][1]))
    buckets["picture"].sort(key=lambda p: (geom_map[id(p)][0], geom_map[id(p)][1]))
    buckets["citation_bar"].sort(key=lambda p: geom_map[id(p)][1])
    return buckets, geom_map


def _get_image_aspect_ratio(image_path: Optional[Path]) -> Tuple[float, int, int]:
    """Return (aspect_ratio, width_px, height_px)."""
    if not image_path or not image_path.is_file():
        return 1.5, 1200, 800
    try:
        from PIL import Image

        with Image.open(image_path) as im:
            w, h = im.size
        return round(w / max(h, 1), 3), w, h
    except Exception:
        return 1.5, 1200, 800


def _dedup_cover_lines(
    title: str,
    claim: str,
    subtitle: str,
    authors: Optional[str],
    venue_or_date: Optional[str],
    audience: Optional[str],
    bullets: List[str],
) -> Tuple[str, List[str]]:
    """Deduplicate cover subtitle/claim and metadata lines so no cover info repeats."""
    def _norm_toks(s: str) -> set:
        return set(re.findall(r"[a-z0-9\u4e00-\u9fff]{2,}", s.lower()))

    def _is_dup(cand: str, seen_list: List[str]) -> bool:
        c = cand.strip()
        if not c:
            return True
        cl = re.sub(r"\s+", " ", c.lower())
        ct = _norm_toks(c)
        for s in seen_list:
            sl = re.sub(r"\s+", " ", s.lower())
            if cl == sl or cl in sl or sl in cl:
                return True
            st = _norm_toks(s)
            if ct and st and (len(ct & st) / max(1, min(len(ct), len(st)))) >= 0.80:
                return True
        return False

    seen: List[str] = [title] if title.strip() else []
    sub_line = ""
    for cand in (claim, subtitle):
        if cand and not _is_dup(cand, seen):
            sub_line = cand.strip()
            seen.append(sub_line)
            break

    meta: List[str] = []
    # Never print raw audience config descriptors onto Slide 1 cover; keep title/claim/authors/venue only.
    for cand in [authors, venue_or_date]:
        if cand and not _is_dup(cand, seen):
            meta.append(cand.strip())
            seen.append(cand.strip())

    # Only include cover bullets if they add non-redundant info (never repeat authors/venue/claim)
    for b in bullets[:3]:
        if b and not _is_dup(b, seen):
            meta.append(b.strip())
            seen.append(b.strip())

    return sub_line, meta[:4]


def _get_canonical_content_title_spec(prs: Any) -> Dict[str, Any]:
    """Inspect primary content layout (and existing content slides if any) to lock unified title geometry, alignment & color."""
    from pptx.enum.text import PP_ALIGN

    emu = 914400.0
    slide_h_in = prs.slide_height / emu
    existing_title_style: Dict[str, Any] = {}
    for s_idx, sl in enumerate(prs.slides):
        if s_idx == 0:
            continue
        b_sl, _ = _classify_layout_placeholders(sl, slide_h_in)
        if b_sl["title"] and b_sl["title"][0].has_text_frame:
            st = _capture_run_style(b_sl["title"][0].text_frame)
            if st.get("rgb") is not None or st.get("theme_color") is not None:
                existing_title_style = st
                break

    for lay in prs.slide_layouts:
        lname = lay.name.lower()
        if any(w in lname for w in ("cover", "title slide", "title only", "blank", "section", "vertical", "picture with caption")):
            continue
        b, gmap = _classify_layout_placeholders(lay, slide_h_in)
        if b["title"] and b["body"]:
            tph = b["title"][0]
            tl, tt, tw, th, _ = gmap[id(tph)]
            if tt < slide_h_in * 0.25 and tw > (prs.slide_width / emu) * 0.55:
                align = PP_ALIGN.LEFT
                try:
                    if tph.has_text_frame and tph.text_frame.paragraphs:
                        a0 = tph.text_frame.paragraphs[0].alignment
                        if a0 is not None:
                            align = a0
                except Exception:
                    pass
                return {"left_in": tl, "top_in": tt, "width_in": tw, "height_in": th, "alignment": align, "title_style": existing_title_style}
    return {"left_in": 0.55, "top_in": 0.28, "width_in": (prs.slide_width / emu) - 1.1, "height_in": 0.80, "alignment": PP_ALIGN.LEFT, "title_style": existing_title_style}


def _select_template_layout(
    prs: Any,
    slide_spec: Dict[str, Any],
    has_image: bool,
    has_table: bool,
    has_right_col: bool,
    image_ar: float = 1.5,
) -> Tuple[Any, str]:
    pref = slide_spec.get("preferred_layout_name")
    if pref:
        for lay in prs.slide_layouts:
            if lay.name.strip().lower() == pref.strip().lower():
                return lay, f"preferred:{lay.name}"

    emu = 914400.0
    slide_h_in = prs.slide_height / emu
    slide_w_in = prs.slide_width / emu
    hint = (slide_spec.get("layout_hint") or "auto").lower()
    role = (slide_spec.get("role") or "").lower()
    is_wide_fig = has_image and image_ar >= WIDE_FIGURE_AR

    best_layout = prs.slide_layouts[0]
    best_score = -10**6
    best_reason = "fallback_first"

    for idx, lay in enumerate(prs.slide_layouts):
        b, gmap = _classify_layout_placeholders(lay, slide_h_in)
        n_title = len(b["title"])
        n_sub = len(b["subtitle"])
        n_body = len(b["body"])
        n_pic = len(b["picture"])
        n_tab = len(b["table"])
        n_cite = len(b["citation_bar"])
        lname = lay.name.lower()

        # Strongly penalize exotic vertical / bottom-title layouts (e.g., Picture with Caption where title is at y=5.25)
        bad_title_pos = False
        if b["title"]:
            tl, tt, tw, th, _ = gmap[id(b["title"][0])]
            if role != "title" and hint != "section" and (tt > slide_h_in * 0.30 or tw < slide_w_in * 0.45):
                bad_title_pos = True

        score = 0.0
        if bad_title_pos:
            score -= 80
        if "vertical" in lname:
            score -= 60

        if role == "title" or hint == "title":
            if n_title >= 1:
                score += 40
            if n_sub >= 1:
                score += 35
            if "title slide" in lname or "cover" in lname or "封面" in lname or lname == "title" or "title only" in lname:
                score += 25
            if n_body >= 1:
                score -= 20
            if n_pic >= 1:
                score -= 10
        elif hint == "section":
            if n_title >= 1 and n_body == 0:
                score += 40
            if "section" in lname:
                score += 30
        elif has_image or hint in ("text_and_figure", "figure_focus"):
            if n_title >= 1:
                score += 30
            if is_wide_fig:
                # Wide figures (>=1.65 AR) shine in full-width top-bottom layout (single full-width body preferred!)
                if n_body == 1 and n_pic == 0:
                    score += 55
                elif n_body >= 2:
                    score += 38
                elif n_pic >= 1 and n_body >= 1:
                    score += 32
                else:
                    score -= 10
            else:
                if n_pic >= 1 and n_body >= 1:
                    score += 52
                elif n_body >= 2:
                    score += 42
                elif n_pic >= 1 and hint == "figure_focus":
                    score += 42
                elif n_body == 1:
                    score += 28
                else:
                    score -= 15
            if not is_wide_fig and ("two" in lname or "picture" in lname or "figure" in lname or "spotlight" in lname or "图文" in lname):
                score += 10
            if "title slide" in lname or "blank" in lname or "cover" in lname:
                score -= 30
        elif has_table or hint == "table_and_takeaway":
            if n_title >= 1:
                score += 30
            if "table" in lname or "benchmark" in lname:
                score += 48
            if n_tab >= 1:
                score += 45
            elif n_body == 1:
                score += 36
            elif n_body == 0 and n_title >= 1:
                score += 26
            if n_pic >= 1:
                score -= 15
            if "title slide" in lname or "cover" in lname or "blank" in lname:
                score -= 30
        elif has_right_col or hint == "two_column":
            if n_title >= 1:
                score += 30
            if n_body >= 2:
                score += 52
            elif n_body == 1:
                score += 18
            if "two" in lname or "comparison" in lname or "split" in lname or "双栏" in lname:
                score += 15
            if "title slide" in lname or "cover" in lname:
                score -= 30
        else:
            # Standard title + body content slide
            if n_title >= 1:
                score += 35
            if n_body == 1:
                score += 48
            elif n_body == 2:
                score += 15
            elif n_body == 0:
                score -= 30
            if n_pic >= 1:
                score -= 15
            if "title and content" in lname or "claim" in lname or "content" in lname or "single" in lname or "正文" in lname:
                score += 14
            if "title slide" in lname or "blank" in lname or "cover" in lname:
                score -= 30

        # Small bonus for layouts that provide a dedicated citation/metric bar when appropriate
        if role != "title" and n_cite >= 1 and not bad_title_pos:
            score += 4

        score -= idx * 0.01
        if score > best_score:
            best_score = score
            best_layout = lay
            best_reason = f"scored:{lay.name}({best_score:.1f})"

    return best_layout, best_reason


def _compute_safe_bottom_in(prs: Any, layout: Any) -> float:
    """Compute highest safe y-bottom (inches) above any master/layout footer elements."""
    emu = 914400.0
    slide_h = prs.slide_height / emu
    safe_bottom = slide_h - 0.42
    from pptx.enum.shapes import PP_PLACEHOLDER

    for container in (prs.slide_master, layout):
        for sh in container.shapes:
            top_in = sh.top / emu
            if top_in > slide_h * 0.78:
                is_footer_ph = sh.is_placeholder and sh.placeholder_format.type in (
                    PP_PLACEHOLDER.FOOTER,
                    PP_PLACEHOLDER.DATE,
                    PP_PLACEHOLDER.SLIDE_NUMBER,
                )
                is_low_bar = (sh.height / emu) < 0.85 and top_in > slide_h * 0.82
                if is_footer_ph or is_low_bar:
                    safe_bottom = min(safe_bottom, top_in - 0.08)
    return max(slide_h * 0.72, safe_bottom)


def _choose_fitting_body_font(
    claim: str,
    bullets: List[str],
    width_in: float,
    height_in: float,
    start_pt: float = 17.0,
    min_pt: float = MIN_BODY_PT,
    para_gap_pt: float = 6.5,
) -> Tuple[float, bool, float, float]:
    """Step down font size only down to min_pt; return (font_pt, overflow, used_pt, avail_pt)."""
    pt = start_pt
    while True:
        paras: List[Tuple[str, float, bool]] = []
        if claim:
            paras.append((claim, max(min_pt, pt), True))
        for b in bullets:
            paras.append((f"• {b}", pt, False))
        # Account for textbox L/R margins + native bullet indent (~0.32 in) and wider serif glyphs so LibreOffice never spills
        eff_w = max(1.2, (width_in - 0.32) * 0.88)
        overflow, used_pt, avail_pt = estimate_box_overflow(
            paras, eff_w, height_in, line_spacing=1.34, para_gap_pt=para_gap_pt
        )
        if not overflow or pt <= min_pt:
            return pt, overflow, used_pt, avail_pt
        pt = max(min_pt, pt - 1.0)


def _simulate_wrapped_lines(text: str, width_in: float, font_pt: float, is_bold: bool = True) -> List[str]:
    """Approximate LibreOffice word-wrap lines to detect single-word orphan title wraps."""
    t = re.sub(r"\s+", " ", (text or "").strip())
    if not t:
        return []
    char_factor = 0.64 if is_bold else 0.57
    usable_pt = max(60.0, (width_in - 0.16) * 72.0)
    max_units = max(12.0, usable_pt / (font_pt * char_factor))
    words = t.split(" ")
    lines: List[str] = []
    cur: List[str] = []
    cur_u = 0.0
    for w in words:
        w_u = sum(1.75 if ord(ch) > 127 else 1.0 for ch in w)
        add_u = w_u + (1.0 if cur else 0.0)
        if cur and (cur_u + add_u) > max_units:
            lines.append(" ".join(cur))
            cur = [w]
            cur_u = w_u
        else:
            cur.append(w)
            cur_u += add_u
    if cur:
        lines.append(" ".join(cur))
    return lines


def _fit_title_geometry_and_pt(
    prs: Any,
    slide: Any,
    title_ph: Any,
    title_text: str,
    tl: float,
    tt: float,
    tw: float,
    th: float,
    role: str,
) -> Tuple[float, float]:
    """Clamp title height above any template decorative rule and step down font size to avoid 1-word orphan wraps."""
    emu = 914400.0
    slide_w_in = prs.slide_width / emu
    eff_th = th
    if role != "title" and title_ph is not None:
        # Detect thin horizontal accent lines sitting below the title band on master/layout
        rule_top_min = None
        for container in (prs.slide_master, slide.slide_layout):
            for sh in container.shapes:
                if sh.is_placeholder:
                    continue
                sh_h = sh.height / emu
                sh_w = sh.width / emu
                sh_t = sh.top / emu
                if sh_h <= 0.09 and sh_w >= slide_w_in * 0.35 and (tt + 0.30) < sh_t <= (tt + th + 0.14):
                    if rule_top_min is None or sh_t < rule_top_min:
                        rule_top_min = sh_t
        if rule_top_min is not None:
            clamped_th = max(0.48, rule_top_min - tt - 0.06)
            if clamped_th < eff_th - 0.02:
                eff_th = clamped_th
                _set_shape_bounds(title_ph, tl, tt, tw, eff_th)

    start_t_pt = 34.0 if role == "title" else 26.0
    t_pt = start_t_pt
    while t_pt > MIN_TITLE_PT:
        ov, _, _ = estimate_box_overflow([(title_text, t_pt, True)], tw - 0.10, eff_th, line_spacing=1.18)
        lines = _simulate_wrapped_lines(title_text, tw, t_pt, is_bold=True)
        has_orphan = (
            role != "title"
            and len(lines) == 2
            and len(lines[1].split()) == 1
            and len(lines[1]) <= 15
        )
        tight_single_band = (role != "title" and eff_th <= 0.72 and len(lines) >= 2)
        if not ov and not has_orphan and not tight_single_band:
            break
        t_pt = max(MIN_TITLE_PT, t_pt - 1.0)
    return t_pt, eff_th


def _set_shape_bounds(shape: Any, left_in: float, top_in: float, width_in: float, height_in: float) -> None:
    """Safely update all 4 geometry attributes on a placeholder/shape so python-pptx never zeros cx/cy."""
    from pptx.util import Inches

    shape.left = Inches(left_in)
    shape.top = Inches(top_in)
    shape.width = Inches(width_in)
    shape.height = Inches(height_in)


def _disable_paragraph_bullet(paragraph: Any, clear_indent: bool = True) -> None:
    """Insert <a:buNone/> on a paragraph so claim/subtitle lines show no spurious bullet."""
    from lxml import etree

    A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("buNone", "buAutoNum", "buChar"):
        old = pPr.find(f"{{{A_NS}}}{tag}")
        if old is not None:
            pPr.remove(old)
    etree.SubElement(pPr, f"{{{A_NS}}}buNone")
    if clear_indent:
        pPr.set("marL", "0")
        pPr.set("indent", "0")


def _strip_bullet_prefix(text: str) -> str:
    return re.sub(r"^\s*(?:[•▪▸◦‣–—\-\*]\s+)+", "", text.strip())


def _capture_run_style(tf: Any) -> Dict[str, Any]:
    """Capture existing text style from a starting-deck text frame before run-level update."""
    style: Dict[str, Any] = {"font_name": None, "font_size": None, "bold": None, "italic": None, "rgb": None, "theme_color": None, "alignment": None}
    try:
        for p in tf.paragraphs:
            if style["alignment"] is None and p.alignment is not None:
                style["alignment"] = p.alignment
            for r in p.runs:
                if r.text.strip():
                    if r.font.name:
                        style["font_name"] = r.font.name
                    if r.font.size is not None:
                        style["font_size"] = r.font.size
                    if r.font.bold is not None:
                        style["bold"] = r.font.bold
                    if r.font.italic is not None:
                        style["italic"] = r.font.italic
                    try:
                        if r.font.color and r.font.color.type is not None:
                            if r.font.color.rgb is not None:
                                style["rgb"] = r.font.color.rgb
                    except Exception:
                        pass
                    try:
                        if r.font.color and r.font.color.theme_color is not None:
                            style["theme_color"] = r.font.color.theme_color
                    except Exception:
                        pass
                    return style
    except Exception:
        pass
    return style


def _apply_captured_style(run: Any, style: Dict[str, Any], override_pt: Optional[float] = None, force_bold: Optional[bool] = None, font_override: Optional[str] = None) -> None:
    from pptx.util import Pt

    if font_override:
        run.font.name = font_override
    elif style.get("font_name"):
        run.font.name = style["font_name"]
    if override_pt is not None:
        run.font.size = Pt(override_pt)
    elif style.get("font_size") is not None:
        run.font.size = style["font_size"]
    if force_bold is not None:
        run.font.bold = force_bold
    elif style.get("bold") is not None:
        run.font.bold = style["bold"]
    if style.get("italic") is not None:
        run.font.italic = style["italic"]
    try:
        if style.get("rgb") is not None:
            run.font.color.rgb = style["rgb"]
        elif style.get("theme_color") is not None:
            run.font.color.theme_color = style["theme_color"]
    except Exception:
        pass


def _get_background_rgb_behind(
    prs: Any,
    slide: Any,
    box_l: float,
    box_t: float,
    box_w: float,
    box_h: float,
) -> Tuple[int, int, int]:
    """Return the topmost solid fill RGB behind (box_l, box_t, box_w, box_h) across master/layout/slide shapes (default white)."""
    emu = 914400.0
    bx0, by0, bx1, by1 = box_l, box_t, box_l + box_w, box_t + box_h
    b_area = max(box_w * box_h, 0.01)
    top_rgb: Tuple[int, int, int] = (255, 255, 255)

    def _fill_rgb(fill_obj: Any) -> Optional[Tuple[int, int, int]]:
        try:
            if fill_obj and fill_obj.type == 1 and fill_obj.fore_color and fill_obj.fore_color.rgb is not None:
                c = fill_obj.fore_color.rgb
                return (int(c[0]), int(c[1]), int(c[2]))
        except Exception:
            pass
        return None

    # Check master -> layout -> slide background/shapes in z-order
    for bg_owner in (prs.slide_master, slide.slide_layout, slide):
        try:
            rgb = _fill_rgb(bg_owner.background.fill)
            if rgb is not None:
                top_rgb = rgb
        except Exception:
            pass
        try:
            for sh in bg_owner.shapes:
                if sh.is_placeholder:
                    continue
                rgb = _fill_rgb(getattr(sh, "fill", None))
                if rgb is None:
                    continue
                sx0, sy0 = sh.left / emu, sh.top / emu
                sx1, sy1 = sx0 + sh.width / emu, sy0 + sh.height / emu
                ix = max(0.0, min(bx1, sx1) - max(bx0, sx0))
                iy = max(0.0, min(by1, sy1) - max(by0, sy0))
                if (ix * iy) / b_area >= 0.45:
                    top_rgb = rgb
        except Exception:
            pass

    return top_rgb


def _is_dark_background_behind(prs: Any, slide: Any, box_l: float, box_t: float, box_w: float, box_h: float) -> bool:
    """Return True if the topmost template master/layout solid fill behind (box_l, box_t, box_w, box_h) is dark (luminance < 0.40)."""
    top_rgb = _get_background_rgb_behind(prs, slide, box_l, box_t, box_w, box_h)
    lum = (0.299 * top_rgb[0] + 0.587 * top_rgb[1] + 0.114 * top_rgb[2]) / 255.0
    return lum < 0.40


def _update_title_run_level(
    title_ph: Any,
    new_title: str,
    t_pt: float,
    align: Any = None,
    preserve_style: bool = False,
    fallback_style: Optional[Dict[str, Any]] = None,
    font_name: Optional[str] = None,
    force_light_color: bool = False,
    strip_generic_font: bool = False,
) -> None:
    """Update title text at run level with math formatting, preserving template theme font inheritance and high contrast on dark headers."""
    tf = title_ph.text_frame
    tf.word_wrap = True
    style = dict(_capture_run_style(tf)) if preserve_style else dict(fallback_style or {})
    if strip_generic_font and style.get("font_name") and style["font_name"].lower() in _GENERIC_MS_FONTS:
        style["font_name"] = None
    eff_font = font_name
    if preserve_style and style.get("font_name") and (not strip_generic_font or style["font_name"].lower() not in _GENERIC_MS_FONTS):
        eff_font = style["font_name"]

    # On dark header/cover fills, guarantee crisp white text if no light RGB is already captured
    color_override: Optional[Tuple[int, int, int]] = None
    if force_light_color:
        has_light = False
        rgb_existing = style.get("rgb")
        if rgb_existing is not None:
            lum_e = (0.299 * int(rgb_existing[0]) + 0.587 * int(rgb_existing[1]) + 0.114 * int(rgb_existing[2])) / 255.0
            has_light = lum_e >= 0.65
        if not has_light:
            color_override = (255, 255, 255)

    if not tf.paragraphs:
        tf.text = ""
    p0 = tf.paragraphs[0]
    for extra_p in list(tf.paragraphs)[1:]:
        extra_p._p.getparent().remove(extra_p._p)
    _write_math_runs_to_paragraph(
        p0,
        new_title,
        font_pt=t_pt,
        font_name=eff_font,
        bold=style.get("bold") if style.get("bold") is not None else True,
        color_rgb=color_override,
        captured_style=style if style else None,
    )
    p0.line_spacing = 1.18
    if align is not None:
        p0.alignment = align


def _populate_text_frame(
    tf: Any,
    claim: str,
    bullets: List[str],
    body_pt: float,
    font_name: Optional[str],
    claim_color_rgb: Optional[Tuple[int, int, int]] = None,
    body_color_rgb: Optional[Tuple[int, int, int]] = None,
    use_native_bullets: bool = False,
    para_gap_pt: float = 6.0,
    preserve_run_style: bool = False,
    strip_bullet_prefix_for_all: bool = False,
    strip_generic_font: bool = False,
) -> None:
    from pptx.util import Pt

    captured = dict(_capture_run_style(tf)) if preserve_run_style else {}
    if strip_generic_font and captured.get("font_name") and captured["font_name"].lower() in _GENERIC_MS_FONTS:
        captured["font_name"] = None
    eff_font = font_name
    if preserve_run_style and captured.get("font_name") and (not strip_generic_font or captured["font_name"].lower() not in _GENERIC_MS_FONTS):
        eff_font = captured["font_name"]
    tf.word_wrap = True

    lines_spec: List[Tuple[str, bool]] = []
    if claim:
        lines_spec.append((claim.strip(), True))
    for b in bullets:
        clean_b = _strip_bullet_prefix(b)
        if clean_b:
            lines_spec.append((clean_b, False))

    if preserve_run_style and tf.paragraphs and lines_spec:
        existing_ps = list(tf.paragraphs)
        for idx, (txt, is_claim) in enumerate(lines_spec):
            p = existing_ps[idx] if idx < len(existing_ps) else tf.add_paragraph()
            raw_p_font = (p.runs[0].font.name if p.runs else None) or captured.get("font_name")
            if strip_generic_font and raw_p_font and raw_p_font.lower() in _GENERIC_MS_FONTS:
                raw_p_font = None
            p_style = dict(captured) if not p.runs else {
                **captured,
                "font_name": raw_p_font,
                "bold": p.runs[0].font.bold if p.runs[0].font.bold is not None else captured.get("bold"),
            }
            display_txt = txt if (is_claim or use_native_bullets or strip_bullet_prefix_for_all) else f"• {txt}"
            pt_val = max(MIN_CLAIM_PT, body_pt + 0.5) if is_claim else body_pt
            _write_math_runs_to_paragraph(
                p,
                display_txt,
                font_pt=pt_val,
                font_name=eff_font,
                bold=True if is_claim else False,
                color_rgb=claim_color_rgb if is_claim else body_color_rgb,
                captured_style=p_style,
            )
            p.space_after = Pt(para_gap_pt + 2.0 if is_claim else para_gap_pt)
            p.line_spacing = 1.18 if is_claim else 1.22
            if is_claim or not use_native_bullets or strip_bullet_prefix_for_all:
                _disable_paragraph_bullet(p, clear_indent=True)
            else:
                p.level = 0
        for extra_p in existing_ps[len(lines_spec) :]:
            extra_p._p.getparent().remove(extra_p._p)
        return

    tf.clear()
    first = True
    for txt, is_claim in lines_spec:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        display_txt = txt if (is_claim or use_native_bullets or strip_bullet_prefix_for_all) else f"• {txt}"
        pt_val = max(MIN_CLAIM_PT, body_pt + 0.5) if is_claim else body_pt
        _write_math_runs_to_paragraph(
            p,
            display_txt,
            font_pt=pt_val,
            font_name=eff_font,
            bold=True if is_claim else False,
            color_rgb=claim_color_rgb if is_claim else body_color_rgb,
        )
        p.level = 0
        p.space_after = Pt(para_gap_pt + 2.0 if is_claim else para_gap_pt)
        p.line_spacing = 1.18 if is_claim else 1.22
        if is_claim or not use_native_bullets or strip_bullet_prefix_for_all:
            _disable_paragraph_bullet(p, clear_indent=True)


def _repair_json_mangled_latex(latex_str: str) -> str:
    """Restore LaTeX commands corrupted by unescaped JSON control chars (e.g. '\\r'+'ho' -> '\\rho', '\\t'+'heta' -> '\\theta')."""
    s = latex_str
    s = re.sub(r"\r(?=ho\b|ightarrow\b|ight\b|angle\b|m\b|ef\b)", r"\\r", s)
    s = re.sub(r"\t(?=au\b|heta\b|imes\b|ext\b|o\b|ilde\b|riangle)", r"\\t", s)
    s = re.sub(r"\f(?=rac\b|orall\b|lat\b)", r"\\f", s)
    s = re.sub(r"\x08(?=eta\b|ar\b|oldsymbol\b|f\b|inom\b|ig)", r"\\b", s)
    s = re.sub(r"\n(?=abla\b|u\b|eq\b|ot\b|i\b)", r"\\n", s)
    return s


def _compile_latex_to_omml_node(latex_str: str) -> Optional[Any]:
    """Compile a LaTeX equation to an OOXML <a14:m> element via pandoc, if available."""
    pandoc = shutil.which("pandoc")
    if not pandoc or not latex_str or not latex_str.strip():
        return None
    from lxml import etree

    A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
    tmp_dir = Path(tempfile.mkdtemp(prefix="ppt_omml_"))
    try:
        md_file = tmp_dir / "eq.md"
        pptx_file = tmp_dir / "eq.pptx"
        clean_tex = _repair_json_mangled_latex(latex_str).strip().strip("$").strip()
        md_file.write_text(f"$$\n{clean_tex}\n$$\n", encoding="utf-8")
        proc = subprocess.run(
            [pandoc, str(md_file), "-o", str(pptx_file)],
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            timeout=20,
        )
        if proc.returncode != 0 or not pptx_file.is_file():
            return None
        with zipfile.ZipFile(pptx_file, "r") as zf:
            if "ppt/slides/slide1.xml" not in zf.namelist():
                return None
            root = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
        nodes = root.findall(f".//{{{A14}}}m")
        return nodes[0] if nodes else None
    except Exception:
        return None
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


_MATH_SPECIAL_GLYPH_RE = re.compile(r"[α-ωΑ-Ωϕϵϑϰϱℓ←→↔⇒⇐≤≥≠≈≡×±∞∑∫∂∇∈∉∀∃¯∗·]")


def _pick_math_fallback_font(
    font_name: Optional[str],
    env_caps: Optional[Dict[str, Any]] = None,
    prefer_serif: bool = False,
) -> Optional[str]:
    """Select a Greek+math-complete installed font for equation <mc:Fallback> runs to prevent tofu boxes in LibreOffice."""
    installed = set((env_caps or {}).get("installed_fonts", []))
    cands = (
        ["DejaVu Serif", "DejaVu Sans", "Liberation Serif", "Liberation Sans"]
        if prefer_serif
        else ["DejaVu Sans", "DejaVu Serif", "Liberation Sans", "Liberation Serif"]
    )
    if installed:
        for c in cands:
            if c in installed:
                return c
    return cands[0]


def _estimate_equations_band_height_in(equations: List[Dict[str, Any]], width_in: float) -> float:
    """Estimate callout height for equations[:3] accounting for line wraps on narrow 4:3 canvases."""
    if not equations:
        return 0.0
    eqs = equations[:3]
    eq_pt = 14.5 if len(eqs) == 1 else 14.0
    usable_w_pt = max(120.0, (width_in - 0.34) * 72.0)
    chars_per_line = max(24.0, usable_w_pt / (eq_pt * 0.56))
    total_lines = 0
    for eq in eqs:
        lbl = (eq.get("label") or "").strip()
        fb = (eq.get("unicode_fallback") or eq.get("latex") or "").strip()
        disp = f"{fb}    ({lbl})" if (lbl and lbl not in fb) else fb
        lines_here = max(1, int(-(-len(disp) // int(chars_per_line))))
        total_lines += lines_here
    return round(min(2.15, 0.20 + total_lines * 0.28), 3)


def _add_equations_band(
    slide: Any,
    equations: List[Dict[str, Any]],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    font_name: Optional[str],
    accent_rgb: Tuple[int, int, int] = (20, 52, 92),
    math_fallback_font: Optional[str] = None,
) -> List[Dict[str, Any]]:
    """Render equations in a clean callout strip using mc:AlternateContent (OMML + Unicode fallback).

    Microsoft PowerPoint displays editable native OMML (<mc:Choice Requires="a14">);
    LibreOffice Impress 24.2 renders the crisp styled Unicode fallback (<mc:Fallback>)
    using a Greek+math-complete font (DejaVu Serif/Sans) so Greek letters/arrows never render as tofu.
    """
    from lxml import etree
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt

    A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
    MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"

    # Subtle tinted equation card background (disable drop shadow cleanly)
    card = slide.shapes.add_shape(1, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
    card.shadow.inherit = False
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(245, 247, 251)
    card.line.color.rgb = RGBColor(200, 210, 224)
    card.line.width = Pt(0.75)

    tf = card.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.14)
    tf.margin_right = Inches(0.14)
    tf.margin_top = Inches(0.06)
    tf.margin_bottom = Inches(0.06)

    eq_pt = 14.5 if len(equations) == 1 else 14.0
    eq_logs: List[Dict[str, Any]] = []

    for ei, eq in enumerate(equations[:3]):
        p = tf.paragraphs[0] if ei == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(3)
        _disable_paragraph_bullet(p, clear_indent=True)

        label = (eq.get("label") or "").strip()
        latex_src = (eq.get("latex") or "").strip()
        fallback = (eq.get("unicode_fallback") or latex_src or "").strip()
        # Protect against dropped math operators (e.g. inf/sup/min/max/sum) when latex is richer than unicode_fallback
        if latex_src and fallback:
            clean_ltx = _repair_json_mangled_latex(latex_src).strip().strip("$").strip()
            ltx_toks = extract_formula_symbol_tokens(clean_ltx, strip_label=label)
            fb_toks = extract_formula_symbol_tokens(fallback, strip_label=label)
            crit_ops = {"inf", "sup", "min", "max", "lim", "limsup", "liminf", "∑", "∏", "∫"}
            missing_crit = [op for op in crit_ops if op in ltx_toks and op not in fb_toks]
            if missing_crit or (len(ltx_toks) >= 5 and len(fb_toks) < int(len(ltx_toks) * 0.70)):
                fallback = _normalize_latex_and_units(clean_ltx)
        display_fb = f"{fallback}    ({label})" if (label and label not in fallback) else fallback

        # Check glyph coverage via cmap; use math fallback font whenever any glyph is missing from active font
        active_cmap = _ACTIVE_FONT_CMAP_CONTEXT.get("bold_cmap") or _ACTIVE_FONT_CMAP_CONTEXT.get("regular_cmap")
        has_missing_glyph = (
            any(not ch.isspace() and ord(ch) >= 0x20 and ord(ch) not in active_cmap for ch in display_fb)
            if active_cmap is not None
            else bool(_MATH_SPECIAL_GLYPH_RE.search(display_fb))
        )
        fb_font = (math_fallback_font or "DejaVu Sans") if has_missing_glyph else (font_name or math_fallback_font)

        omml_node = _compile_latex_to_omml_node(latex_src) if latex_src else None
        parsed_fb = _parse_math_runs(display_fb)
        if omml_node is not None:
            ac = etree.Element(f"{{{MC}}}AlternateContent", nsmap={"mc": MC, "a14": A14})
            choice = etree.SubElement(ac, f"{{{MC}}}Choice", Requires="a14")
            choice.append(omml_node)
            fb_el = etree.SubElement(ac, f"{{{MC}}}Fallback")
            for chunk, rmode in parsed_fb:
                for sub_txt, sub_font in _split_runs_by_glyph_coverage(chunk, fb_font, is_bold=True):
                    ar = etree.SubElement(fb_el, f"{{{A}}}r")
                    rPr_attrs = {"lang": "en-US", "sz": str(int(eq_pt * 100)), "b": "1"}
                    if rmode == "sub":
                        rPr_attrs["baseline"] = "-25000"
                    elif rmode == "sup":
                        rPr_attrs["baseline"] = "30000"
                    rPr = etree.SubElement(ar, f"{{{A}}}rPr", **rPr_attrs)
                    eff_rf = sub_font or fb_font
                    if eff_rf:
                        etree.SubElement(rPr, f"{{{A}}}latin", typeface=eff_rf)
                    sf = etree.SubElement(rPr, f"{{{A}}}solidFill")
                    etree.SubElement(sf, f"{{{A}}}srgbClr", val=f"{accent_rgb[0]:02X}{accent_rgb[1]:02X}{accent_rgb[2]:02X}")
                    at = etree.SubElement(ar, f"{{{A}}}t")
                    at.text = sub_txt
            p._p.append(ac)
            eq_logs.append({"label": label, "mode": "omml_with_unicode_fallback", "fallback": display_fb, "fallback_font": fb_font})
        else:
            _write_math_runs_to_paragraph(
                p,
                display_fb,
                font_pt=eq_pt,
                font_name=fb_font,
                bold=True,
                color_rgb=accent_rgb,
            )
            eq_logs.append({"label": label, "mode": "unicode_fallback", "fallback": display_fb, "fallback_font": fb_font})

    return eq_logs


def _add_picture_fit_contain(slide: Any, image_path: Path, box_l: float, box_t: float, box_w: float, box_h: float) -> Tuple[float, float, float, float]:
    """Insert image preserving exact aspect ratio centered inside (box_l, box_t, box_w, box_h) inches."""
    from pptx.util import Inches

    img_w_px, img_h_px = 1600, 900
    try:
        from PIL import Image

        with Image.open(image_path) as im:
            img_w_px, img_h_px = im.size
    except Exception:
        pass

    aspect = img_w_px / max(img_h_px, 1)
    box_aspect = box_w / max(box_h, 0.01)
    if aspect >= box_aspect:
        final_w = box_w
        final_h = box_w / aspect
    else:
        final_h = box_h
        final_w = box_h * aspect

    # Only guard against extreme upscaling of tiny icons (<350px wide); normal 200-260 DPI crops fill the canvas cleanly
    if img_w_px < 350 and final_w > 0:
        eff_ppi = img_w_px / final_w
        if eff_ppi < 96.0:
            capped_w = max(box_w * 0.45, img_w_px / 96.0)
            if capped_w < final_w:
                final_w = capped_w
                final_h = final_w / aspect
                if final_h > box_h:
                    final_h = box_h
                    final_w = final_h * aspect

    left = box_l + (box_w - final_w) / 2.0
    top = box_t + (box_h - final_h) / 2.0
    slide.shapes.add_picture(str(image_path), Inches(left), Inches(top), width=Inches(final_w), height=Inches(final_h))
    return left, top, final_w, final_h


def _estimate_cell_lines(text: str, col_w_in: float, font_pt: float, pad_lr_in: float = 0.08) -> int:
    """Estimate wrapped line count for a table cell at font_pt inside col_w_in."""
    t = str(text or "").strip()
    if not t:
        return 1
    usable_w_pt = max(24.0, (col_w_in - pad_lr_in) * 72.0)
    # Latin avg char width ~0.55 * pt, CJK ~1.02 * pt; add 1.08 word-wrap margin
    eff_chars = sum(1.75 if ord(ch) > 127 else 1.0 for ch in t)
    chars_per_line = max(4.0, usable_w_pt / (font_pt * 0.56))
    lines = int(max(1, -(-int(eff_chars * 1.08 * 10) // int(chars_per_line * 10))))
    return max(lines, t.count("\n") + 1)


def _optimize_table_col_widths(all_rows: List[List[Any]], n_cols: int, box_w: float, font_pt: float) -> List[float]:
    """Choose column widths minimizing total wrapped row height while respecting min column width."""
    if n_cols <= 0:
        return []
    if n_cols == 1:
        return [box_w]
    col_lens = [4.0] * n_cols
    for r in all_rows:
        for ci in range(min(n_cols, len(r))):
            txt = str(r[ci] or "").strip()
            eff = sum(1.7 if ord(ch) > 127 else 1.0 for ch in txt)
            col_lens[ci] = max(col_lens[ci], min(38.0, eff + 2.0))
    tot = sum(col_lens)
    min_col = min(0.72, box_w / max(n_cols * 1.6, 1.0))
    widths = [max(min_col, box_w * (cl / tot)) for cl in col_lens]
    scale = box_w / sum(widths)
    widths = [w * scale for w in widths]
    # Three rebalancing passes: transfer spare width from 1-line cols to wrapping cols
    for _ in range(3):
        max_lines_col = [max((_estimate_cell_lines(str(r[ci]) if ci < len(r) else "", widths[ci], font_pt) for r in all_rows), default=1) for ci in range(n_cols)]
        donors = [ci for ci in range(n_cols) if max_lines_col[ci] == 1 and widths[ci] > min_col + 0.20]
        receivers = [ci for ci in range(n_cols) if max_lines_col[ci] >= 2]
        if not donors or not receivers:
            break
        pool = 0.0
        for ci in donors:
            spare = min(0.32, (widths[ci] - min_col) * 0.32)
            widths[ci] -= spare
            pool += spare
        share = pool / len(receivers)
        for ci in receivers:
            widths[ci] += share
    return widths


def _estimate_table_row_heights_in(
    all_rows: List[List[Any]],
    col_widths_in: List[float],
    font_pt: float,
    pad_y_in: float = 0.07,
    line_mult: float = 1.24,
) -> List[float]:
    """Estimate LibreOffice-rendered row heights in inches (including cell padding & wrapping)."""
    n_cols = len(col_widths_in)
    line_h_in = (font_pt * line_mult) / 72.0
    heights: List[float] = []
    min_row_h = 0.25 if pad_y_in <= 0.03 else 0.28
    for ri, r in enumerate(all_rows):
        max_ln = 1
        for ci in range(n_cols):
            val = str(r[ci]) if ci < len(r) else ""
            max_ln = max(max_ln, _estimate_cell_lines(val, col_widths_in[ci], font_pt))
        base_h = max_ln * line_h_in + pad_y_in + (0.03 if ri == 0 else 0.0)
        heights.append(round(max(min_row_h, base_h * 1.05), 3))
    return heights


def _row_is_referenced_in_text(row: List[Any], ref_text: str) -> bool:
    """Return True if distinctive numeric/label tokens from `row` appear in claim/bullets/notes."""
    if not ref_text:
        return False
    ref_low = ref_text.lower()
    for cell in row:
        cs = str(cell or "").strip()
        if not cs:
            continue
        # Distinctive decimal or multi-digit numeric values
        for m in re.finditer(r"\d+\.\d+|\b\d{2,}\b", cs):
            if m.group(0) in ref_low:
                return True
        if len(cs) >= 4 and not re.match(r"^[\d.,\s+-−]+$", cs) and cs.lower() in ref_low:
            return True
    return False


def _add_clean_table(
    slide: Any,
    table_data: Dict[str, Any],
    box_l: float,
    box_t: float,
    box_w: float,
    box_h: float,
    font_name: Optional[str],
    header_rgb: Tuple[int, int, int] = (24, 58, 98),
    min_table_pt: float = MIN_TABLE_PT,
    referenced_text: str = "",
) -> Tuple[bool, float, float, List[List[Any]]]:
    """Render a clean >=14pt table without silent row loss.

    Ordered escalation when tight:
      1. Optimize column widths & step down 15pt -> 14.5pt -> 14pt (strict >= 14pt floor).
      2. Compress cell padding & tighten line spacing (1.24 -> 1.12 -> 1.04; space_before/after=0).
      3. Only as an absolute last resort when rows physically cannot fit on a single slide,
         move ONLY unreferenced secondary rows to speaker notes (NEVER silently dropping a
         row mentioned in claim/bullets/notes or the bottom row when 'bottom/last row' is cited!).

    Returns (overflow, font_pt, actual_rendered_h_in, omitted_rows).
    """
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt

    headers = table_data.get("headers") or []
    rows = list(table_data.get("rows") or [])
    if not headers and rows:
        headers = [f"Col {i+1}" for i in range(len(rows[0]))]
    n_cols = max(len(headers), max((len(r) for r in rows), default=0))
    if n_cols == 0 or (not headers and not rows):
        return False, min_table_pt, 0.0, []

    # Step 1 & 2: Try progressive (font_pt, pad_y_in, line_mult) tiers keeping ALL rows intact at >=14pt!
    floor_pt = max(14.0, min_table_pt)
    all_rows_full = ([headers] if headers else []) + rows
    tiers = [
        (15.0, 0.07, 1.24),
        (14.5, 0.06, 1.20),
        (floor_pt, 0.05, 1.18),
        (floor_pt, 0.03, 1.10),
        (floor_pt, 0.02, 1.03),
    ]
    font_pt = floor_pt
    pad_y_in = 0.02
    line_mult = 1.03
    col_widths = _optimize_table_col_widths(all_rows_full, n_cols, box_w, font_pt)
    row_heights = _estimate_table_row_heights_in(all_rows_full, col_widths, font_pt, pad_y_in=pad_y_in, line_mult=line_mult)
    for cand_pt, cand_pad, cand_lm in tiers:
        if cand_pt < floor_pt:
            continue
        cw = _optimize_table_col_widths(all_rows_full, n_cols, box_w, cand_pt)
        rh = _estimate_table_row_heights_in(all_rows_full, cw, cand_pt, pad_y_in=cand_pad, line_mult=cand_lm)
        if sum(rh) <= box_h * 1.06:
            font_pt, pad_y_in, line_mult = cand_pt, cand_pad, cand_lm
            col_widths, row_heights = cw, rh
            break

    kept_rows = list(rows)
    omitted_rows: List[List[Any]] = []

    # Step 3: Only omit unreferenced middle/secondary rows if even ultra-compact 14pt overflows box_h * 1.14!
    # NEVER drop a row whose values appear in claim/bullets/notes, and protect bottom row if 'bottom/last row' is referenced!
    if sum(row_heights) > box_h * 1.14 and len(kept_rows) > 6:
        ref_low = (referenced_text or "").lower()
        protect_last = bool(re.search(r"\b(?:bottom|last|final)\s+row\b|最后一行", ref_low))
        while sum(row_heights) > box_h * 1.12 and len(kept_rows) > 4:
            drop_idx = None
            # Pick the last unreferenced non-protected row first
            for cand_i in range(len(kept_rows) - 1, -1, -1):
                if protect_last and cand_i == len(kept_rows) - 1:
                    continue
                if not _row_is_referenced_in_text(kept_rows[cand_i], referenced_text):
                    drop_idx = cand_i
                    break
            if drop_idx is None:
                # All remaining rows are referenced in claim/notes -> keep them intact instead of contradicting the talk!
                break
            omitted_rows.insert(0, kept_rows.pop(drop_idx))
            col_widths = _optimize_table_col_widths(([headers] if headers else []) + kept_rows, n_cols, box_w, font_pt)
            row_heights = _estimate_table_row_heights_in(([headers] if headers else []) + kept_rows, col_widths, font_pt, pad_y_in=pad_y_in, line_mult=line_mult)

    n_rows = (1 if headers else 0) + len(kept_rows)
    # Proportionally tighten nominal XML row heights when ultra-compact table slightly exceeds box_h (keeps >=0.24in/row and avoids colliding with caption box)
    if sum(row_heights) > box_h and box_h > 1.2:
        scale_h = max(0.82, (box_h - 0.04) / max(sum(row_heights), 0.1))
        row_heights = [round(max(0.24, h * scale_h), 3) for h in row_heights]
    actual_h = sum(row_heights)
    overflow = actual_h > box_h * 1.12

    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(box_l), Inches(box_t), Inches(box_w), Inches(actual_h))
    tbl = tbl_shape.table

    for ci in range(n_cols):
        tbl.columns[ci].width = Inches(col_widths[ci])
    for ri in range(n_rows):
        tbl.rows[ri].height = Inches(row_heights[ri])

    pad_tb = Inches(0.015 if pad_y_in <= 0.025 else (0.022 if pad_y_in <= 0.04 else 0.032))
    pad_lr = Inches(0.045)
    tight_ls = 1.0 if line_mult <= 1.12 else 1.08

    row_offset = 0
    if headers:
        for ci in range(n_cols):
            cell = tbl.cell(0, ci)
            cell.margin_top = pad_tb
            cell.margin_bottom = pad_tb
            cell.margin_left = pad_lr
            cell.margin_right = pad_lr
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(*header_rgb)
            cell.text_frame.word_wrap = True
            p0 = cell.text_frame.paragraphs[0]
            p0.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            p0.line_spacing = tight_ls
            p0.space_before = Pt(0)
            p0.space_after = Pt(0)
            _write_math_runs_to_paragraph(
                p0,
                str(headers[ci]) if ci < len(headers) else "",
                font_pt=font_pt,
                font_name=font_name,
                bold=True,
                color_rgb=(255, 255, 255),
            )
        row_offset = 1

    for ri, r in enumerate(kept_rows):
        bg = RGBColor(244, 247, 251) if ri % 2 == 1 else RGBColor(255, 255, 255)
        for ci in range(n_cols):
            cell = tbl.cell(ri + row_offset, ci)
            cell.margin_top = pad_tb
            cell.margin_bottom = pad_tb
            cell.margin_left = pad_lr
            cell.margin_right = pad_lr
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.text_frame.word_wrap = True
            p0 = cell.text_frame.paragraphs[0]
            p0.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            p0.line_spacing = tight_ls
            p0.space_before = Pt(0)
            p0.space_after = Pt(0)
            _write_math_runs_to_paragraph(
                p0,
                str(r[ci]) if ci < len(r) else "",
                font_pt=font_pt,
                font_name=font_name,
                bold=False,
                color_rgb=(30, 38, 48),
            )

    return overflow, font_pt, round(actual_h, 3), omitted_rows


def _add_caption_or_source_box(
    slide: Any,
    text: str,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    font_name: Optional[str],
    font_pt: float = MIN_CAPTION_PT,
    italic: bool = False,
    color_rgb: Tuple[int, int, int] = (48, 58, 72),
    is_source_line: bool = False,
    prs: Optional[Any] = None,
) -> None:
    from pptx.util import Inches

    if not text.strip():
        return
    min_floor = MIN_SOURCE_PT if is_source_line else MIN_CAPTION_PT
    eff_pt = max(min_floor, font_pt)
    eff_color = color_rgb
    if prs is not None:
        bg_rgb = _get_background_rgb_behind(prs, slide, left_in, top_in, width_in, height_in)
        eff_color = pick_high_contrast_text_rgb(bg_rgb, preferred_dark=color_rgb, preferred_light=(241, 245, 249))
    tb = slide.shapes.add_textbox(Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    _write_math_runs_to_paragraph(
        p,
        text.strip(),
        font_pt=eff_pt,
        font_name=font_name,
        bold=False,
        italic=italic,
        color_rgb=eff_color,
    )


def _maybe_auto_split_slides(slides: List[Dict[str, Any]], max_slides: Optional[int], auto_split: bool) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Split oversized bullet slides (when auto_split) OR oversized >8-row table slides cleanly within max_slides."""
    result: List[Dict[str, Any]] = []
    splits_log: List[Dict[str, Any]] = []
    budget_extra = (max_slides - len(slides)) if max_slides else 10

    for sl in slides:
        vis = sl.get("visual") or {}
        tdata = vis.get("table_data") if vis.get("kind") == "table" else None
        trows = (tdata or {}).get("rows") or []
        # Always split an oversized table (>8 data rows) across 2 slides when budget allows so ZERO rows are truncated!
        if budget_extra > 0 and len(trows) >= 9:
            mid_r = (len(trows) + 1) // 2
            sl1 = json.loads(json.dumps(sl))
            sl2 = json.loads(json.dumps(sl))
            sl1["title"] = f"{sl.get('title', '')} (1/2)"
            sl1["visual"]["table_data"]["rows"] = trows[:mid_r]
            sl2["slide_id"] = f"{sl.get('slide_id', 'S00')}B"
            sl2["title"] = f"{sl.get('title', '')} (2/2)"
            sl2["visual"]["table_data"]["rows"] = trows[mid_r:]
            sl2["bullets"] = (sl.get("bullets") or [])[-1:]
            result.extend([sl1, sl2])
            budget_extra -= 1
            splits_log.append({"original_slide_id": sl.get("slide_id"), "reason": f"auto_split_large_table ({len(trows)} rows -> {mid_r}+{len(trows)-mid_r})"})
            continue

        bullets = sl.get("bullets") or []
        total_chars = sum(len(b) for b in bullets) + len(sl.get("claim", ""))
        has_visual = bool(vis.get("image_path") or tdata)
        char_thresh = 420 if has_visual else 640
        if auto_split and budget_extra > 0 and len(bullets) >= 5 and total_chars > char_thresh:
            mid = len(bullets) // 2
            sl1 = json.loads(json.dumps(sl))
            sl2 = json.loads(json.dumps(sl))
            sl1["title"] = f"{sl['title']} (1/2)"
            sl1["bullets"] = bullets[:mid]
            sl2["slide_id"] = f"{sl.get('slide_id', 'S00')}B"
            sl2["title"] = f"{sl['title']} (2/2)"
            sl2["bullets"] = bullets[mid:]
            if has_visual:
                sl2["visual"] = {"kind": "none"}
                sl2["layout_hint"] = "title_and_body"
            result.extend([sl1, sl2])
            budget_extra -= 1
            splits_log.append({"original_slide_id": sl.get("slide_id"), "reason": f"auto_split_overflow_prevention ({total_chars} chars, {len(bullets)} bullets)"})
        else:
            result.append(sl)
    return result, splits_log


def _compute_tight_top_text_height(
    claim: str,
    bullets: List[str],
    width_in: float,
    min_h_in: float,
    max_h_in: float,
    start_pt: float = 15.0,
    for_table: bool = False,
    keep_min_bullets: int = 2,
) -> Tuple[float, float, bool, List[str]]:
    """Return (box_h_in, chosen_font_pt, overflow, kept_bullets) with LibreOffice-safe clearance so figures/tables below NEVER overlap text."""
    kept = list(bullets)
    eff_min_b = min(keep_min_bullets, len(kept))
    # Use 94% effective width to absorb host font-substitution metric widening in LibreOffice
    eff_w = max(1.5, width_in * 0.94)
    pt, ov, used_pt, _ = _choose_fitting_body_font(claim, kept, eff_w, max_h_in, start_pt=start_pt, para_gap_pt=3.0)
    pad_mult = 1.14 if for_table else 1.12
    pad_pt = 14.0 if for_table else 12.0
    needed_in = (used_pt * pad_mult + pad_pt) / 72.0
    while needed_in > max_h_in and len(kept) > eff_min_b:
        kept.pop()
        pt, ov, used_pt, _ = _choose_fitting_body_font(claim, kept, eff_w, max_h_in, start_pt=min(start_pt, 14.5), para_gap_pt=3.0)
        needed_in = (used_pt * pad_mult + pad_pt) / 72.0
    # Never clamp box_h below actual needed height (up to 1.45x max_h_in), preventing picture/table below from covering bottom lines
    soft_cap = max(max_h_in * 1.45, min_h_in)
    box_h = max(min_h_in, min(soft_cap, needed_in))
    return round(box_h, 3), pt, ov, kept


def _update_existing_table_run_level(
    tbl_shape: Any,
    table_data: Dict[str, Any],
    font_name: Optional[str] = None,
    min_table_pt: float = MIN_TABLE_PT,
    strip_generic_font: bool = False,
) -> Tuple[bool, int, float]:
    """Update an existing table in-place with math runs, >=14pt floor, and accurate LibreOffice height estimation.

    Returns (updated, cells_modified, est_rendered_h_in).
    """
    from pptx.util import Inches

    emu = 914400.0
    headers = table_data.get("headers") or []
    rows = table_data.get("rows") or []
    n_rows = (1 if headers else 0) + len(rows)
    n_cols = max(len(headers), max((len(r) for r in rows), default=0))
    tbl = tbl_shape.table
    if len(tbl.rows) != n_rows or len(tbl.columns) != n_cols:
        return False, 0, tbl_shape.height / emu

    all_rows = ([headers] if headers else []) + list(rows)
    tbl_w_in = tbl_shape.width / emu
    target_pt = max(14.0, min_table_pt)

    # Optimize column widths so cells wrap cleanly at >=14pt without excessive vertical expansion
    opt_widths = _optimize_table_col_widths(all_rows, n_cols, tbl_w_in, target_pt)
    for ci in range(n_cols):
        tbl.columns[ci].width = Inches(opt_widths[ci])
    row_heights = _estimate_table_row_heights_in(all_rows, opt_widths, target_pt, pad_y_in=0.05)

    cells_modified = 0
    for ri, rvals in enumerate(all_rows):
        tbl.rows[ri].height = Inches(row_heights[ri])
        for ci in range(n_cols):
            new_val = str(rvals[ci]) if ci < len(rvals) else ""
            cell = tbl.cell(ri, ci)
            old_val = cell.text.strip()
            style = dict(_capture_run_style(cell.text_frame))
            if strip_generic_font and style.get("font_name") and style["font_name"].lower() in _GENERIC_MS_FONTS:
                style["font_name"] = None
            eff_font = font_name
            if style.get("font_name") and (not strip_generic_font or style["font_name"].lower() not in _GENERIC_MS_FONTS):
                eff_font = style["font_name"]
            orig_pt = (style["font_size"].pt if style.get("font_size") else target_pt)
            cell_pt = max(target_pt, orig_pt)

            cell.margin_top = Inches(0.03)
            cell.margin_bottom = Inches(0.03)
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.06)
            tf = cell.text_frame
            tf.word_wrap = True
            if not tf.paragraphs:
                tf.text = ""
            p0 = tf.paragraphs[0]
            for extra_p in list(tf.paragraphs)[1:]:
                extra_p._p.getparent().remove(extra_p._p)
            _write_math_runs_to_paragraph(
                p0,
                new_val,
                font_pt=cell_pt,
                font_name=eff_font,
                bold=True if ri == 0 else style.get("bold"),
                captured_style=style if style else None,
            )
            if old_val != new_val:
                cells_modified += 1

    est_rendered_h = round(sum(row_heights), 3)
    tbl_shape.height = Inches(est_rendered_h)
    return True, cells_modified, est_rendered_h


def _reorder_and_prune_slides(prs: Any, ordered_slides: List[Any]) -> bool:
    """Reorder prs.slides._sldIdLst to match ordered_slides 1-to-1 and drop any unreferenced leftover slides."""
    if not ordered_slides:
        return False
    sldIdLst = prs.slides._sldIdLst
    by_slide_id = {s.slide_id: el for s, el in zip(prs.slides, list(sldIdLst))}
    target_ids = [s.slide_id for s in ordered_slides if s.slide_id in by_slide_id]
    if not target_ids:
        return False
    current_ids = [s.slide_id for s in prs.slides]
    if current_ids == target_ids:
        return False
    for el in list(sldIdLst):
        sldIdLst.remove(el)
    for sid in target_ids:
        sldIdLst.append(by_slide_id[sid])
    return True


def _snapshot_slide_defects(slide: Any, valid_ref_ids: Optional[set] = None) -> Dict[str, Any]:
    """Capture original title, generic draft/placeholder tokens, invalid refs, and advisory overclaim hints before mutating a starting-deck slide."""
    orig_title = ""
    found_issues: List[str] = []
    advisory_hints: List[str] = []
    valid_refs = valid_ref_ids or set()
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                if sh.is_placeholder and sh.placeholder_format.idx == 0 and not orig_title:
                    orig_title = t[:100]
                if _DRAFT_SHAPE_RE.search(t):
                    found_issues.append(f"draft/placeholder token in '{sh.name}'")
                if valid_refs:
                    for raw_ref, cid in extract_ref_mentions(t):
                        if cid not in valid_refs and parent_ref_id(cid) not in valid_refs:
                            found_issues.append(f"ungrounded reference '{raw_ref}' in '{sh.name}'")
                m_oc = _GENERIC_OVERCLAIM_RE.search(t)
                if m_oc:
                    advisory_hints.append(f"advisory overclaim phrase '{m_oc.group(0)}' in '{sh.name}'")
                if len(t) > 550:
                    found_issues.append(f"verbatim long-paragraph dump ({len(t)} chars) in '{sh.name}'")
        if sh.has_table:
            tbd_cells = sum(
                1
                for r in sh.table.rows
                for c in r.cells
                if _DRAFT_TABLE_CELL_RE.search((c.text or "").strip())
            )
            if tbd_cells:
                found_issues.append(f"{tbd_cells} unverified/placeholder cell(s) in '{sh.name}'")
    return {
        "orig_title": orig_title,
        "issues": sorted(set(found_issues)),
        "advisory_hints": sorted(set(advisory_hints)),
    }


def _run_post_build_assertions(
    prs: Any,
    slides_spec: List[Dict[str, Any]],
    valid_ref_ids: Optional[set] = None,
) -> Dict[str, Any]:
    """Post-build assertions: body box area, slide bounds, zero draft leaks, dynamic ref validity, zero large overlaps, exact slide order."""
    from pptx.enum.shapes import PP_PLACEHOLDER as _PP_PH

    emu = 914400.0
    sw = prs.slide_width / emu
    sh_h = prs.slide_height / emu
    failures: List[str] = []
    leak_re = re.compile(
        r"(?:\bTBD\b|\bTODO\s*:|\bXXX\b|\bFIXME\b|\(DRAFT\)|\[(?:Placeholder|citation\s+needed|insert\b)[^\]]*\]|Click to add|\blorem\s+ipsum\b)",
        re.IGNORECASE,
    )
    valid_refs = valid_ref_ids or set()

    if len(prs.slides) != len(slides_spec):
        failures.append(f"slide_count_mismatch: pptx={len(prs.slides)} != slide_plan={len(slides_spec)}")

    for idx, slide in enumerate(prs.slides, start=1):
        spec = slides_spec[idx - 1] if idx <= len(slides_spec) else {}
        expected_title = (spec.get("title") or "").strip()
        actual_title = ""
        content_boxes: List[Tuple[str, Tuple[float, float, float, float]]] = []

        for shape in slide.shapes:
            l = shape.left / emu
            t = shape.top / emu
            w = shape.width / emu
            h = shape.height / emu
            is_ph = shape.is_placeholder
            ptype = shape.placeholder_format.type if is_ph else None
            is_title = is_ph and ptype in (_PP_PH.TITLE, _PP_PH.CENTER_TITLE)
            is_footer = is_ph and ptype in (_PP_PH.FOOTER, _PP_PH.DATE, _PP_PH.SLIDE_NUMBER)

            if shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if is_title and not actual_title:
                    actual_title = txt
                if txt and not is_footer:
                    m = leak_re.search(txt)
                    if m:
                        failures.append(f"Slide {idx} ({shape.name}): residual draft token '{m.group(0)}'")
                    if valid_refs:
                        for raw_ref, cid in extract_ref_mentions(txt):
                            if cid not in valid_refs and parent_ref_id(cid) not in valid_refs:
                                failures.append(f"Slide {idx} ({shape.name}): ungrounded ref '{raw_ref}' (not in evidence_index)")
                    is_body_ph = is_ph and ptype in (_PP_PH.BODY, _PP_PH.OBJECT) and shape.placeholder_format.idx < 10
                    if is_body_ph and len(txt) > 120 and (w * h) < 3.5:
                        failures.append(f"Slide {idx} ({shape.name}): body placeholder area too small ({w*h:.2f} sq in)")
                    if l < -0.15 or t < -0.15 or (l + w) > sw + 0.15 or (t + h) > sh_h + 0.15:
                        failures.append(f"Slide {idx} ({shape.name}): out-of-bounds ({l:.2f},{t:.2f},{w:.2f}x{h:.2f})")
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        ct = cell.text or ""
                        m = leak_re.search(ct)
                        if m:
                            failures.append(f"Slide {idx} ({shape.name} table): residual draft token '{m.group(0)}'")
                        if valid_refs and ct:
                            for raw_ref, cid in extract_ref_mentions(ct):
                                if cid not in valid_refs and parent_ref_id(cid) not in valid_refs:
                                    failures.append(f"Slide {idx} ({shape.name} table): ungrounded ref '{raw_ref}'")

            if not is_footer and w > 0.4 and h > 0.25 and (shape.has_table or shape.shape_type == 13 or (shape.has_text_frame and shape.text_frame.text.strip())):
                content_boxes.append((shape.name, (l, t, l + w, t + h)))

        def _norm_title_cmp(s: str) -> str:
            return re.sub(r"[_^{}]", "", s.replace("\u00A0", " ")).strip().lower()

        if expected_title and actual_title and _norm_title_cmp(expected_title)[:28] != _norm_title_cmp(actual_title)[:28]:
            failures.append(f"Slide {idx} order_mismatch: pptx_title='{actual_title[:40]}' != plan_title='{expected_title[:40]}'")

        for i in range(len(content_boxes)):
            for j in range(i + 1, len(content_boxes)):
                n1, (x0a, y0a, x1a, y1a) = content_boxes[i]
                n2, (x0b, y0b, x1b, y1b) = content_boxes[j]
                ix = max(0.0, min(x1a, x1b) - max(x0a, x0b))
                iy = max(0.0, min(y1a, y1b) - max(y0a, y0b))
                if ix * iy > 1.0:
                    failures.append(f"Slide {idx}: large overlap ({ix*iy:.2f} sq in) between '{n1}' and '{n2}'")

    return {"passed": len(failures) == 0, "failure_count": len(failures), "failures": failures}


def _build_figure_lookup(ev_index: Optional[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    """Build case-insensitive lookup table from ref_id / display / image stem to extracted figure dict."""
    lookup: Dict[str, Dict[str, Any]] = {}
    for fig in (ev_index or {}).get("figures") or []:
        ip = fig.get("image_path")
        if not ip:
            continue
        for key in (
            fig.get("ref_id"),
            fig.get("display"),
            (fig.get("ref_id") or "").replace(":", " "),
            (fig.get("ref_id") or "").replace(":", ""),
            Path(ip).stem,
        ):
            if key:
                lookup[str(key).strip().lower()] = fig
    return lookup


def _normalize_slide_visual(sl: Dict[str, Any], fig_lookup: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
    """Tolerate common weak-model schema drift (visual.fig_id without image_path, top-level sl['table'] / sl['table_data'])."""
    vis = dict(sl.get("visual") or {})

    # 1. Normalize top-level table / table_data or visual.table into visual.table_data
    if not vis.get("table_data"):
        raw_tbl = vis.get("table") or sl.get("table_data") or sl.get("table")
        if isinstance(raw_tbl, dict):
            headers = raw_tbl.get("headers") or raw_tbl.get("columns") or []
            rows = raw_tbl.get("rows") or raw_tbl.get("data") or []
            if headers or rows:
                vis["table_data"] = {
                    "headers": list(headers),
                    "rows": list(rows),
                    **({"unit_note": raw_tbl["unit_note"]} if raw_tbl.get("unit_note") else {}),
                }
                if vis.get("kind") in (None, "", "none"):
                    vis["kind"] = "table"
        elif isinstance(raw_tbl, list) and len(raw_tbl) >= 2 and isinstance(raw_tbl[0], list):
            vis["table_data"] = {"headers": list(raw_tbl[0]), "rows": [list(r) for r in raw_tbl[1:] if isinstance(r, list)]}
            if vis.get("kind") in (None, "", "none"):
                vis["kind"] = "table"

    # 2. Resolve visual.fig_id / visual.ref_id / sl.fig_id to extracted image_path when missing or invalid
    cur_ip = vis.get("image_path")
    has_valid_ip = bool(cur_ip and Path(cur_ip).is_file())
    if not has_valid_ip and fig_lookup:
        cand_keys: List[str] = []
        for k in (vis.get("fig_id"), vis.get("ref_id"), sl.get("fig_id")):
            if k:
                cand_keys.append(str(k).strip().lower())
                norm_k = re.sub(r"\s+", " ", str(k).strip().lower())
                m_num = re.match(r"^(?:fig(?:ure)?|extended\s+data\s+fig(?:ure)?|supplementary\s+fig(?:ure)?)\.?\s*[:#]?\s*([s]?\d+[a-z]?)$", norm_k)
                if m_num:
                    cand_keys.append(f"fig:{m_num.group(1)}")
                    cand_keys.append(f"figure {m_num.group(1)}")
        # Only resolve if slide asks for a figure or explicitly gave fig_id
        wants_fig = (vis.get("kind") == "figure") or bool(vis.get("fig_id") or sl.get("fig_id"))
        if wants_fig:
            for ck in cand_keys:
                hit = fig_lookup.get(ck)
                if hit and hit.get("image_path") and Path(hit["image_path"]).is_file():
                    vis["kind"] = "figure"
                    vis["image_path"] = hit["image_path"]
                    if not vis.get("ref_id"):
                        vis["ref_id"] = hit.get("ref_id")
                    if not vis.get("caption"):
                        vis["caption"] = (hit.get("caption") or hit.get("display") or "")[:160]
                    break

    sl["visual"] = vis
    return vis


def build_pptx_deck(
    plan: Dict[str, Any],
    output_pptx: Path,
    template_path: Optional[Path],
    starting_deck_path: Optional[Path],
    env_caps: Optional[Dict[str, Any]],
    max_slides: Optional[int],
    auto_split: bool,
    valid_ref_ids: Optional[set] = None,
    case_profile: Optional[Dict[str, Any]] = None,
    ev_index: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import PP_PLACEHOLDER as _PP_PH
    from pptx.util import Inches, Pt

    emu = 914400.0
    deck_meta = plan.get("deck_meta") or {}
    language = deck_meta.get("language") or "en"
    min_body_pt = _detect_task_min_font_pt(case_profile)
    fig_lookup = _build_figure_lookup(ev_index)

    slides_spec, splits_log = _maybe_auto_split_slides(plan.get("slides") or [], max_slides, auto_split)

    mode = "builtin_clean"
    removed_template_slides = 0
    if starting_deck_path and starting_deck_path.is_file():
        prs = Presentation(str(starting_deck_path))
        mode = "starting_deck_adapt"
    elif template_path and template_path.is_file():
        prs = Presentation(str(template_path))
        removed_template_slides = _clear_existing_slides(prs)
        mode = "template_preserved"
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        mode = "builtin_clean"

    slide_w_in = prs.slide_width / emu
    slide_h_in = prs.slide_height / emu
    use_template_styling = mode in ("template_preserved", "starting_deck_adapt")
    resolved_font, font_mapping = _resolve_template_font(
        prs,
        starting_deck_path or template_path,
        env_caps,
        language=language,
    )
    safe_font = resolved_font
    # Theme-font inheritance strategy:
    # - Placeholder runs omit explicit <a:latin> (ph_font=None) so PowerPoint & LibreOffice inherit theme +mj-lt/+mn-lt cleanly!
    # - Newly added standalone textboxes/tables/captions/Source/equations use DrawingML '+mn-lt' to inherit template body theme font!
    ph_font = None if use_template_styling else safe_font
    standalone_font = "+mn-lt" if use_template_styling else safe_font
    minor_low = (font_mapping.get("minor_font") or safe_font or "").lower()
    is_serif_theme = any(h in minor_low for h in _SERIF_HINTS)
    math_fallback_font = _pick_math_fallback_font(safe_font, env_caps=env_caps, prefer_serif=is_serif_theme)
    # Populate generic cmap glyph-coverage context for active theme/host font (regular & bold variants)
    active_probe_font = font_mapping.get("minor_font") or font_mapping.get("major_font") or safe_font
    _prev_cmap_ctx = dict(_ACTIVE_FONT_CMAP_CONTEXT)
    _ACTIVE_FONT_CMAP_CONTEXT["regular_cmap"] = get_font_cmap(active_probe_font, bold=False)
    _ACTIVE_FONT_CMAP_CONTEXT["bold_cmap"] = get_font_cmap(active_probe_font, bold=True) or _ACTIVE_FONT_CMAP_CONTEXT["regular_cmap"]
    _ACTIVE_FONT_CMAP_CONTEXT["prefer_serif"] = is_serif_theme
    _ACTIVE_FONT_CMAP_CONTEXT["installed_fonts"] = (env_caps or {}).get("installed_fonts") or None
    strip_stray_generic = (
        use_template_styling
        and (font_mapping.get("major_font") or "").lower() not in ("arial", "calibri")
        and (font_mapping.get("minor_font") or "").lower() not in ("arial", "calibri")
    )
    canonical_title = _get_canonical_content_title_spec(prs) if use_template_styling else None

    # Built-in theme palette (only used when NO template is given)
    NAVY = (20, 52, 92)
    ACCENT = (37, 99, 166)
    TEXT_DARK = (30, 38, 48)
    MUTED = (68, 80, 94)
    DIVIDER = (210, 218, 228)

    slide_logs: List[Dict[str, Any]] = []
    starting_deck_edits: List[Dict[str, Any]] = []
    equations_log: List[Dict[str, Any]] = []
    warnings: List[str] = []
    ordered_slides: List[Any] = []

    for s_idx, sl in enumerate(slides_spec, start=1):
        op = (sl.get("operation") or "create").lower()
        src_idx = sl.get("source_slide_index")

        if mode == "starting_deck_adapt" and op == "keep" and src_idx is not None and 0 <= src_idx < len(prs.slides):
            ordered_slides.append(prs.slides[src_idx])
            slide_logs.append({"slide_number": s_idx, "slide_id": sl.get("slide_id"), "action": "kept_starting_slide", "source_slide_index": src_idx})
            starting_deck_edits.append({"slide_id": sl.get("slide_id"), "source_slide_index": src_idx, "action": "kept_unchanged", "original_issue": "none", "resolution": "Kept starting-deck slide unchanged."})
            continue

        vis = _normalize_slide_visual(sl, fig_lookup)
        img_path_str = vis.get("image_path")
        img_path = Path(img_path_str) if img_path_str else None
        subpanel_req = (vis.get("subpanel") or "").strip().lower()
        if img_path and img_path.is_file() and subpanel_req in ("left", "right", "top", "bottom"):
            cand_sub = img_path.with_name(f"{img_path.stem}_{subpanel_req}{img_path.suffix}")
            if cand_sub.is_file():
                img_path = cand_sub
            else:
                try:
                    from PIL import Image
                    with Image.open(img_path) as im_full:
                        fw, fh = im_full.size
                        if subpanel_req == "left":
                            box = (0, 0, int(fw * 0.50), fh)
                        elif subpanel_req == "right":
                            box = (int(fw * 0.50), 0, fw, fh)
                        elif subpanel_req == "top":
                            box = (0, 0, fw, int(fh * 0.50))
                        else:
                            box = (0, int(fh * 0.50), fw, fh)
                        im_full.crop(box).save(cand_sub)
                    img_path = cand_sub
                except Exception:
                    pass
        has_image = bool(img_path and img_path.is_file())
        if img_path_str and not has_image:
            warnings.append(f"{sl.get('slide_id')}: visual image_path not found: {img_path_str}")
        img_ar, img_w_px, img_h_px = _get_image_aspect_ratio(img_path) if has_image else (1.5, 0, 0)
        is_wide_fig = has_image and img_ar >= WIDE_FIGURE_AR

        has_table = bool(vis.get("kind") == "table" and vis.get("table_data"))
        right_bullets = [b.strip() for b in (sl.get("right_column_bullets") or []) if b and b.strip()]
        has_right_col = bool(right_bullets)
        equations = sl.get("equations") or []

        role = (sl.get("role") or "").lower()
        hint = (sl.get("layout_hint") or "auto").lower()
        title_text = (sl.get("title") or "").strip()
        claim_text = (sl.get("claim") or "").strip()
        bullets = [b.strip() for b in (sl.get("bullets") or []) if b and b.strip()]
        planned_bullets_count = len(bullets) + len(right_bullets)
        # ZERO silent loss: if a slide also has a figure or table alongside right_column_bullets, merge them into bullets cleanly!
        if has_right_col and (has_image or has_table):
            bullets = bullets + right_bullets
            right_bullets = []
            has_right_col = False
        max_source_chars = 84 if slide_w_in < 11.0 else 108
        ev_footer = _format_evidence_footer(sl, max_chars=max_source_chars)
        notes_text = _format_notes(sl.get("notes"))

        is_updating_existing = (
            mode == "starting_deck_adapt"
            and op == "update"
            and src_idx is not None
            and 0 <= src_idx < len(prs.slides)
        )

        orig_snapshot: Dict[str, Any] = {}
        if is_updating_existing:
            slide = prs.slides[src_idx]
            orig_snapshot = _snapshot_slide_defects(slide, valid_ref_ids=valid_ref_ids)
            layout = slide.slide_layout
            layout_reason = f"updated_existing:{layout.name}"
        elif mode == "builtin_clean":
            blank_idx = 6 if len(prs.slide_layouts) > 6 else len(prs.slide_layouts) - 1
            layout = prs.slide_layouts[blank_idx]
            slide = prs.slides.add_slide(layout)
            layout_reason = "builtin_clean_16_9"
        else:
            layout, layout_reason = _select_template_layout(prs, sl, has_image, has_table, has_right_col, image_ar=img_ar)
            slide = prs.slides.add_slide(layout)

        ordered_slides.append(slide)

        # Clean up stale draft non-placeholder shapes when updating a starting-deck slide
        existing_table_shape = None
        if is_updating_existing:
            explicit_remove = {n.strip().lower() for n in (sl.get("remove_draft_shapes") or []) if n}
            for sh in list(slide.shapes):
                if sh.is_placeholder:
                    continue
                if sh.has_table:
                    existing_table_shape = sh
                    continue
                sh_txt = sh.text_frame.text.strip() if sh.has_text_frame else ""
                should_rm = (
                    sh.name.strip().lower() in explicit_remove
                    or "draft" in sh.name.lower()
                    or "todo" in sh.name.lower()
                    or bool(_DRAFT_SHAPE_RE.search(sh_txt))
                )
                if should_rm:
                    el = sh._element
                    el.getparent().remove(el)
                    starting_deck_edits.append(
                        {
                            "slide_id": sl.get("slide_id"),
                            "source_slide_index": src_idx,
                            "action": "removed_draft_shape",
                            "shape_name": sh.name,
                            "removed_text_preview": sh_txt[:90],
                        }
                    )
            # If the slide no longer wants a table (e.g., replaced by figure), remove stale draft table
            if existing_table_shape is not None and not has_table:
                el = existing_table_shape._element
                el.getparent().remove(el)
                starting_deck_edits.append(
                    {
                        "slide_id": sl.get("slide_id"),
                        "source_slide_index": src_idx,
                        "action": "removed_stale_table",
                        "shape_name": existing_table_shape.name,
                    }
                )
                existing_table_shape = None

        safe_bottom_in = _compute_safe_bottom_in(prs, layout) if use_template_styling else (slide_h_in - 0.55)
        source_bar_h = 0.38
        content_bottom_in = safe_bottom_in - source_bar_h - 0.14
        overflow_flag = False
        used_font_pt = 16.0
        arrangement = "standard"
        evicted_bullets_count = 0
        omitted_table_rows_count = 0
        rendered_right_col_count = 0
        rendered_equations_count = 0

        def _append_backup_bullets_to_notes(extra_bullets: List[str]) -> None:
            nonlocal notes_text, evicted_bullets_count
            if not extra_bullets:
                return
            evicted_bullets_count += len(extra_bullets)
            prose = "; ".join(_strip_bullet_prefix(b) for b in extra_bullets if b.strip())
            if not prose:
                return
            block = f"[Q&A Backup] Additional supporting detail: {prose}"
            notes_text = f"{notes_text}\n\n{block}" if notes_text else block

        def _append_omitted_rows_to_notes(omitted: List[List[Any]], headers_list: List[Any]) -> None:
            nonlocal notes_text, omitted_table_rows_count
            if not omitted:
                return
            omitted_table_rows_count += len(omitted)
            total_planned_r = len((vis.get("table_data") or {}).get("rows") or [])
            kept_r = max(0, total_planned_r - len(omitted))
            # Sync table_subset_note immediately so evidence_map.json NEVER falsely claims 'Full Table'!
            vis["table_subset_note"] = (
                f"Showing {kept_r} of {total_planned_r} planned data rows on-slide ({len(omitted)} secondary row(s) moved to speaker notes)."
            )
            hdr_str = " | ".join(str(h) for h in headers_list) if headers_list else ""
            row_lines = [" | ".join(str(c) for c in r) for r in omitted]
            block = "[Q&A Backup] Additional table rows moved off-slide due to height cap:\n"
            if hdr_str:
                block += hdr_str + "\n"
            block += "\n".join(row_lines)
            notes_text = f"{notes_text}\n\n{block}" if notes_text else block
            warnings.append(
                f"{sl.get('slide_id')}: omitted {len(omitted)}/{total_planned_r} table data row(s) to notes; condense top text or split table across 2 slides."
            )

        # --- Built-in clean academic layout ---
        if mode == "builtin_clean":
            if role == "title" or hint == "title":
                band = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(0.28), Inches(slide_h_in))
                band.fill.solid()
                band.fill.fore_color.rgb = RGBColor(*NAVY)
                band.line.fill.background()

                tb = slide.shapes.add_textbox(Inches(0.95), Inches(1.45), Inches(slide_w_in - 1.6), Inches(1.85))
                tf = tb.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                _write_math_runs_to_paragraph(p, title_text, font_pt=(34 if len(title_text) < 75 else 28), font_name=safe_font, bold=True, color_rgb=NAVY)

                sub_line, meta_lines = _dedup_cover_lines(
                    title_text,
                    claim_text,
                    deck_meta.get("subtitle", ""),
                    deck_meta.get("authors"),
                    deck_meta.get("venue_or_date"),
                    deck_meta.get("audience"),
                    bullets,
                )
                if sub_line:
                    sub_tb = slide.shapes.add_textbox(Inches(0.95), Inches(3.50), Inches(slide_w_in - 1.8), Inches(1.25))
                    stf = sub_tb.text_frame
                    stf.word_wrap = True
                    sp = stf.paragraphs[0]
                    _write_math_runs_to_paragraph(sp, sub_line, font_pt=19.0, font_name=safe_font, bold=False, color_rgb=ACCENT)

                if meta_lines:
                    mtb = slide.shapes.add_textbox(Inches(0.95), Inches(4.90), Inches(slide_w_in - 1.8), Inches(1.80))
                    mtf = mtb.text_frame
                    mtf.word_wrap = True
                    for mi, ml in enumerate(meta_lines[:4]):
                        mp = mtf.paragraphs[0] if mi == 0 else mtf.add_paragraph()
                        mp.space_after = Pt(6)
                        _write_math_runs_to_paragraph(mp, ml, font_pt=max(14.5, min_body_pt), font_name=safe_font, bold=False, color_rgb=MUTED)
                arrangement = "cover_dedup"
            else:
                t_tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.30), Inches(slide_w_in - 1.2), Inches(0.75))
                ttf = t_tb.text_frame
                ttf.word_wrap = True
                tp = ttf.paragraphs[0]
                t_pt, _ = _fit_title_geometry_and_pt(prs, slide, None, title_text, 0.6, 0.30, slide_w_in - 1.2, 0.75, role)
                _write_math_runs_to_paragraph(tp, title_text, font_pt=t_pt, font_name=safe_font, bold=True, color_rgb=NAVY)

                rule = slide.shapes.add_shape(1, Inches(0.6), Inches(1.10), Inches(slide_w_in - 1.2), Inches(0.03))
                rule.fill.solid()
                rule.fill.fore_color.rgb = RGBColor(*DIVIDER)
                rule.line.fill.background()

                content_top = 1.26
                eq_band_h = _estimate_equations_band_height_in(equations, slide_w_in - 1.2) if equations else 0.0
                eff_bottom = content_bottom_in - (eq_band_h + 0.12 if eq_band_h else 0.0)
                content_h = max(1.8, eff_bottom - content_top)

                if has_image:
                    cap_text = _concise_caption(vis.get("caption") or "", max_chars=112)
                    if vis.get("is_schematic") and cap_text and "schematic" not in cap_text.lower() and "示意" not in cap_text:
                        cap_text = _concise_caption(f"[Schematic] {cap_text}", max_chars=112)
                    cap_h = 0.62 if cap_text else 0.0
                    full_w = slide_w_in - 1.2

                    if is_wide_fig:
                        arrangement = f"top_bottom_wide(ar={img_ar})"
                        top_h, body_pt, overflow_flag, kept_tb = _compute_tight_top_text_height(
                            claim_text, bullets[:3], full_w, min_h_in=0.68, max_h_in=content_h * 0.39, start_pt=15.0, for_table=False
                        )
                        if len(kept_tb) < len(bullets):
                            _append_backup_bullets_to_notes(bullets[len(kept_tb):])
                        used_font_pt = body_pt
                        b_tb = slide.shapes.add_textbox(Inches(0.6), Inches(content_top), Inches(full_w), Inches(top_h))
                        _populate_text_frame(b_tb.text_frame, claim_text, kept_tb, body_pt, safe_font, claim_color_rgb=ACCENT, body_color_rgb=TEXT_DARK, para_gap_pt=3.5)

                        pic_top = content_top + top_h + 0.10
                        pic_h = max(1.8, eff_bottom - pic_top - cap_h - 0.06)
                        _, pt_y, _, pf_h = _add_picture_fit_contain(slide, img_path, 0.6, pic_top, full_w, pic_h)
                        if cap_text:
                            _add_caption_or_source_box(slide, cap_text, 0.6, pt_y + pf_h + 0.04, full_w, cap_h, safe_font, font_pt=MIN_CAPTION_PT, italic=True)
                    else:
                        arrangement = f"left_right_dynamic(ar={img_ar})"
                        # Give figure 58% of width so image is large and readable
                        left_w = (full_w - 0.30) * 0.42
                        right_l = 0.6 + left_w + 0.30
                        right_w = full_w - left_w - 0.30
                        body_pt, overflow_flag, _, _ = _choose_fitting_body_font(claim_text, bullets, left_w, content_h, start_pt=16.5, min_pt=min_body_pt)
                        used_font_pt = body_pt
                        b_tb = slide.shapes.add_textbox(Inches(0.6), Inches(content_top), Inches(left_w), Inches(content_h))
                        _populate_text_frame(b_tb.text_frame, claim_text, bullets, body_pt, safe_font, claim_color_rgb=ACCENT, body_color_rgb=TEXT_DARK, para_gap_pt=8.0)

                        pic_h = max(1.8, content_h - cap_h - 0.08)
                        _, pt_y, _, pf_h = _add_picture_fit_contain(slide, img_path, right_l, content_top, right_w, pic_h)
                        if cap_text:
                            _add_caption_or_source_box(slide, _concise_caption(cap_text, max_chars=108), right_l, pt_y + pf_h + 0.04, right_w, cap_h, safe_font, font_pt=MIN_CAPTION_PT, italic=True)
                elif has_table:
                    arrangement = "table_top_bottom"
                    full_w = slide_w_in - 1.2
                    top_h, body_pt, ov1, kept_tb = _compute_tight_top_text_height(
                        claim_text, bullets[:2], full_w, min_h_in=0.60, max_h_in=content_h * 0.32, start_pt=15.0, for_table=True
                    )
                    used_font_pt = body_pt
                    b_tb = slide.shapes.add_textbox(Inches(0.6), Inches(content_top), Inches(full_w), Inches(top_h))
                    _populate_text_frame(b_tb.text_frame, claim_text, kept_tb, body_pt, safe_font, claim_color_rgb=ACCENT, body_color_rgb=TEXT_DARK, para_gap_pt=4.0)
                    tbl_top = content_top + top_h + 0.14
                    cap_text = _concise_caption(vis.get("caption") or vis.get("table_data", {}).get("unit_note") or "", max_chars=112)
                    cap_h = 0.50 if cap_text else 0.0
                    tbl_h = max(1.6, eff_bottom - tbl_top - cap_h - 0.10)
                    ov2, _, actual_tbl_h, omitted_rows = _add_clean_table(
                        slide, vis["table_data"], 0.6, tbl_top, full_w, tbl_h, safe_font, header_rgb=NAVY, min_table_pt=min_body_pt,
                        referenced_text=f"{claim_text} {' '.join(bullets)} {notes_text}",
                    )
                    _append_omitted_rows_to_notes(omitted_rows, vis["table_data"].get("headers") or [])
                    overflow_flag = ov1 or ov2
                    if cap_text:
                        cap_top = min(eff_bottom - cap_h, tbl_top + actual_tbl_h + 0.06)
                        _add_caption_or_source_box(slide, cap_text, 0.6, cap_top, full_w, cap_h, safe_font, font_pt=MIN_CAPTION_PT, italic=True)
                elif has_right_col:
                    arrangement = "two_column"
                    col_w = (slide_w_in - 1.6) / 2.0
                    body_pt, ov1, _, _ = _choose_fitting_body_font(claim_text, bullets, col_w, content_h, start_pt=17.0)
                    r_pt, ov2, _, _ = _choose_fitting_body_font("", right_bullets, col_w, content_h, start_pt=body_pt)
                    used_font_pt = min(body_pt, r_pt)
                    overflow_flag = ov1 or ov2
                    ltb = slide.shapes.add_textbox(Inches(0.6), Inches(content_top), Inches(col_w), Inches(content_h))
                    _populate_text_frame(ltb.text_frame, claim_text, bullets, used_font_pt, safe_font, claim_color_rgb=ACCENT, body_color_rgb=TEXT_DARK, para_gap_pt=9.0)
                    rtb = slide.shapes.add_textbox(Inches(0.6 + col_w + 0.4), Inches(content_top), Inches(col_w), Inches(content_h))
                    _populate_text_frame(rtb.text_frame, "", right_bullets, used_font_pt, safe_font, body_color_rgb=TEXT_DARK, para_gap_pt=9.0)
                    rendered_right_col_count = len(right_bullets)
                else:
                    arrangement = "single_column_balanced"
                    start_pt = 19.5 if len(bullets) <= 3 else 18.0
                    gap_pt = 12.0 if len(bullets) <= 3 else 9.0
                    body_pt, overflow_flag, _, _ = _choose_fitting_body_font(claim_text, bullets, slide_w_in - 1.3, content_h, start_pt=start_pt)
                    used_font_pt = body_pt
                    b_tb = slide.shapes.add_textbox(Inches(0.65), Inches(content_top), Inches(slide_w_in - 1.3), Inches(content_h))
                    _populate_text_frame(b_tb.text_frame, claim_text, bullets, body_pt, safe_font, claim_color_rgb=ACCENT, body_color_rgb=TEXT_DARK, para_gap_pt=gap_pt)

                if eq_band_h > 0:
                    eq_res = _add_equations_band(slide, equations, 0.6, eff_bottom + 0.08, slide_w_in - 1.2, eq_band_h, safe_font, accent_rgb=NAVY, math_fallback_font=math_fallback_font)
                    rendered_equations_count = len(eq_res)
                    equations_log.append({"slide_id": sl.get("slide_id"), "equations": eq_res})

            if ev_footer:
                _add_caption_or_source_box(slide, ev_footer, 0.6, slide_h_in - 0.48, slide_w_in - 1.85, source_bar_h, safe_font, font_pt=MIN_SOURCE_PT, is_source_line=True)
            _add_caption_or_source_box(slide, f"{s_idx} / {len(slides_spec)}", slide_w_in - 1.15, slide_h_in - 0.48, 0.65, source_bar_h, safe_font, font_pt=MIN_SOURCE_PT, is_source_line=True)

        # --- Template-preserving & Starting-deck adaptation mode ---
        else:
            b, gmap = _classify_layout_placeholders(slide, slide_h_in=slide_h_in)
            title_ph = b["title"][0] if b["title"] else None
            sub_ph = b["subtitle"][0] if b["subtitle"] else None
            body_phs = b["body"]
            pic_phs = b["picture"]
            cite_phs = b["citation_bar"]

            # Reserve bottom zone above any dedicated template citation/metric bar
            used_citation_ph = False
            if cite_phs and role != "title":
                cph = cite_phs[0]
                cl, ct, cw, ch, cname = gmap[id(cph)]
                if ct > slide_h_in * 0.68:
                    content_bottom_in = min(content_bottom_in, ct - 0.12)
                # Populate dedicated template citation/metric bar cleanly at its TRUE layout coordinates
                is_metric_strip = bool((sl.get("metric_strip") or "").strip())
                bar_text = (sl.get("metric_strip") or ev_footer or "").strip()
                if bar_text:
                    bar_pt = max(MIN_METRIC_STRIP_PT, min_body_pt) if is_metric_strip else MIN_SOURCE_PT
                    # Render full metric_strip cleanly across 1-2 lines (never silently chop at 96 chars)
                    bar_display = _concise_caption(bar_text, max_chars=165 if is_metric_strip else max_source_chars)
                    bar_lines = max(1, estimate_text_lines(bar_display, max(1.5, cw - 0.16), bar_pt))
                    if is_metric_strip:
                        bar_h = max(ch, 0.40 if bar_lines == 1 else 0.68)
                        bar_t = min(ct, safe_bottom_in - bar_h)
                    else:
                        bar_h = max(min(ch, 0.40) if ch > 0.44 else ch, 0.38)
                        bar_t = safe_bottom_in - bar_h
                    if bar_t > slide_h_in * 0.64:
                        content_bottom_in = min(content_bottom_in, bar_t - 0.14)
                    _set_shape_bounds(cph, cl, bar_t, cw, bar_h)
                    cph_bg = _get_background_rgb_behind(prs, slide, cl, bar_t, cw, bar_h)
                    try:
                        if cph.fill and cph.fill.type == 1 and cph.fill.fore_color and cph.fill.fore_color.rgb is not None:
                            fc = cph.fill.fore_color.rgb
                            cph_bg = (int(fc[0]), int(fc[1]), int(fc[2]))
                    except Exception:
                        pass
                    cph_fg = pick_high_contrast_text_rgb(cph_bg, preferred_dark=(24, 38, 56), preferred_light=(255, 255, 255))
                    _populate_text_frame(
                        cph.text_frame,
                        "",
                        [bar_display],
                        bar_pt,
                        ph_font,
                        body_color_rgb=None if is_updating_existing else cph_fg,
                        use_native_bullets=False,
                        para_gap_pt=2.0,
                        preserve_run_style=is_updating_existing,
                        strip_bullet_prefix_for_all=True,
                        strip_generic_font=strip_stray_generic,
                    )
                    used_citation_ph = True
                else:
                    # Remove unused citation placeholder so empty "Click to add text" prompt never leaks
                    cph._element.getparent().remove(cph._element)
                    used_citation_ph = True
            elif cite_phs and role == "title":
                for cph in cite_phs:
                    cph._element.getparent().remove(cph._element)

            # 1. Fill Title placeholder (unified alignment across content slides + run-level edit on starting deck)
            if title_ph and title_ph.has_text_frame:
                tl, tt, tw, th, _ = gmap[id(title_ph)]
                # Lock content slide title position & alignment to canonical content layout if drifted
                target_align = None
                if role != "title" and hint != "section" and canonical_title is not None:
                    target_align = canonical_title["alignment"]
                    if abs(tl - canonical_title["left_in"]) > 0.15 or abs(tt - canonical_title["top_in"]) > 0.15:
                        tl = canonical_title["left_in"]
                        tt = canonical_title["top_in"]
                        tw = canonical_title["width_in"]
                        th = canonical_title["height_in"]
                        _set_shape_bounds(title_ph, tl, tt, tw, th)
                t_pt, th = _fit_title_geometry_and_pt(prs, slide, title_ph, title_text, tl, tt, tw, th, role)
                fallback_t_style = (canonical_title or {}).get("title_style") if (role != "title" and not is_updating_existing) else None
                dark_title_bg = _is_dark_background_behind(prs, slide, tl, tt, tw, th)
                _update_title_run_level(
                    title_ph,
                    title_text,
                    t_pt,
                    align=target_align,
                    preserve_style=is_updating_existing,
                    fallback_style=fallback_t_style,
                    font_name=ph_font,
                    force_light_color=dark_title_bg,
                    strip_generic_font=strip_stray_generic,
                )
                if is_updating_existing:
                    starting_deck_edits.append(
                        {"slide_id": sl.get("slide_id"), "source_slide_index": src_idx, "action": "run_level_title_edit", "shape_name": title_ph.name, "new_title": title_text}
                    )
            else:
                tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.32), Inches(slide_w_in - 1.2), Inches(0.78))
                tb.text_frame.word_wrap = True
                p = tb.text_frame.paragraphs[0]
                t_pt, _ = _fit_title_geometry_and_pt(prs, slide, None, title_text, 0.6, 0.32, slide_w_in - 1.2, 0.78, role)
                t_fg = pick_high_contrast_text_rgb(_get_background_rgb_behind(prs, slide, 0.6, 0.32, slide_w_in - 1.2, 0.78), preferred_dark=(20, 42, 72))
                _write_math_runs_to_paragraph(p, title_text, font_pt=t_pt, font_name=standalone_font, bold=True, color_rgb=t_fg)

            # Reserve equation callout strip & optional standalone metric strip height on content slides
            eq_band_h = _estimate_equations_band_height_in(equations, slide_w_in - 1.10) if (equations and role != "title") else 0.0
            standalone_metric_text = (sl.get("metric_strip") or "").strip() if (role != "title" and not used_citation_ph) else ""
            metric_display_text = _concise_caption(standalone_metric_text, max_chars=165) if standalone_metric_text else ""
            if metric_display_text:
                m_pt = max(MIN_METRIC_STRIP_PT, min_body_pt)
                m_lines = max(1, estimate_text_lines(metric_display_text, max(2.0, slide_w_in - 1.40), m_pt))
                metric_band_h = 0.44 if m_lines == 1 else 0.72
            else:
                metric_band_h = 0.0
            eff_content_bottom = content_bottom_in - (eq_band_h + 0.12 if eq_band_h else 0.0) - (metric_band_h + 0.10 if metric_band_h else 0.0)

            # 2. Title / Cover slide (deduplicated + non-overlapping fallback when template lacks subtitle PH)
            if role == "title" or hint == "title":
                sub_claim, meta_lines = _dedup_cover_lines(
                    title_text,
                    claim_text,
                    deck_meta.get("subtitle", ""),
                    deck_meta.get("authors"),
                    deck_meta.get("venue_or_date"),
                    deck_meta.get("audience"),
                    bullets,
                )
                target_ph = sub_ph if (sub_ph and sub_ph.has_text_frame) else (body_phs[0] if body_phs else None)
                if target_ph is not None:
                    sl_l, sl_t, sl_w, sl_orig_h, _ = gmap[id(target_ph)]
                    sl_h = min(sl_orig_h, max(1.6, safe_bottom_in - sl_t - 0.12))
                    _set_shape_bounds(target_ph, sl_l, sl_t, sl_w, sl_h)
                    sub_pt, overflow_flag, _, _ = _choose_fitting_body_font(sub_claim, meta_lines, sl_w, sl_h, start_pt=17.0, min_pt=max(14.0, min_body_pt))
                    used_font_pt = sub_pt
                    cover_bg = _get_background_rgb_behind(prs, slide, sl_l, sl_t, sl_w, sl_h)
                    cover_claim_fg = pick_high_contrast_text_rgb(cover_bg, preferred_dark=(24, 38, 56), preferred_light=(241, 245, 249))
                    cover_body_fg = pick_high_contrast_text_rgb(cover_bg, preferred_dark=(48, 60, 76), preferred_light=(226, 232, 240))
                    _populate_text_frame(
                        target_ph.text_frame,
                        sub_claim,
                        meta_lines,
                        sub_pt,
                        ph_font,
                        claim_color_rgb=cover_claim_fg,
                        body_color_rgb=cover_body_fg,
                        use_native_bullets=False,
                        para_gap_pt=6.0,
                        preserve_run_style=is_updating_existing,
                        strip_bullet_prefix_for_all=True,
                        strip_generic_font=strip_stray_generic,
                    )
                    if is_updating_existing:
                        starting_deck_edits.append(
                            {"slide_id": sl.get("slide_id"), "source_slide_index": src_idx, "action": "run_level_cover_subtitle_edit", "shape_name": target_ph.name}
                        )
                else:
                    # Template cover has ONLY a Title placeholder (e.g., 4:3 title-only layout):
                    # compact title upper-band so subtitle/meta textbox sits strictly BELOW with zero overlap!
                    if title_ph is not None:
                        tl, tt, tw, th, _ = gmap[id(title_ph)]
                        new_tt = min(tt, 1.10)
                        new_th = min(th, 2.25)
                        _set_shape_bounds(title_ph, tl, new_tt, tw, new_th)
                        sub_top = new_tt + new_th + 0.32
                        sub_left = tl
                        sub_w = tw
                    else:
                        sub_top = 3.55
                        sub_left = 0.75
                        sub_w = slide_w_in - 1.5
                    sub_h = max(1.5, safe_bottom_in - sub_top - 0.15)
                    tb = slide.shapes.add_textbox(Inches(sub_left), Inches(sub_top), Inches(sub_w), Inches(sub_h))
                    sub_pt, overflow_flag, _, _ = _choose_fitting_body_font(sub_claim, meta_lines, sub_w, sub_h, start_pt=16.5, min_pt=max(14.0, min_body_pt))
                    used_font_pt = sub_pt
                    sub_bg = _get_background_rgb_behind(prs, slide, sub_left, sub_top, sub_w, sub_h)
                    sub_fg = pick_high_contrast_text_rgb(sub_bg, preferred_dark=(24, 38, 56), preferred_light=(241, 245, 249))
                    _populate_text_frame(tb.text_frame, sub_claim, meta_lines, sub_pt, standalone_font, claim_color_rgb=sub_fg, body_color_rgb=sub_fg, use_native_bullets=False, para_gap_pt=7.0, strip_bullet_prefix_for_all=True)
                    from pptx.enum.text import PP_ALIGN

                    for p in tb.text_frame.paragraphs:
                        p.alignment = PP_ALIGN.CENTER
                arrangement = "cover_dedup"

            # 3. Content + Figure slide (P2 Aspect-Ratio-Driven Layout!)
            elif has_image:
                cap_text = _concise_caption(vis.get("caption") or "", max_chars=112)
                if vis.get("is_schematic") and cap_text and "schematic" not in cap_text.lower() and "示意" not in cap_text:
                    cap_text = _concise_caption(f"[Schematic] {cap_text}", max_chars=112)
                cap_h = 0.62 if cap_text else 0.0

                # Determine unified content box (left, top, width, height) from template placeholders
                if body_phs and pic_phs:
                    bl, bt, bw, bh, _ = gmap[id(body_phs[0])]
                    pl, pt_in, pw_in, ph_in, _ = gmap[id(pic_phs[0])]
                    full_l = min(bl, pl)
                    full_t = min(bt, pt_in)
                    full_r = max(bl + bw, pl + pw_in)
                    full_w = full_r - full_l
                    full_h = max(2.2, eff_content_bottom - full_t)

                    # Compare image area in template Picture slot vs full-width Top-Bottom for wide figures
                    slot_ar = pw_in / max(ph_in - cap_h - 0.06, 0.5)
                    use_top_bottom = is_wide_fig and (img_ar >= 1.80 or (img_ar / max(slot_ar, 0.1)) >= 1.35)

                    if use_top_bottom:
                        arrangement = f"template_top_bottom_wide(ar={img_ar})"
                        bph = body_phs[0]
                        is_obj_ph = bph.placeholder_format.type == _PP_PH.OBJECT
                        pic_phs[0]._element.getparent().remove(pic_phs[0]._element)
                        top_h, body_pt, overflow_flag, kept_tb = _compute_tight_top_text_height(
                            claim_text, bullets[:3], full_w, min_h_in=0.60, max_h_in=full_h * 0.30, start_pt=14.5, for_table=False
                        )
                        if len(kept_tb) < len(bullets):
                            _append_backup_bullets_to_notes(bullets[len(kept_tb):])
                        used_font_pt = body_pt
                        _set_shape_bounds(bph, full_l, full_t, full_w, top_h)
                        _populate_text_frame(bph.text_frame, claim_text, kept_tb, body_pt, ph_font, use_native_bullets=is_obj_ph, para_gap_pt=2.5, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                        pic_top = full_t + top_h + 0.10
                        pic_h = max(1.4, eff_content_bottom - pic_top - cap_h - 0.06)
                        _, iy, _, ih = _add_picture_fit_contain(slide, img_path, full_l, pic_top, full_w, pic_h)
                        if cap_text:
                            _add_caption_or_source_box(slide, cap_text, full_l, min(eff_content_bottom - cap_h, iy + ih + 0.04), full_w, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)
                    else:
                        arrangement = f"template_picture_slot(ar={img_ar})"
                        bph = body_phs[0]
                        pph = pic_phs[0]
                        is_obj_ph = bph.placeholder_format.type == _PP_PH.OBJECT
                        bh_eff = min(bh, max(1.6, eff_content_bottom - bt))
                        _set_shape_bounds(bph, bl, bt, bw, bh_eff)
                        body_pt, overflow_flag, _, _ = _choose_fitting_body_font(claim_text, bullets, bw, bh_eff, start_pt=16.5, min_pt=min_body_pt)
                        used_font_pt = body_pt
                        _populate_text_frame(bph.text_frame, claim_text, bullets, body_pt, ph_font, use_native_bullets=is_obj_ph, para_gap_pt=7.0, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)

                        ph_eff = min(ph_in, max(1.6, eff_content_bottom - pt_in))
                        pph._element.getparent().remove(pph._element)
                        _, iy, _, ih = _add_picture_fit_contain(slide, img_path, pl, pt_in, pw_in, max(1.3, ph_eff - cap_h - 0.06))
                        if cap_text:
                            _add_caption_or_source_box(slide, _concise_caption(cap_text, max_chars=108), pl, min(eff_content_bottom - cap_h, iy + ih + 0.04), pw_in, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)

                elif len(body_phs) >= 2:
                    lph, rph = body_phs[0], body_phs[1]
                    ll, lt, lw, lh, _ = gmap[id(lph)]
                    rl, rt, rw, rh, _ = gmap[id(rph)]
                    is_obj_ph = lph.placeholder_format.type == _PP_PH.OBJECT
                    full_l = min(ll, rl)
                    full_t = min(lt, rt)
                    full_w = max(ll + lw, rl + rw) - full_l
                    full_h = max(2.2, eff_content_bottom - full_t)

                    # Remove unused second body placeholder before placing figure
                    rph._element.getparent().remove(rph._element)
                    if is_updating_existing:
                        starting_deck_edits.append(
                            {"slide_id": sl.get("slide_id"), "source_slide_index": src_idx, "action": "replaced_placeholder_with_figure", "shape_name": rph.name, "figure_ref": vis.get("ref_id")}
                        )

                    if is_wide_fig:
                        arrangement = f"two_body_to_top_bottom_wide(ar={img_ar})"
                        top_h, body_pt, overflow_flag, kept_tb = _compute_tight_top_text_height(
                            claim_text, bullets[:3], full_w, min_h_in=0.60, max_h_in=full_h * 0.30, start_pt=14.5, for_table=False
                        )
                        if len(kept_tb) < len(bullets):
                            _append_backup_bullets_to_notes(bullets[len(kept_tb):])
                        used_font_pt = body_pt
                        _set_shape_bounds(lph, full_l, full_t, full_w, top_h)
                        _populate_text_frame(lph.text_frame, claim_text, kept_tb, body_pt, ph_font, use_native_bullets=is_obj_ph, para_gap_pt=2.5, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                        pic_top = full_t + top_h + 0.10
                        pic_h = max(1.4, eff_content_bottom - pic_top - cap_h - 0.06)
                        _, iy, _, ih = _add_picture_fit_contain(slide, img_path, full_l, pic_top, full_w, pic_h)
                        if cap_text:
                            _add_caption_or_source_box(slide, cap_text, full_l, min(eff_content_bottom - cap_h, iy + ih + 0.04), full_w, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)
                    else:
                        arrangement = f"two_body_left_right_dynamic(ar={img_ar})"
                        # Dynamic 42% text / 58% figure width split for high figure PPI
                        gap_x = 0.28
                        new_lw = (full_w - gap_x) * 0.42
                        new_rl = full_l + new_lw + gap_x
                        new_rw = full_w - new_lw - gap_x
                        _set_shape_bounds(lph, full_l, full_t, new_lw, full_h)
                        body_pt, overflow_flag, _, _ = _choose_fitting_body_font(claim_text, bullets, new_lw, full_h, start_pt=16.5, min_pt=min_body_pt)
                        used_font_pt = body_pt
                        _populate_text_frame(lph.text_frame, claim_text, bullets, body_pt, ph_font, use_native_bullets=is_obj_ph, para_gap_pt=7.0, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                        _, iy, _, ih = _add_picture_fit_contain(slide, img_path, new_rl, full_t, new_rw, max(1.4, full_h - cap_h - 0.06))
                        if cap_text:
                            _add_caption_or_source_box(slide, _concise_caption(cap_text, max_chars=108), new_rl, min(eff_content_bottom - cap_h, iy + ih + 0.04), new_rw, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)

                elif body_phs:
                    # Single body placeholder (e.g., 4:3 minimal template!) -> aspect-ratio-driven top-bottom OR dynamic left-right
                    bph = body_phs[0]
                    is_obj_ph = bph.placeholder_format.type == _PP_PH.OBJECT
                    orig_l, orig_t, orig_w, orig_bh, _ = gmap[id(bph)]
                    orig_h = min(orig_bh, max(2.0, eff_content_bottom - orig_t - 0.06))

                    # On narrow canvases, try left-right first for non-wide figures; if bullets overflow even at 50% width,
                    # fall back to full-width top-bottom BEFORE ever evicting bullets to notes!
                    force_top_bottom_for_fit = False
                    if not is_wide_fig:
                        gap_x_chk = 0.24
                        lw_chk = (orig_w - gap_x_chk) * 0.50
                        _, ov_chk, _, _ = _choose_fitting_body_font(claim_text, bullets, lw_chk, orig_h, start_pt=14.5, min_pt=min_body_pt, para_gap_pt=3.5)
                        if ov_chk:
                            tb_h_chk, _, tb_ov_chk, _ = _compute_tight_top_text_height(
                                claim_text, bullets[:3], orig_w, min_h_in=0.68, max_h_in=orig_h * 0.42, start_pt=14.5, for_table=False
                            )
                            if (eff_content_bottom - (orig_t + tb_h_chk + 0.10) - cap_h - 0.06) >= 1.85 and not tb_ov_chk:
                                force_top_bottom_for_fit = True

                    if is_wide_fig or force_top_bottom_for_fit:
                        arrangement = (
                            f"single_body_top_bottom_wide(ar={img_ar})"
                            if is_wide_fig
                            else f"single_body_top_bottom_fit(ar={img_ar})"
                        )
                        top_h, body_pt, overflow_flag, kept_tb = _compute_tight_top_text_height(
                            claim_text, bullets[:3], orig_w, min_h_in=0.58, max_h_in=orig_h * 0.30, start_pt=14.5, for_table=False
                        )
                        if len(kept_tb) < len(bullets):
                            _append_backup_bullets_to_notes(bullets[len(kept_tb):])
                        used_font_pt = body_pt
                        _set_shape_bounds(bph, orig_l, orig_t, orig_w, top_h)
                        _populate_text_frame(bph.text_frame, claim_text, kept_tb, body_pt, ph_font, use_native_bullets=is_obj_ph, para_gap_pt=2.5, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                        pic_top = orig_t + top_h + 0.10
                        pic_h = max(1.4, eff_content_bottom - pic_top - cap_h - 0.06)
                        _, iy, _, ih = _add_picture_fit_contain(slide, img_path, orig_l, pic_top, orig_w, pic_h)
                        if cap_text:
                            _add_caption_or_source_box(slide, _concise_caption(cap_text, max_chars=104), orig_l, min(eff_content_bottom - cap_h, iy + ih + 0.04), orig_w, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)
                    else:
                        arrangement = f"single_body_left_right_dynamic(ar={img_ar})"
                        gap_x = 0.24
                        left_frac = 0.43
                        left_w = (orig_w - gap_x) * left_frac
                        para_gap = 6.0
                        body_pt, overflow_flag, _, _ = _choose_fitting_body_font(claim_text, bullets, left_w, orig_h, start_pt=15.5, min_pt=min_body_pt, para_gap_pt=para_gap)
                        if overflow_flag and orig_w < 9.5:
                            left_frac = 0.50
                            left_w = (orig_w - gap_x) * left_frac
                            para_gap = 3.5
                            body_pt, overflow_flag, _, _ = _choose_fitting_body_font(claim_text, bullets, left_w, orig_h, start_pt=14.5, min_pt=min_body_pt, para_gap_pt=para_gap)
                        # Only trim as last resort, keeping >=2 bullets whenever available
                        shown_bullets = list(bullets)
                        moved_overflow: List[str] = []
                        min_keep = min(2, len(shown_bullets))
                        while overflow_flag and len(shown_bullets) > min_keep:
                            moved_overflow.insert(0, shown_bullets.pop())
                            body_pt, overflow_flag, _, _ = _choose_fitting_body_font(claim_text, shown_bullets, left_w, orig_h, start_pt=14.5, min_pt=min_body_pt, para_gap_pt=3.0)
                        if moved_overflow:
                            _append_backup_bullets_to_notes(moved_overflow)
                        right_l = orig_l + left_w + gap_x
                        right_w = max(1.8, orig_w - left_w - gap_x)
                        _set_shape_bounds(bph, orig_l, orig_t, left_w, orig_h)
                        used_font_pt = body_pt
                        _populate_text_frame(bph.text_frame, claim_text, shown_bullets, body_pt, ph_font, use_native_bullets=is_obj_ph, para_gap_pt=para_gap, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                        _, iy, _, ih = _add_picture_fit_contain(slide, img_path, right_l, orig_t, right_w, max(1.4, orig_h - cap_h - 0.06))
                        if cap_text:
                            _add_caption_or_source_box(slide, _concise_caption(cap_text, max_chars=104), right_l, min(eff_content_bottom - cap_h, iy + ih + 0.04), right_w, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)
                else:
                    arrangement = "no_body_full_figure"
                    top_in = (title_ph.top + title_ph.height) / emu + 0.18 if title_ph else 1.25
                    avail_h = max(1.8, eff_content_bottom - top_in)
                    _, iy, _, ih = _add_picture_fit_contain(slide, img_path, 0.6, top_in, slide_w_in - 1.2, max(1.4, avail_h - cap_h - 0.06))
                    if cap_text:
                        _add_caption_or_source_box(slide, cap_text, 0.6, min(eff_content_bottom - cap_h, iy + ih + 0.04), slide_w_in - 1.2, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)

            # 4. Table + takeaway slide (supports run-level in-place table update on starting deck!)
            elif has_table:
                arrangement = "template_table"
                cap_text = _concise_caption(vis.get("caption") or vis.get("table_data", {}).get("unit_note") or "", max_chars=112)
                cap_h = 0.50 if cap_text else 0.0

                if existing_table_shape is not None:
                    # Starting deck already has a table -> run-level cell update with >=14pt & real LibreOffice height estimate!
                    el_l = existing_table_shape.left / emu
                    el_t = existing_table_shape.top / emu
                    el_w = existing_table_shape.width / emu
                    el_h = existing_table_shape.height / emu
                    updated_ok, n_cells, est_tbl_h = _update_existing_table_run_level(
                        existing_table_shape, vis["table_data"], font_name=standalone_font, min_table_pt=min_body_pt, strip_generic_font=strip_stray_generic
                    )
                    if updated_ok:
                        starting_deck_edits.append(
                            {
                                "slide_id": sl.get("slide_id"),
                                "source_slide_index": src_idx,
                                "action": "table_run_level_edit",
                                "shape_name": existing_table_shape.name,
                                "cells_modified": n_cells,
                                "estimated_rendered_height_in": est_tbl_h,
                            }
                        )
                        # Place takeaway strictly BELOW the LibreOffice-expanded table height (never collide!)
                        below_t = el_t + max(el_h, est_tbl_h) + 0.22
                        below_h = eff_content_bottom - below_t - cap_h - 0.08
                        if below_h >= 0.70 and (claim_text or bullets):
                            chosen_bullets: List[str] = []
                            chosen_pt = max(14.0, min_body_pt)
                            fits_below = False
                            for k_b in (3, 2, 1, 0):
                                cand_b = bullets[:k_b]
                                pt_try, ov_try, _, _ = _choose_fitting_body_font(
                                    claim_text, cand_b, el_w, below_h, start_pt=14.5, min_pt=max(14.0, min_body_pt), para_gap_pt=3.5
                                )
                                if not ov_try:
                                    chosen_bullets = cand_b
                                    chosen_pt = pt_try
                                    fits_below = True
                                    break
                            if fits_below:
                                used_font_pt = chosen_pt
                                overflow_flag = False
                                tb = slide.shapes.add_textbox(Inches(el_l), Inches(below_t), Inches(el_w), Inches(below_h))
                                tb_fg = pick_high_contrast_text_rgb(_get_background_rgb_behind(prs, slide, el_l, below_t, el_w, below_h), preferred_dark=(30, 38, 48))
                                _populate_text_frame(tb.text_frame, claim_text, chosen_bullets, chosen_pt, standalone_font, claim_color_rgb=tb_fg, body_color_rgb=tb_fg, use_native_bullets=False, para_gap_pt=3.5)
                                if len(chosen_bullets) < len(bullets):
                                    _append_backup_bullets_to_notes(bullets[len(chosen_bullets):])
                            else:
                                _append_backup_bullets_to_notes(([claim_text] if claim_text else []) + list(bullets))
                        if cap_text:
                            cap_t = max(below_t if below_h < 0.70 else eff_content_bottom - cap_h, el_t + max(el_h, est_tbl_h) + 0.08)
                            if cap_t + cap_h <= eff_content_bottom + 0.06:
                                _add_caption_or_source_box(slide, cap_text, el_l, min(eff_content_bottom - cap_h, cap_t), el_w, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)
                    else:
                        # Different row/col dimensions: remove old draft table cleanly and build fresh non-overlapping layout
                        old_name = existing_table_shape.name
                        existing_table_shape._element.getparent().remove(existing_table_shape._element)
                        starting_deck_edits.append(
                            {"slide_id": sl.get("slide_id"), "source_slide_index": src_idx, "action": "table_replaced_new_dims", "shape_name": old_name}
                        )
                        existing_table_shape = None

                if existing_table_shape is None:
                    if body_phs:
                        bph = body_phs[0]
                        is_obj_ph = bph.placeholder_format.type == _PP_PH.OBJECT
                        bl, bt, bw, orig_bh, _ = gmap[id(bph)]
                        total_h = min(orig_bh, max(2.4, eff_content_bottom - bt))
                        top_h, body_pt, ov1, kept_tb = _compute_tight_top_text_height(
                            claim_text, bullets[:2], bw, min_h_in=0.54, max_h_in=total_h * 0.29, start_pt=14.5, for_table=True, keep_min_bullets=1
                        )
                        if len(kept_tb) < len(bullets):
                            _append_backup_bullets_to_notes(bullets[len(kept_tb):])
                        used_font_pt = body_pt
                        _set_shape_bounds(bph, bl, bt, bw, top_h)
                        _populate_text_frame(bph.text_frame, claim_text, kept_tb, body_pt, ph_font, use_native_bullets=is_obj_ph, para_gap_pt=2.5, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                        tbl_top = bt + top_h + 0.12
                        tbl_h = max(1.8, eff_content_bottom - tbl_top - cap_h - 0.14)
                        ov2, _, actual_tbl_h, omitted_rows = _add_clean_table(
                            slide, vis["table_data"], bl, tbl_top, bw, tbl_h, standalone_font, min_table_pt=min_body_pt,
                            referenced_text=f"{claim_text} {' '.join(bullets)} {notes_text}",
                        )
                        _append_omitted_rows_to_notes(omitted_rows, vis["table_data"].get("headers") or [])
                        overflow_flag = ov1 or ov2
                        if cap_text:
                            cap_top = tbl_top + actual_tbl_h + 0.08
                            if cap_top + cap_h <= eff_content_bottom + 0.06:
                                _add_caption_or_source_box(slide, cap_text, bl, cap_top, bw, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)
                            elif cap_top + 0.34 <= safe_bottom_in - source_bar_h - 0.04:
                                _add_caption_or_source_box(slide, _concise_caption(cap_text, max_chars=80), bl, cap_top, bw, 0.34, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)
                    else:
                        # Dedicated Table Canvas layout (no body placeholder):
                        top_in = (title_ph.top + title_ph.height) / emu + 0.16 if title_ph else 1.20
                        full_l = 0.55
                        full_w = slide_w_in - 1.10
                        total_h = max(2.4, eff_content_bottom - top_in)
                        top_h, body_pt, ov1, kept_tb = _compute_tight_top_text_height(
                            claim_text, bullets[:2], full_w, min_h_in=0.52, max_h_in=total_h * 0.28, start_pt=14.5, for_table=True, keep_min_bullets=1
                        )
                        if len(kept_tb) < len(bullets):
                            _append_backup_bullets_to_notes(bullets[len(kept_tb):])
                        used_font_pt = body_pt
                        if claim_text or kept_tb:
                            tb = slide.shapes.add_textbox(Inches(full_l), Inches(top_in), Inches(full_w), Inches(top_h))
                            tb_fg = pick_high_contrast_text_rgb(_get_background_rgb_behind(prs, slide, full_l, top_in, full_w, top_h), preferred_dark=(30, 38, 48))
                            _populate_text_frame(tb.text_frame, claim_text, kept_tb, body_pt, standalone_font, claim_color_rgb=tb_fg, body_color_rgb=tb_fg, use_native_bullets=False, para_gap_pt=2.5)
                            tbl_top = top_in + top_h + 0.12
                        else:
                            tbl_top = top_in
                        tbl_h = max(1.8, eff_content_bottom - tbl_top - cap_h - 0.14)
                        ov2, _, actual_tbl_h, omitted_rows = _add_clean_table(
                            slide, vis["table_data"], full_l, tbl_top, full_w, tbl_h, standalone_font, min_table_pt=min_body_pt,
                            referenced_text=f"{claim_text} {' '.join(bullets)} {notes_text}",
                        )
                        _append_omitted_rows_to_notes(omitted_rows, vis["table_data"].get("headers") or [])
                        overflow_flag = ov1 or ov2
                        if cap_text:
                            cap_top = tbl_top + actual_tbl_h + 0.08
                            if cap_top + cap_h <= eff_content_bottom + 0.06:
                                _add_caption_or_source_box(slide, cap_text, full_l, cap_top, full_w, cap_h, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)
                            elif cap_top + 0.34 <= safe_bottom_in - source_bar_h - 0.04:
                                _add_caption_or_source_box(slide, _concise_caption(cap_text, max_chars=86), full_l, cap_top, full_w, 0.34, standalone_font, font_pt=MIN_CAPTION_PT, italic=True)

            # 5. Two-column text slide (NEVER silently drop right_column_bullets, even on 1-body-placeholder 4:3 templates!)
            elif has_right_col and len(body_phs) >= 2:
                arrangement = "template_two_column"
                lph, rph = body_phs[0], body_phs[1]
                ll, lt, lw, orig_lh, _ = gmap[id(lph)]
                rl, rt, rw, orig_rh, _ = gmap[id(rph)]
                lh = min(orig_lh, max(1.6, eff_content_bottom - lt))
                rh = min(orig_rh, max(1.6, eff_content_bottom - rt))
                _set_shape_bounds(lph, ll, lt, lw, lh)
                _set_shape_bounds(rph, rl, rt, rw, rh)
                lpt, ov1, _, _ = _choose_fitting_body_font(claim_text, bullets, lw, lh, start_pt=17.0, min_pt=min_body_pt)
                rpt, ov2, _, _ = _choose_fitting_body_font("", right_bullets, rw, rh, start_pt=lpt, min_pt=min_body_pt)
                used_font_pt = min(lpt, rpt)
                overflow_flag = ov1 or ov2
                _populate_text_frame(lph.text_frame, claim_text, bullets, used_font_pt, ph_font, use_native_bullets=(lph.placeholder_format.type == _PP_PH.OBJECT), para_gap_pt=8.0, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                _populate_text_frame(rph.text_frame, "", right_bullets, used_font_pt, ph_font, use_native_bullets=(rph.placeholder_format.type == _PP_PH.OBJECT), para_gap_pt=8.0, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                rendered_right_col_count = len(right_bullets)
                if is_updating_existing:
                    starting_deck_edits.append(
                        {"slide_id": sl.get("slide_id"), "source_slide_index": src_idx, "action": "run_level_two_column_edit", "shapes": [lph.name, rph.name]}
                    )

            elif has_right_col and len(body_phs) == 1:
                # Dynamic side-by-side 2-column split on single-body-placeholder templates (zero silent bullet loss!)
                arrangement = "single_body_dynamic_two_column"
                bph = body_phs[0]
                is_obj_ph = bph.placeholder_format.type == _PP_PH.OBJECT
                bl, bt, bw, orig_bh, _ = gmap[id(bph)]
                bh = min(orig_bh, max(1.8, eff_content_bottom - bt))
                gap_x = 0.28
                col_w = (bw - gap_x) / 2.0
                _set_shape_bounds(bph, bl, bt, col_w, bh)
                lpt, ov1, _, _ = _choose_fitting_body_font(claim_text, bullets, col_w, bh, start_pt=16.5, min_pt=min_body_pt, para_gap_pt=6.5)
                rpt, ov2, _, _ = _choose_fitting_body_font("", right_bullets, col_w, bh, start_pt=lpt, min_pt=min_body_pt, para_gap_pt=6.5)
                used_font_pt = min(lpt, rpt)
                overflow_flag = ov1 or ov2
                # Unify bullet prefix & indentation across left placeholder and right textbox
                _populate_text_frame(bph.text_frame, claim_text, bullets, used_font_pt, ph_font, use_native_bullets=False, para_gap_pt=6.5, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                rtb = slide.shapes.add_textbox(Inches(bl + col_w + gap_x), Inches(bt), Inches(col_w), Inches(bh))
                rtb_fg = pick_high_contrast_text_rgb(_get_background_rgb_behind(prs, slide, bl + col_w + gap_x, bt, col_w, bh), preferred_dark=(30, 38, 48))
                _populate_text_frame(rtb.text_frame, "", right_bullets, used_font_pt, standalone_font, body_color_rgb=rtb_fg, use_native_bullets=False, para_gap_pt=6.5)
                rendered_right_col_count = len(right_bullets)
                for extra_pic in pic_phs:
                    extra_pic._element.getparent().remove(extra_pic._element)

            elif has_right_col:
                arrangement = "standalone_two_column"
                top_in = (title_ph.top + title_ph.height) / emu + 0.18 if title_ph else 1.25
                avail_h = max(1.8, eff_content_bottom - top_in)
                gap_x = 0.30
                col_w = (slide_w_in - 1.2 - gap_x) / 2.0
                lpt, ov1, _, _ = _choose_fitting_body_font(claim_text, bullets, col_w, avail_h, start_pt=16.5, min_pt=min_body_pt, para_gap_pt=6.5)
                rpt, ov2, _, _ = _choose_fitting_body_font("", right_bullets, col_w, avail_h, start_pt=lpt, min_pt=min_body_pt, para_gap_pt=6.5)
                used_font_pt = min(lpt, rpt)
                overflow_flag = ov1 or ov2
                ltb = slide.shapes.add_textbox(Inches(0.6), Inches(top_in), Inches(col_w), Inches(avail_h))
                ltb_fg = pick_high_contrast_text_rgb(_get_background_rgb_behind(prs, slide, 0.6, top_in, col_w, avail_h), preferred_dark=(30, 38, 48))
                _populate_text_frame(ltb.text_frame, claim_text, bullets, used_font_pt, standalone_font, claim_color_rgb=ltb_fg, body_color_rgb=ltb_fg, use_native_bullets=False, para_gap_pt=6.5)
                rtb = slide.shapes.add_textbox(Inches(0.6 + col_w + gap_x), Inches(top_in), Inches(col_w), Inches(avail_h))
                rtb_fg = pick_high_contrast_text_rgb(_get_background_rgb_behind(prs, slide, 0.6 + col_w + gap_x, top_in, col_w, avail_h), preferred_dark=(30, 38, 48))
                _populate_text_frame(rtb.text_frame, "", right_bullets, used_font_pt, standalone_font, body_color_rgb=rtb_fg, use_native_bullets=False, para_gap_pt=6.5)
                rendered_right_col_count = len(right_bullets)

            # 6. Standard title + body slide (anti-bottom-whitespace balanced sizing)
            else:
                arrangement = "template_single_body_balanced"
                start_pt = 19.0 if len(bullets) <= 3 else 17.5
                gap_pt = 11.0 if len(bullets) <= 3 else 8.0
                if body_phs:
                    bph = body_phs[0]
                    is_obj_ph = bph.placeholder_format.type == _PP_PH.OBJECT
                    bl, bt, bw, orig_bh, _ = gmap[id(bph)]
                    bh = min(orig_bh, max(1.8, eff_content_bottom - bt))
                    _set_shape_bounds(bph, bl, bt, bw, bh)
                    body_pt, overflow_flag, _, _ = _choose_fitting_body_font(claim_text, bullets, bw, bh, start_pt=start_pt, min_pt=min_body_pt, para_gap_pt=gap_pt)
                    used_font_pt = body_pt
                    _populate_text_frame(bph.text_frame, claim_text, bullets, body_pt, ph_font, use_native_bullets=is_obj_ph, para_gap_pt=gap_pt, preserve_run_style=is_updating_existing, strip_generic_font=strip_stray_generic)
                    if is_updating_existing:
                        starting_deck_edits.append(
                            {"slide_id": sl.get("slide_id"), "source_slide_index": src_idx, "action": "run_level_body_edit", "shape_name": bph.name}
                        )
                    for extra_ph in body_phs[1:]:
                        extra_ph._element.getparent().remove(extra_ph._element)
                    for extra_pic in pic_phs:
                        extra_pic._element.getparent().remove(extra_pic._element)
                else:
                    top_in = (title_ph.top + title_ph.height) / emu + 0.18 if title_ph else 1.25
                    avail_h = max(1.8, eff_content_bottom - top_in)
                    body_pt, overflow_flag, _, _ = _choose_fitting_body_font(claim_text, bullets, slide_w_in - 1.2, avail_h, start_pt=start_pt, min_pt=min_body_pt, para_gap_pt=gap_pt)
                    used_font_pt = body_pt
                    tb = slide.shapes.add_textbox(Inches(0.6), Inches(top_in), Inches(slide_w_in - 1.2), Inches(avail_h))
                    tb_fg = pick_high_contrast_text_rgb(_get_background_rgb_behind(prs, slide, 0.6, top_in, slide_w_in - 1.2, avail_h), preferred_dark=(30, 38, 48))
                    _populate_text_frame(tb.text_frame, claim_text, bullets, body_pt, standalone_font, claim_color_rgb=tb_fg, body_color_rgb=tb_fg, use_native_bullets=False, para_gap_pt=gap_pt)

            # Render optional P4 equations band cleanly inside reserved bottom band
            cur_band_top = eff_content_bottom + 0.10
            if eq_band_h > 0 and role != "title":
                eq_l = 0.55
                eq_w = slide_w_in - 1.10
                eq_res = _add_equations_band(slide, equations, eq_l, cur_band_top, eq_w, eq_band_h, standalone_font, math_fallback_font=math_fallback_font)
                rendered_equations_count = len(eq_res)
                equations_log.append({"slide_id": sl.get("slide_id"), "equations": eq_res})
                cur_band_top += eq_band_h + 0.08

            # Render standalone metric_strip when template has no citation bar (EXPLICIT dark text color on light #EEF4FC fill -> >=10:1 contrast!)
            if metric_display_text and metric_band_h > 0:
                m_bg_rgb = (238, 244, 252)
                m_fg_rgb = pick_high_contrast_text_rgb(m_bg_rgb, preferred_dark=(20, 42, 72))
                m_card = slide.shapes.add_shape(1, Inches(0.55), Inches(cur_band_top), Inches(slide_w_in - 1.10), Inches(metric_band_h))
                m_card.shadow.inherit = False
                m_card.fill.solid()
                m_card.fill.fore_color.rgb = RGBColor(*m_bg_rgb)
                m_card.line.color.rgb = RGBColor(190, 206, 226)
                m_card.line.width = Pt(0.75)
                m_card.text_frame.margin_left = Inches(0.12)
                m_card.text_frame.margin_right = Inches(0.12)
                m_card.text_frame.margin_top = Inches(0.04)
                m_card.text_frame.margin_bottom = Inches(0.04)
                _populate_text_frame(
                    m_card.text_frame,
                    "",
                    [metric_display_text],
                    max(MIN_METRIC_STRIP_PT, min_body_pt),
                    standalone_font,
                    claim_color_rgb=m_fg_rgb,
                    body_color_rgb=m_fg_rgb,
                    use_native_bullets=False,
                    para_gap_pt=1.0,
                    strip_bullet_prefix_for_all=True,
                )

            # Place non-overlapping >=14pt evidence provenance line ONLY if template didn't already populate a citation bar
            if ev_footer and role != "title" and not used_citation_ph:
                _add_caption_or_source_box(
                    slide,
                    ev_footer,
                    0.55,
                    safe_bottom_in - source_bar_h,
                    slide_w_in - 1.4,
                    source_bar_h,
                    standalone_font,
                    font_pt=MIN_SOURCE_PT,
                    is_source_line=True,
                    prs=prs,
                )

        # Remove any leftover empty unused body/picture/table placeholders on this slide
        if use_template_styling:
            for sh_rem in list(slide.shapes):
                if not sh_rem.is_placeholder:
                    continue
                pt_rem = sh_rem.placeholder_format.type
                if pt_rem in (_PP_PH.BODY, _PP_PH.OBJECT, _PP_PH.PICTURE, _PP_PH.TABLE):
                    if sh_rem.has_text_frame and not sh_rem.text_frame.text.strip() and not sh_rem.has_table:
                        sh_rem._element.getparent().remove(sh_rem._element)

        # Record structured "original issue -> resolution" summary for starting-deck edits
        if is_updating_existing:
            orig_issues_str = "; ".join(orig_snapshot.get("issues") or []) or f"draft title '{orig_snapshot.get('orig_title', '')}'"
            starting_deck_edits.append(
                {
                    "slide_id": sl.get("slide_id"),
                    "source_slide_index": src_idx,
                    "action": "slide_repaired_summary",
                    "original_issue": orig_issues_str,
                    "resolution": f"Updated in-place to verified '{title_text[:80]}' (mode={arrangement}, notes_written={bool(notes_text)}).",
                }
            )
        elif mode == "starting_deck_adapt":
            starting_deck_edits.append(
                {
                    "slide_id": sl.get("slide_id"),
                    "source_slide_index": None,
                    "action": "slide_added_within_cap",
                    "original_issue": "Starting draft lacked dedicated slide for remaining required evidence/limitations.",
                    "resolution": f"Created '{title_text[:80]}' using template layout '{layout.name}' within slide cap.",
                }
            )

        # Write speaker notes on every slide
        if notes_text:
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = notes_text

        slide_logs.append(
            {
                "slide_number": s_idx,
                "slide_id": sl.get("slide_id"),
                "title": title_text,
                "layout_used": layout.name if use_template_styling else "builtin_clean",
                "layout_reason": layout_reason,
                "arrangement": arrangement,
                "body_font_pt": used_font_pt,
                "predicted_overflow": overflow_flag,
                "has_image": has_image,
                "image_aspect_ratio": img_ar if has_image else None,
                "has_table": has_table,
                "equations_count": len(equations),
                "rendered_equations_count": rendered_equations_count,
                "planned_bullets_count": planned_bullets_count,
                "rendered_bullets_count": max(0, planned_bullets_count - evicted_bullets_count),
                "right_column_rendered_count": rendered_right_col_count,
                "has_notes": bool(notes_text),
                "evicted_bullets_count": evicted_bullets_count,
                "omitted_table_rows_count": omitted_table_rows_count,
            }
        )
        if overflow_flag:
            warnings.append(f"{sl.get('slide_id')} ({title_text[:35]}): predicted text overflow at minimum readable font {used_font_pt}pt; condense bullets or split slide.")

    # Ensure slide order in starting_deck_adapt mode matches slide_plan & evidence_map 1-to-1
    slides_reordered = False
    if mode == "starting_deck_adapt":
        slides_reordered = _reorder_and_prune_slides(prs, ordered_slides)

    post_build_assertions = _run_post_build_assertions(prs, slides_spec, valid_ref_ids=valid_ref_ids)
    if not post_build_assertions["passed"]:
        for af in post_build_assertions["failures"]:
            warnings.append(f"POST_BUILD_ASSERTION: {af}")

    _ACTIVE_FONT_CMAP_CONTEXT.clear()
    _ACTIVE_FONT_CMAP_CONTEXT.update(_prev_cmap_ctx)
    output_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_pptx))

    return {
        "built_at": utc_now_iso(),
        "build_status": "ok",
        "mode": mode,
        "output_pptx": str(output_pptx),
        "output_pptx_sha256": sha256_file(output_pptx),
        "template_used": str(template_path) if template_path else None,
        "starting_deck_used": str(starting_deck_path) if starting_deck_path else None,
        "removed_template_sample_slides": removed_template_slides,
        "slides_reordered": slides_reordered,
        "post_build_assertions": post_build_assertions,
        "slide_count": len(prs.slides),
        "slide_width_in": round(slide_w_in, 3),
        "slide_height_in": round(slide_h_in, 3),
        "default_font": font_mapping.get("minor_font") or safe_font or "(template theme)",
        "font_mapping": font_mapping,
        "min_font_pt_enforced": min_body_pt,
        "auto_splits": splits_log,
        "starting_deck_edits": starting_deck_edits,
        "equations_log": equations_log,
        "warnings": warnings,
        "slides": slide_logs,
        "final_slides_spec": slides_spec,
    }


def run_build_in_process(
    work_dir: Path,
    output_dir: Path,
    plan: Optional[Dict[str, Any]] = None,
    case_profile: Optional[Dict[str, Any]] = None,
    env_caps: Optional[Dict[str, Any]] = None,
    ev_index: Optional[Dict[str, Any]] = None,
    template_path: Optional[Path] = None,
    starting_deck_path: Optional[Path] = None,
    output_pptx: Optional[Path] = None,
    auto_split: bool = False,
) -> Dict[str, Any]:
    """In-process entry point mirroring main() for fast zero-subprocess pipeline execution."""
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    if plan is None:
        plan_path = work_dir / "slide_plan.json"
        if not plan_path.is_file():
            raise FileNotFoundError(f"slide_plan.json not found: {plan_path}")
        plan = read_json(plan_path)

    case_profile = case_profile if case_profile is not None else (read_json(work_dir / "case_profile.json") if (work_dir / "case_profile.json").is_file() else {})
    env_caps = env_caps if env_caps is not None else (read_json(work_dir / "env_capabilities.json") if (work_dir / "env_capabilities.json").is_file() else {})
    ev_index = ev_index if ev_index is not None else (read_json(work_dir / "evidence_index.json") if (work_dir / "evidence_index.json").is_file() else {})
    valid_ref_ids = set(ev_index.get("valid_ref_ids") or [])
    if ev_index.get("scanned_pages"):
        valid_ref_ids = set()

    if template_path is None and case_profile.get("primary_template_path"):
        template_path = Path(case_profile["primary_template_path"])
    if starting_deck_path is None and case_profile.get("starting_deck_path"):
        starting_deck_path = Path(case_profile["starting_deck_path"])

    max_slides = (plan.get("deck_meta") or {}).get("max_slides") or (case_profile.get("constraints") or {}).get("max_slides")

    if output_pptx is None:
        deck_name = "presentation.pptx"
        for _, v in (case_profile.get("discovered_contract_fields") or {}).items():
            if isinstance(v, str) and v.lower().endswith(".pptx"):
                deck_name = Path(v).name
                break
        output_pptx = output_dir / deck_name

    try:
        import pptx
        _ = pptx
        has_pptx = True
    except ImportError:
        has_pptx = False

    if not has_pptx:
        md_path, html_path = _write_fallback_outline(plan, output_dir)
        ev_json, ev_csv, req_cov = _export_evidence_maps(plan.get("slides") or [], output_dir, plan.get("deck_meta") or {}, case_profile=case_profile)
        budget_info = emit_budget_heartbeat(work_dir, "step2_build_deck")
        report = {
            "built_at": utc_now_iso(),
            "build_status": "fallback_outline",
            "partial": True,
            "reason": "python-pptx is not installed; generated Markdown and HTML outline instead of binary PPTX.",
            "output_pptx": None,
            "fallback_outline_md": str(md_path),
            "fallback_outline_html": str(html_path),
            "evidence_map_json": str(ev_json),
            "evidence_map_csv": str(ev_csv),
            "requirements_coverage": req_cov,
            "slide_count": len(plan.get("slides") or []),
            "warnings": ["python-pptx missing: could not build editable .pptx file."],
            "budget": budget_info,
        }
        write_json(work_dir / "build_report.json", report)
        return report

    report = build_pptx_deck(
        plan=plan,
        output_pptx=output_pptx,
        template_path=template_path,
        starting_deck_path=starting_deck_path,
        env_caps=env_caps,
        max_slides=max_slides,
        auto_split=auto_split,
        valid_ref_ids=valid_ref_ids,
        case_profile=case_profile,
        ev_index=ev_index,
    )
    ev_json, ev_csv, req_cov = _export_evidence_maps(
        report.pop("final_slides_spec"),
        output_dir,
        plan.get("deck_meta") or {},
        case_profile=case_profile,
        slide_logs=report.get("slides"),
    )
    report["evidence_map_json"] = str(ev_json)
    report["evidence_map_csv"] = str(ev_csv)
    report["requirements_coverage"] = req_cov
    budget_info = emit_budget_heartbeat(work_dir, "step2_build_deck")
    report["budget"] = budget_info
    write_json(work_dir / "build_report.json", report)
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description="Build editable academic PPTX and evidence map from slide_plan.json.")
    parser.add_argument("--plan", default=None, help="Path to slide_plan.json (default: <work_dir>/slide_plan.json)")
    parser.add_argument("--template", default=None, help="Optional template .pptx path (overrides case_profile.json)")
    parser.add_argument("--starting-deck", default=None, help="Optional starting deck .pptx path")
    parser.add_argument("--output-pptx", default=None, help="Target PPTX path (default: <output_dir>/presentation.pptx)")
    parser.add_argument("--work-dir", default=None, help="Work directory")
    parser.add_argument("--output-dir", default=None, help="Output directory")
    parser.add_argument("--auto-split", action="store_true", help="Allow automatic splitting of dense slides within max_slides")
    args = parser.parse_args()

    paths = get_runtime_paths(work_dir=args.work_dir, output_dir=args.output_dir)
    work_dir, output_dir = paths["work_dir"], paths["output_dir"]
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    plan_path = Path(args.plan) if args.plan else (work_dir / "slide_plan.json")
    if not plan_path.is_file():
        print(json.dumps({"build_status": "error", "message": f"slide_plan.json not found: {plan_path}"}))
        return 1
    plan = read_json(plan_path)

    case_profile = read_json(work_dir / "case_profile.json") if (work_dir / "case_profile.json").is_file() else {}
    env_caps = read_json(work_dir / "env_capabilities.json") if (work_dir / "env_capabilities.json").is_file() else {}
    ev_index = read_json(work_dir / "evidence_index.json") if (work_dir / "evidence_index.json").is_file() else {}
    valid_ref_ids = set(ev_index.get("valid_ref_ids") or [])
    if ev_index.get("scanned_pages"):
        # When scanned pages exist, native cross-refs to figures on scanned pages are checked softly in check_deck.py
        valid_ref_ids = set()

    template_path = Path(args.template) if args.template else (
        Path(case_profile["primary_template_path"]) if case_profile.get("primary_template_path") else None
    )
    starting_deck_path = Path(args.starting_deck) if args.starting_deck else (
        Path(case_profile["starting_deck_path"]) if case_profile.get("starting_deck_path") else None
    )

    max_slides = (plan.get("deck_meta") or {}).get("max_slides") or (case_profile.get("constraints") or {}).get("max_slides")

    # Determine output PPTX filename (respect contract filename if discoverable)
    if args.output_pptx:
        output_pptx = Path(args.output_pptx)
    else:
        deck_name = "presentation.pptx"
        for k, v in (case_profile.get("discovered_contract_fields") or {}).items():
            if isinstance(v, str) and v.lower().endswith(".pptx"):
                deck_name = Path(v).name
                break
        output_pptx = output_dir / deck_name

    # Check python-pptx availability
    try:
        import pptx
        _ = pptx
        has_pptx = True
    except ImportError:
        has_pptx = False

    if not has_pptx:
        md_path, html_path = _write_fallback_outline(plan, output_dir)
        ev_json, ev_csv, req_cov = _export_evidence_maps(plan.get("slides") or [], output_dir, plan.get("deck_meta") or {}, case_profile=case_profile)
        budget_info = emit_budget_heartbeat(work_dir, "step2_build_deck")
        report = {
            "built_at": utc_now_iso(),
            "build_status": "fallback_outline",
            "partial": True,
            "reason": "python-pptx is not installed; generated Markdown and HTML outline instead of binary PPTX.",
            "output_pptx": None,
            "fallback_outline_md": str(md_path),
            "fallback_outline_html": str(html_path),
            "evidence_map_json": str(ev_json),
            "evidence_map_csv": str(ev_csv),
            "requirements_coverage": req_cov,
            "slide_count": len(plan.get("slides") or []),
            "warnings": ["python-pptx missing: could not build editable .pptx file."],
            "budget": budget_info,
        }
        write_json(work_dir / "build_report.json", report)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0

    report = build_pptx_deck(
        plan=plan,
        output_pptx=output_pptx,
        template_path=template_path,
        starting_deck_path=starting_deck_path,
        env_caps=env_caps,
        max_slides=max_slides,
        auto_split=args.auto_split,
        valid_ref_ids=valid_ref_ids,
        case_profile=case_profile,
        ev_index=ev_index,
    )

    # Export evidence map aligned with final built slides + requirements coverage checklist
    ev_json, ev_csv, req_cov = _export_evidence_maps(
        report.pop("final_slides_spec"),
        output_dir,
        plan.get("deck_meta") or {},
        case_profile=case_profile,
        slide_logs=report.get("slides"),
    )
    report["evidence_map_json"] = str(ev_json)
    report["evidence_map_csv"] = str(ev_csv)
    report["requirements_coverage"] = req_cov
    budget_info = emit_budget_heartbeat(work_dir, "step2_build_deck")
    report["budget"] = budget_info
    write_json(work_dir / "build_report.json", report)

    print(
        json.dumps(
            {
                "build_status": report["build_status"],
                "mode": report["mode"],
                "output_pptx": report["output_pptx"],
                "slide_count": report["slide_count"],
                "evidence_map_json": report["evidence_map_json"],
                "evidence_map_csv": report["evidence_map_csv"],
                "requirements_covered": sum(1 for r in req_cov if r.get("status") == "covered"),
                "requirements_total": len(req_cov),
                "starting_deck_edits_count": len(report.get("starting_deck_edits") or []),
                "equations_rendered": sum(len(x.get("equations", [])) for x in (report.get("equations_log") or [])),
                "auto_splits": len(report["auto_splits"]),
                "warnings": report["warnings"],
                "budget": budget_info,
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())

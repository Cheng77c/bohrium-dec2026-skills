#!/usr/bin/env python3
"""Shared utilities for the paper-to-academic-PPT skill pipeline.

Uses Python standard library only so every script can import it safely even in
minimal environments before optional dependencies are probed.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple


SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_BUDGET_SECONDS = 900

DEFAULT_PRESENTATION_RULES: Dict[str, Any] = {
    "min_body_font_pt": 14.0,
    "min_table_font_pt": 14.0,
    "min_caption_font_pt": 14.0,
    "min_source_font_pt": 14.0,
    "min_title_font_pt": 20.0,
    "min_text_vertical_gap_pt": 4.0,
    "wide_figure_ar": 1.65,
    "min_image_ppi": 120.0,
    "max_notes_overlap_ratio": 0.55,
    "budget_seconds": 900,
    "polish_stop_seconds": 650,
    "max_polish_rounds": 2,
}


def load_presentation_rules(rules_path: Optional[Path] = None) -> Dict[str, Any]:
    """Load rules/presentation_rules.yaml (PyYAML if available, else stdlib fallback) merged with safe defaults."""
    rules = dict(DEFAULT_PRESENTATION_RULES)
    env_p = os.environ.get("SKILL_RULES_PATH")
    target = rules_path or (Path(env_p) if env_p else (SKILL_ROOT / "rules" / "presentation_rules.yaml"))
    if not target.is_file():
        return rules
    raw_txt = target.read_text(encoding="utf-8", errors="ignore")
    parsed: Dict[str, Any] = {}
    try:
        import yaml  # type: ignore

        obj = yaml.safe_load(raw_txt)
        if isinstance(obj, dict):
            # Flatten 1-2 nested dict levels for direct key lookup
            for k, v in obj.items():
                if isinstance(v, dict):
                    for sk, sv in v.items():
                        parsed[sk] = sv
                else:
                    parsed[k] = v
    except Exception:
        # Lightweight stdlib scalar parser for key: numeric/string lines
        for ln in raw_txt.splitlines():
            m = re.match(r"^\s*([a-zA-Z0-9_]+)\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*(?:#.*)?$", ln)
            if m:
                val_s = m.group(2)
                parsed[m.group(1)] = float(val_s) if "." in val_s else int(val_s)
    for k, default_v in DEFAULT_PRESENTATION_RULES.items():
        if k in parsed and isinstance(parsed[k], (int, float)):
            rules[k] = type(default_v)(parsed[k])
    return rules


def get_runtime_paths(
    input_dir: Optional[str] = None,
    work_dir: Optional[str] = None,
    output_dir: Optional[str] = None,
) -> Dict[str, Path]:
    """Resolve input/work/output directories with CLI > env > Harbor defaults."""
    resolved = {
        "skill_root": SKILL_ROOT,
        "input_dir": Path(input_dir or os.environ.get("SKILL_INPUT_DIR") or "/input"),
        "work_dir": Path(work_dir or os.environ.get("SKILL_WORK_DIR") or "/app/work"),
        "output_dir": Path(output_dir or os.environ.get("SKILL_OUTPUT_DIR") or "/app/output"),
    }
    return resolved


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def read_json(path: Path) -> Any:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
        f.write("\n")
    tmp.replace(path)


def sha256_file(path: Path) -> Optional[str]:
    if not path.is_file():
        return None
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def run_cmd(
    cmd: List[str],
    timeout: int = 60,
    cwd: Optional[Path] = None,
    env: Optional[Dict[str, str]] = None,
) -> Tuple[int, str, str]:
    try:
        proc = subprocess.run(
            cmd,
            cwd=str(cwd) if cwd else None,
            env=env,
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            timeout=timeout,
        )
        return proc.returncode, proc.stdout, proc.stderr
    except FileNotFoundError:
        return 127, "", f"Command not found: {cmd[0]}"
    except subprocess.TimeoutExpired:
        return 124, "", f"Command timed out after {timeout}s: {' '.join(cmd)}"
    except Exception as exc:  # pragma: no cover - defensive
        return 1, "", str(exc)


def get_budget_status(work_dir: Path, budget_seconds: Optional[int] = None) -> Dict[str, Any]:
    """Track elapsed wall-clock time across pipeline steps in <work_dir>/.budget_start."""
    budget = budget_seconds or int(os.environ.get("SKILL_BUDGET_SECONDS", str(DEFAULT_BUDGET_SECONDS)))
    marker = work_dir / ".budget_start"
    now = time.time()
    start_ts = now
    try:
        work_dir.mkdir(parents=True, exist_ok=True)
        if marker.is_file():
            raw = marker.read_text(encoding="utf-8").strip()
            if raw:
                start_ts = float(raw)
        else:
            marker.write_text(f"{now:.3f}\n", encoding="utf-8")
    except Exception:
        start_ts = now

    elapsed = int(max(0.0, now - start_ts))
    remaining = max(0, budget - elapsed)
    if elapsed < 600:
        phase = "build_baseline"
        advice = "Produce complete baseline pptx + PDF/PNG + result.json before 600s."
    elif elapsed < 780:
        phase = "polish_window"
        advice = "Baseline must already exist; allow at most 1-2 targeted fixes, then finalize."
    else:
        phase = "stop_polish_deliver_now"
        advice = "STOP polishing immediately; run render_and_record.py + assemble_result.py now."

    return {
        "elapsed_seconds": elapsed,
        "budget_seconds": budget,
        "remaining_seconds": remaining,
        "phase": phase,
        "advice": advice,
    }


def emit_budget_heartbeat(work_dir: Path, stage: str, budget_seconds: Optional[int] = None) -> Dict[str, Any]:
    """Print [BUDGET elapsed=Xs/900s ...] to stderr so stdout JSON stays clean."""
    info = get_budget_status(work_dir, budget_seconds=budget_seconds)
    msg = (
        f"[BUDGET elapsed={info['elapsed_seconds']}s/{info['budget_seconds']}s "
        f"remaining={info['remaining_seconds']}s stage={stage} phase={info['phase']}] "
        f"{info['advice']}"
    )
    print(msg, file=sys.stderr)
    return info


def list_installed_fonts() -> Tuple[bool, List[str]]:
    """Return (fc_list_available, sorted unique font family names)."""
    fc_bin = shutil.which("fc-list")
    if not fc_bin:
        return False, []
    rc, out, _ = run_cmd([fc_bin, ":", "family"], timeout=20)
    if rc != 0:
        return False, []
    families = set()
    for line in out.splitlines():
        for part in line.split(","):
            name = part.strip()
            if name:
                families.add(name)
    return True, sorted(families)


# --- Figure / Table reference normalization ---

_ROMAN_MAP = {
    "I": 1, "II": 2, "III": 3, "IV": 4, "V": 5, "VI": 6, "VII": 7, "VIII": 8,
    "IX": 9, "X": 10, "XI": 11, "XII": 12, "XIII": 13, "XIV": 14, "XV": 15,
    "XVI": 16, "XVII": 17, "XVIII": 18, "XIX": 19, "XX": 20,
}
_ROMAN_ALT = r"(?:XVIII|XVII|XVI|XIII|XIV|XII|XIX|VIII|VII|III|XI|XV|XX|IX|IV|VI|II|I|V|X)"

_FIG_EN_RE = re.compile(
    rf"\b(?:Supplementary\s+|Extended\s+Data\s+|Appendix\s+)?(?:Figures?|Figs?\.?)\s*([SsEeAa]?\d+[a-zA-Z]?(?:\.\d+)?|{_ROMAN_ALT})\b",
    re.IGNORECASE,
)
_TAB_EN_RE = re.compile(
    rf"\b(?:Supplementary\s+|Extended\s+Data\s+|Appendix\s+)?(?:Tables?|Tabs?\.?)\s*([SsEeAa]?\d+[a-zA-Z]?(?:\.\d+)?|{_ROMAN_ALT})\b",
    re.IGNORECASE,
)
_FIG_ZH_RE = re.compile(r"(?:附)?图\s*([SsEeAa]?\d+[a-zA-Z]?(?:\.\d+)?)")
_TAB_ZH_RE = re.compile(r"(?:附)?表\s*([SsEeAa]?\d+[a-zA-Z]?(?:\.\d+)?)")


def _canon_ref_num(num_str: str) -> Optional[str]:
    """Normalize Arabic or uppercase Roman figure/table numeral to canonical lowercase string."""
    s = num_str.strip()
    if not s:
        return None
    # Roman numeral only accepted if uppercase (avoids matching lowercase 'i' or 'v' words)
    if s.isalpha() and s.isupper() and s in _ROMAN_MAP:
        return str(_ROMAN_MAP[s])
    if s.isalpha():
        return None
    return s.lower()


def normalize_ref_id(raw: str) -> Optional[str]:
    """Normalize a figure/table label to canonical form like 'fig:1', 'fig:2a', 'tab:1'."""
    if not raw:
        return None
    s = raw.strip()
    m = _FIG_EN_RE.search(s) or _FIG_ZH_RE.search(s)
    if m:
        num = _canon_ref_num(m.group(1))
        if num:
            return f"fig:{num}"
    m = _TAB_EN_RE.search(s) or _TAB_ZH_RE.search(s)
    if m:
        num = _canon_ref_num(m.group(1))
        if num:
            return f"tab:{num}"
    # Already canonical?
    m2 = re.match(r"^(fig|tab):([a-z]?\d+[a-z]?(?:\.\d+)?)$", s.lower())
    if m2:
        return f"{m2.group(1)}:{m2.group(2)}"
    return None


def parent_ref_id(canon_id: str) -> str:
    """Map subfigure canonical ID 'fig:2a' -> 'fig:2'."""
    m = re.match(r"^(fig|tab):([a-z]?\d+)[a-z]$", canon_id)
    if m:
        return f"{m.group(1)}:{m.group(2)}"
    return canon_id


def extract_ref_mentions(text: str) -> List[Tuple[str, str]]:
    """Extract all (raw_match, canonical_id) figure/table mentions from text."""
    results: List[Tuple[str, str]] = []
    seen = set()
    for regex, kind in [
        (_FIG_EN_RE, "fig"),
        (_TAB_EN_RE, "tab"),
        (_FIG_ZH_RE, "fig"),
        (_TAB_ZH_RE, "tab"),
    ]:
        for m in regex.finditer(text):
            raw = m.group(0).strip()
            num = _canon_ref_num(m.group(1))
            if not num:
                continue
            canon = f"{kind}:{num}"
            key = (canon, raw)
            if key not in seen:
                seen.add(key)
                results.append((raw, canon))
    return results


# --- Quantitative token extraction (numbers + units/metrics) ---

_UNIT_TOKENS = (
    r"%|pp|pts?|points?|BLEU|ROUGE|PPL|GPUs?|CPUs?|TPUs?|ms|µs|μs|us|ns|ps|fs|s|sec|secs|min|mins|hr|hrs|h|days?|years?|yrs?|"
    r"Hz|kHz|MHz|GHz|THz|bps|kbps|Mbps|Gbps|Tbps|FLOPs?|GFLOPs?|TFLOPs?|MACs?|"
    r"B|KB|MB|GB|TB|PB|KiB|MiB|GiB|params?|M|G|K|k|x|×|X|"
    r"mm|cm|m|km|µm|μm|um|nm|pm|Å|in|ft|"
    r"mg|g|kg|µg|μg|ug|ng|mol|mmol|µmol|μmol|M|mM|µM|μM|nM|pM|"
    r"Gy|kGy|mGy|k_B\s*T|k_B|kBT|"
    r"K|°C|C|°F|eV|meV|keV|MeV|GeV|TeV|J|kJ|MJ|W|mW|kW|MW|V|mV|kV|A|mA|µA|μA|Ω|ohm|Pa|kPa|MPa|GPa|bar|atm|dB|rad|deg|°|"
    r"tokens?|layers?|heads?|epochs?|steps?|samples?|images?|fps|FPS|px|dpi|USD|\$"
)

_NUM_WITH_UNIT_RE = re.compile(
    rf"(?<![A-Za-z0-9_])([+-]?\d+(?:,\d{{3}})*(?:\.\d+)?(?:\s*(?:±|\+/-)\s*\d+(?:\.\d+)?)?(?:[eE][+-]?\d+)?)\s*({_UNIT_TOKENS})(?![A-Za-z0-9_])"
)
_SCI_NOTATION_RE = re.compile(
    r"(?<![A-Za-z0-9_])(\d+(?:\.\d+)?\s*[×x\*·]\s*10\^?[+-−]?\d+|10\^[+-−]?\d+)(?![A-Za-z0-9_])"
)
_METRIC_NUM_RE = re.compile(
    r"\b(BLEU|ROUGE(?:-[12L])?|METEOR|F1|EM|AUC|AUROC|AP|mAP|IoU|mIoU|FID|PSNR|SSIM|WER|CER|PPL|RMSE|MAE|MSE|R2|R\^2|Top-[15]|Acc(?:uracy)?|Precision|Recall|NDCG|MRR|p)\s*(?:=|<=|>=|<|>|:|\s)\s*([+-]?\d+(?:\.\d+)?%?)",
    re.IGNORECASE,
)
_STRIP_STRUCTURAL_RE = re.compile(
    r"(?:(?:Figures?|Figs?\.?|Tables?|Tabs?\.?|Sec(?:tion)?s?\.?|Eq(?:uation)?s?\.?|Slide|Page|p\.|pp\.|图|表|节|式|第)\s*[SsEeAa]?\d+(?:\.\d+)*[a-zA-Z]?)"
    r"|(?:\[\s*\d+(?:\s*[-,–]\s*\d+)*\s*\])"
    r"|(?:\(\s*(?:19|20)\d{2}[a-z]?\s*\))",
    re.IGNORECASE,
)


def _norm_num_str(num_s: str) -> str:
    return num_s.replace(",", "").replace(" ", "").strip().lstrip("+")


def extract_numeric_claims(text: str) -> List[Dict[str, str]]:
    """Extract quantitative number+unit and metric=value pairs from text."""
    cleaned = _STRIP_STRUCTURAL_RE.sub(" ", text)
    found: List[Dict[str, str]] = []
    seen = set()

    for m in _SCI_NOTATION_RE.finditer(cleaned):
        raw = m.group(1).strip()
        key = ("sci", re.sub(r"\s+", "", raw.lower()))
        if key not in seen:
            seen.add(key)
            found.append({"raw": raw, "number": raw, "unit": "sci", "kind": "scientific"})

    for m in _METRIC_NUM_RE.finditer(cleaned):
        metric = m.group(1).strip()
        val = m.group(2).strip()
        raw = f"{metric} {val}"
        key = ("metric", metric.lower(), _norm_num_str(val))
        if key not in seen:
            seen.add(key)
            found.append({"raw": raw, "number": _norm_num_str(val.rstrip("%")), "unit": metric + ("%" if val.endswith("%") else ""), "kind": "metric"})

    for m in _NUM_WITH_UNIT_RE.finditer(cleaned):
        num_part = m.group(1).strip()
        unit_part = m.group(2).strip()
        # Skip trivial "1x" or "2D" noise or bare single-letter B/M/K/C/g/s when lowercase & likely variable unless unambiguous
        if unit_part in {"B", "M", "K", "C", "V", "A", "W", "J", "m", "g", "s", "h"}:
            # Allow if directly attached without space (e.g. 7B, 128M, 500ms, 300K, 10s)
            if " " in m.group(0):
                # Allow scientific units with space if number has decimal or >= 2 digits or common unit
                if unit_part in {"B", "M", "K", "C", "V", "A", "W", "J"} and len(_norm_num_str(num_part)) < 2:
                    continue
        raw = m.group(0).strip()
        norm_num = _norm_num_str(num_part.split("±")[0].split("+/-")[0])
        key = ("unit", norm_num, unit_part.lower())
        if key not in seen:
            seen.add(key)
            found.append({"raw": raw, "number": norm_num, "unit": unit_part, "kind": "quantity"})

    return found


def _normalize_math_text(s: str) -> str:
    """Normalize Unicode minus/micro/superscripts for robust PDF numeric matching."""
    sup_trans = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁺−μ", "0123456789-+-µ")
    return s.translate(sup_trans)


def numeric_claim_in_source(claim: Dict[str, str], source_text: str, source_numbers_set: Optional[set] = None) -> Tuple[bool, str]:
    """Check whether a quantitative claim is grounded in the source paper text."""
    num = _normalize_math_text(claim["number"])
    unit = _normalize_math_text(claim["unit"])
    raw = _normalize_math_text(claim["raw"])

    # Direct normalized substring match
    norm_source = re.sub(r"\s+", " ", _normalize_math_text(source_text))
    if raw in norm_source or raw.lower() in norm_source.lower():
        return True, "exact_raw_match"

    # Match number (handling comma-formatted thousands e.g. 1024 vs 1,024 or 0.95 vs .95)
    num_clean = num.lstrip("+-")
    if not num_clean:
        return True, "empty_number"

    # Scientific notation equivalence:
    # 1) "2.3e19" / "2.3E-5"
    # 2) "8.0 x 10^10" / "10^-47" / "10^4" matched against PDF text like "8.0 × 1010", "10-47", "10 -47", "10^4", "10 4"
    sci_m = re.match(r"^(\d+(?:\.\d+)?)[eE]([+-]?\d+)$", num_clean)
    if sci_m:
        mant, exp = sci_m.group(1), sci_m.group(2).lstrip("+")
        sci_pat = re.compile(
            rf"(?<![0-9.]){re.escape(mant)}\s*(?:[·•×x\*]\s*10\s*\^?\s*{re.escape(exp)}|[eE]\+?{re.escape(exp)})(?![0-9])"
        )
        if sci_pat.search(norm_source):
            return True, "scientific_notation_match"

    if claim.get("kind") == "scientific" or "10^" in num_clean or re.search(r"[×x\*·]\s*10", num_clean):
        m_full = re.match(r"^(?:(\d+(?:\.\d+)?)\s*[×x\*·]\s*)?10\^?\s*([+-]?\d+)$", num_clean)
        if m_full:
            mant = m_full.group(1)
            exp = m_full.group(2).lstrip("+")
            if mant:
                pat_s = (
                    rf"(?<![0-9.]){re.escape(mant)}\s*"
                    rf"(?:[·•×x\*]\s*10\s*\^?\s*{re.escape(exp)}|[eE]\+?{re.escape(exp)})(?![0-9])"
                )
            else:
                # Match 10^exp, 10 exp, 10exp (PDF superscript concat), or 1e{exp}
                pat_s = rf"(?<![0-9.])(?:10\s*\^?\s*{re.escape(exp)}|1[eE]\+?{re.escape(exp)})(?![0-9])"
            if re.search(pat_s, norm_source):
                return True, "scientific_notation_match"
            # Also handle exponent extracted on separate line or with minus sign spaced out (e.g. "10 - 47")
            if exp.startswith("-"):
                exp_abs = exp[1:]
                pat_sp = rf"(?<![0-9.])10\s*\^?\s*-\s*{re.escape(exp_abs)}(?![0-9])"
                if re.search(pat_sp, norm_source):
                    return True, "scientific_notation_match"

    # Build flexible number pattern
    if "." in num_clean:
        int_p, frac_p = num_clean.split(".", 1)
        if int_p == "0":
            num_pat = rf"(?:0?\.{re.escape(frac_p)})"
        else:
            int_commas = f"{int(int_p):,}" if int_p.isdigit() else int_p
            num_pat = rf"(?:{re.escape(int_p)}|{re.escape(int_commas)})\.{re.escape(frac_p)}"
    else:
        int_commas = f"{int(num_clean):,}" if num_clean.isdigit() else num_clean
        num_pat = rf"(?:{re.escape(num_clean)}|{re.escape(int_commas)})"

    # Check number presence with word boundary
    pat = re.compile(rf"(?<![0-9.]){num_pat}(?![0-9])")
    matches = list(pat.finditer(norm_source))
    if not matches:
        # Check equivalent percentage/ratio (e.g. 92.4% vs 0.924)
        try:
            fval = float(num_clean)
            if unit == "%":
                ratio = f"{fval / 100.0:.4f}".rstrip("0").rstrip(".")
                if ratio and re.search(rf"(?<![0-9.]){re.escape(ratio)}(?![0-9])", norm_source):
                    return True, "percent_ratio_equivalent"
                # Check rounded 1 decimal vs 2 decimals in source (e.g., 92.4% vs 92.41%)
                if "." in num_clean:
                    prefix_pat = re.compile(rf"(?<![0-9.]){re.escape(num_clean)}\d")
                    if prefix_pat.search(norm_source):
                        return True, "rounded_match"
        except ValueError:
            pass
        return False, "number_not_found_in_source"

    # Number exists; check if unit appears near at least one occurrence (within 40 chars) or anywhere in source
    unit_core = "%" if unit.strip() == "%" else unit.rstrip("%").strip()
    if claim["kind"] == "scientific":
        return True, "scientific_number_match"

    unit_variants = {unit_core.lower()}
    if unit_core in {"x", "×", "X"}:
        unit_variants.update({"x", "×", "times", "fold", "倍"})
    elif unit_core == "%":
        unit_variants.update({"%", "percent", "percentage"})
    elif unit_core.lower() in {"ms", "sec", "s", "min", "hr"}:
        unit_variants.update({unit_core.lower(), "ms", "sec", "seconds", "s", "minutes", "min", "hours"})
    elif unit_core.lower() in {"k", "m", "b"}:
        unit_variants.update({unit_core.lower(), "thousand", "million", "billion"})
    elif unit_core.lower() in {"k_b t", "kbt", "k_b", "kb"}:
        unit_variants.update({"k_b t", "kbt", "k_b", "kb"})

    for m in matches:
        start = max(0, m.start() - 40)
        end = min(len(norm_source), m.end() + 40)
        window = norm_source[start:end].lower()
        if any(uv in window for uv in unit_variants if uv):
            return True, "number_and_unit_nearby"

    # Number found in source, unit not adjacent (could be table column header unit)
    if any(uv in norm_source.lower() for uv in unit_variants if uv):
        return True, "number_found_unit_in_doc"
    return False, "unit_not_found_in_source"


# --- CJK-aware text width & line wrapping estimation ---

def char_width_em(ch: str) -> float:
    code = ord(ch)
    if (
        0x4E00 <= code <= 0x9FFF
        or 0x3400 <= code <= 0x4DBF
        or 0x3000 <= code <= 0x30FF
        or 0xFF00 <= code <= 0xFFEF
        or 0xAC00 <= code <= 0xD7AF
    ):
        return 1.02
    if ch in "mwMW@%#&":
        return 0.86
    if ch in "ilIjtf1!|.,;:'` ":
        return 0.36
    if ch.isupper():
        return 0.70
    return 0.58


def estimate_text_lines(text: str, width_inches: float, font_size_pt: float, bold: bool = False) -> int:
    """Estimate wrapped line count for a paragraph inside a box of width_inches."""
    if not text:
        return 0
    usable_pts = max(24.0, width_inches * 72.0 - 12.0)  # subtract left/right margins
    scale = 1.06 if bold else 1.0
    total_lines = 0
    for raw_line in text.splitlines() or [""]:
        if not raw_line.strip():
            total_lines += 1
            continue
        cur_w = 0.0
        lines = 1
        # Tokenize by whitespace preserving CJK per-char wrapping
        tokens = re.findall(r"\s+|[^\s]+", raw_line)
        for tok in tokens:
            if tok.isspace():
                w = sum(char_width_em(c) for c in tok) * font_size_pt * scale
                cur_w += w
                continue
            # Check if token contains CJK (can break per char)
            has_cjk = any(char_width_em(c) >= 1.0 for c in tok)
            if has_cjk:
                for c in tok:
                    cw = char_width_em(c) * font_size_pt * scale
                    if cur_w + cw > usable_pts and cur_w > 0:
                        lines += 1
                        cur_w = cw
                    else:
                        cur_w += cw
            else:
                tw = sum(char_width_em(c) for c in tok) * font_size_pt * scale
                if cur_w + tw > usable_pts and cur_w > 0:
                    lines += 1
                    cur_w = tw
                    while cur_w > usable_pts:
                        lines += 1
                        cur_w -= usable_pts
                else:
                    cur_w += tw
        total_lines += lines
    return total_lines


def estimate_box_overflow(
    paragraphs: List[Tuple[str, float, bool]],
    width_inches: float,
    height_inches: float,
    line_spacing: float = 1.26,
    para_gap_pt: float = 5.5,
) -> Tuple[bool, float, float]:
    """Return (is_overflow, estimated_height_pt, available_height_pt)."""
    avail_pt = max(12.0, height_inches * 72.0 - 8.0)
    used_pt = 0.0
    for idx, (text, font_pt, bold) in enumerate(paragraphs):
        if not text:
            continue
        n_lines = estimate_text_lines(text, width_inches, font_pt, bold=bold)
        used_pt += n_lines * font_pt * line_spacing
        if idx > 0:
            used_pt += para_gap_pt
    return used_pt > avail_pt * 1.00, round(used_pt, 1), round(avail_pt, 1)


def lexical_overlap_ratio(slide_text: str, notes_text: str) -> float:
    """Compute containment ratio of slide content tokens repeated verbatim in notes.

    Handles both English words and CJK bigrams. Returns float in [0.0, 1.0].
    """
    def tokenize(s: str) -> set:
        s_low = s.lower()
        words = set(re.findall(r"[a-z0-9]{3,}", s_low))
        cjk = "".join(re.findall(r"[\u4e00-\u9fff]", s_low))
        bigrams = {cjk[i : i + 2] for i in range(max(0, len(cjk) - 1))}
        return words | bigrams

    s_toks = tokenize(slide_text)
    n_toks = tokenize(notes_text)
    if not s_toks or not n_toks:
        return 0.0
    # Containment: fraction of slide tokens repeated in notes AND Jaccard max
    containment_slide = len(s_toks & n_toks) / len(s_toks)
    containment_notes = len(s_toks & n_toks) / len(n_toks)
    jaccard = len(s_toks & n_toks) / len(s_toks | n_toks)
    # High if notes mostly just repeats slide text
    return round(max(jaccard, 0.5 * (containment_slide + containment_notes)), 3)

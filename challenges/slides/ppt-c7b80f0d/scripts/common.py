#!/usr/bin/env python3
"""Shared utilities for the paper-to-academic-PPT skill pipeline.

Uses Python standard library only so every script can import it safely even in
minimal environments before optional dependencies are probed.
"""

from __future__ import annotations

import hashlib
import io
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_BUDGET_SECONDS = 900

DEFAULT_PRESENTATION_RULES: Dict[str, Any] = {
    "slide_density": {
        "max_bullets_per_slide": 5,
        "preferred_bullets_per_slide": 4,
        "wide_figure_max_bullets": 3,
        "max_words_per_bullet_en": 18,
        "max_chars_per_bullet_zh": 36,
        "max_title_chars_en": 72,
        "max_title_chars_zh": 28,
        "max_claim_chars_en": 140,
        "max_claim_chars_zh": 55,
    },
    "figure_layout_geometry": {
        "wide_aspect_ratio_threshold": 1.65,
        "wide_figure_height_share": [0.58, 0.70],
        "narrow_figure_width_share": [0.55, 0.62],
        "min_effective_ppi": 120.0,
        "min_figure_area_ratio": 0.08,
        "max_bottom_whitespace_blank_ratio": 0.98,
    },
    "budget_stop_loss": {
        "total_budget_seconds": 900,
        "baseline_deliverable_deadline_seconds": 600,
        "polish_stop_seconds": 650,
        "assemble_only_seconds": 780,
        "max_polish_rounds": 2,
    },
    "typography_and_layout": {
        "min_title_font_pt": 20.0,
        "min_claim_font_pt": 14.0,
        "min_body_font_pt": 14.0,
        "min_table_font_pt": 14.0,
        "min_caption_font_pt": 14.0,
        "min_source_font_pt": 14.0,
        "min_text_vertical_gap_pt": 4.0,
    },
    "speaker_notes": {
        "require_non_empty_notes": True,
        "max_lexical_overlap_ratio": 0.55,
    },
}


def _parse_yaml_scalar(val_s: str) -> Any:
    s = val_s.strip()
    if s.startswith("[") and s.endswith("]"):
        inner = s[1:-1].strip()
        if not inner:
            return []
        return [_parse_yaml_scalar(part) for part in inner.split(",")]
    if (s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'")):
        return s[1:-1]
    if s.lower() == "true":
        return True
    if s.lower() == "false":
        return False
    if re.match(r"^-?\d+$", s):
        return int(s)
    if re.match(r"^-?\d+\.\d+$", s):
        return float(s)
    return s


def _deep_merge_dict(base: Dict[str, Any], override: Dict[str, Any]) -> Dict[str, Any]:
    out = dict(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _deep_merge_dict(out[k], v)
        else:
            out[k] = v
    return out


def load_presentation_rules(rules_path: Optional[Path] = None) -> Dict[str, Any]:
    """Load rules/presentation_rules.yaml preserving nested sections (PyYAML if available, else indent-aware stdlib fallback)."""
    rules = json.loads(json.dumps(DEFAULT_PRESENTATION_RULES))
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
            parsed = obj
    except Exception:
        # Indent-aware stdlib YAML parser preserving 1-level nested sections (e.g. typography_and_layout: -> min_body_font_pt: 14)
        cur_sec: Optional[str] = None
        for ln in raw_txt.splitlines():
            clean_ln = re.sub(r"\s+#.*$", "", ln).rstrip()
            if not clean_ln.strip() or clean_ln.lstrip().startswith("- "):
                continue
            indent = len(clean_ln) - len(clean_ln.lstrip(" "))
            m_sec = re.match(r"^([a-zA-Z0-9_]+)\s*:\s*$", clean_ln)
            if indent == 0 and m_sec:
                cur_sec = m_sec.group(1)
                parsed.setdefault(cur_sec, {})
                continue
            m_kv = re.match(r"^\s*([a-zA-Z0-9_]+)\s*:\s*(.+)$", clean_ln)
            if m_kv:
                k_name, v_raw = m_kv.group(1), m_kv.group(2).strip()
                if v_raw in (">", "|"):
                    continue
                val = _parse_yaml_scalar(v_raw)
                if indent > 0 and cur_sec:
                    if not isinstance(parsed.get(cur_sec), dict):
                        parsed[cur_sec] = {}
                    parsed[cur_sec][k_name] = val
                else:
                    cur_sec = None
                    parsed[k_name] = val
    return _deep_merge_dict(rules, parsed)


def append_pipeline_history(work_dir: Path, entry: Dict[str, Any]) -> None:
    """Append a structured stage event to <work_dir>/pipeline_history.jsonl for multi-round change_log traceability."""
    try:
        work_dir.mkdir(parents=True, exist_ok=True)
        hist = work_dir / "pipeline_history.jsonl"
        rec = {"timestamp": utc_now_iso(), **entry}
        with hist.open("a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except Exception:
        pass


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


def to_platform_path(
    val: str,
    output_dir: Optional[Path] = None,
    input_dir: Optional[Path] = None,
    work_dir: Optional[Path] = None,
) -> str:
    """Map host/staging paths inside output_dir/input_dir/work_dir to canonical platform paths (/app/output/..., /input/..., /app/work/...)."""
    if not val or not isinstance(val, str):
        return val
    s = val.strip()
    if s.startswith(("/app/output/", "/input/", "/app/work/")) or s in ("/app/output", "/input", "/app/work"):
        return s

    def _try_rel(path_str: str, base: Optional[Path], target_prefix: str) -> Optional[str]:
        if base is None:
            return None
        for b_cand in (str(base), str(base.resolve())):
            b_clean = b_cand.rstrip("/")
            if not b_clean:
                continue
            if path_str == b_clean:
                return target_prefix
            if path_str.startswith(b_clean + "/"):
                rel = path_str[len(b_clean) + 1 :]
                return f"{target_prefix}/{rel}"
        return None

    for base_dir, prefix in ((output_dir, "/app/output"), (input_dir, "/input"), (work_dir, "/app/work")):
        mapped = _try_rel(s, base_dir, prefix)
        if mapped is not None:
            return mapped

    # Also catch temporary staging output/work dirs created during atomic post commits
    m_st = re.search(r"/\.stage_output_[^/]+(?:/(.*))?$", s)
    if m_st:
        rel = m_st.group(1) or ""
        return f"/app/output/{rel}" if rel else "/app/output"
    m_sw = re.search(r"/\.stage_work_[^/]+(?:/(.*))?$", s)
    if m_sw:
        rel = m_sw.group(1) or ""
        return f"/app/work/{rel}" if rel else "/app/work"
    return val


def rewrite_paths_to_platform(
    obj: Any,
    output_dir: Optional[Path] = None,
    input_dir: Optional[Path] = None,
    work_dir: Optional[Path] = None,
) -> Any:
    """Recursively rewrite host/staging filesystem paths inside a JSON-serializable structure to platform paths."""
    if isinstance(obj, str):
        return to_platform_path(obj, output_dir=output_dir, input_dir=input_dir, work_dir=work_dir)
    if isinstance(obj, list):
        return [rewrite_paths_to_platform(x, output_dir=output_dir, input_dir=input_dir, work_dir=work_dir) for x in obj]
    if isinstance(obj, dict):
        return {
            k: rewrite_paths_to_platform(v, output_dir=output_dir, input_dir=input_dir, work_dir=work_dir)
            for k, v in obj.items()
        }
    return obj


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
    """Track elapsed wall-clock time across pipeline steps in <work_dir>/.budget_start using presentation_rules.yaml thresholds."""
    rules_b = (load_presentation_rules().get("budget_stop_loss") or {})
    rule_total = int(rules_b.get("total_budget_seconds", DEFAULT_BUDGET_SECONDS))
    baseline_deadline = int(rules_b.get("baseline_deliverable_deadline_seconds", 600))
    polish_stop = int(rules_b.get("polish_stop_seconds", 650))
    assemble_only = int(rules_b.get("assemble_only_seconds", 780))

    budget = budget_seconds or int(os.environ.get("SKILL_BUDGET_SECONDS", str(rule_total)))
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
    if elapsed < baseline_deadline:
        phase = "build_baseline"
        advice = f"Produce complete baseline pptx + PDF/PNG + result.json before {baseline_deadline}s (aim <= 300s for first post)."
    elif elapsed < polish_stop:
        phase = "polish_window"
        advice = f"Baseline must exist; at most 1 quick targeted fix before hard polish stop at {polish_stop}s."
    elif elapsed < assemble_only:
        phase = "stop_polish_deliver_now"
        advice = f"STOP polishing immediately (elapsed >= {polish_stop}s); finish and report existing synchronized deliverables now."
    else:
        phase = "assemble_only_finalize"
        advice = f"CRITICAL BUDGET (elapsed >= {assemble_only}s, remaining {remaining}s): pipeline.py post runs assemble-only finalize (no rebuild)."

    return {
        "elapsed_seconds": elapsed,
        "budget_seconds": budget,
        "remaining_seconds": remaining,
        "polish_stop_seconds": polish_stop,
        "assemble_only_seconds": assemble_only,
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


# --- Generic font cmap inspection & missing-glyph fallback (zero hardcoded font special-cases) ---

_FCMATCH_CACHE: Dict[Tuple[str, bool, bool], Tuple[Optional[str], Optional[Path]]] = {}
_CMAP_FILE_CACHE: Dict[str, Optional[set]] = {}


def _parse_sfnt_cmap_stdlib(data: bytes) -> Optional[set]:
    """Pure-stdlib TrueType/OpenType cmap parser supporting Format 4 (BMP) and Format 12 (full Unicode)."""
    if len(data) < 12:
        return None
    offset = 0
    if data[:4] == b"ttcf":
        if len(data) < 16:
            return None
        num_fonts = struct.unpack_from(">I", data, 8)[0]
        if num_fonts < 1:
            return None
        offset = struct.unpack_from(">I", data, 12)[0]
    if offset + 12 > len(data):
        return None
    sfnt_ver = data[offset : offset + 4]
    if sfnt_ver not in (b"\x00\x01\x00\x00", b"OTTO", b"true", b"typ1"):
        return None
    num_tables = struct.unpack_from(">H", data, offset + 4)[0]
    cmap_off = None
    cmap_len = 0
    for ti in range(num_tables):
        rec = offset + 12 + ti * 16
        if rec + 16 > len(data):
            break
        tag = data[rec : rec + 4]
        if tag == b"cmap":
            cmap_off, cmap_len = struct.unpack_from(">II", data, rec + 8)
            break
    if cmap_off is None or cmap_off + 4 > len(data):
        return None
    _, num_sub = struct.unpack_from(">HH", data, cmap_off)
    subtables: List[Tuple[int, int, int]] = []
    for si in range(num_sub):
        srec = cmap_off + 4 + si * 8
        if srec + 8 > len(data):
            break
        pid, eid, rel_off = struct.unpack_from(">HHI", data, srec)
        subtables.append((pid, eid, cmap_off + rel_off))

    # Prefer Unicode full-repertoire (3,10)/(0,4)/(0,6), then BMP (3,1)/(0,3)
    def _rank(st: Tuple[int, int, int]) -> int:
        pid, eid, _ = st
        if (pid, eid) in ((3, 10), (0, 4), (0, 6)):
            return 0
        if (pid, eid) in ((3, 1), (0, 3)):
            return 1
        if pid == 0:
            return 2
        return 3

    subtables.sort(key=_rank)
    codepoints: set = set()
    for _, _, sub_off in subtables:
        if sub_off + 4 > len(data):
            continue
        fmt = struct.unpack_from(">H", data, sub_off)[0]
        if fmt == 12 and sub_off + 16 <= len(data):
            n_groups = struct.unpack_from(">I", data, sub_off + 12)[0]
            pos = sub_off + 16
            for _ in range(n_groups):
                if pos + 12 > len(data):
                    break
                start_cp, end_cp, start_gid = struct.unpack_from(">III", data, pos)
                pos += 12
                if end_cp >= start_cp and (end_cp - start_cp) <= 0x110000:
                    for cp in range(start_cp, min(end_cp + 1, 0x110000)):
                        if start_gid + (cp - start_cp) != 0:
                            codepoints.add(cp)
            if codepoints:
                return codepoints
        elif fmt == 4 and sub_off + 14 <= len(data):
            seg_count_x2 = struct.unpack_from(">H", data, sub_off + 6)[0]
            seg_count = seg_count_x2 // 2
            end_arr = sub_off + 14
            start_arr = end_arr + seg_count_x2 + 2
            delta_arr = start_arr + seg_count_x2
            range_arr = delta_arr + seg_count_x2
            if range_arr + seg_count_x2 > len(data):
                continue
            for si in range(seg_count):
                end_c = struct.unpack_from(">H", data, end_arr + si * 2)[0]
                start_c = struct.unpack_from(">H", data, start_arr + si * 2)[0]
                if start_c == 0xFFFF and end_c == 0xFFFF:
                    break
                id_delta = struct.unpack_from(">h", data, delta_arr + si * 2)[0]
                ro_pos = range_arr + si * 2
                id_ro = struct.unpack_from(">H", data, ro_pos)[0]
                for cp in range(start_c, end_c + 1):
                    if id_ro == 0:
                        gid = (cp + id_delta) & 0xFFFF
                    else:
                        g_off = ro_pos + id_ro + (cp - start_c) * 2
                        if g_off + 2 > len(data):
                            gid = 0
                        else:
                            gid = struct.unpack_from(">H", data, g_off)[0]
                            if gid != 0:
                                gid = (gid + id_delta) & 0xFFFF
                    if gid != 0:
                        codepoints.add(cp)
            if codepoints:
                return codepoints
    return codepoints or None


def read_font_cmap_codepoints(font_path: Optional[Path]) -> Optional[set]:
    """Return the set of Unicode codepoints supported by a TTF/OTF/TTC font file (cached)."""
    if not font_path or not font_path.is_file():
        return None
    key = str(font_path.resolve())
    if key in _CMAP_FILE_CACHE:
        return _CMAP_FILE_CACHE[key]
    cps: Optional[set] = None
    try:
        raw = font_path.read_bytes()
        try:
            from fontTools.ttLib import TTFont  # type: ignore

            with TTFont(io.BytesIO(raw), fontNumber=0, lazy=True) as tt:
                best = tt.getBestCmap()
                if best:
                    cps = set(best.keys())
        except Exception:
            cps = None
        if cps is None:
            cps = _parse_sfnt_cmap_stdlib(raw)
    except Exception:
        cps = None
    _CMAP_FILE_CACHE[key] = cps
    return cps


def resolve_host_font_file(
    family: str,
    bold: bool = False,
    italic: bool = False,
) -> Tuple[Optional[str], Optional[Path]]:
    """Resolve a font family (+ bold/italic) via fontconfig `fc-match` to (matched_family, font_file_path)."""
    fam = (family or "").strip()
    if not fam:
        return None, None
    key = (fam.lower(), bool(bold), bool(italic))
    if key in _FCMATCH_CACHE:
        return _FCMATCH_CACHE[key]
    fc_match = shutil.which("fc-match")
    if not fc_match:
        _FCMATCH_CACHE[key] = (None, None)
        return None, None
    spec = fam
    if bold:
        spec += ":weight=bold"
    if italic:
        spec += ":slant=italic"
    rc, out, _ = run_cmd([fc_match, "-f", "%{family}\t%{file}\n", spec], timeout=10)
    if rc == 0 and out.strip():
        line = out.strip().splitlines()[0]
        parts = line.split("\t", 1)
        if len(parts) == 2:
            mfam = parts[0].split(",")[0].strip()
            fpath = Path(parts[1].strip())
            if fpath.is_file():
                _FCMATCH_CACHE[key] = (mfam, fpath)
                return mfam, fpath
    _FCMATCH_CACHE[key] = (None, None)
    return None, None


def get_font_cmap(family: Optional[str], bold: bool = False, italic: bool = False) -> Optional[set]:
    """Return supported Unicode codepoints for the host font resolved for `family`."""
    if not family:
        return None
    _, fpath = resolve_host_font_file(family, bold=bold, italic=italic)
    return read_font_cmap_codepoints(fpath)


def find_fallback_font_for_char(
    ch: str,
    prefer_serif: bool = False,
    bold: bool = False,
    installed_fonts: Optional[List[str]] = None,
) -> Optional[str]:
    """Find the first installed generic fallback font whose cmap actually supports `ch`."""
    cp = ord(ch)
    is_cjk = (
        0x4E00 <= cp <= 0x9FFF
        or 0x3400 <= cp <= 0x4DBF
        or 0x3000 <= cp <= 0x30FF
        or 0xFF00 <= cp <= 0xFFEF
        or 0xAC00 <= cp <= 0xD7AF
    )
    if is_cjk:
        chain = [
            "Noto Sans CJK SC",
            "Noto Sans SC",
            "WenQuanYi Micro Hei",
            "Droid Sans Fallback",
            "AR PL UMing CN",
            "DejaVu Sans",
        ]
    elif prefer_serif:
        chain = [
            "DejaVu Serif",
            "DejaVu Sans",
            "Liberation Serif",
            "Liberation Sans",
            "Noto Serif",
            "Noto Sans",
            "FreeSerif",
            "FreeSans",
        ]
    else:
        chain = [
            "DejaVu Sans",
            "DejaVu Serif",
            "Liberation Sans",
            "Liberation Serif",
            "Noto Sans",
            "Noto Serif",
            "FreeSans",
            "FreeSerif",
        ]
    inst_low = {f.lower() for f in (installed_fonts or [])} if installed_fonts else None
    for cand in chain:
        if inst_low is not None and cand.lower() not in inst_low:
            continue
        cmap = get_font_cmap(cand, bold=bold)
        if cmap is not None and cp in cmap:
            return cand
    # Last resort: check chain without bold constraint
    for cand in chain:
        if inst_low is not None and cand.lower() not in inst_low:
            continue
        cmap = get_font_cmap(cand, bold=False)
        if cmap is not None and cp in cmap:
            return cand
    return None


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


# --- WCAG 2.1 color contrast helpers ---

def relative_luminance(rgb: Tuple[int, int, int]) -> float:
    """Compute WCAG 2.1 relative luminance for an 8-bit sRGB tuple."""
    def _lin(c: int) -> float:
        s = max(0.0, min(1.0, c / 255.0))
        return s / 12.92 if s <= 0.04045 else ((s + 0.055) / 1.055) ** 2.4

    return 0.2126 * _lin(rgb[0]) + 0.7152 * _lin(rgb[1]) + 0.0722 * _lin(rgb[2])


def contrast_ratio(rgb1: Tuple[int, int, int], rgb2: Tuple[int, int, int]) -> float:
    """Compute WCAG 2.1 contrast ratio in [1.0, 21.0]."""
    l1 = relative_luminance(rgb1)
    l2 = relative_luminance(rgb2)
    hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
    return round((hi + 0.05) / (lo + 0.05), 2)


def pick_high_contrast_text_rgb(
    bg_rgb: Tuple[int, int, int],
    preferred_dark: Tuple[int, int, int] = (20, 42, 72),
    preferred_light: Tuple[int, int, int] = (255, 255, 255),
) -> Tuple[int, int, int]:
    """Return a high-contrast (>=4.5:1) foreground RGB for `bg_rgb`."""
    cr_dark = contrast_ratio(preferred_dark, bg_rgb)
    cr_light = contrast_ratio(preferred_light, bg_rgb)
    if cr_dark >= 4.5 and cr_dark >= cr_light:
        return preferred_dark
    if cr_light >= 4.5 and cr_light > cr_dark:
        return preferred_light
    return (0, 0, 0) if contrast_ratio((0, 0, 0), bg_rgb) >= contrast_ratio((255, 255, 255), bg_rgb) else (255, 255, 255)


# --- Complete-sentence trimming & truncation defect detection (ZERO silent '...' truncation) ---

_ABBREV_ENDING_RE = re.compile(
    r"(?:\b(?:Sec|Secs|pp|p|vs|Fig|Figs|Eq|Eqs|Tab|Tabs|Ref|Refs|Rev|Phys|Proc|Nat|Sci|Chem|Biol|Lett|Comm|Int|Am|Soc|J|al|e\.g|i\.e|No|Vol|Dr|Prof|approx|ca|cf|viz|Ch|App)|(?:\b[A-Z]))$",
    re.IGNORECASE,
)


def split_sentences_safe(text: str) -> List[str]:
    """Split text into sentences without breaking inside [...] / (...) or after academic abbreviations (Sec., Fig., Rev., al., p.)."""
    s = re.sub(r"\s+", " ", (text or "").replace("-\n", "").replace("\n", " ")).strip()
    if not s:
        return []
    out: List[str] = []
    start = 0
    paren_d = 0
    brack_d = 0
    n = len(s)
    i = 0
    while i < n:
        ch = s[i]
        if ch == "(":
            paren_d += 1
        elif ch == ")" and paren_d > 0:
            paren_d -= 1
        elif ch == "[":
            brack_d += 1
        elif ch == "]" and brack_d > 0:
            brack_d -= 1
        elif ch in ".!?" and paren_d == 0 and brack_d == 0 and i + 1 < n and s[i + 1] == " ":
            nxt_idx = i + 2
            while nxt_idx < n and s[nxt_idx] == " ":
                nxt_idx += 1
            if nxt_idx < n and (s[nxt_idx].isupper() or s[nxt_idx].isdigit() or "\u4e00" <= s[nxt_idx] <= "\u9fff"):
                prefix = s[start:i].rstrip()
                if ch != "." or not _ABBREV_ENDING_RE.search(prefix):
                    seg = s[start : i + 1].strip()
                    if seg:
                        out.append(seg)
                    start = nxt_idx
                    i = nxt_idx
                    continue
        i += 1
    tail = s[start:].strip()
    if tail:
        out.append(tail)
    return out
_DANGLING_WORDS = {
    "of", "in", "on", "to", "for", "with", "by", "at", "from", "as", "and", "or", "but",
    "the", "a", "an", "that", "which", "where", "when", "is", "are", "was", "were", "be",
    "been", "being", "has", "have", "had", "can", "could", "will", "would", "may", "might",
    "this", "these", "those", "their", "its", "our", "into", "over", "under", "between",
    "through", "across", "via", "per", "than", "then", "also", "both", "each", "such",
    "not", "no", "nor", "if", "while", "since", "because", "although", "however",
}


def _strip_unclosed_trailing_bracket(s: str) -> str:
    """Fix unbalanced opening or closing brackets/parens so text never has stray unclosed delimiters."""
    for opener, closer in (("(", ")"), ("[", "]"), ("（", "）")):
        # Drop stray leading closing delimiter before any opener (e.g. broken citation fragment)
        while s.find(closer) != -1 and (s.find(opener) == -1 or s.find(closer) < s.find(opener)):
            pos_c = s.find(closer)
            # Keep if prefix is just a short list marker like "a)"
            if pos_c <= 2 and s[:pos_c].isalnum():
                break
            after = s[pos_c + 1 :].lstrip(" ,;:-—")
            s = after if len(after) >= 12 else (s[:pos_c] + s[pos_c + 1 :]).strip()
        depth = 0
        last_open_at_zero = -1
        for i, ch in enumerate(s):
            if ch == opener:
                if depth == 0:
                    last_open_at_zero = i
                depth += 1
            elif ch == closer and depth > 0:
                depth -= 1
        if depth > 0 and last_open_at_zero >= 0:
            s = s[:last_open_at_zero].rstrip(" ,;:-—|")
    return s


def trim_complete_text(text: str, max_chars: int = 128) -> str:
    """Shorten text to <= max_chars at a complete sentence/clause boundary WITHOUT ellipsis, unclosed parens, or dangling words."""
    s = re.sub(r"\s+", " ", (text or "").strip())
    # Clean any pre-existing trailing ellipsis from source snippets
    s = re.sub(r"(?:\.{3}|…)+\s*$", "", s).strip()
    if len(s) <= max_chars:
        s = _strip_unclosed_trailing_bracket(s)
        return s

    cut = s[:max_chars]
    min_idx = max(18, int(max_chars * 0.45))

    # 1. Prefer a true complete sentence boundary (outside brackets, not an abbreviation like Sec./pp./vs.)
    pos = len(cut)
    chosen: Optional[str] = None
    while pos > min_idx:
        idx = max(cut.rfind(". ", 0, pos), cut.rfind("? ", 0, pos), cut.rfind("! ", 0, pos), cut.rfind("。", 0, pos))
        if idx < min_idx:
            break
        prefix = cut[:idx].rstrip()
        if not _ABBREV_ENDING_RE.search(prefix) and prefix.count("(") == prefix.count(")") and prefix.count("[") == prefix.count("]"):
            punct = cut[idx]
            chosen = prefix + (punct if punct in ".!?。" else ".")
            break
        pos = idx

    # 2. Try independent clause boundary outside brackets
    if chosen is None:
        for sep in ("; ", " — ", " | ", ", "):
            pos = len(cut)
            while pos > min_idx:
                idx = cut.rfind(sep, 0, pos)
                if idx < min_idx:
                    break
                prefix = cut[:idx].rstrip(" ,;:-—|")
                if prefix.count("(") == prefix.count(")") and prefix.count("[") == prefix.count("]"):
                    chosen = prefix
                    break
                pos = idx
            if chosen is not None:
                break

    # 3. Clean word boundary fallback
    if chosen is None:
        sp = cut.rfind(" ")
        chosen = (cut[:sp] if sp >= 16 else cut).rstrip(" ,;:-—|")

    chosen = _strip_unclosed_trailing_bracket(chosen).rstrip(" ,;:-—|<>=+−≤≥×·/")

    # Drop trailing dangling prepositions/articles/conjunctions/abbreviations/math operators
    words = chosen.split()
    while len(words) > 3:
        tail = words[-1].rstrip(".,;:!?")
        if not tail or tail.lower() in _DANGLING_WORDS or _ABBREV_ENDING_RE.search(tail) or re.fullmatch(r"[<>=+\-−≤≥×·/]+", tail):
            words.pop()
            chosen = " ".join(words).rstrip(" ,;:-—|<>=+−≤≥×·/")
            chosen = _strip_unclosed_trailing_bracket(chosen).rstrip(" ,;:-—|<>=+−≤≥×·/")
            words = chosen.split()
        else:
            break

    if chosen and chosen[-1] not in ".!?。)]）”\"'":
        chosen = chosen + "."
    return chosen


def detect_truncation_defects(text: str) -> List[Dict[str, str]]:
    """Detect ellipsis truncation, unbalanced brackets/parens, and dangling half-sentence endings."""
    defects: List[Dict[str, str]] = []
    if not text or not text.strip():
        return defects
    for raw_line in text.splitlines():
        ln = raw_line.strip()
        if not ln or len(ln) < 4:
            continue
        # Strip leading bullet marker
        body = re.sub(r"^[•\-–—*]\s*", "", ln).strip()
        if not body:
            continue
        # 1. Trailing ellipsis truncation (outside math sequences like "1, 2, ..., n")
        if re.search(r"(?:…|\.{3})\s*[\.\)]?\s*$", body):
            defects.append({"kind": "ellipsis_truncation", "snippet": body[-60:]})
        # 2. Unbalanced parentheses / brackets (ignore leading list marker like "a)" and half-open math intervals like "[0, 1)")
        cleaned_b = re.sub(r"^\(?[a-zA-Z0-9]\)\s+", "", body)
        cleaned_b = re.sub(r"[\[\(]\s*[+-−∞\d.]+\s*,\s*[+-−∞\d.]+\s*[\]\)]", "", cleaned_b)
        for op, cl, label in (("(", ")", "parentheses"), ("[", "]", "square_brackets"), ("（", "）", "cjk_parentheses")):
            if cleaned_b.count(op) != cleaned_b.count(cl):
                defects.append({"kind": f"unbalanced_{label}", "snippet": body[-60:]})
                break
        # 3. Dangling half-sentence / abbreviation / math-operator truncation at end of line
        if re.search(r"[,;:\(\[（<>=≤≥]\s*\.?\s*$", body):
            defects.append({"kind": "dangling_punctuation", "snippet": body[-60:]})
        elif len(body.split()) >= 4:
            # Trailing abbreviation cut off (e.g. "... Sec." or "... vs." or "... p.")
            if re.search(r"(?:\|\s*(?:Sec|pp|p|Fig|Eq|Tab)|(?:\b(?:Sec|pp|vs|Fig|Eq|Tab|e\.g|i\.e)))\.\s*$", body, re.IGNORECASE):
                defects.append({"kind": "dangling_abbreviation", "snippet": body[-60:]})
            else:
                # Sentence ending on a dangling function word before final period (e.g. "... achieves improvement of.")
                # Exclude standalone single-letter math variable "a" unless preceded by an English preposition/copula (e.g. "is a.").
                m_end = re.search(r"\b([A-Za-z]+)\.\s*$", body)
                if m_end:
                    end_w = m_end.group(1).lower()
                    if end_w in {
                        "of", "in", "to", "for", "with", "by", "at", "from", "and", "or", "but",
                        "the", "an", "that", "which", "where", "when", "into", "between",
                        "through", "across", "via", "has", "have",
                    }:
                        defects.append({"kind": "dangling_half_sentence", "snippet": body[-60:]})
                    elif end_w == "a" and re.search(
                        r"\b(?:is|are|was|were|as|of|in|on|to|for|with|by|at|from|into|than|like)\s+a\.\s*$",
                        body,
                        re.IGNORECASE,
                    ):
                        defects.append({"kind": "dangling_half_sentence", "snippet": body[-60:]})
    return defects


# --- Formula symbol tokenization for post-render completeness verification ---

_FORMULA_OP_WORDS = ("limsup", "liminf", "argmax", "argmin", "inf", "sup", "min", "max", "lim", "log", "ln", "exp", "sin", "cos", "tan", "det", "tr", "pr")
_FORMULA_LATEX_MAP = {
    r"\alpha": "α", r"\beta": "β", r"\gamma": "γ", r"\delta": "δ", r"\epsilon": "ε", r"\varepsilon": "ε",
    r"\zeta": "ζ", r"\eta": "η", r"\theta": "θ", r"\vartheta": "θ", r"\iota": "ι", r"\kappa": "κ",
    r"\lambda": "λ", r"\mu": "μ", r"\nu": "ν", r"\xi": "ξ", r"\pi": "π", r"\rho": "ρ", r"\sigma": "σ",
    r"\tau": "τ", r"\upsilon": "υ", r"\phi": "φ", r"\varphi": "φ", r"\chi": "χ", r"\psi": "ψ", r"\omega": "ω",
    r"\Gamma": "Γ", r"\Delta": "Δ", r"\Theta": "Θ", r"\Lambda": "Λ", r"\Xi": "Ξ", r"\Pi": "Π",
    r"\Sigma": "Σ", r"\Phi": "Φ", r"\Psi": "Ψ", r"\Omega": "Ω",
    r"\sum": "∑", r"\prod": "∏", r"\int": "∫", r"\partial": "∂", r"\nabla": "∇", r"\infty": "∞",
    r"\le": "≤", r"\leq": "≤", r"\ge": "≥", r"\geq": "≥", r"\neq": "≠", r"\ne": "≠", r"\approx": "≈",
    r"\sim": "∼", r"\equiv": "≡", r"\pm": "±", r"\times": "×", r"\cdot": "·", r"\to": "→", r"\rightarrow": "→",
    r"\leftarrow": "←", r"\Rightarrow": "⇒", r"\in": "∈", r"\notin": "∉", r"\forall": "∀", r"\exists": "∃",
    r"\ell": "ℓ", r"\inf": "inf", r"\sup": "sup", r"\min": "min", r"\max": "max", r"\lim": "lim",
    r"\log": "log", r"\ln": "ln", r"\exp": "exp", r"\arg": "arg", r"\det": "det", r"\Tr": "tr", r"\Pr": "pr",
}
_FORMULA_SCRIPT_NORM = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻₀₁₂₃₄₅₆₇₈₉₊₋−", "0123456789+-0123456789+--")


def extract_formula_symbol_tokens(expr: str, strip_label: Optional[str] = None) -> List[str]:
    """Normalize a formula (LaTeX or Unicode) into atomic symbol tokens for source-vs-rendered comparison."""
    s = (expr or "").strip()
    if not s:
        return []
    if strip_label:
        lbl = strip_label.strip()
        if lbl:
            s = s.replace(f"({lbl})", " ").replace(lbl, " ")
    # Remove trailing equation number like "(1)" or "(Eq. 2)"
    s = re.sub(r"\(\s*(?:Eq\.?\s*)?\d+\s*\)\s*$", "", s)
    # Replace LaTeX commands with canonical symbols
    for cmd, repl in sorted(_FORMULA_LATEX_MAP.items(), key=lambda kv: len(kv[0]), reverse=True):
        s = re.sub(re.escape(cmd) + r"(?![A-Za-z])", f" {repl} ", s)
    # Strip formatting wrappers while preserving their inner arguments
    s = re.sub(r"\\(?:mathrm|text|textbf|textit|mathbf|mathcal|mathbb|operatorname|boldsymbol|hat|bar|tilde|vec|overline|underline)\s*\{([^}]*)\}", r" \1 ", s)
    s = re.sub(r"\\frac\s*\{([^}]*)\}\s*\{([^}]*)\}", r" \1 / \2 ", s)
    s = re.sub(r"\\(?:left|right|big|Big|bigg|Bigg|displaystyle|quad|qquad|,|;|!)", " ", s)
    s = s.replace(r"\|", " ‖ ")
    s = s.translate(_FORMULA_SCRIPT_NORM)
    # Separate math operators glued directly to short ASCII subscripts in PDF text (e.g. "infq" -> "inf q", "supx" -> "sup x")
    # while leaving ordinary English words (information, super, minimal, maximum, limit, etc.) intact
    s = re.sub(r"(?<![A-Za-z])(limsup|liminf|argmax|argmin|inf|sup|min|max|lim)(?=[a-zA-Z0-9]{1,2}(?![a-zA-Z]))", r"\1 ", s)
    # Tokenize into math operators, Greek/special math chars, identifiers, and digits
    toks = re.findall(
        r"(?:limsup|liminf|argmax|argmin|\binf\b|\bsup\b|\bmin\b|\bmax\b|\blim\b|\blog\b|\bln\b|\bexp\b|\bdet\b|[A-Za-z]+|\d+(?:\.\d+)?|[=≤≥<>≠≈∼≡+\-±×·/∑∏∫∂∇∈∉∀∃→←⇒∞‖α-ωΑ-Ωℓ𝔼ℝℕℤℙ])",
        s,
    )
    return [t.lower() if t.lower() in _FORMULA_OP_WORDS else t for t in toks]

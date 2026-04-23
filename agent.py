"""
agent.py
BMI Rights Resolution Copilot – Core Agent Logic
-------------------------------------------------
• Parses an uploaded cue sheet (Excel or CSV via pandas)
• Identifies 'exception' rows (incomplete / ambiguous metadata)
• Scores each row against the mock BMI song database using fuzzy matching
• Returns ranked candidate matches with confidence scores and natural-language rationale
"""

from __future__ import annotations
import re
from dataclasses import dataclass, field
from typing import Optional

import pandas as pd
from rapidfuzz import fuzz

from song_database import SONG_DATABASE

# ── Weights for individual matching signals ────────────────────────────────────
WEIGHT_TITLE_EXACT     = 45
WEIGHT_TITLE_FUZZY_HI  = 35   # ≥ 85 token-sort ratio
WEIGHT_TITLE_FUZZY_MID = 22   # ≥ 65
WEIGHT_TITLE_FUZZY_LO  = 10   # ≥ 45
WEIGHT_ALIAS           = 30   # alias list match (typo variants)
WEIGHT_COMPOSER_EXACT  = 30
WEIGHT_COMPOSER_ABBREV = 20   # abbreviated first name match
WEIGHT_COMPOSER_FUZZY  = 12
WEIGHT_PUBLISHER       = 18
WEIGHT_ISWC            = 50   # definitive identifier


@dataclass
class CueRow:
    cue_number: str
    title: str
    composer: str
    publisher: str
    iswc: str
    usage: str
    timing: str
    notes: str = ""

    def is_exception(self) -> bool:
        missing = {"", "— missing —", "n/a", "unknown", "unknown track", "???"}
        for val in (self.title, self.composer, self.publisher, self.iswc):
            v = val.strip().lower()
            if v in missing or "missing" in v:
                return True
        # Abbreviated composer name is ambiguous (e.g. "D. Kim")
        if re.match(r"^[A-Z]\.\s+\w+$", self.composer.strip()):
            return True
        return False

    def missing_fields(self) -> list[str]:
        missing_sentinel = {"", "— missing —", "n/a", "unknown", "unknown track", "???"}
        out = []
        for label, val in [("Title", self.title), ("Composer", self.composer),
                           ("Publisher", self.publisher), ("ISWC", self.iswc)]:
            v = val.strip().lower()
            if v in missing_sentinel or "missing" in v:
                out.append(label)
        if re.match(r"^[A-Z]\.\s+\w+$", self.composer.strip()):
            out.append("Composer (abbreviated)")
        return out


@dataclass
class MatchResult:
    rank: int
    song: dict
    confidence: float          # 0-100
    signals: list[str]         # bullet-point evidence
    rationale: str             # human-readable summary


# ── Name-matching helper ───────────────────────────────────────────────────────

def _normalize(text: str) -> str:
    return re.sub(r"[^a-z0-9\s]", "", text.lower()).strip()


def _abbreviated_name_match(abbrev: str, full_name: str) -> bool:
    """
    Returns True if `abbrev` looks like an abbreviated version of `full_name`.
    E.g. 'D. Kim' matches 'David Kim', 'S. Mitchell' matches 'Sarah Mitchell'.
    """
    abbrev = abbrev.strip()
    parts_full = full_name.split()
    parts_abbrev = abbrev.split()

    if len(parts_abbrev) < 2 or len(parts_full) < 2:
        return False

    # Last name must match
    if _normalize(parts_abbrev[-1]) != _normalize(parts_full[-1]):
        return False

    # First initial of abbrev must match first char of full first name
    first_abbrev = re.sub(r"\.", "", parts_abbrev[0])
    first_full = parts_full[0][0]
    return first_abbrev.lower() == first_full.lower()


# ── Scoring engine ─────────────────────────────────────────────────────────────

def _score_song(cue: CueRow, song: dict) -> tuple[float, list[str]]:
    """
    Returns (raw_score, [signal_strings]).
    Raw score is then normalised to 0-100.
    """
    score = 0
    max_possible = 0
    signals: list[str] = []

    cue_title = _normalize(cue.title)
    song_title = _normalize(song["title"])
    aliases = [_normalize(a) for a in song.get("aliases", [])]
    cue_is_unknown = cue_title in {"", "unknown", "unknown track", "— missing —"}

    # ── Title / alias ────────────────────────────────────────────────────────
    if not cue_is_unknown:
        max_possible += WEIGHT_TITLE_EXACT

        if cue_title == song_title:
            score += WEIGHT_TITLE_EXACT
            signals.append(f'Exact title match: "{song["title"]}"')
        elif cue_title in aliases:
            score += WEIGHT_ALIAS
            signals.append(f'Title alias match: "{song["title"]}" (registered variant)')
        else:
            ts_ratio = fuzz.token_sort_ratio(cue_title, song_title)
            # Also check against aliases
            alias_ratio = max((fuzz.token_sort_ratio(cue_title, a) for a in aliases), default=0)
            best_ratio = max(ts_ratio, alias_ratio)

            if best_ratio >= 85:
                score += WEIGHT_TITLE_FUZZY_HI
                signals.append(f'Strong title similarity ({best_ratio}%): likely transcription error')
            elif best_ratio >= 65:
                score += WEIGHT_TITLE_FUZZY_MID
                signals.append(f'Moderate title similarity ({best_ratio}%): possible variant')
            elif best_ratio >= 45:
                score += WEIGHT_TITLE_FUZZY_LO
                signals.append(f'Partial title similarity ({best_ratio}%)')

    # ── Composer ─────────────────────────────────────────────────────────────
    cue_composer = cue.composer.strip()
    composer_missing = cue_composer.lower() in {"", "— missing —", "n/a"}

    if not composer_missing:
        max_possible += WEIGHT_COMPOSER_EXACT
        matched_composer = False
        for db_composer in song["composers"]:
            if _normalize(cue_composer) == _normalize(db_composer):
                score += WEIGHT_COMPOSER_EXACT
                signals.append(f'Exact composer match: {db_composer}')
                matched_composer = True
                break
            if _abbreviated_name_match(cue_composer, db_composer):
                score += WEIGHT_COMPOSER_ABBREV
                signals.append(f'Composer abbreviated name matches: {db_composer}')
                matched_composer = True
                break
            fuzzy_c = fuzz.token_sort_ratio(_normalize(cue_composer), _normalize(db_composer))
            if fuzzy_c >= 75:
                score += WEIGHT_COMPOSER_FUZZY
                signals.append(f'Composer fuzzy match ({fuzzy_c}%): {db_composer}')
                matched_composer = True
                break
        if not matched_composer:
            signals.append(f'Composer "{cue_composer}" not matched to {", ".join(song["composers"])}')

    # ── Publisher ────────────────────────────────────────────────────────────
    cue_publisher = cue.publisher.strip()
    publisher_missing = cue_publisher.lower() in {"", "— missing —", "n/a"}

    if not publisher_missing:
        max_possible += WEIGHT_PUBLISHER
        for db_pub in song["publishers"]:
            ratio = fuzz.partial_ratio(_normalize(cue_publisher), _normalize(db_pub))
            if ratio >= 78:
                score += WEIGHT_PUBLISHER
                signals.append(f'Publisher match: {db_pub} ({ratio}% similarity)')
                break

    # ── ISWC ─────────────────────────────────────────────────────────────────
    raw_iswc = cue.iswc.strip().lower()
    iswc_missing = raw_iswc in {"", "— missing —", "\u2014 missing \u2014", "n/a", "missing"} \
                   or "missing" in raw_iswc

    if not iswc_missing:
        cue_iswc  = re.sub(r"[\s\-\.\u2014]", "", cue.iswc).upper()
        song_iswc = re.sub(r"[\s\-\.\u2014]", "", song["iswc"]).upper()
        max_possible += WEIGHT_ISWC
        if cue_iswc == song_iswc:
            score += WEIGHT_ISWC
            signals.append(f'ISWC definitive match: {song["iswc"]}')

    # ── Normalise ─────────────────────────────────────────────────────────────
    if max_possible == 0:
        # No data at all – return a low base score
        confidence = 20.0
    else:
        confidence = round((score / max_possible) * 100, 1)

    return confidence, signals


def _build_rationale(cue: CueRow, song: dict, confidence: float, signals: list[str]) -> str:
    if not signals:
        return (f"No direct field matches found. '{song['title']}' by {', '.join(song['composers'])} "
                f"included as a low-confidence candidate for analyst review.")

    intro = (f"Candidate '{song['title']}' (BMI Work ID: {song['bmi_work_id']}) "
             f"scores {confidence}% confidence. ")
    bullet_lines = "; ".join(signals)
    missing = cue.missing_fields()
    if missing:
        suffix = f" Missing fields that could not be validated: {', '.join(missing)}."
    else:
        suffix = " All available fields validated."

    return intro + bullet_lines + "." + suffix


# ── Public API ─────────────────────────────────────────────────────────────────

def parse_cuesheet(df: pd.DataFrame) -> list[CueRow]:
    """
    Convert a raw DataFrame (from the uploaded Excel) into CueRow objects.
    Handles the production-header rows at the top of the cue sheet.
    """
    # Find the header row that contains 'Cue #' as a cell value (exact column header)
    header_row_idx = None
    for idx, row in df.iterrows():
        cell_values = [str(v).strip() for v in row.values]
        if any(v.lower() in ("cue #", "cue#") for v in cell_values):
            header_row_idx = idx
            break

    if header_row_idx is None:
        raise ValueError("Could not locate column headers in the uploaded file.")

    # Re-read from that header row downward
    data = df.iloc[header_row_idx + 1:].copy()
    data.columns = df.iloc[header_row_idx].tolist()
    data = data.reset_index(drop=True)

    def clean(val) -> str:
        if pd.isna(val):
            return ""
        s = str(val).strip()
        return "" if s.lower() in {"nan", "none"} else s

    cues = []
    for _, row in data.iterrows():
        vals = [clean(v) for v in row.values]
        if len(vals) < 7:
            continue
        cue_num   = vals[0]
        title     = vals[1]
        composer  = vals[2]
        publisher = vals[3]
        iswc      = vals[4]
        usage     = vals[5]
        timing    = vals[6]
        notes     = vals[7] if len(vals) > 7 else ""

        # Skip blank rows and footer / non-cue rows (valid cue numbers look like CQ001)
        if not cue_num or not re.match(r"^CQ\d+$", cue_num.strip()):
            continue
        cues.append(CueRow(cue_num, title, composer, publisher, iswc, usage, timing, notes))

    return cues


def find_matches(cue: CueRow, top_n: int = 3) -> list[MatchResult]:
    """
    Score every song in the database against this cue and return the top N matches.
    """
    scored = []
    for song in SONG_DATABASE:
        confidence, signals = _score_song(cue, song)
        scored.append((confidence, signals, song))

    scored.sort(key=lambda x: x[0], reverse=True)
    results = []
    for rank, (confidence, signals, song) in enumerate(scored[:top_n], start=1):
        rationale = _build_rationale(cue, song, confidence, signals)
        results.append(MatchResult(
            rank=rank,
            song=song,
            confidence=confidence,
            signals=signals,
            rationale=rationale,
        ))
    return results


def run_agent(df: pd.DataFrame) -> tuple[list[CueRow], dict[str, list[MatchResult]]]:
    """
    Entry point: parse a DataFrame and return
      - all cue rows
      - a dict mapping cue_number → [MatchResult, ...] for each exception row
    """
    cues = parse_cuesheet(df)
    exceptions: dict[str, list[MatchResult]] = {}
    for cue in cues:
        if cue.is_exception():
            exceptions[cue.cue_number] = find_matches(cue, top_n=1)
    return cues, exceptions

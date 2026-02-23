"""
====================================================================
WHAT TO MODIFY (Quick User Guide)
====================================================================

This script ranks companies based on semantic-like keyword scoring.

You usually only need to modify:

--------------------------------------------------------------------
1️⃣ INPUT / OUTPUT FILE
--------------------------------------------------------------------
Located at the bottom of the file in:

    cfg = ScoringConfig(
        input_path="Book2.xlsx",
        output_path="robot_foundation_model_ranked.xlsx",
        description_col="Description",
    )

Modify:
    input_path      → your Excel file name
    output_path     → your output file name
    description_col → which column contains company descriptions

Example:
    input_path="MyExport.xlsx"
    description_col="Business Description"


--------------------------------------------------------------------
2️⃣ WHAT YOU WANT (Positive Signals)
--------------------------------------------------------------------
Located inside ScoringConfig:

    pos_high     → strong core signals (foundation model, general-purpose, etc.)
    pos_manip    → manipulation / dexterity signals
    pos_sim      → simulation / sim2real signals
    pos_generic  → light robotics signals (low weight)

Each entry is:
    "keyword or phrase": weight

How weight works:
    1.0   = weak signal
    2.0   = moderate signal
    3.0   = strong signal
    4.0+  = very strong signal

Example:
    "foundation model": 4.0  # extremely important
    "humanoid": 2.0          # moderately important


--------------------------------------------------------------------
3️⃣ WHAT YOU DON'T WANT (Negative Signals)
--------------------------------------------------------------------
Located in:

    neg_vertical = { ... }

These reduce score.

Higher weight = stronger penalty.

Example:
    "drone": 4.0      # heavily penalized
    "agriculture": 2.0  # lightly penalized

The penalty strength is controlled by:

    neg_penalty_strength = 0.85

Increase to 1.2  → harsher penalty
Decrease to 0.5  → softer penalty


--------------------------------------------------------------------
4️⃣ HOW STRICT THE FINAL RANKING IS
--------------------------------------------------------------------
Tier cutoffs:

    low_cut  = 0.35
    high_cut = 0.65

Meaning:
    score >= high_cut → High
    low_cut <= score < high_cut → Medium
    score < low_cut → Low

If you want fewer High results:
    increase high_cut to 0.75

If you want more High results:
    decrease high_cut to 0.55


--------------------------------------------------------------------
5️⃣ SCORING SHAPE (Advanced – usually do NOT change)
--------------------------------------------------------------------
logistic_k     → controls steepness of scoring curve
logistic_shift → controls midpoint bias

Only change if you understand logistic transforms.


====================================================================
GENERAL SCORING LOGIC
====================================================================

Final score =

    logistic( positive_score − penalty_strength × negative_score )

Score range: 0 to 1

Closer to 1 → closer to your target theme
Closer to 0 → mostly irrelevant


====================================================================
MOST COMMON EDITS YOU WILL DO
====================================================================

✔ Change input file
✔ Change description column
✔ Add/remove keywords in pos_high
✔ Increase/decrease weights
✔ Adjust high_cut threshold

That’s it.

====================================================================
"""


"""
General-purpose semantic-ish scoring for PitchBook-style company lists.

What it does
------------
- Reads an Excel file with at least a company name column and a description column.
- Scores each row against a *modifiable* "target criteria" (positive signals),
  while down-weighting rows that strongly match *modifiable* "low-relevance verticals" (negative signals).
- Writes a new Excel with:
    - Ranked_All (all rows)
    - High / Medium / Low tiers
  plus helpful explanation columns (signals & rationale).

Notes
-----
- This is NOT an embedding model; it’s a careful, transparent, rules+weights scorer.
- It works well when you have a "Description" text field and you want explainability + controllable exclusions.
- You can swap criteria quickly by editing the CONFIG section or providing a JSON config.

Requirements
------------
pip install pandas openpyxl
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from typing import Dict, List, Tuple, Optional

import numpy as np
import pandas as pd


# =========================
# CONFIG (edit me)
# =========================

@dataclass
class ScoringConfig:
    # Input/Output
    input_path: str = "Book2.xlsx"
    output_path: str = "robot_foundation_model_ranked.xlsx"

    # Column names (edit to match your file)
    company_col: str = "Companies"
    description_col: str = "Description"

    # Optional columns you want to keep (None = keep all)
    keep_columns: Optional[List[str]] = None

    # Positive signals: edit these for new search criteria
    # Tip: keep short phrases; longer phrases can be high weight.
    pos_high: Dict[str, float] = field(default_factory=lambda: {
        # General-purpose / foundation / embodied AI signals
        "foundation model": 3.5,
        "robot foundation": 3.2,
        "general-purpose": 3.0,
        "general purpose": 3.0,
        "generalist": 3.0,
        "embodied ai": 3.2,
        "embodied": 2.2,
        "vision-language-action": 3.4,
        "vla": 2.2,
        "world model": 2.4,
        "multimodal": 2.0,

        # Learning signals
        "robot learning": 3.0,
        "learning-based": 2.4,
        "policy": 2.2,
        "policies": 2.2,
        "imitation learning": 3.0,
        "reinforcement learning": 3.0,
        "rl": 1.2,  # special word-boundary handling
        "end-to-end": 2.6,
        "skills": 1.4,
        "skill": 1.1,
    })

    pos_manip: Dict[str, float] = field(default_factory=lambda: {
        # Manipulation / dexterity signals
        "manipulation": 3.0,
        "manipulate": 2.4,
        "dexterous": 2.8,
        "grasp": 2.2,
        "grasping": 2.6,
        "bimanual": 2.4,
        "mobile manipulation": 3.0,
        "pick-and-place": 1.8,
        "pick and place": 1.8,
        "tool use": 2.2,
        "tool-use": 2.2,
        "teleoperation": 1.8,
        "tactile": 1.6,
        "force sensing": 1.6,
        "contact-rich": 2.0,

        # Humanoid is often correlated with general-purpose + manipulation
        "humanoid": 2.6,
        "humanoids": 2.6,

        # Light signals (often appear in robotics, but not always enough alone)
        "hand": 1.4,
        "hands": 1.4,
        "arm": 1.2,
        "arms": 1.2,
    })

    pos_sim: Dict[str, float] = field(default_factory=lambda: {
        # Simulation / sim2real signals
        "simulation": 2.6,
        "simulator": 2.2,
        "sim2real": 2.6,
        "sim-to-real": 2.6,
        "digital twin": 2.0,
        "physics engine": 2.0,
        "synthetic data": 2.2,
        "dataset": 1.2,
        "data engine": 1.6,
        "robotics dataset": 2.0,
    })

    # Mild generic robotics terms to break ties
    pos_generic: Dict[str, float] = field(default_factory=lambda: {
        "robot": 0.4,
        "robots": 0.4,
        "robotics": 0.6,
        "autonomy": 0.6,
        "autonomous": 0.6,
        "control": 0.5,
        "perception": 0.5,
        "planning": 0.5,
        "navigation": 0.2,
    })

    # Negative signals / low relevance verticals:
    # Edit these to match what you want to de-prioritize.
    neg_vertical: Dict[str, float] = field(default_factory=lambda: {
        # healthcare / medical / senior care
        "healthcare": 3.0,
        "medical": 3.0,
        "surgical": 3.4,
        "hospital": 2.6,
        "patient": 2.2,
        "rehab": 2.4,
        "rehabilitation": 2.6,
        "therapy": 2.2,
        "therapeutic": 2.2,
        "wellness": 2.4,
        "senior": 2.8,
        "elder": 2.8,
        "elderly": 2.8,
        "caregiver": 2.0,

        # agriculture / farm
        "agriculture": 3.2,
        "agtech": 3.0,
        "farm": 3.0,
        "farming": 3.0,
        "crop": 2.4,
        "weeding": 2.6,
        "harvest": 2.6,
        "orchard": 2.2,
        "livestock": 2.2,

        # construction
        "construction": 3.0,
        "jobsite": 2.2,
        "concrete": 2.4,
        "brick": 2.0,

        # food / kitchen
        "food": 2.6,
        "kitchen": 2.8,
        "restaurant": 2.8,
        "cooking": 2.6,
        "chef": 2.4,

        # water / ocean / environment
        "water": 2.4,
        "ocean": 3.0,
        "marine": 2.8,
        "aquaculture": 3.0,
        "underwater": 2.8,
        "environment": 2.6,
        "climate": 2.4,
        "recycling": 2.6,
        "waste": 2.4,

        # space / aerospace / evtol / flying cars / drones
        "space": 3.2,
        "satellite": 3.2,
        "aerospace": 3.0,
        "aviation": 2.8,
        "evtol": 3.2,
        "flying car": 3.2,
        "drone": 2.6,
        "drones": 2.6,
        "uav": 2.6,

        # defense / military
        "defense": 3.4,
        "military": 3.4,
        "weapon": 3.4,
        "warfare": 3.4,

        # AMR/AGV/logistics/delivery
        "agv": 3.0,
        "amr": 3.0,
        "warehouse": 2.6,
        "fulfillment": 2.4,
        "logistics": 2.6,
        "last mile": 2.4,
        "delivery": 2.2,
        "parcel": 2.0,

        # biotech
        "biotech": 3.0,
        "biotechnology": 3.0,
    })

    # Scoring controls
    repeat_cap: int = 3               # cap repeats per term so one word doesn't dominate
    neg_penalty_strength: float = 0.85  # how strongly negatives reduce relevance
    logistic_k: float = 0.45          # logistic steepness
    logistic_shift: float = 1.0       # shift so weak positives stay low

    # Tier thresholds (edit)
    low_cut: float = 0.35
    high_cut: float = 0.65

    # Output columns to add
    score_col: str = "Relevance Score (0-1)"
    tier_col: str = "Tier"
    pos_sig_col: str = "Positive signals"
    neg_sig_col: str = "Low-relevance vertical signals"
    rationale_col: str = "Scoring rationale"
    pos_raw_col: str = "Pos_raw"
    neg_raw_col: str = "Neg_raw"


# =========================
# TEXT NORMALIZATION
# =========================

def normalize_text(text: object) -> str:
    """Lowercase + normalize punctuation for robust substring matching."""
    if pd.isna(text):
        return ""
    t = str(text).lower()
    # Normalize common punctuation variants
    t = t.replace("’", "'").replace("–", "-").replace("—", "-")
    return t


# =========================
# TERM MATCHING
# =========================

_WORD_BOUNDARY_TERMS = {"rl", "agv", "amr", "uav", "evtol", "vla"}

def count_hits(text: str, term: str) -> int:
    """
    Count occurrences of `term` in text.
    - For special short acronyms (rl/amr/agv/uav/evtol/vla), use word-boundary regex.
    - For other terms, use substring count.
    """
    if term in _WORD_BOUNDARY_TERMS:
        return len(re.findall(rf"\b{re.escape(term)}\b", text))
    return text.count(term)


def top_terms(terms: List[Tuple[str, int, float]], n: int) -> List[Tuple[str, int, float]]:
    """Return the top-n terms by contribution (count * weight)."""
    return sorted(terms, key=lambda x: x[1] * x[2], reverse=True)[:n]


# =========================
# SCORING
# =========================

def score_description(desc: object, cfg: ScoringConfig) -> Tuple[float, float, float, str, str, str]:
    """
    Score one description.

    Returns
    -------
    score_0_1: float
    pos_raw: float
    neg_raw: float
    pos_signals: str  (top positive terms)
    neg_signals: str  (top negative terms)
    rationale: str    (+[pos terms] -[neg terms])
    """
    t = normalize_text(desc)

    pos_raw = 0.0
    neg_raw = 0.0

    pos_hits: List[Tuple[str, int, float]] = []
    neg_hits: List[Tuple[str, int, float]] = []

    # Positive signals
    for dct in (cfg.pos_high, cfg.pos_manip, cfg.pos_sim, cfg.pos_generic):
        for term, w in dct.items():
            c = count_hits(t, term)
            if c:
                c_cap = min(c, cfg.repeat_cap)
                pos_raw += w * c_cap
                pos_hits.append((term, c_cap, w))

    # Negative signals
    for term, w in cfg.neg_vertical.items():
        c = count_hits(t, term)
        if c:
            c_cap = min(c, cfg.repeat_cap)
            neg_raw += w * c_cap
            neg_hits.append((term, c_cap, w))

    # Co-occurrence boosts (captures "foundation + robot" and "learning + manipulation" patterns)
    has_learning = any(k in t for k in ["robot learning", "imitation learning", "reinforcement learning"]) or bool(re.search(r"\brl\b", t))
    has_manip = any(k in t for k in ["manipulation", "grasp", "grasping", "dexterous", "mobile manipulation"])
    has_foundation = any(k in t for k in ["foundation model", "generalist", "general purpose", "general-purpose", "embodied ai", "vision-language-action"])
    has_robot = any(k in t for k in ["robot", "robots", "robotics"])

    if has_learning and has_manip:
        pos_raw += 2.0
        pos_hits.append(("learning+manipulation (boost)", 1, 2.0))

    if has_foundation and has_robot:
        pos_raw += 1.8
        pos_hits.append(("foundation+robotics (boost)", 1, 1.8))

    if ("simulation" in t or "simulator" in t) and has_robot:
        pos_raw += 1.2
        pos_hits.append(("simulation+robotics (boost)", 1, 1.2))

    # Combine: penalize but don't overkill (cfg.neg_penalty_strength controls how harsh)
    x = pos_raw - cfg.neg_penalty_strength * neg_raw

    # Logistic transform to map to [0, 1]
    # Larger k => steeper; shift moves the midpoint.
    score_0_1 = 1.0 / (1.0 + math.exp(-cfg.logistic_k * (x - cfg.logistic_shift)))

    # Build explanation strings
    pos_top = top_terms(pos_hits, 4)
    neg_top = top_terms(neg_hits, 3)

    pos_signals = ", ".join([p[0] for p in pos_top]) if pos_top else ""
    neg_signals = ", ".join([n[0] for n in neg_top]) if neg_top else ""
    rationale = f"+[{pos_signals}] -[{neg_signals}]".strip()

    return score_0_1, pos_raw, neg_raw, pos_signals, neg_signals, rationale


# =========================
# PIPELINE
# =========================

def score_dataframe(df: pd.DataFrame, cfg: ScoringConfig) -> pd.DataFrame:
    """Compute scores + tiers and return an enriched DataFrame."""
    if cfg.description_col not in df.columns:
        raise ValueError(f"Description column '{cfg.description_col}' not found in file. "
                         f"Available columns: {list(df.columns)}")

    # Optionally keep only selected columns
    if cfg.keep_columns is not None:
        missing = [c for c in cfg.keep_columns if c not in df.columns]
        if missing:
            raise ValueError(f"keep_columns contains missing columns: {missing}")
        df = df[cfg.keep_columns].copy()
    else:
        df = df.copy()

    # Score rows
    results = df[cfg.description_col].apply(lambda d: score_description(d, cfg))
    df[cfg.score_col] = results.apply(lambda x: round(x[0], 3))
    df[cfg.pos_raw_col] = results.apply(lambda x: round(x[1], 2))
    df[cfg.neg_raw_col] = results.apply(lambda x: round(x[2], 2))
    df[cfg.pos_sig_col] = results.apply(lambda x: x[3])
    df[cfg.neg_sig_col] = results.apply(lambda x: x[4])
    df[cfg.rationale_col] = results.apply(lambda x: x[5])

    # Tiering
    def tier(s: float) -> str:
        if s >= cfg.high_cut:
            return "High"
        if s >= cfg.low_cut:
            return "Medium"
        return "Low"

    df[cfg.tier_col] = df[cfg.score_col].apply(tier)

    # Rank high to low
    df = df.sort_values(cfg.score_col, ascending=False).reset_index(drop=True)
    return df


def write_outputs(scored: pd.DataFrame, cfg: ScoringConfig) -> None:
    """Write the ranked table and tier slices to an Excel file."""
    high = scored[scored[cfg.tier_col] == "High"]
    med = scored[scored[cfg.tier_col] == "Medium"]
    low = scored[scored[cfg.tier_col] == "Low"]

    with pd.ExcelWriter(cfg.output_path, engine="openpyxl") as writer:
        scored.to_excel(writer, index=False, sheet_name="Ranked_All")
        high.to_excel(writer, index=False, sheet_name="High")
        med.to_excel(writer, index=False, sheet_name="Medium")
        low.to_excel(writer, index=False, sheet_name="Low")


def run(cfg: ScoringConfig) -> None:
    """Main entry point."""
    df = pd.read_excel(cfg.input_path)
    scored = score_dataframe(df, cfg)
    write_outputs(scored, cfg)


# =========================
# EXAMPLES: HOW TO CUSTOMIZE
# =========================

if __name__ == "__main__":
    # Example 1: run with default config
    cfg = ScoringConfig(
        input_path="Book2.xlsx",
        output_path="robot_foundation_model_ranked.xlsx",
        company_col="Companies",
        description_col="Description",
    )
    run(cfg)

    # Example 2: change criteria quickly (e.g., search for "humanoid manipulation foundation")
    # cfg2 = ScoringConfig(
    #     input_path="MyOtherFile.xlsx",
    #     output_path="my_search_output.xlsx",
    # )
    # cfg2.pos_high.update({
    #     "humanoid": 3.5,
    #     "dexterous": 3.5,
    #     "foundation model": 4.0,
    # })
    # # If you want to penalize drones even more:
    # cfg2.neg_vertical["drone"] = 4.0
    # run(cfg2)

    # Example 3: adjust tier thresholds (more strict)
    # cfg3 = ScoringConfig(
    #     input_path="Book2.xlsx",
    #     output_path="strict_output.xlsx",
    #     low_cut=0.45,
    #     high_cut=0.75
    # )
    # run(cfg3)

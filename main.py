"""
================================================================================
CIRCOS PIPELINE ORCHESTRATOR
================================================================================

Description:
This script acts as the main orchestrator for generating Circos visualization
files from an Excel dataset. It maps clinical/experimental characteristics to
specific research articles and creates a circular dependency graph.

Key Steps Performed:
1. Configuration Setup: Defines how Excel columns map to specific Circos tracks
   (e.g., GMFCS level, CP Type, Topography) and assigns specific RGB colors.
2. Article Karyotype Generation (Phase 0): Calls an external script to define
   the base "chromosomes" (the articles) of the Circos plot.
3. Global Analysis (Phase 1): Scans the entire Excel dataset to find the global
   minimum and maximum number of articles across all categories. This ensures
   accurate relative scaling.
4. Track Generation & Scaling (Phase 2):
   - Reads the data for each configured track.
   - Mathematically rescales the visual block sizes between a defined min/max
     visual size (`VISUAL_MIN_SIZE`, `VISUAL_MAX_SIZE`). This prevents categories
     with huge article counts from taking over the entire graph, while keeping
     categories with few articles visible.
   - Generates the `.data.txt`, `.links.txt`, and `.numbers.txt` files for each track.
   - Records the start and end boundary labels for spacing purposes.
5. Circos Configuration Generation (Phase 3): Passes the recorded boundaries
   to an external script to dynamically generate the `circos.conf` file with
   correct automated spacing.

Outputs:
- A set of directories corresponding to each track, containing formatted text
  files ready to be parsed by the Circos Perl engine.
- A final `circos.conf` file at the root of the output directory.
================================================================================
"""

from dataclasses import dataclass
from typing import List, Dict, Tuple
from pathlib import Path
import pandas as pd
import re
from circos_make_articles_data import generate_articles_karyotype
from circos_conf_builder import generate_circos_conf

# ==========================================
#              USER CONFIGURATION
# ==========================================

# 1. EXCEL FILE PARAMETERS
EXCEL_PATH = r"C:\Users\bourgema\OneDrive - Université de Genève\Documents\ENABLE\Review\Full_text_inclusion_v2.xlsx"
SHEET_IDX = 0  # Sheet index
COL_ART = "ArtNb"  # Article ID column name
COL_REF = "ref"  # Reference column name

# 2. OUTPUT PARAMETERS
OUTPUT_DIR = r"C:\Circos_project\Circos_review_final_v12"

# 3. SCALING PARAMETERS (VISUALIZATION)
# Min/max visual size of sections (independent of the actual number of articles)
VISUAL_MIN_SIZE = 70
VISUAL_MAX_SIZE = 400


# ==========================================
#           CLASSES & UTILITIES
# ==========================================


def as_art_label(raw) -> str:
    """Normalizes the article ID -> 'artNN'."""
    s = "" if raw is None else str(raw).strip()
    if s == "":
        return ""
    m = re.match(r"^[Aa]rt\s*([0-9]+)$", s) or re.match(r"^([0-9]+)$", s)
    if m:
        return f"art{m.group(1)}"
    return s if s.lower().startswith("art") else f"art{s}"


def is_zero_like(val) -> bool:
    """Returns True if the value is 0 or empty."""
    if val is None:
        return False
    try:
        return float(str(val).strip().replace(",", ".")) == 0.0
    except:
        return False


NA_TOKENS = {"", "na", "n/a", "nan", "-", "--", "?", "??"}


@dataclass
class Section:
    excel_col: str  # Excel column name
    tlabel: str  # Circos identifier
    color: str  # RGB Color


@dataclass
class TrackConfig:
    name: str  # Display name
    sections: List[Section]
    subdir: str  # Output subfolder

    treat_empty_as_error: bool = True
    dedup: bool = True
    sort_in_section: bool = True
    special_na: Tuple[str, str] | None = None  # ("label_na", "color_na")
    # Dedicated Excel column flagging "present but unspecified" articles.
    # When set, the "unspecified" bucket is filled from this column (any value
    # that is not 0/empty, including "X"), instead of looking for "???" tokens
    # inside the section columns.
    na_column: str | None = None

    @property
    def out_prefix(self):
        return str(Path(OUTPUT_DIR) / self.subdir)


# ==========================================
#           GENERATION ENGINE
# ==========================================


def get_article_boundaries():
    """Finds the first and last article (e.g., art1, art53)."""
    try:
        df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_IDX, engine="openpyxl")
        valid_arts = []
        for val in df[COL_ART]:
            label = as_art_label(val)
            if label:
                valid_arts.append(label)

        def sort_key(x):
            m = re.match(r"^art(\d+)", x)
            return int(m.group(1)) if m else 0

        valid_arts.sort(key=sort_key)

        if valid_arts:
            return valid_arts[0], valid_arts[-1]
        return None, None
    except Exception as e:
        print(f"[ERROR] Cannot read articles: {e}")
        return None, None


def get_counts_for_config(cfg: TrackConfig) -> Dict[str, int]:
    """Counts the number of articles per section to calculate the global min/max."""
    section_map = {s.excel_col: s.tlabel for s in cfg.sections}
    sections_order = [s.tlabel for s in cfg.sections]

    tlabel_na = None
    if cfg.special_na:
        tlabel_na = cfg.special_na[0]
        if tlabel_na not in sections_order:
            sections_order.append(tlabel_na)

    try:
        df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_IDX, engine="openpyxl")
    except Exception as e:
        print(f"[ERROR] Excel reading ({cfg.name}): {e}")
        return {}

    cols_to_check = [s.excel_col for s in cfg.sections]
    bucket = {t: [] for t in sections_order}

    for _, row in df.iterrows():
        art = as_art_label(row.get(COL_ART))
        if not art:
            continue

        for col in cols_to_check:
            val = row.get(col)
            if val is None or (isinstance(val, float) and pd.isna(val)):
                continue
            sval = str(val).strip()
            low = sval.lower()

            # Legacy "???" -> unspecified, disabled when a dedicated na_column is used.
            if low == "???" and cfg.na_column is None:
                if cfg.special_na:
                    bucket[tlabel_na].append(art)
                continue

            if isinstance(val, str) and low in NA_TOKENS:
                continue
            if is_zero_like(sval):
                continue

            tlabel = section_map[col]
            bucket[tlabel].append(art)

        # Dedicated "unspecified" column (e.g. GMFCS-Unspecified / unknown_subtype).
        if cfg.na_column and tlabel_na:
            naval = row.get(cfg.na_column)
            if naval is not None and not (
                isinstance(naval, float) and pd.isna(naval)
            ):
                nas = str(naval).strip()
                if nas.lower() not in NA_TOKENS and not is_zero_like(nas):
                    bucket[tlabel_na].append(art)

    counts = {}
    for t in sections_order:
        if cfg.dedup:
            bucket[t] = list(dict.fromkeys(bucket[t]))
        counts[t] = len(bucket[t])

    return counts


def build_track(cfg: TrackConfig, start_line, end_line, global_min, global_max):
    """Generates Circos files and returns boundaries (first, last label)."""

    section_map = {s.excel_col: (s.tlabel, s.color) for s in cfg.sections}
    sections_order = [s.tlabel for s in cfg.sections]

    tlabel_na, color_na = (None, None)
    if cfg.special_na:
        tlabel_na, color_na = cfg.special_na
        if tlabel_na not in sections_order:
            sections_order.append(tlabel_na)

    df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_IDX, engine="openpyxl")
    cols_to_check = [s.excel_col for s in cfg.sections]

    bucket = {t: [] for t in sections_order}
    errors = []

    # 1. Data population
    for _, row in df.iterrows():
        art = as_art_label(row.get(COL_ART))
        if not art:
            if cfg.treat_empty_as_error:
                errors.append(("(empty art)", COL_ART))
            continue

        for col in cols_to_check:
            val = row.get(col)
            if val is None or (isinstance(val, float) and pd.isna(val)):
                if cfg.treat_empty_as_error:
                    errors.append((art, col))
                continue

            sval = str(val).strip()
            low = sval.lower()

            # "???" = present but unspecified for this group -> never counted as a
            # specific section; routed to the unspecified bucket when one exists.
            if low == "???":
                if cfg.special_na:
                    bucket[tlabel_na].append(
                        f"{art}\t{start_line}\t{end_line}\t{tlabel_na}\t0\tSIZE_PLACEHOLDER\tcolor={color_na}"
                    )
                elif cfg.treat_empty_as_error:
                    errors.append((art, col))
                continue

            if isinstance(val, str) and low in NA_TOKENS:
                if cfg.treat_empty_as_error:
                    errors.append((art, col))
                continue
            if is_zero_like(sval):
                continue

            tlabel, color = section_map[col]
            bucket[tlabel].append(
                f"{art}\t{start_line}\t{end_line}\t{tlabel}\t0\tSIZE_PLACEHOLDER\tcolor={color}"
            )

        # Dedicated "unspecified" column (e.g. GMFCS-Unspecified / unknown_subtype).
        # Any non-zero / non-empty value counts, including "X" (present but the
        # exact number of participants is unknown).
        if cfg.na_column and tlabel_na:
            naval = row.get(cfg.na_column)
            if naval is not None and not (
                isinstance(naval, float) and pd.isna(naval)
            ):
                nas = str(naval).strip()
                if nas.lower() not in NA_TOKENS and not is_zero_like(nas):
                    bucket[tlabel_na].append(
                        f"{art}\t{start_line}\t{end_line}\t{tlabel_na}\t0\tSIZE_PLACEHOLDER\tcolor={color_na}"
                    )

    # 2. Calculations & Sorting
    real_counts = {}
    for t in sections_order:
        if cfg.dedup:
            bucket[t] = list(dict.fromkeys(bucket[t]))
        if cfg.sort_in_section:

            def art_key(line: str):
                parts = line.split("\t")
                a = parts[0]
                m = re.match(r"^art(\d+)", a)
                return (0, int(m.group(1))) if m else (1, a.lower())

            bucket[t] = sorted(bucket[t], key=art_key)
        real_counts[t] = len(bucket[t])

    # 3. Scaling & Boundaries
    scaled_sizes = {}
    active_labels = []

    for t in sections_order:
        count = real_counts[t]
        if count == 0:
            scaled_sizes[t] = 0
            continue

        active_labels.append(t)

        if global_max == global_min:
            scaled_size = VISUAL_MAX_SIZE
        else:
            scaled_size = int(
                VISUAL_MIN_SIZE
                + (count - global_min)
                * (VISUAL_MAX_SIZE - VISUAL_MIN_SIZE)
                / (global_max - global_min)
            )

        scaled_sizes[t] = scaled_size

        new_lines = []
        for line in bucket[t]:
            new_lines.append(line.replace("SIZE_PLACEHOLDER", str(scaled_size)))
        bucket[t] = new_lines

    # 4. Writing files
    base_path = Path(OUTPUT_DIR) / cfg.subdir
    base_path.parent.mkdir(parents=True, exist_ok=True)

    f_links = base_path.with_name(f"{cfg.subdir}.links.txt")
    f_nums = base_path.with_name(f"{cfg.subdir}.numbers.txt")
    f_data = base_path.with_name(f"{cfg.subdir}.data.txt")

    with f_links.open("w", encoding="utf-8", newline="") as fw:
        for t in sections_order:
            if not bucket[t]:
                continue
            fw.write(f"# {t} (Real: {real_counts[t]}, Scaled: {scaled_sizes[t]})\n")
            fw.writelines(line + "\n" for line in bucket[t])
        if errors:
            fw.write("\n# ERRORS\n")
            for art, col in errors:
                fw.write(f"{art}\t{col}\t<empty>\n")

    with f_nums.open("w", encoding="utf-8", newline="") as fw:
        for t in sections_order:
            if scaled_sizes[t] > 0:
                fw.write(f"{t}\t0\t{scaled_sizes[t]}\t{real_counts[t]} color=black\n")

    with f_data.open("w", encoding="utf-8", newline="") as fw:
        fw.write("# chr - CHRNAME CHRLABEL START END COLOR\n")
        meta_info = {
            s.tlabel: (s.tlabel.replace("type", ""), s.color) for s in cfg.sections
        }
        if cfg.special_na:
            meta_info[tlabel_na] = (tlabel_na.replace("type", ""), color_na)

        for t in sections_order:
            if t not in meta_info or scaled_sizes[t] == 0:
                continue
            pretty, color = meta_info[t]
            fw.write(f"chr -\t{t}\t{pretty}\t0\t{scaled_sizes[t]}\t{color}\n")

    # Returns the boundaries for the config file
    if active_labels:
        return active_labels[0], active_labels[-1]
    return None, None


# ==========================================
#           TRACK CONFIGURATIONS
# ==========================================

gmfcs_config = TrackConfig(
    name="GMFCS Level",
    subdir="gmfcs_level",
    special_na=("typeGMFCS-Unspecified", "255,150,150"),
    na_column="GMFCS-Unspecified",
    sections=[
        Section("GMFCS-I", "typeGMFCS-I", "120,0,0"),
        Section("GMFCS-II", "typeGMFCS-II", "160,20,20"),
        Section("GMFCS-III", "typeGMFCS-III", "200,40,40"),
        Section("GMFCS-IV", "typeGMFCS-IV", "230,80,80"),
    ],
)

cp_type_config = TrackConfig(
    name="CP Type",
    subdir="cp_type",
    special_na=("typeType-Unspecified", "255,160,80"),
    na_column="unknown_subtype",
    sections=[
        Section("Spastic", "typeSpastic", "120,45,0"),
        Section("Dyskinetic", "typeDyskinetic", "165,60,0"),
        Section("Ataxic", "typeAtaxic", "210,85,0"),
        Section("Mixed", "typeMixed", "240,120,30"),
    ],
)

# laterality_config = TrackConfig(
#     name="Topography",
#     subdir="cp_topography",
#     special_na=("typeUnspecified-Topography", "255,230,80"),
#     sections=[
#         Section("Hemiplegic", "typeHemiplegic", "150,120,0"),
#         Section("Diplegic", "typeDiplegic", "200,160,0"),
#         Section("Quadriplegic", "typeQuadriplegic", "240,200,20"),
#     ],
# )

laterality_config = TrackConfig(
    name="Topography",
    subdir="cp_topography",
    special_na=("typeUnspecified-Topography", "255,230,80"),
    sections=[
        Section("Unilateral", "typeUnilateral", "150,120,0"),
        Section("Bilateral", "typeBilateral", "200,160,0"),
    ],
)

tools_config = TrackConfig(
    name="Assessment Tools",
    subdir="assessment_tools",
    sections=[
        Section("Force-plate", "typeForce-plate", "40,90,40"),
        Section("Optoelectronic", "typeOptoelectronic", "58,120,58"),
        Section("EMG", "typeEMG", "78,150,78"),
        Section("Metabolic-cart", "typeMetabolic-cart", "98,176,98"),
        Section("Heart-rate-monitor", "typeHeart-rate-monitor", "120,198,120"),
        Section("IMU", "typeIMU", "142,214,142"),
        Section("Video-camera", "typeVideo-camera", "165,227,165"),
        Section("Wii-fit", "typeWii-Fit", "188,240,188"),  # label "Wii Fit", as in the manuscript
        Section("Other-tools", "typeOther-tools", "210,255,210"),
    ],
)

assessment_type_config = TrackConfig(
    name="Assessment Type",
    subdir="assessment_type",
    sections=[
        Section("Spatiotemporal", "typeSpatiotemporal", "40,90,190"),
        Section("Kinetics", "typeKinetics", "74,119,203"),
        Section("Kinematics", "typeKinematics", "108,148,216"),
        Section("Electromyographic", "typeElectromyographic", "142,177,229"),
        Section("Metabolic", "typeMetabolic", "176,206,242"),
        Section("Score", "typeScore", "210,235,255")
        # Section("Stability", "typeStability", "90,170,240"),
    ],
)

# tasks_config = TrackConfig(
#     name="Task Type",
#     subdir="tasks_type",
#     sections=[
#         Section("Sit-to-stand", "typeSit-to-stand", "90,0,140"),
#         Section("Running", "typeRunning", "110,20,160"),
#         Section("Cycling", "typeCycling", "130,40,180"),
#         Section("Stair-negotiation", "typeStair-negotiation", "150,60,200"),
#         Section("Obstacle-clearance", "typeObstacle-clearance", "170,90,215"),
#         Section("Time-Up-and-Go", "typeTime-Up-and-Go", "190,120,225"),
#         Section("Game", "typeGame", "205,145,235"),
#         Section("One-leg-standing", "typeOne-leg-standing", "220,170,245"),
#         Section("Jumping", "typeJumping", "230,190,250"),
#         Section("Stepping-target", "typeStepping-target", "240,210,255"),
#         Section("Other-tasks", "typeOther-tasks", "250,230,255"),
#     ]
# )

# tasks_config = TrackConfig(
#     name="Task Type",
#     subdir="tasks_type",
#     sections=[
#         Section("Sit-to-stand", "typeSit-to-stand", "50,0,80"),
#         Section("Running", "typeRunning", "65,10,95"),
#         Section("Cycling", "typeCycling", "80,20,110"),
#         Section("Stair-negotiation", "typeStair-negotiation", "95,30,125"),
#         Section("Game", "typeGame", "110,40,140"),
#         Section("Obstacle-clearance", "typeObstacle-clearance", "125,55,155"),
#         Section("Stepping-target", "typeStepping-target", "140,70,170"),
#         Section("Jumping", "typeJumping", "160,90,185"),
#         Section("Timed-Up-and-Go", "typeTime-Up-and-Go", "180,110,200"),
#         Section("One-leg-standing", "typeOne-leg-standing", "200,135,210"),
#         Section("Squat", "typeSquat", "220,160,220"),
#         Section("Hopping", "typeHopping", "240,190,230"),
#         Section("Climbing", "typeClimbing", "255,220,240"),
#     ],
# )

tasks_config = TrackConfig(
    name="Task Type",
    subdir="tasks_type",
    sections=[
        Section("Sit-to-stand", "typeSit-to-stand", "50,0,80"),
        Section("Running", "typeRunning", "65,10,95"),
        Section("Cycling", "typeCycling", "80,20,110"),
        Section("Stair-negotiation", "typeStair-negotiation", "95,30,125"),
        Section("Weight-shifting", "typeWeight-shifting", "110,40,140"),
        Section("Obstacle-clearance", "typeObstacle-clearance", "125,55,155"),
        Section("Stepping-target", "typeStepping-target", "140,70,170"),
        Section("Jumping", "typeJumping", "160,90,185"),
        Section("Timed-Up-and-Go", "typeTimed-Up-and-Go", "180,110,200"),
        Section("One-leg-standing", "typeOne-leg-standing", "200,135,210"),
        Section("Squat", "typeSquat", "220,160,220"),
        Section("Hopping", "typeHopping", "240,190,230"),
        Section("Climbing", "typeClimbing", "255,220,240"),
    ],
)

# ==========================================
#           MAIN EXECUTION
# ==========================================

if __name__ == "__main__":

    # 4. EXECUTION ORDER CHOICE (MODIFY ORDER HERE)
    ACTIVE_TRACKS = [
        gmfcs_config,
        cp_type_config,
        laterality_config,
        tools_config,
        assessment_type_config,
        tasks_config,
    ]

    print("\n=== PHASE 0: Generating Articles Karyotype ===")
    generate_articles_karyotype(
        excel_path=EXCEL_PATH,
        sheet_idx=SHEET_IDX,
        output_dir=OUTPUT_DIR,
        col_art=COL_ART,
        col_ref=COL_REF,
        end_value=60,  # You can adjust default article size here
    )

    print("\n=== PHASE 1: Global Analysis (Min/Max Calculation) ===")
    all_counts = []

    for cfg in ACTIVE_TRACKS:
        print(f"Scanning: {cfg.name}...")
        counts_dict = get_counts_for_config(cfg)
        valid_vals = [v for v in counts_dict.values() if v > 0]
        all_counts.extend(valid_vals)

    if not all_counts:
        GLOBAL_MIN, GLOBAL_MAX = 0, 1
        print("[INFO] No data found.")
    else:
        GLOBAL_MIN = min(all_counts)
        GLOBAL_MAX = max(all_counts)

    print(f"\n>>> GLOBAL BOUNDARIES: Min={GLOBAL_MIN}, Max={GLOBAL_MAX}")
    print(f">>> VISUAL TARGET: [{VISUAL_MIN_SIZE} - {VISUAL_MAX_SIZE}]\n")

    print("=== PHASE 2: Generation & Boundary Extraction ===")
    boundary_map = {}

    # Article Boundaries
    first_art, last_art = get_article_boundaries()
    if first_art:
        print(f"Articles: {first_art} -> {last_art}")
        boundary_map["articles"] = (first_art, last_art)

    # Track Boundaries
    start_art_line = 0
    end_art_line = 9

    for cfg in ACTIVE_TRACKS:
        print(f"Processing: {cfg.name}")
        first_lbl, last_lbl = build_track(
            cfg, start_art_line, end_art_line, GLOBAL_MIN, GLOBAL_MAX
        )

        if first_lbl and last_lbl:
            boundary_map[cfg.subdir] = (first_lbl, last_lbl)

        start_art_line = end_art_line + 1
        end_art_line = start_art_line + 9

    print("\n=== PHASE 3: Automatic creation of circos.conf ===")
    generate_circos_conf(
        output_dir=OUTPUT_DIR, active_tracks=ACTIVE_TRACKS, boundary_map=boundary_map
    )

    print("\n✅ Completed successfully.")

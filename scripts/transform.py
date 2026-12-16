import csv
import re
from datetime import datetime
from decimal import Decimal
from io import BytesIO
from config.mapping import *

try:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

# ============================================================================
# DATE PARSING
# ============================================================================
def parse_date(value):
    """Parse date in multiple formats. Returns (day, month_number, year) or (None, None, None)."""
    if not value or str(value).strip() == "":
        return None, None, None
    
    value = str(value).strip()
    
    for fmt in ["%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"]:
        try:
            dt = datetime.strptime(value, fmt)
            return dt.day, dt.month, dt.year
        except ValueError:
            continue
    
    return None, None, None

# ============================================================================
# CURRENCY CLEANING
# ============================================================================
def clean_currency(value):
    """Clean currency values. Handles both European (1.234,56) and American (1,234.56) formats."""
    if not value or str(value).strip() == "":
        return None
    
    value = str(value).strip().replace("$", "").strip()
    
    # Detect format by checking which separator appears last
    dot_index = value.rfind(".")
    comma_index = value.rfind(",")
    
    if dot_index > comma_index:
        # American format: 1,234.56
        value = value.replace(",", "")
    elif comma_index > dot_index:
        # European format: 1.234,56
        value = value.replace(".", "").replace(",", ".")
    
    try:
        return float(value)
    except ValueError:
        return None

# ============================================================================
# COUNTRY EXTRACTION
# ============================================================================
def extract_country_from_filename(filename):
    """Return the single distinct country token, or blank if missing/ambiguous."""
    basename = re.split(r"[/\\]", filename)[-1]
    stem = basename.rsplit(".", 1)[0] if "." in basename else basename
    tokens = set(re.split(r"[\W_]+", stem.upper()))
    countries = tokens.intersection(COUNTRY_CODES)
    return countries.pop() if len(countries) == 1 else ""

# ============================================================================
# GENDER & AGE EXTRACTION
# ============================================================================
def _split_target_audience(target_audience):
    return re.split(r"[_\s]+", str(target_audience or "").strip())


def extract_gender(target_audience):
    """Extract a gender code or label separated by underscores or whitespace."""
    parts = _split_target_audience(target_audience)
    return GENDER_MAP.get(parts[0].upper(), "")

def extract_age_range(target_audience):
    """Extract age range from Target Audience suffix."""
    if not target_audience or str(target_audience).strip() == "":
        return ""
    
    parts = _split_target_audience(target_audience)
    if len(parts) > 1:
        return parts[1]
    
    return ""

# ============================================================================
# SUB SECTOR EXTRACTION
# ============================================================================
def extract_sub_sector(line_item):
    """Extract sub-sector from Line Item (text ending in 'Care')."""
    if not line_item or str(line_item).strip() == "":
        return ""
    
    match = re.search(r"(\w+\s+Care)", str(line_item))
    if match:
        return match.group(1)
    
    return ""

# ============================================================================
# STAGE NORMALIZATION
# ============================================================================
def normalize_stage(value):
    """Normalize stage from Media Objective."""
    if not value or str(value).strip() == "":
        return ""
    
    value_lower = str(value).lower().strip()
    return STAGE_MAPPING.get(value_lower, "")


def taxonomy_stage_goals(taxonomy):
    """Return distinct stage/goal pairs matched as complete taxonomy tokens."""
    matches = set()
    for pattern, stage, goal in TAXONOMY_STAGE_GOAL_SIGNALS:
        if re.search(rf"(?<![a-z0-9])(?:{pattern})(?![a-z0-9])", str(taxonomy or ""), re.IGNORECASE):
            matches.add((stage, goal))
    return matches


def resolve_taxonomy_fields_upwards(output_rows):
    """Fill parent STAGE and CAMPAIGN_GOAL only when descendants unanimously agree."""
    for row in sorted(output_rows, key=lambda item: len(item.get("__CODE_PARTS", ())), reverse=True):
        if row.get("STAGE") or row.get("CAMPAIGN_GOAL") or row.get("__TAXONOMY_CONFLICT"):
            continue
        path = tuple(row.get("__CODE_PARTS", ()))
        if not path:
            continue

        descendant_goals = {
            (descendant["STAGE"], descendant["CAMPAIGN_GOAL"])
            for descendant in output_rows
            if descendant.get("PLATFORM") == row.get("PLATFORM")
            and len(descendant.get("__CODE_PARTS", ())) > len(path)
            and tuple(descendant.get("__CODE_PARTS", ()))[:len(path)] == path
            and descendant.get("STAGE")
            and descendant.get("CAMPAIGN_GOAL")
        }
        if len(descendant_goals) == 1:
            row["STAGE"], row["CAMPAIGN_GOAL"] = next(iter(descendant_goals))


# ============================================================================
# LINE ITEM PARSING
# ============================================================================
def _is_code_segment(segment):
    """Detect if segment is a code (taxonomy) vs. initiative text."""
    segment = segment.strip()
    
    # Check for code patterns: IO/LI/ADG + digits, or 3+ alphanum + "_"
    if re.match(r"^(IO|LI|ADG)\d+", segment):
        return True
    if re.match(r"^[A-Z0-9]{3,}_.+", segment):
        return True
    
    return False

def _split_line_item(line_item):
    """Split Line Item into initiative parts and code parts."""
    if not line_item or str(line_item).strip() == "":
        return [], []
    
    parts = [p.strip() for p in str(line_item).split("->")]
    initiative_parts = []
    code_parts = []
    found_code = False
    
    for part in parts:
        if not found_code and not _is_code_segment(part):
            initiative_parts.append(part)
        else:
            found_code = True
            code_parts.append(part)
    
    return initiative_parts, code_parts

def determine_level_dv360(line_item):
    """Determine LEVEL for DV360 from Line Item hierarchy."""
    initiative_parts, code_parts = _split_line_item(line_item)
    
    if not code_parts:
        return None, None
    
    last_code = code_parts[-1]
    
    if last_code.startswith("ADG"):
        return "Ad Group", last_code
    elif last_code.startswith("LI"):
        return "Line Item", last_code
    elif last_code.startswith("IO"):
        return "Insertion Order", last_code
    else:
        return "Campaign", last_code

def determine_level_plan_level(plan_level_value):
    """Determine LEVEL for plan-based platforms from Plan Level column."""
    if not plan_level_value or str(plan_level_value).strip() == "":
        return None
    
    value_str = str(plan_level_value).lower().strip()
    # Per CM export behavior agreed with stakeholders:
    # false -> Campaign, true -> Ad Group
    if value_str == "false":
        return "Campaign"
    elif value_str == "true":
        return "Ad Group"
    elif value_str == "campaign":
        return "Campaign"
    elif value_str in ["ad group", "adgroup"]:
        return "Ad Group"
    
    return None

def determine_level_two_tier(line_item):
    """Determine level for non-DV360 platforms using parent-child hierarchy only.

    These platforms are modeled with two levels:
    - Campaign
    - Ad Group
    """
    _, code_parts = _split_line_item(line_item)
    if not code_parts:
        return None

    last_code = str(code_parts[-1]).strip().upper()
    if last_code.startswith("ADG"):
        return "Ad Group"
    return "Campaign"

def normalize_platform(platform_value, publisher_value="", ou_planning_level_value=""):
    """Normalize CM platform values to Alfred catalog values."""
    platform_raw = str(platform_value or "").strip()
    publisher_raw = str(publisher_value or "").strip()
    ou_planning_level_raw = str(ou_planning_level_value or "").strip()

    if platform_raw in PLATFORM_CONFIG:
        return platform_raw

    platform_alias = PLATFORM_ALIASES.get(platform_raw.lower(), "")
    if platform_alias:
        return platform_alias

    if publisher_raw in PLATFORM_CONFIG:
        return publisher_raw

    publisher_alias = PLATFORM_ALIASES.get(publisher_raw.lower(), "")
    if publisher_alias:
        return publisher_alias

    # Fallback when Platform does not match: infer from OU Planning Level (root hierarchy signal).
    token = _norm_token(ou_planning_level_raw)
    if token == "googleads":
        return "Google Ads"
    if token in ["dv360", "dv360yt", "dv360youtube", "dv360programmatic"]:
        return "DV360"
    if token.startswith("amazon"):
        return "Amazon Prime"
    if token == "meta":
        return "Meta"
    if token == "pinterest":
        return "Pinterest"
    if token == "tiktok":
        return "TikTok"

    return platform_raw

def build_lineage_keys(line_item):
    """Build cumulative lineage keys from line item hierarchy for parent-child inheritance."""
    if not line_item or str(line_item).strip() == "":
        return []

    parts = [p.strip() for p in str(line_item).split("->") if p.strip()]
    keys = []
    for i in range(1, len(parts) + 1):
        keys.append(" -> ".join(parts[:i]))
    return keys

def extract_taxo(line_item, platform):
    """Extract taxonomy code (CAMPAIGN_TAXO) from Line Item."""
    _, code_parts = _split_line_item(line_item)
    
    if not code_parts:
        return ""
    
    return code_parts[-1]

def infer_type(platform, level, effective_row):
    """Infer TYPE from configured options and source row context."""
    options = TYPE_OPTIONS.get((platform, level), [])
    if not options:
        return ""

    if len(options) == 1:
        return options[0]

    # Use key source fields as matching context for multi-option cases.
    context_values = [
        effective_row.get("Platform", ""),
        effective_row.get("Publisher", ""),
        effective_row.get("Line Item", ""),
        effective_row.get("Media SubType", ""),
        effective_row.get("OU Media Sub-Type", ""),
        effective_row.get("OU Media SubType", ""),
        effective_row.get("Site", ""),
    ]
    context = " | ".join(str(v) for v in context_values if v).lower()
    context_token = _norm_token(context)

    # DV360 default based on OU Planning Level when source labels are ambiguous.
    if platform == "DV360":
        ou_planning_level = str(effective_row.get("OU Planning Level", "")).strip()
        ou_token = _norm_token(ou_planning_level)
        if ou_token in ["dv360", "dv360yt", "dv360youtube"] and "Youtube" in options:
            return "Youtube"
        if ou_token == "dv360programmatic" and "Programmatic" in options:
            return "Programmatic"

    # Normalize frequent naming variants for all platforms.
    # Order matters: more specific variants (nonskip) must be checked before generic ones (skip)
    aliases = [
        ("nonskipvideo", "Non-Skip"),
        ("nonskip", "Non-Skip"),
        ("pmpnonguaranteed", "PMP Non Guaranteed"),
        ("pmpguaranteed", "PMP Guaranteed"),
        ("oxdisplay", "OX Display"),
        ("oxvideo", "OX Video"),
        ("ytshorts", "YT Shorts"),
        ("tiktoksearch", "TikTok Search"),
        ("tiktokshop", "TikTok Shop"),
        ("googlesearch", "Google Search"),
        ("skip", "Skip"),
        ("bumper", "Bumper"),
        ("youtube", "Youtube"),
        ("programmatic", "Programmatic"),
        ("lineups", "Lineups"),
        ("masthead", "Masthead"),
        ("pauseads", "Pause Ads"),
        ("topview", "Top View"),
        ("topfeed", "Top Feed"),
        ("googleads", "Google Ads"),
        ("amazonprime", "Amazon Prime"),
        ("facebookinstagram", "Meta"),
    ]
    for key, mapped in aliases:
        if key in context_token and mapped in options:
            return mapped

    # Match explicit options by exact text (after specific aliases checked).
    for option in options:
        if option.lower() in context:
            return option
        if _norm_token(option) and _norm_token(option) in context_token:
            return option

    # Deterministic fallback for matrix options that include NA.
    if "NA" in options:
        return "NA"

    # No reliable inference found.
    return ""

def _is_empty_or_na(value):
    text = str(value or "").strip()
    return text == "" or text.upper() in ["N/A", "NA", "NULL", "NONE"]

def resolve_pricing_model(source_row):
    """Resolve PRICING_MODEL from CM using only Cost Type."""
    cost_type = source_row.get("Cost Type", "")

    if not _is_empty_or_na(cost_type):
        return str(cost_type).strip()
    return ""

def _norm_token(value):
    return re.sub(r"[^a-z0-9]", "", str(value or "").lower())

def normalize_bid_type_key(value):
    """Map raw condition values to canonical BID_TYPE_OPTIONS keys."""
    token = _norm_token(value)
    aliases = {
        "vv": "Video Views",
        "videoviews": "Video Views",
        "sitetraffic": "Site Traffic",
        "reach": "Reach",
        "youtube": "Youtube",
        "nonskip": "Non_Skip",
        "skip": "Skip",
        "pmpnonguaranteed": "PMP_Non_Guaranteed",
        "bumper": "Bumper",
    }
    return aliases.get(token, "")

def get_bid_type_options_for_row(row_data):
    """Return BID_TYPE_OPTIMIZATION_TYPE options for the row conditions."""
    platform = row_data.get("PLATFORM", "")
    if not platform:
        return []

    # Strict condition mapping from the agreed matrix:
    # - DV360 keys come from TYPE-like values
    # - Meta/TikTok keys come from CAMPAIGN_GOAL
    candidate_values = []
    if platform == "DV360":
        candidate_values = [
            row_data.get("TYPE", ""),
            row_data.get("Media SubType", ""),
            row_data.get("OU Media Sub-Type", ""),
            row_data.get("OU Media SubType", ""),
            row_data.get("Site", ""),
        ]
    elif platform in ["Meta", "TikTok"]:
        candidate_values = [
            row_data.get("CAMPAIGN_GOAL", ""),
            row_data.get("TYPE", ""),
        ]

    for value in candidate_values:
        canonical = normalize_bid_type_key(value)
        if not canonical:
            continue
        options = BID_TYPE_OPTIONS.get((platform, canonical), [])
        if options:
            return options

    # No condition match -> no dropdown for this row.
    return []

# ============================================================================
# ID GENERATION
# ============================================================================
def inject_implicit_campaigns(processed_rows):
    """Complete missing DV360 hierarchy rows before generating IDs."""
    if not processed_rows:
        return processed_rows

    campaigns_by_path = {}
    for position, (_, row_data) in enumerate(processed_rows):
        if row_data.get("LEVEL") != "Campaign":
            continue
        platform = row_data.get("PLATFORM", "")
        campaign_path = tuple(row_data.get("_code_parts", ()))
        if campaign_path:
            campaigns_by_path.setdefault((platform, campaign_path), []).append(position)

    def has_following_children(position, platform, campaign_path):
        for next_position in range(position + 1, len(processed_rows)):
            _, next_row = processed_rows[next_position]
            if next_row.get("PLATFORM", "") != platform:
                break
            next_path = tuple(next_row.get("_code_parts", ()))
            if len(next_path) <= len(campaign_path) or next_path[:len(campaign_path)] != campaign_path:
                break
            return True
        return False

    duplicate_childless_positions = set()
    for (platform, campaign_path), positions in campaigns_by_path.items():
        if len(positions) < 2:
            continue
        child_states = [
            (position, has_following_children(position, platform, campaign_path))
            for position in positions
        ]
        if any(has_children for _, has_children in child_states) and any(
            not has_children for _, has_children in child_states
        ):
            duplicate_childless_positions.update(
                position for position, has_children in child_states if not has_children
            )

    if duplicate_childless_positions:
        processed_rows = [
            row for position, row in enumerate(processed_rows)
            if position not in duplicate_childless_positions
        ]

    def canonical_path(code_parts):
        parts = list(code_parts)
        if not parts:
            return (), ""

        first = str(parts[0]).strip()
        # Temporary: CM does not send DV360 Campaign yet, so all orphan IOs share one Campaign.
        campaign = first if not first.startswith(("IO", "LI", "ADG")) else (
            "__implicit_campaign__DV360"
        )
        io = next((part for part in parts if str(part).startswith("IO")), None)
        li = next((part for part in parts if str(part).startswith("LI")), None)
        adg = next((part for part in parts if str(part).startswith("ADG")), None)

        if io is None:
            io = f"__implicit_io__{campaign}"
        if li is None:
            li = f"__implicit_li__{io}"

        last = str(parts[-1])
        if last.startswith("ADG"):
            return (campaign, io, li, adg), "Ad Group"
        if last.startswith("LI"):
            return (campaign, io, li), "Line Item"
        if last.startswith("IO"):
            return (campaign, io), "Insertion Order"
        return (campaign,), "Campaign"

    def level_for_path(path):
        return ["Campaign", "Insertion Order", "Line Item", "Ad Group"][len(path) - 1]

    source_paths = []
    source_path_set = set()
    for _, row_data in processed_rows:
        if row_data.get("PLATFORM") != "DV360":
            continue
        path, _ = canonical_path(row_data.get("_code_parts", []))
        if path:
            source_paths.append(path)
            source_path_set.add(path)

    output_rows = []
    emitted_paths = set()
    synthetic_index = -1

    def add_synthetic(path, related_row, generated_adg=False):
        nonlocal synthetic_index
        if not path or path in emitted_paths:
            return
        output_rows.append((synthetic_index, {
            "PLATFORM": "DV360",
            "LEVEL": level_for_path(path),
            "_code_parts": path,
            "_effective_row": dict(related_row.get("_effective_row", {})),
            "_is_implicit_campaign": True,
            "_is_generated_adg": generated_adg,
        }))
        emitted_paths.add(path)
        synthetic_index -= 1

    for original_index, row_data in processed_rows:
        platform = row_data.get("PLATFORM", "")
        if platform != "DV360":
            output_rows.append((original_index, row_data))
            continue

        path, actual_level = canonical_path(row_data.get("_code_parts", []))
        if not path:
            output_rows.append((original_index, row_data))
            continue

        # Add missing ancestors using values inherited from their direct child.
        for depth in range(1, len(path)):
            ancestor = path[:depth]
            if ancestor not in source_path_set:
                add_synthetic(ancestor, row_data)

        current_row = dict(row_data)
        current_row["_code_parts"] = path
        output_rows.append((original_index, current_row))
        emitted_paths.add(path)

        # A terminal branch must still contain LI and an empty Ad Group.
        has_real_descendant = any(
            len(other) > len(path) and other[:len(path)] == path
            for other in source_paths
        )
        if not has_real_descendant and len(path) < 4:
            completed_path = list(path)
            while len(completed_path) < 4:
                if len(completed_path) == 1:
                    completed_path.append(f"__implicit_io__{completed_path[-1]}")
                elif len(completed_path) == 2:
                    completed_path.append(f"__implicit_li__{completed_path[-1]}")
                else:
                    completed_path.append(
                        f"__implicit_adg__{completed_path[-1]}__row_{original_index}"
                    )
                add_synthetic(
                    tuple(completed_path),
                    current_row,
                    generated_adg=(len(completed_path) == 4),
                )

    return output_rows


def _audience_identity(audience):
    gender, age = extract_gender(audience), extract_age_range(audience)
    return (gender, age) if gender and age else ("raw", audience)


def format_frequency(value):
    value = str(value).strip() if value is not None else ""
    if not value:
        return ""
    if not re.fullmatch(r"\d+(?:\.\d+)?", value):
        raise ValueError(f"Invalid Frequency '{value}'; expected a number")
    if Decimal(value) == 0:
        return ""
    return f"{value}x7"


def _frequency_is_missing(value):
    value = str(value).strip() if value is not None else ""
    if not value:
        return True
    return bool(re.fullmatch(r"\d+(?:\.\d+)?", value) and Decimal(value) == 0)


def _frequency_identity(value):
    if re.fullmatch(r"\d+(?:\.\d+)?", value):
        return Decimal(value)
    return ("raw", value)


def resolve_inherited_field_upwards(processed_rows, field, identity_key, is_missing=None):
    """Fill empty fields only when a branch has one unambiguous value."""
    is_missing = is_missing or (lambda value: not value)
    nodes = {}
    for _, row in processed_rows:
        platform = row["PLATFORM"]
        path = tuple(row.get("_code_parts", ()))
        for depth in range(1, len(path) + 1):
            key = (platform, path[:depth])
            nodes.setdefault(key, {"values": {}, "children": set()})
            if depth > 1:
                nodes[(platform, path[:depth - 1])]["children"].add(key)
        if not path or row.get("_is_implicit_campaign", False):
            continue
        value = row["_effective_row"].get(field, "")
        if not is_missing(value):
            nodes[(platform, path)]["values"].setdefault(identity_key(value), value)

    ordered_keys = sorted(nodes, key=lambda key: len(key[1]))
    for key in reversed(ordered_keys):
        node = nodes[key]
        if not node["values"]:
            for child_key in node["children"]:
                node["values"].update(nodes[child_key]["values"])

    # Newly resolved parents can also supply children without any value.
    # Conflicting branches retain their evidence and must stay empty.
    for platform, path in ordered_keys:
        node = nodes[(platform, path)]
        if not node["values"] and len(path) > 1:
            parent = nodes[(platform, path[:-1])]
            node["values"].update(parent["values"])

    for _, row in processed_rows:
        path = tuple(row.get("_code_parts", ()))
        if not path:
            continue
        effective = row["_effective_row"]
        if not is_missing(effective.get(field, "")) and not row.get("_is_implicit_campaign", False):
            continue
        values = nodes[(row["PLATFORM"], path)]["values"]
        effective[field] = next(iter(values.values())) if len(values) == 1 else ""


def resolve_target_audience_upwards(processed_rows):
    resolve_inherited_field_upwards(processed_rows, "Target Audience", _audience_identity)


def resolve_frequency_upwards(processed_rows):
    resolve_inherited_field_upwards(
        processed_rows, "Frequency", _frequency_identity, _frequency_is_missing
    )


def generate_ids(processed_rows):
    """Generate hierarchical IDs. Assumes all hierarchy levels exist as rows."""
    ids = {}
    counter_map = {}
    id_by_path = {}
    
    for original_index, row in processed_rows:
        platform = row.get("PLATFORM", "")
        code_parts = row.get("_code_parts", [])
        
        if not code_parts:
            continue
        
        config = PLATFORM_CONFIG.get(platform, {})
        prefix = config.get("prefix", "X")
        
        code_path = tuple(code_parts)
        parent_tuple = code_path[:-1]
        parent_id = id_by_path.get((platform, parent_tuple), "") if parent_tuple else ""
        counter_key = (platform, parent_id or parent_tuple)

        if counter_key not in counter_map:
            counter_map[counter_key] = 1

        current_num = counter_map[counter_key]

        if parent_tuple:
            if parent_id:
                id_str = f"{parent_id}-{current_num}"
            else:
                id_str = f"{prefix}{current_num}"
        else:
            id_str = f"{prefix}{current_num}"

        ids[original_index] = id_str
        id_by_path[(platform, code_path)] = id_str
        counter_map[counter_key] += 1
    
    return ids



def reconcile_parent_budgets(output_rows):
    """If immediate children have budget and parent campaign has 0/empty, set parent as children sum."""
    for row in output_rows:
        code_parts = row.get("__CODE_PARTS", [])
        if isinstance(code_parts, list):
            row["__CODE_PARTS"] = tuple(code_parts)

    for parent_row in output_rows:
        platform = parent_row.get("PLATFORM", "")
        level = parent_row.get("LEVEL", "")
        parent_code = parent_row.get("__CODE_PARTS", ())

        if level != "Campaign" or not parent_code:
            continue

        immediate_children = [
            child for child in output_rows
            if child.get("PLATFORM", "") == platform
            and len(child.get("__CODE_PARTS", ())) == len(parent_code) + 1
            and child.get("__CODE_PARTS", ())[:len(parent_code)] == parent_code
        ]

        if not immediate_children:
            continue

        fields = ["BUDGET", "TOTAL_BUDGET"]
        if parent_row.get("__IMPLICIT", False):
            fields.append("BONO")

        for field in fields:
            child_values = []
            for child in immediate_children:
                value = child.get(field, "")
                if value is None or str(value).strip() == "":
                    continue
                try:
                    child_values.append(float(value))
                except (ValueError, TypeError):
                    continue

            if not child_values:
                continue

            parent_value = parent_row.get(field, "")
            try:
                parent_num = float(parent_value)
            except (ValueError, TypeError):
                parent_num = None

            if parent_num is None or parent_num == 0:
                parent_row[field] = sum(child_values)

# ============================================================================
# MAIN TRANSFORMATION
# ============================================================================
def parse_csv(csv_text):
    """Parse CM CSV text into list of dicts.

    Handles common CM export quirks:
    - A decorative first row above the real header.
    - Header casing differences (for example, "Plan level").
    - Repeated header names (for example, "Publisher", "Target Audience").
    """
    if not csv_text or str(csv_text).strip() == "":
        return []

    header_aliases = {
        "Plan level": "Plan Level",
    }

    expected_headers = {
        "Platform",
        "Line Item",
        "Plan Level",
        "Plan level",
        "Start Date",
        "End Date",
        "Brand",
        "Sub Brand",
        "Total Budget",
        "Billable Budget",
        "Target Audience",
        "Media Objective",
        "Initiative",
        "Cost Type",
        "Publisher",
    }

    rows = list(csv.reader(csv_text.splitlines()))
    # Keep rows that have at least one non-empty value.
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if not rows:
        return []

    # Detect the most likely header row by overlap with expected CM columns.
    header_row_index = 0
    best_score = -1
    for idx, row in enumerate(rows):
        score = sum(1 for cell in row if str(cell).strip() in expected_headers)
        if score > best_score:
            best_score = score
            header_row_index = idx

    raw_header = rows[header_row_index]
    header = []
    for cell in raw_header:
        key = str(cell).strip()
        key = header_aliases.get(key, key)
        header.append(key)

    parsed_rows = []
    for raw_row in rows[header_row_index + 1:]:
        # Align row length with header length.
        if len(raw_row) < len(header):
            raw_row = raw_row + [""] * (len(header) - len(raw_row))

        row_dict = {}
        for col_idx, key in enumerate(header):
            if not key:
                continue

            value = str(raw_row[col_idx]).strip() if col_idx < len(raw_row) else ""

            # For duplicate headers, keep the first non-empty value.
            if key not in row_dict or row_dict[key] == "":
                row_dict[key] = value

        parsed_rows.append(row_dict)

    return parsed_rows

# CM columns that influence the ALFRED output. Any other column (Publisher ID,
# Planned CPM, Media Tools Vehicle ID, ...) is ignored and cannot make rows distinct.
CM_FIELDS_USED = set(DIRECT_MAPPING.keys()) | {
    "Frequency",
    "Platform",
    "Publisher",
    "OU Planning Level",
    "Plan Level",
    "Line Item",
    "Start Date",
    "End Date",
    "Billable Budget",
    "Total Budget",
    "Target Audience",
    "Media SubType",
    "OU Media Sub-Type",
    "OU Media SubType",
    "Site",
}


def remove_zero_value_duplicates(processed_rows):
    """Discard zero-only copies only when one unambiguous populated copy exists."""
    numeric_fields = ("Billable Budget", "Total Budget", "Frequency")
    other_fields = sorted(CM_FIELDS_USED - set(numeric_fields))
    groups = {}
    for index, row in processed_rows:
        source = row["_effective_row"]
        key = (row["PLATFORM"], tuple(row["_code_parts"])) + tuple(
            source.get(field, "") for field in other_fields
        )
        values = tuple(
            source.get("_raw_frequency", source.get(field, ""))
            if field == "Frequency" else source.get(field, "")
            for field in numeric_fields
        )
        if not all(re.fullmatch(r"\d+(?:\.\d+)?", value) for value in values):
            continue
        numbers = tuple(Decimal(value) for value in values)
        group = groups.setdefault(key, {"zeros": [], "populated": set()})
        if all(value == 0 for value in numbers):
            group["zeros"].append(index)
        else:
            group["populated"].add(numbers)
    removed = {
        index
        for group in groups.values() if len(group["populated"]) == 1
        for index in group["zeros"]
    }
    return [(index, row) for index, row in processed_rows if index not in removed]


def transform(cm_rows, filename):
    """Transform CM rows to ALFRED format. Returns (output_rows[], errors[])."""
    output_rows = []
    errors = []
    processed_rows = []
    inheritance_cache = {}
    inheritable_fields = set(DIRECT_MAPPING.keys()) | {
        "Frequency",
        "Platform",
        "Publisher",
        "OU Planning Level",
        "Plan Level",
        "Start Date",
        "End Date",
        "Billable Budget",
        "Total Budget",
        "Target Audience",
        "Line Item",
    }
    
    seen_dedup_keys = set()

    # ========== PASS 1: Determine levels and collect processable rows ==========
    for idx, row in enumerate(cm_rows):
        normalized_row = {
            key: (str(value).strip() if value is not None else "")
            for key, value in row.items()
        }
        raw_frequency = normalized_row.get("Frequency", "")
        if _frequency_is_missing(normalized_row.get("Frequency", "")):
            normalized_row["Frequency"] = ""

        line_item = normalized_row.get("Line Item", "")
        lineage_keys = build_lineage_keys(line_item)

        # Inherit missing values from ancestor rows in the same lineage.
        effective_row = dict(normalized_row)
        effective_row["_raw_frequency"] = raw_frequency
        inherited_values = {}
        for lineage_key in lineage_keys:
            cached = inheritance_cache.get(lineage_key, {})
            for field, value in cached.items():
                if value:
                    inherited_values[field] = value

        for field in inheritable_fields:
            if not effective_row.get(field, ""):
                inherited_value = inherited_values.get(field, "")
                if inherited_value:
                    effective_row[field] = inherited_value

        platform = normalize_platform(
            effective_row.get("Platform", ""),
            effective_row.get("Publisher", ""),
            effective_row.get("OU Planning Level", ""),
        )
        effective_row["Platform"] = platform

        # Update inheritance cache for this lineage key so children can reuse parent values.
        if lineage_keys:
            current_key = lineage_keys[-1]
            current_cache = dict(inheritance_cache.get(current_key, {}))
            for field in inheritable_fields:
                field_value = effective_row.get(field, "")
                if field_value:
                    current_cache[field] = field_value
            inheritance_cache[current_key] = current_cache

        if platform not in PLATFORM_CONFIG:
            if platform or line_item:
                shown = platform or "(empty)"
                errors.append(
                    f"CM row {idx + 1}: Platform '{shown}' is not supported by Eevee; the row was not included"
                )
            continue
        
        config = PLATFORM_CONFIG[platform]
        
        if config.get("uses_plan_level"):
            # Do not rely on Plan Level for non-DV360 due CM inconsistency.
            level = determine_level_two_tier(line_item)
        else:
            level, taxo = determine_level_dv360(line_item)
        
        if level is None:
            if line_item:
                errors.append(
                    f"CM row {idx + 1}: Line Item '{line_item}' has no level code (CMP/ADG/IO/LI); the row was not included"
                )
            continue
        
        # CM repeats a row once per Publisher ID (and other columns Eevee ignores);
        # if everything Eevee reads is identical, the ALFRED row would be identical too.
        dedup_key = (platform, level) + tuple(
            effective_row.get(field, "") for field in sorted(CM_FIELDS_USED)
        )
        if dedup_key in seen_dedup_keys:
            continue
        seen_dedup_keys.add(dedup_key)

        # Extract code parts for ID generation
        _, code_parts = _split_line_item(line_item)
        
        row_data = {
            "PLATFORM": platform,
            "LEVEL": level,
            "_code_parts": code_parts,
            "_effective_row": effective_row,
            "_original_index": idx,
        }
        
        processed_rows.append((idx, row_data))
    
    # ========== PASS 2: Inject implicit campaigns, then generate IDs ==========
    processed_rows = remove_zero_value_duplicates(processed_rows)
    processed_rows = inject_implicit_campaigns(processed_rows)
    resolve_target_audience_upwards(processed_rows)
    resolve_frequency_upwards(processed_rows)
    id_map = generate_ids(processed_rows)
    
    # ========== PASS 3: Build output rows ==========
    for original_index, row_data in processed_rows:
        original_row = row_data["_effective_row"]
        platform = row_data["PLATFORM"]
        level = row_data["LEVEL"]
        is_implicit_campaign = row_data.get("_is_implicit_campaign", False)
        
        output_row = {}
        
        # Apply DIRECT_MAPPING
        for cm_field, alfred_field in DIRECT_MAPPING.items():
            output_row[alfred_field] = original_row.get(cm_field, "")
        if not output_row.get("PLATFORM"):
            output_row["PLATFORM"] = platform
        autobidders_raw = str(output_row.get("AUTOBIDDERS", "")).strip().lower()
        output_row["AUTOBIDDERS"] = "Yes" if autobidders_raw in ["yes", "y", "true", "1", "si", "sí"] else "No"
        try:
            output_row["FREQUENCY"] = format_frequency(original_row.get("Frequency", ""))
        except ValueError as exc:
            output_row["FREQUENCY"] = ""
            errors.append(f"Row {len(output_rows) + 1}: {exc}")

        # Resolve PRICING_MODEL robustly when CM sends Cost Type as N/A.
        output_row["PRICING_MODEL"] = resolve_pricing_model(original_row)
        
        # Apply FIXED_VALUES (all platforms)
        for field, value in FIXED_VALUES.items():
            output_row[field] = value
        
        # Apply PLATFORM_SPECIFIC_DEFAULTS (DV360 only for PACING initial value)
        if platform in PLATFORM_SPECIFIC_DEFAULTS:
            for field, value in PLATFORM_SPECIFIC_DEFAULTS[platform].items():
                output_row[field] = value
        
        # Parse dates
        start_day, start_month, start_year = parse_date(original_row.get("Start Date", ""))
        output_row["START_DAY"] = start_day or ""
        output_row["START_MONTH"] = start_month or ""
        output_row["START_YEAR"] = start_year or ""
        
        end_day, end_month, end_year = parse_date(original_row.get("End Date", ""))
        output_row["END_DAY"] = end_day or ""
        output_row["END_MONTH"] = end_month or ""
        output_row["END_YEAR"] = end_year or ""
        
        # MONTH keeps Alfred month code (SEP, OCT, ...), while START/END_MONTH stay numeric.
        if start_month:
            output_row["MONTH"] = MONTH_MAP.get(start_month, "")
        else:
            output_row["MONTH"] = ""
        
        # Clean currency
        budget_value = clean_currency(original_row.get("Billable Budget", ""))
        total_budget_value = clean_currency(original_row.get("Total Budget", ""))
        output_row["BUDGET"] = "" if budget_value is None else budget_value
        output_row["TOTAL_BUDGET"] = "" if total_budget_value is None else total_budget_value
        
        # Extract country from filename
        output_row["COUNTRY"] = extract_country_from_filename(filename)
        
        # Extract sub-sector
        output_row["SUB_SECTOR"] = extract_sub_sector(original_row.get("Line Item", ""))
        
        # Set LEVEL
        output_row["LEVEL"] = level
        
        # Extract CAMPAIGN_TAXO
        output_row["CAMPAIGN_TAXO"] = extract_taxo(original_row.get("Line Item", ""), platform)
        
        # Generate ID
        output_row["ID"] = id_map.get(original_index, "")
        output_row["__CODE_PARTS"] = tuple(row_data.get("_code_parts", []))
        output_row["__SKIP_VALIDATION"] = row_data.get("_is_generated_adg", False)
        
        # Parse Target Audience
        target_audience = original_row.get("Target Audience", "")
        output_row["GENDER"] = extract_gender(target_audience)
        output_row["AGE_RANGE"] = extract_age_range(target_audience)
        
        signals = set()
        for taxonomy in reversed(row_data.get("_code_parts", ())):
            if not taxonomy.startswith("__implicit_"):
                signals = taxonomy_stage_goals(taxonomy)
                if signals:
                    break
        signal_stages = {stage for stage, _ in signals}
        output_row["STAGE"] = next(iter(signal_stages)) if len(signal_stages) == 1 else ""
        output_row["CAMPAIGN_GOAL"] = next(iter(signals))[1] if len(signals) == 1 else ""
        output_row["__TAXONOMY_CONFLICT"] = len(signals) > 1

        row_number = len(output_rows) + 1
        if len(signals) > 1:
            errors.append(f"Row {row_number}: Conflicting taxonomy signals for STAGE or CAMPAIGN_GOAL")
        
        # Set PRICE_TYPE
        output_row["PRICE_TYPE"] = PRICE_TYPE
        
        # Set TYPE using configured business rules.
        output_row["TYPE"] = infer_type(platform, level, original_row)

        # Set other manual fields (conditional on platform)
        for field in MANUAL_FIELDS_COMMON:
            if field not in output_row:
                output_row[field] = ""
        
        # Add BID_VALUE and KPI_VALUE only for DV360 (but NOT for Campaign level)
        if platform == "DV360" and level != "Campaign":
            for field in MANUAL_FIELDS_DV360_ONLY:
                if field not in output_row:
                    output_row[field] = ""
        
        # Add BID_VALUE only for TikTok (KPI_VALUE remains NULL)
        if platform == "TikTok":
            for field in MANUAL_FIELDS_BID_VALUE:
                if field not in output_row:
                    output_row[field] = ""
        
        # Add BUDGET_TYPE only for Meta, TikTok
        if platform in ["Meta", "TikTok"]:
            for field in MANUAL_FIELDS_BUDGET_TYPE:
                if field not in output_row:
                    output_row[field] = ""
        
        # Set empty fields
        for field in EMPTY_FIELDS:
            if field not in output_row:
                output_row[field] = ""

        # Taxonomy codes are unique per real row, so generated rows must not copy them.
        if is_implicit_campaign:
            output_row["CAMPAIGN_TAXO"] = ""
        output_row["__IMPLICIT"] = is_implicit_campaign

        # Generated Campaign totals come from its direct children (see reconcile_parent_budgets).
        if is_implicit_campaign and level == "Campaign":
            output_row["BUDGET"] = 0
            output_row["TOTAL_BUDGET"] = 0
            output_row["BONO"] = 0

        if row_data.get("_is_generated_adg", False):
            output_row["BUDGET"] = 0
            output_row["TOTAL_BUDGET"] = 0
            output_row["BONO"] = 0
        
        output_rows.append(output_row)

    # Parent campaigns can inherit budget totals from immediate children when parent is 0/empty.
    reconcile_parent_budgets(output_rows)
    resolve_taxonomy_fields_upwards(output_rows)
    
    # ========== VALIDATION ==========
    for row in output_rows:
        if row.get("__SKIP_VALIDATION", False):
            continue
        platform = row.get("PLATFORM", "")
        level = row.get("LEVEL", "")
        
        # Fields that must always be present
        mandatory_fields = set(ALFRED_MANDATORY)
        if row.get("__IMPLICIT") and level == "Campaign":
            mandatory_fields.discard("STAGE")
        
        # PACING is mandatory only for DV360 (but NOT for Campaign level)
        if platform == "DV360" and level != "Campaign":
            mandatory_fields.add("PACING")
        else:
            mandatory_fields.discard("PACING")
        
        # BID_VALUE is mandatory for DV360 (not Campaign), TikTok
        if platform == "DV360" and level != "Campaign":
            mandatory_fields.add("BID_VALUE")
        elif platform == "TikTok":
            mandatory_fields.add("BID_VALUE")
        else:
            mandatory_fields.discard("BID_VALUE")
        
        # KPI_VALUE is mandatory only for DV360 (not Campaign)
        if platform == "DV360" and level != "Campaign":
            mandatory_fields.add("KPI_VALUE")
        else:
            mandatory_fields.discard("KPI_VALUE")

        # BUDGET_TYPE is mandatory only for Meta and TikTok.
        if platform in ["Meta", "TikTok"]:
            mandatory_fields.add("BUDGET_TYPE")
        else:
            mandatory_fields.discard("BUDGET_TYPE")

        # Manual fields are expected to be filled by users in the generated Excel,
        # so they should not block output generation.
        manual_fields_for_row = set(MANUAL_FIELDS_COMMON)
        if platform == "DV360" and level != "Campaign":
            manual_fields_for_row.update(MANUAL_FIELDS_DV360_ONLY)
            manual_fields_for_row.add("PACING")
        if platform == "TikTok":
            manual_fields_for_row.update(MANUAL_FIELDS_BID_VALUE)
        if platform in ["Meta", "TikTok"]:
            manual_fields_for_row.update(MANUAL_FIELDS_BUDGET_TYPE)

        mandatory_fields = mandatory_fields - manual_fields_for_row
        
        for field in mandatory_fields:
            value = row.get(field, "")
            if value is None or str(value).strip() == "":
                errors.append(f"Row {output_rows.index(row) + 1}: Missing mandatory field '{field}'")
    
    return output_rows, errors

# ============================================================================
# EXCEL OUTPUT
# ============================================================================
def write_excel(output_rows, errors):
    """Generate XLSX file with openpyxl. Returns bytes."""
    if not OPENPYXL_AVAILABLE:
        return None
    wb = Workbook()
    ws = wb.active
    ws.title = "ALFRED"

    # Header styling by section
    header_fill_default = PatternFill(start_color="000000", end_color="000000", fill_type="solid")
    header_fill_purple = PatternFill(start_color="7A287D", end_color="7A287D", fill_type="solid")
    header_fill_blue = PatternFill(start_color="0D2D6C", end_color="0D2D6C", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    # Row color rules for Campaign level by platform (apply through PLATFORM_ID).
    campaign_platform_fill = {
        "DV360": PatternFill(start_color="BAF7B7", end_color="BAF7B7", fill_type="solid"),
        "Meta": PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid"),
        "TikTok": PatternFill(start_color="EA9999", end_color="EA9999", fill_type="solid"),
        "Pinterest": PatternFill(start_color="F7FCB2", end_color="F7FCB2", fill_type="solid"),
        "Google Ads": PatternFill(start_color="F9CB9C", end_color="F9CB9C", fill_type="solid"),
        "Amazon Prime": PatternFill(start_color="FFC2EB", end_color="FFC2EB", fill_type="solid"),
    }

    # STATUS color rules
    status_fill_map = {
        "OFF": PatternFill(start_color="8B0000", end_color="8B0000", fill_type="solid"),
        "ON": PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid"),
    }
    status_font_map = {
        "OFF": Font(name="Calibri", size=11, color="FFFFFF"),
        "ON": Font(name="Calibri", size=11, color="000000"),
    }
    manual_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    base_font = Font(name="Calibri", size=11)
    bold_font = Font(name="Calibri", size=11, bold=True)
    platform_id_col_idx = ALFRED_COLUMN_ORDER.index("PLATFORM_ID") + 1
    status_col_idx = ALFRED_COLUMN_ORDER.index("STATUS") + 1

    purple_header_fields = {
        "BUDGET_TYPE",
        "PACING",
        "BID_TYPE_OPTIMIZATION_TYPE",
        "BID_VALUE",
        "KPI_VALUE",
        "PLATFORM_ID",
        "STATUS",
    }
    blue_header_fields = {
        "IMP_STATUS",
        "IMP_STATUS_DATE",
        "QA_STATUS",
        "QA_DATE",
        "LIVE_CHECK",
        "LIVE_CHECK_DATE",
        "LIVE_CHECK_STATUS",
        "INITIAL_CAMPAIGN_LAUNCH_DATE",
        "NOTES_QA",
        "NOTES_OPS",
    }

    # Write headers
    for col_idx, field in enumerate(ALFRED_COLUMN_ORDER, start=1):
        cell = ws.cell(row=1, column=col_idx, value=field)
        if field in purple_header_fields:
            cell.fill = header_fill_purple
        elif field in blue_header_fields:
            cell.fill = header_fill_blue
        else:
            cell.fill = header_fill_default
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    # Freeze header row
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 22
    
    # Write data rows
    for row_idx, row_data in enumerate(output_rows, start=2):
        platform = row_data.get("PLATFORM", "")
        level = row_data.get("LEVEL", "")

        # Manual fields are always yellow, with priority over row-level colors.
        manual_fields_for_row = set(MANUAL_FIELDS_COMMON)
        if row_data.get("FREQUENCY"):
            manual_fields_for_row.discard("FREQUENCY")
        if platform == "DV360" and level != "Campaign":
            manual_fields_for_row.update(MANUAL_FIELDS_DV360_ONLY)
            manual_fields_for_row.add("PACING")
        if platform == "TikTok":
            manual_fields_for_row.update(MANUAL_FIELDS_BID_VALUE)
        if platform in ["Meta", "TikTok"]:
            manual_fields_for_row.update(MANUAL_FIELDS_BUDGET_TYPE)

        # Determine row-level color logic.
        is_bold_row = level in ["Campaign", "Insertion Order"]
        is_campaign = level == "Campaign"
        campaign_fill = campaign_platform_fill.get(platform)
        status_value = str(row_data.get("STATUS", "")).strip().upper()
        
        for col_idx, field in enumerate(ALFRED_COLUMN_ORDER, start=1):
            value = row_data.get(field, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=value)

            if is_bold_row:
                cell.font = bold_font
            else:
                cell.font = base_font

            cell.border = thin_border

            # Default data area background is white.
            cell.fill = white_fill

            # Campaign row color applies from first column through PLATFORM_ID only.
            if is_campaign and campaign_fill and col_idx <= platform_id_col_idx:
                cell.fill = campaign_fill

            # Manual fields take precedence over platform row coloring.
            if field in manual_fields_for_row:
                cell.fill = manual_fill

            # STATUS color override applies to STATUS column regardless of row color.
            if col_idx == status_col_idx and status_value in status_fill_map:
                cell.fill = status_fill_map[status_value]
                cell.font = status_font_map[status_value]

            cell.alignment = Alignment(horizontal="left", vertical="center")

        ws.row_dimensions[row_idx].height = 20
    
    # Add data validation for manual fields (dropdowns)
    if output_rows:
        list_ws = wb.create_sheet("_lists")
        list_ws.sheet_state = "hidden"

        list_cache = {}
        next_list_col = 1

        def list_range_formula(options):
            nonlocal next_list_col
            key = tuple(options)
            if key in list_cache:
                return list_cache[key]

            col_letter = get_column_letter(next_list_col)
            for row_idx, option in enumerate(options, start=1):
                list_ws.cell(row=row_idx, column=next_list_col, value=option)

            formula = f"'{list_ws.title}'!${col_letter}$1:${col_letter}${len(options)}"
            list_cache[key] = formula
            next_list_col += 1
            return formula

        status_validation = DataValidation(
            type="list",
            formula1=f'"{",".join(STATUS_OPTIONS)}"',
            allow_blank=False
        )
        
        pacing_validation = DataValidation(
            type="list",
            formula1=f'"{",".join(PACING_OPTIONS.get("DV360", []))}"',
            allow_blank=False
        )
        
        budget_type_validation = DataValidation(
            type="list",
            formula1=f'"{",".join(BUDGET_TYPE_OPTIONS.get("Meta", []))}"',
            allow_blank=False
        )
        
        imp_status_validation = DataValidation(
            type="list",
            formula1=f'"{",".join(IMP_STATUS_OPTIONS)}"',
            allow_blank=True
        )

        # STAGE dropdown
        stage_validation = DataValidation(
            type="list",
            formula1=f'"{",".join(CAMPAIGN_GOAL_BY_STAGE.keys())}"',
            allow_blank=False
        )

        type_validations = []
        campaign_goal_validations = []
        
        for col_idx, field in enumerate(ALFRED_COLUMN_ORDER, start=1):
            if field == "STATUS":
                for row_idx in range(2, len(output_rows) + 2):
                    status_validation.add(ws.cell(row=row_idx, column=col_idx))
            elif field == "STAGE":
                for row_idx in range(2, len(output_rows) + 2):
                    stage_validation.add(ws.cell(row=row_idx, column=col_idx))
            elif field == "CAMPAIGN_GOAL":
                # For each row, apply validation based on the STAGE value in that row
                for row_idx, row_data in enumerate(output_rows, start=2):
                    stage_value = row_data.get("STAGE", "")
                    # Get the campaign goal options for this stage
                    if stage_value in CAMPAIGN_GOAL_BY_STAGE:
                        goals = CAMPAIGN_GOAL_BY_STAGE[stage_value]
                        campaign_goal_validation_row = DataValidation(
                            type="list",
                            formula1=f'"{",".join(goals)}"',
                            allow_blank=True
                        )
                        campaign_goal_validation_row.add(ws.cell(row=row_idx, column=col_idx))
                        campaign_goal_validations.append(campaign_goal_validation_row)
            elif field == "PACING":
                # Add PACING validation only for DV360 rows (but NOT for Campaign level)
                for row_idx, row_data in enumerate(output_rows, start=2):
                    if row_data.get("PLATFORM") == "DV360" and row_data.get("LEVEL") != "Campaign":
                        pacing_validation.add(ws.cell(row=row_idx, column=col_idx))
            elif field == "BUDGET_TYPE":
                # Add BUDGET_TYPE validation only for Meta, TikTok rows
                for row_idx, row_data in enumerate(output_rows, start=2):
                    if row_data.get("PLATFORM") in ["Meta", "TikTok"]:
                        budget_type_validation.add(ws.cell(row=row_idx, column=col_idx))
            elif field == "IMP_STATUS":
                # Add IMP_STATUS validation for all rows
                for row_idx in range(2, len(output_rows) + 2):
                    imp_status_validation.add(ws.cell(row=row_idx, column=col_idx))
            elif field == "PRICING_MODEL":
                # Add PRICING_MODEL dropdown validation for all rows
                pricing_model_validation = DataValidation(
                    type="list",
                    formula1=f'"{",".join(PRICING_MODEL_OPTIONS)}"',
                    allow_blank=True
                )
                for row_idx in range(2, len(output_rows) + 2):
                    pricing_model_validation.add(ws.cell(row=row_idx, column=col_idx))
                ws.add_data_validation(pricing_model_validation)
            elif field == "TYPE":
                for row_idx, row_data in enumerate(output_rows, start=2):
                    platform = row_data.get("PLATFORM", "")
                    level = row_data.get("LEVEL", "")
                    type_options = TYPE_OPTIONS.get((platform, level), [])
                    if not type_options:
                        continue
                    formula = list_range_formula(type_options)
                    type_validation = DataValidation(
                        type="list",
                        formula1=f"={formula}",
                        allow_blank=False,
                    )
                    type_validation.add(ws.cell(row=row_idx, column=col_idx))
                    type_validations.append(type_validation)
            elif field == "BID_TYPE_OPTIMIZATION_TYPE":
                # Temporary solution: use all available BID_TYPE options without conditioning
                bid_type_validation = DataValidation(
                    type="list",
                    formula1=f'"{",".join(ALL_BID_TYPE_OPTIONS)}"',
                    allow_blank=True
                )
                for row_idx in range(2, len(output_rows) + 2):
                    bid_type_validation.add(ws.cell(row=row_idx, column=col_idx))
                ws.add_data_validation(bid_type_validation)
            elif field == "AUTOBIDDERS":
                autobidders_validation = DataValidation(
                    type="list",
                    formula1=f'"{",".join(AUTOBIDDERS_OPTIONS)}"',
                    allow_blank=False
                )
                for row_idx in range(2, len(output_rows) + 2):
                    autobidders_validation.add(ws.cell(row=row_idx, column=col_idx))
                ws.add_data_validation(autobidders_validation)
        
        ws.add_data_validation(status_validation)
        ws.add_data_validation(stage_validation)
        ws.add_data_validation(pacing_validation)
        ws.add_data_validation(budget_type_validation)
        ws.add_data_validation(imp_status_validation)
        for campaign_goal_validation in campaign_goal_validations:
            ws.add_data_validation(campaign_goal_validation)
        for type_validation in type_validations:
            ws.add_data_validation(type_validation)
    
    # Error sheet (if errors exist)
    if errors:
        error_ws = wb.create_sheet("Errores")
        error_ws.append(["Error"])
        for error in errors:
            error_ws.append([error])
    
    # Set column widths
    for col_idx in range(1, len(ALFRED_COLUMN_ORDER) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 15
    
    # Save to bytes
    output = BytesIO()
    wb.save(output)
    return output.getvalue()

# ============================================================================
# ENTRY POINT (Called from Pyodide via app.js)
# ============================================================================
def run(csv_text, filename):
    """Main transformation entry point. Returns dict with results."""
    try:
        cm_rows = parse_csv(csv_text)
        output_rows, errors = transform(cm_rows, filename)
        
        excel_bytes = write_excel(output_rows, errors)
        
        return {
            "excel_bytes": excel_bytes,
            "errors": errors,
            "row_count": len(output_rows),
            "has_errors": len(errors) > 0,
        }
    except Exception as e:
        return {
            "excel_bytes": None,
            "errors": [f"Fatal error: {str(e)}"],
            "row_count": 0,
            "has_errors": True,
        }

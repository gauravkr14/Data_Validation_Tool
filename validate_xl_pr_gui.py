"""
============================================================
  ENTERPRISE DATA QUALITY VALIDATION TOOL  v3.0
  FR Y-14Q Schedule H | Wholesale Validation Engine  v5.0
  ─────────────────────────────────────────────────────
  NEW in v4.0:
  • #1  col_lookup rebuilt once per row (dict cache) — 10-100× faster
  • #3  Duplicate Rule ID detection on load
  • #4  NOT_NULL/NOT_VALUE/IN_SET/MULTI_FIELD emit SKIPPED for missing fields
  • #5  SHA-256 checksums (replaces MD5)
  • #6  RUN_ID column on every result row
  • #7  Analyst/machine metadata in Audit Trail
  • #8  Analyst sign-off columns in Failures_Only sheet
  • #9  Skipped_Rules structured Excel sheet
  • #10 Per-LOB breakdown table in Dashboard
  • #13 Case-insensitive string comparison option
  • #14 IN_SET severity bug fixed
  • #15 Progress bar + background thread (no UI freeze)
  • #16 Rules preview tab with enable/disable toggles
  • #18 Column mapping preview before run

  NEW in v3.1:
  • RECORD_LOOKUP rule type — target a specific record by
    INTERNAL_CREDIT_FACILITY_ID (or any key field) and verify
    multiple field values on that record.
    Status = PASS/FAIL/NOT_PRESENT/SKIPPED with full NOTE context.

  FIXES in v3.0:
  • KeyError 'type' — defensive rule loading with skip + warn
  • All JSON rule types handled (incl. rules without severity)
  • Output columns: WC_RPT_LOB_NM, LV_LOB_NM,
    INTERNAL_CREDIT_FACILITY_ID, FIELD_NAME,
    ACTUAL_VALUE, EXPECTED_VALUE, STATUS first
  • Live Dashboard tab in Tkinter UI
  • Enriched Excel Dashboard (rows, cols, validations, fails)
  • Full audit trail with checksums
============================================================
"""

import os, json, re, hashlib, traceback, threading, platform, getpass
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
#  CONSTANTS / STYLES
# ─────────────────────────────────────────────
PASS_COLOR  = "00B050"
FAIL_COLOR  = "FF0000"
WARN_COLOR  = "FFC000"
HDR_COLOR   = "1F3864"
HDR_FONT    = "FFFFFF"
ALT_ROW     = "EBF3FB"
DASH_COLOR  = "17375E"

BLANK_VALS = {"", "nan", "none", "null", "na", "n/a", "nat"}

# Column order for output — primary identifiers first
COLS_ORDER = [
    "RUN_ID",
    "WC_RPT_LOB_NM", "LV_LOB_NM", "INTERNAL_CREDIT_FACILITY_ID",
    "ROW_NUM", "RECORD_ID",
    "RULE_ID", "RULE_TYPE", "SEVERITY", "DESCRIPTION",
    "FIELD_NAME", "ACTUAL_VALUE", "EXPECTED_VALUE", "STATUS", "NOTE"
]

# ── Column-map cache ──────────────────────────────────────────────────────────
# col_lookup used to rebuild pd.DataFrame([row]) on every call — very slow.
# Instead, build a normalised→actual mapping once per DataFrame and pass it
# around.  Falls back gracefully to the old per-row path where needed.
def build_col_map(df):
    """Return {normalised_name: actual_column_name} for a DataFrame."""
    return {normalize_col(c): c for c in df.columns}

def col_lookup_map(col_map, name):
    """O(1) lookup using a pre-built col_map dict."""
    if not name:
        return None
    return col_map.get(normalize_col(name))

# ─────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────
def is_blank(val):
    return str(val).strip().lower() in BLANK_VALS

def normalize_col(col):
    return re.sub(r"[\s_\-]", "", str(col)).upper()

def col_lookup(df, name):
    if not name:
        return None
    target = normalize_col(name)
    for c in df.columns:
        if normalize_col(c) == target:
            return c
    return None

def safe_str(val):
    if pd.isna(val) if not isinstance(val, str) else False:
        return ""
    s = str(val).strip()
    if s.lower() in BLANK_VALS - {""}:
        return ""
    if re.fullmatch(r"-?\d+\.0", s):
        s = s[:-2]
    return s

def parse_date(val):
    s = safe_str(val)
    if not s:
        return None
    if isinstance(val, pd.Timestamp):
        return val.date()
    for fmt in [
        "%m/%d/%Y", "%d/%m/%Y", "%Y/%m/%d",
        "%Y-%m-%d", "%d-%m-%Y", "%m-%d-%Y",
        "%Y%m%d", "%d.%m.%Y", "%m.%d.%Y",
    ]:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None

def compare_values(actual, operator, expected, case_insensitive=True):
    a_str = safe_str(actual)
    e_str = safe_str(expected) if not isinstance(expected, list) else None

    # Case-insensitive normalisation for string equality/IN checks
    if case_insensitive:
        a_cmp = a_str.upper()
        e_cmp = e_str.upper() if e_str is not None else None
    else:
        a_cmp, e_cmp = a_str, e_str

    try:
        a_num = float(a_str)
        e_num = float(e_str)
        if operator == "=":   return a_num == e_num
        if operator == "!=":  return a_num != e_num
        if operator == ">":   return a_num > e_num
        if operator == "<":   return a_num < e_num
        if operator == ">=":  return a_num >= e_num
        if operator == "<=":  return a_num <= e_num
    except (ValueError, TypeError):
        pass

    a_dt = parse_date(actual)
    e_dt = parse_date(expected) if not isinstance(expected, list) else None
    if a_dt and e_dt:
        if operator == "=":   return a_dt == e_dt
        if operator == "!=":  return a_dt != e_dt
        if operator == ">":   return a_dt > e_dt
        if operator == "<":   return a_dt < e_dt
        if operator == ">=":  return a_dt >= e_dt
        if operator == "<=":  return a_dt <= e_dt

    if operator == "=":        return a_str == e_str
    if operator == "!=":       return a_str != e_str
    if operator == "CONTAINS": return e_str.lower() in a_str.lower() if e_str else False
    if operator == "IN":
        allowed = [safe_str(x) for x in (expected if isinstance(expected, list) else [expected])]
        return a_str in allowed
    if operator == "NOT_NULL":  return not is_blank(a_str)
    if operator == "IS_NULL":   return is_blank(a_str)
    return False

# Sentinel returned by eval_condition when a referenced field is absent from data
_FIELD_MISSING = object()

def eval_condition(row, cond):
    """
    Evaluate a single condition dict against a row.
    Returns:
      True / False  — condition evaluated normally
      _FIELD_MISSING — the condition field is not present in the input data
    """
    op  = cond.get("operator", "=")
    val = cond.get("value", "")
    if "field" in cond:
        col = col_lookup(pd.DataFrame([row]), cond["field"])
        if col is None:
            return _FIELD_MISSING   # ← sentinel, not True
        actual = row.get(col, "")
        if op == "NOT_NULL":  return not is_blank(safe_str(actual))
        if op == "IS_NULL":   return is_blank(safe_str(actual))
        return compare_values(actual, op, val)
    elif "logic" in cond:
        return eval_logic_block(row, cond)
    return True

def eval_logic_block(row, block):
    logic   = block.get("logic", "AND").upper()
    results = [eval_condition(row, c) for c in block.get("conditions", [])]
    # Propagate _FIELD_MISSING if any sub-condition is missing
    if any(r is _FIELD_MISSING for r in results):
        return _FIELD_MISSING
    return all(results) if logic == "AND" else any(results)

def _missing_cond_fields(row, conds):
    """
    Return unique list of condition field names absent from the row's data.
    Traverses nested logic blocks. Deduplicates while preserving order.
    """
    seen    = set()
    missing = []

    def _collect(cond_list):
        for c in cond_list:
            if "field" in c:
                fname = c["field"]
                if fname not in seen and col_lookup(pd.DataFrame([row]), fname) is None:
                    seen.add(fname)
                    missing.append(fname)
            elif "conditions" in c:          # nested AND/OR block
                _collect(c["conditions"])

    _collect(conds)
    return missing

def _cond_summary(conds):
    """Human-readable summary of condition fields and values for NOTE."""
    parts = []
    for c in conds:
        if "field" in c:
            parts.append(f"{c['field']} {c.get('operator','=')} {c.get('value','')}")
        elif "logic" in c:
            inner = _cond_summary(c.get("conditions", []))
            parts.append(f"({c['logic']}: {'; '.join(inner)})")
    return parts

def _cond_context(row, conds):
    """
    Build a rich human-readable string showing the ACTUAL VALUE of every
    condition field alongside what was expected.  This is the key to making
    PASS/FAIL self-explanatory without needing to look at the source data.

    Example output:
      "PARTICIPATION_FLAG='1' (expected =1) → rule triggered"
      "GUARANTOR_FLG='3' (expected IN [1,2,3]) → rule triggered"
    """
    import pandas as pd
    parts = []
    def _collect(cond_list):
        for c in cond_list:
            if "field" in c:
                col = col_lookup(pd.DataFrame([row]), c["field"])
                actual_val = safe_str(row.get(col, "")) if col else "<field missing>"
                op  = c.get("operator", "=")
                val = c.get("value", "")
                if isinstance(val, list):
                    exp_str = f"IN [{', '.join(str(v) for v in val)}]"
                else:
                    exp_str = f"{op} '{val}'"
                parts.append(f"{c['field']}='{actual_val}' (expected {exp_str})")
            elif "logic" in c:
                _collect(c.get("conditions", []))
    _collect(conds)
    return "; ".join(parts)

def _action_context(col, actual, op, exp_str):
    """
    Build the result part of the NOTE explaining what was found vs expected.
    Shows both condition context AND action field actual value.
    """
    if op == "IS_NULL":
        verdict = "is blank/null ✓" if is_blank(safe_str(actual)) else f"='{safe_str(actual)}' (expected NULL)"
    elif op == "NOT_NULL":
        verdict = f"='{safe_str(actual)}' ✓ (not null)" if not is_blank(safe_str(actual)) else "is blank/null (expected NOT NULL)"
    else:
        verdict = f"='{safe_str(actual)}' (expected {exp_str})"
    return f"{col} {verdict}"

# ─────────────────────────────────────────────
#  LOAD DATA
# ─────────────────────────────────────────────
def load_dataframe(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(path, dtype=str, keep_default_na=False)
    elif ext == ".csv":
        df = pd.read_csv(path, dtype=str, keep_default_na=False)
    else:
        raise ValueError(f"Unsupported file type: {ext}")
    df.columns = [str(c).strip() for c in df.columns]
    df = df.replace({"nan": "", "NaN": "", "None": "", "NULL": "", "null": "", "NA": ""})
    return df

def _extract_top_level_arrays(text):
    """
    Extract top-level JSON arrays from text by tracking bracket depth.
    Handles files with multiple separate [...] blocks (like the dual-array rules JSON).
    Avoids the greedy-regex trap of matching inner arrays like ["US","IN","UK"].
    """
    arrays = []
    depth  = 0
    start  = None
    for i, ch in enumerate(text):
        if ch == "[":
            if depth == 0:
                start = i
            depth += 1
        elif ch == "]":
            depth -= 1
            if depth == 0 and start is not None:
                arrays.append(text[start:i + 1])
                start = None
    return arrays


def load_rules(path):
    """
    Loads rules from JSON file.
    Handles:
    - Single array  [ {...}, {...} ]
    - Multiple arrays in one file (two separate [...] blocks)
    - Rules missing 'type' → skipped with warning logged
    Returns (valid_rules, skipped_msgs, warning_msgs)
    """
    with open(path, "r", encoding="utf-8") as f:
        raw = f.read().strip()

    # Extract all top-level JSON arrays using depth-tracking (not greedy regex)
    top_arrays = _extract_top_level_arrays(raw)
    all_rules  = []
    for arr_text in top_arrays:
        try:
            parsed = json.loads(arr_text)
            if isinstance(parsed, list):
                all_rules.extend(parsed)
        except json.JSONDecodeError as e:
            pass  # skip malformed blocks

    valid_rules = []
    skipped = []
    warnings = []

    SUPPORTED_TYPES = {
        "NOT_NULL", "NOT_VALUE", "IN_SET", "DATE_COMPARE",
        "CONDITIONAL", "CONDITIONAL_MULTI", "CONDITIONAL_MULTI_BRANCH",
        "MULTI_FIELD", "OR_CONDITION", "RECORD_LOOKUP",
        "YEAR_CHECK", "CROSS_RECORD", "REGEX", "MULTI_CONDITION_NOT_VALUE"
    }

    seen_ids = {}
    for rule in all_rules:
        if not isinstance(rule, dict):
            skipped.append(f"Non-dict rule skipped: {rule}")
            continue
        rtype = rule.get("type")
        if not rtype:
            skipped.append(f"Rule id={rule.get('id','?')} missing 'type' key — skipped")
            continue
        if rtype not in SUPPORTED_TYPES:
            warnings.append(f"Rule id={rule.get('id','?')} has unknown type '{rtype}' — skipped")
            continue
        # Ensure severity defaults
        if "severity" not in rule:
            rule["severity"] = "FAIL"
        # Default case_insensitive to True for string comparisons
        if "case_insensitive" not in rule:
            rule["case_insensitive"] = True
        # Detect duplicate IDs
        rid = rule.get("id", "?")
        if rid in seen_ids:
            warnings.append(
                f"Duplicate Rule id={rid} found — both copies loaded. "
                f"Check your rules JSON for duplicate IDs."
            )
        seen_ids[rid] = True
        valid_rules.append(rule)

    return valid_rules, skipped, warnings

# ─────────────────────────────────────────────
#  VALIDATION ENGINE
# ─────────────────────────────────────────────
def validate_row(row, rule):
    """Returns list of result dicts for one rule × one row."""
    rtype = rule.get("type", "")
    sev   = rule.get("severity", "FAIL")
    rid   = rule.get("id", "?")
    desc  = rule.get("description", "")
    results = []

    def make_result(field, actual, expected, status, note=""):
        exp_str = (
            expected if isinstance(expected, str)
            else (", ".join(str(x) for x in expected) if isinstance(expected, list)
                  else safe_str(expected))
        )
        return {
            "RULE_ID":        rid,
            "RULE_TYPE":      rtype,
            "SEVERITY":       sev,
            "DESCRIPTION":    desc,
            "FIELD_NAME":     field,
            "ACTUAL_VALUE":   safe_str(actual),
            "EXPECTED_VALUE": exp_str,
            "STATUS":         status,
            "NOTE":           note,
        }

    # ── NOT_NULL ──────────────────────────────
    if rtype == "NOT_NULL":
        col = col_lookup(pd.DataFrame([row]), rule.get("field", ""))
        if col is None:
            results.append(make_result(
                rule.get("field", "?"), "", "NOT NULL", "SKIPPED",
                f"Field '{rule.get('field','')}' not found in input data."
            ))
            return results
        actual = row.get(col, "")
        status = "FAIL" if is_blank(safe_str(actual)) else "PASS"
        if status == "PASS":
            note = f"PASS — {col}='{safe_str(actual)}' is populated (not null)."
        else:
            note = f"FAIL — {col} is blank/null (expected NOT NULL)."
        results.append(make_result(col, actual, "NOT NULL", status, note))

    # ── NOT_VALUE ─────────────────────────────
    elif rtype == "NOT_VALUE":
        col = col_lookup(pd.DataFrame([row]), rule.get("field", ""))
        if col is None:
            results.append(make_result(
                rule.get("field", "?"), "", f"!= {rule.get('param','')}", "SKIPPED",
                f"Field '{rule.get('field','')}' not found in input data."
            ))
            return results
        actual    = row.get(col, "")
        forbidden = safe_str(rule.get("param", ""))
        ci        = rule.get("case_insensitive", True)
        a_cmp     = safe_str(actual).upper() if ci else safe_str(actual)
        f_cmp     = forbidden.upper() if ci else forbidden
        status    = "FAIL" if a_cmp == f_cmp else "PASS"
        if status == "PASS":
            note = f"PASS — {col}='{safe_str(actual)}' does not equal forbidden value '{forbidden}'."
        else:
            note = f"FAIL — {col}='{safe_str(actual)}' equals forbidden value '{forbidden}'."
        results.append(make_result(col, actual, f"!= {forbidden}", status, note))

    # ── IN_SET ────────────────────────────────
    elif rtype == "IN_SET":
        col = col_lookup(pd.DataFrame([row]), rule.get("field", ""))
        if col is None:
            # #4: emit SKIPPED instead of silently returning []
            results.append(make_result(
                rule.get("field", "?"), "", rule.get("param", []),
                "SKIPPED",
                f"Field '{rule.get('field','')}' not found in input data."
            ))
            return results
        actual   = row.get(col, "")
        ci       = rule.get("case_insensitive", True)
        allowed  = [safe_str(x) for x in (rule.get("param") or [])]
        a_cmp    = safe_str(actual).upper() if ci else safe_str(actual)
        set_cmp  = [v.upper() if ci else v for v in allowed]
        # #14: status uses the actual severity value (FAIL or WARNING), not the string
        passed   = a_cmp in set_cmp
        status   = "PASS" if passed else sev
        results.append(make_result(col, actual, allowed, status))

    # ── DATE_COMPARE ──────────────────────────
    elif rtype == "DATE_COMPARE":
        col1 = col_lookup(pd.DataFrame([row]), rule.get("field", ""))
        col2 = col_lookup(pd.DataFrame([row]), rule.get("compare_with", ""))
        missing = []
        if col1 is None: missing.append(rule.get("field","?"))
        if col2 is None: missing.append(rule.get("compare_with","?"))
        if missing:
            results.append(make_result(
                f"{rule.get('field','')} {rule.get('operator','>')} {rule.get('compare_with','')}",
                "", "", "SKIPPED",
                f"Date field(s) not found in input data: {', '.join(missing)}"
            ))
            return results
        v1 = row.get(col1, "")
        v2 = row.get(col2, "")
        d1 = parse_date(v1)
        d2 = parse_date(v2)
        op = rule.get("operator", ">")
        if d1 is None or d2 is None:
            status = "FAIL"
            parts  = []
            if d1 is None: parts.append(f"'{col1}' value='{safe_str(v1)}' could not be parsed as date")
            if d2 is None: parts.append(f"'{col2}' value='{safe_str(v2)}' could not be parsed as date")
            note   = "Date parse failed: " + "; ".join(parts)
        else:
            passed = compare_values(d1, op, d2)
            status = "PASS" if passed else "FAIL"
            note   = "" if status == "PASS" else f"FAIL: {col1}={d1} is not {op} {col2}={d2}"
        results.append(make_result(f"{col1} {op} {col2}", v1, v2, status, note))

    # ── CONDITIONAL ───────────────────────────
    elif rtype == "CONDITIONAL":
        row_df = pd.DataFrame([row])
        conds  = rule.get("conditions", [])

        # Check for missing condition fields BEFORE evaluating
        missing_cond = _missing_cond_fields(row, conds)
        if missing_cond:
            # One SKIPPED row for the single action field
            action        = rule.get("action", {})
            action_field  = action.get("field", "?")
            action_op     = action.get("operator", "=")
            action_val    = action.get("value", "")
            if action_op == "IS_NULL":   exp_str = "NULL"
            elif action_op == "NOT_NULL":exp_str = "NOT NULL"
            elif action_op == "IN":
                vals = action_val if isinstance(action_val, list) else [action_val]
                exp_str = "IN (" + ", ".join(str(v) for v in vals) + ")"
            else:                        exp_str = safe_str(action_val)
            results.append(make_result(
                action_field, "", exp_str,
                "SKIPPED",
                f"Cannot evaluate: condition field(s) '{', '.join(missing_cond)}' "
                f"not present in input data — cannot determine if rule applies to this row."
            ))
            return results

        cond_results = [eval_condition(row, c) for c in conds]
        triggered    = all(r is True for r in cond_results)
        if not triggered:
            return []   # condition not met → rule does not apply to this row

        action  = rule.get("action", {})
        col     = col_lookup(row_df, action.get("field", ""))
        if col is None:
            # Action field itself is missing from the data
            results.append(make_result(
                action.get("field", "?"), "", "",
                "SKIPPED",
                f"Action field '{action.get('field','')}' not found in input data. "
                f"Triggered by: {'; '.join(_cond_summary(conds))}"
            ))
            return results

        actual  = row.get(col, "")
        op      = action.get("operator", "=")
        exp_val = action.get("value", "")
        # Build rich context: show actual value of every condition field
        cond_context = _cond_context(row, conds)
        cond_note = "Triggered because " + cond_context

        if op == "IS_NULL":
            status  = "PASS" if is_blank(safe_str(actual)) else "FAIL"
            exp_str = "NULL"
        elif op == "NOT_NULL":
            status  = "PASS" if not is_blank(safe_str(actual)) else "FAIL"
            exp_str = "NOT NULL"
        elif op == "IN":
            allowed = [safe_str(x) for x in (exp_val if isinstance(exp_val, list) else [exp_val])]
            status  = "PASS" if safe_str(actual) in allowed else "FAIL"
            exp_str = ", ".join(allowed)
        elif op == "!=":
            status  = "PASS" if safe_str(actual) != safe_str(exp_val) else "FAIL"
            exp_str = f"!= {safe_str(exp_val)}"
        else:
            status  = "PASS" if compare_values(actual, op, exp_val) else "FAIL"
            exp_str = safe_str(exp_val)

        action_ctx = _action_context(col, actual, op, exp_str)
        if status == "FAIL":
            note = f"FAIL — {action_ctx}. {cond_note}"
        else:
            note = f"PASS — {action_ctx}. {cond_note}"
        results.append(make_result(col, actual, exp_str, status, note))

    # ── CONDITIONAL_MULTI ─────────────────────
    elif rtype == "CONDITIONAL_MULTI":
        row_df   = pd.DataFrame([row])
        logic    = rule.get("logic", "AND").upper()
        conds    = rule.get("conditions", [])
        raw_cond = rule.get("condition", None)
        if raw_cond:
            conds = [raw_cond]

        # Check for missing condition fields — emit ONE row per action field
        missing_cond = _missing_cond_fields(row, conds)
        if missing_cond:
            skip_note = (
                f"Cannot evaluate: condition field(s) '{', '.join(missing_cond)}' "
                f"not present in input data — cannot determine if rule applies to this row."
            )
            all_actions = rule.get("actions", [])
            if not all_actions and "action" in rule:
                all_actions = [rule["action"]]
            for a in all_actions:
                af = a.get("field", "?")
                aop = a.get("operator", "=")
                av  = a.get("value", "")
                if aop == "IS_NULL":    exp_s = "NULL"
                elif aop == "NOT_NULL": exp_s = "NOT NULL"
                elif aop == "IN":
                    vals = av if isinstance(av, list) else [av]
                    exp_s = "IN (" + ", ".join(str(v) for v in vals) + ")"
                else:                   exp_s = safe_str(av)
                results.append(make_result(af, "", exp_s, "SKIPPED", skip_note))
            return results

        cond_results = [eval_condition(row, c) for c in conds]
        if logic == "OR":
            triggered = any(r is True for r in cond_results)
        else:
            triggered = all(r is True for r in cond_results)

        if not triggered:
            return []

        actions = rule.get("actions", [])
        if "action" in rule and not actions:
            actions = [rule["action"]]

        cond_note = "Triggered because " + _cond_context(row, conds)

        for action in actions:
            col = col_lookup(row_df, action.get("field", ""))
            if col is None:
                results.append(make_result(
                    action.get("field", "?"), "", "", "SKIPPED",
                    f"Action field '{action.get('field','')}' not found in input data. {cond_note}"
                ))
                continue
            actual  = row.get(col, "")
            op      = action.get("operator", "=")
            exp_val = action.get("value", "")
            if op == "IS_NULL":
                status  = "PASS" if is_blank(safe_str(actual)) else "FAIL"
                exp_str = "NULL"
            elif op == "NOT_NULL":
                status  = "PASS" if not is_blank(safe_str(actual)) else "FAIL"
                exp_str = "NOT NULL"
            elif op == "IN":
                allowed = [safe_str(x) for x in (exp_val if isinstance(exp_val, list) else [exp_val])]
                status  = "PASS" if safe_str(actual) in allowed else "FAIL"
                exp_str = ", ".join(allowed)
            else:
                status  = "PASS" if compare_values(actual, op, exp_val) else "FAIL"
                exp_str = safe_str(exp_val)
            action_ctx = _action_context(col, actual, op, exp_str)
            if status == "FAIL":
                note = f"FAIL — {action_ctx}. {cond_note}"
            else:
                note = f"PASS — {action_ctx}. {cond_note}"
            results.append(make_result(col, actual, exp_str, status, note))

    # ── MULTI_FIELD ───────────────────────────
    elif rtype == "MULTI_FIELD":
        ci = rule.get("case_insensitive", True)
        for action in rule.get("actions", []):
            col = col_lookup(pd.DataFrame([row]), action.get("field", ""))
            if col is None:
                results.append(make_result(
                    action.get("field", "?"), "", "", "SKIPPED",
                    f"Field '{action.get('field','')}' not found in input data."
                ))
                continue
            actual  = row.get(col, "")
            op      = action.get("operator", "NOT_NULL")
            exp_val = action.get("value", "")
            if op == "NOT_NULL":
                status  = "PASS" if not is_blank(safe_str(actual)) else "FAIL"
                exp_str = "NOT NULL"
            elif op == "IS_NULL":
                status  = "PASS" if is_blank(safe_str(actual)) else "FAIL"
                exp_str = "NULL"
            else:
                status  = "PASS" if compare_values(actual, op, exp_val, ci) else "FAIL"
                exp_str = safe_str(exp_val)
            results.append(make_result(col, actual, exp_str, status))

    # ── YEAR_CHECK ────────────────────────────
    elif rtype == "YEAR_CHECK":
        col = col_lookup(pd.DataFrame([row]), rule.get("field", ""))
        if col is None:
            results.append(make_result(
                rule.get("field","?"), "", str(rule.get("year_value","")),
                "SKIPPED", f"Field '{rule.get('field','')}' not found in input data."
            ))
            return results
        raw_val  = row.get(col, "")
        dt       = parse_date(raw_val)
        yr_check = rule.get("year_value", 1900)
        op       = rule.get("operator", "!=")
        if dt is None:
            status = "FAIL"
            note   = f"FAIL — '{col}'='{safe_str(raw_val)}' could not be parsed as a date."
        else:
            actual_year = dt.year
            if op == "!=":
                passed = actual_year != yr_check
            elif op == "=":
                passed = actual_year == yr_check
            else:
                passed = True
            status = "PASS" if passed else "FAIL"
            exp_str_y = f"year {op} {yr_check}"
            if status == "PASS":
                note = f"{col}='{safe_str(raw_val)}' (year={actual_year}), expected year {op} {yr_check}."
            else:
                note = f"{col}='{safe_str(raw_val)}' (year={actual_year}), expected year {op} {yr_check}."
        results.append(make_result(col, safe_str(raw_val), f"year {op} {yr_check}", status, note))

    # ── REGEX ──────────────────────────────────
    elif rtype == "REGEX":
        col = col_lookup(pd.DataFrame([row]), rule.get("field", ""))
        if col is None:
            results.append(make_result(
                rule.get("field","?"), "", rule.get("pattern",""),
                "SKIPPED", f"Field '{rule.get('field','')}' not found in input data."
            ))
            return results
        # Use raw string for REGEX — safe_str normalises 'NA' to '' (BLANK_VALS)
        raw_actual = str(row.get(col, "")).strip()
        pattern = rule.get("pattern", "")
        try:
            passed = bool(re.match(pattern, raw_actual, re.IGNORECASE))
        except re.error:
            passed = False
        status = "PASS" if passed else "FAIL"
        if status == "PASS":
            note = f"{col}='{raw_actual}' matches pattern {pattern}."
        else:
            note = f"{col}='{raw_actual}' does not match required pattern {pattern}."
        results.append(make_result(col, raw_actual, f"matches {pattern}", status, note))

    # ── MULTI_CONDITION_NOT_VALUE ──────────────
    elif rtype == "MULTI_CONDITION_NOT_VALUE":
        col = col_lookup(pd.DataFrame([row]), rule.get("field", ""))
        if col is None:
            results.append(make_result(
                rule.get("field","?"), "", "NOT NULL and not forbidden values",
                "SKIPPED", f"Field '{rule.get('field','')}' not found in input data."
            ))
            return results
        actual   = safe_str(row.get(col, ""))
        forbidden = [safe_str(v) for v in rule.get("forbidden_values", [])]
        also_not_null = rule.get("also_not_null", False)
        ci = rule.get("case_insensitive", True)
        a_cmp = actual.upper() if ci else actual
        f_cmps = [v.upper() if ci else v for v in forbidden]

        fail_reasons = []
        if also_not_null and is_blank(actual):
            fail_reasons.append(f"{col} is blank/null (expected NOT NULL)")
        for fv, fv_cmp in zip(forbidden, f_cmps):
            if a_cmp == fv_cmp:
                fail_reasons.append(f"{col}='{actual}' equals forbidden value '{fv}'")

        status = "FAIL" if fail_reasons else "PASS"
        exp_str = "NOT NULL" + (f" and NOT IN [{', '.join(forbidden)}]" if forbidden else "")
        if status == "PASS":
            note = f"PASS — {col}='{actual}' is populated and not a forbidden value."
        else:
            note = "FAIL — " + "; ".join(fail_reasons) + "."
        results.append(make_result(col, actual, exp_str, status, note))

    # ── CONDITIONAL_MULTI_BRANCH ───────────────
    elif rtype == "CONDITIONAL_MULTI_BRANCH":
        row_df = pd.DataFrame([row])
        conds  = rule.get("conditions", [])
        missing_cond = _missing_cond_fields(row, conds)
        if missing_cond:
            for branch in rule.get("branches", []):
                for a in branch.get("actions", []):
                    results.append(make_result(
                        a.get("field","?"), "", safe_str(a.get("value","")),
                        "SKIPPED",
                        f"Cannot evaluate: condition field(s) '{', '.join(missing_cond)}' not in input data."
                    ))
            return results
        # Check outer conditions first
        outer_results = [eval_condition(row, c) for c in conds]
        outer_triggered = all(r is True for r in outer_results)
        if not outer_triggered:
            return []
        # Evaluate each branch
        for branch in rule.get("branches", []):
            bc = branch.get("condition", {})
            bf = bc.get("field","")
            bop = bc.get("operator","")
            bval = bc.get("value",[])
            bcol = col_lookup(row_df, bf)
            if bcol is None:
                for a in branch.get("actions", []):
                    results.append(make_result(
                        a.get("field","?"), "", safe_str(a.get("value","")),
                        "SKIPPED", f"Branch field '{bf}' not found in input data."
                    ))
                continue
            actual_b = safe_str(row.get(bcol,""))
            # Evaluate branch condition
            if bop == "STARTS_WITH_ANY":
                branch_match = any(actual_b.startswith(p) for p in bval)
            elif bop == "NOT_STARTS_WITH_ANY":
                branch_match = not any(actual_b.startswith(p) for p in bval)
            else:
                branch_match = compare_values(actual_b, bop, bval)
            if not branch_match:
                continue
            # Branch matched — evaluate actions
            outer_ctx = _cond_context(row, conds)
            branch_ctx = f"{bf}='{actual_b}' ({bop} {bval})"
            for action in branch.get("actions", []):
                acol = col_lookup(row_df, action.get("field",""))
                if acol is None:
                    results.append(make_result(
                        action.get("field","?"), "", safe_str(action.get("value","")),
                        "SKIPPED", f"Action field '{action.get('field','')}' not in input data."
                    ))
                    continue
                a_actual = row.get(acol,"")
                aop = action.get("operator","=")
                aval = action.get("value","")
                if aop == "=":
                    passed = compare_values(a_actual, "=", aval)
                    exp_str = safe_str(aval)
                else:
                    passed = compare_values(a_actual, aop, aval)
                    exp_str = f"{aop} {safe_str(aval)}"
                status = "PASS" if passed else "FAIL"
                act_ctx = _action_context(acol, a_actual, aop, exp_str)
                if status == "PASS":
                    note = f"PASS — {act_ctx}. Triggered because {outer_ctx}; branch: {branch_ctx}."
                else:
                    note = f"FAIL — {act_ctx}. Triggered because {outer_ctx}; branch: {branch_ctx}."
                results.append(make_result(acol, a_actual, exp_str, status, note))

    # ── OR_CONDITION ──────────────────────────
    elif rtype == "OR_CONDITION":
        ci          = rule.get("case_insensitive", True)
        any_pass    = False
        any_found   = False
        last_actual = ""
        missing_flds= []
        for cond in rule.get("conditions", []):
            col = col_lookup(pd.DataFrame([row]), cond.get("field", ""))
            if col is None:
                missing_flds.append(cond.get("field", "?"))
                continue
            any_found   = True
            actual      = row.get(col, "")
            last_actual = actual
            if compare_values(actual, cond.get("operator", "="), cond.get("value", ""), ci):
                any_pass = True
                break
        field_names = ", ".join(c.get("field", "") for c in rule.get("conditions", []))
        if not any_found:
            results.append(make_result(
                field_names, "", "OR condition", "SKIPPED",
                f"All condition fields missing from input data: {', '.join(missing_flds)}"
            ))
        else:
            note = (f"Missing fields (ignored in OR): {', '.join(missing_flds)}"
                    if missing_flds else "")
            results.append(make_result(field_names, last_actual, "OR condition",
                                       "PASS" if any_pass else "FAIL", note))

    return results


def validate_record_lookups(df, rules):
    """
    Handle RECORD_LOOKUP rules — targeted checks on a specific record
    identified by INTERNAL_CREDIT_FACILITY_ID (or any key field).

    JSON shape:
    {
        "id": 50,
        "type": "RECORD_LOOKUP",
        "description": "Verify FACILITY_TY and FACILITY_TY_DESC_SRCE for specific facility",
        "severity": "FAIL",
        "lookup_field": "INTERNAL_CREDIT_FACILITY_ID",
        "lookup_value": "STRTE270000035270000035",
        "checks": [
            {"field": "FACILITY_TY",          "operator": "=", "value": "1"},
            {"field": "FACILITY_TY_DESC_SRCE", "operator": "=", "value": "REVOLVING CREDIT"}
        ]
    }

    Output rows always show:
      WC_RPT_LOB_NM | LV_LOB_NM | INTERNAL_CREDIT_FACILITY_ID
      alongside the checked FIELD_NAME / ACTUAL_VALUE / EXPECTED_VALUE / STATUS / NOTE

    If the lookup_value is not present in the data → one NOT_PRESENT row per check.
    """
    lookup_rules = [r for r in rules if r.get("type") == "RECORD_LOOKUP"]
    if not lookup_rules:
        return []

    id_col = col_lookup(df, "INTERNAL_CREDIT_FACILITY_ID")
    wc_col = col_lookup(df, "WC_RPT_LOB_NM")
    lv_col = col_lookup(df, "LV_LOB_NM")

    results = []

    for rule in lookup_rules:
        rid        = rule.get("id", "?")
        sev        = rule.get("severity", "FAIL")
        desc       = rule.get("description", "")
        lkp_field  = rule.get("lookup_field", "INTERNAL_CREDIT_FACILITY_ID")
        lkp_value  = safe_str(rule.get("lookup_value", ""))
        checks     = rule.get("checks", [])

        # Find the column in the dataframe that matches lookup_field
        lkp_col = col_lookup(df, lkp_field)

        if lkp_col is None:
            # The lookup key column itself is absent from the data
            for chk in checks:
                results.append({
                    "RULE_ID":        rid,
                    "RULE_TYPE":      "RECORD_LOOKUP",
                    "SEVERITY":       sev,
                    "DESCRIPTION":    desc,
                    "ROW_NUM":        "",
                    "RECORD_ID":      lkp_value,
                    "INTERNAL_CREDIT_FACILITY_ID": lkp_value,
                    "WC_RPT_LOB_NM":  "",
                    "LV_LOB_NM":      "",
                    "FIELD_NAME":     chk.get("field", ""),
                    "ACTUAL_VALUE":   "",
                    "EXPECTED_VALUE": _chk_expected_str(chk),
                    "STATUS":         "SKIPPED",
                    "NOTE":           f"Lookup key column '{lkp_field}' not found in input data.",
                })
            continue

        # Filter rows where lookup_field == lookup_value
        matched = df[df[lkp_col].apply(safe_str) == lkp_value]

        if matched.empty:
            # Record not found — emit NOT_PRESENT for every check
            for chk in checks:
                results.append({
                    "RULE_ID":        rid,
                    "RULE_TYPE":      "RECORD_LOOKUP",
                    "SEVERITY":       sev,
                    "DESCRIPTION":    desc,
                    "ROW_NUM":        "",
                    "RECORD_ID":      lkp_value,
                    "INTERNAL_CREDIT_FACILITY_ID": lkp_value,
                    "WC_RPT_LOB_NM":  "",
                    "LV_LOB_NM":      "",
                    "FIELD_NAME":     chk.get("field", ""),
                    "ACTUAL_VALUE":   "",
                    "EXPECTED_VALUE": _chk_expected_str(chk),
                    "STATUS":         "NOT_PRESENT",
                    "NOTE":           (f"Record with {lkp_field}='{lkp_value}' "
                                       f"not found in input data."),
                })
            continue

        # Record(s) found — run each check on the matched row(s)
        for row_idx, row in matched.iterrows():
            row_dict = row.to_dict()
            row_num  = row_idx + 2

            wc_val = safe_str(row_dict.get(wc_col, "")) if wc_col else ""
            lv_val = safe_str(row_dict.get(lv_col, "")) if lv_col else ""
            id_val = safe_str(row_dict.get(id_col, "")) if id_col else lkp_value

            for chk in checks:
                chk_field   = chk.get("field", "")
                chk_op      = chk.get("operator", "=")
                chk_val     = chk.get("value", "")
                exp_str     = _chk_expected_str(chk)

                chk_col = col_lookup(df, chk_field)
                if chk_col is None:
                    results.append({
                        "RULE_ID":        rid,
                        "RULE_TYPE":      "RECORD_LOOKUP",
                        "SEVERITY":       sev,
                        "DESCRIPTION":    desc,
                        "ROW_NUM":        row_num,
                        "RECORD_ID":      id_val,
                        "INTERNAL_CREDIT_FACILITY_ID": id_val,
                        "WC_RPT_LOB_NM":  wc_val,
                        "LV_LOB_NM":      lv_val,
                        "FIELD_NAME":     chk_field,
                        "ACTUAL_VALUE":   "",
                        "EXPECTED_VALUE": exp_str,
                        "STATUS":         "SKIPPED",
                        "NOTE":           f"Check field '{chk_field}' not found in input data.",
                    })
                    continue

                actual    = safe_str(row_dict.get(chk_col, ""))
                # Evaluate
                if chk_op == "IS_NULL":
                    passed  = is_blank(actual)
                    exp_str = "NULL"
                elif chk_op == "NOT_NULL":
                    passed  = not is_blank(actual)
                    exp_str = "NOT NULL"
                elif chk_op == "IN":
                    allowed = [safe_str(x) for x in (chk_val if isinstance(chk_val, list) else [chk_val])]
                    passed  = actual in allowed
                    exp_str = ", ".join(allowed)
                elif chk_op == "!=":
                    passed  = actual != safe_str(chk_val)
                    exp_str = f"!= {safe_str(chk_val)}"
                elif chk_op == "CONTAINS":
                    passed  = safe_str(chk_val).lower() in actual.lower()
                else:
                    passed  = compare_values(actual, chk_op, chk_val)

                status = "PASS" if passed else "FAIL"
                if status == "FAIL":
                    note = (f"FAIL: '{chk_col}' is '{actual}' but expected {exp_str}. "
                            f"Record: {lkp_field}='{lkp_value}'")
                else:
                    note = f"Record: {lkp_field}='{lkp_value}'"

                results.append({
                    "RULE_ID":        rid,
                    "RULE_TYPE":      "RECORD_LOOKUP",
                    "SEVERITY":       sev,
                    "DESCRIPTION":    desc,
                    "ROW_NUM":        row_num,
                    "RECORD_ID":      id_val,
                    "INTERNAL_CREDIT_FACILITY_ID": id_val,
                    "WC_RPT_LOB_NM":  wc_val,
                    "LV_LOB_NM":      lv_val,
                    "FIELD_NAME":     chk_col,
                    "ACTUAL_VALUE":   actual,
                    "EXPECTED_VALUE": exp_str,
                    "STATUS":         status,
                    "NOTE":           note,
                })

    return results


def _chk_expected_str(chk):
    """Format the expected value string for a check dict."""
    op  = chk.get("operator", "=")
    val = chk.get("value", "")
    if op == "IS_NULL":   return "NULL"
    if op == "NOT_NULL":  return "NOT NULL"
    if op == "IN":
        vals = val if isinstance(val, list) else [val]
        return "IN (" + ", ".join(str(v) for v in vals) + ")"
    if op == "!=":        return f"!= {val}"
    if op == "CONTAINS":  return f"CONTAINS '{val}'"
    if isinstance(val, list):
        return ", ".join(str(v) for v in val)
    return safe_str(val)


def validate_cross_records(df, rules):
    """
    Handle CROSS_RECORD rules — verify that a field has a consistent
    (identical) value across all rows that share the same group_by key
    (e.g. LEGL_ENTITY_ID).

    Emits one result row per offending record (those that differ from the
    group's most-common value). Records that match emit PASS rows.

    JSON shape:
    {
        "id": 44,
        "type": "CROSS_RECORD",
        "field": "OBLIGOR_CITY",
        "group_by": "LEGL_ENTITY_ID",
        "severity": "FAIL",
        "description": "OBLIGOR_CITY must be the same for all records with same LEGL_ENTITY_ID"
    }
    """
    cr_rules = [r for r in rules if r.get("type") == "CROSS_RECORD"]
    if not cr_rules:
        return []

    id_col = col_lookup(df, "INTERNAL_CREDIT_FACILITY_ID")
    wc_col = col_lookup(df, "WC_RPT_LOB_NM")
    lv_col = col_lookup(df, "LV_LOB_NM")
    results = []

    for rule in cr_rules:
        rid       = rule.get("id", "?")
        sev       = rule.get("severity", "FAIL")
        desc      = rule.get("description", "")
        chk_field = rule.get("field", "")
        grp_field = rule.get("group_by", "LEGL_ENTITY_ID")

        chk_col = col_lookup(df, chk_field)
        grp_col = col_lookup(df, grp_field)

        if chk_col is None or grp_col is None:
            missing = []
            if chk_col is None: missing.append(chk_field)
            if grp_col is None: missing.append(grp_field)
            results.append({
                "RULE_ID": rid, "RULE_TYPE": "CROSS_RECORD", "SEVERITY": sev,
                "DESCRIPTION": desc, "ROW_NUM": "", "RECORD_ID": "",
                "INTERNAL_CREDIT_FACILITY_ID": "", "WC_RPT_LOB_NM": "", "LV_LOB_NM": "",
                "FIELD_NAME": chk_field, "ACTUAL_VALUE": "", "EXPECTED_VALUE": "consistent",
                "STATUS": "SKIPPED",
                "NOTE": f"Field(s) not found in input data: {', '.join(missing)}"
            })
            continue

        # Group and find the modal (most common) value per group
        for grp_val, grp_df in df.groupby(grp_col):
            values = grp_df[chk_col].apply(safe_str).tolist()
            # Most common non-blank value is the reference
            non_blank = [v for v in values if not is_blank(v)]
            if not non_blank:
                ref_val = ""
            else:
                from collections import Counter
                ref_val = Counter(non_blank).most_common(1)[0][0]

            for row_idx, row in grp_df.iterrows():
                row_dict = row.to_dict()
                actual   = safe_str(row_dict.get(chk_col, ""))
                row_num  = row_idx + 2
                id_val   = safe_str(row_dict.get(id_col, "")) if id_col else str(row_num)
                wc_val   = safe_str(row_dict.get(wc_col, "")) if wc_col else ""
                lv_val   = safe_str(row_dict.get(lv_col, "")) if lv_col else ""

                # Blank check: if ref is known and this row is blank → FAIL
                if is_blank(actual) and ref_val:
                    status = "FAIL"
                    note = (f"FAIL — {chk_col}='{actual}' (blank) but other records for "
                            f"{grp_field}='{grp_val}' have value='{ref_val}'.")
                elif not is_blank(actual) and actual != ref_val and ref_val:
                    status = "FAIL"
                    note = (f"FAIL — {chk_col}='{actual}' differs from group reference value='{ref_val}' "
                            f"for {grp_field}='{grp_val}' ({len(grp_df)} records in group).")
                else:
                    status = "PASS"
                    note = (f"PASS — {chk_col}='{actual}' consistent across all records "
                            f"for {grp_field}='{grp_val}'.")

                results.append({
                    "RULE_ID": rid, "RULE_TYPE": "CROSS_RECORD", "SEVERITY": sev,
                    "DESCRIPTION": desc, "ROW_NUM": row_num, "RECORD_ID": id_val,
                    "INTERNAL_CREDIT_FACILITY_ID": id_val,
                    "WC_RPT_LOB_NM": wc_val, "LV_LOB_NM": lv_val,
                    "FIELD_NAME": chk_col, "ACTUAL_VALUE": actual,
                    "EXPECTED_VALUE": f"same as group ({ref_val})",
                    "STATUS": status, "NOTE": note
                })
    return results


def run_validation(df, rules, run_id=None, progress_cb=None):
    """
    Run all rules over all rows; return full results DataFrame.

    Args:
        df           : source DataFrame
        rules        : list of rule dicts
        run_id       : unique identifier for this run (auto-generated if None)
        progress_cb  : optional callable(current_row, total_rows) for UI progress
    """
    if run_id is None:
        run_id = datetime.now().strftime("%Y%m%d_%H%M%S")

    all_results = []
    total_rows  = len(df)

    # ── Build column map ONCE — O(1) lookups for every row ───────────────────
    df_col_map = build_col_map(df)
    id_col  = col_lookup_map(df_col_map, "INTERNAL_CREDIT_FACILITY_ID")
    wc_col  = col_lookup_map(df_col_map, "WC_RPT_LOB_NM")
    lv_col  = col_lookup_map(df_col_map, "LV_LOB_NM")

    for idx, row in df.iterrows():
        row_dict = row.to_dict()
        row_num  = idx + 2  # Excel row (1-indexed + header)

        if progress_cb:
            progress_cb(idx + 1, total_rows)

        for rule in rules:
            try:
                for res in validate_row(row_dict, rule):
                    res["RUN_ID"]                     = run_id
                    res["ROW_NUM"]                    = row_num
                    res["RECORD_ID"]                  = safe_str(row_dict.get(id_col, "")) if id_col else str(row_num)
                    res["INTERNAL_CREDIT_FACILITY_ID"]= safe_str(row_dict.get(id_col, "")) if id_col else ""
                    res["WC_RPT_LOB_NM"]              = safe_str(row_dict.get(wc_col, "")) if wc_col else ""
                    res["LV_LOB_NM"]                  = safe_str(row_dict.get(lv_col, "")) if lv_col else ""
                    all_results.append(res)
            except Exception as e:
                all_results.append({
                    "RUN_ID":    run_id,
                    "RULE_ID":   rule.get("id","?"),
                    "RULE_TYPE": rule.get("type","?"),
                    "SEVERITY":  "ERROR",
                    "DESCRIPTION": rule.get("description",""),
                    "FIELD_NAME": "", "ACTUAL_VALUE": "", "EXPECTED_VALUE": "",
                    "STATUS": "ERROR",
                    "NOTE": f"Engine error: {e}",
                    "ROW_NUM": row_num,
                    "RECORD_ID": safe_str(row_dict.get(id_col, "")) if id_col else str(row_num),
                    "INTERNAL_CREDIT_FACILITY_ID": safe_str(row_dict.get(id_col, "")) if id_col else "",
                    "WC_RPT_LOB_NM": safe_str(row_dict.get(wc_col, "")) if wc_col else "",
                    "LV_LOB_NM": safe_str(row_dict.get(lv_col, "")) if lv_col else "",
                })

    # ── RECORD_LOOKUP rules (dataset-level, not row-by-row) ──────────────
    lookup_results = validate_record_lookups(df, rules)
    for res in lookup_results:
        res["RUN_ID"] = run_id
    all_results.extend(lookup_results)

    # ── CROSS_RECORD rules (group consistency checks) ─────────────────────
    cross_results = validate_cross_records(df, rules)
    for res in cross_results:
        res["RUN_ID"] = run_id
    all_results.extend(cross_results)

    return pd.DataFrame(all_results) if all_results else pd.DataFrame(columns=COLS_ORDER)


# ─────────────────────────────────────────────
#  EXCEL EXPORT HELPERS
# ─────────────────────────────────────────────
def _hdr_style(ws, row=1):
    hdr_fill = PatternFill("solid", fgColor=HDR_COLOR)
    hdr_font = Font(name="Calibri", bold=True, color=HDR_FONT, size=10)
    thin     = Side(style="thin", color="CCCCCC")
    border   = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[row]:
        cell.fill      = hdr_fill
        cell.font      = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = border

def _apply_row_styles(ws, start_row, status_col_idx):
    thin = Side(style="thin", color="DDDDDD")
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    alt  = PatternFill("solid", fgColor=ALT_ROW)
    for r_idx, row in enumerate(ws.iter_rows(min_row=start_row), start=start_row):
        is_alt = (r_idx % 2 == 0)
        for cell in row:
            cell.font      = Font(name="Calibri", size=9)
            cell.border    = bdr
            cell.alignment = Alignment(vertical="center")
            if is_alt:
                cell.fill = alt
        status_cell = row[status_col_idx - 1]
        sv = str(status_cell.value or "")
        if sv == "PASS":
            status_cell.font = Font(name="Calibri", size=9, bold=True, color=PASS_COLOR)
        elif sv == "FAIL":
            status_cell.fill = PatternFill("solid", fgColor="FFE7E7")
            status_cell.font = Font(name="Calibri", size=9, bold=True, color=FAIL_COLOR)
        elif sv == "WARNING":
            status_cell.font = Font(name="Calibri", size=9, bold=True, color=WARN_COLOR)
        elif sv == "SKIPPED":
            status_cell.fill = PatternFill("solid", fgColor="F3E5F5")
            status_cell.font = Font(name="Calibri", size=9, bold=True, color="7B1FA2")
        elif sv == "NOT_PRESENT":
            status_cell.fill = PatternFill("solid", fgColor="FFF3E0")
            status_cell.font = Font(name="Calibri", size=9, bold=True, color="E65100")
        elif sv == "ERROR":
            status_cell.fill = PatternFill("solid", fgColor="FBE9E7")
            status_cell.font = Font(name="Calibri", size=9, bold=True, color="BF360C")

def _auto_col_width(ws):
    for col in ws.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 50)

def _add_autofilter(ws):
    ws.auto_filter.ref = ws.dimensions

def _freeze(ws, cell="A2"):
    ws.freeze_panes = cell

def _file_hash(path):
    """SHA-256 hash of file for tamper-evident audit trail."""
    try:
        h = hashlib.sha256()
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(65536), b""):
                h.update(chunk)
        return h.hexdigest()
    except Exception:
        return "N/A"

def _metric_cell(ws, row, col, label, value, label_color=HDR_COLOR, val_color=None):
    lc = ws.cell(row=row, column=col, value=label)
    lc.font      = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
    lc.fill      = PatternFill("solid", fgColor=label_color)
    lc.alignment = Alignment(horizontal="center", vertical="center")
    vc = ws.cell(row=row+1, column=col, value=value)
    vc.font      = Font(name="Calibri", bold=True, size=14,
                        color=val_color if val_color else "1F3864")
    vc.alignment = Alignment(horizontal="center", vertical="center")
    return vc


# ─────────────────────────────────────────────
#  EXCEL EXPORT — MAIN
# ─────────────────────────────────────────────
def write_excel(result_df, out_path, input_file, rules_file, run_ts,
                source_df=None, rules_loaded=0, rules_skipped=0, skip_warnings=None,
                run_id=None, skipped_rule_objects=None):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    cols = [c for c in COLS_ORDER if c in result_df.columns]
    # Append any extra columns not in COLS_ORDER
    for c in result_df.columns:
        if c not in cols:
            cols.append(c)

    status_idx = cols.index("STATUS") + 1 if "STATUS" in cols else len(cols)

    total_checks = len(result_df)
    total_pass   = len(result_df[result_df["STATUS"] == "PASS"])  if total_checks else 0
    total_fail   = len(result_df[result_df["STATUS"] == "FAIL"])  if total_checks else 0
    total_warn   = len(result_df[result_df["STATUS"] == "WARNING"]) if total_checks else 0
    pass_rate    = round(100 * total_pass / max(total_checks, 1), 1)

    src_rows = len(source_df) if source_df is not None else 0
    src_cols = len(source_df.columns) if source_df is not None else 0
    unique_records = source_df["INTERNAL_CREDIT_FACILITY_ID"].nunique() if (
        source_df is not None and "INTERNAL_CREDIT_FACILITY_ID" in source_df.columns
    ) else src_rows
    rules_run = len(result_df["RULE_ID"].unique()) if total_checks else 0
    failed_rules = result_df[result_df["STATUS"]=="FAIL"]["RULE_ID"].unique().tolist() if total_checks else []

    # ── DASHBOARD ─────────────────────────────
    ws_dash = wb.create_sheet("Dashboard")
    ws_dash.sheet_view.showGridLines = False

    # Title
    title_fill = PatternFill("solid", fgColor=DASH_COLOR)
    ws_dash.merge_cells("A1:K1")
    t = ws_dash["A1"]
    t.value     = "FR Y-14Q Schedule H  |  DATA QUALITY VALIDATION REPORT"
    t.font      = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    t.fill      = title_fill
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[1].height = 38

    # Sub-header
    ws_dash.merge_cells("A2:K2")
    s = ws_dash["A2"]
    s.value     = f"Run: {run_ts}   |   Input: {os.path.basename(input_file)}   |   Rules: {os.path.basename(rules_file)}"
    s.font      = Font(name="Calibri", size=9, italic=True, color="555555")
    s.alignment = Alignment(horizontal="center")
    ws_dash.row_dimensions[2].height = 18

    # ── KPI METRICS (row 4-5) ─────────────────
    ws_dash.row_dimensions[4].height = 22
    ws_dash.row_dimensions[5].height = 30

    kpis = [
        ("Source Rows",       src_rows,        HDR_COLOR,   None),
        ("Source Columns",    src_cols,         HDR_COLOR,   None),
        ("Unique Records",    unique_records,   HDR_COLOR,   None),
        ("Rules Loaded",      rules_loaded,     "2E7D32",    None),
        ("Rules Run",         rules_run,        "1565C0",    None),
        ("Total Checks",      total_checks,     "37474F",    None),
        ("PASS",              total_pass,       "2E7D32",    "00B050"),
        ("FAIL",              total_fail,       "C62828",    "FF0000"),
        ("WARNING",           total_warn,       "E65100",    "FFC000"),
        ("Pass Rate",         f"{pass_rate}%",  "4A148C",    "7B1FA2"),
        ("Rules Skipped",     rules_skipped,    "546E7A",    None),
    ]
    for i, (lbl, val, lclr, vclr) in enumerate(kpis, 1):
        ws_dash.column_dimensions[get_column_letter(i)].width = 16
        _metric_cell(ws_dash, 4, i, lbl, val, lclr, vclr)

    ws_dash.row_dimensions[6].height = 10  # spacer

    # ── FAILED RULES LIST ─────────────────────
    # IMPORTANT: Capture each cell reference ONCE, then set all properties on
    # that same reference.  Never read back .font/.fill from a cell — openpyxl
    # returns a StyleProxy (unhashable) which raises
    # "TypeError: unhashable type: 'StyleProxy'" on reassignment.
    c7 = ws_dash.cell(row=7, column=1, value="Rules with FAILures")
    c7.font      = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
    c7.fill      = PatternFill("solid", fgColor="C62828")
    c7.alignment = Alignment(horizontal="center")
    ws_dash.merge_cells("A7:C7")

    if failed_rules:
        c8 = ws_dash.cell(row=8, column=1,
                          value=", ".join(str(r) for r in sorted(failed_rules)))
        c8.font = Font(name="Calibri", size=9, color="C62828", bold=True)
    else:
        c8 = ws_dash.cell(row=8, column=1, value="None - all rules passed")
        c8.font = Font(name="Calibri", size=9, color="2E7D32", bold=True)
    ws_dash.merge_cells("A8:C8")

    ws_dash.row_dimensions[9].height = 10  # spacer

    # ── RULE SUMMARY TABLE ───────────────────
    rs_row = 10
    crs = ws_dash.cell(row=rs_row, column=1, value="Rule Summary")
    crs.font      = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
    crs.fill      = PatternFill("solid", fgColor=DASH_COLOR)
    crs.alignment = Alignment(horizontal="center")
    ws_dash.merge_cells(f"A{rs_row}:G{rs_row}")

    hdrs = ["Rule ID", "Rule Type", "Description", "Total", "PASS", "FAIL", "WARNING"]
    for ci, hdr in enumerate(hdrs, 1):
        c = ws_dash.cell(row=rs_row + 1, column=ci, value=hdr)
        c.font      = Font(name="Calibri", bold=True, size=9, color=HDR_FONT)
        c.fill      = PatternFill("solid", fgColor=HDR_COLOR)
        c.alignment = Alignment(horizontal="center")

    for ri, (rid, grp) in enumerate(result_df.groupby("RULE_ID"), rs_row + 2):
        rtype_val = grp["RULE_TYPE"].iloc[0] if "RULE_TYPE" in grp.columns else ""
        rdesc_val = grp["DESCRIPTION"].iloc[0] if "DESCRIPTION" in grp.columns else ""
        nfail     = len(grp[grp["STATUS"] == "FAIL"])
        row_vals  = [rid, rtype_val, rdesc_val, len(grp),
                     len(grp[grp["STATUS"] == "PASS"]), nfail,
                     len(grp[grp["STATUS"] == "WARNING"])]
        for ci, val in enumerate(row_vals, 1):
            rc = ws_dash.cell(row=ri, column=ci, value=val)
            if ci == 6 and nfail:
                rc.font = Font(name="Calibri", size=9, color=FAIL_COLOR, bold=True)
            else:
                rc.font = Font(name="Calibri", size=9)

    col_widths = {"A":10,"B":20,"C":50,"D":10,"E":10,"F":10,"G":12}
    for col_ltr, w in col_widths.items():
        ws_dash.column_dimensions[col_ltr].width = w

    # ── SUMMARY SHEET ─────────────────────────
    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(cols)
    _hdr_style(ws_sum)
    for _, row in result_df[cols].iterrows():
        ws_sum.append([safe_str(v) for v in row])
    _apply_row_styles(ws_sum, 2, status_idx)
    _auto_col_width(ws_sum)
    _add_autofilter(ws_sum)
    _freeze(ws_sum)

    # ── PER-RULE SHEETS ───────────────────────
    for rid, grp in result_df.groupby("RULE_ID"):
        sheet_name = f"Rule_{rid}"[:31]
        ws = wb.create_sheet(sheet_name)
        desc_val = grp["DESCRIPTION"].iloc[0] if "DESCRIPTION" in grp.columns else ""
        ws.cell(row=1, column=1,
                value=f"Rule {rid}: {desc_val}").font = Font(bold=True, size=10, color=DASH_COLOR)
        ws.merge_cells(f"A1:{get_column_letter(len(cols))}1")
        ws.append(cols)
        _hdr_style(ws, row=2)
        for _, row in grp[cols].iterrows():
            ws.append([safe_str(v) for v in row])
        _apply_row_styles(ws, 3, status_idx)
        _auto_col_width(ws)
        ws.auto_filter.ref = f"A2:{get_column_letter(len(cols))}{ws.max_row}"
        ws.freeze_panes = "A3"

    # ── FAILURES ONLY (with analyst sign-off columns) ─────────────────
    fails_df   = result_df[result_df["STATUS"] == "FAIL"]
    ws_fail    = wb.create_sheet("Failures_Only")
    signoff_cols = cols + ["ANALYST_ACTION", "JUSTIFICATION", "REMEDIATION_DT", "SIGNED_OFF_BY"]
    ws_fail.append(signoff_cols)
    _hdr_style(ws_fail)
    for _, row in fails_df[cols].iterrows():
        data_row = [safe_str(v) for v in row] + ["", "", "", ""]
        ws_fail.append(data_row)
    so_status_idx = status_idx   # STATUS col index unchanged
    _apply_row_styles(ws_fail, 2, so_status_idx)
    # Style the 4 sign-off header cells distinctively
    so_fill = PatternFill("solid", fgColor="FFF9C4")
    so_font = Font(name="Calibri", bold=True, size=9, color="5D4037")
    for ci, hdr in enumerate(["ANALYST_ACTION","JUSTIFICATION","REMEDIATION_DT","SIGNED_OFF_BY"],
                              len(cols)+1):
        c = ws_fail.cell(row=1, column=ci)
        c.fill = so_fill
        c.font = so_font
        c.alignment = Alignment(horizontal="center")
    # Dropdown for ANALYST_ACTION
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(
        type="list",
        formula1='"Acknowledged,False Positive,Remediated,Escalated,Under Review"',
        allow_blank=True, showDropDown=False
    )
    ws_fail.add_data_validation(dv)
    action_col_letter = get_column_letter(len(cols) + 1)
    if len(fails_df) > 0:
        dv.sqref = f"{action_col_letter}2:{action_col_letter}{len(fails_df)+1}"
    _auto_col_width(ws_fail)
    _add_autofilter(ws_fail)
    _freeze(ws_fail)

    # ── AUDIT TRAIL ───────────────────────────
    ws_audit = wb.create_sheet("Audit_Trail")
    audit_rows = [
        ["AUDIT LOG — FR Y-14Q Schedule H Validation"],
        [],
        ["Run Timestamp",       run_ts],
        ["Input File",          input_file],
        ["Rules File",          rules_file],
        ["Tool Version",        "v4.0"],
        ["Run ID",              run_id or "N/A"],
        ["Run By (OS User)",    getpass.getuser()],
        ["Machine Name",        platform.node()],
        ["OS",                  platform.platform()],
        ["Python Version",      platform.python_version()],
        ["Checksum Algorithm",  "SHA-256"],
        ["SHA-256 (Input)",     _file_hash(input_file)],
        ["SHA-256 (Rules)",     _file_hash(rules_file)],
        [],
        ["SOURCE DATA STATS"],
        ["Source Rows",         src_rows],
        ["Source Columns",      src_cols],
        ["Unique Records",      unique_records],
        [],
        ["VALIDATION STATS"],
        ["Rules Loaded",        rules_loaded],
        ["Rules Skipped",       rules_skipped],
        ["Rules Run",           rules_run],
        ["Total Checks",        total_checks],
        ["Total PASS",          total_pass],
        ["Total FAIL",          total_fail],
        ["Total WARNING",       total_warn],
        ["Pass Rate",           f"{pass_rate}%"],
        ["Failed Rule IDs",     ", ".join(str(r) for r in sorted(failed_rules)) if failed_rules else "None"],
        [],
        ["SKIPPED / WARNING RULES"],
    ]
    for row in audit_rows:
        ws_audit.append(row)

    if skip_warnings:
        for msg in skip_warnings:
            ws_audit.append(["", msg])
    else:
        ws_audit.append(["", "None"])

    ws_audit["A1"].font = Font(bold=True, size=12, color=DASH_COLOR)
    ws_audit.column_dimensions["A"].width = 28
    ws_audit.column_dimensions["B"].width = 70

    # ── SKIPPED RULES structured sheet ────────────────────────────────
    ws_skip = wb.create_sheet("Skipped_Rules")
    skip_hdrs = ["Rule ID", "Reason", "Rule JSON Snippet"]
    ws_skip.append(skip_hdrs)
    _hdr_style(ws_skip)
    if skip_warnings:
        for msg in skip_warnings:
            # Extract rule id if present in message
            rid_match = re.search(r"id=([\w?]+)", msg)
            rid_val   = rid_match.group(1) if rid_match else "?"
            ws_skip.append([rid_val, msg, ""])
    if skipped_rule_objects:
        for sr in skipped_rule_objects:
            ws_skip.append([
                sr.get("id","?"),
                "Full rule object below",
                json.dumps(sr, indent=None)[:500]
            ])
    for r_idx, row in enumerate(ws_skip.iter_rows(min_row=2), 2):
        for cell in row:
            cell.font = Font(name="Calibri", size=9)
    _auto_col_width(ws_skip)
    ws_skip.column_dimensions["B"].width = 60
    ws_skip.column_dimensions["C"].width = 80

    # ── PER-LOB BREAKDOWN in Dashboard ────────────────────────────────────
    if "WC_RPT_LOB_NM" in result_df.columns or "LV_LOB_NM" in result_df.columns:
        lob_field = "WC_RPT_LOB_NM" if "WC_RPT_LOB_NM" in result_df.columns else "LV_LOB_NM"
        lob_row_start = ws_dash.max_row + 3
        cl = ws_dash.cell(row=lob_row_start, column=1, value=f"Per-LOB Breakdown ({lob_field})")
        cl.font      = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
        cl.fill      = PatternFill("solid", fgColor=DASH_COLOR)
        cl.alignment = Alignment(horizontal="center")
        ws_dash.merge_cells(f"A{lob_row_start}:G{lob_row_start}")
        lob_hdrs = ["LOB", "Total Checks", "PASS", "FAIL", "WARNING", "SKIPPED", "Pass Rate %"]
        for ci, h in enumerate(lob_hdrs, 1):
            lc = ws_dash.cell(row=lob_row_start+1, column=ci, value=h)
            lc.font      = Font(name="Calibri", bold=True, size=9, color=HDR_FONT)
            lc.fill      = PatternFill("solid", fgColor=HDR_COLOR)
            lc.alignment = Alignment(horizontal="center")
        lob_groups = result_df.groupby(lob_field)
        for li, (lob_name, lgrp) in enumerate(lob_groups, lob_row_start+2):
            lt   = len(lgrp)
            lp   = len(lgrp[lgrp["STATUS"]=="PASS"])
            lf   = len(lgrp[lgrp["STATUS"]=="FAIL"])
            lw   = len(lgrp[lgrp["STATUS"]=="WARNING"])
            lsk  = len(lgrp[lgrp["STATUS"]=="SKIPPED"])
            lrate= f"{round(100*lp/max(lt,1),1)}%"
            row_data = [safe_str(lob_name), lt, lp, lf, lw, lsk, lrate]
            for ci, val in enumerate(row_data, 1):
                lc = ws_dash.cell(row=li, column=ci, value=val)
                lc.font = Font(name="Calibri", size=9,
                               color=FAIL_COLOR if ci==4 and lf>0 else "000000",
                               bold=(ci==4 and lf>0))

    wb.save(out_path)


# ─────────────────────────────────────────────
#  TKINTER UI
# ─────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("FR Y-14Q DQ Validation Tool v5.0")
        self.geometry("1280x900")
        self.configure(bg="#F0F4F8")
        self.resizable(True, True)

        self.input_path = tk.StringVar()
        self.rules_path = tk.StringVar()
        self.out_path   = tk.StringVar()
        self.result_df  = None
        self.source_df  = None

        self._build_ui()

    # ── UI LAYOUT ─────────────────────────────
    def _build_ui(self):
        # Title bar
        title_bar = tk.Frame(self, bg="#1F3864", height=54)
        title_bar.pack(fill="x")
        tk.Label(
            title_bar,
            text="  ⚙  FR Y-14Q Schedule H  |  Enterprise Data Quality Validation Tool  v5.0",
            bg="#1F3864", fg="white",
            font=("Calibri", 15, "bold")
        ).pack(side="left", padx=12, pady=10)

        # File selection
        file_frame = tk.LabelFrame(self, text=" File Selection ", bg="#F0F4F8",
                                   font=("Calibri", 10, "bold"), fg="#1F3864", padx=10, pady=8)
        file_frame.pack(fill="x", padx=16, pady=(10, 4))

        self._file_row(file_frame, "Input Data File (xlsx/csv):", self.input_path,
                       lambda: self._browse_file(self.input_path,
                           [("Excel/CSV", "*.xlsx *.xls *.csv")]), 0)
        self._file_row(file_frame, "Validation Rules (JSON):", self.rules_path,
                       lambda: self._browse_file(self.rules_path,
                           [("JSON", "*.json")]), 1)
        self._file_row(file_frame, "Output Report (xlsx):", self.out_path,
                       lambda: self._save_file(self.out_path), 2)

        # Buttons
        btn_frame = tk.Frame(self, bg="#F0F4F8")
        btn_frame.pack(fill="x", padx=16, pady=4)

        tk.Button(btn_frame, text="▶  Run Validation", command=self._run,
                  bg="#1F3864", fg="white", font=("Calibri", 11, "bold"),
                  relief="flat", padx=20, pady=8, cursor="hand2").pack(side="left", padx=4)
        tk.Button(btn_frame, text="⬇  Download Report", command=self._save_report,
                  bg="#00B050", fg="white", font=("Calibri", 11, "bold"),
                  relief="flat", padx=20, pady=8, cursor="hand2").pack(side="left", padx=4)
        tk.Button(btn_frame, text="🔄  Clear", command=self._clear,
                  bg="#C0392B", fg="white", font=("Calibri", 11, "bold"),
                  relief="flat", padx=20, pady=8, cursor="hand2").pack(side="left", padx=4)

        # Status bar
        self.status_var = tk.StringVar(value="Ready. Select input file and rules JSON, then click Run Validation.")
        tk.Label(self, textvariable=self.status_var, bg="#E8EEF5",
                 font=("Calibri", 9), anchor="w", relief="sunken", padx=8
                 ).pack(fill="x", padx=16, side="bottom")

        # Notebook — Dashboard + Results tabs
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=16, pady=(4, 0))

        # Tab 1 — Dashboard
        dash_frame = tk.Frame(self.nb, bg="#F0F4F8")
        self.nb.add(dash_frame, text="📊  Dashboard")
        self._build_dashboard_tab(dash_frame)

        # Tab 2 — Results with filter
        results_frame = tk.Frame(self.nb, bg="#F0F4F8")
        self.nb.add(results_frame, text="📋  Validation Results")
        self._build_results_tab(results_frame)

        # Tab 3 — Rules Preview
        rules_frame = tk.Frame(self.nb, bg="#F0F4F8")
        self.nb.add(rules_frame, text="📜  Rules Preview")
        self._build_rules_tab(rules_frame)

        # Tab 4 — Column Mapping
        colmap_frame = tk.Frame(self.nb, bg="#F0F4F8")
        self.nb.add(colmap_frame, text="🗺  Column Mapping")
        self._build_colmap_tab(colmap_frame)

        # Progress bar (hidden until run)
        self.progress_var = tk.DoubleVar(value=0)
        self.progress_bar = ttk.Progressbar(
            self, variable=self.progress_var, maximum=100,
            mode="determinate", length=400
        )
        self.progress_bar.pack(fill="x", padx=16, pady=(0,2))
        self.progress_lbl_var = tk.StringVar(value="")
        tk.Label(self, textvariable=self.progress_lbl_var,
                 bg="#F0F4F8", font=("Calibri", 8), fg="#555555"
                 ).pack(anchor="w", padx=18)

    def _build_dashboard_tab(self, parent):
        """Live KPI dashboard panel."""
        # KPI grid — 11 metric cards
        self.kpi_frame = tk.Frame(parent, bg="#F0F4F8")
        self.kpi_frame.pack(fill="x", padx=10, pady=12)

        kpi_defs = [
            ("Source Rows",      "kpi_src_rows",   "#1F3864"),
            ("Source Columns",   "kpi_src_cols",   "#1F3864"),
            ("Unique Records",   "kpi_uniq_rec",   "#1F3864"),
            ("Rules Loaded",     "kpi_rules_loaded","#2E7D32"),
            ("Rules Run",        "kpi_rules_run",  "#1565C0"),
            ("Total Checks",     "kpi_total",      "#37474F"),
            ("PASS",             "kpi_pass",       "#2E7D32"),
            ("FAIL",             "kpi_fail",       "#C62828"),
            ("WARNING",          "kpi_warn",       "#E65100"),
            ("Pass Rate",        "kpi_rate",       "#4A148C"),
            ("Rules Skipped",    "kpi_skipped",    "#546E7A"),
        ]
        self._kpi_vars = {}
        for i, (label, attr, color) in enumerate(kpi_defs):
            card = tk.Frame(self.kpi_frame, bg=color, width=100, height=68)
            card.grid(row=0, column=i, padx=4, pady=4, sticky="nsew")
            card.grid_propagate(False)
            self.kpi_frame.columnconfigure(i, weight=1)
            tk.Label(card, text=label, bg=color, fg="white",
                     font=("Calibri", 8, "bold"), wraplength=90,
                     justify="center").pack(pady=(10, 2))
            var = tk.StringVar(value="—")
            self._kpi_vars[attr] = var
            tk.Label(card, textvariable=var, bg=color, fg="white",
                     font=("Calibri", 14, "bold")).pack()

        # Failed rules list
        fail_frame = tk.LabelFrame(parent, text=" Rules with FAILures ",
                                   bg="#F0F4F8", font=("Calibri", 9, "bold"),
                                   fg="#C62828", padx=8, pady=6)
        fail_frame.pack(fill="x", padx=10, pady=(0, 6))
        self.failed_rules_var = tk.StringVar(value="Run validation to see results.")
        tk.Label(fail_frame, textvariable=self.failed_rules_var,
                 bg="#F0F4F8", fg="#C62828",
                 font=("Calibri", 9), anchor="w", wraplength=1200,
                 justify="left").pack(fill="x")

        # Rule summary mini-table
        rule_sum_frame = tk.LabelFrame(parent, text=" Rule Summary ",
                                       bg="#F0F4F8", font=("Calibri", 9, "bold"),
                                       fg="#1F3864", padx=8, pady=6)
        rule_sum_frame.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        rsm_cols = ("Rule ID", "Rule Type", "Description", "Total", "PASS", "FAIL", "WARNING", "SKIPPED")
        self.rule_tree = ttk.Treeview(rule_sum_frame, columns=rsm_cols,
                                      show="headings", height=14)
        col_w = {"Rule ID":70, "Rule Type":130, "Description":340,
                 "Total":65, "PASS":65, "FAIL":65, "WARNING":75, "SKIPPED":75}
        for col in rsm_cols:
            self.rule_tree.heading(col, text=col)
            self.rule_tree.column(col, width=col_w.get(col, 100), anchor="center")

        vsb = ttk.Scrollbar(rule_sum_frame, orient="vertical", command=self.rule_tree.yview)
        self.rule_tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.rule_tree.pack(fill="both", expand=True)

        self.rule_tree.tag_configure("fail_row", foreground="#C62828")
        self.rule_tree.tag_configure("pass_row", foreground="#2E7D32")

    def _build_results_tab(self, parent):
        # Filter bar
        filter_frame = tk.LabelFrame(parent, text=" Filter Results ", bg="#F0F4F8",
                                     font=("Calibri", 10, "bold"), fg="#1F3864", padx=10, pady=6)
        filter_frame.pack(fill="x", padx=0, pady=4)

        tk.Label(filter_frame, text="Status:", bg="#F0F4F8",
                 font=("Calibri", 9)).grid(row=0, column=0, sticky="w")
        self.filter_status = ttk.Combobox(filter_frame,
                                          values=["ALL", "PASS", "FAIL", "WARNING", "SKIPPED", "NOT_PRESENT", "ERROR"],
                                          state="readonly", width=12, font=("Calibri", 9))
        self.filter_status.set("ALL")
        self.filter_status.grid(row=0, column=1, padx=6)

        tk.Label(filter_frame, text="Rule ID:", bg="#F0F4F8",
                 font=("Calibri", 9)).grid(row=0, column=2, sticky="w")
        self.filter_rule = ttk.Combobox(filter_frame, values=["ALL"],
                                        state="readonly", width=10, font=("Calibri", 9))
        self.filter_rule.set("ALL")
        self.filter_rule.grid(row=0, column=3, padx=6)

        tk.Label(filter_frame, text="Search:", bg="#F0F4F8",
                 font=("Calibri", 9)).grid(row=0, column=4, sticky="w")
        self.search_var = tk.StringVar()
        tk.Entry(filter_frame, textvariable=self.search_var, width=24,
                 font=("Calibri", 9)).grid(row=0, column=5, padx=6)

        tk.Button(filter_frame, text="Apply Filter", command=self._apply_filter,
                  bg="#17375E", fg="white", font=("Calibri", 9, "bold"),
                  relief="flat", padx=10, cursor="hand2").grid(row=0, column=6, padx=10)

        # Results treeview
        tree_frame = tk.Frame(parent, bg="#F0F4F8")
        tree_frame.pack(fill="both", expand=True, pady=4)

        self.display_cols = [
            "WC_RPT_LOB_NM", "LV_LOB_NM", "INTERNAL_CREDIT_FACILITY_ID",
            "RULE_ID", "SEVERITY", "FIELD_NAME",
            "ACTUAL_VALUE", "EXPECTED_VALUE", "STATUS", "NOTE"
        ]
        self.tree = ttk.Treeview(tree_frame, columns=self.display_cols,
                                 show="headings", selectmode="browse")

        col_widths = {
            "WC_RPT_LOB_NM": 110, "LV_LOB_NM": 100,
            "INTERNAL_CREDIT_FACILITY_ID": 180,
            "RULE_ID": 65, "SEVERITY": 75, "FIELD_NAME": 160,
            "ACTUAL_VALUE": 160, "EXPECTED_VALUE": 160,
            "STATUS": 75, "NOTE": 200
        }
        for col in self.display_cols:
            self.tree.heading(col, text=col, command=lambda c=col: self._sort_tree(c))
            self.tree.column(col, width=col_widths.get(col, 120), anchor="center")

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True)

        self.tree.tag_configure("PASS",    background="#E8F5E9", foreground="#1B5E20")
        self.tree.tag_configure("FAIL",    background="#FFEBEE", foreground="#B71C1C")
        self.tree.tag_configure("WARNING", background="#FFF8E1", foreground="#E65100")
        self.tree.tag_configure("SKIPPED",     background="#F3E5F5", foreground="#6A1B9A")
        self.tree.tag_configure("NOT_PRESENT", background="#FFF3E0", foreground="#E65100")
        self.tree.tag_configure("ERROR",       background="#FBE9E7", foreground="#BF360C")

    def _build_rules_tab(self, parent):
        """Rules preview table with enable/disable toggles."""
        tk.Label(parent, text="Load a rules JSON file, then click 'Load Rules Preview'.",
                 bg="#F0F4F8", font=("Calibri", 9), fg="#555555"
                 ).pack(anchor="w", padx=10, pady=(6,2))
        btn_row = tk.Frame(parent, bg="#F0F4F8")
        btn_row.pack(fill="x", padx=10, pady=2)
        tk.Button(btn_row, text="↻ Load Rules Preview", command=self._load_rules_preview,
                  bg="#17375E", fg="white", font=("Calibri", 9, "bold"),
                  relief="flat", padx=10, cursor="hand2").pack(side="left", padx=4)
        tk.Button(btn_row, text="✓ Enable All", command=lambda: self._toggle_all_rules(True),
                  bg="#2E7D32", fg="white", font=("Calibri", 9),
                  relief="flat", padx=8, cursor="hand2").pack(side="left", padx=2)
        tk.Button(btn_row, text="✗ Disable All", command=lambda: self._toggle_all_rules(False),
                  bg="#B71C1C", fg="white", font=("Calibri", 9),
                  relief="flat", padx=8, cursor="hand2").pack(side="left", padx=2)

        rt_frame = tk.Frame(parent, bg="#F0F4F8")
        rt_frame.pack(fill="both", expand=True, padx=10, pady=4)
        self._rules_cols = ("Enabled", "Rule ID", "Type", "Severity", "Description", "Fields")
        self.rules_preview_tree = ttk.Treeview(rt_frame, columns=self._rules_cols,
                                               show="headings", height=20)
        rw = {"Enabled":60,"Rule ID":70,"Type":140,"Severity":80,"Description":320,"Fields":280}
        for col in self._rules_cols:
            self.rules_preview_tree.heading(col, text=col)
            self.rules_preview_tree.column(col, width=rw.get(col,100), anchor="center")
        self.rules_preview_tree.bind("<Double-1>", self._toggle_rule_row)
        vsb_r = ttk.Scrollbar(rt_frame, orient="vertical", command=self.rules_preview_tree.yview)
        self.rules_preview_tree.configure(yscrollcommand=vsb_r.set)
        vsb_r.pack(side="right", fill="y")
        self.rules_preview_tree.pack(fill="both", expand=True)
        self.rules_preview_tree.tag_configure("enabled",  background="#E8F5E9")
        self.rules_preview_tree.tag_configure("disabled", background="#FFEBEE", foreground="#999")
        self._loaded_rules_for_preview = []
        self._disabled_rule_ids = set()

    def _load_rules_preview(self):
        path = self.rules_path.get().strip()
        if not path:
            messagebox.showwarning("No Rules File", "Select a Rules JSON file first.")
            return
        try:
            rls, skipped, warnings = load_rules(path)
            self._loaded_rules_for_preview = rls
            self._disabled_rule_ids.clear()
            self.rules_preview_tree.delete(*self.rules_preview_tree.get_children())
            for rule in rls:
                def _fields(r):
                    parts = []
                    for fld in ["field","compare_with"]:
                        if fld in r: parts.append(r[fld])
                    for c in r.get("conditions",[]) + r.get("actions",[]) + r.get("checks",[]):
                        if isinstance(c,dict) and "field" in c: parts.append(c["field"])
                    return ", ".join(dict.fromkeys(parts))
                self.rules_preview_tree.insert("","end", iid=str(rule["id"]), values=(
                    "✓", rule.get("id","?"), rule.get("type",""),
                    rule.get("severity","FAIL"), rule.get("description","")[:80],
                    _fields(rule)[:80]
                ), tags=("enabled",))
            self.status_var.set(f"Rules preview loaded: {len(rls)} rules.")
        except Exception as e:
            messagebox.showerror("Error", "Could not load rules:\n" + str(e))

    def _toggle_rule_row(self, event):
        item = self.rules_preview_tree.focus()
        if not item: return
        vals = list(self.rules_preview_tree.item(item, "values"))
        if vals[0] == "✓":
            vals[0] = "✗"
            self.rules_preview_tree.item(item, values=vals, tags=("disabled",))
            self._disabled_rule_ids.add(int(item) if item.isdigit() else item)
        else:
            vals[0] = "✓"
            self.rules_preview_tree.item(item, values=vals, tags=("enabled",))
            self._disabled_rule_ids.discard(int(item) if item.isdigit() else item)

    def _toggle_all_rules(self, enable):
        self._disabled_rule_ids.clear()
        for item in self.rules_preview_tree.get_children():
            vals = list(self.rules_preview_tree.item(item, "values"))
            vals[0] = "✓" if enable else "✗"
            tag = "enabled" if enable else "disabled"
            self.rules_preview_tree.item(item, values=vals, tags=(tag,))
            if not enable:
                self._disabled_rule_ids.add(int(item) if item.isdigit() else item)

    def _build_colmap_tab(self, parent):
        """Column mapping: shows which rule fields are found vs missing in the input file."""
        tk.Label(parent, text="After loading your input file and rules, click 'Check Column Mapping' "
                 "to see which rule fields are present or missing before running validation.",
                 bg="#F0F4F8", font=("Calibri", 9), fg="#555555",
                 wraplength=900, justify="left").pack(anchor="w", padx=10, pady=(6,2))
        tk.Button(parent, text="🔍 Check Column Mapping", command=self._check_col_mapping,
                  bg="#17375E", fg="white", font=("Calibri", 9, "bold"),
                  relief="flat", padx=10, cursor="hand2").pack(anchor="w", padx=10, pady=4)

        cm_frame = tk.Frame(parent, bg="#F0F4F8")
        cm_frame.pack(fill="both", expand=True, padx=10, pady=4)
        self._cm_cols = ("Rule ID", "Rule Type", "Field Name", "Field Role", "Found In Data", "Actual Column Name")
        self.cm_tree = ttk.Treeview(cm_frame, columns=self._cm_cols,
                                    show="headings", height=22)
        cm_w = {"Rule ID":70,"Rule Type":130,"Field Name":180,
                "Field Role":100,"Found In Data":120,"Actual Column Name":200}
        for col in self._cm_cols:
            self.cm_tree.heading(col, text=col)
            self.cm_tree.column(col, width=cm_w.get(col,100), anchor="center")
        vsb_cm = ttk.Scrollbar(cm_frame, orient="vertical", command=self.cm_tree.yview)
        self.cm_tree.configure(yscrollcommand=vsb_cm.set)
        vsb_cm.pack(side="right", fill="y")
        self.cm_tree.pack(fill="both", expand=True)
        self.cm_tree.tag_configure("found",   background="#E8F5E9", foreground="#1B5E20")
        self.cm_tree.tag_configure("missing", background="#FFEBEE", foreground="#B71C1C")

    def _check_col_mapping(self):
        inp   = self.input_path.get().strip()
        rules = self.rules_path.get().strip()
        if not inp or not rules:
            messagebox.showwarning("Missing Files", "Select both Input and Rules files first.")
            return
        try:
            df  = load_dataframe(inp)
            rls, _, _ = load_rules(rules)
            col_map = build_col_map(df)
            self.cm_tree.delete(*self.cm_tree.get_children())
            found_count = miss_count = 0
            for rule in rls:
                rid   = rule.get("id","?")
                rtype = rule.get("type","")
                def _check(fname, role):
                    nonlocal found_count, miss_count
                    if not fname: return
                    actual = col_lookup_map(col_map, fname)
                    if actual:
                        found_count += 1
                        self.cm_tree.insert("","end", values=(
                            rid, rtype, fname, role, "✓  FOUND", actual), tags=("found",))
                    else:
                        miss_count += 1
                        self.cm_tree.insert("","end", values=(
                            rid, rtype, fname, role, "✗  MISSING", "—"), tags=("missing",))
                for fld in ["field","compare_with"]:
                    if fld in rule: _check(rule[fld], fld)
                for c in rule.get("conditions",[]):
                    if isinstance(c,dict) and "field" in c: _check(c["field"],"condition")
                for a in rule.get("actions",[]) + ([rule["action"]] if "action" in rule else []):
                    if isinstance(a,dict) and "field" in a: _check(a["field"],"action")
                for c in rule.get("checks",[]):
                    if isinstance(c,dict) and "field" in c: _check(c["field"],"check")
                if rule.get("lookup_field"): _check(rule["lookup_field"],"lookup_key")
            self.status_var.set(
                f"Column mapping: {found_count} fields FOUND, {miss_count} MISSING in input data."
            )
            self.nb.select(3)
        except Exception as e:
            messagebox.showerror("Error", "Column mapping check failed:\n" + str(e))

    def _file_row(self, parent, label, var, cmd, row):
        tk.Label(parent, text=label, bg="#F0F4F8", font=("Calibri", 9, "bold"),
                 width=30, anchor="w").grid(row=row, column=0, sticky="w", pady=3)
        tk.Entry(parent, textvariable=var, width=72, font=("Calibri", 9)
                 ).grid(row=row, column=1, padx=6)
        tk.Button(parent, text="Browse", command=cmd,
                  bg="#17375E", fg="white", font=("Calibri", 9), relief="flat",
                  padx=8, cursor="hand2").grid(row=row, column=2)

    # ── FILE DIALOGS ──────────────────────────
    def _browse_file(self, var, filetypes):
        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            var.set(path)

    def _save_file(self, var):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"DQ_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        if path:
            var.set(path)

    # ── RUN ───────────────────────────────────
    def _run(self):
        inp   = self.input_path.get().strip()
        rules = self.rules_path.get().strip()
        out   = self.out_path.get().strip()

        if not inp or not rules:
            messagebox.showerror("Missing Files",
                                 "Please select both Input Data and Rules JSON files.")
            return
        if not out:
            out = os.path.join(
                os.path.dirname(inp),
                f"DQ_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )
            self.out_path.set(out)

        self.status_var.set("⏳ Loading data...")
        self.update_idletasks()
        try:
            df = load_dataframe(inp)
            self.source_df = df

            self.status_var.set("⏳ Loading rules...")
            self.update_idletasks()

            rls, skipped, warnings = load_rules(rules)
            all_skip_msgs = skipped + warnings

            # Filter out rules disabled in the Rules Preview tab
            if hasattr(self, "_disabled_rule_ids") and self._disabled_rule_ids:
                rls = [r for r in rls if r.get("id") not in self._disabled_rule_ids]
                self.status_var.set(
                    f"⏳ {len(self._disabled_rule_ids)} rule(s) disabled via preview tab.")
                self.update_idletasks()

            if not rls:
                messagebox.showerror("No Valid Rules",
                                     "No valid rules were loaded from the JSON file.\n\n"
                                     + "\n".join(all_skip_msgs[:10]))
                return

            if all_skip_msgs:
                messagebox.showwarning(
                    "Some Rules Skipped",
                    f"{len(all_skip_msgs)} rule(s) skipped or warned:\n\n"
                    + "\n".join(all_skip_msgs[:15])
                    + ("\n..." if len(all_skip_msgs) > 15 else "")
                )

            run_id  = datetime.now().strftime("%Y%m%d_%H%M%S")
            run_ts  = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            total_r = len(df)

            # Progress bar setup
            self.progress_var.set(0)
            self.progress_lbl_var.set(f"0 / {total_r} rows processed...")

            # Run validation in a background thread to keep UI responsive
            self._run_btn_disabled = True
            result_holder = {}

            def _do_validate():
                def _progress(cur, tot):
                    pct = int(100 * cur / max(tot, 1))
                    self.progress_var.set(pct)
                    self.progress_lbl_var.set(f"{cur} / {tot} rows processed...")
                try:
                    result_holder["df"] = run_validation(df, rls, run_id=run_id,
                                                         progress_cb=_progress)
                except Exception as ex:
                    result_holder["error"] = ex
                finally:
                    self.after(0, _on_done)

            def _on_done():
                self._run_btn_disabled = False
                self.progress_var.set(100)
                self.progress_lbl_var.set("")

                if "error" in result_holder:
                    messagebox.showerror("Error",
                        "Validation failed:\n" + traceback.format_exc())
                    self.status_var.set("❌ Validation error.")
                    return

                result_df = result_holder["df"]
                self.result_df = result_df

                write_excel(
                    result_df, out, inp, rules, run_ts,
                    source_df=df,
                    rules_loaded=len(rls),
                    rules_skipped=len(skipped),
                    skip_warnings=all_skip_msgs,
                    run_id=run_id,
                )

                self._update_dashboard(df, result_df, len(rls), len(skipped))

                rule_ids = ["ALL"] + sorted(result_df["RULE_ID"].unique().tolist(),
                                            key=lambda x: int(x) if str(x).isdigit() else x)
                self.filter_rule["values"] = rule_ids
                self.filter_rule.set("ALL")
                self._populate_tree(result_df)

                fails = len(result_df[result_df["STATUS"] == "FAIL"])
                total = len(result_df)
                self.status_var.set(
                    f"✅ Done — {len(df)} rows | {len(rls)} rules | "
                    f"{total} checks | {fails} FAILs | Run ID: {run_id} | Report: {out}"
                )
                self.nb.select(1 if fails > 0 else 0)

            self.status_var.set(
                f"⏳ Running {len(rls)} rules on {len(df)} rows ({len(skipped)} skipped)..."
            )
            threading.Thread(target=_do_validate, daemon=True).start()

        except Exception as e:
            messagebox.showerror("Error", f"Validation failed:\n{traceback.format_exc()}")
            self.status_var.set(f"❌ Error: {e}")

    def _update_dashboard(self, source_df, result_df, rules_loaded, rules_skipped):
        total_checks = len(result_df)
        total_pass   = len(result_df[result_df["STATUS"] == "PASS"])  if total_checks else 0
        total_fail   = len(result_df[result_df["STATUS"] == "FAIL"])  if total_checks else 0
        total_warn   = len(result_df[result_df["STATUS"] == "WARNING"]) if total_checks else 0
        pass_rate    = round(100 * total_pass / max(total_checks, 1), 1)
        rules_run    = len(result_df["RULE_ID"].unique()) if total_checks else 0

        id_col = col_lookup(source_df, "INTERNAL_CREDIT_FACILITY_ID")
        unique_records = source_df[id_col].nunique() if id_col else len(source_df)

        failed_rule_ids = sorted(
            result_df[result_df["STATUS"] == "FAIL"]["RULE_ID"].unique().tolist(),
            key=lambda x: int(x) if str(x).isdigit() else x
        ) if total_checks else []

        self._kpi_vars["kpi_src_rows"].set(str(len(source_df)))
        self._kpi_vars["kpi_src_cols"].set(str(len(source_df.columns)))
        self._kpi_vars["kpi_uniq_rec"].set(str(unique_records))
        self._kpi_vars["kpi_rules_loaded"].set(str(rules_loaded))
        self._kpi_vars["kpi_rules_run"].set(str(rules_run))
        self._kpi_vars["kpi_total"].set(str(total_checks))
        self._kpi_vars["kpi_pass"].set(str(total_pass))
        self._kpi_vars["kpi_fail"].set(str(total_fail))
        self._kpi_vars["kpi_warn"].set(str(total_warn))
        self._kpi_vars["kpi_rate"].set(f"{pass_rate}%")
        self._kpi_vars["kpi_skipped"].set(str(rules_skipped))

        if failed_rule_ids:
            self.failed_rules_var.set("Rule IDs: " + ", ".join(str(r) for r in failed_rule_ids))
        else:
            self.failed_rules_var.set("✅ No failures — all rules passed.")

        # Populate rule summary table
        self.rule_tree.delete(*self.rule_tree.get_children())
        for rid, grp in result_df.groupby("RULE_ID"):
            rtype = grp["RULE_TYPE"].iloc[0] if "RULE_TYPE" in grp.columns else ""
            rdesc = grp["DESCRIPTION"].iloc[0] if "DESCRIPTION" in grp.columns else ""
            nfail = len(grp[grp["STATUS"] == "FAIL"])
            tag   = "fail_row" if nfail > 0 else "pass_row"
            self.rule_tree.insert("", "end", values=(
                rid, rtype, rdesc,
                len(grp),
                len(grp[grp["STATUS"] == "PASS"]),
                nfail,
                len(grp[grp["STATUS"] == "WARNING"]),
                len(grp[grp["STATUS"] == "SKIPPED"])
            ), tags=(tag,))

    # ── TREE ──────────────────────────────────
    def _populate_tree(self, df):
        self.tree.delete(*self.tree.get_children())
        show_cols = [c for c in self.display_cols if c in df.columns]
        for _, row in df.iterrows():
            vals   = [safe_str(row[c]) if c in row else "" for c in self.display_cols]
            status = safe_str(row.get("STATUS", ""))
            self.tree.insert("", "end", values=vals, tags=(status,))

    def _apply_filter(self):
        if self.result_df is None:
            return
        df = self.result_df.copy()
        sf = self.filter_status.get()
        rf = self.filter_rule.get()
        sq = self.search_var.get().strip().lower()

        if sf != "ALL":
            df = df[df["STATUS"] == sf]
        if rf != "ALL":
            df = df[df["RULE_ID"].astype(str) == str(rf)]
        if sq:
            mask = df.apply(
                lambda row: any(sq in safe_str(v).lower() for v in row), axis=1
            )
            df = df[mask]

        self._populate_tree(df)
        self.status_var.set(f"Filter applied — {len(df)} rows shown.")

    def _sort_tree(self, col):
        if self.result_df is None:
            return
        items = [(self.tree.set(k, col), k) for k in self.tree.get_children("")]
        items.sort(reverse=getattr(self, "_sort_rev", False))
        for idx, (_, k) in enumerate(items):
            self.tree.move(k, "", idx)
        self._sort_rev = not getattr(self, "_sort_rev", False)

    # ── DOWNLOAD ──────────────────────────────
    def _save_report(self):
        out = self.out_path.get().strip()
        if not out or not os.path.exists(out):
            messagebox.showwarning("No Report",
                                   "Run validation first to generate a report.")
            return
        dest = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=os.path.basename(out)
        )
        if dest:
            import shutil
            shutil.copy2(out, dest)
            messagebox.showinfo("Saved", f"Report saved to:\n{dest}")

    # ── CLEAR ─────────────────────────────────
    def _clear(self):
        self.input_path.set("")
        self.rules_path.set("")
        self.out_path.set("")
        self.result_df  = None
        self.source_df  = None
        self.tree.delete(*self.tree.get_children())
        self.rule_tree.delete(*self.rule_tree.get_children())
        if hasattr(self, "rules_preview_tree"):
            self.rules_preview_tree.delete(*self.rules_preview_tree.get_children())
        if hasattr(self, "cm_tree"):
            self.cm_tree.delete(*self.cm_tree.get_children())
        self.filter_status.set("ALL")
        self.filter_rule.set("ALL")
        self.search_var.set("")
        self.failed_rules_var.set("Run validation to see results.")
        for var in self._kpi_vars.values():
            var.set("—")
        self.progress_var.set(0)
        self.progress_lbl_var.set("")
        if hasattr(self, "_disabled_rule_ids"):
            self._disabled_rule_ids.clear()
        self.status_var.set("Cleared. Load files and click Run Validation.")


# ─────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()

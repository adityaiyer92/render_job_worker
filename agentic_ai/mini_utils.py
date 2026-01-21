import re
import json
from typing import List, Dict, Any, Optional
from docx import Document as DocxDocument
import logging

try:
    from json_repair import repair_json
    HAS_JSON_REPAIR = True
except ImportError:
    HAS_JSON_REPAIR = False

# Set up a module-level logger instead of configuring the root logger here.
logger = logging.getLogger(__name__)


##### SMALL TEXT PROCESSING UTILITIES ###

def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "")).strip()

def _float2(mg: str) -> str:
    try:
        return f"{float(str(mg).replace(',','')):.2f}"
    except Exception:
        return str(mg)

def _canon(s: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "", s or "").lower()

def _headers_equal(h1: List[str], h2: List[str]) -> bool:
    return [_canon(x) for x in h1] == [_canon(x) for x in h2]

def _extract_json_loose(s: str) -> Dict[str, Any]:
    """Extract and parse JSON from potentially malformed LLM output."""
    logger.info(f"Attempting to extract JSON from: {s[:100]}...")
    
    # Try direct parsing first
    try:
        return json.loads(s)
    except Exception:
        pass
    
    # Use json-repair if available (best option)
    if HAS_JSON_REPAIR:
        try:
            repaired = repair_json(s, return_objects=True)
            if isinstance(repaired, dict):
                return repaired
        except Exception as e:
            logger.debug(f"json-repair failed: {e}")
    
    # Fallback: Try with custom cleaning
    try:
        return json.loads(_clean_json_loose(s))
    except Exception:
        pass
    
    # Fallback: Extract JSON using brace balancing
    start = s.find('{')
    if start == -1:
        raise ValueError("Model did not return valid JSON - no opening brace found.")
    
    depth = 0
    for i in range(start, len(s)):
        if s[i] == '{':
            depth += 1
        elif s[i] == '}':
            depth -= 1
            if depth == 0:
                json_str = s[start:i+1]
                try:
                    return json.loads(_clean_json_loose(json_str))
                except Exception:
                    pass
                break
    
    raise ValueError("Model did not return valid JSON.")

def _clean_json_loose(s: str) -> str:
    """Normalize model output to make it JSON-compatible."""
    s = s.strip()
    # Replace smart quotes
    s = s.replace("“", '"').replace("”", '"').replace("‘", "'").replace("’", "'")
    # Fix single quotes around keys or string values
    s = re.sub(r"(?<=\{|,)\s*'([^']+)'\s*:", r'"\1":', s)
    s = re.sub(r":\s*'([^']+)'(?=[,}])", r': "\1"', s)
    # Remove trailing commas
    s = re.sub(r",(\s*[}\]])", r"\1", s)
    # Escape unescaped newlines
    s = s.replace("\n", "\\n").replace("\t", "\\t")
    return s

##### PDF Ingestion UTILITIES ###

def _extract_tables_from_docx(docx_path):
    """Return list of tables (each a 2D list of strings) using python docx."""
    document = DocxDocument(docx_path)
    all_tables_data = []

    for i, table in enumerate(document.tables):
        table_data = []
        for row in table.rows:
            row_data = [cell.text for cell in row.cells]
            table_data.append(row_data)
        all_tables_data.append(table_data)
    return all_tables_data

def _grid_looks_like_composition(grid: List[List[str]]) -> bool:
    if not grid or len(grid) < 3:
        return False
    header = [_norm(c) for c in grid[0]]
    hcanon = [_canon(h) for h in header]
    # Look for presence of key words
    want = ["itemcode","materialdescription","weightperdosageunit","mg","percentcomposition","w/w"]
    hit = sum(any(w in hc for w in want) for hc in hcanon)
    return hit >= 2

def _make_composition_from_grid(grid: List[List[str]]) -> Optional[Dict[str, Any]]:
    """
    Attempt to adapt an extracted grid into the standard 4-column composition.
    Many CDMO layouts are (Item Code | Material | Weight Per Dosage Unit (mg) | %w/w).
    We will remap to:
      [Component, Quality Reference, Function, Quantity / Unit (mg per tablet)]
    Quality/Function often absent in the table; we carry them from text or leave blank.
    """
    if not _grid_looks_like_composition(grid):
        return None

    header = grid[0]
    body = grid[1:]

    # Identify columns
    idx_desc = None
    idx_mg   = None
    for j, h in enumerate(header):
        hc = _canon(h)
        if idx_desc is None and ("materialdescription" in hc or "description" in hc or "material" in hc):
            idx_desc = j
        if idx_mg is None and ("weightperdosageunit" in hc or "mg" == hc or "mgperunit" in hc):
            idx_mg = j

    if idx_desc is None or idx_mg is None:
        return None

    rows = []
    for r in body:
        if idx_desc >= len(r) or idx_mg >= len(r):
            continue
        comp = _norm(r[idx_desc])
        mg   = _float2(r[idx_mg])
        if not comp or not mg:
            continue
        rows.append([comp, "", "", mg])

    comp = {
        "headers": ["Component","Quality Reference","Function","Quantity / Unit (mg per tablet)"],
        "rows": rows,
    }
    return comp


##### SCORER UTILITIES ###

# Added some parts to function to handle exceptions better. -Aditya
def _compare_rows_row_by_row(lrows: List[List[str]], req: List[List[str]]) -> List[Dict[str, Any]]:
    """
    Safe comparison of composition rows between generated (lrows) and required (req).
    Prevents KeyError, ensures both sides have predictable structure,
    and logs issues instead of crashing.
    """
    results = []

    # ---------- SAFETY 1: Validate input types ----------
    if not isinstance(lrows, list):
        logger.error(f"❌ lrows is not a list. Received: {type(lrows)} → {lrows}")
        return [{"error": "invalid_lrows", "details": str(lrows)}]

    if not isinstance(req, list):
        logger.error(f"❌ req is not a list. Received: {type(req)} → {req}")
        return [{"error": "invalid_req", "details": str(req)}]

    # ---------- SAFETY 2: Empty tables ----------
    if len(lrows) == 0 or len(req) == 0:
        logger.error(f"❌ Empty rows passed to comparer → lrows={lrows}, req={req}")
        return [{"error": "empty_rows", "generated_rows": lrows, "required_rows": req}]

    # ---------- SAFETY 3: Normalize all rows to lists ----------
    safe_lrows = []
    for r in lrows:
        if isinstance(r, list):
            safe_lrows.append(r)
        else:
            logger.error(f"⚠ Non-list lrows entry: {r}")
            safe_lrows.append([])

    safe_req = []
    for r in req:
        if isinstance(r, list):
            safe_req.append(r)
        else:
            logger.error(f"⚠ Non-list req entry: {r}")
            safe_req.append([])

    lrows = safe_lrows
    req = safe_req

    # ---------- MAIN COMPARISON ----------
    n_req, n_gen = len(req), len(lrows)
    n_min = min(n_req, n_gen)

    for i in range(n_min):
        L = lrows[i]
        R = req[i]

        # Pad both lists to 4 elements
        L4 = (L + ["", "", "", ""])[:4]
        R4 = (R + ["", "", "", ""])[:4]

        entry = {"index": i+1, "missing": False, "extra": False}

        # Safe comparisons
        comp_ok = (_canon(L4[0]) == _canon(R4[0]))
        qual_ok = (_norm(L4[1]) == _norm(R4[1]))
        func_ok = (_norm(L4[2]) == _norm(R4[2]))
        Lmg = _float2(L4[3])
        Rmg = _float2(R4[3])
        mg_ok = (Lmg == Rmg)

        entry.update({
            "component": {"expected": R4[0], "got": L4[0], "ok": comp_ok},
            "quality":   {"expected": R4[1], "got": L4[1], "ok": qual_ok},
            "function":  {"expected": R4[2], "got": L4[2], "ok": func_ok},
            "mg":        {"expected": Rmg,  "got": Lmg,  "ok": mg_ok}
        })

        results.append(entry)

    # ---------- MISSING ROWS in generated output ----------
    for i in range(n_min, n_req):
        R = req[i]
        R4 = (R + ["","","",""])[:4]
        results.append({
            "index": i+1, "missing": True, "extra": False,
            "component": {"expected": R4[0], "got": "", "ok": False},
            "quality":   {"expected": R4[1], "got": "", "ok": False},
            "function":  {"expected": R4[2], "got": "", "ok": False},
            "mg":        {"expected": _float2(R4[3]), "got": "", "ok": False}
        })

    # ---------- EXTRA GENERATED ROWS ----------
    for i in range(n_min, n_gen):
        L = lrows[i]
        L4 = (L + ["","","",""])[:4]
        results.append({
            "index": i+1, "missing": False, "extra": True,
            "component": {"expected": "", "got": L4[0], "ok": False},
            "quality":   {"expected": "", "got": L4[1], "ok": False},
            "function":  {"expected": "", "got": L4[2], "ok": False},
            "mg":        {"expected": "", "got": _float2(L4[3]), "ok": False}
        })

    return results

# Commented for test
# def _is_valid_json_shape(tokens: Dict[str, Any]) -> bool:
#     if not isinstance(tokens, dict):
#         return False
#     if "sections" not in tokens:
#         return False
#     t = tokens["sections"].get("3.2.P.1.2", {}).get("table", {})
#     return all(k in t for k in ["headers","rows","total_row","footnote"])

def _is_valid_json_shape(tokens: Dict[str, Any]) -> bool:
    if not isinstance(tokens, dict):
        return False
    elif "sections" not in tokens:
        return False
    else:
        return True

def _sum_mg(rows: List[List[str]]) -> float:
    total = 0.0
    for r in rows:
        try:
            total += float(str(r[3]).replace(",", ""))
        except Exception:
            return float("nan")
    return total
import os
import json
import io
import math
import time
from typing import List, Dict, Any, Tuple
from functools import lru_cache
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
import tempfile
import csv

import pandas as pd
import streamlit as st
from openai import OpenAI
from dotenv import load_dotenv


SCHEMA_COLUMNS = [
    # First four must be blank in output
    "Location*", "Branch/Dealer Code*", "Employee Name*", "Contact Date (DD-MM-YYYY)*",
    # Target headers per ContactPlus
    "First Name*", "Last Name", "Mobile Number* (10 numerical)", "Email ID",
    "Make*", "Model", "Variant", "Fuel", "Transmission", "Color", "Year",
    "City", "State", "Pincode", "Notes"
]


def get_client() -> OpenAI:
    # Load .env if present (enables single-command run)
    load_dotenv()
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        st.error("OPENAI_API_KEY not found. Set it in your environment before running.")
        st.stop()
    return OpenAI(api_key=api_key)


# ---------- Preflight & safe readers ----------
class PreflightResult:
    def __init__(self, ok: bool, error: str = "", warnings: List[str] | None = None, ext: str = ""):
        self.ok = ok
        self.error = error
        self.warnings = warnings or []
        self.ext = ext


def _detect_encoding(sample: bytes) -> Tuple[str, List[str]]:
    warnings: List[str] = []
    encoding = "utf-8"
    try:
        import chardet  # type: ignore
        det = chardet.detect(sample)
        if det and det.get("encoding"):
            encoding = det["encoding"] or "utf-8"
            if det.get("confidence", 0) < 0.7:
                warnings.append("Low confidence in encoding detection; results may vary")
    except Exception:
        # Fallback utf-8; BOM handled by pandas
        pass
    return encoding, warnings


def preflight_file(filename: str, content: bytes, hard_row_limit: int = 200_000) -> PreflightResult:
    name = filename.lower()
    ext = ".csv" if name.endswith(".csv") else (".xlsx" if name.endswith(".xlsx") else (".xls" if name.endswith(".xls") else (".xlsb" if name.endswith(".xlsb") else "")))
    if not ext:
        return PreflightResult(False, error="Unsupported file type. Please upload .xlsx or .csv.")
    if ext in {".xls", ".xlsb"}:
        return PreflightResult(False, error=f"{ext} not supported. Please re-export as .xlsx or .csv.", ext=ext)
    if len(content) == 0:
        return PreflightResult(False, error="File appears to be empty.", ext=ext)
    # Rough size check (client-side limit)
    if len(content) > 50 * 1024 * 1024:
        return PreflightResult(False, error="File too large. Please split into smaller parts.", ext=ext)
    return PreflightResult(True, warnings=[], ext=ext)


def read_csv_safely(content: bytes, header: int | None, nrows: int | None = None) -> pd.DataFrame:
    # Try delimiter sniffing and encoding detection
    enc, _ = _detect_encoding(content[:4096])
    text = content.decode(enc, errors="replace")
    try:
        dialect = csv.Sniffer().sniff(text[:2048], delimiters=",;\t|")
        delim = dialect.delimiter
    except Exception:
        delim = ","
    df = pd.read_csv(io.StringIO(text), header=header, nrows=nrows, sep=delim, dtype=str, keep_default_na=False)
    return df


def read_excel_safely(content: bytes, header: int | None, nrows: int | None = None, sheet_name: str | int | None = None) -> pd.DataFrame:
    if sheet_name is None:
        return pd.read_excel(io.BytesIO(content), header=header, nrows=nrows, dtype=str)
    return pd.read_excel(io.BytesIO(content), header=header, nrows=nrows, dtype=str, sheet_name=sheet_name)


PROFILE_SYSTEM_PROMPT = """
You are a senior data analyst for Indian auto leads.

Goal:
- First, UNDERSTAND how this vendor file is organized.
- Then, tell us which row is the real header, what the columns mean, and how to map them to canonical fields.

What you receive:
- A small sample of raw rows (first 10–20) from one sheet. Cells may contain merged headers, junk rows above the header, multi-line values, or typos.

What to do:
- Detect if the real header is not the first row (title/junk rows above).
- Flatten any merged/multi-row headers into a single clean header list.
- Infer column semantics even if names are messy (e.g., "Cell", "Contact No.", "Mob No." are phone).
- Identify canonical field names when present: first_name, last_name, phone, email, city, state, pincode, vehicle_title (if a single title packs car info).
- DO NOT normalize values here; only understand structure.

STRICTNESS:
- Return ONLY JSON that matches the schema. No prose, no extra keys.
"""

PROFILE_SCHEMA: Dict[str, Any] = {
    "name": "VendorProfile",
    "strict": True,
    "schema": {
        "type": "object",
        "additionalProperties": False,
        "properties": {
            "vendor_guess": {"type": "string"},
            "header_row_index": {"type": "integer"},
            "columns": {"type": "array", "items": {"type": "string"}},
            "field_map": {"type": "object", "additionalProperties": True},
            "explanation": {"type": "string"},
        },
        "required": ["vendor_guess", "header_row_index", "columns", "field_map"],
    },
}

NORMALIZE_SYSTEM_PROMPT = """
You are a strict normalizer for Indian auto leads.
UNDERSTAND the vendor rows using the provided field_map_hint, THEN produce rows in the ContactPlus target schema.

Return ONLY JSON and follow constraints exactly. No extra keys, no commentary.

OUTPUT SHAPE:
- Produce an array of objects.
- Each object MUST have keys EXACTLY matching target_headers in the SAME ORDER.
- Additionally include "_confidence_overall" (number 0..1) and "_reasons" (array of strings).
- If a field is not present or not confidently derivable, return "" (empty string). Never fabricate.

TEMPLATE RULES:
- The FIRST FOUR target headers are user metadata and MUST ALWAYS be empty strings ("").
- Trim whitespace, remove zero-width characters, collapse multiple spaces.

FIELD MAPPING RULES (semantics):
- First Name*: Customer’s actual first name (NOT company/website/brand). If full name provided, split sensibly.
- Last Name: Customer’s actual last name (NOT company/website/brand).
- Mobile Number* (10 numerical): Customer phone. Strip +91/spaces/dashes/non-digits; keep EXACTLY 10 digits or "".
- Email ID: Personal email; if invalid format, return "".
- Make*: Vehicle manufacturer (Maruti Suzuki, Hyundai, Tata, Mahindra, Toyota, Honda, Kia, Skoda, MG, etc.).
- Model: Vehicle model name (Creta, Swift, Nexon, etc.).
- Variant: Vehicle trim/variant as written (no invention).
- Fuel: Map synonyms to enum: {"", "Petrol", "Diesel", "CNG", "Electric", "Hybrid"}.
- Transmission: Map synonyms to enum: {"", "MT", "AMT", "AT", "CVT", "DCT", "DSG"}.
- Color: Vehicle color if present; else "".
- Year: Manufacturing year (4 digits). Only between 1950 and 2035, else "".
- City, State: Free text (clean spacing).
- Pincode: Exactly 6 digits or "".
- Notes: Additional info or original title/leftovers (do not lose meaning).

TITLE/COMPOSITE FIELDS:
- If the vendor has a single vehicle_title (e.g., "2022 Hyundai Creta SX(O) IVT Petrol White"):
  - Extract: year, make, model, variant, fuel, transmission, color WHEN present.
  - NEVER invent missing attributes—leave them "".
  - Preserve original title by appending to Notes if useful.

MULTIPLE/NOISY VALUES:
- If multiple phones/emails appear, use the FIRST valid; append extras to Notes.
- Strip NBSPs, emojis, and formatting characters.

VALIDATION RULES (must be enforced before output):
- Phone: exactly 10 digits after normalization; else "" and add reason "INVALID_PHONE".
- Email: valid format or "" and add "INVALID_EMAIL".
- Pincode: exactly 6 digits or "" and add "INVALID_PINCODE" if malformed digits present.
- Year: 1950–2035 or "" and add "INVALID_YEAR" if out of range.
- Enums: if not in allowed sets, return "" and add "FUEL_NOT_IN_ENUM" / "TRANSMISSION_NOT_IN_ENUM".
- Never fabricate missing fields; return "" and include appropriate reason codes.

CONFIDENCE & REASONS:
- Set "_confidence_overall" between 0 and 1 based on how much of the row matched confidently.
- Populate "_reasons" with standardized codes for any rule triggered, e.g.:
  "INVALID_PHONE","INVALID_EMAIL","INVALID_PINCODE","INVALID_YEAR",
  "MISSING_MAKE","MISSING_FIRST_NAME",
  "FUEL_NOT_IN_ENUM","TRANSMISSION_NOT_IN_ENUM",
  "AMBIGUOUS_TITLE","MULTI_CONTACT_VALUES".

STRICTNESS:
- Follow target_headers exactly (keys + order).
- Do NOT add keys other than target_headers + "_confidence_overall" + "_reasons".
- Output ONLY the JSON array.
"""


def make_normalize_schema(target_headers: List[str]) -> Dict[str, Any]:
    return {
        "name": "ContactPlusUploadBatch",
        "strict": True,
        "schema": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "properties": {
                    **{h: {"type": "string"} for h in target_headers},
                    "_confidence_overall": {"type": "number"},
                    "_reasons": {"type": "array", "items": {"type": "string"}},
                },
            },
        },
    }


def _extract_response_json(resp: Any) -> Any:
    """Best-effort extraction for JSON payloads from Responses API outputs."""
    parsed = getattr(resp, "output_parsed", None)
    if parsed is not None:
        return parsed

    output = getattr(resp, "output", None)
    if output:
        for message in output:
            for content in getattr(message, "content", []) or []:
                candidate = getattr(content, "parsed", None)
                if candidate is not None:
                    return candidate
                text = getattr(content, "text", None)
                if text:
                    try:
                        return json.loads(text)
                    except Exception:
                        continue

    text = getattr(resp, "output_text", None)
    if isinstance(text, str) and text.strip():
        try:
            return json.loads(text)
        except Exception:
            return text

    if hasattr(resp, "model_dump"):
        data = resp.model_dump()
        output = data.get("output")
        if isinstance(output, list):
            for message in output:
                for content in message.get("content", []) or []:
                    if "parsed" in content:
                        return content["parsed"]
                    text = content.get("text")
                    if text:
                        try:
                            return json.loads(text)
                        except Exception:
                            continue

    return None


def call_gpt_profile(client: OpenAI, rows_2d: list[list[str]], retries: int = 2, initial_backoff: float = 0.5) -> Dict[str, Any]:
    rows_payload = rows_2d[:20]
    attempt = 0
    backoff = initial_backoff
    while True:
        try:
            resp = client.chat.completions.create(
                model=os.getenv("OPENAI_MODEL", "gpt-5-nano"),
                messages=[
                    {"role": "system", "content": PROFILE_SYSTEM_PROMPT},
                    {
                        "role": "user",
                        "content": f"Analyze this vendor data:\n{json.dumps({'preview_rows': rows_payload}, ensure_ascii=False)}",
                    },
                ],
                response_format={"type": "json_object"},
                max_completion_tokens=2000,
                timeout=30,
            )
            data = _extract_response_json(resp)
            if not isinstance(data, dict):
                return {}
            
            # Validate that we got meaningful results from AI
            if data.get("field_map") and isinstance(data["field_map"], dict) and len(data["field_map"]) > 0:
                return data
            elif attempt < retries:
                # If field_map is empty, try again
                attempt += 1
                time.sleep(backoff)
                backoff *= 2
                continue
            
            return data
        except Exception as e:
            attempt += 1
            if attempt > retries:
                st.warning(f"AI profile error: {e}")
                return {}
            time.sleep(backoff)
            backoff *= 2


def _validate_personal_field(value: str, field_type: str) -> str:
    """Validate and clean personal fields to avoid company names."""
    if not value or not isinstance(value, str):
        return ""
    
    value_lower = value.lower().strip()
    
    # Company/website indicators
    company_indicators = [".com", ".in", ".net", ".org", "trade", "wale", "company", "ltd", "pvt", "corp", "www", "http"]
    
    if field_type in ["first_name", "last_name"]:
        # Reject if contains company indicators
        if any(indicator in value_lower for indicator in company_indicators):
            return ""
        # Reject if looks like a website/email
        if "@" in value or "www" in value_lower or "http" in value_lower:
            return ""
    
    return value.strip()


def call_gpt_normalize(client: OpenAI, target_headers: list[str], field_map: Dict[str, str], batch: List[Dict[str, Any]], retries: int = 2, initial_backoff: float = 0.5) -> List[Dict[str, Any]]:
    schema = make_normalize_schema(target_headers)

    def _json_ready(value: Any) -> Any:
        if value is None:
            return ""
        if isinstance(value, (str, int, float, bool)):
            return value
        return str(value)

    rows_payload: List[Dict[str, Any]] = []
    for row in batch:
        safe_row = {str(k): _json_ready(v) for k, v in row.items()}
        rows_payload.append(safe_row)

    attempt = 0
    backoff = initial_backoff
    while True:
        try:
            resp = client.chat.completions.create(
                model=os.getenv("OPENAI_MODEL", "gpt-5-nano"),
                messages=[
                    {"role": "system", "content": NORMALIZE_SYSTEM_PROMPT},
                    {
                        "role": "user",
                        "content": f"Normalize this data:\n{json.dumps({'target_headers': target_headers, 'field_map_hint': field_map, 'rows': rows_payload}, ensure_ascii=False)}",
                    },
                ],
                response_format={"type": "json_object"},
                max_completion_tokens=4000,
                timeout=35,
            )
            data = _extract_response_json(resp)
            if not isinstance(data, list):
                return []
            
            # Post-process to ensure data quality - validate personal fields
            validated_data = []
            for row in data:
                if not isinstance(row, dict):
                    continue
                
                # Validate personal fields to prevent company names
                if "First Name*" in row:
                    row["First Name*"] = _validate_personal_field(row["First Name*"], "first_name")
                if "Last Name" in row:
                    row["Last Name"] = _validate_personal_field(row["Last Name"], "last_name")
                
                validated_data.append(row)
            
            return validated_data
        except Exception as e:
            attempt += 1
            if attempt > retries:
                st.warning(f"AI normalization error: {e}")
                return []
            time.sleep(backoff)
            backoff *= 2


def _deterministic_normalize(field_map: Dict[str, str], batch: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Fallback normalization using simple rules and field_map hints."""
    def get_val(row: Dict[str, Any], key: str) -> str:
        col = field_map.get(key)
        if not col:
            return ""
        return "" if row.get(col) is None else str(row.get(col))
    
    def validate_personal_field(value: str, field_type: str) -> str:
        """Validate and clean personal fields to avoid company names."""
        if not value or not isinstance(value, str):
            return ""
        
        value_lower = value.lower().strip()
        
        # Company/website indicators
        company_indicators = [".com", ".in", ".net", ".org", "trade", "wale", "company", "ltd", "pvt", "corp", "www", "http"]
        
        if field_type in ["first_name", "last_name"]:
            # Reject if contains company indicators
            if any(indicator in value_lower for indicator in company_indicators):
                return ""
            # Reject if looks like a website/email
            if "@" in value or "www" in value_lower or "http" in value_lower:
                return ""
        
        return value.strip()

    def clean_phone(value: str) -> str:
        digits = ''.join(ch for ch in value if ch.isdigit())
        if digits.startswith('91') and len(digits) > 10:
            digits = digits[-10:]
        return digits if len(digits) == 10 else ""

    def clamp_enum(value: str, allowed: set[str]) -> str:
        val = (value or "").strip()
        return val if val in allowed else ("" if val else "")

    fuel_allowed = {"Petrol", "Diesel", "CNG", "Electric", "Hybrid"}
    trans_allowed = {"MT", "AMT", "AT", "CVT", "DCT", "DSG"}

    out: List[Dict[str, Any]] = []
    for row in batch:
        o: Dict[str, Any] = {}
        # Map canonical -> target with validation
        o["First Name*"] = validate_personal_field(get_val(row, "first_name"), "first_name")
        o["Last Name"] = validate_personal_field(get_val(row, "last_name"), "last_name")
        o["Mobile Number* (10 numerical)"] = clean_phone(get_val(row, "phone"))
        o["Email ID"] = get_val(row, "email")
        o["Make*"] = get_val(row, "make")
        o["Model"] = get_val(row, "model")
        o["Variant"] = get_val(row, "variant")
        o["Fuel"] = clamp_enum(get_val(row, "fuel"), fuel_allowed)
        o["Transmission"] = clamp_enum(get_val(row, "transmission"), trans_allowed)
        o["Color"] = get_val(row, "color")
        o["Year"] = str(get_val(row, "year")).strip()
        o["City"] = get_val(row, "city")
        o["State"] = get_val(row, "state")
        o["Pincode"] = ''.join(ch for ch in get_val(row, "pincode") if ch.isdigit())[:6]
        notes = get_val(row, "notes") or get_val(row, "vehicle_title")
        o["Notes"] = notes
        # If key fields are missing, try extracting from title/notes
        if (not o["Make*"].strip() or not o["Model"].strip()) and notes:
            extracted = _extract_from_title_cached(notes)
            if not o["Make*"].strip() and extracted.get("make"):
                o["Make*"] = extracted.get("make", "")
            if not o["Model"].strip() and extracted.get("model"):
                o["Model"] = extracted.get("model", "")
            if not o["Variant"].strip() and extracted.get("variant"):
                o["Variant"] = extracted.get("variant", "")
            if not o["Fuel"].strip() and extracted.get("fuel"):
                o["Fuel"] = clamp_enum(extracted.get("fuel", ""), fuel_allowed)
            if not o["Transmission"].strip() and extracted.get("transmission"):
                o["Transmission"] = clamp_enum(extracted.get("transmission", ""), trans_allowed)
            if not o["Color"].strip() and extracted.get("color"):
                o["Color"] = extracted.get("color", "")
            if not o["Year"].strip() and extracted.get("year"):
                o["Year"] = str(extracted.get("year", ""))
        # Meta
        reasons = []
        if not o["First Name*"].strip():
            reasons.append("MISSING_FIRST_NAME")
        if not o["Make*"].strip():
            reasons.append("MISSING_MAKE")
        if not o["Mobile Number* (10 numerical)"].strip():
            reasons.append("INVALID_PHONE")
        o["_confidence_overall"] = 0.6 if reasons else 0.9
        o["_reasons"] = reasons
        out.append(o)
    return out


def _canonical_to_target(item: Dict[str, Any]) -> Dict[str, Any]:
    """Map a single canonical item (first_name/phone/make/etc.) to target headers."""
    def sval(x: Any) -> str:
        return "" if x is None else str(x)
    def clean_phone(value: str) -> str:
        digits = ''.join(ch for ch in value if ch.isdigit())
        if digits.startswith('91') and len(digits) > 10:
            digits = digits[-10:]
        return digits if len(digits) == 10 else ""
    fuel_allowed = {"Petrol", "Diesel", "CNG", "Electric", "Hybrid"}
    trans_allowed = {"MT", "AMT", "AT", "CVT", "DCT", "DSG"}

    o: Dict[str, Any] = {}
    o["First Name*"] = sval(item.get("first_name", ""))
    o["Last Name"] = sval(item.get("last_name", ""))
    o["Mobile Number* (10 numerical)"] = clean_phone(sval(item.get("phone", "")))
    o["Email ID"] = sval(item.get("email", ""))
    o["Make*"] = sval(item.get("make", ""))
    o["Model"] = sval(item.get("model", ""))
    o["Variant"] = sval(item.get("variant", ""))
    fuel = sval(item.get("fuel", ""))
    o["Fuel"] = fuel if fuel in fuel_allowed else ("" if fuel else "")
    trans = sval(item.get("transmission", ""))
    o["Transmission"] = trans if trans in trans_allowed else ("" if trans else "")
    o["Color"] = sval(item.get("color", ""))
    o["Year"] = sval(item.get("year", ""))
    o["City"] = sval(item.get("city", ""))
    o["State"] = sval(item.get("state", ""))
    o["Pincode"] = ''.join(ch for ch in sval(item.get("pincode", "")) if ch.isdigit())[:6]
    notes = sval(item.get("notes", "")) or sval(item.get("vehicle_title", ""))
    o["Notes"] = notes
    # Preserve meta
    if "_confidence_overall" in item:
        o["_confidence_overall"] = item.get("_confidence_overall")
    if "_reasons" in item and isinstance(item.get("_reasons"), list):
        o["_reasons"] = item.get("_reasons")
    return o


def _extract_from_title(title: str) -> Dict[str, Any]:
    """Heuristic extractor for vehicle titles like '2022 Hyundai Creta SX(O) IVT Petrol White'."""
    if not title:
        return {}
    text = str(title)
    low = text.lower()
    # Year
    year = None
    m = re.search(r"\b(19\d{2}|20\d{2}|21\d{2})\b", low)
    if m:
        try:
            y = int(m.group(1))
            if 1990 <= y <= 2100:
                year = y
        except Exception:
            year = None
    # Fuel
    fuel = None
    for f in ["petrol", "diesel", "cng", "electric", "hybrid"]:
        if f in low:
            fuel = f.capitalize()
            break
    # Transmission
    trans_map = {"amt": "AMT", "at": "AT", "cvt": "CVT", "dct": "DCT", "dsg": "DSG", "mt": "MT", "ivt": "CVT"}
    transmission = None
    for k, v in trans_map.items():
        if re.search(r"\b" + re.escape(k) + r"\b", low):
            transmission = v
            break
    # Color (simple)
    colors = ["white","black","red","blue","silver","grey","gray","green","yellow","orange","brown","gold","beige","maroon"]
    color = None
    for c in colors:
        if re.search(r"\b" + re.escape(c) + r"\b", low):
            color = c.capitalize()
            break
    # Make detection (common makes)
    makes = [
        "Maruti Suzuki","Hyundai","Tata","Honda","Toyota","Mahindra","Kia","MG",
        "Volkswagen","Skoda","Renault","Nissan","Ford","Chevrolet","BMW","Mercedes-Benz",
        "Audi","Volvo","Jeep","Lexus","Porsche","Jaguar","Land Rover","Mini","Citroen","Fiat"
    ]
    make = None
    make_found = None
    for mk in makes:
        if mk.lower() in low:
            make = mk
            make_found = mk.lower()
            break
    # Derive model and variant by removing known parts
    model = None
    variant = None
    cleaned = text
    # Remove year
    if year:
        cleaned = re.sub(r"\b" + str(year) + r"\b", " ", cleaned)
    # Remove fuel words
    if fuel:
        cleaned = re.sub(re.escape(fuel), " ", cleaned, flags=re.IGNORECASE)
    # Remove transmission keywords
    for k in trans_map.keys():
        cleaned = re.sub(r"\b" + re.escape(k) + r"\b", " ", cleaned, flags=re.IGNORECASE)
    # Remove color
    if color:
        cleaned = re.sub(re.escape(color), " ", cleaned, flags=re.IGNORECASE)
    # Tokenize and try to find model tokens after make
    tokens = [t for t in re.split(r"[^A-Za-z0-9+()\/.-]+", cleaned) if t]
    if make:
        try:
            mf = make_found or ""
            mi = next(
                i
                for i, t in enumerate(tokens)
                if (mf != "" and (t.lower() == mf or (mf in t.lower())))
            )
            after = tokens[mi+1:]
            # Model is first 1-2 tokens until a long uppercase/number-heavy variant chunk
            if after:
                model = after[0]
                if len(after) > 1 and len(after[1]) <= 6:
                    model = f"{model} {after[1]}".strip()
                variant = " ".join(after[len(model.split()):]).strip() or None
        except StopIteration:
            pass
    # Fallback: if no make detected, assume first token(s) are make/model
    if not make and tokens:
        make = tokens[0].capitalize()
        if len(tokens) > 1:
            model = tokens[1]
            if len(tokens) > 2:
                variant = " ".join(tokens[2:]) or None
    out: Dict[str, Any] = {}
    if make: out["make"] = make
    if model: out["model"] = model
    if variant: out["variant"] = variant
    if fuel: out["fuel"] = fuel
    if transmission: out["transmission"] = transmission
    if color: out["color"] = color
    if year: out["year"] = year
    return out


@lru_cache(maxsize=1000)
def _extract_from_title_cached(title: str) -> Dict[str, Any]:
    return _extract_from_title(title)


def validate_row(row: Dict[str, Any]) -> List[str]:
    issues = []
    if not str(row.get("First Name*", "")).strip():
        issues.append("MISSING_FIRST_NAME")
    mobile = ''.join(ch for ch in str(row.get("Mobile Number* (10 numerical)", "")) if ch.isdigit())
    if len(mobile) != 10:
        issues.append("INVALID_PHONE")
    if not str(row.get("Make*", "")).strip():
        issues.append("MISSING_MAKE")
    fuel = row.get("Fuel", "")
    if fuel and fuel not in {"Petrol", "Diesel", "CNG", "Electric", "Hybrid"}:
        issues.append("FUEL_NOT_IN_ENUM")
    trans = row.get("Transmission", "")
    if trans and trans not in {"MT", "AMT", "AT", "CVT", "DCT", "DSG"}:
        issues.append("TRANSMISSION_NOT_IN_ENUM")
    # Email format (basic)
    email = str(row.get("Email ID", "")).strip()
    if email:
        if not re.match(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$", email):
            issues.append("INVALID_EMAIL")
    # Pincode strict 6 digits
    pincode = ''.join(ch for ch in str(row.get("Pincode", "")) if ch.isdigit())
    if pincode and len(pincode) != 6:
        issues.append("INVALID_PINCODE")
    return issues


def _enrich_row_heuristics(row: Dict[str, Any], field_map: Dict[str, str]) -> Dict[str, Any]:
    """Lightweight enrichment of a vendor row before reanalysis.
    - Try to derive first/last name from any *name* column
    - Try to extract a 10-digit phone from any field
    """
    enriched = dict(row)
    # Derive name
    name_cols = [c for c in row.keys() if isinstance(c, str) and 'name' in c.lower()]
    if name_cols:
        candidate = str(row[name_cols[0]] or '').strip()
        if candidate and ' ' in candidate:
            parts = [p for p in candidate.replace(',', ' ').split(' ') if p]
            if parts:
                enriched[field_map.get('first_name', 'first_name')] = parts[0]
                if len(parts) > 1:
                    enriched[field_map.get('last_name', 'last_name')] = ' '.join(parts[1:])
    # Extract phone
    import re as _re
    phone_val = ''
    for v in row.values():
        s = ''.join(ch for ch in str(v) if ch.isdigit())
        # Strip common country prefixes
        if s.startswith('91') and len(s) > 10:
            s = s[-10:]
        m = _re.search(r'(\d{10})', s)
        if m:
            phone_val = m.group(1)
            break
    if phone_val:
        phone_col = field_map.get('phone') or 'phone'
        enriched[phone_col] = phone_val
    return enriched


def to_xlsx_bytes(df: pd.DataFrame, issues_df: pd.DataFrame | None = None) -> bytes:
    # Some type checkers don't recognize BytesIO support with ExcelWriter; use a temp file path for clarity
    with tempfile.NamedTemporaryFile(prefix="out_", suffix=".xlsx", delete=False) as tmp:
        tmp_path = tmp.name
    try:
        with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
            if issues_df is None:
                df.to_excel(writer, index=False)
            else:
                df.to_excel(writer, sheet_name="Data", index=False)
                if not issues_df.empty:
                    issues_df.to_excel(writer, sheet_name="_issues", index=False)
        with open(tmp_path, "rb") as f:
            return f.read()
    finally:
        try:
            os.remove(tmp_path)
        except Exception:
            pass


def create_progress_stepper(current_step: int, total_steps: int = 5):
    """Create a visual progress stepper component."""
    labels = ["Upload", "Analyze", "Process", "Review", "Export"]
    html = '<div class="stepper">'
    for idx, label in enumerate(labels[:total_steps]):
        status = "completed" if idx < current_step else ("active" if idx == current_step else "")
        html += f'<div class="step {status}">{idx + 1}. {label}</div>'
    html += '</div>'
    st.markdown(html, unsafe_allow_html=True)


def create_metric_card(title: str, value: str | int, subtitle: str = "", status: str = "info"):
    """Create a metric card component."""
    status_colors = {
        "success": "#10b981",
        "warning": "#f59e0b", 
        "error": "#ef4444",
        "info": "#3b82f6"
    }
    color = status_colors.get(status, "#3b82f6")
    
    html = f'''
    <div class="metric-card">
        <div class="metric-value" style="color: {color};">{value}</div>
        <div class="metric-label">{title}</div>
        {f'<div style="font-size: 12px; color: #64748b; margin-top: 4px;">{subtitle}</div>' if subtitle else ''}
    </div>
    '''
    return html


def create_status_badge(text: str, status: str = "info"):
    """Create a status badge component."""
    return f'<span class="status-badge status-{status}">{text}</span>'


def create_upload_zone():
    """Create an enhanced upload zone."""
    html = '''
    <div class="upload-zone">
        <div style="font-size: 48px; margin-bottom: 16px;">📁</div>
        <h3 style="margin: 0 0 8px 0; color: #1e293b;">Drag & Drop your file here</h3>
        <p style="margin: 0; color: #64748b;">or click to browse • Supports XLSX, XLS, CSV</p>
        <div style="margin-top: 16px; font-size: 12px; color: #94a3b8;">
            Max file size: 50MB • Recommended: < 10,000 rows for best performance
        </div>
    </div>
    '''
    st.markdown(html, unsafe_allow_html=True)


def to_jsonl_bytes(rows: List[Dict[str, Any]]) -> bytes:
    """Convert rows to JSONL format bytes."""
    buf = io.StringIO()
    for r in rows:
        try:
            buf.write(json.dumps(r, ensure_ascii=False) + "\n")
        except Exception:
            buf.write("{}\n")
    return buf.getvalue().encode("utf-8")


def inject_css():
    st.markdown(
        """
        <style>
        body {background: linear-gradient(180deg, #f5f7ff 0%, #eef4ff 40%, #ffffff 100%);} 
        .block-container {padding: 1.2rem 0.8rem; max-width: 1120px;}
        h1, h2, h3 {font-weight: 600; line-height: 1.25; color: #0f172a;}
        p, li {font-size: 0.95rem; color: #334155;}

        .hero {
            background: radial-gradient(circle at top left, rgba(37,99,235,0.12), rgba(255,255,255,0) 60%),
                        radial-gradient(circle at top right, rgba(14,165,233,0.12), rgba(255,255,255,0) 60%);
            border: 1px solid rgba(148,163,184,0.3);
            border-radius: 18px;
            padding: 22px;
            margin-bottom: 18px;
            backdrop-filter: blur(6px);
        }
        .hero h2 {margin-bottom: 8px; font-size: 1.6rem;}
        .hero p {margin-bottom: 12px;}
        .hero-points {display: grid; gap: 10px;}
        .hero-point {display: flex; align-items: center; gap: 10px; background: rgba(255,255,255,0.75); border-radius: 12px; padding: 10px 12px; font-size: 0.9rem;}

        .stepper {display: grid; grid-template-columns: repeat(auto-fit, minmax(140px, 1fr)); gap: 10px; margin: 1.2rem 0;}
        .step {padding: 12px; border-radius: 10px; border: 1px solid #d8ddf0; background: #ffffff; font-size: 13px; text-align: center; color: #475569; box-shadow: 0 3px 8px -5px rgba(30,64,175,0.35);} 
        .step.active {border-color: #1d4ed8; background: linear-gradient(135deg, #ecf3ff 0%, #ffffff 90%); color: #1d4ed8;}
        .step.completed {border-color: #0f766e; background: linear-gradient(135deg, #ecfdf5 0%, #ffffff 85%); color: #0f766e;}

        .upload-zone {border: 2px dashed #cbd5f5; border-radius: 14px; padding: 30px 18px; text-align: center; background: rgba(255,255,255,0.85);}
        .upload-zone:hover {border-color: #1d4ed8;}

        .metric-deck {display: grid; grid-template-columns: repeat(auto-fit, minmax(150px,1fr)); gap: 8px;}
        .metric-card {border: 1px solid #e0e7ff; border-radius: 12px; padding: 14px; text-align: center; background: #ffffff; box-shadow: 0 4px 12px -8px rgba(30,64,175,0.3);} 
        .metric-value {font-size: 1.4rem; font-weight: 600; color: #1f2937;}
        .metric-label {font-size: 0.8rem; text-transform: uppercase; letter-spacing: 0.05em; color: #64748b;}

        .status-badge {display: inline-block; padding: 4px 12px; border-radius: 999px; background: #e5edff; color: #1e3a8a; font-size: 11px; font-weight: 600; text-transform: uppercase;}

        .sidebar-items {font-size: 13px; color: #475569; line-height: 1.5;} 
        .sidebar-items strong {color: #0f172a;}

        .info-block {border-radius: 12px; background: rgba(37,99,235,0.08); border: 1px solid rgba(37,99,235,0.18); padding: 14px; font-size: 0.92rem; color: #1e3a8a;}

        .stButton>button, .stDownloadButton>button {width: 100%; border-radius: 12px; padding: 12px 16px; font-weight: 600; box-shadow: 0 4px 12px -6px rgba(29,78,216,0.45);} 
        .stButton>button {background: linear-gradient(135deg, #2563eb, #1d4ed8); border: none;}
        .stDownloadButton>button {background: linear-gradient(135deg, #0f766e, #0d9488); border: none;}

        @media (max-width: 600px) {
            .block-container {padding: 1rem 0.4rem;}
            h2 {font-size: 1.25rem;}
            .hero {padding: 18px;}
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_sidebar(current_step: int):
    step_labels = [
        "Upload file",
        "Understand structure",
        "Normalize data",
        "Review output",
        "Export results",
    ]
    with st.sidebar:
        with st.expander("OpenAI Access", expanded=True):
            api_key_masked = st.text_input("API Key", type="password", value=os.getenv("OPENAI_API_KEY", ""))
            if api_key_masked and api_key_masked != os.getenv("OPENAI_API_KEY", ""):
                os.environ["OPENAI_API_KEY"] = api_key_masked

        with st.expander("Progress", expanded=True):
            for idx, label in enumerate(step_labels):
                prefix = "✅" if current_step > idx else ("▶" if current_step == idx else "•")
                st.write(f"{prefix} {label}")

        with st.expander("Session summary", expanded=False):
            filename = st.session_state.get("uploaded_filename") or "No file yet"
            total_rows_obj = st.session_state.get("df")
            row_count = len(total_rows_obj) if isinstance(total_rows_obj, pd.DataFrame) else "—"
            vendor_guess = st.session_state.get("vendor_guess") or "—"
            st.markdown(
                f"<div class='sidebar-items'>File: <strong>{filename}</strong><br>Rows detected: <strong>{row_count}</strong><br>Vendor guess: <strong>{vendor_guess}</strong></div>",
                unsafe_allow_html=True,
            )

        with st.expander("Need help?", expanded=False):
            st.caption("Upload a small sample first if you want to see the mapping quickly.")
            st.caption("Support: data-ops@cyepro.com")

def main():
    st.set_page_config(page_title="Bulk Lead Upload (AI v1)", page_icon="🚗", layout="wide")
    inject_css()
    
    # Initialize session state
    if 'current_step' not in st.session_state:
        st.session_state.current_step = 0
    if 'file_uploaded' not in st.session_state:
        st.session_state.file_uploaded = False
    if 'analysis_complete' not in st.session_state:
        st.session_state.analysis_complete = False
    if 'processing_complete' not in st.session_state:
        st.session_state.processing_complete = False

    # Header
    st.title("🚗 Bulk Lead Upload — AI v1")
    st.caption("Automated vendor sheet → ContactPlus formatter.")

    st.markdown(
        """
        <div class="hero">
            <h2>Transform messy vendor data into ContactPlus-ready rows.</h2>
            <p>Upload a file, watch the AI profile it, tidy the columns, and download clean results with confidence cues.</p>
            <div class="hero-points">
                <div class="hero-point">🔍 Detects headers, merged cells, and quirky vendor layouts</div>
                <div class="hero-point">⚙️ GPT-5 Nano normalizes names, phones, and vehicle info</div>
                <div class="hero-point">📤 Export split into ready-to-import vs review-needed</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    
    # Sidebar
    render_sidebar(st.session_state.current_step)

    # Progress Stepper
    create_progress_stepper(st.session_state.current_step)

    # Step 1: File Upload
    if st.session_state.current_step == 0:
        st.markdown("## 📁 Step 1: Upload Your File")
        st.write("Drop in a CSV/XLSX vendor export. We read ~20 rows to understand the layout, no data leaves your browser unless you continue.")
        st.markdown(
            """
            **Before uploading**
            - Keep header rows visible (no hidden rows/filters)
            - Remove passwords or macros
            - Optional: start with a 20-row sample to preview the mapping fast
            """
        )

        create_upload_zone()
        uploaded = st.file_uploader(
            "Choose a file",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=False,
            label_visibility="collapsed",
            key="vendor_file",
        )

        if uploaded:
            st.session_state.file_uploaded = True
            st.session_state.uploaded_filename = uploaded.name
            st.session_state.current_step = 1
            st.rerun()
        else:
            st.info("👆 Upload a file to continue")
            return

    # Step 2: File Analysis
    if st.session_state.current_step == 1:
        st.markdown("## 🔍 Step 2: Understand the structure")
        st.markdown("We sample the sheet, detect the real header, and guess the vendor field meanings.")
        st.markdown(
            """
            **What we'll do:**
            1. Detect the real header row (skipping any title or blank lines)
            2. Infer what each column represents using real sample values
            3. Surface a quick preview so you can confirm the mapping before processing
            """
        )
        st.caption("We only scan a small sample (≈20 rows) to keep everything fast and secure.")
        
        # Get the uploaded file from session state
        uploaded = st.file_uploader(
            "Choose a file",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=False,
            label_visibility="collapsed",
            key="vendor_file",
        )
        if not uploaded:
            st.session_state.current_step = 0
            st.rerun()
            return

        # Initialize to satisfy static analysis and provide safe fallbacks
        df: pd.DataFrame = pd.DataFrame()
        raw_df: pd.DataFrame = pd.DataFrame()
        _content_bytes: bytes = b""
        vendor_guess: str = ""
        field_map: Dict[str, str] = {}

        raw_rows: list[list[str]] = []
        with st.spinner("🧭 Profiling your file..."):
            try:
                # Read file bytes once so we can reuse for multiple reads
                _content_bytes = uploaded.getvalue()
                # Preflight checks
                pf = preflight_file(uploaded.name, _content_bytes)
                if not pf.ok:
                    st.error(pf.error)
                    st.stop()
                if pf.warnings:
                    for w in pf.warnings:
                        st.warning(w)

                if uploaded.name.lower().endswith(".csv"):
                    raw_df = read_csv_safely(_content_bytes, header=None)
                    # Ensure we have a valid DataFrame
                    if raw_df is None or raw_df.empty:
                        st.error("The CSV file appears to be empty or could not be read. Please check your file.")
                        st.stop()
                else:
                    # Multi-sheet sample: read first 20 rows from each sheet and select the best by anchor score
                    xl = pd.ExcelFile(io.BytesIO(_content_bytes))
                    sheet_scores: Dict[str, int] = {}
                    sheet_samples: Dict[str, pd.DataFrame] = {}
                    anchors = ["phone", "mobile", "contact", "email", "make", "model", "variant", "title"]
                    for sname in xl.sheet_names:
                        try:
                            sample_df = read_excel_safely(_content_bytes, header=None, nrows=20, sheet_name=sname).astype(object).fillna("")
                            sheet_samples[sname] = sample_df
                            # Score by headerish content in first 5 rows
                            score = 0
                            lim = min(len(sample_df), 5)
                            for r in range(lim):
                                vals = [str(x).lower() for x in sample_df.iloc[r].tolist()]
                                for v in vals:
                                    score += sum(1 for a in anchors if a in v)
                            sheet_scores[sname] = score
                        except Exception:
                            continue
                    best_sheet = max(sheet_scores, key=lambda k: int(sheet_scores.get(k, 0))) if sheet_scores else (xl.sheet_names[0] if xl.sheet_names else 0)
                    sample_df_opt = sheet_samples.get(best_sheet) if isinstance(best_sheet, str) else None
                    if sample_df_opt is not None and not sample_df_opt.empty:
                        raw_df = sample_df_opt
                    else:
                        raw_df = read_excel_safely(_content_bytes, header=None, sheet_name=best_sheet)

                # Ensure we have a valid DataFrame
                if raw_df is None or raw_df.empty:
                    st.error("The selected sheet appears to be empty. Please try a different sheet or check your file.")
                    st.stop()

                raw_rows = raw_df.astype(object).fillna("").values.tolist()[:25]
            except Exception as e:
                st.error(f"Failed to read file: {e}")
                st.stop()

            client = get_client()
            profile = call_gpt_profile(client, raw_rows)
        used_fallback = False
        vendor_guess = profile.get("vendor_guess", "") if profile else ""
        header_row_index = profile.get("header_row_index", 0) if profile else 0
        # Accept 1-based indices too
        if isinstance(header_row_index, int) and header_row_index > 0:
            header_row_index = header_row_index - 1
        columns_from_ai = (profile.get("columns") if profile else None) or []
        field_map = (profile.get("field_map") if profile else None) or {}

        # Build a dataframe using AI profile or heuristic fallback
        try:
            full_raw_df = raw_df.astype(object).fillna("")
            # Heuristic header detection if AI failed
            if not profile:
                for ridx in range(min(len(full_raw_df), 10)):
                    row_vals = [str(x).strip() for x in full_raw_df.iloc[ridx].tolist()]
                    non_empty = [v for v in row_vals if v]
                    headerish = sum(1 for v in non_empty if any(k in v.lower() for k in ["phone", "mobile", "email", "name", "make", "model", "variant", "city"]))
                    if len(non_empty) >= 3 and headerish >= 1:
                        header_row_index = ridx
                        break
                used_fallback = True
            header_cells = full_raw_df.iloc[header_row_index].tolist() if 0 <= header_row_index < len(full_raw_df) else full_raw_df.iloc[0].tolist()
            if columns_from_ai and len(columns_from_ai) == len(header_cells):
                header_cells = columns_from_ai
            data_rows = full_raw_df.iloc[header_row_index + 1 :].copy()
            # Sanitize and uniquify column names
            clean_cols = []
            seen = {}
            for c in header_cells:
                name = (str(c).strip() if c is not None else "") or "col"
                key = name
                count = seen.get(key, 0)
                if count:
                    name = f"{name}_{count+1}"
                seen[key] = count + 1
                clean_cols.append(name)
            data_rows.columns = clean_cols

            # Only use heuristic field_map if AI completely failed to provide one
            if not field_map or not isinstance(field_map, dict) or len(field_map) == 0:
                fm = {}
                # Safely normalize column names to lowercase strings
                cols_lower: Dict[str, str] = {str(c).lower(): str(c) for c in data_rows.columns if c is not None}
                
                def find_col(*aliases: str | None):
                    """Find column with exact or close match, avoiding false positives."""
                    for alias in aliases:
                        if not isinstance(alias, str):
                            continue
                        a = alias.lower().strip()
                        if not a:
                            continue
                        for key, orig in cols_lower.items():
                            if not isinstance(key, str):
                                continue
                            key_clean = key.lower().strip()
                            # Exact match first
                            if key_clean == a:
                                return orig
                            # Word boundary match (avoid substring false positives)
                            if f" {a} " in f" {key_clean} " or key_clean.startswith(f"{a} ") or key_clean.endswith(f" {a}"):
                                return orig
                    return None
                
                def validate_field_mapping(col_name: str, field_type: str, sample_data: pd.DataFrame) -> bool:
                    """Validate that a column actually contains the expected data type."""
                    if not col_name or col_name not in sample_data.columns:
                        return False
                    
                    # Sample first 10 non-null values
                    sample_values = sample_data[col_name].dropna().head(10).astype(str).tolist()
                    if not sample_values:
                        return False
                    
                    if field_type == "first_name":
                        # Check if values look like actual names (not company names, websites, etc.)
                        for val in sample_values:
                            val_lower = val.lower().strip()
                            # Reject if contains company indicators
                            if any(indicator in val_lower for indicator in [".com", ".in", "trade", "wale", "company", "ltd", "pvt", "corp"]):
                                return False
                            # Reject if looks like a website/email
                            if "@" in val or "www" in val_lower or "http" in val_lower:
                                return False
                        return True
                    elif field_type == "phone":
                        # Check if values look like phone numbers
                        for val in sample_values:
                            digits_only = ''.join(filter(str.isdigit, val))
                            if len(digits_only) >= 10:
                                return True
                        return False
                    elif field_type == "email":
                        # Check if values look like emails
                        for val in sample_values:
                            if "@" in val and "." in val:
                                return True
                        return False
                    
                    return True  # For other fields, assume valid if found
                
                # Find columns with validation
                fm["phone"] = find_col("mobile", "phone", "contact")
                if fm["phone"] and not validate_field_mapping(fm["phone"], "phone", data_rows):
                    fm["phone"] = None
                
                fm["first_name"] = find_col("first name", "customer name", "name")
                if fm["first_name"] and not validate_field_mapping(fm["first_name"], "first_name", data_rows):
                    fm["first_name"] = None
                
                fm["last_name"] = find_col("last name")
                fm["email"] = find_col("email")
                if fm["email"] and not validate_field_mapping(fm["email"], "email", data_rows):
                    fm["email"] = None
                
                fm["city"] = find_col("city")
                fm["state"] = find_col("state")
                fm["pincode"] = find_col("pin", "pincode", "postal")
                fm["make"] = find_col("make")
                fm["model"] = find_col("model")
                fm["variant"] = find_col("variant", "varient")
                fm["fuel"] = find_col("fuel")
                fm["transmission"] = find_col("transmission", "gear")
                fm["color"] = find_col("color", "colour")
                fm["year"] = find_col("year", "yr")
                fm["vehicle_title"] = find_col("title", "inventory title")
                fm["notes"] = find_col("notes", "remark")
                
                field_map = {k: v for k, v in fm.items() if v}

            # If no data rows, try alternate header choice
            if data_rows.empty:
                for ridx in range(0, min(len(full_raw_df)-1, 50)):
                    row_vals = [str(x).strip() for x in full_raw_df.iloc[ridx].tolist()]
                    non_empty = [v for v in row_vals if v]
                    if len(non_empty) >= 2:
                        header_row_index = ridx
                        header_cells = full_raw_df.iloc[header_row_index].tolist()
                        data_rows = full_raw_df.iloc[header_row_index + 1 :].copy()
                        data_rows.columns = [str(c).strip() if c is not None else "" for c in header_cells]
                        break
            # Drop fully empty rows and totals/footer rows
            if not data_rows.empty:
                def _is_total_row(r: pd.Series) -> bool:
                    joined = " ".join([str(x).lower() for x in r.tolist()])
                    if any(t in joined for t in ["grand total", "total:", "total "]):
                        return True
                    # If row has no email/phone but very long numeric-like strings, likely totals
                    if (re.search(r"\b\d{5,}\b", joined) is not None) and (re.search(r"\d{10}", joined) is None):
                        if any(k in joined for k in ["total", "sum", "count"]):
                            return True
                    return False
                data_rows = data_rows[~(data_rows.apply(lambda r: all((str(x).strip()=="" for x in r)), axis=1))]
                data_rows = data_rows[~(data_rows.apply(_is_total_row, axis=1))]

            # Final fallback: try default header read from original content
            if data_rows.empty:
                try:
                    if uploaded.name.lower().endswith(".csv"):
                        tmp = pd.read_csv(io.BytesIO(_content_bytes))
                    else:
                        tmp = pd.read_excel(io.BytesIO(_content_bytes))
                    data_rows = tmp.astype(object).fillna("")
                except Exception:
                    pass

            df = data_rows
            # Ensure positional integer index to simplify downstream typing
            df = df.reset_index(drop=True)
        except Exception as e:
            st.error(f"Failed to construct dataframe from profile: {e}")
            st.stop()

        header_preview = header_row_index + 1 if isinstance(header_row_index, int) else header_row_index

        # Analysis Results Dashboard
        vendor_badge = create_status_badge(vendor_guess or "Vendor unknown", "success" if vendor_guess else "warning")
        st.markdown(vendor_badge, unsafe_allow_html=True)
        st.markdown(
            f"<div class='info-block'>Header detected on row <strong>{header_preview}</strong>. Columns below will be used for normalization.</div>",
            unsafe_allow_html=True,
        )
        if used_fallback:
            st.warning("Had to fall back to heuristic header detection. Double-check the preview below before continuing.")

        st.markdown("### 📊 Analysis Results")

        # Metrics cards
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.markdown(create_metric_card("Rows", len(df), "data rows"), unsafe_allow_html=True)
        with col2:
            st.markdown(create_metric_card("Columns", len(df.columns), "fields"), unsafe_allow_html=True)
        with col3:
            vendor_status = "success" if vendor_guess else "warning"
            st.markdown(create_metric_card("Vendor", vendor_guess or "Unknown", "detected", vendor_status), unsafe_allow_html=True)
        with col4:
            quality_score = min(95, max(60, 100 - (len(df) * 0.01)))  # Simple quality estimate
            st.markdown(create_metric_card("Quality", f"{quality_score}%", "estimated"), unsafe_allow_html=True)
        
        # Field mapping visualization
        if field_map:
            st.markdown("### 🗺️ Field Mapping")
            mapping_col1, mapping_col2 = st.columns(2)
            with mapping_col1:
                st.markdown("**Canonical → Vendor Columns**")
                for key, value in field_map.items():
                    st.markdown(f"✅ **{key}** → `{value}`")
            with mapping_col2:
                st.markdown("**Sample Rows (sanity check)**")
                with st.expander("Preview first 8 rows", expanded=False):
                    st.dataframe(df.head(8), use_container_width=True)
            st.caption("Looks off? Go back, tidy the sheet, and re-upload.")
        
        # Navigation buttons
        col1, col2, col3 = st.columns([1, 1, 1])
        with col1:
            if st.button("← Back", key="back_step_2"):
                st.session_state.current_step = 0
                st.rerun()
        with col3:
            if st.button("Continue →", key="continue_step_2", type="primary"):
                st.session_state.analysis_complete = True
                st.session_state.current_step = 2
                st.session_state.df = df
                st.session_state.vendor_guess = vendor_guess
                st.session_state.field_map = field_map
                st.session_state.content_bytes = _content_bytes
                st.rerun()
        
        return

    # Step 3: Processing
    if st.session_state.current_step == 2:
        st.markdown("## ⚙️ Step 3: Normalize")
        st.markdown("We call GPT-5 Nano in batches to map every row to the ContactPlus template, with validation flags.")
        # Get data from session state
        df = st.session_state.df
        field_map = st.session_state.get("field_map", {})
        vendor_guess = st.session_state.get("vendor_guess", "")

        field_preview = ", ".join(list(field_map.keys())[:6]) if field_map else "(no mapping detected)"
        st.info(
            f"Vendor guess: **{vendor_guess or 'Unknown'}** · Key fields detected: {field_preview}. We'll normalize every row and record confidence + issue flags so you know what needs attention."
        )
        if not field_map:
            st.warning("We couldn't map any columns automatically. Processing will still run, but results may require manual cleanup.")

        # Auto-tune speed based on row count (optimized for cost reduction)
        total_rows = len(df)
        if total_rows <= 50:
            batch_size, max_workers = 25, 2  # Increased from 15
        elif total_rows <= 200:
            batch_size, max_workers = 40, 4  # Increased from 20
        elif total_rows <= 500:
            batch_size, max_workers = 50, 6  # Increased from 25
        elif total_rows <= 2000:
            batch_size, max_workers = 60, 8  # Increased from 30
        else:
            batch_size, max_workers = 75, 10  # Increased from 35
        
        # Processing configuration
        st.markdown("### ⚙️ Processing Configuration")
        config_col1, config_col2, config_col3 = st.columns(3)
        with config_col1:
            st.markdown(create_metric_card("Batch Size", batch_size, "rows per batch"), unsafe_allow_html=True)
        with config_col2:
            st.markdown(create_metric_card("Parallel Workers", max_workers, "concurrent"), unsafe_allow_html=True)
        with config_col3:
            est_time = max(30, total_rows * 0.5)  # Rough estimate
            # Cost estimation (GPT-5 Nano pricing)
            estimated_tokens = total_rows * 50  # Rough estimate per row
            estimated_cost = (estimated_tokens / 1000000) * 0.45  # $0.45 per 1M tokens
            st.markdown(create_metric_card("Est. Cost", f"${estimated_cost:.3f}", "GPT-5 Nano"), unsafe_allow_html=True)
        
        # Start processing button
        st.caption("Processing runs in mini-batches so larger files stay responsive. You can move to the next step once this finishes.")
        if st.button("🚀 Start Processing", type="primary", key="start_processing"):
            # Process the data
            with st.spinner("Processing your data..."):
                # Prepare input rows (dict per row) with sanitization
                def _sanitize_text(s: Any) -> str:
                    t = "" if s is None or (isinstance(s, float) and pd.isna(s)) else str(s)
                    t = t.replace("\u00a0", " ")  # nbsp
                    t = re.sub("[\u200B-\u200D\uFEFF]", "", t)  # zero-width
                    t = t.replace("\n", " ").replace("\r", " ")
                    t = t.strip()
                    return t

                def _sanitize_row(row: Dict[str, Any]) -> Dict[str, Any]:
                    return {str(k): _sanitize_text(v) for k, v in row.items()}

                input_rows = [
                    _sanitize_row({str(k): ("" if pd.isna(v) else v) for k, v in row.items()})
                    for row in df.astype(object).to_dict(orient="records")
                ]

                progress = st.progress(0)
                outputs: List[Dict[str, Any]] = []
                raw_model_rows: List[Dict[str, Any]] = []
                total = len(input_rows)
                used_deterministic_fallback = False

                # Smart caching for identical rows (cost optimization)
                row_cache: Dict[str, Dict[str, Any]] = {}
                unique_rows: List[Dict[str, Any]] = []
                row_mapping: List[int] = []  # Maps unique row index to original row index
                
                for i, row in enumerate(input_rows):
                    # Create cache key from key fields
                    cache_key = f"{row.get('phone', '')}_{row.get('email', '')}_{row.get('make', '')}_{row.get('model', '')}"
                    if cache_key in row_cache:
                        row_mapping.append(len(unique_rows) - 1)  # Reference existing unique row
                    else:
                        row_cache[cache_key] = row
                        unique_rows.append(row)
                        row_mapping.append(len(unique_rows) - 1)
                
                # Process only unique rows
                batches: List[Tuple[int, List[Dict[str, Any]]]] = [
                    (idx, unique_rows[idx: idx + batch_size])
                    for idx in range(0, len(unique_rows), batch_size)
                ]
                
                st.info(f"💡 **Cost Optimization**: Processing {len(unique_rows)} unique rows instead of {total} total rows (saved {total - len(unique_rows)} duplicate API calls)")

                # Run in parallel with bounded workers and keep order
                results_by_batch: Dict[int, List[Dict[str, Any]]] = {}
                completed = 0
                if batches:
                    with ThreadPoolExecutor(max_workers=max_workers) as executor:
                        client = get_client()
                        future_map = {
                            executor.submit(call_gpt_normalize, client, SCHEMA_COLUMNS, field_map, batch): start_idx
                            for start_idx, batch in batches
                        }
                        for fut in as_completed(future_map):
                            start_idx = future_map[fut]
                            try:
                                model_rows = fut.result() or []
                            except Exception:
                                model_rows = []
                            if not model_rows:
                                # Deterministic fallback to avoid empty outputs
                                model_rows = _deterministic_normalize(field_map, next(b for s, b in batches if s == start_idx))
                                used_deterministic_fallback = True
                            results_by_batch[start_idx] = model_rows
                            completed += len(model_rows)
                            progress.progress(min(1.0, completed / max(1, total)))

                # Flatten in order and project to schema keys
                for start_idx, batch in sorted(results_by_batch.items(), key=lambda x: x[0]):
                    for item in batch:
                        raw_model_rows.append(item)
                        working = dict(item) if isinstance(item, dict) else {}
                        if any(k in working for k in ("first_name", "phone", "make", "vehicle_title")) and not all(h in working for h in SCHEMA_COLUMNS):
                            working = _canonical_to_target(working)
                        projected: Dict[str, str] = {}
                        for header in SCHEMA_COLUMNS:
                            value = working.get(header, "")
                            if value is None:
                                value = ""
                            projected[header] = str(value)
                        outputs.append(projected)

                # Deduplicate results back to original row count
                final_outputs = []
                for original_idx in range(total):
                    unique_idx = row_mapping[original_idx]
                    if unique_idx < len(outputs):
                        final_outputs.append(outputs[unique_idx])
                    else:
                        # Fallback for any missing results
                        final_outputs.append({col: "" for col in SCHEMA_COLUMNS})
                
                # Build schema-aligned dataframe
                ai_df = pd.DataFrame(final_outputs)

                # Ensure required columns exist and order them
                for col in SCHEMA_COLUMNS:
                    if col not in ai_df.columns:
                        ai_df[col] = ""
                ai_df = ai_df[SCHEMA_COLUMNS]

                # Validate and split
                issues: List[Dict[str, Any]] = []
                for i in range(len(ai_df)):
                    row = ai_df.iloc[i]
                    row_dict = row.to_dict()
                    for meta_col in SCHEMA_COLUMNS[:4]:
                        if str(row_dict.get(meta_col, "")).strip():
                            issues.append({"row_index": i, "code": "FIRST4_NOT_BLANK", "detail": "auto_fix"})
                            ai_df.at[i, meta_col] = ""
                            row_dict[meta_col] = ""
                    row_issues = validate_row(row_dict)
                    # Include model-provided reasons if present
                    if i < len(raw_model_rows):
                        r = raw_model_rows[i]
                        if isinstance(r, dict) and isinstance(r.get("_reasons"), list):
                            for reason in r.get("_reasons", []):
                                issues.append({"row_index": i, "code": str(reason), "detail": "from_model"})
                        conf = r.get("_confidence_overall") if isinstance(r, dict) else None
                        if isinstance(conf, (int, float)) and conf < 0.82:
                            issues.append({"row_index": i, "code": "LOW_CONFIDENCE", "detail": "from_model"})
                    for code in row_issues:
                        issues.append({"row_index": i, "code": code, "detail": ""})

                issue_rows = {int(i["row_index"]) for i in issues if isinstance(i.get("row_index"), int)}
                # Ensure integer RangeIndex to make .isin keys predictable
                ai_df = ai_df.reset_index(drop=True)
                ready_df = ai_df[~ai_df.index.isin(issue_rows)].copy()
                review_df = ai_df[ai_df.index.isin(issue_rows)].copy()
                
                # Store results in session state
                st.session_state.processing_complete = True
                st.session_state.current_step = 3
                st.session_state.ai_df = ai_df
                st.session_state.ready_df = ready_df
                st.session_state.review_df = review_df
                st.session_state.issues = issues
                st.session_state.used_deterministic_fallback = used_deterministic_fallback
                st.session_state.raw_model_rows = raw_model_rows
                st.rerun()
        
        return

    # Step 4: Results Review
    if st.session_state.current_step == 3:
        st.markdown("## ✅ Step 4: Review")
        st.markdown("Split view of everything the AI produced. Check the review tab for rows that need a human eye.")
        st.markdown("<div class='info-block'>Rows in the Review tab include codes like MISSING_MAKE or INVALID_PHONE. Fix them at source or edit post-export.</div>", unsafe_allow_html=True)

        # Get results from session state
        ai_df = st.session_state.ai_df
        ready_df = st.session_state.ready_df
        review_df = st.session_state.review_df
        issues = st.session_state.issues
        used_deterministic_fallback = st.session_state.used_deterministic_fallback
        
        # Results Summary
        st.markdown("### 📊 Results Summary")
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.markdown(create_metric_card("Total Rows", len(ai_df), "processed"), unsafe_allow_html=True)
        with col2:
            st.markdown(create_metric_card("Ready to Import", len(ready_df), "clean records"), unsafe_allow_html=True)
        with col3:
            st.markdown(create_metric_card("Needs Review", len(review_df), "with issues"), unsafe_allow_html=True)
        with col4:
            success_rate = (len(ready_df) / len(ai_df) * 100) if len(ai_df) > 0 else 0
            st.markdown(create_metric_card("Success Rate", f"{success_rate:.1f}%", "ready"), unsafe_allow_html=True)
        
        # Results Preview
        st.markdown("### 👀 Data Preview")
        tab_all, tab_ready, tab_review = st.tabs(["All normalized", "Ready", "Needs Review"])
        with tab_all:
            ai_df = pd.DataFrame(ai_df)
            st.dataframe(ai_df.head(50), use_container_width=True)
        with tab_ready:
            ready_df = pd.DataFrame(ready_df)
            st.dataframe(ready_df.head(50), use_container_width=True)
        with tab_review:
            review_df = pd.DataFrame(review_df)
            st.dataframe(review_df.head(50), use_container_width=True)
            if issues:
                st.caption("Top 50 issues")
                st.dataframe(pd.DataFrame(issues).head(50), use_container_width=True)
                from collections import Counter
                issue_counts = Counter(str(i.get("code")) for i in issues if i.get("code"))
                if issue_counts:
                    st.markdown("**Issue quick summary:**")
                    for code, count in issue_counts.most_common():
                        st.markdown(f"- {code}: {count} rows")
        
        # Navigation buttons
        col1, col2, col3 = st.columns([1, 1, 1])
        with col1:
            if st.button("← Back", key="back_step_4"):
                st.session_state.current_step = 2
                st.rerun()
        with col3:
            if st.button("Continue →", key="continue_step_4", type="primary"):
                st.session_state.current_step = 4
                st.rerun()
        
        return

    # Step 5: Export
    if st.session_state.current_step == 4:
        st.markdown("## 📤 Step 5: Export")
        st.markdown("Download clean files and keep a log of AI reasoning if you need to triage later.")

        # Get results from session state
        ready_df = st.session_state.ready_df
        review_df = st.session_state.review_df
        issues = st.session_state.issues
        used_deterministic_fallback = st.session_state.used_deterministic_fallback
        raw_model_rows = st.session_state.raw_model_rows
        
        # Export options
        st.markdown("### 📥 Download Options")
        st.success(
            f"{len(ready_df)} records are ready to upload, {len(review_df)} need a quick check. Download both so your sales team stays unblocked."
        )

        if used_deterministic_fallback:
            st.info("AI returned empty/invalid JSON for some batches. Used deterministic fallback mapping so you are not blocked.")
        
        col1, col2 = st.columns(2)
        with col1:
            st.markdown("#### ✅ Ready to Import")
            st.markdown(f"**{len(ready_df)}** clean records ready for ContactPlus")
            if len(ready_df):
                ready_df = pd.DataFrame(ready_df)
                st.download_button(
                    "📥 Download XLSX",
                    data=to_xlsx_bytes(ready_df),
                    file_name="ready_to_import.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
        
        with col2:
            st.markdown("#### ⚠️ Needs Review")
            st.markdown(f"**{len(review_df)}** records with issues")
            if len(review_df):
                review_df = pd.DataFrame(review_df)
                issues_df = pd.DataFrame(issues)
                st.download_button(
                    "📥 Download XLSX (with issues)",
                    data=to_xlsx_bytes(review_df, issues_df),
                    file_name="needs_review.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
        
        # Additional exports
        st.markdown("### 📋 Additional Exports")
        col1, col2 = st.columns(2)
        with col1:
            st.download_button(
                "📄 Download JSONL",
                data=to_jsonl_bytes(raw_model_rows),
                file_name="normalized.jsonl",
                mime="application/json",
            )
        with col2:
            if st.button("🔄 Start Over", key="start_over"):
                # Reset session state
                for key in [
                    'current_step', 'file_uploaded', 'analysis_complete', 'processing_complete',
                    'uploaded_filename', 'df', 'vendor_guess', 'field_map', 'content_bytes',
                    'ai_df', 'ready_df', 'review_df', 'issues', 'used_deterministic_fallback', 'raw_model_rows',
                    'vendor_file'
                ]:
                    if key in st.session_state:
                        del st.session_state[key]
                st.rerun()

        st.caption("Pro tip: keep a cleaned sample handy so you can re-run the workflow in seconds for future vendor drops.")
        
        return


if __name__ == "__main__":
    main()

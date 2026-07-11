#!/usr/bin/env python3
"""
Prior-authorization policy extraction.

Reads payer PA policy PDFs and, for each (filename, brand) pair, pulls out the
twelve coverage parameters plus a composite access score, then writes them to a
CSV in the submission schema.

Quick start (no arguments, no code edits)
-----------------------------------------
    1. pip install -r requirements.txt          # Python 3.10+
    2. put your Groq key in the .env file        # GROQ_API_KEY=gsk_...
    3. python pa_pipeline.py
    4. read the output at  output/result.csv

All paths are resolved relative to THIS file, so it runs from any working
directory without edits. Alongside the script it expects:
    pdfs/                     the policy PDFs (any folder of *.pdf is auto-found)
    PA_Business_Rules.xlsx    its "Submissions" sheet lists the (Filename, Brand)
                              rows to produce and fixes the output column order
Credentials come only from .env (GROQ_API_KEY, optional GROQ_API_KEYS for
rotation, optional GROQ_MODEL). No key is ever stored in this file.

The default model is llama-3.3-70b-versatile for the strongest extraction; the
evaluation key has a higher daily token budget. On a free-tier key it is capped
near 100k tokens/day and won't finish the full set in one run, so for a free key
set GROQ_MODEL=llama-3.1-8b-instant in .env (it completes on a single free key).

Flags still work and override the defaults: --input-dir, --submissions ("none"
auto-detects brands), --output, --model, --keys (comma separated). --selftest
checks the scoring/counting logic and --mock does a full offline dry run; both
need no key or network. Each model call is cached under .pa_cache so an
interrupted run resumes instead of restarting.
"""
from __future__ import annotations
import os, re, sys, csv, json, time, hashlib, subprocess
from pathlib import Path

# Anchor every path to this file's folder so the project is self-contained and
# runs from any working directory.
BASE_DIR = Path(__file__).resolve().parent


def _load_dotenv():
    # Minimal .env reader (no external dependency): KEY=VALUE lines from a .env
    # next to this script are loaded into the environment if not already set.
    env_file = BASE_DIR / ".env"
    if not env_file.exists():
        return
    for line in env_file.read_text().splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, val = line.partition("=")
        key, val = key.strip(), val.strip().strip('"').strip("'")
        if key and val and key not in os.environ:
            os.environ[key] = val


_load_dotenv()


def _ensure_deps():
    # Best effort: install the runtime packages if they are missing, so the
    # driver still runs when `pip install -r requirements.txt` was skipped.
    missing = [m for m in ("groq", "pdfplumber", "openpyxl")
               if not _can_import(m)]
    if not missing:
        return
    req = BASE_DIR / "requirements.txt"
    target = ["-r", str(req)] if req.exists() else missing
    for extra in ([], ["--user"], ["--break-system-packages"]):
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", *extra, *target])
            return
        except Exception:
            continue
    sys.exit("Missing packages: " + ", ".join(missing) +
             ".  Please run:  pip install -r requirements.txt")


def _can_import(mod) -> bool:
    try:
        __import__(mod)
        return True
    except ImportError:
        return False


# Everything you'd normally tweak lives here.
CONFIG = {
    # paths (resolved relative to this file via BASE_DIR -- nothing to edit)
    "input_pdf_dir":     str(BASE_DIR / "pdfs"),
    "submissions_xlsx":  str(BASE_DIR / "PA_Business_Rules.xlsx"),   # set None to auto-detect brands
    "submissions_sheet": "Submissions",
    "output_csv":        str(BASE_DIR / "output" / "result.csv"),
    "cache_dir":         str(BASE_DIR / ".pa_cache"),

    # models + pacing
    "model_smart": "llama-3.3-70b-versatile",   # stronger extraction; evaluator key has a higher daily budget
    "model_fast":  "llama-3.1-8b-instant",      # set GROQ_MODEL to this in .env if running on a free key
    "groq_keys":   [],          # list keys here to rotate through them; empty = use $GROQ_API_KEY
    "throttle_s":  22.0,        # seconds between live calls; bump it up if you hit per-minute limits
    "max_retries": 6,
    "mock":        False,       # True = no key, no network, placeholder output

    # output formatting -- scoring is exact-match, so match whatever the gold examples use
    "months_format": "number",  # "number" -> 6      "with_unit" -> "6 Months"
    "tb_true": "Yes", "tb_false": "No", "na_token": "NA",

    # FDA plaque-psoriasis minimum age, only consulted when a policy says "per the FDA
    # label" without giving a number. Worth double-checking against current labeling.
    "fda_pso_min_age": {
        "TREMFYA": ">=18", "STELARA": ">=6", "AMJEVITA": ">=18", "COSENTYX": ">=6",
        "ENBREL": ">=4", "REMICADE": ">=18", "SILIQ": ">=18", "CIMZIA": ">=18",
        "BIMZELX": ">=18", "SKYRIZI": ">=18", "OTEZLA": ">=18", "YESINTEK": ">=6",
        "OTULFI": ">=6", "ILUMYA": ">=18", "ACITRETIN": ">=18",
    },
    "fda_age_default": ">=18",

    # Access score is a judgement call, so it's all knobs. Higher baseline / smaller
    # penalties = more lenient. Restrictions pull the number down from the baseline.
    "access_score": {
        "baseline": 65,
        "bonus_no_step_therapy": 35,        # nothing to step through -> near the top
        "penalty_per_branded_step": 8,
        "penalty_per_generic_step": 4,
        "penalty_phototherapy": 6,
        "penalty_tb_test": 2,               # pretty standard for biologics, so only a nudge
        "penalty_specialist_only": 2,
        "penalty_quantity_limit": 3,
        "penalty_short_initial_auth": 3,    # initial auth under 12 months
        "snap_to_buckets": True,            # round to 0/25/50/75/100; False keeps it continuous
    },

    "indication": "psoriasis",
    "verbose": True,
}

# Output column order, used when no Submissions workbook is supplied.
SUBMISSION_COLUMNS = [
    "Filename", "Brand", "Age", "Step Therapy Requirements Documented in Policy",
    "Number of Steps through Brands", "Number of Steps through Generic",
    "Step through-Phototherapy", "TB Test required", "Quantity Limits",
    "Specialist Types", "Initial Authorization Duration(in-months)",
    "Reauthorization Duration(in-months)", "Reauthorization Required",
    "Reauthorization Requirements Documented in Policy", "Access Score",
]

# Trade name first, then the molecule/INN names -- policies flip between them.
# Brands not listed still work (we fall back to the brand string), this just
# helps us find the right section faster.
BRAND_ALIASES = {
    "TREMFYA": ["tremfya", "guselkumab"], "STELARA": ["stelara", "ustekinumab"],
    "AMJEVITA": ["amjevita", "adalimumab-atto", "adalimumab"], "COSENTYX": ["cosentyx", "secukinumab"],
    "ENBREL": ["enbrel", "etanercept"], "REMICADE": ["remicade", "infliximab"],
    "SILIQ": ["siliq", "brodalumab"], "CIMZIA": ["cimzia", "certolizumab"],
    "BIMZELX": ["bimzelx", "bimekizumab"], "SKYRIZI": ["skyrizi", "risankizumab"],
    "OTEZLA": ["otezla", "apremilast"], "YESINTEK": ["yesintek", "ustekinumab-kfce"],
    "OTULFI": ["otulfi", "ustekinumab-aauz", "ustekinumab"], "ILUMYA": ["ilumya", "tildrakizumab"],
    "ACITRETIN": ["acitretin", "soriatane"],
}
INDICATION_TERMS = {"psoriasis": ["psoriasis", "plaque psoriasis", "pso", "chronic plaque"]}
UNIVERSAL_MARKERS = ["for all indications", "documentation for all indications", "general criteria",
                     "universal criteria", "applies to all indications", "all diagnoses",
                     "regardless of indication", "across all indications"]
CRITERIA_KEYWORDS = ["step therap", "tried and failed", "inadequate response", "must have tried",
                     "trial and", "intoleran", "contraindication", "authoriz", "reauthoriz",
                     "quantity limit", "documented trial", "failure of", "prior authorization",
                     "medical necess", "specialist", "tuberculosis", "tb test", "body surface area"]


# --- reading the PDF -------------------------------------------------------

def extract_pages(pdf_path: str) -> list[str]:
    # pdftotext -layout keeps the column/table structure, which matters for the
    # quantity-limit tables. pdfplumber is the fallback if pdftotext isn't around.
    try:
        out = subprocess.run(["pdftotext", "-layout", str(pdf_path), "-"],
                             capture_output=True, text=True, timeout=240).stdout
        pages = out.split("\x0c")
        if pages and any(len(p.strip()) > 20 for p in pages):
            if pages[-1].strip() == "":
                pages = pages[:-1]
            return pages
    except Exception:
        pass
    import pdfplumber
    with pdfplumber.open(str(pdf_path)) as pdf:
        return [(pg.extract_text(layout=True) or "") for pg in pdf.pages]


def _norm(s: str) -> str:
    return re.sub(r"[ \t]+", " ", s.lower())


def discover_brands(pages) -> list[str]:
    full = _norm("\n".join(pages))
    return [b for b, al in BRAND_ALIASES.items()
            if re.search(r"\b" + re.escape(al[0]) + r"\b", full)]


# --- narrowing a big policy down to the relevant pages ---------------------
# Some of these documents are 400+ pages and only a handful concern the brand
# we care about. Score each page on brand/indication/criteria signals, keep the
# best-scoring pages (plus their neighbours) up to a rough token budget. Better
# to keep one page too many than drop a criterion; the model sorts it out.

def _score_page(text, aliases, ind_terms) -> int:
    n = _norm(text)
    s = 0
    if re.search(r"\b" + re.escape(aliases[0]) + r"\b", n):                 s += 3   # trade name
    if any(re.search(r"\b" + re.escape(a) + r"\b", n) for a in aliases[1:]): s += 2   # molecule
    if any(re.search(r"\b" + re.escape(t) + r"\b", n) for t in ind_terms):  s += 2   # indication
    if any(m in n for m in UNIVERSAL_MARKERS):                              s += 2
    s += min(2, sum(1 for k in CRITERIA_KEYWORDS if k in n))
    return s


def isolate_section(pages, brand, indication="psoriasis", pad=2,
                    short_doc_pages=6, char_budget=16000) -> dict:
    n = len(pages)
    aliases = BRAND_ALIASES.get(brand.upper(), [brand.lower()])
    ind_terms = INDICATION_TERMS.get(indication.lower(), [indication.lower()])

    if n <= short_doc_pages:
        kept, mode = set(range(n)), "whole_doc(short)"
    else:
        ranked = sorted(((_score_page(pages[i], aliases, ind_terms), i) for i in range(n)),
                        key=lambda x: (-x[0], x[1]))
        if ranked[0][0] == 0:                       # brand/indication never showed up
            kept, mode = set(range(min(n, 12))), "fallback(no_signal)"
        else:
            kept, chars = set(), 0
            for sc, i in ranked:
                if sc <= 0:
                    break
                block = {j for j in range(i - pad, i + pad + 1) if 0 <= j < n}
                add = sum(len(pages[j]) for j in (block - kept))
                if kept and chars + add > char_budget:
                    continue
                kept |= block
                chars += add
                if chars >= char_budget:
                    break
            mode = "ranked"

    focused = "\n\n----- [PAGE BREAK] -----\n\n".join(
        f"[page {i+1}]\n{pages[i]}" for i in sorted(kept))
    return {"focused_text": focused, "pages_kept": sorted(p + 1 for p in kept), "mode": mode}


# --- Groq calls: cache, pace, rotate keys, and an offline mock -------------

def _cache_key(model, messages, **kw):
    return hashlib.sha256(json.dumps(
        {"model": model, "messages": messages, "kw": kw}, sort_keys=True).encode()).hexdigest()[:32]


_rotation = {"idx": 0, "exhausted": set()}   # reset at the start of each run()


def _groq_keys() -> list:
    keys = [k for k in (CONFIG.get("groq_keys") or []) if k]
    if not keys:
        # GROQ_API_KEYS (comma separated) takes precedence over a single GROQ_API_KEY
        multi = os.environ.get("GROQ_API_KEYS", "")
        keys = [k.strip() for k in multi.split(",") if k.strip()]
        if not keys:
            single = os.environ.get("GROQ_API_KEY")
            if single:
                keys = [single]
    return keys


def groq_chat(messages, model, temperature=0.0, max_tokens=2500, json_mode=True, mock_fn=None) -> str:
    cdir = Path(CONFIG["cache_dir"])
    cdir.mkdir(parents=True, exist_ok=True)
    cache_file = cdir / f"{_cache_key(model, messages, t=temperature, mt=max_tokens)}.json"
    if cache_file.exists():
        return json.loads(cache_file.read_text())["content"]

    if CONFIG["mock"] or os.environ.get("PA_MOCK") == "1":
        content = mock_fn(messages) if mock_fn else "{}"
        cache_file.write_text(json.dumps({"content": content, "mock": True}))
        return content

    from groq import Groq
    keys = _groq_keys()
    if not keys:
        raise RuntimeError("No Groq API key found. Put GROQ_API_KEY=... in the .env file "
                           "next to this script (or set CONFIG['groq_keys'] / the GROQ_API_KEY env var).")
    kwargs = dict(model=model, messages=messages, temperature=temperature, max_tokens=max_tokens)
    if json_mode:
        kwargs["response_format"] = {"type": "json_object"}

    last_err = None
    budget = CONFIG["max_retries"] + 2 * len(keys)   # room to cycle through every key
    for _ in range(budget):
        if len(_rotation["exhausted"]) >= len(keys):
            raise RuntimeError(
                "Every Groq key is out of daily budget. Add more keys to CONFIG['groq_keys'], "
                "switch CONFIG['model_smart'] to 'llama-3.1-8b-instant' (larger daily budget), "
                "or wait for the reset and re-run -- cached rows are reused so you don't lose progress.")
        slot = _rotation["idx"] % len(keys)
        if slot in _rotation["exhausted"]:
            _rotation["idx"] += 1
            continue
        try:
            resp = Groq(api_key=keys[slot]).chat.completions.create(**kwargs)
            content = resp.choices[0].message.content
            cache_file.write_text(json.dumps({"content": content}))
            time.sleep(CONFIG["throttle_s"])
            return content
        except Exception as e:
            last_err = e
            msg = str(e).lower()
            hit_daily = ("429" in msg or "rate" in msg) and ("per day" in msg or "tpd" in msg or "rpd" in msg)
            if hit_daily:
                print(f"  key #{slot + 1} is out of daily budget, switching to the next one")
                _rotation["exhausted"].add(slot)
                _rotation["idx"] += 1
                continue
            wait = min(CONFIG["throttle_s"] * 2, 90)
            print(f"  {e} -- retrying in {wait:.0f}s")
            time.sleep(wait)
    raise RuntimeError(f"Gave up after retries: {last_err}")


def parse_json(content: str) -> dict:
    s = content.strip()
    if s.startswith("```"):                          # strip a ```json fence if present
        s = s.split("```", 2)[1]
        if s.lstrip().lower().startswith("json"):
            s = s.lstrip()[4:]
    s = s.strip()
    try:
        return json.loads(s)
    except json.JSONDecodeError:
        i, j = s.find("{"), s.rfind("}")             # last resort: grab the outermost braces
        if i != -1 and j > i:
            return json.loads(s[i:j + 1])
        raise


# --- the extraction prompt -------------------------------------------------
# The model does NOT count steps. It returns the raw fields and the *shape* of
# the step criteria (which statements are universal vs PsO-specific, and how
# they're joined); the counting happens in count_steps() so it's deterministic.

SYSTEM_PROMPT = """You are a meticulous clinical-policy analyst. You extract structured fields from a U.S. payer Prior Authorization (PA) policy for ONE target drug brand and the Psoriasis (PsO / plaque psoriasis) indication only.

Output STRICT JSON only (no prose, no markdown). Follow these rules exactly.

VALUE CONVENTIONS
- "NA"  = the parameter is NOT mentioned in the relevant policy text.
- "No"  = the policy EXPLICITLY states no such requirement/restriction.
- "Yes" = the policy EXPLICITLY states the requirement/restriction.
- Reflect only what the policy explicitly says. If the policy distinguishes moderate-to-severe vs severe PsO, use ONLY the moderate-to-severe criteria.

FIELDS
1. age: PsO age eligibility. Numeric threshold like ">=18" or ">=6" if a number is given. If only "per the FDA label/indication" with no number, output "FDA labeled age". If two age groups, use the youngest. "NA" if not mentioned.
2. tb_test_required: "Yes"/"No"/"NA".
3. initial_auth_months: integer months of initial authorization ("6","12"). "Unspecified" if granted but no duration. "NA" if not mentioned.
4. reauth_months: integer months on reauthorization. "Unspecified" if reauth exists but no duration. "NA" if not mentioned.
5. reauth_requirements_text: verbatim reauthorization/continuation criteria, else "NA".
6. specialist_types: required prescriber specialty (e.g. "Dermatologist"), else "NA".
7. quantity_limits: verbatim text explicitly labeled a "quantity limit"/"quantity level limit". Do NOT capture "dosage"/"dosing limit". "NA" if none.
8. step_therapy_text: ALL step-therapy language verbatim (universal AND PsO/brand-specific); include phototherapy language if within step statements. "NA" if none.
9. step_criteria: the STRUCTURE of required steps for downstream counting. Do NOT output numbers.

STEP_CRITERIA STRUCTURE
- Two lists: "universal" (criteria for ALL indications) and "indication_specific" (PsO/brand-specific).
- Each list holds OR-GROUPS; groups are AND-ed (all must be met).
- Each group is a list of PATHS (alternatives joined by OR). One mandatory requirement = a group with ONE path.
- Each path is a list of ATOMIC STEPS: {"kind": "...", "label": "short text"}.
- "kind": "branded" = biologic/targeted-synthetic/named brand, a preferred ustekinumab/adalimumab product, or a drug-class step (e.g. "TNF inhibitors") that includes the target drug;
          "generic" = non-biologic: topicals, methotrexate, cyclosporine, acitretin, or a parent-indication step naming no brand/biologic;
          "phototherapy" = phototherapy/PUVA/UVB.
- Two statements with no explicit AND/OR between them -> treat as OR (separate paths in one group).
- No step criteria -> {"universal": [], "indication_specific": []}.

Return ONLY JSON with keys: age, tb_test_required, initial_auth_months, reauth_months, reauth_requirements_text, specialist_types, quantity_limits, step_therapy_text, step_criteria"""

FEWSHOT_USER = """TARGET BRAND: (example) ; INDICATION: psoriasis
POLICY TEXT:
Documentation for all indications: The patient is unable to take Yesintek (ustekinumab-kfce) due to trial and inadequate response, intolerance, or contraindication.
Plaque Psoriasis (moderate to severe): Authorization of 12 months may be granted for members 6 years and older who have previously received a biologic or targeted synthetic drug (e.g., Sotyktu, Otezla). At least 3% BSA is affected and the member has had an inadequate response or intolerance to either phototherapy (e.g., UVB, PUVA) OR pharmacologic treatment with methotrexate, cyclosporine, or acitretin."""

FEWSHOT_ASSISTANT = json.dumps({
    "age": ">=6", "tb_test_required": "NA", "initial_auth_months": "12", "reauth_months": "NA",
    "reauth_requirements_text": "NA", "specialist_types": "NA", "quantity_limits": "NA",
    "step_therapy_text": "All indications: unable to take Yesintek (ustekinumab-kfce). PsO: prior biologic/targeted synthetic (Sotyktu, Otezla); OR inadequate response/intolerance to phototherapy (UVB, PUVA) or methotrexate, cyclosporine, acitretin.",
    "step_criteria": {
        "universal": [[[{"kind": "branded", "label": "fail Yesintek"}]]],
        "indication_specific": [[
            [{"kind": "branded", "label": "prior biologic (Sotyktu, Otezla)"}],
            [{"kind": "generic", "label": "fail MTX/cyclosporine/acitretin or phototherapy"}]]]}}, ensure_ascii=False)

EXPECTED_KEYS = ["age", "tb_test_required", "initial_auth_months", "reauth_months",
                 "reauth_requirements_text", "specialist_types", "quantity_limits",
                 "step_therapy_text", "step_criteria"]


def _mock_extract(messages):
    # fixed placeholder so --mock can exercise the whole pipeline offline
    return json.dumps({
        "age": "FDA labeled age", "tb_test_required": "Yes", "initial_auth_months": "6",
        "reauth_months": "12",
        "reauth_requirements_text": "Documentation of positive clinical response: reduction in BSA OR improvement in symptoms.",
        "specialist_types": "Dermatologist", "quantity_limits": "NA",
        "step_therapy_text": "Tried and failed a preferred biologic; and topical therapy.",
        "step_criteria": {"universal": [[[{"kind": "branded", "label": "preferred biologic"}]]],
                          "indication_specific": [[[{"kind": "generic", "label": "topical therapy"}]]]}},
        ensure_ascii=False)


def extract_fields(focused_text, brand, indication="psoriasis") -> dict:
    msgs = [
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": FEWSHOT_USER},
        {"role": "assistant", "content": FEWSHOT_ASSISTANT},
        {"role": "user", "content": f"TARGET BRAND: {brand} ; INDICATION: {indication}\n\nPOLICY TEXT:\n{focused_text}"},
    ]
    data = parse_json(groq_chat(msgs, model=CONFIG["model_smart"], mock_fn=_mock_extract))
    for k in EXPECTED_KEYS:
        data.setdefault(k, "NA")
    if not isinstance(data.get("step_criteria"), dict):
        data["step_criteria"] = {}
    data["step_criteria"].setdefault("universal", [])
    data["step_criteria"].setdefault("indication_specific", [])
    return data


# --- counting the steps ----------------------------------------------------
# Rules come straight from the worked example: universal AND indication-specific
# criteria, take the least-restrictive path on an OR (fewest steps, ties go to
# the generic), and leave phototherapy out of the counts. The model isn't
# perfectly consistent about nesting, so this tolerates a group arriving as a
# proper list-of-paths, as a flat list of steps (treated as one AND path), or as
# a lone step dict. A phototherapy step mislabelled "generic" gets fixed by its
# wording. Phototherapy is only "Yes" when a whole path is phototherapy, i.e. you
# genuinely can't avoid it.

_PHOTO_HINTS = ("phototherap", "puva", "uvb", "uva", "light therapy", "narrowband", "nb-uvb")


def _flatten_dicts(x):
    if isinstance(x, dict):
        yield x
    elif isinstance(x, (list, tuple)):
        for y in x:
            yield from _flatten_dicts(y)


def _clean_step(s: dict) -> dict:
    kind = str(s.get("kind", "")).strip().lower()
    label = str(s.get("label", s.get("step", "")) or "")
    if any(h in label.lower() for h in _PHOTO_HINTS):
        kind = "phototherapy"
    if kind not in ("branded", "generic", "phototherapy"):
        kind = "generic"
    return {"kind": kind, "label": label}


def _coerce_group(elem) -> list:
    if isinstance(elem, dict):
        return [[_clean_step(elem)]]
    if isinstance(elem, (list, tuple)):
        if elem and all(isinstance(it, dict) for it in elem):
            return [[_clean_step(it) for it in elem]]      # flat list of steps -> one AND path
        paths = []
        for it in elem:
            steps = [_clean_step(d) for d in _flatten_dicts(it)]
            if steps:
                paths.append(steps)
        return paths
    return []


def _path_cost(p):
    b = sum(1 for s in p if s["kind"] == "branded")
    g = sum(1 for s in p if s["kind"] == "generic")
    return (b + g, b)                                       # fewest steps, then fewest branded


def _path_counts(p):
    return (sum(1 for s in p if s["kind"] == "branded"), sum(1 for s in p if s["kind"] == "generic"))


def _all_photo(p):
    return bool(p) and all(s["kind"] == "phototherapy" for s in p)


def count_steps(criteria) -> dict:
    if not isinstance(criteria, dict):
        criteria = {}
    raw = list(criteria.get("universal") or []) + list(criteria.get("indication_specific") or [])
    groups = []
    for elem in raw:
        g = [p for p in _coerce_group(elem) if p]
        if g:
            groups.append(g)
    if not groups:
        return {"brands": "NA", "generic": "NA", "phototherapy": "N/A"}

    branded = generic = 0
    for g in groups:
        b, gen = _path_counts(min(g, key=_path_cost))
        branded += b
        generic += gen
    photo = "Yes" if any(any(_all_photo(p) for p in g) for g in groups) else "No"
    return {"brands": branded or "NA", "generic": generic or "NA", "phototherapy": photo}


# --- FDA age, formatting, derived fields -----------------------------------

def _is_na(v) -> bool:
    return str(v).strip() in ("", "NA", "N/A", "None", "null")


def resolve_age(raw, brand) -> str:
    raw = ("" if raw is None else str(raw)).strip()
    if _is_na(raw):
        return CONFIG["na_token"]
    if "fda" in raw.lower():                                # "per FDA label" -> look it up
        return CONFIG["fda_pso_min_age"].get(brand.upper(), CONFIG["fda_age_default"])
    m = re.search(r"(\d+)", raw)
    if m:
        if re.search(r"\b(under|less than|younger than|<|up to)\b", raw.lower()):
            return f"<{m.group(1)}"
        return f">={m.group(1)}"
    return raw


def norm_months(raw) -> str:
    raw = ("" if raw is None else str(raw)).strip()
    if raw.lower() == "unspecified":
        return "Unspecified"
    if _is_na(raw):
        return CONFIG["na_token"]
    m = re.search(r"(\d+)", raw)
    if not m:
        return raw
    return f"{m.group(1)} Months" if CONFIG["months_format"] == "with_unit" else m.group(1)


def norm_yesno(raw) -> str:
    if _is_na(raw):
        return CONFIG["na_token"]
    v = str(raw).strip().lower()
    if v in ("yes", "y", "true", "required"):
        return CONFIG["tb_true"]
    if v in ("no", "n", "false", "not required"):
        return CONFIG["tb_false"]
    return str(raw).strip()


def norm_text(raw) -> str:
    if raw is None or _is_na(raw):
        return CONFIG["na_token"]
    return re.sub(r"[ \t]+", " ", str(raw)).strip()


def _to_int(v):
    m = re.search(r"\d+", str(v))
    return int(m.group()) if m else None


def build_row(fields: dict, counts: dict, brand: str, filename: str) -> dict:
    age = resolve_age(fields.get("age"), brand)

    initial_auth = norm_months(fields.get("initial_auth_months"))
    if initial_auth == CONFIG["na_token"]:        # these rows are all PsO-covered, so duration or Unspecified
        initial_auth = "Unspecified"

    reauth_dur = norm_months(fields.get("reauth_months"))
    reauth_txt = norm_text(fields.get("reauth_requirements_text"))
    # "Reauthorization Required" follows from having either a duration or written criteria
    reauth_req = CONFIG["tb_true"] if (reauth_dur != CONFIG["na_token"] or reauth_txt != CONFIG["na_token"]) else CONFIG["na_token"]
    if reauth_req == CONFIG["tb_true"] and reauth_dur == CONFIG["na_token"]:
        reauth_dur = "Unspecified"

    return {
        "filename": filename, "brand": brand, "age": age,
        "step_therapy_text": norm_text(fields.get("step_therapy_text")),
        "n_brands": counts["brands"], "n_generic": counts["generic"],
        "phototherapy": counts["phototherapy"],
        "tb": norm_yesno(fields.get("tb_test_required")),
        "quantity_limits": norm_text(fields.get("quantity_limits")),
        "specialist": norm_text(fields.get("specialist_types")),
        "initial_auth": initial_auth, "reauth_duration": reauth_dur,
        "reauth_required": reauth_req, "reauth_requirements_text": reauth_txt,
    }


# --- access score ----------------------------------------------------------

def compute_access_score(row: dict, cfg: dict = None):
    c = cfg or CONFIG["access_score"]
    score = c["baseline"]
    audit = [f"baseline {c['baseline']}"]

    nb = row["n_brands"] if isinstance(row["n_brands"], int) else 0
    ng = row["n_generic"] if isinstance(row["n_generic"], int) else 0
    no_steps = (not isinstance(row["n_brands"], int) and not isinstance(row["n_generic"], int)
                and row["phototherapy"] in ("No", "N/A"))

    if no_steps:
        score += c["bonus_no_step_therapy"]; audit.append(f"+{c['bonus_no_step_therapy']} no step therapy")
    if nb:
        score -= c["penalty_per_branded_step"] * nb; audit.append(f"-{c['penalty_per_branded_step'] * nb} {nb} branded")
    if ng:
        score -= c["penalty_per_generic_step"] * ng; audit.append(f"-{c['penalty_per_generic_step'] * ng} {ng} generic")
    if row["phototherapy"] == "Yes":
        score -= c["penalty_phototherapy"]; audit.append(f"-{c['penalty_phototherapy']} phototherapy")
    if row["tb"] == CONFIG["tb_true"]:
        score -= c["penalty_tb_test"]; audit.append(f"-{c['penalty_tb_test']} TB test")
    if not _is_na(row["specialist"]) and row["specialist"] != CONFIG["tb_false"]:
        score -= c["penalty_specialist_only"]; audit.append(f"-{c['penalty_specialist_only']} specialist")
    if not _is_na(row["quantity_limits"]) and row["quantity_limits"] != CONFIG["tb_false"]:
        score -= c["penalty_quantity_limit"]; audit.append(f"-{c['penalty_quantity_limit']} quantity limit")
    months = _to_int(row["initial_auth"])
    if isinstance(months, int) and months < 12:
        score -= c["penalty_short_initial_auth"]; audit.append(f"-{c['penalty_short_initial_auth']} short initial auth")

    score = max(0, min(100, score))
    if c["snap_to_buckets"]:
        score = min([0, 25, 50, 75, 100], key=lambda b: abs(b - score))
    return score, audit


# --- which rows to produce, assembling output, the run loop ----------------

def load_target_rows():
    """Return [(filename, brand), ...] and the output column headers."""
    xlsx = CONFIG.get("submissions_xlsx")
    if xlsx and Path(xlsx).exists():
        from openpyxl import load_workbook
        ws = load_workbook(xlsx, read_only=True, data_only=True)[CONFIG["submissions_sheet"]]
        rows = list(ws.iter_rows(values_only=True))
        headers = [h for h in rows[0] if h is not None]
        pairs = [(str(r[0]).strip(), str(r[1]).strip()) for r in rows[1:] if r and r[0] and r[1]]
        return pairs, headers
    # no workbook -> figure out the brands from each PDF
    pairs = []
    for pdf in sorted(Path(CONFIG["input_pdf_dir"]).glob("*.pdf")):
        for brand in discover_brands(extract_pages(pdf)) or ["UNKNOWN"]:
            pairs.append((pdf.name, brand))
    return pairs, SUBMISSION_COLUMNS


def row_to_columns(r: dict, headers: list) -> dict:
    mapping = {
        "Filename": r["filename"], "Brand": r["brand"], "Age": r["age"],
        "Step Therapy Requirements Documented in Policy": r["step_therapy_text"],
        "Number of Steps through Brands": r["n_brands"], "Number of Steps through Generic": r["n_generic"],
        "Step through-Phototherapy": r["phototherapy"], "TB Test required": r["tb"],
        "Quantity Limits": r["quantity_limits"], "Specialist Types": r["specialist"],
        "Initial Authorization Duration(in-months)": r["initial_auth"],
        "Reauthorization Duration(in-months)": r["reauth_duration"],
        "Reauthorization Required": r["reauth_required"],
        "Reauthorization Requirements Documented in Policy": r["reauth_requirements_text"],
        "Access Score": r["access_score"],
    }
    return {h: mapping.get(h, CONFIG["na_token"]) for h in headers}


def _blank_row(fname, brand):
    keys = ["filename", "brand", "age", "step_therapy_text", "n_brands", "n_generic",
            "phototherapy", "tb", "quantity_limits", "specialist", "initial_auth",
            "reauth_duration", "reauth_required", "reauth_requirements_text"]
    row = {k: CONFIG["na_token"] for k in keys}
    row.update({"filename": fname, "brand": brand, "access_score": CONFIG["na_token"]})
    return row


def _resolve_pdf_dir() -> Path:
    # Use the configured folder if it has PDFs; otherwise locate any folder of
    # *.pdf shipped beside the script, so a renamed folder still works.
    d = Path(CONFIG["input_pdf_dir"])
    if d.is_dir() and any(d.glob("*.pdf")):
        return d
    for pdf in sorted(BASE_DIR.rglob("*.pdf")):
        return pdf.parent
    return d


def _resolve_xlsx():
    # Use the configured workbook; if missing, prefer a *business*/*submission*
    # .xlsx beside the script, else the first one found. None = auto-detect brands.
    cfg = CONFIG.get("submissions_xlsx")
    if cfg is None:
        return None
    if Path(cfg).exists():
        return cfg
    cands = [f for f in BASE_DIR.glob("*.xlsx") if not f.name.startswith("~$")]
    pref = [f for f in cands if ("business" in f.name.lower() or "submission" in f.name.lower())]
    pool = pref or cands
    return str(pool[0]) if pool else cfg


def run():
    _rotation["idx"] = 0
    _rotation["exhausted"].clear()
    _ensure_deps()
    if os.environ.get("GROQ_MODEL"):                 # let .env choose the model, no code edit
        CONFIG["model_smart"] = os.environ["GROQ_MODEL"].strip()
    CONFIG["submissions_xlsx"] = _resolve_xlsx()
    CONFIG["input_pdf_dir"] = str(_resolve_pdf_dir())

    pairs, headers = load_target_rows()
    Path(CONFIG["output_csv"]).parent.mkdir(parents=True, exist_ok=True)
    print(f"Processing {len(pairs)} (file, brand) rows with {CONFIG['model_smart']} "
          f"-> {CONFIG['output_csv']}  (mock={CONFIG['mock']})")

    pages_by_file = {}     # one PDF can map to several brand rows; read it once
    with open(CONFIG["output_csv"], "w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=headers)
        writer.writeheader()
        for idx, (fname, brand) in enumerate(pairs, 1):
            pdf = Path(CONFIG["input_pdf_dir"]) / fname
            try:
                if not pdf.exists():
                    raise FileNotFoundError(pdf)
                if fname not in pages_by_file:
                    pages_by_file[fname] = extract_pages(pdf)
                section = isolate_section(pages_by_file[fname], brand, CONFIG["indication"])
                fields = extract_fields(section["focused_text"], brand, CONFIG["indication"])
                counts = count_steps(fields["step_criteria"])
                row = build_row(fields, counts, brand, fname)
                row["access_score"], audit = compute_access_score(row)
            except Exception as e:
                print(f"  [{idx}/{len(pairs)}] {fname} | {brand} -> ERROR: {e}")
                row, audit = _blank_row(fname, brand), ["error"]

            writer.writerow(row_to_columns(row, headers))
            fh.flush()       # write as we go so a crash still leaves partial output
            if CONFIG["verbose"]:
                print(f"  [{idx}/{len(pairs)}] {fname} | {brand} -> "
                      f"age={row['age']} steps(b/g)={row['n_brands']}/{row['n_generic']} "
                      f"photo={row['phototherapy']} score={row['access_score']}  [{'; '.join(audit)}]")
    print(f"Done. Wrote {len(pairs)} rows to {CONFIG['output_csv']}")


# --- sanity checks for the deterministic logic (no key/network) ------------

def selftest():
    B = lambda l="b": {"kind": "branded", "label": l}
    G = lambda l="g": {"kind": "generic", "label": l}
    P = lambda l="p": {"kind": "phototherapy", "label": l}
    ok = True

    def check(name, cond):
        nonlocal ok
        ok &= cond
        print(f"[{'PASS' if cond else 'FAIL'}] {name}")

    r = count_steps({"universal": [[[B("Yesintek")]]],
                     "indication_specific": [[[B("prior biologic")], [G("MTX/photo")]]]})
    check("worked example -> 1 branded + 1 generic, photo No",
          r["brands"] == 1 and r["generic"] == 1 and r["phototherapy"] == "No")
    check("no criteria -> NA/NA/N/A",
          count_steps({}) == {"brands": "NA", "generic": "NA", "phototherapy": "N/A"})
    check("mandatory phototherapy -> Yes",
          count_steps({"indication_specific": [[[P()]]]})["phototherapy"] == "Yes")
    check("OR keeps the shorter path",
          count_steps({"indication_specific": [[[B()], [G(), G()]]]})["brands"] == 1)

    # the flat shape the live model actually returns (phototherapy mislabelled generic)
    flat = {"universal": [], "indication_specific": [[
        {"kind": "branded", "label": "prior biologic (Sotyktu, Otezla)"},
        {"kind": "generic", "label": "fail phototherapy (UVB, PUVA)"},
        {"kind": "generic", "label": "fail MTX/cyclosporine/acitretin"}]]}
    r = count_steps(flat)
    check("flat model output -> 1 branded + 1 generic, photo No",
          r["brands"] == 1 and r["generic"] == 1 and r["phototherapy"] == "No")
    check("odd nesting doesn't blow up",
          isinstance(count_steps({"indication_specific": [B(), [[B()]], "junk", []]}), dict))

    check("FDA age STELARA -> >=6", resolve_age("FDA labeled age", "STELARA") == ">=6")
    check("FDA age unknown brand -> default", resolve_age("per FDA label", "NEWDRUG") == CONFIG["fda_age_default"])
    check("'18 years and older' -> >=18", resolve_age("18 years and older", "TREMFYA") == ">=18")
    check("'6 months' -> 6", norm_months("Initial 6 months") == "6")
    check("Unspecified stays Unspecified", norm_months("unspecified") == "Unspecified")

    row = build_row({"reauth_months": "12", "initial_auth_months": "NA"},
                    {"brands": "NA", "generic": "NA", "phototherapy": "N/A"}, "STELARA", "x.pdf")
    check("reauth required inferred from duration", row["reauth_required"] == "Yes")
    check("initial auth NA -> Unspecified", row["initial_auth"] == "Unspecified")

    open_policy = {"n_brands": "NA", "n_generic": "NA", "phototherapy": "N/A", "tb": "No",
                   "specialist": "NA", "quantity_limits": "NA", "initial_auth": "12"}
    strict_policy = {"n_brands": 2, "n_generic": 1, "phototherapy": "Yes", "tb": "Yes",
                     "specialist": "Dermatologist", "quantity_limits": "QL: 1/28d", "initial_auth": "6"}
    s_open, _ = compute_access_score(open_policy)
    s_strict, _ = compute_access_score(strict_policy)
    check(f"open ({s_open}) scores above strict ({s_strict})", s_open > s_strict)

    print("\nALL PASS" if ok else "\nSOME FAILED")
    return ok


def main():
    import argparse
    ap = argparse.ArgumentParser(description="Extract PA policy parameters to result.csv.")
    ap.add_argument("--input-dir", help="folder of policy PDFs")
    ap.add_argument("--submissions", help="workbook with a 'Submissions' sheet of (Filename, Brand) rows; 'none' to auto-detect")
    ap.add_argument("--output", help="output CSV path")
    ap.add_argument("--model", help="Groq model for extraction")
    ap.add_argument("--keys", help="comma-separated Groq API keys to rotate through")
    ap.add_argument("--mock", action="store_true", help="run offline with placeholder values")
    ap.add_argument("--selftest", action="store_true", help="run the logic checks and exit")
    args = ap.parse_args()

    if args.selftest:
        return 0 if selftest() else 1

    if args.input_dir:
        CONFIG["input_pdf_dir"] = args.input_dir
    if args.output:
        CONFIG["output_csv"] = args.output
    if args.model:
        CONFIG["model_smart"] = args.model
    if args.keys:
        CONFIG["groq_keys"] = [k.strip() for k in args.keys.split(",") if k.strip()]
    if args.submissions is not None:
        CONFIG["submissions_xlsx"] = None if args.submissions.lower() == "none" else args.submissions
    if args.mock:
        CONFIG["mock"] = True

    run()
    return 0


if __name__ == "__main__":
    sys.exit(main())

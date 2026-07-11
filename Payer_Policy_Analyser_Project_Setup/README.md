# Prior-Authorization Policy Extraction

Extracts the 12 prior-authorization parameters plus a composite Access Score
from psoriasis payer-policy PDFs and writes them to `output/result.csv`.

## Driver file

**`pa_pipeline.py`** — this is the file to run.

## Folder layout (self-contained; every path is relative)

```
.
├── README.md
├── requirements.txt
├── .env                     <- put your Groq API key here
├── pa_pipeline.py           <- DRIVER (run this)
├── PA_Business_Rules.xlsx   <- its "Submissions" sheet defines the output rows
├── pdfs/                    <- all policy PDFs
└── output/
    └── result.csv           <- created by the run
```

All paths are resolved relative to `pa_pipeline.py`, so the project runs from
any working directory with no edits. The PDF folder and the workbook are
auto-located even if renamed.

## How to run

```bash
# 1. install dependencies (Python 3.10+)
pip install -r requirements.txt

# 2. add your Groq key to .env  ->  GROQ_API_KEY=gsk_your_key_here
#    (free key, no card: https://console.groq.com)

# 3. run the driver
python pa_pipeline.py

# 4. read the output
#    output/result.csv
```

No arguments and no code changes are required.

## Credentials (`.env`)

| Variable         | Required | Purpose                                                        |
|------------------|----------|----------------------------------------------------------------|
| `GROQ_API_KEY`   | yes      | Your Groq API key.                                             |
| `GROQ_API_KEYS`  | no       | Comma-separated keys to rotate, for a larger daily budget.    |
| `GROQ_MODEL`     | no       | Override the extraction model.                                |

## Model and runtime

- Default model: `llama-3.3-70b-versatile`, for the strongest extraction.
- If you run this on a **free-tier** key instead, set
  `GROQ_MODEL=llama-3.1-8b-instant` in `.env` — the 70B free tier is capped near
  100k tokens/day and will not finish the full set in one run, whereas the 8B
  model completes on a single free key.
- The run calls the Groq cloud API, so internet access to `api.groq.com` is
  required. Calls are paced (~22s apart) to respect free-tier rate limits and
  are cached under `.pa_cache`, so an interrupted run resumes instead of
  restarting.
- Expect roughly 25–40 minutes for the full set at the default pacing.


## Output

`output/result.csv`, one row per (Filename, Brand) in the workbook's
`Submissions` sheet, with columns: Filename, Brand, Age, Step Therapy
Requirements Documented in Policy, Number of Steps through Brands, Number of
Steps through Generic, Step through-Phototherapy, TB Test required, Quantity
Limits, Specialist Types, Initial Authorization Duration(in-months),
Reauthorization Duration(in-months), Reauthorization Required, Reauthorization
Requirements Documented in Policy, Access Score.

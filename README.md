# Procurement Parser

This repository contains the parser code and the minimum bundled input assets needed to run the `--nolot-nomeat` mode.

## Local API setup (kept off GitHub)

Use environment variables (recommended), or create a local-only `config.local.py`.

PowerShell example:

```powershell
$env:OPENAI_API_KEY="your-openai-key"
$env:ANTHROPIC_API_KEY="your-anthropic-key"
```

Optional local file:

1. Copy `config.local.example.py` to `config.local.py`
2. Fill in your keys there

`config.local.py` is git-ignored and will stay local.

## Included crucial inputs

- `inventory.xlsx`
- `normalization_overrides.csv`
- `nolot_nomeat/eis_slim.csv`
- `nolot_nomeat/extraction_prompt_nomeat_nolot_lean_v2.md`

## Basic run

```powershell
python extraction_v4.py --nolot-nomeat --docs-path "C:\path\to\downloads" --inventory inventory.xlsx
```

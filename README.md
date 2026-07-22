# BOE Intelligence Studio — Fixed Streamlit Package

This package fixes `ModuleNotFoundError: No module named Extract_BoE_2026`.

## Recommended deployment

Upload the complete folder to GitHub and use this Streamlit main file:

```text
BOE_Excel_Extraction.py
```

The app first loads the unchanged `Extract_BoE_2026.py` beside it. If that file is missing, it automatically uses an exact embedded copy of the same original source, so the app still starts.

## Files

- `BOE_Excel_Extraction.py` — standalone-safe Streamlit interface
- `Extract_BoE_2026.py` — original extractor, unchanged
- `requirements.txt` — Python dependencies
- `.streamlit/config.toml` — theme settings

## GitHub structure

```text
repository-root/
├── .streamlit/
│   └── config.toml
├── BOE_Excel_Extraction.py
├── Extract_BoE_2026.py
└── requirements.txt
```

Python filenames are case-sensitive on Streamlit Cloud. Do not rename `Extract_BoE_2026.py` unless you use the standalone fallback main file above.

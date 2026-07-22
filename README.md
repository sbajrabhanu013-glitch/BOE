# BOE Intelligence Studio

## Files

- `BOE_Advanced_UI.py` — advanced Streamlit UI and validation layer
- `Extract_BoE_2026.py` — original extraction engine, preserved unchanged
- `requirements.txt` — Python dependencies
- `.streamlit/config.toml` — dark presentation theme

## Run locally

```bash
pip install -r requirements.txt
streamlit run BOE_Advanced_UI.py
```

## Streamlit Community Cloud

Use this as the main file path:

```text
BOE_Advanced_UI.py
```

Keep `Extract_BoE_2026.py` in exactly the same repository folder. The UI now shows a clear in-app diagnostic instead of crashing with a raw `ModuleNotFoundError` when the engine file is missing.

## Design note

The UI uses advanced CSS motion, glass panels, responsive layouts, animated gradients, quality gauges and custom result cards. It remains a Streamlit application; a fully custom React/Next.js frontend still provides deeper DOM-level control than Streamlit.

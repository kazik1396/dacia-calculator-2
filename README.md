# Dacia Price Calculator

Web app for calculating list prices of Dacia stock vehicles.

**Live app:** [Open on Streamlit Cloud](https://share.streamlit.io)

## Features
- Upload Excel stock file (Dacia mix models format)
- Automatic price matching: trim + motor + options + colour
- Edit prices manually before calculation
- Export results to formatted Excel with full breakdown
- Supports: Duster, Bigster, Jogger MY26

## Deploy to Streamlit Cloud (free)

1. Fork or upload this repo to GitHub
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Connect your GitHub repo
4. Set **Main file path** to `app.py`
5. Click Deploy — done!

## Local run

```bash
pip install streamlit openpyxl pandas
streamlit run app.py
```

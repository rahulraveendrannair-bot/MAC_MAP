# 📊 MacMap MFN Duty Extractor

Bulk-extract MFN applied tariffs from [Market Access Map](https://www.macmap.org) for thousands of HS codes.

## 🚀 Deploy to Streamlit Cloud (Free)

1. Fork this repo on GitHub
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Click **New app** → select your forked repo → `app.py`
4. Click **Deploy** — live in ~60 seconds

## 💻 Run Locally

```bash
pip install streamlit
streamlit run app.py
```

## 📖 How to Use

1. Open the app in your browser
2. **First:** Open [macmap.org](https://www.macmap.org) in another tab (establishes session)
3. Set **Reporter** (importer) and **Partner** (exporter) country codes
4. Upload your Excel file (needs a `Dutiable HS` column) or paste HS codes
5. Click **▶ Start Extraction**
6. Click **⬇ Export to Excel** when done

## ⚙️ Settings

| Field | Default | Description |
|-------|---------|-------------|
| Reporter | 498 | Importing country (Moldova) |
| Partner | 792 | Exporting country (Türkiye) |
| Concurrency | 5 | Parallel requests |
| Delay | 300ms | Pause between batches |

## 🌍 Common Country Codes

| Code | Country | Code | Country |
|------|---------|------|---------|
| 498 | Moldova | 792 | Türkiye |
| 276 | Germany | 840 | United States |
| 156 | China | 356 | India |
| 616 | Poland | 642 | Romania |

## 📝 Notes

- The app calls `macmap.org/api/results/customduties` directly from your browser
- Your macmap.org session cookie is used automatically
- Progress auto-saves — use **↩ Resume Checkpoint** if interrupted
- Supports Pause / Resume / Stop during extraction

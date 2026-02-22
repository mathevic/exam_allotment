# CU Exam Allotment System — Vercel Deployment

**Victoria Institution College, Centre 134**

## 🚀 Deploy to Vercel (Free Hobby Plan)

### Prerequisites
- [Vercel account](https://vercel.com) (free)
- [Vercel CLI](https://vercel.com/cli) or GitHub integration

### Option A — Deploy via Vercel CLI (recommended)

```bash
# 1. Install Vercel CLI
npm install -g vercel

# 2. Deploy from this folder
cd allotment_vercel
vercel

# Follow the prompts — accept all defaults
# Vercel will give you a live URL like: https://your-app.vercel.app
```

### Option B — Deploy via GitHub

1. Push this folder to a GitHub repository
2. Go to [vercel.com/new](https://vercel.com/new)
3. Import your repository
4. Vercel auto-detects `vercel.json` — click **Deploy**

---

## ⚠️ Important Limitations on Vercel Free Tier

| Feature | Status |
|---|---|
| PDF upload & parsing | ✅ Works |
| Room allotment generation | ✅ Works |
| TXT / CSV / Excel download | ✅ Works |
| PDF export (ReportLab) | ❌ Disabled (package too large for Vercel) |
| Word (.docx) export | ❌ Disabled |
| Photo extraction from PDFs | ❌ Disabled (memory limit) |
| **Session persistence** | ⚠️ In-memory only — resets on cold start |

### Why session data is ephemeral

Vercel serverless functions are **stateless** — each request may run in a fresh
container. Data uploaded in one request is accessible for subsequent requests
only as long as the same function instance is "warm" (usually a few minutes of
inactivity). For production use with persistence, connect a database:

- **Vercel KV** (Redis) — free tier available
- **Supabase** (Postgres) — free tier available
- **PlanetScale** (MySQL) — free tier available

---

## 🏃 Run Locally

```bash
pip install -r requirements.txt
uvicorn api.index:app --reload --port 8000
# Open: http://localhost:8000
```

---

## 📁 Project Structure

```
allotment_vercel/
├── vercel.json          ← Vercel routing config
├── requirements.txt     ← Python dependencies
├── api/
│   └── index.py        ← FastAPI backend (all logic)
└── public/
    └── index.html      ← Single-page frontend
```

---

## 🔄 Migration from Streamlit

| Streamlit Feature | Web App Equivalent |
|---|---|
| `st.file_uploader` | Drag-and-drop upload zone |
| `st.session_state` | Server-side session dict (in-memory) |
| `st.data_editor` | Inline-editable room config table |
| `st.download_button` | Download API endpoint |
| `st.expander` | Collapsible result cards |
| `st.metric` | Metric cards in header |
| Manual move widget | Move form in results panel |

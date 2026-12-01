---
title: Abdullah Wedding Guest Manager
emoji: 💌
colorFrom: blue
colorTo: indigo
sdk: streamlit
sdk_version: 1.38.0
app_file: app.py
pinned: false
---

# Abdullah's Wedding — Guest Management Dashboard

A Python (**Streamlit**) wedding guest management dashboard powered by an **Excel (`.xlsx`) database** (`data/wedding_guests.xlsx`) with automatic free cloud sync to a **Hugging Face Dataset**.

## Features
- **Excel Database (`data/wedding_guests.xlsx`)** with 4 clean sheets: `Guests`, `Locations`, `Functions`, and `Summary`.
- **Tab 1 — Guest Management**: Add new guests, add/remove guests per function (**Walima**, **Mehndi**, **Barat**), edit headcounts & card counts, delete guests, and bulk-edit inline.
- **Tab 2 — Summary & Analytics**: Totals per **Location**, per **Function**, and total **Cards to Prepare**, interactive Plotly charts, **PDF exports** (Location & Function Summary PDF + Full Guest List PDF), and CSV exports.
- **Free Permanent Cloud Storage**: Automatically saves every edit to a private **Hugging Face Dataset** so data never resets when the Space sleeps.

## Run Locally

```powershell
cd abdullah-wedding-dashboard
py -m pip install -r requirements.txt
py -m streamlit run app.py
```

## Deploy for Free (GitHub + Hugging Face Spaces + HF Dataset)

### Step 1 — Create a Free Private Hugging Face Dataset (Stores your Excel file)
1. Go to [huggingface.co/new-dataset](https://huggingface.co/new-dataset).
2. Name it e.g. `abdullah-wedding-data`, set visibility to **Private**, and click **Create dataset**.
3. Create a **Write** access token at [huggingface.co/settings/tokens](https://huggingface.co/settings/tokens) (copy it — you'll use it as `HF_TOKEN`).

### Step 2 — Push this Project to GitHub
```powershell
cd abdullah-wedding-dashboard
git init
git add .
git commit -m "Initial wedding guest dashboard"
git branch -M main
git remote add origin https://github.com/<YOUR_GITHUB_USERNAME>/abdullah-wedding-dashboard.git
git push -u origin main
```

### Step 3 — Create your Hugging Face Space & Link Secrets
1. Go to [huggingface.co/new-space](https://huggingface.co/new-space).
2. Name it e.g. `abdullah-wedding-dashboard`, select **Streamlit** SDK, **Free CPU**, and click **Create Space**.
3. In your new Space, go to **Settings → Variables and secrets → New secret** and add two secrets:
   - `HF_DATASET_REPO` = `<YOUR_HF_USERNAME>/abdullah-wedding-data`
   - `HF_TOKEN` = `<your HF Write token>`
4. **Auto-deploy from GitHub to your Space**:
   - In your GitHub repo, go to **Settings → Secrets and variables → Actions → New repository secret** and add:
     - `HF_TOKEN` = `<your HF Write token>`
     - `HF_SPACE_REPO` = `<YOUR_HF_USERNAME>/abdullah-wedding-dashboard`
   - Every push to GitHub `main` will automatically deploy to your Hugging Face Space via `.github/workflows/sync-hf-space.yml`!

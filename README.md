# PSCMR CO-PO Attainment Automation App

## Quick Start

### 1. Backend (FastAPI + Gemini PDF Extractor + OpenPyXL)
```bash
cd backend
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
set GEMINI_API_KEY=your_api_key_here
uvicorn main:app --reload --port 8000
```

### 2. Frontend (Next.js + Tailwind)
```bash
npx create-next-app@latest frontend --typescript --tailwind --eslint --app --no-src-dir
# Copy frontend/app/page.tsx into your generated Next.js app/page.tsx
cd frontend
npm run dev
```

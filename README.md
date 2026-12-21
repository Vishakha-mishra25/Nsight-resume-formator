# 🚀 Nsight Resume Formatter

AI-powered resume formatting tool built with React + Flask + Gemini AI.

## 📁 File Structure

```
nsight-resume/
├── backend/
│   ├── app.py              ← Flask API (your main.py logic)
│   └── requirements.txt    ← Python dependencies
└── frontend/
    ├── public/
│   │   ├── index.html
│   │   └── nsight_logo.png
    ├── src/
    │   ├── App.js          ← Main React UI
    │   ├── App.css         ← Styles (dark + light mode)
    │   └── index.js        ← Entry point
    └── package.json
```

## 🛠️ Setup & Run

### Backend (Terminal 1)

```bash
# Navigate to backend
cd nsight-resume/backend

# Create virtual environment
python -m venv venv

# Activate it
# On Windows:
venv\Scripts\activate
# On Mac/Linux:
source venv/bin/activate

# Install dependencies
pip install -r requirements.txt

# Run the Flask server
python app.py
```

Backend runs at: **http://localhost:5000**

---

### Frontend (Terminal 2)

```bash
# Navigate to frontend
cd nsight-resume/frontend

# Copy the Nsight logo into public/ folder (if not already there)
# Place nsight_logo.png inside frontend/public/

# Install Node dependencies
npm install

# Start the React app
npm start
```

Frontend opens at: **http://localhost:3000**

---

## ✅ Verify backend is running

Visit: http://localhost:5000/api/health

Should return: `{"service": "Nsight Resume Formatter", "status": "ok"}`

---

## 🔑 Environment Variable (optional)

Instead of hardcoding your API key, set it as an env variable:

```bash
export GEMINI_API_KEY="your-key-here"   # Mac/Linux
set GEMINI_API_KEY=your-key-here        # Windows
```

---

## 🎨 Features

- ✅ Upload PDF or DOCX resumes
- ✅ Drag & drop file upload
- ✅ AI formatting via Gemini 2.0 Flash
- ✅ Dark & Light mode toggle
- ✅ Copy formatted resume to clipboard
- ✅ Nsight branding with logo
- ✅ Responsive design

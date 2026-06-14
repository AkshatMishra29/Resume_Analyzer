# Resume ATS Score Analyzer

An AI-powered resume analyzer that calculates ATS (Applicant Tracking System) compatibility scores against job descriptions, built with Streamlit and Groq API.

## Features

- Upload resume in PDF, DOCX, DOC, or TXT format
- Paste any job description for comparison
- Get a detailed ATS score breakdown across 6 dimensions
- Keyword match / missing keyword analysis
- Strengths, weaknesses, and actionable recommendations
- Interactive charts: gauge, radar, bar, and donut

## Tech Stack

- **Frontend**: Streamlit
- **AI**: Groq API (Llama 3.3 70B)
- **Charts**: Plotly
- **PDF parsing**: PyPDF2
- **DOCX parsing**: python-docx

## Local Setup

1. **Clone the repo**
   ```bash
   git clone https://github.com/AkshatMishra29/Resume_Analyzer.git
   cd Resume_Analyzer
   ```

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Configure your API key**
   ```bash
   cp .env.example .env
   # Edit .env and add your Groq API key
   ```

4. **Run the app**
   ```bash
   python -m streamlit run app.py
   ```

## Deployment

### Render

1. Connect your GitHub repo to [Render](https://render.com)
2. Create a new **Web Service**
3. Set **Build Command**: `pip install -r requirements.txt`
4. Set **Start Command**: `python -m streamlit run app.py --server.port $PORT --server.address 0.0.0.0 --server.headless true`
5. Add environment variable: `GROQ_API_KEY` = your key

### Streamlit Cloud

1. Go to [share.streamlit.io](https://share.streamlit.io)
2. Connect repo and set `app.py` as the entry point
3. Add `GROQ_API_KEY` under **Secrets**

## API Key Security

- The API key is **never hardcoded** in the source code
- Locally: set it in a `.env` file (gitignored)
- In production: set it as an environment variable in your hosting platform

# ResumeMint AI

Privacy-first AI SaaS for master-template resume formatting, professional summary generation, and tailored cover letters.

## Privacy promise

Candidate resumes and job descriptions are processed only for the current request and are not stored. Only lightweight user account details needed for login are saved locally.

## Setup

1. Create and activate a virtual environment.
2. Install dependencies:

```powershell
pip install -r requirements.txt
```

3. Create a `.env` file based on `.env.example`.
4. If you want to use free local AI with Ollama, set:

```env
AI_PROVIDER=ollama
OLLAMA_MODEL=llama3.2
OLLAMA_BASE_URL=http://127.0.0.1:11434
```

5. Run the app:

```powershell
python app.py
```

6. Open `http://127.0.0.1:5000`

# WhatsApp pricing analysis

Local tools for extracting WhatsApp conversation data, identifying accommodation requests, and generating a pricing report.

## Setup

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
playwright install chromium
```

For the Ollama-based request extraction step, install Ollama and run:

```powershell
ollama pull qwen2.5:7b
```

## Usage

```powershell
python scrape_whatsapp.py
python msgstore_to_json.py msgstore.db
python process_with_ai.py
python analyze_pricing.py
python show_chat.py 3
```

## Private data

WhatsApp session folders, databases, chat exports, customer requests, reservation data, and generated Excel reports are excluded by `.gitignore`. Never commit these files or add them to Git history.

# Tehama Messenger Bot

A Flask webhook for a Facebook Page Messenger chatbot. It receives customer messages, asks the OpenAI API to classify the request (greeting, find a representative, human agent, unclear) and sends a short Arabic reply back through the Messenger Send API.

## Stack
- Python, Flask, Gunicorn
- OpenAI API (gpt-4o-mini)
- Facebook Messenger Platform webhook
- Deployed on Render (`render.yaml`)

## Configuration
All keys are read from environment variables. Nothing is stored in the code.

| Variable | Purpose |
|---|---|
| `PAGE_ACCESS_TOKEN` | Facebook Page access token |
| `VERIFY_TOKEN` | Webhook verification token |
| `OPENAI_API_KEY` | OpenAI API key |
| `SMTP_USER`, `SMTP_PASSWORD`, `RECIPIENTS` | Optional email settings (not used by the current reply flow) |

## Run locally
```bash
pip install -r requirements.txt
export PAGE_ACCESS_TOKEN=... VERIFY_TOKEN=... OPENAI_API_KEY=...
python app.py
```
Point the Messenger webhook to `/webhook`.

## Status
A working prototype. The model returns an intent, the product and the governorate, but the bot currently only sends the model's reply. Looking up the right representative and handing over to a human agent are not built yet.

# SLIDE AI Telegram Bot

Telegram bot that accepts a topic (AI mode) or a user-provided topic/plan (manual mode), then creates PPTX and PDF files.

## Required secrets
- `TELEGRAM_BOT_TOKEN`
- `OPENAI_API_KEY`

Never commit these values to GitHub or send them in chat.

## Deploy on Render
1. Create a **private** GitHub repository named `SLIDE-AI`.
2. Upload all files from this folder to the repository root.
3. Create a Render account and choose **New > Blueprint** (or create a Background Worker).
4. Connect the GitHub repository.
5. Add `TELEGRAM_BOT_TOKEN` and `OPENAI_API_KEY` as secret environment variables.
6. Deploy. Keep the worker running for the bot to respond.

## Local run
`pip install -r requirements.txt`
Set the two environment variables, then run `python bot.py`.

## Current MVP
- Uzbek-language bot interface
- AI topic mode and manual-plan entry mode
- 10 / 15 / 20 / 30 slides
- Four visual themes
- PPTX and PDF export

Note: This starter creates clean, styled text slides. AI-generated photos, charts, user accounts, payments, and editing existing presentations are planned for later iterations.

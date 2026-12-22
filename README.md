# Exam prep YouTube tracker

Daily public stats for JEE, NEET, Foundation, Olympiad, Boards and CUET YouTube channels: growth and upload strategy.

## Setup
1. In Google Cloud Console, enable **YouTube Data API v3** and create an API key (restrict it to that API).
2. In the GitHub repo: Settings > Secrets and variables > Actions > new secret `YOUTUBE_API_KEY`.
3. Settings > Pages > Source: **GitHub Actions**.
4. Actions > "Daily snapshot and publish" > Run workflow.
5. Google Sheet: Extensions > Apps Script, paste `sheets/Code.gs`, set `BASE`, run `setup`.

Add channels in `channels.csv`. The run log lists each handle with the channel title it
matched: check these, and fix any handle reported as not found.

## Limits
- Public data only: no watch time, retention or revenue.
- Subscriber counts are rounded by YouTube.
- "Short" means 3 minutes or less; "Live" includes premieres.
- History starts at the first run.

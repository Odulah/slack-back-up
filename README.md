# Slack Backup Tool

Export all your Slack messages and threads to a downloadable Word document.

## Setup

1. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

2. Create a `.env` file with your Slack token:
   ```
   SLACK_TOKEN=xoxe.xoxp-your-token-here
   ```

3. Run the backup:
   ```bash
   python slack_backup.py
   ```

## Output

The script creates a `.docx` file containing:
- All channels (public, private, DMs, group DMs)
- All messages in each channel
- All thread replies
- Timestamps and usernames

## Features

- Exports all accessible channels
- Includes thread replies
- Formats messages with timestamps
- Caches user lookups for performance
- Handles pagination for large workspaces
# slack-back-up

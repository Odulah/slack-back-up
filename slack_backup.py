#!/usr/bin/env python3
"""
Slack Backup Tool - Export all channel messages and threads to a Word document.
"""

import os
import sys
from datetime import datetime
from typing import Optional

from dotenv import load_dotenv
from slack_sdk import WebClient
from slack_sdk.errors import SlackApiError
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

load_dotenv()


def get_slack_client() -> WebClient:
    """Initialize Slack client with token from environment."""
    token = os.getenv("SLACK_TOKEN")
    if not token:
        print("Error: SLACK_TOKEN not found in environment variables.")
        print("Please create a .env file with your SLACK_TOKEN.")
        sys.exit(1)
    return WebClient(token=token)


def format_timestamp(ts: str) -> str:
    """Convert Slack timestamp to readable format."""
    try:
        timestamp = float(ts.split(".")[0])
        return datetime.fromtimestamp(timestamp).strftime("%Y-%m-%d %H:%M:%S")
    except (ValueError, IndexError):
        return ts


def get_user_name(client: WebClient, user_id: str, user_cache: dict) -> str:
    """Get username from user ID with caching."""
    if user_id in user_cache:
        return user_cache[user_id]

    try:
        result = client.users_info(user=user_id)
        name = result["user"].get("real_name") or result["user"].get("name", user_id)
        user_cache[user_id] = name
        return name
    except SlackApiError:
        user_cache[user_id] = user_id
        return user_id


def get_all_channels(client: WebClient) -> list:
    """Get all channels the user has access to."""
    channels = []
    cursor = None

    while True:
        try:
            result = client.conversations_list(
                types="public_channel,private_channel,mpim,im",
                limit=200,
                cursor=cursor
            )
            channels.extend(result["channels"])
            cursor = result.get("response_metadata", {}).get("next_cursor")
            if not cursor:
                break
        except SlackApiError as e:
            print(f"Error fetching channels: {e.response['error']}")
            break

    return channels


def get_channel_messages(client: WebClient, channel_id: str) -> list:
    """Get all messages from a channel."""
    messages = []
    cursor = None

    while True:
        try:
            result = client.conversations_history(
                channel=channel_id,
                limit=200,
                cursor=cursor
            )
            messages.extend(result["messages"])
            cursor = result.get("response_metadata", {}).get("next_cursor")
            if not cursor:
                break
        except SlackApiError as e:
            print(f"  Error fetching messages: {e.response['error']}")
            break

    return messages


def get_thread_replies(client: WebClient, channel_id: str, thread_ts: str) -> list:
    """Get all replies in a thread."""
    replies = []
    cursor = None

    while True:
        try:
            result = client.conversations_replies(
                channel=channel_id,
                ts=thread_ts,
                limit=200,
                cursor=cursor
            )
            replies.extend(result["messages"][1:])  # Skip parent message
            cursor = result.get("response_metadata", {}).get("next_cursor")
            if not cursor:
                break
        except SlackApiError as e:
            print(f"    Error fetching thread replies: {e.response['error']}")
            break

    return replies


def get_channel_name(channel: dict) -> str:
    """Get a display name for a channel."""
    if channel.get("is_im"):
        return f"DM: {channel.get('user', 'Unknown')}"
    elif channel.get("is_mpim"):
        return f"Group DM: {channel.get('name', 'Unknown')}"
    else:
        return f"#{channel.get('name', 'Unknown')}"


def create_backup_document(client: WebClient, channels: list, output_file: str):
    """Create a Word document with all messages."""
    doc = Document()
    user_cache = {}

    # Title
    title = doc.add_heading("Slack Backup", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Timestamp
    timestamp_para = doc.add_paragraph()
    timestamp_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    timestamp_para.add_run(f"Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

    doc.add_paragraph()

    total_channels = len(channels)

    for idx, channel in enumerate(channels, 1):
        channel_id = channel["id"]
        channel_name = get_channel_name(channel)

        print(f"Processing ({idx}/{total_channels}): {channel_name}")

        messages = get_channel_messages(client, channel_id)

        if not messages:
            continue

        # Channel header
        doc.add_heading(channel_name, level=1)

        # Sort messages by timestamp (oldest first)
        messages.sort(key=lambda m: float(m.get("ts", "0")))

        for message in messages:
            user_id = message.get("user", "Unknown")
            user_name = get_user_name(client, user_id, user_cache)
            timestamp = format_timestamp(message.get("ts", ""))
            text = message.get("text", "[No text content]")

            # Add message
            msg_para = doc.add_paragraph()
            msg_para.add_run(f"{user_name} ").bold = True
            msg_para.add_run(f"({timestamp}):\n").italic = True
            msg_para.add_run(text)

            # Check for thread replies
            if message.get("reply_count", 0) > 0:
                thread_ts = message.get("ts")
                replies = get_thread_replies(client, channel_id, thread_ts)

                if replies:
                    thread_para = doc.add_paragraph()
                    thread_para.paragraph_format.left_indent = Inches(0.5)
                    thread_para.add_run(f"  Thread ({len(replies)} replies):").bold = True

                    for reply in replies:
                        reply_user_id = reply.get("user", "Unknown")
                        reply_user_name = get_user_name(client, reply_user_id, user_cache)
                        reply_timestamp = format_timestamp(reply.get("ts", ""))
                        reply_text = reply.get("text", "[No text content]")

                        reply_para = doc.add_paragraph()
                        reply_para.paragraph_format.left_indent = Inches(0.75)
                        reply_para.add_run(f"{reply_user_name} ").bold = True
                        reply_para.add_run(f"({reply_timestamp}):\n").italic = True
                        reply_para.add_run(reply_text)

        # Add page break between channels
        doc.add_page_break()

    doc.save(output_file)
    print(f"\nBackup saved to: {output_file}")


def main():
    """Main entry point."""
    print("Slack Backup Tool")
    print("=" * 50)

    client = get_slack_client()

    # Test connection
    try:
        auth_result = client.auth_test()
        print(f"Connected as: {auth_result['user']} in workspace: {auth_result['team']}")
    except SlackApiError as e:
        print(f"Error connecting to Slack: {e.response['error']}")
        sys.exit(1)

    print("\nFetching channels...")
    channels = get_all_channels(client)
    print(f"Found {len(channels)} channels")

    output_file = f"slack_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"

    print("\nBacking up messages...")
    create_backup_document(client, channels, output_file)

    print("\nBackup complete!")


if __name__ == "__main__":
    main()

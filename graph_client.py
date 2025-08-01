import requests
from datetime import datetime, timedelta

GRAPH_BASE = "https://graph.microsoft.com/v1.0"

def get_meetings(access_token):
    headers = {"Authorization": f"Bearer {access_token}"}
    since = (datetime.utcnow() - timedelta(days=30)).isoformat()
    resp = requests.get(
        f"{GRAPH_BASE}/me/onlineMeetings?$filter=startDateTime ge {since}",
        headers=headers
    )
    meetings = resp.json().get("value", [])
    return meetings

def get_transcript(access_token, meeting_id):
    headers = {"Authorization": f"Bearer {access_token}"}
    resp = requests.get(
        f"{GRAPH_BASE}/me/onlineMeetings/{meeting_id}/transcripts",
        headers=headers
    )
    transcripts = resp.json().get("value", [])
    if transcripts:
        trans_id = transcripts[0]["id"]
        content_resp = requests.get(
            f"{GRAPH_BASE}/me/onlineMeetings/{meeting_id}/transcripts/{trans_id}/content",
            headers=headers
        )
        return content_resp.text  # WebVTT
    return None

import streamlit as st
import msal
import requests
import openai
import json
from dotenv import load_dotenv
import os

load_dotenv()
CLIENT_ID = os.getenv("CLIENT_ID")
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
REDIRECT_URI = os.getenv("REDIRECT_URI")
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")

AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPE = [
    "User.Read",
    "OnlineMeetings.Read",
    "OnlineMeetingTranscript.Read.All",
    # "Calendars.Read"
]
GRAPH_API = "https://graph.microsoft.com/beta"  # <-- Use beta!

openai.api_key = OPENAI_API_KEY

st.set_page_config(page_title="Teams Meeting Sentiment Analyzer", layout="wide")
st.title("📊 Teams Meeting Sentiment Analyzer")

if "access_token" not in st.session_state:
    st.session_state.access_token = None
if "user_name" not in st.session_state:
    st.session_state.user_name = None
if "selected_meeting_id" not in st.session_state:
    st.session_state.selected_meeting_id = None

def build_msal_app():
    return msal.ConfidentialClientApplication(
        CLIENT_ID, authority=AUTHORITY, client_credential=CLIENT_SECRET
    )

def get_auth_url():
    msal_app = build_msal_app()
    return msal_app.get_authorization_request_url(SCOPE, redirect_uri=REDIRECT_URI)

def get_token(auth_code):
    msal_app = build_msal_app()
    return msal_app.acquire_token_by_authorization_code(
        auth_code, scopes=SCOPE, redirect_uri=REDIRECT_URI
    )

def get_user_id(token):
    url = "https://graph.microsoft.com/v1.0/me"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers)
    return response.json().get("id")

def fetch_meetings(token):
    url = "https://graph.microsoft.com/v1.0/me/events?$orderby=start/dateTime desc"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers)
    print("Calendar events response:", response.status_code, response.text)
    if response.status_code != 200:
        st.error(f"Failed to fetch calendar events: {response.status_code} {response.text}")
        return []
    events = response.json().get("value", [])
    meetings = [e for e in events if e.get("onlineMeeting")]
    return meetings

def fetch_transcript(token, meeting_id):
    url = f"{GRAPH_API}/users/{get_user_id(token)}/onlineMeetings/{meeting_id}/transcripts"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers)
    if response.status_code != 200:
        st.error(f"Failed to fetch transcript metadata: {response.status_code} {response.text}")
        return None
    transcripts = response.json().get("value", [])
    if transcripts:
        content_url = transcripts[0].get("contentUrl")
        if not content_url:
            st.warning("Transcript content URL not found.")
            return None
        transcript_response = requests.get(content_url, headers=headers)
        if transcript_response.status_code != 200:
            st.error(f"Failed to fetch transcript content: {transcript_response.status_code} {transcript_response.text}")
            return None
        content_type = transcript_response.headers.get("Content-Type", "")
        transcript_text = transcript_response.text
        if "application/json" in content_type:
            try:
                transcript_json = transcript_response.json()
                transcript_text = "\n".join(
                    entry.get("text", "") for entry in transcript_json.get("lines", [])
                )
            except Exception as e:
                st.warning("Failed to parse JSON transcript.")
        return transcript_text
    return None

def analyze_sentiment(text):
    prompt = f"""
    Analyze the sentiment of the following meeting transcript.
    Provide overall sentiment score (positive %, negative %, neutral %) and a short summary.

    Transcript:
    {text}

    Response format (JSON):
    {{
        "positive": "<positive %",
        "negative": "<negative %",
        "neutral": "<neutral %",
        "summary": "<summary text>"
    }}
    """
    response = openai.ChatCompletion.create(
        model="gpt-4",
        messages=[
            {"role": "system", "content": "You are a sentiment analysis assistant."},
            {"role": "user", "content": prompt}
        ]
    )
    try:
        sentiment_json = json.loads(response.choices[0].message.content)
    except Exception:
        sentiment_json = {"error": "Could not parse sentiment response"}
    return sentiment_json

query_params = st.query_params
if "code" in query_params:
    token_response = get_token(query_params["code"])
    if "access_token" in token_response:
        st.session_state.access_token = token_response["access_token"]
        st.session_state.user_name = token_response["id_token_claims"].get("name", "User")
        st.success("✅ Logged in successfully")
    else:
        st.error("❌ Failed to get access token")
        st.stop()

if not st.session_state.access_token:
    auth_url = get_auth_url()
    st.markdown(f"[🔗 Login with Microsoft]({auth_url})")
    st.stop()

st.sidebar.header(f"Welcome, {st.session_state.user_name}")

meetings = fetch_meetings(st.session_state.access_token)

if meetings:
    st.sidebar.subheader("Your Meetings")
    meeting_map = {
        f"{m['subject']} - {m['start']['dateTime']}": m['id'] for m in meetings
    }
    selected_meeting_label = st.sidebar.radio("Select a meeting:", list(meeting_map.keys()))
    st.session_state.selected_meeting_id = meeting_map[selected_meeting_label]
else:
    st.sidebar.info("No meetings found.")

if st.session_state.selected_meeting_id:
    selected_meeting = next(
        (m for m in meetings if m["id"] == st.session_state.selected_meeting_id), None
    )
    if selected_meeting:
        st.subheader(f"Meeting: {selected_meeting['subject']}")
        st.write(f"📅 Start: {selected_meeting['start']['dateTime']}")
        st.write(f"📅 End: {selected_meeting['end']['dateTime']}")
        if st.button("Fetch Transcript & Analyze"):
            transcript = fetch_transcript(st.session_state.access_token, selected_meeting["id"])
            if transcript:
                st.subheader("Transcript:")
                st.text_area("Transcript text", value=transcript, height=300)
                st.info("Analyzing sentiment…")
                sentiment_json = analyze_sentiment(transcript)
                st.subheader("Sentiment Analysis:")
                st.json(sentiment_json)
            else:
                st.warning("No transcript found for the selected meeting.")
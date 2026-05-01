# app.py
# Beautiful YouTube Comment Scraper UI
# Run: streamlit run app.py

import streamlit as st
import pandas as pd
import re
from io import BytesIO
from googleapiclient.discovery import build
import streamlit.components.v1 as components

# -----------------------------------
# SECRET API KEY (PUT YOUR KEY HERE)
# -----------------------------------
API_KEY = "AIzaSyC2wJuNbR2V1zJMnXOQzHiAnrLubqVnW64"

# -----------------------------------
# PAGE CONFIG
# -----------------------------------
st.set_page_config(
    page_title="YouTube Comment Scraper",
    page_icon="🎬",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# -----------------------------------
# CUSTOM CSS
# -----------------------------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] {
    font-family: 'Inter', sans-serif;
}

/* ===============================
   MAIN APP
=================================*/
.stApp {
    background: linear-gradient(135deg, #f8fafc 0%, #eef2ff 45%, #e0f2fe 100%);
    color: #0f172a;
}

/* ===============================
   HERO HEADER
=================================*/
.hero-box{
    position: relative;
    overflow: hidden;
    border-radius: 28px;
    padding: 42px 48px;
    margin-bottom: 28px;
    background: linear-gradient(135deg, #1d4ed8 0%, #2563eb 35%, #38bdf8 100%);
    box-shadow: 0 18px 45px rgba(37,99,235,0.22);
}

.hero-box::before{
    content:"";
    position:absolute;
    width:280px;
    height:280px;
    right:-70px;
    top:-70px;
    background:rgba(255,255,255,0.12);
    border-radius:50%;
}

.hero-box::after{
    content:"";
    position:absolute;
    width:180px;
    height:180px;
    left:-50px;
    bottom:-60px;
    background:rgba(255,255,255,0.10);
    border-radius:50%;
}

.hero-grid{
    display:flex;
    justify-content:space-between;
    align-items:center;
    gap:30px;
    flex-wrap:wrap;
    position:relative;
    z-index:2;
}

.hero-text{
    flex:1;
    min-width:320px;
}

.hero-title{
    font-size:3rem;
    line-height:1.15;
    font-weight:800;
    color:white;
    margin-bottom:10px;
    letter-spacing:-1px;
}

.hero-subtitle{
    font-size:1.05rem;
    color:rgba(255,255,255,0.9);
    max-width:650px;
    margin-bottom:20px;
}

.hero-badges{
    display:flex;
    gap:10px;
    flex-wrap:wrap;
}

.hero-badge{
    background:rgba(255,255,255,0.14);
    color:white;
    padding:8px 14px;
    border-radius:999px;
    font-size:14px;
    font-weight:600;
    backdrop-filter:blur(8px);
}

.hero-art{
    min-width:220px;
    text-align:center;
    font-size:110px;
    filter:drop-shadow(0 14px 24px rgba(0,0,0,0.18));
}

/* ===============================
   INPUT
=================================*/
label, .stTextInput label {
    color: #0f172a !important;
    font-weight: 700 !important;
}

.stTextInput > div > div > input {
    background: white;
    color: #0f172a;
    border: 1px solid #cbd5e1;
    border-radius: 14px;
    padding: 14px 16px;
    font-size: 16px;
}

.stTextInput > div > div > input::placeholder {
    color: #94a3b8;
}

.stTextInput > div > div > input:focus {
    border: 1px solid #2563eb;
    box-shadow: 0 0 0 3px rgba(37,99,235,0.12);
}

/* ===============================
   BUTTONS
=================================*/
.stButton > button,
.stDownloadButton > button {
    width: 100%;
    height: 54px;
    border: none;
    border-radius: 14px;
    font-size: 16px;
    font-weight: 700;
    color: white;
    background: linear-gradient(90deg, #2563eb, #3b82f6);
    box-shadow: 0 10px 22px rgba(37,99,235,0.18);
    transition: 0.25s ease;
}

.stButton > button:hover,
.stDownloadButton > button:hover {
    transform: translateY(-2px);
    background: linear-gradient(90deg, #1d4ed8, #2563eb);
}

/* ===============================
   METRICS
=================================*/
div[data-testid="metric-container"] {
    background: white;
    border: 1px solid #e2e8f0;
    padding: 18px;
    border-radius: 18px;
    box-shadow: 0 8px 18px rgba(15,23,42,0.04);
}

div[data-testid="metric-container"] label {
    color: #64748b !important;
    font-weight: 600;
}

div[data-testid="metric-container"] div {
    color: #0f172a !important;
    font-weight: 800;
}

/* ===============================
   DATAFRAME
=================================*/
[data-testid="stDataFrame"] {
    background: white;
    border-radius: 18px;
    border: 1px solid #e2e8f0;
    overflow: hidden;
}

/* ===============================
   PROGRESS
=================================*/
.stProgress > div > div > div > div {
    background: linear-gradient(90deg, #2563eb, #60a5fa);
}

/* ===============================
   ALERTS
=================================*/
.stSuccess, .stInfo, .stWarning, .stError {
    background: white !important;
    color: #0f172a !important;
    border-radius: 14px;
    border: 1px solid #e2e8f0;
}

/* ===============================
   HEADINGS
=================================*/
h1,h2,h3,h4 {
    color:#0f172a !important;
}

/* ===============================
   HIDE STREAMLIT
=================================*/
#MainMenu, footer, header {
    visibility:hidden;
}

/* ===============================
   RESPONSIVE
=================================*/
@media (max-width:900px){

    .hero-title{
        font-size:2.2rem;
    }

    .hero-art{
        width:100%;
        font-size:88px;
    }

    .hero-box{
        padding:30px;
    }
}
</style>
""", unsafe_allow_html=True)

components.html("""
<div class="hero-box">
    <div class="hero-grid">

        <div>
            <div class="hero-title">🎬 YouTube Comment Scraper</div>
            <div class="hero-subtitle">
                Extract comments, preview instantly, and download Excel reports in one click.
            </div>

            <div style="margin-top:12px;">
                <span class="hero-badge">⚡ Fast</span>
                <span class="hero-badge">📊 Excel Export</span>
                <span class="hero-badge">🌍 Multi-language</span>
                <span class="hero-badge">✨ Modern UI</span>
            </div>
        </div>

        <div style="font-size:90px;">
            💬📺
        </div>

    </div>
</div>
""", height=300)

# -----------------------------------
# INPUT
# -----------------------------------
video_url = st.text_input(
    "Paste YouTube Video Link",
    placeholder="https://www.youtube.com/watch?v=xxxxxxxxxxx"
)

# -----------------------------------
# FUNCTIONS
# -----------------------------------
def get_video_id(url):
    patterns = [
        r"v=([a-zA-Z0-9_-]{11})",
        r"youtu\.be/([a-zA-Z0-9_-]{11})",
        r"shorts/([a-zA-Z0-9_-]{11})"
    ]
    for pattern in patterns:
        match = re.search(pattern, url)
        if match:
            return match.group(1)
    return None

def fetch_comments(video_id):
    youtube = build("youtube", "v3", developerKey=API_KEY)

    comments = []
    progress = st.progress(0)
    info = st.empty()

    request = youtube.commentThreads().list(
        part="snippet",
        videoId=video_id,
        maxResults=100,
        textFormat="plainText"
    )

    total = 0

    while request:
        response = request.execute()

        for item in response["items"]:
            comment = item["snippet"]["topLevelComment"]["snippet"]

            comments.append({
                "Author": comment["authorDisplayName"],
                "Comment": comment["textDisplay"],
                "Likes": comment["likeCount"],
                "Published": comment["publishedAt"]
            })

            total += 1
            p = min(total / 500, 1.0)
            progress.progress(p)
            info.write(f"Collected {total} comments...")

        request = youtube.commentThreads().list_next(request, response)

    info.success("Scraping completed.")
    return pd.DataFrame(comments)

def to_excel(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Comments")
    return output.getvalue()

# -----------------------------------
# BUTTON
# -----------------------------------
if st.button("🚀 Scrape Comments"):

    if API_KEY == "YOUR_YOUTUBE_API_KEY_HERE":
        st.error("Add your YouTube API key inside app.py first.")
    elif not video_url:
        st.warning("Enter a video URL.")
    else:
        video_id = get_video_id(video_url)

        if not video_id:
            st.error("Invalid YouTube link.")
        else:
            try:
                with st.spinner("Fetching comments..."):
                    df = fetch_comments(video_id)

                # Metrics
                c1, c2, c3 = st.columns(3)

                c1.metric("Total Comments", len(df))
                c2.metric("Columns", len(df.columns))
                c3.metric("Status", "Ready")

                st.markdown("### 📋 Preview")
                st.dataframe(df.head(20), use_container_width=True)

                # Download
                st.download_button(
                    label="📥 Download Excel File",
                    data=to_excel(df),
                    file_name="youtube_comments.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            except Exception as e:
                st.error(str(e))
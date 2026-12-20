import streamlit as st
from datetime import datetime, timedelta
import pytz
from streamlit_autorefresh import st_autorefresh

st.set_page_config(page_title="JNV Chhotaudepur - Hindi CBT", layout="wide")
st_autorefresh(interval=1000, key="clock")

now = datetime.now(pytz.timezone("Asia/Kolkata"))

# --- Sample Hindi MCQ Questions (Step 2) ---
QUESTIONS = [
    {
        "id": 1,
        "q": "कबीर की साखियों में किस भाषा की प्रधानता है?",
        "options": ["सधुक्कड़ी", "ब्रज", "अवधी", "मैथिली"],
    },
    {
        "id": 2,
        "q": "'मीरा के पद' में श्रीकृष्ण के किस रूप का वर्णन है?",
        "options": ["गिरधर नागर", "परशुराम", "द्वारकाधीश-रहित", "वराह"],
    },
    {
        "id": 3,
        "q": "'बड़े भाई साहब' कहानी के लेखक कौन हैं?",
        "options": ["मुंशी प्रेमचंद", "रवींद्र केलेकर", "मिथिलेश्वर", "राही मासूम रज़ा"],
    },
    {
        "id": 4,
        "q": "वाक्य में विराम चिह्न का मुख्य उद्देश्य क्या है?",
        "options": ["अर्थ को स्पष्ट करना", "शब्द बढ़ाना", "अलंकार जोड़ना", "छंद बदलना"],
    },
]

# --- Session State Init ---
if "start_time" not in st.session_state:
    st.session_state.start_time = now
if "current_idx" not in st.session_state:
    st.session_state.current_idx = 0
if "answers" not in st.session_state:
    st.session_state.answers = {}      # {qid: option}
if "review" not in st.session_state:
    st.session_state.review = set()      # {qid}
if "visited" not in st.session_state:
    st.session_state.visited = {1}

# --- Timer & Phase (Test ke liye 1 min reading + 15 min writing) ---
start = st.session_state.start_time
reading_end = start + timedelta(minutes=1)
exam_end = reading_end + timedelta(minutes=15)

if now < reading_end:
    stage, left, locked = "READING", reading_end - now, True
elif now < exam_end:
    stage, left, locked = "WRITING", exam_end - now, False
else:
    stage, left, locked = "ENDED", timedelta(0), True

mm, ss = divmod(max(0, int(left.total_seconds())), 60)

# --- Header ---
top_l, top_r = st.columns([3, 1])
with top_l:
    st.title("PM SHRI JNV Chhotaudepur — Hindi CBT (Step 2)")
    st.caption(f"Stage: **{stage}** | Bacha samay: **{mm:02d}:{ss:02d}**")
with top_r:
    if st.button("New Test Timer", use_container_width=True):
        st.session_state.start_time = now
        st.rerun()

if locked and stage == "READING":
    st.warning("Reading Time chal raha hai — abhi option select nahi honge.")
elif locked and stage == "ENDED":
    st.error("Samay samapt — response lock ho gaya hai.")

# --- Main Layout: Question (Left) + NTA Palette (Right) ---
col_q, col_p = st.columns([3, 1])

q_obj = QUESTIONS[st.session_state.current_idx]
qid = q_obj["id"]
st.session_state.visited.add(qid)

with col_q:
    st.subheader(f"प्रश्न {qid}")
    st.markdown(f"### {q_obj['q']}")

    saved_ans = st.session_state.answers.get(qid)
    default_idx = q_obj["options"].index(saved_ans) if saved_ans in q_obj["options"] else None

    selected = st.radio(
        "सही विकल्प चुनें:",
        q_obj["options"],
        index=default_idx,
        disabled=locked,
        key=f"radio_{qid}",
    )

    b1, b2, b3 = st.columns(3)
    with b1:
        if st.button("Save & Next", disabled=locked, use_container_width=True):
            if selected is not None:
                st.session_state.answers[qid] = selected
            st.session_state.review.discard(qid)
            st.session_state.current_idx = (st.session_state.current_idx + 1) % len(QUESTIONS)
            st.rerun()

    with b2:
        if st.button("Mark for Review & Next", disabled=locked, use_container_width=True):
            if selected is not None:
                st.session_state.answers[qid] = selected
            st.session_state.review.add(qid)
            st.session_state.current_idx = (st.session_state.current_idx + 1) % len(QUESTIONS)
            st.rerun()

    with b3:
        if st.button("Clear Response", disabled=locked, use_container_width=True):
            st.session_state.answers.pop(qid, None)
            st.session_state.review.discard(qid)
            st.rerun()

with col_p:
    st.markdown("### Question Palette")
    st.caption("🟩 Answered | 🟪 Review | 🟥 Not Answered | ⬜ Not Visited")

    grid_cols = st.columns(2)
    for i, item in enumerate(QUESTIONS):
        item_id = item["id"]
        if item_id in st.session_state.review:
            badge = "🟪"
        elif item_id in st.session_state.answers:
            badge = "🟩"
        elif item_id in st.session_state.visited:
            badge = "🟥"
        else:
            badge = "⬜"

        with grid_cols[i % 2]:
            if st.button(f"{badge} Q{item_id}", key=f"pal_{item_id}", use_container_width=True):
                st.session_state.current_idx = i
                st.rerun()

    st.divider()
    st.write(f"Answered: **{len(st.session_state.answers)} / {len(QUESTIONS)}**")
    if st.button("Review Summary", use_container_width=True):
        st.json(st.session_state.answers)

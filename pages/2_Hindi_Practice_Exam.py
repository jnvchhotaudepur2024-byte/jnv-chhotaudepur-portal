from datetime import datetime, timedelta
import pytz
import streamlit as st
from streamlit_autorefresh import st_autorefresh

st.set_page_config(page_title="JNV Chhotaudepur - Hindi CBT", layout="wide")
st_autorefresh(interval=1000, key="clock")

# Tablet par pen/finger se likhte waqt scroll lock karne ke liye
st.markdown(
    """
    <style>
    canvas, [data-testid="stCanvas"] > div, iframe {
        touch-action: none !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

try:
    from streamlit_drawable_canvas import st_canvas
    HAS_CANVAS = True
except Exception:
    HAS_CANVAS = False

now = datetime.now(pytz.timezone("Asia/Kolkata"))

QUESTIONS = [
    {
        "id": 1,
        "type": "MCQ",
        "q": "कबीर की साखियों में किस भाषा की प्रधानता है?",
        "options": ["सधुक्कड़ी", "ब्रज", "अवधी", "मैथिली"],
    },
    {
        "id": 2,
        "type": "MCQ",
        "q": "'बड़े भाई साहब' कहानी के लेखक कौन हैं?",
        "options": ["मुंशी प्रेमचंद", "रवींद्र केलेकर", "मिथिलेश्वर", "राही मासूम रज़ा"],
    },
    {
        "id": 3,
        "type": "DESC",
        "q": "'बड़े भाई साहब' पाठ के आधार पर शिक्षा व्यवस्था पर अपने विचार लिखिए। (80–100 शब्द)",
    },
    {
        "id": 4,
        "type": "DESC",
        "q": "अपने विद्यालय में आयोजित 'हिंदी दिवस पखवाड़ा' का संक्षिप्त विवरण लिखिए।",
    },
]

if "start_time" not in st.session_state:
    st.session_state.start_time = now
if "current_idx" not in st.session_state:
    st.session_state.current_idx = 0
if "answers" not in st.session_state:
    st.session_state.answers = {}
if "desc_uploads" not in st.session_state:
    st.session_state.desc_uploads = {}
if "review" not in st.session_state:
    st.session_state.review = set()
if "visited" not in st.session_state:
    st.session_state.visited = {1}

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

top_l, top_r = st.columns([3, 1])
with top_l:
    st.title("PM SHRI JNV Chhotaudepur — Hindi CBT (Step 3)")
    st.caption(f"Stage: **{stage}** | Bacha samay: **{mm:02d}:{ss:02d}**")
with top_r:
    if st.button("New Test Timer", use_container_width=True):
        st.session_state.start_time = now
        st.rerun()

if locked and stage == "READING":
    st.warning("Reading Time chal raha hai — abhi answers lock hain.")
elif locked and stage == "ENDED":
    st.error("Samay samapt — response lock ho gaya hai.")

col_q, col_p = st.columns([3, 1])
q_obj = QUESTIONS[st.session_state.current_idx]
qid = q_obj["id"]
st.session_state.visited.add(qid)


def has_canvas_strokes(canvas_result) -> bool:
    if canvas_result is None:
        return False
    try:
        jdata = getattr(canvas_result, "json_data", None)
        if isinstance(jdata, dict):
            objs = jdata.get("objects") or []
            return len(objs) > 0
    except Exception:
        return False
    return False


with col_q:
    st.subheader(f"प्रश्न {qid} ({q_obj['type']})")
    st.markdown(f"### {q_obj['q']}")

    canvas_res = None
    selected = None

    if q_obj["type"] == "MCQ":
        saved_ans = st.session_state.answers.get(qid)
        default_idx = q_obj["options"].index(saved_ans) if saved_ans in q_obj["options"] else None
        selected = st.radio(
            "सही विकल्प चुनें:",
            q_obj["options"],
            index=default_idx,
            disabled=locked,
            key=f"radio_{qid}",
        )
    else:
        st.info("Tablet ke stylus ya ungli se neeche white pad par likhein (ya photo/screenshot upload karein):")
        pen_color = st.selectbox("Ink Color", ["#000080", "#000000", "#1b4332"], key=f"pen_{qid}")
        stroke_w = st.slider("Pen Thickness", 1, 6, 2, key=f"width_{qid}")

        if not locked and HAS_CANVAS:
            try:
                canvas_res = st_canvas(
                    fill_color="rgba(255, 255, 255, 0)",
                    stroke_width=stroke_w,
                    stroke_color=pen_color,
                    background_color="#ffffff",
                    height=340,
                    width=760,
                    drawing_mode="freedraw",
                    key=f"canvas_{qid}",
                )
            except Exception as e:
                st.warning(f"Canvas fallback active: {e}")
        elif locked:
            if qid in st.session_state.desc_uploads:
                st.image(st.session_state.desc_uploads[qid], caption=f"Uploaded Answer Q{qid}")
            else:
                st.write("*(Writing pad locked hai)*")

        uploaded = st.file_uploader(
            f"Optional: Q{qid} ki photo / screenshot attach karein (PNG/JPG)",
            type=["png", "jpg", "jpeg"],
            disabled=locked,
            key=f"upload_{qid}",
        )
        if uploaded is not None:
            st.session_state.desc_uploads[qid] = uploaded.getvalue()

    def save_current_answer():
        if q_obj["type"] == "MCQ":
            if selected is not None:
                st.session_state.answers[qid] = selected
        else:
            strokes_ok = has_canvas_strokes(canvas_res)
            upload_ok = qid in st.session_state.desc_uploads
            if strokes_ok or upload_ok or qid in st.session_state.answers:
                st.session_state.answers[qid] = (
                    "Uploaded Image + Canvas" if upload_ok else "Written on Canvas"
                )

    b1, b2, b3 = st.columns(3)
    with b1:
        if st.button("Save & Next", disabled=locked, use_container_width=True):
            save_current_answer()
            st.session_state.review.discard(qid)
            st.session_state.current_idx = (st.session_state.current_idx + 1) % len(QUESTIONS)
            st.rerun()

    with b2:
        if st.button("Mark for Review & Next", disabled=locked, use_container_width=True):
            save_current_answer()
            st.session_state.review.add(qid)
            st.session_state.current_idx = (st.session_state.current_idx + 1) % len(QUESTIONS)
            st.rerun()

    with b3:
        if st.button("Clear Response", disabled=locked, use_container_width=True):
            st.session_state.answers.pop(qid, None)
            st.session_state.desc_uploads.pop(qid, None)
            st.session_state.review.discard(qid)
            st.rerun()

with col_p:
    st.markdown("### Question Palette")
    st.caption("🟩 Done | 🟪 Review | 🟥 Left | ⬜ Unseen")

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
    if qid in st.session_state.desc_uploads:
        st.download_button(
            label=f"Download Q{qid} Upload",
            data=st.session_state.desc_uploads[qid],
            file_name=f"JNV_Hindi_Q{qid}.png",
            mime="image/png",
            use_container_width=True,
        )

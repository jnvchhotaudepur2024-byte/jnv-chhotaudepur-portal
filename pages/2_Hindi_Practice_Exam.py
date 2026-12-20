from datetime import datetime, timedelta
import json
from pathlib import Path
import pytz
import streamlit as st
from streamlit_autorefresh import st_autorefresh

st.set_page_config(page_title="JNV Chhotaudepur - Hindi CBT", layout="wide")
st_autorefresh(interval=1000, key="clock")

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

IST = pytz.timezone("Asia/Kolkata")
now = datetime.now(IST)

SCHEDULE_PATH = Path("data/exam_schedule.json")
ADMIN_PIN = "1234"

DEFAULT_SCHEDULE = {
    "exam_title": "PM SHRI JNV Chhotaudepur — Hindi Practice Paper",
    "start_iso": now.strftime("%Y-%m-%d %H:%M:%S"),
    "reading_min": 15,
    "writing_min": 60,
}


def load_schedule() -> dict:
    if SCHEDULE_PATH.exists():
        try:
            data = json.loads(SCHEDULE_PATH.read_text(encoding="utf-8"))
            return {**DEFAULT_SCHEDULE, **data}
        except Exception:
            pass
    if "server_schedule" not in st.session_state:
        st.session_state.server_schedule = dict(DEFAULT_SCHEDULE)
    return st.session_state.server_schedule


def save_schedule(cfg: dict) -> str:
    st.session_state.server_schedule = dict(cfg)
    try:
        SCHEDULE_PATH.parent.mkdir(parents=True, exist_ok=True)
        SCHEDULE_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        return "Saved to repo/disk (data/exam_schedule.json)"
    except Exception:
        return "Saved in active server memory (Streamlit Cloud disk is ephemeral)"


schedule = load_schedule()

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

# --- Session State ---
if "student_name" not in st.session_state:
    st.session_state.student_name = ""
if "student_roll" not in st.session_state:
    st.session_state.student_roll = ""
if "submitted" not in st.session_state:
    st.session_state.submitted = False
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

# --- Sidebar: Student Info + Teacher/Admin Server Schedule ---
with st.sidebar:
    st.markdown("### Student Details")
    st.session_state.student_name = st.text_input("Name", value=st.session_state.student_name)
    st.session_state.student_roll = st.text_input("Roll / Adm No.", value=st.session_state.student_roll)

    st.divider()
    with st.expander("Teacher / Admin Schedule"):
        pin = st.text_input("Admin PIN", type="password", key="admin_pin")
        if pin == ADMIN_PIN:
            title_in = st.text_input("Paper Title", value=schedule["exam_title"])
            start_in = st.text_input("Start Time (YYYY-MM-DD HH:MM:SS IST)", value=schedule["start_iso"])
            r_min = st.number_input("Reading Time (min)", min_value=0, max_value=30, value=int(schedule["reading_min"]))
            w_min = st.number_input("Writing Time (min)", min_value=5, max_value=180, value=int(schedule["writing_min"]))

            c_s1, c_s2 = st.columns(2)
            with c_s1:
                if st.button("Save Schedule", use_container_width=True):
                    new_cfg = {
                        "exam_title": title_in.strip() or DEFAULT_SCHEDULE["exam_title"],
                        "start_iso": start_in.strip(),
                        "reading_min": int(r_min),
                        "writing_min": int(w_min),
                    }
                    msg = save_schedule(new_cfg)
                    st.success(msg)
                    st.rerun()
            with c_s2:
                if st.button("Start Now (+1m R)", use_container_width=True):
                    new_cfg = {
                        "exam_title": title_in.strip() or DEFAULT_SCHEDULE["exam_title"],
                        "start_iso": now.strftime("%Y-%m-%d %H:%M:%S"),
                        "reading_min": 1,
                        "writing_min": int(w_min),
                    }
                    msg = save_schedule(new_cfg)
                    st.success(msg)
                    st.rerun()

# --- Server Timer Calculation ---
try:
    naive_start = datetime.strptime(schedule["start_iso"], "%Y-%m-%d %H:%M:%S")
    start_dt = IST.localize(naive_start)
except Exception:
    start_dt = now

reading_end = start_dt + timedelta(minutes=int(schedule["reading_min"]))
exam_end = reading_end + timedelta(minutes=int(schedule["writing_min"]))

if st.session_state.submitted:
    stage, left, locked = "SUBMITTED", timedelta(0), True
elif now < start_dt:
    stage, left, locked = "NOT_STARTED", start_dt - now, True
elif now < reading_end:
    stage, left, locked = "READING", reading_end - now, True
elif now < exam_end:
    stage, left, locked = "WRITING", exam_end - now, False
else:
    stage, left, locked = "ENDED", timedelta(0), True

mm, ss = divmod(max(0, int(left.total_seconds())), 60)

st.title(schedule["exam_title"])
st.caption(
    f"IST Now: **{now.strftime('%H:%M:%S')}** | Start: **{start_dt.strftime('%H:%M:%S')}** | "
    f"Stage: **{stage}** | Timer: **{mm:02d}:{ss:02d}**"
)

if stage == "NOT_STARTED":
    st.info("Exam abhi shuru nahi hua hai. Server start time ka intezar karein.")
elif stage == "READING":
    st.warning("NTA Reading Time (15 min rule): Paper padhein, answers lock hain.")
elif stage == "WRITING":
    st.success("Writing Time chal raha hai: Objective aur Descriptive dono open hain.")
elif stage == "SUBMITTED":
    st.success("Aapka paper final submit ho chuka hai.")
else:
    st.error("Samay samapt — paper lock ho gaya hai.")

# --- Question + Palette ---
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
            return len(jdata.get("objects") or []) > 0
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
        st.info("Stylus/finger se canvas par likhein ya photo/screenshot upload karein:")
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
        elif qid in st.session_state.desc_uploads:
            st.image(st.session_state.desc_uploads[qid], caption=f"Uploaded Q{qid}")

        uploaded = st.file_uploader(
            f"Optional: Q{qid} photo/screenshot (PNG/JPG)",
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

    if st.button("Final Submit", disabled=st.session_state.submitted, use_container_width=True):
        st.session_state.submitted = True
        st.rerun()

    if st.session_state.submitted:
        payload = {
            "exam_title": schedule["exam_title"],
            "student_name": st.session_state.student_name,
            "roll_no": st.session_state.student_roll,
            "submitted_at_ist": now.strftime("%Y-%m-%d %H:%M:%S"),
            "answers": st.session_state.answers,
        }
        st.download_button(
            label="Download Response JSON",
            data=json.dumps(payload, ensure_ascii=False, indent=2),
            file_name=f"JNV_Hindi_{st.session_state.student_roll or 'student'}.json",
            mime="application/json",
            use_container_width=True,
        )

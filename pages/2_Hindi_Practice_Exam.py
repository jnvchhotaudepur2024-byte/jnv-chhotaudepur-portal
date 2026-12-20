from datetime import datetime, timedelta
import io
import json
from pathlib import Path
import pandas as pd
import pytz
import streamlit as st
from streamlit_autorefresh import st_autorefresh

st.set_page_config(page_title="PM SHRI JNV Chhotaudepur - Hindi CBT", layout="wide")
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
PAPER_PATH = Path("data/hindi_paper_sample.json")
ADMIN_PIN = "1234"

DEFAULT_SCHEDULE = {
    "exam_title": "PM SHRI JNV Chhotaudepur — Hindi Practice Paper",
    "start_iso": now.strftime("%Y-%m-%d %H:%M:%S"),
    "reading_min": 15,
    "writing_min": 60,
}

DEFAULT_QUESTIONS = [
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


def load_schedule() -> dict:
    if SCHEDULE_PATH.exists():
        try:
            data = json.loads(SCHEDULE_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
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
        return "Saved to data/exam_schedule.json"
    except Exception:
        return "Saved in active server memory"


def load_questions() -> list:
    uploaded_paper = st.session_state.get("custom_paper_questions")
    if isinstance(uploaded_paper, list) and uploaded_paper:
        return uploaded_paper
    if PAPER_PATH.exists():
        try:
            data = json.loads(PAPER_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict) and isinstance(data.get("questions"), list) and data["questions"]:
                return data["questions"]
        except Exception:
            pass
    return DEFAULT_QUESTIONS


schedule = load_schedule()

# --- Session State ---
for key, val in {
    "student_name": "",
    "student_roll": "",
    "submitted": False,
    "auto_submitted": False,
    "current_idx": 0,
    "answers": {},
    "desc_uploads": {},
    "review": set(),
    "visited": set(),
}.items():
    if key not in st.session_state:
        st.session_state[key] = val

# --- Sidebar ---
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
                    st.session_state.submitted = False
                    st.session_state.auto_submitted = False
                    st.success(save_schedule(new_cfg))
                    st.rerun()
            with c_s2:
                if st.button("Start Now (+1m R)", use_container_width=True):
                    new_cfg = {
                        "exam_title": title_in.strip() or DEFAULT_SCHEDULE["exam_title"],
                        "start_iso": now.strftime("%Y-%m-%d %H:%M:%S"),
                        "reading_min": 1,
                        "writing_min": int(w_min),
                    }
                    st.session_state.submitted = False
                    st.session_state.auto_submitted = False
                    st.success(save_schedule(new_cfg))
                    st.rerun()

            st.divider()
            paper_file = st.file_uploader("Load Hindi Paper JSON", type=["json"], key="paper_json_uploader")
            if paper_file is not None:
                try:
                    parsed = json.loads(paper_file.getvalue().decode("utf-8"))
                    if isinstance(parsed, dict) and isinstance(parsed.get("questions"), list) and parsed["questions"]:
                        st.session_state["custom_paper_questions"] = parsed["questions"]
                        if parsed.get("paper_title"):
                            save_schedule({**schedule, "exam_title": parsed["paper_title"]})
                        st.session_state.current_idx = 0
                        st.session_state.answers = {}
                        st.session_state.desc_uploads = {}
                        st.session_state.review = set()
                        st.session_state.visited = {parsed["questions"][0]["id"]}
                        st.session_state.submitted = False
                        st.session_state.auto_submitted = False
                        st.success(f"Loaded {len(parsed['questions'])} questions.")
                        st.rerun()
                    else:
                        st.error("JSON mein 'questions' list honi chahiye.")
                except Exception as e:
                    st.error(f"Invalid JSON: {e}")

            if "custom_paper_questions" in st.session_state:
                if st.button("Reset to Default Paper", use_container_width=True):
                    st.session_state.pop("custom_paper_questions", None)
                    st.session_state.current_idx = 0
                    st.rerun()

QUESTIONS = load_questions()
if st.session_state.current_idx >= len(QUESTIONS):
    st.session_state.current_idx = 0
if not st.session_state.visited and QUESTIONS:
    st.session_state.visited.add(QUESTIONS[0]["id"])

# --- Server Timer Calculation ---
try:
    naive_start = datetime.strptime(schedule["start_iso"], "%Y-%m-%d %H:%M:%S")
    start_dt = IST.localize(naive_start)
except Exception:
    start_dt = now

reading_end = start_dt + timedelta(minutes=int(schedule["reading_min"]))
exam_end = reading_end + timedelta(minutes=int(schedule["writing_min"]))

if now >= exam_end and not st.session_state.submitted:
    st.session_state.submitted = True
    st.session_state.auto_submitted = True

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
    st.warning("NTA Reading Time: Paper padhein, answers lock hain.")
elif stage == "WRITING":
    st.success("Writing Time chal raha hai: Objective aur Descriptive dono open hain.")
elif stage == "SUBMITTED":
    if st.session_state.auto_submitted:
        st.warning("Samay samapt — paper Auto-Submit ho chuka hai.")
    else:
        st.success("Aapka paper final submit ho chuka hai.")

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
        options = q_obj.get("options", [])
        saved_ans = st.session_state.answers.get(qid)
        default_idx = options.index(saved_ans) if saved_ans in options else None
        selected = st.radio(
            "सही विकल्प चुनें:",
            options,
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
        rows = [
            {
                "Question_ID": q["id"],
                "Type": q["type"],
                "Response": st.session_state.answers.get(q["id"], "Not Answered"),
                "Review_Marked": q["id"] in st.session_state.review,
                "Uploaded_Image": q["id"] in st.session_state.desc_uploads,
            }
            for q in QUESTIONS
        ]
        df_summary = pd.DataFrame(rows)
        st.dataframe(df_summary, use_container_width=True, hide_index=True)

        payload = {
            "exam_title": schedule["exam_title"],
            "student_name": st.session_state.student_name,
            "roll_no": st.session_state.student_roll,
            "auto_submitted": st.session_state.auto_submitted,
            "submitted_at_ist": now.strftime("%Y-%m-%d %H:%M:%S"),
            "answers": st.session_state.answers,
        }
        roll_tag = st.session_state.student_roll or "student"
        st.download_button(
            label="Download Response JSON",
            data=json.dumps(payload, ensure_ascii=False, indent=2),
            file_name=f"JNV_Hindi_{roll_tag}.json",
            mime="application/json",
            use_container_width=True,
        )

        csv_buf = io.StringIO()
        df_summary.to_csv(csv_buf, index=False)
        st.download_button(
            label="Download Summary CSV",
            data=csv_buf.getvalue().encode("utf-8"),
            file_name=f"JNV_Hindi_{roll_tag}_summary.csv",
            mime="text/csv",
            use_container_width=True,
        )

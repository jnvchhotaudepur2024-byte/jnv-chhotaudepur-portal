import io
from datetime import datetime, timedelta
from PIL import Image, ImageChops
import numpy as np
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
if "handwriting_png" not in st.session_state:
    st.session_state.handwriting_png = {}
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


def save_canvas_image(qid_val, canvas_result):
    if canvas_result is None:
        return False
    data = getattr(canvas_result, "image_data", None)
    if data is None:
        return False

    try:
        arr = np.asarray(data)
        if arr.ndim != 3 or arr.shape[2] not in (3, 4):
            return False
        arr = np.clip(arr, 0, 255).astype("uint8")
        mode = "RGBA" if arr.shape[2] == 4 else "RGB"
        img = Image.fromarray(arr, mode=mode)
        img_rgb = img.convert("RGB")
        bg = Image.new("RGB", img_rgb.size, (255, 255, 255))
        diff = ImageChops.difference(img_rgb, bg)

        strokes = []
        jdata = getattr(canvas_result, "json_data", None)
        if isinstance(jdata, dict):
            strokes = jdata.get("objects", [])

        if len(strokes) > 0 or diff.getbbox() is not None:
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            st.session_state.handwriting_png[qid_val] = buf.getvalue()
            return True
    except Exception as e:
        st.session_state[f"canvas_err_{qid_val}"] = str(e)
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
        st.info("Tablet ke stylus ya ungli se neeche white pad par likhein:")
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
                    update_streamlit=True,
                    key=f"canvas_{qid}",
                )
            except Exception as e:
                st.error(f"Canvas load error: {e}")
        elif locked:
            if qid in st.session_state.handwriting_png:
                st.image(st.session_state.handwriting_png[qid], caption=f"Saved Answer Q{qid}")
            else:
                st.write("*(Writing pad locked hai)*")

        if f"canvas_err_{qid}" in st.session_state:
            st.caption(f"Save note: {st.session_state[f'canvas_err_{qid}']}")

    b1, b2, b3 = st.columns(3)
    with b1:
        if st.button("Save & Next", disabled=locked, use_container_width=True):
            if q_obj["type"] == "MCQ" and selected is not None:
                st.session_state.answers[qid] = selected
            elif q_obj["type"] == "DESC":
                saved_ok = save_canvas_image(qid, canvas_res)
                if saved_ok or qid in st.session_state.handwriting_png:
                    st.session_state.answers[qid] = "Handwritten PNG Saved"
            st.session_state.review.discard(qid)
            st.session_state.current_idx = (st.session_state.current_idx + 1) % len(QUESTIONS)
            st.rerun()

    with b2:
        if st.button("Mark for Review & Next", disabled=locked, use_container_width=True):
            if q_obj["type"] == "MCQ" and selected is not None:
                st.session_state.answers[qid] = selected
            elif q_obj["type"] == "DESC":
                saved_ok = save_canvas_image(qid, canvas_res)
                if saved_ok or qid in st.session_state.handwriting_png:
                    st.session_state.answers[qid] = "Handwritten PNG Saved"
            st.session_state.review.add(qid)
            st.session_state.current_idx = (st.session_state.current_idx + 1) % len(QUESTIONS)
            st.rerun()

    with b3:
        if st.button("Clear Response", disabled=locked, use_container_width=True):
            st.session_state.answers.pop(qid, None)
            st.session_state.handwriting_png.pop(qid, None)
            st.session_state.pop(f"canvas_err_{qid}", None)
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
    if qid in st.session_state.handwriting_png:
        st.download_button(
            label=f"Download Q{qid} PNG",
            data=st.session_state.handwriting_png[qid],
            file_name=f"JNV_Hindi_Q{qid}.png",
            mime="image/png",
            use_container_width=True,
        )

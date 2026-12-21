from datetime import datetime, timedelta
import hashlib
import io
import json
from pathlib import Path
import re
import pandas as pd
import pytz
import requests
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

try:
    from pypdf import PdfReader
    HAS_PYPDF = True
except Exception:
    HAS_PYPDF = False

IST = pytz.timezone("Asia/Kolkata")
now = datetime.now(IST)

SCHEDULE_PATH = Path("data/exam_schedule.json")
PAPER_PATH = Path("data/hindi_paper_sample.json")
ADMIN_PIN = "1234"
WEBHOOK_URL = st.secrets.get("SHEETS_WEBHOOK_URL", "")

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


@st.cache_data(show_spinner=False)
def extract_questions_from_pdf(pdf_bytes: bytes) -> tuple[list, str]:
    if not HAS_PYPDF:
        return [], "requirements.txt mein 'pypdf' add karke app reboot karein."
    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        pages_text = []
        for p in reader.pages[:25]:
            txt = p.extract_text(extraction_mode="layout") or p.extract_text() or ""
            if txt.strip():
                pages_text.append(txt)
        full_text = "\n".join(pages_text).strip()
        if not full_text:
            return [], "PDF scanned/image lagti hai — ismein selectable text nahi mila."

        skip_phrases = (
            "प्रतिदर्श प्रश्नपत्र",
            "सामान्य निर्देश",
            "शैक्षणिक सत्र",
            "निर्धारित समय",
            "अधिकतम अंक",
            "खंड -",
            "खंड '",
            "खंड घ",
        )

        lines = []
        for raw in full_text.splitlines():
            ln = re.sub(r"\s+", " ", raw.replace("|", " ")).strip()
            if not ln or ln in {".", "।"}:
                continue
            if any(sp in ln for sp in skip_phrases) and len(ln) < 120:
                continue
            lines.append(ln)

        # Match main questions (1, 2, 16) or Roman sub-questions (I, II, III, IV, V)
        q_start = re.compile(r"^(?:प्रश्न\s*)?(?:(\d{1,2})|(I|II|III|IV|V|VI))[\).\:\-\s]+(.+)$", re.IGNORECASE)
        opt_inline = re.findall(r"\(([A-Da-dक-घ])\)\s*([^\(]+)", " ".join(lines[:5]))
        opt_line = re.compile(r"^[\(\[]?([A-Da-dक-घ])[\)\]\.\:\-]\s*(.+)$")

        questions = []
        current = None
        current_label = ""
        qid_counter = 1

        def flush_current():
            nonlocal qid_counter
            if not current:
                return
            q_text = re.sub(r"\s+", " ", current["q"]).strip()
            if len(q_text) < 8:
                return
            opts = [re.sub(r"\s+", " ", o).strip() for o in current["options"] if o.strip()]
            qtype = "MCQ" if len(opts) >= 2 else "DESC"
            item = {"id": qid_counter, "type": qtype, "q": q_text[:600]}
            if qtype == "MCQ":
                item["options"] = opts[:6]
            questions.append(item)
            qid_counter += 1

        for ln in lines[:1200]:
            # Standalone numeric mark lines like "7", "1", "2"
            if re.fullmatch(r"\d{1,2}", ln):
                continue

            m_q = q_start.match(ln)
            m_opt = opt_line.match(ln)
            inline_opts = re.findall(r"\(([A-Da-d])\)\s*([^\(]+)", ln)

            if m_q and not m_opt and len(ln) > 12:
                num_part = m_q.group(1)
                rom_part = (m_q.group(2) or "").upper()
                body = m_q.group(3).strip()

                # Avoid treating pure marks/section headers as questions
                if body.startswith("निर्देशानुसार") or body.startswith("निम्नलिखित"):
                    flush_current()
                    current = {"q": body, "options": []}
                    current_label = num_part or rom_part
                    continue

                if num_part:
                    flush_current()
                    current = {"q": body, "options": []}
                    current_label = num_part
                elif rom_part and current is not None:
                    flush_current()
                    prefix = f"({current_label}.{rom_part}) " if current_label else f"({rom_part}) "
                    current = {"q": prefix + body, "options": []}
                else:
                    if current is None:
                        current = {"q": ln, "options": []}
                    else:
                        current["q"] += " " + ln
            elif len(inline_opts) >= 2 and current is not None:
                before_opts = ln.split("(")[0].strip()
                if before_opts:
                    current["q"] += " " + before_opts
                for _, opt_txt in inline_opts:
                    current["options"].append(opt_txt.strip())
            elif m_opt and current is not None:
                current["options"].append(m_opt.group(2).strip())
            else:
                if current is None:
                    current = {"q": ln, "options": []}
                elif current["options"]:
                    # Continue last option if short, else append to question
                    if len(current["options"][-1]) < 45 and not ln.startswith("विकल्प"):
                        current["options"][-1] += " " + ln
                else:
                    current["q"] += " " + ln

        flush_current()

        if not questions:
            return [], "Text mila, lekin questions parse nahi ho paye."
        return questions[:120], f"{len(reader.pages)} pages se {len(questions[:120])} questions extract hue."
    except Exception as e:
        return [], f"PDF read error: {e}"


def apply_question_set(qs: list, new_title: str | None = None, sig: str = ""):
    normalized = []
    for idx, item in enumerate(qs, start=1):
        if not isinstance(item, dict) or not item.get("q"):
            continue
        qtype = "MCQ" if item.get("type") == "MCQ" and isinstance(item.get("options"), list) and len(item["options"]) >= 2 else "DESC"
        entry = {
            "id": int(item.get("id", idx)),
            "type": qtype,
            "q": str(item["q"]).strip(),
        }
        if qtype == "MCQ":
            entry["options"] = [str(o).strip() for o in item["options"]]
        normalized.append(entry)

    if not normalized:
        return False

    st.session_state["custom_paper_questions"] = normalized
    st.session_state["paper_revision"] = st.session_state.get("paper_revision", 0) + 1
    st.session_state["applied_paper_sig"] = sig
    st.session_state.current_idx = 0
    st.session_state.answers = {}
    st.session_state.desc_uploads = {}
    st.session_state.review = set()
    st.session_state.visited = {normalized[0]["id"]}
    st.session_state.submitted = False
    st.session_state.auto_submitted = False
    st.session_state.sheet_synced = False
    st.session_state.sheet_status = ""

    if new_title:
        cfg = load_schedule()
        save_schedule({**cfg, "exam_title": new_title.strip()})
    return True


def sync_to_google_sheets(payload: dict) -> tuple[bool, str]:
    if not WEBHOOK_URL:
        return False, "SHEETS_WEBHOOK_URL secret set nahi hai."
    try:
        res = requests.post(WEBHOOK_URL, json=payload, timeout=15)
        if res.status_code == 200:
            return True, "Google Sheet mein save ho gaya."
        return False, f"HTTP {res.status_code}: {res.text[:120]}"
    except Exception as e:
        return False, f"Sync error: {e}"


schedule = load_schedule()

for key, val in {
    "student_name": "",
    "student_roll": "",
    "submitted": False,
    "auto_submitted": False,
    "sheet_synced": False,
    "sheet_status": "",
    "current_idx": 0,
    "answers": {},
    "desc_uploads": {},
    "review": set(),
    "visited": set(),
    "pdf_draft_questions": None,
    "pdf_draft_sig": "",
    "pdf_draft_note": "",
    "paper_revision": 0,
    "applied_paper_sig": "",
}.items():
    if key not in st.session_state:
        st.session_state[key] = val

with st.sidebar:
    st.markdown("### Student Details")
    st.session_state.student_name = st.text_input("Name", value=st.session_state.student_name)
    st.session_state.student_roll = st.text_input("Roll / Adm No.", value=st.session_state.student_roll)

    st.divider()
    with st.expander("Teacher / Admin Schedule & Paper"):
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
                    st.session_state.sheet_synced = False
                    st.session_state.sheet_status = ""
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
                    st.session_state.sheet_synced = False
                    st.session_state.sheet_status = ""
                    st.success(save_schedule(new_cfg))
                    st.rerun()

            st.divider()
            pdf_file = st.file_uploader("Upload Question Paper PDF", type=["pdf"], key="paper_pdf_uploader")
            if pdf_file is not None:
                pdf_bytes = pdf_file.getvalue()
                pdf_sig = hashlib.md5(pdf_bytes).hexdigest()
                if st.session_state.pdf_draft_sig != pdf_sig:
                    extracted, note = extract_questions_from_pdf(pdf_bytes)
                    st.session_state.pdf_draft_sig = pdf_sig
                    st.session_state.pdf_draft_note = note
                    st.session_state.pdf_draft_questions = extracted if extracted else None
                if st.session_state.pdf_draft_note:
                    if st.session_state.pdf_draft_questions:
                        st.info(st.session_state.pdf_draft_note)
                    else:
                        st.warning(st.session_state.pdf_draft_note)

            if st.session_state.pdf_draft_questions:
                draft_qs = st.session_state.pdf_draft_questions
                st.caption(f"Ready: {len(draft_qs)} questions")
                if st.button("Apply PDF Questions to Test", key="apply_pdf_btn", use_container_width=True):
                    if apply_question_set(draft_qs, new_title=title_in, sig=f"pdf:{st.session_state.pdf_draft_sig}"):
                        st.success(f"{len(draft_qs)} PDF questions load ho gaye.")
                        st.rerun()

                draft_payload = json.dumps({"paper_title": title_in, "questions": draft_qs}, ensure_ascii=False, indent=2)
                st.download_button(
                    "Download Extracted JSON",
                    data=draft_payload.encode("utf-8"),
                    file_name="extracted_hindi_paper.json",
                    mime="application/json",
                    use_container_width=True,
                )

                edit_json = st.checkbox("Edit Extracted JSON (optional)", key="edit_pdf_json_chk")
                if edit_json:
                    edited_text = st.text_area("JSON", value=draft_payload, height=180, key="pdf_preview_area")
                    if st.button("Apply Edited JSON", key="apply_edited_pdf_btn", use_container_width=True):
                        try:
                            parsed_draft = json.loads(edited_text)
                            qs = parsed_draft.get("questions", []) if isinstance(parsed_draft, dict) else []
                            if apply_question_set(qs, new_title=parsed_draft.get("paper_title") or title_in, sig=f"pdf_edit:{hashlib.md5(edited_text.encode()).hexdigest()}"):
                                st.session_state.pdf_draft_questions = qs
                                st.success("Edited questions load ho gaye.")
                                st.rerun()
                        except Exception as e:
                            st.error(f"JSON error: {e}")

            st.divider()
            paper_file = st.file_uploader("Or Load Hindi Paper JSON", type=["json"], key="paper_json_uploader")
            if paper_file is not None:
                raw_json = paper_file.getvalue().decode("utf-8")
                json_sig = f"json:{hashlib.md5(raw_json.encode()).hexdigest()}"
                if st.session_state.applied_paper_sig != json_sig:
                    try:
                        parsed = json.loads(raw_json)
                        qs = parsed.get("questions", []) if isinstance(parsed, dict) else []
                        if apply_question_set(qs, new_title=parsed.get("paper_title"), sig=json_sig):
                            st.success(f"Loaded {len(qs)} questions.")
                            st.rerun()
                    except Exception as e:
                        st.error(f"Invalid JSON: {e}")

            if "custom_paper_questions" in st.session_state:
                if st.button("Reset to Default Paper", use_container_width=True):
                    st.session_state.pop("custom_paper_questions", None)
                    st.session_state.pdf_draft_questions = None
                    st.session_state.pdf_draft_sig = ""
                    st.session_state.applied_paper_sig = ""
                    st.session_state.paper_revision = st.session_state.get("paper_revision", 0) + 1
                    st.session_state.current_idx = 0
                    st.rerun()

QUESTIONS = load_questions()
if st.session_state.current_idx >= len(QUESTIONS):
    st.session_state.current_idx = 0
if not st.session_state.visited and QUESTIONS:
    st.session_state.visited.add(QUESTIONS[0]["id"])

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

col_q, col_p = st.columns([3, 1])
q_obj = QUESTIONS[st.session_state.current_idx]
qid = q_obj["id"]
rev = st.session_state.paper_revision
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
            key=f"radio_{rev}_{qid}",
        )
    else:
        st.info("Stylus/finger se canvas par likhein ya photo/screenshot upload karein:")
        pen_color = st.selectbox("Ink Color", ["#000080", "#000000", "#1b4332"], key=f"pen_{rev}_{qid}")
        stroke_w = st.slider("Pen Thickness", 1, 6, 2, key=f"width_{rev}_{qid}")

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
                    key=f"canvas_{rev}_{qid}",
                )
            except Exception as e:
                st.warning(f"Canvas fallback active: {e}")
        elif qid in st.session_state.desc_uploads:
            st.image(st.session_state.desc_uploads[qid], caption=f"Uploaded Q{qid}")

        uploaded = st.file_uploader(
            f"Optional: Q{qid} photo/screenshot (PNG/JPG)",
            type=["png", "jpg", "jpeg"],
            disabled=locked,
            key=f"upload_{rev}_{qid}",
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
            if st.button(f"{badge} Q{item_id}", key=f"pal_{rev}_{item_id}", use_container_width=True):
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
            "auto_submitted": st.session_state.auto_submitted,
            "submitted_at_ist": now.strftime("%Y-%m-%d %H:%M:%S"),
            "answers": st.session_state.answers,
        }

        if not st.session_state.sheet_synced:
            ok, msg = sync_to_google_sheets(payload)
            st.session_state.sheet_synced = ok
            st.session_state.sheet_status = msg

        if st.session_state.sheet_synced:
            st.success(st.session_state.sheet_status)
        elif st.session_state.sheet_status:
            st.caption(st.session_state.sheet_status)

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

import streamlit as st
from datetime import datetime, timedelta
import pytz
from streamlit_autorefresh import st_autorefresh

st_autorefresh(interval=1000, key="clock")
now = datetime.now(pytz.timezone("Asia/Kolkata"))

if "start_time" not in st.session_state:
    st.session_state.start_time = now

start = st.session_state.start_time
reading_end = start + timedelta(minutes=1)
exam_end = reading_end + timedelta(minutes=2)

if now < reading_end:
    stage, left, locked = "READING", reading_end - now, True
elif now < exam_end:
    stage, left, locked = "WRITING", exam_end - now, False
else:
    stage, left, locked = "ENDED", timedelta(0), True

mm, ss = divmod(max(0, int(left.total_seconds())), 60)
st.title("Hindi CBT — Step 1 Test")
st.write(f"Stage: **{stage}** | Bacha samay: **{mm:02d}:{ss:02d}**")
st.text_area("Test Box", disabled=locked)

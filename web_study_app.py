import re, json, time
import streamlit as st
from pypdf import PdfReader, PdfWriter
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from io import BytesIO
from gtts import gTTS
from google import genai

st.set_page_config(page_title="MP Naib Tehsildar Pro Studio", page_icon="🎓", layout="wide")
st.title("🎓 MP Naib Tehsildar Exam - DU Professor Pro Studio")

def shade(p, color):
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color)
    p._p.get_or_add_pPr().append(shd)

def add_runs(p, text, color=RGBColor(30, 30, 30)):
    for part in re.split(r'(\*\*.*?\*\*)', text):
        if part.startswith('**') and part.endswith('**'):
            r = p.add_run(part[2:-2])
            r.bold = True
            r.font.color.rgb = RGBColor(0, 51, 102)
        else:
            r = p.add_run(part)
            r.font.color.rgb = color

def make_word(title, md):
    doc = Document()
    tp = doc.add_paragraph()
    shade(tp, "1B365D")
    tr = tp.add_run("  " + title + "  ")
    tr.bold = True
    tr.font.size = Pt(16)
    tr.font.color.rgb = RGBColor(255, 255, 255)

    for raw in md.split('\n'):
        line = raw.strip()
        if not line: continue
        if line.startswith('## ') or line.startswith('# '):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(14)
            shade(p, "E8F1F8")
            r = p.add_run("📘 " + line.lstrip('#').strip().replace('**', ''))
            r.bold = True
            r.font.size = Pt(13)
            r.font.color.rgb = RGBColor(0, 70, 140)
        elif line.startswith('### '):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            r = p.add_run("🔹 " + line.lstrip('#').strip().replace('**', ''))
            r.bold = True
            r.font.size = Pt(11.5)
            r.font.color.rgb = RGBColor(128, 0, 64)
        elif "EXAM TRAP" in line.upper() or "⚠️" in line or "परीक्षा जाल" in line:
            p = doc.add_paragraph()
            shade(p, "FFF2CC")
            r = p.add_run("⚠️ " + line.replace('**', '').lstrip('-* '))
            r.bold = True
            r.font.color.rgb = RGBColor(180, 0, 0)
        elif "उदाहरण" in line or "💡" in line:
            p = doc.add_paragraph()
            shade(p, "EBF7EE")
            r = p.add_run("💡 " + line.replace('**', '').lstrip('-* '))
            r.font.color.rgb = RGBColor(0, 100, 40)
        elif line.startswith('* ') or line.startswith('- '):
            p = doc.add_paragraph(style='List Bullet')
            add_runs(p, line[2:])
        else:
            p = doc.add_paragraph()
            add_runs(p, line)
    bio = BytesIO()
    doc.save(bio)
    return bio.getvalue()

with st.sidebar:
    st.header("⚙️ Settings")
           default_key = st.secrets.get("GEMINI_API_KEY", "")
    api_key = st.text_input("Gemini API Key:", value=default_key, type="password")
    model_choice = st.selectbox("Primary AI Model:", ["gemini-3.5-flash", "gemini-4-hydrogen", "gemini-3.8-flash", "gemini-3.1-flash-lite"])
    up_file = st.file_uploader("Upload Bare Act / Notes PDF", type=["pdf"])

if not api_key or not up_file:
    st.info("👈 Shuru karne ke liye left side se apni PDF file upload karein.")
    st.stop()

client = genai.Client(api_key=api_key)

if "pdf_path" not in st.session_state or st.session_state.get("last_f") != up_file.name:
    with open("temp_uploaded.pdf", "wb") as f:
        f.write(up_file.getbuffer())
    st.session_state.pdf_path = "temp_uploaded.pdf"
    st.session_state.total_p = len(PdfReader("temp_uploaded.pdf").pages)
    st.session_state.last_f = up_file.name

tp = st.session_state.total_p
st.sidebar.success(f"✅ {up_file.name} (Kul Pages: {tp})")
c1, c2 = st.sidebar.columns(2)
sp = c1.number_input("Start Page", 1, tp, 1)
ep = c2.number_input("End Page", sp, tp, min(10, tp))

def get_chunk(s, e):
    r = PdfReader(st.session_state.pdf_path)
    w = PdfWriter()
    for p in range(s - 1, e):
        w.add_page(r.pages[p])
    with open("selected_range.pdf", "wb") as f:
        w.write(f)
    return client.files.upload(file="selected_range.pdf")

def ask_ai(f_obj, prompt, primary):
    order = [primary] + [m for m in ["gemini-3.5-flash", "gemini-4-hydrogen", "gemini-3.8-flash", "gemini-3.1-flash-lite"] if m != primary]
    for m in order:
        try:
            return client.models.generate_content(model=m, contents=[f_obj, prompt]).text, m
        except Exception:
            st.toast(f"{m} busy hai, agla model try kar rahe hain...")
            time.sleep(2)
    return None, None

t1, t2, t3, t4 = st.tabs(["📝 Colorful Notes", "🎯 Interactive Quiz (Live Score)", "🎧 Hindi Audio Notes", "💬 Doubt Solver"])

with t1:
    st.subheader(f"DU Law Professor Classroom Notes (Pages {sp}-{ep})")
    if st.button("✨ Colorful Professor Notes & Exam Traps Banayein"):
        with st.spinner("देवनागरी हिंदी में विस्तृत नोट्स बन रहे हैं..."):
            chk = get_chunk(sp, ep)
            p_notes = (
                f"तुम DU के Senior Law Professor हो और MP नायब तहसीलदार परीक्षा के विशेषज्ञ हो। पृष्ठ {sp} से {ep} तक की प्रत्येक धारा और नियम को क्रमवार पढ़ाओ (एक भी धारा छोड़नी नहीं है)। "
                "आउटपुट शुद्ध हिंदी (देवनागरी) में ठीक इस प्रारूप में लिखो:\n"
                "## धारा [संख्या] : [शीर्षक]\n"
                "### 1. प्रोफेसर की कक्षा व्याख्या:\n- धारा का उद्देश्य और प्रत्येक उप-धारा की गहरी व्याख्या।\n"
                "### 2. शर्तें एवं अपवाद (Provisos & Exceptions):\n- सभी शर्तें और अपवाद स्पष्ट करो।\n"
                "### 3. परीक्षा के हॉटस्पॉट एवं Exam Traps:\n- सक्षम अधिकारी, समय-सीमा और जुर्माना बोल्ड में लिखो।\n"
                "- ⚠️ EXAM TRAP (परीक्षा जाल): एग्जामिनर इस धारा में कहाँ छात्र को फँसाता है, स्पष्ट चेतावनी दो।\n"
                "- 💡 व्यावहारिक उदाहरण: गाँव या राजस्व न्यायालय का एक ठोस उदाहरण दो।"
            )
            out, used = ask_ai(chk, p_notes, model_choice)
            if out:
                st.caption(f"✨ Model: {used}")
                st.markdown(out)
                wb = make_word(f"DU Professor Notes (Pages {sp}-{ep})", out)
                st.download_button(f"📥 Download Colorful Word File (P{sp}-{ep})", wb, f"Notes_P{sp}_to_P{ep}.docx")
            else:
                st.error("Saare models abhi busy hain, thodi der baad try karein.")

with t2:
    st.subheader(f"Interactive Clickable Mock Test (Pages {sp}-{ep})")
    nq = st.slider("Kitne sawal chahiye?", 5, 15, 5)
    if st.button("🎯 Naya Interactive Quiz Shuru Karein"):
        with st.spinner("आपके लिए इंटरैक्टिव प्रश्न तैयार हो रहे हैं..."):
            chk = get_chunk(sp, ep)
            q_prompt = (
                f"केवल पृष्ठ {sp} से {ep} के अंदर से MP नायब तहसीलदार परीक्षा के {nq} कठिन और Exam-Trap वाले MCQs शुद्ध हिंदी (देवनागरी) में बनाओ। "
                "आउटपुट केवल valid JSON list के रूप में दो (कोई अतिरिक्त text नहीं), इस exact format में:\n"
                '[{"q": "प्रश्न यहाँ लिखें?", "options": ["A) विकल्प 1", "B) विकल्प 2", "C) विकल्प 3", "D) विकल्प 4"], "ans": "A) विकल्प 1", "exp": "धारा सहित व्याख्या"}]'
            )
            raw_json, used = ask_ai(chk, q_prompt, model_choice)
            if raw_json:
                try:
                    clean_j = raw_json.strip().removeprefix("```json").removeprefix("```").removesuffix("```").strip()
                    st.session_state.quiz_data = json.loads(clean_j)
                    st.session_state.quiz_submitted = False
                except Exception:
                    st.error("Quiz format mein thodi dikkat aayi, ek baar phir button dabayein.")
            else:
                st.error("Saare models busy hain, thodi der baad try karein.")

    if "quiz_data" in st.session_state and st.session_state.quiz_data:
        with st.form("quiz_form"):
            user_answers = {}
            for idx, item in enumerate(st.session_state.quiz_data):
                st.markdown(f"**प्रश्न {idx+1}: {item['q']}**")
                user_answers[idx] = st.radio(f"Sawal {idx+1}:", item["options"], key=f"q_radio_{idx}", index=None, label_visibility="collapsed")
                st.write("---")
            if st.form_submit_button("✅ Test Submit Karein aur Live Score Dekhein"):
                st.session_state.quiz_submitted = True
                st.session_state.user_ans = user_answers

        if st.session_state.get("quiz_submitted"):
            score = 0
            total_q = len(st.session_state.quiz_data)
            for idx, item in enumerate(st.session_state.quiz_data):
                u_ans = st.session_state.user_ans.get(idx)
                if u_ans == item["ans"]:
                    score += 1
                    st.success(f"✔️ प्रश्न {idx+1}: सही उत्तर! ({item['ans']}) — {item['exp']}")
                else:
                    st.error(f"❌ प्रश्न {idx+1}: आपका उत्तर: {u_ans or 'नहीं चुना'} | सही उत्तर: **{item['ans']}** — {item['exp']}")
            st.info(f"🏆 **आपका अंतिम स्कोर: {score} / {total_q}**")

with t3:
    st.subheader(f"🎧 Sun Kar Revision Karein — Hindi Audio Lecture (Pages {sp}-{ep})")
    if st.button("🎙️ Hindi Audio Lecture (MP3) Banayein"):
        with st.spinner("Professor AI ऑडियो स्क्रिप्ट लिखकर आवाज़ रिकॉर्ड कर रहा है..."):
            chk = get_chunk(sp, ep)
            audio_prompt = (
                f"तुम DU के Law Professor हो। पृष्ठ {sp} से {ep} तक की सभी धाराओं और परीक्षा के महत्वपूर्ण बिंदुओं को एक रोचक, स्पष्ट हिंदी ऑडियो लेक्चर के रूप में समझाओ। "
                "कोई भी star (**), hash (#), या ब्रैकेट मत लगाना—सीधे बोलने योग्य शुद्ध हिंदी वाक्य लिखना।"
            )
            script_text, used = ask_ai(chk, audio_prompt, model_choice)
            if script_text:
                tts = gTTS(text=script_text, lang="hi", slow=False)
                audio_fp = BytesIO()
                tts.write_to_fp(audio_fp)
                st.audio(audio_fp.getvalue(), format="audio/mp3")
                st.download_button(f"📥 Download Audio MP3 (P{sp}-{ep})", audio_fp.getvalue(), f"Audio_P{sp}_to_P{ep}.mp3", mime="audio/mp3")
                with st.expander("📄 Audio ki Hindi Script Padhein"):
                    st.write(script_text)
            else:
                st.error("Saare models busy hain, thodi der baad try karein.")

with t4:
    st.subheader(f"Doubt Solver (Pages {sp}-{ep})")
    uq = st.text_area("Apna sawal likhein:")
    if st.button("Jawab Dhoondhein"):
        if uq.strip():
            with st.spinner("Professor AI उत्तर लिख रहा है..."):
                chk = get_chunk(sp, ep)
                p4 = f"तुम DU Law Professor हो। केवल इन पृष्ठों के आधार पर इस प्रश्न का विस्तृत, धारा-वार उत्तर शुद्ध हिंदी (देवनागरी) में दो और इसमें छिपा '⚠️ EXAM TRAP' भी बताओ: {uq}"
                out, used = ask_ai(chk, p4, model_choice)
                if out:
                    st.caption(f"✨ Model: {used}")
                    st.markdown(out)
                else:
                    st.error("Saare models busy hain, thodi der baad try karein.")

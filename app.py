import streamlit as st
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from datetime import datetime
from PIL import Image
import io
import os
import copy
import json
import re
import subprocess
import tempfile
import urllib.request
import urllib.error
import base64

st.set_page_config(page_title="DPR Generator", page_icon="🏗️", layout="wide")
st.title("🏗️ ყოველდღიური რეპორტის გენერატორი (DPR)")
st.caption("სითი მოლი საბურთალო — სრული ავტომატიზაცია")

# ==================== HARDCODED API KEY ====================
HARDCODED_API_KEY = "AQ.Ab8RN6LV_EALv0omCQJpuODXs_L90cGgzwmYdNsC6YkQvLqzSg"
AUTOSAVE_FILE = "dpr_autosave.json"

WEATHER_CONDITIONS = [
    "",
    "მზიანი/sunny",
    "ნაწ. მოღრ./p. cloudy",
    "მოღრუბლ./cloudy",
    "წვიმიანი/rainy",
    "თოვლიანი/snowy"
]

target_file = None
for fname in ["template.docx", "template_2.docx", "CMC-CMS-DPR-007-20261008-Rev00.docx"]:
    if os.path.exists(fname):
        target_file = fname
        break

if not target_file:
    st.error("ვერ მოიძებნა 'template.docx'!")
    st.stop()

def load_draft():
    if os.path.exists(AUTOSAVE_FILE):
        try:
            with open(AUTOSAVE_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

def save_draft(data):
    try:
        with open(AUTOSAVE_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

draft = load_draft()

# ==================== AUTOMATIC WEATHER FETCHER ====================
def fetch_tbilisi_weather(target_date_str):
    url = (
        "https://api.open-meteo.com/v1/forecast?latitude=41.7225&longitude=44.7385"
        "&hourly=temperature_2m,weather_code,wind_speed_10m&wind_speed_unit=ms"
        f"&timezone=Asia%2FTbilisi&start_date={target_date_str}&end_date={target_date_str}"
    )
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=10) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    hourly = data.get("hourly", {})
    temps = hourly.get("temperature_2m", [])
    codes = hourly.get("weather_code", [])
    winds = hourly.get("wind_speed_10m", [])

    def wmo_to_cond(code):
        if code == 0:
            return "მზიანი/sunny"
        if code in (1, 2):
            return "ნაწ. მოღრ./p. cloudy"
        if code in (3, 45, 48):
            return "მოღრუბლ./cloudy"
        if code in (71, 73, 75, 77, 85, 86):
            return "თოვლიანი/snowy"
        return "წვიმიანი/rainy"

    def get_slot(h):
        val = round(temps[h]) if h < len(temps) and temps[h] is not None else 20
        t_str = f"+{val}°C" if val > 0 else f"{val}°C"
        w_str = f"{winds[h]:.1f} მ/წ" if h < len(winds) and winds[h] is not None else "1.5 მ/წ"
        c_str = wmo_to_cond(codes[h]) if h < len(codes) and codes[h] is not None else "მზიანი/sunny"
        return t_str, w_str, c_str

    t9_v, w9_v, c9_v = get_slot(9)
    t14_v, w14_v, c14_v = get_slot(14)
    t18_v, w18_v, c18_v = get_slot(18)

    return {
        "t9": t9_v, "w9": w9_v, "cond9": c9_v,
        "t14": t14_v, "w14": w14_v, "cond14": c14_v,
        "t18": t18_v, "w18": w18_v, "cond18": c18_v
    }

# ==================== GOOGLE GEMINI 3.8 FLASH BATCH PHOTO ANALYZER ====================
def format_pic_caption(slot_num, desc_text):
    prefix = f"სურ./Pic. {slot_num}" if slot_num in (2, 4) else f"სურ./Pic.{slot_num}"
    clean_desc = re.sub(r"^(სურ\./Pic\.\s*\d+\s*)", "", str(desc_text or "")).strip()
    clean_desc = clean_desc.strip('"\'.,;:- ')
    return f"{prefix} {clean_desc}" if clean_desc else prefix

def extract_text_from_gemini_response(resp_json):
    candidates = resp_json.get("candidates", [])
    if not candidates:
        return ""
    parts = candidates[0].get("content", {}).get("parts", [])
    for part in parts:
        if "text" in part and not part.get("thought", False):
            return part["text"].strip()
    return ""

def call_google_gemini_api(parts_list, json_mode=False):
    gen_config = {"temperature": 0.1}
    if json_mode:
        gen_config["responseMimeType"] = "application/json"

    payload = {
        "contents": [
            {
                "role": "user",
                "parts": parts_list
            }
        ],
        "generationConfig": gen_config
    }
    body_bytes = json.dumps(payload).encode("utf-8")

    # Updated to use gemini-3.8-flash first as required by Google API
    endpoints = [
        f"https://generativelanguage.googleapis.com/v1beta/models/gemini-3.8-flash:generateContent?key={HARDCODED_API_KEY}",
        f"https://aiplatform.googleapis.com/v1/publishers/google/models/gemini-3.8-flash:generateContent?key={HARDCODED_API_KEY}",
        f"https://aiplatform.googleapis.com/v1beta1/publishers/google/models/gemini-3.8-flash:generateContent?key={HARDCODED_API_KEY}",
        f"https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent?key={HARDCODED_API_KEY}",
    ]

    last_error = None
    for url in endpoints:
        try:
            req = urllib.request.Request(
                url,
                data=body_bytes,
                headers={
                    "Content-Type": "application/json",
                    "x-goog-api-key": HARDCODED_API_KEY
                },
                method="POST"
            )
            with urllib.request.urlopen(req, timeout=40) as resp:
                resp_json = json.loads(resp.read().decode("utf-8"))
                out_text = extract_text_from_gemini_response(resp_json)
                if out_text:
                    return out_text
        except urllib.error.HTTPError as he:
            err_body = ""
            try:
                err_body = he.read().decode("utf-8", errors="ignore")
            except Exception:
                pass
            last_error = f"HTTP {he.code}: {err_body[:250] if err_body else he.reason}"
        except Exception as ex:
            last_error = str(ex)

    raise RuntimeError(last_error or "API-სთან დაკავშირება ვერ მოხერხდა.")

def analyze_photos_batch_via_api(uploaded_files_map):
    ordered_keys = sorted(uploaded_files_map.keys(), key=lambda x: int(x))
    parts = [
        {
            "text": (
                "დაათვალიერე ქვემოთ მოცემული სამშენებლო ობიექტის ფოტოები. "
                "თითოეული ფოტოსთვის დაწერე მოკლე, 2-4 სიტყვიანი ქართული სამშენებლო აღწერა "
                "(მაგალითად: შპუნტების მონტაჟი, ხიმინჯების გაბურღვა, მიწის სამუშაოები, "
                "არმირების სამუშაოები, ყალიბების მოწყობა, ბეტონის ჩასხმა). "
                "დააბრუნე მხოლოდ JSON ობიექტი, სადაც key არის ფოტოს ინდექსი (მაგ: \"0\", \"1\") "
                "და value არის სამშენებლო სამუშაოს ქართული დასახელება."
            )
        }
    ]

    for k in ordered_keys:
        raw_bytes = uploaded_files_map[k].getvalue()
        img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
        img.thumbnail((768, 768))
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=80)
        b64_str = base64.b64encode(buf.getvalue()).decode("utf-8")

        parts.append({"text": f"ფოტო ინდექსი \"{k}\":"})
        parts.append({
            "inlineData": {
                "mimeType": "image/jpeg",
                "data": b64_str
            }
        })

    raw_response = call_google_gemini_api(parts, json_mode=True)
    cleaned_json = re.sub(r"^```(?:json)?|```$", "", raw_response.strip(), flags=re.MULTILINE).strip()
    parsed = json.loads(cleaned_json)

    results = {}
    for k in ordered_keys:
        slot_num = int(k) + 1
        desc = parsed.get(str(k)) or parsed.get(int(k) if k.isdigit() else k) or "შპუნტების მონტაჟი"
        results[k] = format_pic_caption(slot_num, desc)
    return results

# ==================== SIDEBAR ====================
default_date = datetime.today().date()
if draft.get("rep_date"):
    try:
        default_date = datetime.strptime(draft["rep_date"], "%Y-%m-%d").date()
    except Exception:
        pass

with st.sidebar:
    st.header("⚙️ მართვის პანელი")

    if st.button("🌤️ ამინდის ავტო-შევსება (Auto Weather)", use_container_width=True, type="primary"):
        try:
            dt_str = st.session_state.get("rep_date_input", default_date).strftime("%Y-%m-%d")
            w_data = fetch_tbilisi_weather(dt_str)
            draft.update(w_data)
            for k, v in w_data.items():
                st.session_state[f"wk_{k}"] = v
            save_draft(draft)
            st.toast("✅ ამინდი წარმატებით შეივსო!", icon="🌤️")
            st.rerun()
        except Exception as e:
            st.error(f"ამინდის წამოღება ვერ მოხერხდა: {e}")

    col_sb1, col_sb2 = st.columns(2)
    if col_sb1.button("⚡ Auto-Fill Sample", use_container_width=True):
        sample_data = {
            "rep_num": "008",
            "rep_date": datetime.today().strftime("%Y-%m-%d"),
            "prepared_by": "მურად ახალაძე",
            "custom_doc_code": f"CMC-CMS-DPR-008-{datetime.today().strftime('%Y%m%d')}-Rev00",
            "client_name": "შპს „აი ჯი დეველოფმენტ ჯორჯია“",
            "site_location": "ქ.თბილისი ქავთარაძის ქ. №1",
            "t9": "+21°C", "w9": "1.8 მ/წ", "cond9": "მზიანი/sunny",
            "t14": "+24°C", "w14": "2.1 მ/წ", "cond14": "ნაწ. მოღრ./p. cloudy",
            "t18": "+22°C", "w18": "1.5 მ/წ", "cond18": "მზიანი/sunny",
            "task_count": 1,
            "tasks": [
                {
                    "num": 1,
                    "contractor": "ბკ ქონსთრაქშენი",
                    "manpower": "10",
                    "wbs": "",
                    "name": "შპუნტების მონტაჟი",
                    "desc": "მიმდინარეობს E ბლოკში შპუნტების მონტაჟი"
                }
            ],
            "photo_slots_count": 6,
            "captions": {
                "0": "სურ./Pic.1 შპუნტების მონტაჟი",
                "1": "სურ./Pic. 2 შპუნტების მონტაჟი",
                "2": "სურ./Pic.3 შპუნტების მონტაჟი",
                "3": "სურ./Pic. 4 შპუნტების მონტაჟი",
                "4": "სურ./Pic.5 შპუნტების მონტაჟი",
                "5": "სურ./Pic.6 შპუნტების მონტაჟი"
            },
            "staff_count": 3,
            "staff": [
                {"num": 1, "comp": "სიემსი", "pos": "პროექტის მენეჯერი", "name": "ავთო ჯაბაური", "phone": "577 252 282", "mail": "a.jabauri@cmc.ge"},
                {"num": 2, "comp": "სიემსი", "pos": "ობიექტის ზედამხედველი", "name": "მურად ახალაძე", "phone": "598 109 291", "mail": "m.akhaladze@cmc.ge"},
                {"num": 3, "comp": "ბკ ქონსთრაქშენი", "pos": "ობიექტის ზედამხედველი", "name": "ლაშა სამხარაძე", "phone": "598 250 660", "mail": "l.samkharadze@bkconstruction.ge"}
            ]
        }
        save_draft(sample_data)
        st.session_state.clear()
        st.rerun()

    if col_sb2.button("🔄 Reset Draft", use_container_width=True):
        if os.path.exists(AUTOSAVE_FILE):
            os.remove(AUTOSAVE_FILE)
        st.session_state.clear()
        st.rerun()

    st.caption("ყველა ცვლილება ინახება ავტომატურად.")

if "docx_bytes" not in st.session_state:
    st.session_state["docx_bytes"] = None
    st.session_state["pdf_bytes"] = None
    st.session_state["doc_code"] = None

# ==================== INPUT FIELDS ====================
st.subheader("1. ძირითადი ინფორმაცია / General Info")
col1, col2, col3, col4 = st.columns([1, 1, 1.5, 2])
rep_num = col1.text_input("რეპორტის №", value=draft.get("rep_num", ""))
rep_date = col2.date_input("თარიღი", value=default_date, key="rep_date_input")
prepared_by = col3.text_input("მოამზადა / Prepared by", value=draft.get("prepared_by", ""))
custom_doc_code = col4.text_input("დოკუმენტის კოდი / Doc Code", value=draft.get("custom_doc_code", ""))

col_c1, col_c2 = st.columns(2)
client_name = col_c1.text_input("დამკვეთი / Client", value=draft.get("client_name", ""))
site_location = col_c2.text_input("ადგილმდებარეობა / Location", value=draft.get("site_location", ""))

st.divider()

st.subheader("2. ამინდი / Weather")
for k in ["t9", "w9", "cond9", "t14", "w14", "cond14", "t18", "w18", "cond18"]:
    if f"wk_{k}" not in st.session_state:
        val = draft.get(k, "")
        if k.startswith("cond") and val not in WEATHER_CONDITIONS:
            val = ""
        st.session_state[f"wk_{k}"] = val

w1, w2, w3 = st.columns(3)
w1.markdown("#### 09:00")
t9 = w1.text_input("ტემპერატურა (09:00)", key="wk_t9")
w9 = w1.text_input("ქარი (09:00)", key="wk_w9")
cond9 = w1.selectbox("ამინდის პირობა (09:00)", WEATHER_CONDITIONS, key="wk_cond9")

w2.markdown("#### 14:00")
t14 = w2.text_input("ტემპერატურა (14:00)", key="wk_t14")
w14 = w2.text_input("ქარი (14:00)", key="wk_w14")
cond14 = w2.selectbox("ამინდის პირობა (14:00)", WEATHER_CONDITIONS, key="wk_cond14")

w3.markdown("#### 18:00")
t18 = w3.text_input("ტემპერატურა (18:00)", key="wk_t18")
w18 = w3.text_input("ქარი (18:00)", key="wk_w18")
cond18 = w3.selectbox("ამინდის პირობა (18:00)", WEATHER_CONDITIONS, key="wk_cond18")

st.divider()

st.subheader("3. სამუშაოების აღწერა / Daily Works")
saved_task_count = int(draft.get("task_count", 1))
task_count = st.number_input("სამუშაოების რაოდენობა", min_value=1, max_value=25, value=saved_task_count)

draft_tasks = draft.get("tasks", [])
tasks = []
for i in range(int(task_count)):
    st.markdown(f"**სამუშაო #{i+1}**")
    tc1, tc2, tc3, tc4, tc5 = st.columns([2, 1, 1, 2, 4])
    t_prev = draft_tasks[i] if i < len(draft_tasks) else {}
    w_name = tc1.text_input(f"დასახელება #{i+1}", value=t_prev.get("name", ""), key=f"wn_{i}")
    m_pow = tc2.text_input(f"პერსონალი #{i+1}", value=t_prev.get("manpower", ""), key=f"mp_{i}")
    wbs_c = tc3.text_input(f"WBS #{i+1}", value=t_prev.get("wbs", ""), key=f"wbs_{i}")
    c_tor = tc4.text_input(f"კონტრაქტორი #{i+1}", value=t_prev.get("contractor", ""), key=f"co_{i}")
    desc = tc5.text_input(f"აღწერა #{i+1}", value=t_prev.get("desc", ""), key=f"de_{i}")
    tasks.append({"num": i + 1, "contractor": c_tor, "manpower": m_pow, "wbs": wbs_c, "name": w_name, "desc": desc})

st.divider()

st.subheader("4. სამუშაოების ფოტომასალა / Photos & Descriptions")
st.info("💡 ატვირთეთ ფოტოები და დააჭირეთ AI გენერირების ღილაკს — ყველა ფოტო ერთიანად გაიგზავნება Gemini 3.8 Flash API-ში.")

saved_photo_slots = min(int(draft.get("photo_slots_count", 6)), 100)
col_ps1, col_ps2 = st.columns([2, 2])
photo_slots_count = col_ps1.number_input("რამდენი ფოტოს ატვირთვა გსურთ?", min_value=1, max_value=100, value=saved_photo_slots)
draft_caps = draft.get("captions", {})

uploaded_files_map = {}
photo_containers = []
for pi in range(int(photo_slots_count)):
    p_c1, p_c2 = st.columns([2, 3])
    up_file = p_c1.file_uploader(f"ფოტო #{pi+1}", type=["jpg", "jpeg", "png"], key=f"photo_up_{pi}")
    if up_file is not None:
        uploaded_files_map[str(pi)] = up_file
    photo_containers.append((pi, p_c2, up_file))

col_ps2.write("")
if col_ps2.button("✨ ფოტოების აღწერის ავტო-გენერირება (AI)", use_container_width=True, type="primary"):
    if not uploaded_files_map:
        st.warning("⚠️ ჯერ ატვირთეთ მინიმუმ 1 ფოტო, რომ AI-მ შეძლოს მისი გაანალიზება!")
    else:
        with st.spinner("🤖 ფოტოები იგზავნება Gemini 3.8 Flash API-ში..."):
            try:
                batch_captions = analyze_photos_batch_via_api(uploaded_files_map)
                for idx_str, ai_cap in batch_captions.items():
                    draft_caps[idx_str] = ai_cap
                    st.session_state[f"photo_cap_{idx_str}"] = ai_cap
                draft["captions"] = draft_caps
                save_draft(draft)
                st.toast("✅ AI-მ ყველა ატვირთული ფოტო წარმატებით გააანალიზა!", icon="✨")
                st.rerun()
            except Exception as api_err:
                st.error(f"Google API შეცდომა: {api_err}")

photos_data = []
for pi, p_c2, up_file in photo_containers:
    if f"photo_cap_{pi}" not in st.session_state:
        default_prefix = f"სურ./Pic. {pi+1} " if (pi + 1) in (2, 4) else f"სურ./Pic.{pi+1} "
        st.session_state[f"photo_cap_{pi}"] = draft_caps.get(str(pi), default_prefix)
    p_caption = p_c2.text_input(f"აღწერა #{pi+1}", key=f"photo_cap_{pi}")
    draft_caps[str(pi)] = p_caption
    if up_file is not None:
        photos_data.append({"file": up_file, "caption": p_caption, "num": pi + 1})

st.divider()

st.subheader("5. სამშენებლო მოედანზე მომუშავე პერსონალი / Key Staff")
saved_staff_count = int(draft.get("staff_count", 0))
staff_count = st.number_input("თანამშრომლების რაოდენობა", min_value=0, max_value=30, value=saved_staff_count)

draft_staff = draft.get("staff", [])
staff_members = []
for si in range(int(staff_count)):
    st.markdown(f"**თანამშრომელი #{si+1}**")
    sc1, sc2, sc3, sc4, sc5 = st.columns([2, 2, 2, 2, 3])
    st_prev = draft_staff[si] if si < len(draft_staff) else {}
    s_comp = sc1.text_input("კომპანია", value=st_prev.get("comp", ""), key=f"st_c_{si}")
    s_pos = sc2.text_input("პოზიცია", value=st_prev.get("pos", ""), key=f"st_p_{si}")
    s_name = sc3.text_input("სახელი და გვარი", value=st_prev.get("name", ""), key=f"st_n_{si}")
    s_phone = sc4.text_input("ტელ. ნომერი", value=st_prev.get("phone", ""), key=f"st_ph_{si}")
    s_mail = sc5.text_input("ელ. ფოსტა", value=st_prev.get("mail", ""), key=f"st_m_{si}")
    staff_members.append({"num": si + 1, "comp": s_comp, "pos": s_pos, "name": s_name, "phone": s_phone, "mail": s_mail})

save_draft({
    "rep_num": rep_num,
    "rep_date": rep_date.strftime("%Y-%m-%d"),
    "prepared_by": prepared_by,
    "custom_doc_code": custom_doc_code,
    "client_name": client_name,
    "site_location": site_location,
    "t9": t9, "w9": w9, "cond9": cond9,
    "t14": t14, "w14": w14, "cond14": cond14,
    "t18": t18, "w18": w18, "cond18": cond18,
    "task_count": int(task_count),
    "tasks": tasks,
    "photo_slots_count": int(photo_slots_count),
    "captions": draft_caps,
    "staff_count": int(staff_count),
    "staff": staff_members
})

# ==================== DOCX HELPERS ====================
def clear_cell_completely(cell):
    tc = cell._tc
    for child in list(tc):
        if not child.tag.endswith('tcPr'):
            tc.remove(child)
    cell.add_paragraph()

def safe_replace(p, old, new):
    if old in p.text:
        for r in p.runs:
            if old in r.text:
                r.text = r.text.replace(old, str(new))
        if old in p.text:
            p.text = p.text.replace(old, str(new))

def set_single_page_break_before_row(row):
    for pbb in row._tr.xpath('.//w:pageBreakBefore'):
        pbb.getparent().remove(pbb)
    for br in row._tr.xpath('.//w:br[@w:type="page"]'):
        br.getparent().remove(br)
    if len(row.cells) > 0 and len(row.cells[0].paragraphs) > 0:
        first_p = row.cells[0].paragraphs[0]
        first_p.paragraph_format.page_break_before = True
        first_p.paragraph_format.keep_with_next = True

def populate_cell(cell, text, font_size=8.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    clear_cell_completely(cell)
    try:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    except Exception:
        pass
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.05
    r = p.add_run(str(text) if text is not None else "")
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.color.rgb = RGBColor(0, 0, 0)

def populate_photo_caption_cell(cell, caption_text, font_size=9.0):
    clear_cell_completely(cell)
    try:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    except Exception:
        pass
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = 1.05

    txt = str(caption_text or "").strip()
    m = re.match(r"^(სურ\./Pic\.\s*\d+)\s*(.*)$", txt)
    if m:
        r1 = p.add_run(m.group(1))
        r1.font.size = Pt(font_size)
        r1.font.bold = True
        r1.font.color.rgb = RGBColor(0, 0, 0)
        if m.group(2):
            r2 = p.add_run(f" {m.group(2)}")
            r2.font.size = Pt(font_size)
            r2.font.bold = False
            r2.font.color.rgb = RGBColor(0, 0, 0)
    else:
        r = p.add_run(txt)
        r.font.size = Pt(font_size)
        r.font.bold = False
        r.font.color.rgb = RGBColor(0, 0, 0)

def insert_centered_picture(cell, file_bytes, width=Inches(3.10), max_h=Inches(1.65)):
    clear_cell_completely(cell)
    try:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    except Exception:
        pass
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run()
    try:
        img = Image.open(io.BytesIO(file_bytes))
        w_px, h_px = img.size
        if (3.10 / (w_px / float(h_px))) > 1.65:
            r.add_picture(io.BytesIO(file_bytes), height=max_h)
        else:
            r.add_picture(io.BytesIO(file_bytes), width=width)
    except Exception:
        r.add_picture(io.BytesIO(file_bytes), width=width)

def set_clean_wind_cell(cell, wind_val):
    clear_cell_completely(cell)
    try:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    except Exception:
        pass
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = 1.0
    lbl = p.add_run("ქარის სიჩქარე Wind Speed:\n")
    lbl.font.size = Pt(7.5)
    lbl.font.bold = False
    lbl.font.color.rgb = RGBColor(0, 0, 0)
    val = p.add_run(str(wind_val if wind_val else "-"))
    val.font.size = Pt(8.5)
    val.font.bold = True
    val.font.color.rgb = RGBColor(0, 0, 0)

st.write("")
generate_btn = st.button("🚀 რეპორტის შექმნა / Generate DPR", type="primary", use_container_width=True)

# ==================== DOCUMENT GENERATION ====================
if generate_btn:
    try:
        doc = docx.Document(target_file)
        formatted_date = rep_date.strftime("%Y/%m/%d")
        final_doc_code = custom_doc_code.strip() if custom_doc_code.strip() else f"CMC-CMS-DPR-{rep_num or '001'}-{rep_date.strftime('%Y%m%d')}-Rev00"

        for br in doc._body._element.xpath('.//w:br[@w:type="page"]'):
            br.getparent().remove(br)
        for pbb in doc._body._element.xpath('.//w:pageBreakBefore'):
            pbb.getparent().remove(pbb)

        replacements = {
            "{{ doc_code }}": final_doc_code,
            "{{ rep_num }}": rep_num if rep_num else "-",
            "{{ rep_date }}": formatted_date,
            "{{ client }}": client_name if client_name else "-",
            "{{ location }}": site_location if site_location else "-",
            "{{ prepared_by }}": prepared_by if prepared_by else "-",
            "{{ t9 }}": t9 if t9 else "-",
            "{{ cond9 }}": cond9 if cond9 else "",
            "{{ w9 }}": w9 if w9 else "-",
            "{{ t14 }}": t14 if t14 else "-",
            "{{ cond14 }}": cond14 if cond14 else "",
            "{{ w14 }}": w14 if w14 else "-",
            "{{ t18 }}": t18 if t18 else "-",
            "{{ cond18 }}": cond18 if cond18 else "",
            "{{ w18 }}": w18 if w18 else "-",
            "007": rep_num if rep_num else "-",
            "2026/10/08": formatted_date,
            "მურად ახალაძე": prepared_by if prepared_by else "-",
            "სამუშაეობის": "სამუშაოების",
            "სამუშაეობა": "სამუშაოები"
        }

        for p in doc.paragraphs:
            for k, v in replacements.items():
                safe_replace(p, k, v)

        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for k, v in replacements.items():
                            safe_replace(p, k, v)

            for r_idx, row in enumerate(table.rows):
                row_txt = " ".join([c.text for c in row.cells]).lower()
                if ("9:00" in row_txt or "09:00" in row_txt) and "14:00" in row_txt and "18:00" in row_txt:
                    if r_idx + 1 < len(table.rows):
                        tc_row = table.rows[r_idx + 1]
                        if len(tc_row.cells) >= 6:
                            populate_cell(tc_row.cells[0], t9 if t9 else "-", font_size=8.5, bold=True)
                            populate_cell(tc_row.cells[1], cond9 if cond9 else "-", font_size=8.0, bold=False)
                            populate_cell(tc_row.cells[2], t14 if t14 else "-", font_size=8.5, bold=True)
                            populate_cell(tc_row.cells[3], cond14 if cond14 else "-", font_size=8.0, bold=False)
                            populate_cell(tc_row.cells[4], t18 if t18 else "-", font_size=8.5, bold=True)
                            populate_cell(tc_row.cells[5], cond18 if cond18 else "-", font_size=8.0, bold=False)

                if "wind speed" in row_txt or "ქარის სიჩქარე" in row_txt:
                    seen_tcs = set()
                    wind_cells = []
                    for c in row.cells:
                        if c._tc not in seen_tcs and ("wind speed" in c.text.lower() or "ქარის სიჩქარე" in c.text):
                            seen_tcs.add(c._tc)
                            wind_cells.append(c)
                    if len(wind_cells) >= 1:
                        set_clean_wind_cell(wind_cells[0], w9)
                    if len(wind_cells) >= 2:
                        set_clean_wind_cell(wind_cells[1], w14)
                    if len(wind_cells) >= 3:
                        set_clean_wind_cell(wind_cells[2], w18)

            # Daily Works Table (Font size 10.0)
            works_h_idx = None
            photo_b_idx = None
            for r_idx, row in enumerate(table.rows):
                r_txt = " ".join([c.text for c in row.cells])
                if ("WBS" in r_txt or "Code" in r_txt) and ("შემსრულებელი" in r_txt or "Contractor" in r_txt or "სამუშაოს დასახელება" in r_txt):
                    works_h_idx = r_idx
                if works_h_idx is not None and r_idx > works_h_idx and ("ფოტომასალა" in r_txt or "Work Progress Photos" in r_txt or "სამუშაო პროცესი" in r_txt):
                    photo_b_idx = r_idx
                    break

            if works_h_idx is not None:
                for c in table.rows[works_h_idx].cells:
                    try:
                        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                    except Exception:
                        pass
                    for p in c.paragraphs:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

                sample_task_tr = None
                task_rows_to_delete = []

                if photo_b_idx is not None:
                    photo_banner_row = table.rows[photo_b_idx]
                    set_single_page_break_before_row(photo_banner_row)

                    for r_i in range(works_h_idx + 1, photo_b_idx):
                        if sample_task_tr is None:
                            sample_task_tr = copy.deepcopy(table.rows[r_i]._tr)
                        task_rows_to_delete.append(table.rows[r_i])
                    if sample_task_tr is None:
                        sample_task_tr = copy.deepcopy(table.rows[works_h_idx]._tr)

                    for r in task_rows_to_delete:
                        table._tbl.remove(r._tr)

                    for tsk in tasks:
                        new_tr = copy.deepcopy(sample_task_tr)
                        new_row = docx.table._Row(new_tr, table)
                        vals = [
                            str(tsk["num"]),
                            str(tsk["contractor"]),
                            str(tsk["manpower"]),
                            str(tsk["wbs"]),
                            str(tsk["name"]),
                            str(tsk["desc"])
                        ]
                        for c_idx, val in enumerate(vals):
                            if c_idx < len(new_row.cells):
                                populate_cell(new_row.cells[c_idx], val, font_size=10.0, bold=(c_idx in [0, 4]))
                        photo_banner_row._tr.addprevious(new_tr)
                else:
                    if len(table.rows) > works_h_idx + 1:
                        sample_task_tr = copy.deepcopy(table.rows[works_h_idx + 1]._tr)
                    else:
                        sample_task_tr = copy.deepcopy(table.rows[works_h_idx]._tr)

                    while len(table.rows) > works_h_idx + 1:
                        table._tbl.remove(table.rows[-1]._tr)

                    for tsk in tasks:
                        new_tr = copy.deepcopy(sample_task_tr)
                        new_row = docx.table._Row(new_tr, table)
                        vals = [
                            str(tsk["num"]),
                            str(tsk["contractor"]),
                            str(tsk["manpower"]),
                            str(tsk["wbs"]),
                            str(tsk["name"]),
                            str(tsk["desc"])
                        ]
                        for c_idx, val in enumerate(vals):
                            if c_idx < len(new_row.cells):
                                populate_cell(new_row.cells[c_idx], val, font_size=10.0, bold=(c_idx in [0, 4]))
                        table._tbl.append(new_tr)

            # Photos Table
            t_text = " ".join([c.text for row in table.rows for c in row.cells])
            if "ფოტომასალა" in t_text or "Daily Work Progress Photos" in t_text:
                num_uploaded = len(photos_data)

                for row in table.rows:
                    r_txt = " ".join([c.text for c in row.cells])
                    if "ფოტომასალა" in r_txt or "Daily Work Progress Photos" in r_txt:
                        set_single_page_break_before_row(row)
                        break

                wp_idx = None
                for r_idx, row in enumerate(table.rows):
                    r_txt = " ".join([c.text for c in row.cells])
                    if "სამუშაო პროცესი" in r_txt or "Work Process" in r_txt:
                        wp_idx = r_idx
                        break

                if wp_idx is not None:
                    pairs = [
                        (wp_idx + 1, wp_idx + 2),
                        (wp_idx + 3, wp_idx + 4),
                        (wp_idx + 5, wp_idx + 6)
                    ]

                    for p_i, (p_row_idx, c_row_idx) in enumerate(pairs):
                        if p_row_idx < len(table.rows) and c_row_idx < len(table.rows):
                            p_row = table.rows[p_row_idx]
                            c_row = table.rows[c_row_idx]

                            slot_a = p_i * 2
                            slot_b = p_i * 2 + 1

                            if slot_a < num_uploaded:
                                insert_centered_picture(p_row.cells[0], photos_data[slot_a]["file"].getvalue())
                                populate_photo_caption_cell(c_row.cells[0], photos_data[slot_a]["caption"], font_size=9.0)
                            else:
                                clear_cell_completely(p_row.cells[0])
                                clear_cell_completely(c_row.cells[0])

                            if slot_b < num_uploaded:
                                insert_centered_picture(p_row.cells[1], photos_data[slot_b]["file"].getvalue())
                                populate_photo_caption_cell(c_row.cells[1], photos_data[slot_b]["caption"], font_size=9.0)
                            else:
                                clear_cell_completely(p_row.cells[1])
                                clear_cell_completely(c_row.cells[1])

                    if num_uploaded > 6:
                        remaining_photos = photos_data[6:]
                        proc_counter = 4
                        sample_header_row = table.rows[wp_idx]
                        sample_photo_row = table.rows[wp_idx + 1]
                        sample_cap_row = table.rows[wp_idx + 2]

                        hs_row = None
                        for r_idx in range(wp_idx + 7, len(table.rows)):
                            r_txt = " ".join([c.text for c in table.rows[r_idx].cells])
                            if "Health & Safety" in r_txt or "უსაფრთხოების" in r_txt:
                                hs_row = table.rows[r_idx]
                                break

                        for pair_start in range(0, len(remaining_photos), 2):
                            new_h_tr = copy.deepcopy(sample_header_row._tr)
                            new_h_row = docx.table._Row(new_h_tr, table)
                            t_cell = new_h_row.cells[0]
                            if len(new_h_row.cells) > 1:
                                t_cell.merge(new_h_row.cells[1])
                            t_cell.text = f"სამუშაო პროცესი / Work Process №{proc_counter}"
                            for r in t_cell.paragraphs[0].runs:
                                r.font.bold = True
                            if proc_counter == 4 or (proc_counter - 4) % 3 == 0:
                                set_single_page_break_before_row(new_h_row)

                            new_p_tr = copy.deepcopy(sample_photo_row._tr)
                            new_p_row = docx.table._Row(new_p_tr, table)
                            new_c_tr = copy.deepcopy(sample_cap_row._tr)
                            new_c_row = docx.table._Row(new_c_tr, table)

                            insert_centered_picture(new_p_row.cells[0], remaining_photos[pair_start]["file"].getvalue())
                            populate_photo_caption_cell(new_c_row.cells[0], remaining_photos[pair_start]["caption"], font_size=9.0)

                            if pair_start + 1 < len(remaining_photos):
                                insert_centered_picture(new_p_row.cells[1], remaining_photos[pair_start + 1]["file"].getvalue())
                                populate_photo_caption_cell(new_c_row.cells[1], remaining_photos[pair_start + 1]["caption"], font_size=9.0)
                            else:
                                clear_cell_completely(new_p_row.cells[1])
                                clear_cell_completely(new_c_row.cells[1])

                            if hs_row is not None:
                                hs_row._tr.addprevious(new_h_tr)
                                hs_row._tr.addprevious(new_p_tr)
                                hs_row._tr.addprevious(new_c_tr)
                            else:
                                table._tbl.append(new_h_tr)
                                table._tbl.append(new_p_tr)
                                table._tbl.append(new_c_tr)

                            proc_counter += 1

            # Health & Safety Table: Start cleanly on Page 3
            for row in table.rows:
                r_txt = " ".join([c.text for c in row.cells])
                if "Health & Safety" in r_txt or "უსაფრთხოების" in r_txt:
                    set_single_page_break_before_row(row)
                    break

            # Key Staff Table
            staff_h_idx = None
            sig_r_idx = None
            for r_idx, row in enumerate(table.rows):
                r_txt = " ".join([c.text for c in row.cells])
                if ("კომპანია" in r_txt or "Company" in r_txt) and ("E-mail" in r_txt or "ელ. ფოსტა" in r_txt or "Phone number" in r_txt):
                    staff_h_idx = r_idx
                if staff_h_idx is not None and r_idx > staff_h_idx and ("ვადასტურებ" in r_txt or "განვიხილე" in r_txt or "შენიშვნა" in r_txt):
                    sig_r_idx = r_idx
                    break

            if staff_h_idx is not None:
                for c in table.rows[staff_h_idx].cells:
                    try:
                        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                    except Exception:
                        pass
                    for p in c.paragraphs:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

                sample_staff_tr = None
                staff_rows_to_delete = []

                if sig_r_idx is not None:
                    sig_row = table.rows[sig_r_idx]
                    for r_i in range(staff_h_idx + 1, sig_r_idx):
                        if sample_staff_tr is None:
                            sample_staff_tr = copy.deepcopy(table.rows[r_i]._tr)
                        staff_rows_to_delete.append(table.rows[r_i])
                    if sample_staff_tr is None:
                        sample_staff_tr = copy.deepcopy(table.rows[staff_h_idx]._tr)

                    for r in staff_rows_to_delete:
                        table._tbl.remove(r._tr)

                    if staff_members:
                        for sm in staff_members:
                            new_tr = copy.deepcopy(sample_staff_tr)
                            new_row = docx.table._Row(new_tr, table)
                            vals = [
                                str(sm["num"]),
                                str(sm["comp"]),
                                str(sm["pos"]),
                                str(sm["name"]),
                                str(sm["phone"]),
                                str(sm["mail"])
                            ]
                            for c_idx, val in enumerate(vals):
                                if c_idx < len(new_row.cells):
                                    populate_cell(new_row.cells[c_idx], val, font_size=7.5, bold=(c_idx in [0, 3]))
                            sig_row._tr.addprevious(new_tr)
                    else:
                        new_tr = copy.deepcopy(sample_staff_tr)
                        new_row = docx.table._Row(new_tr, table)
                        for c in new_row.cells:
                            clear_cell_completely(c)
                        sig_row._tr.addprevious(new_tr)
                else:
                    if len(table.rows) > staff_h_idx + 1:
                        sample_staff_tr = copy.deepcopy(table.rows[staff_h_idx + 1]._tr)
                    else:
                        sample_staff_tr = copy.deepcopy(table.rows[staff_h_idx]._tr)

                    while len(table.rows) > staff_h_idx + 1:
                        table._tbl.remove(table.rows[-1]._tr)

                    if staff_members:
                        for sm in staff_members:
                            new_tr = copy.deepcopy(sample_staff_tr)
                            new_row = docx.table._Row(new_tr, table)
                            vals = [
                                str(sm["num"]),
                                str(sm["comp"]),
                                str(sm["pos"]),
                                str(sm["name"]),
                                str(sm["phone"]),
                                str(sm["mail"])
                            ]
                            for c_idx, val in enumerate(vals):
                                if c_idx < len(new_row.cells):
                                    populate_cell(new_row.cells[c_idx], val, font_size=7.5, bold=(c_idx in [0, 3]))
                            table._tbl.append(new_tr)
                    else:
                        new_tr = copy.deepcopy(sample_staff_tr)
                        new_row = docx.table._Row(new_tr, table)
                        for c in new_row.cells:
                            clear_cell_completely(c)
                        table._tbl.append(new_tr)

        while len(doc.paragraphs) > 0 and not doc.paragraphs[-1].text.strip():
            p_last = doc.paragraphs[-1]._p
            if len(p_last.xpath('.//w:drawing | .//w:pict')) == 0:
                p_last.getparent().remove(p_last)
            else:
                break

        bio = io.BytesIO()
        doc.save(bio)
        st.session_state["docx_bytes"] = bio.getvalue()
        st.session_state["doc_code"] = final_doc_code

        # ==================== PDF CONVERSION ====================
        tmp_dir = tempfile.mkdtemp()
        abs_docx = os.path.join(tmp_dir, "dpr_export.docx")
        abs_pdf = os.path.join(tmp_dir, "dpr_export.pdf")

        with open(abs_docx, "wb") as f_tmp:
            f_tmp.write(bio.getvalue())

        pdf_converted = False
        conversion_error = None

        if os.name == "nt":
            try:
                import pythoncom
                import win32com.client
                pythoncom.CoInitialize()
                word_app = win32com.client.DispatchEx("Word.Application")
                word_app.Visible = False
                word_app.DisplayAlerts = 0
                try:
                    w_doc = word_app.Documents.Open(abs_docx, ReadOnly=True)
                    w_doc.ExportAsFixedFormat(OutputFileName=abs_pdf, ExportFormat=17, OpenAfterExport=False)
                    w_doc.Close(False)
                finally:
                    word_app.Quit()
                    pythoncom.CoUninitialize()

                if os.path.exists(abs_pdf) and os.path.getsize(abs_pdf) > 0:
                    with open(abs_pdf, "rb") as f_pdf:
                        st.session_state["pdf_bytes"] = f_pdf.read()
                    pdf_converted = True
            except Exception as e_com:
                conversion_error = e_com

            if not pdf_converted:
                try:
                    ps_script = (
                        f"$word = New-Object -ComObject Word.Application; "
                        f"$word.Visible =$false; "
                        f"$word.DisplayAlerts = 0; "
                        f"$doc =$word.Documents.Open('{abs_docx}', $false,$true); "
                        f"$doc.ExportAsFixedFormat('{abs_pdf}', 17); "
                        f"$doc.Close($false); "
                        f"$word.Quit()"
                    )
                    subprocess.run(
                        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
                        stdout=subprocess.PIPE,
                        stderr=subprocess.PIPE,
                        timeout=45
                    )
                    if os.path.exists(abs_pdf) and os.path.getsize(abs_pdf) > 0:
                        with open(abs_pdf, "rb") as f_pdf:
                            st.session_state["pdf_bytes"] = f_pdf.read()
                        pdf_converted = True
                except Exception as e_ps:
                    conversion_error = e_ps

        if not pdf_converted:
            try:
                lo_doc = docx.Document(io.BytesIO(bio.getvalue()))
                for tblp in lo_doc._body._element.xpath('.//w:tblpPr'):
                    tblp.getparent().remove(tblp)
                for trh in lo_doc._body._element.xpath('.//w:trHeight'):
                    if trh.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hRule') == 'exact':
                        trh.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hRule', 'atLeast')
                lo_doc.save(abs_docx)

                lo_profile = os.path.join(tmp_dir, "lo_profile")
                cmd = [
                    "soffice",
                    f"-env:UserInstallation=file:///{lo_profile.replace(os.sep, '/')}",
                    "--headless",
                    "--convert-to", "pdf:writer_pdf_Export",
                    abs_docx,
                    "--outdir", tmp_dir
                ]
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=45)
                if os.path.exists(abs_pdf) and os.path.getsize(abs_pdf) > 0:
                    with open(abs_pdf, "rb") as f_pdf:
                        st.session_state["pdf_bytes"] = f_pdf.read()
                    pdf_converted = True
            except Exception as e_lo:
                if conversion_error is None:
                    conversion_error = e_lo

        for f_clean in [abs_docx, abs_pdf]:
            if os.path.exists(f_clean):
                try:
                    os.remove(f_clean)
                except Exception:
                    pass

        if not pdf_converted:
            st.warning(f"💡 შენიშვნა: PDF ვერ დაგენერირდა ({conversion_error}). გადმოწერეთ Word ფაილი.")

    except Exception as e:
        st.error(f"შეცდომა რეპორტის შექმნისას: {e}")

# ==================== DOWNLOAD BUTTONS ====================
if st.session_state["docx_bytes"] is not None:
    d_code = st.session_state["doc_code"]
    st.success(f"🎉 რეპორტი მზადაა: **{d_code}**")

    b_col1, b_col2 = st.columns(2)
    b_col1.download_button(
        label="📥 1. გადმოწერეთ Word (.docx)",
        data=st.session_state["docx_bytes"],
        file_name=f"{d_code}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        use_container_width=True
    )

    if st.session_state["pdf_bytes"] is not None:
        b_col2.download_button(
            label="🖨️ 2. გადმოწერეთ დასაბეჭდი PDF (.pdf)",
            data=st.session_state["pdf_bytes"],
            file_name=f"{d_code}.pdf",
            mime="application/pdf",
            use_container_width=True
        )
    else:
        b_col2.info("💡 PDF ღილაკისთვის Streamlit Cloud-ზე GitHub რეპოზიტორიაში დაამატეთ `packages.txt` ჩანაწერით: `libreoffice`.")
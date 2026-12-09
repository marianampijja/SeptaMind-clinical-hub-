import io, os, re, urllib.request
import docx, pandas as pd, streamlit as st

st.set_page_config(page_title="SeptaMind Clinical Hub", layout="wide")

LOCAL_FILES = {
    "main_xlsx": "SeptaMind final.xlsx",
    "reg_xlsx": "SeptaMind registery.xlsx",
    "manual_docx": "DOC-20261130-WA0016.docx",
}
AT_MAP = {
    "AT ASRS": "AT ASRS-v1.1", "AT ASRSv1.1": "AT ASRS-v1.1",
    "AT diva 5 interview": "AT DIVA-5", "AT Y BOCS": "AT Y-BOCS",
    "AT PCL C": "AT PCL-C", "AT K SADS PL": "AT K-SADS-PL", "AT K-SADS": "AT K-SADS-PL",
    "AT BDI-Y": "AT BDI", "AT BPRS-C": "AT BPRS", "AT GAD 7": "AT GAD-7",
    "AT EDEQ": "AT EDE-Q", "AT EDE": "AT EDE-Q", "AT growth charts": "AT GROWTH CHARTS",
    "AT Longitudinal mood and sleep charting": "AT Longitudinal Tracking Schema",
    "AT Thyroid function tests": "AT Lab tests", "AT comprehensive metabolic panel": "AT Lab tests",
    "AT CBC": "AT Lab tests", "AT LFTs": "AT Lab tests", "AT RFTs": "AT Lab tests",
    "AT urinalysis": "AT Lab tests", "AT toxicology screens": "AT Lab tests",
    "AT urine or drug screens": "AT Lab tests",
    "AT genetic and metabolic screening": "AT genetic screening tests",
    "AT detailed seizure semiology history": "AT EEG",
    "AT MiniQ brain map": "AT Mini-Q Brain Tool", "AT neurological ex.": "AT NEUROLOGICAL EXAM",
    "AT vanderbilt": "AT NICHQ Vanderbilt Assessment Scales", "AT SIA": "AT SIAS",
    "AT fagerstrom test": "AT FTND", "post partum bonding scale": "AT Postpartum Bonding Scale",
    "AT Longitudinal Mood Charts": "AT Longitudinal Tracking Schema", "AT mood charts": "AT MOOD CHART",
    "AT dexa scan": "AT DEXA Scan", "AT dental anxiety scale": "AT Dental Anxiety Scales",
    "AT head CT": "AT Head CT", "AT lab tests": "AT Lab tests",
    "AT lorazepam challenge test": "AT Lorazepam Challenge Test",
    "AT oral glucose tolerence test": "AT Oral Glucose Tolerance Test",
    "AT orthostatic vitals": "AT Orthostatic Vitals", "AT video eeg": "AT Video-EEG",
    "AT vitals": "AT VITALS", "AT wada test": "AT WADA TEST",
    "AT yale food addiction scale": "AT Yale Food Addiction Scale",
    "AT cardiac echo": "AT ECG", "AT EKG": "AT ECG",
}
DIS_MAP = {"Bilumia Nervosa": "Bulimia Nervosa", "Social Anxiety": "Social Anxiety Disorder", "Phobias": "Phobia"}
SYM_MAP = {"innatention": "inattention", "obssesions": "obsessions"}
PAID_WORDS = ("paid", "copyright", "©", "commercial", "restricted", "licensed")

s_clean = lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip().lower() in ("", "none", "nan") else str(v).strip()
norm = lambda s: re.sub(r"[^a-z0-9]", "", s_clean(s).lower())
h_clean = lambda s: re.sub(r"\s*[:]+$", "", re.sub(r"\s+", " ", s_clean(s)))
find_match = lambda d, k: d.get(k) or next((v for m, v in d.items() if k in m or m in k), None)


def secret_url(key: str) -> str:
    try:
        return s_clean(st.secrets["drive_urls"].get(key) if "drive_urls" in st.secrets else st.secrets.get(key))
    except Exception:
        return ""


@st.cache_data(show_spinner="Loading clinical files...")
def load_bytes(key: str) -> bytes:
    path = LOCAL_FILES.get(key, "")
    if path and os.path.exists(path):
        return open(path, "rb").read()
    url = secret_url(key)
    if not url:
        raise ValueError(f"Missing secret URL for '{key}'.")
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor())
    opener.addheaders = [("User-Agent", "Mozilla/5.0")]
    data = opener.open(url, timeout=30).read()
    if data.lstrip().startswith(b"<!DOCTYPE html") or b"<html" in data[:400].lower():
        html = data.decode("utf-8", errors="ignore")
        m = re.search(r'href="(/uc\?export=download[^"]+)"', html) or re.search(r'action="([^"]+/uc)"', html)
        if m:
            link = m.group(1).replace("&amp;", "&")
            data = opener.open(("https://drive.google.com" + link) if link.startswith("/") else link, timeout=30).read()
    if data.lstrip().startswith(b"<!DOCTYPE html") or b"<html" in data[:400].lower():
        raise ValueError(f"'{key}' returned HTML. Check Drive sharing (Anyone with link: Viewer) and Secrets.")
    return data


def split_subs(lines):
    lines = [s_clean(x) for x in lines if s_clean(x)]
    if not any(re.match(r"^\d+[\.)]\s+", x) for x in lines):
        return []
    subs, lbl, buf = [], None, []
    flush = lambda: subs.append((s_clean(lbl), "\n".join(buf).strip())) if (lbl or buf) else None
    for line in lines:
        m = re.match(r"^(\d+[\.)])\s*(.+)$", line)
        if m:
            flush()
            h, t = m.group(2).split(":", 1) if ":" in m.group(2) else (m.group(2)[:50], m.group(2))
            lbl, buf = f"{m.group(1)} {h.strip()}", [t.strip()]
        elif lbl:
            buf.append(line)
    flush()
    return [(a, b) for a, b in subs if a or b]


@st.cache_data
def parse_word(doc_bytes: bytes):
    paras = docx.Document(io.BytesIO(doc_bytes)).paragraphs
    tx_starts = [(i, re.sub(r"\s+", " ", s_clean(p.text))) for i, p in enumerate(paras) if re.match(r"^TX\b", s_clean(p.text), re.I)]
    tx_blocks = {}
    for idx, (s_i, title) in enumerate(tx_starts):
        e_i = tx_starts[idx + 1][0] if idx + 1 < len(tx_starts) else len(paras)
        outlines, raw, cur = [], {}, None
        for p in paras[s_i + 1 : e_i]:
            txt = s_clean(p.text)
            if not txt:
                continue
            bolds = [s_clean(r.text) for r in p.runs if r.bold and s_clean(r.text)]
            if bolds and len(txt) <= 80 and not txt.endswith("."):
                cur = h_clean(" ".join(bolds))
                raw.setdefault(cur, [])
                if cur not in outlines:
                    outlines.append(cur)
            else:
                cur = cur or "Overview"
                raw.setdefault(cur, []).append(txt)
                if cur not in outlines:
                    outlines.insert(0, cur)
        subs_m = {k: split_subs(v) for k, v in raw.items() if v}
        sec_m = {
            k: ("\n\n".join(f"- {a}\n  {b}" if b else f"- {a}" for a, b in subs_m[k]) if subs_m.get(k) else "\n".join(v))
            for k, v in raw.items() if v
        }
        valid = [o for o in outlines if s_clean(sec_m.get(o))]
        if title and valid:
            tx_blocks[norm(title)] = {"title": title, "outlines": valid, "sections": sec_m, "subs": subs_m}

    ats, crits = {}, {}
    mode, key, buf = None, None, []

    def flush():
        content = "\n".join(buf).strip()
        if mode and key and content:
            (ats if mode == "AT" else crits)[norm(key)] = {"title": s_clean(key), "content": content}

    for p in paras:
        t = s_clean(p.text)
        st_name = s_clean(p.style.name if p.style else "")
        if not t:
            continue
        if t.lower() == "diagnostic criteria":
            flush(); mode, key, buf = "CRIT", None, []; continue
        if "symptom clusters" in t.lower() or re.match(r"^TX\b", t, re.I):
            flush(); mode, key, buf = None, None, []; continue
        if st_name == "Heading 3" and t.upper().startswith("AT "):
            flush(); mode, key, buf = "AT", re.sub(r"\s+", " ", t), []; continue
        if mode == "CRIT" and (st_name.startswith("Heading") or (len(t) < 45 and not t.endswith(".") and ":" not in t)):
            flush(); key, buf = t, []
        elif mode:
            buf.append(t)
    flush()
    return tx_blocks, ats, crits


left, right = st.columns([4, 1])
left.title("SeptaMind Clinical Hub")
if right.button("Refresh Drive data", use_container_width=True):
    st.cache_data.clear()
    st.rerun()

try:
    main_bytes, doc_bytes, reg_bytes = load_bytes("main_xlsx"), load_bytes("manual_docx"), load_bytes("reg_xlsx")
except Exception as exc:
    st.error(f"Data error: {exc}")
    st.stop()

xls = pd.ExcelFile(io.BytesIO(main_bytes))
sheets = {}
for s in xls.sheet_names:
    d = pd.read_excel(xls, sheet_name=s).pipe(lambda x: x.loc[:, ~x.columns.str.contains("^Unnamed", na=False)])
    if "DISORDER NAME" in d.columns:
        d["DISORDER NAME"] = d["DISORDER NAME"].map(s_clean)
        d = d[d["DISORDER NAME"] != ""]
        if not d.empty:
            sheets[s_clean(s)] = d

tx_blocks, ats, crits = parse_word(doc_bytes)
exprs = {}
for _, r in pd.read_excel(io.BytesIO(reg_bytes), sheet_name="Sheet1").iterrows():
    sym, ph = s_clean(r.get("symptom")), s_clean(r.get("common phrases"))
    items = [s_clean(x) for x in ph.split(";") if s_clean(x)]
    if sym and items:
        exprs[norm(sym)] = items

c1, c2 = st.columns(2)
pop_name = c1.selectbox("Population", list(sheets.keys()))
df = sheets[pop_name]
disorder = c2.selectbox("Disorder", sorted(df["DISORDER NAME"].unique().tolist()))

row = df[df["DISORDER NAME"] == disorder].iloc[0]
syms, rfs, at_cols, tx_cols = [], [], [], []
for col in df.columns:
    c = s_clean(col)
    if c and c != "DISORDER NAME" and pd.notna(row[col]) and float(row[col]) == 1.0:
        if c.startswith("RF ") and s_clean(c[3:]):
            rfs.append(s_clean(c[3:]))
        elif c.startswith("TX "):
            tx_cols.append(c)
        elif c.startswith("AT ") or "scale" in c.lower():
            at_cols.append(c)
        else:
            syms.append(c)

t_sym, t_rf, t_crit, t_at, t_tx = st.tabs(["Symptoms", "Risk Factors", "Criteria", "Assess Tools", "Treatments"])

with t_sym:
    ss = sorted([s for s in syms if s_clean(s)])
    if ss:
        sel = st.selectbox("Select symptom", ["Choose a symptom..."] + ss)
        st.write(", ".join(ss))
        if sel != "Choose a symptom...":
            found = find_match(exprs, norm(SYM_MAP.get(sel.lower(), sel))) or []
            st.write("\n".join(f"- {x}" for x in found) if found else "No expressions recorded.")
    else:
        st.info("No symptoms listed.")

with t_rf:
    rf_list = sorted([x for x in rfs if s_clean(x)])
    st.write("\n".join(f"- {x}" for x in rf_list) if rf_list else "No risk factors listed.")

with t_crit:
    cr = find_match(crits, norm(DIS_MAP.get(disorder, disorder))) or find_match(criImport io, os, re, urllib.request
import docx, pandas as pd, streamlit as st

st.set_page_config(page_title="SeptaMind Clinical Hub", layout="wide")

LOCAL_FILES = {
    "main_xlsx": "SeptaMind final.xlsx",
    "reg_xlsx": "SeptaMind registery.xlsx",
    "manual_docx": "DOC-20261130-WA0016.docx",
}
AT_MAP = {
    "AT ASRS": "AT ASRS-v1.1", "AT ASRSv1.1": "AT ASRS-v1.1",
    "AT diva 5 interview": "AT DIVA-5", "AT Y BOCS": "AT Y-BOCS",
    "AT PCL C": "AT PCL-C", "AT K SADS PL": "AT K-SADS-PL", "AT K-SADS": "AT K-SADS-PL",
    "AT BDI-Y": "AT BDI", "AT BPRS-C": "AT BPRS", "AT GAD 7": "AT GAD-7",
    "AT EDEQ": "AT EDE-Q", "AT EDE": "AT EDE-Q", "AT growth charts": "AT GROWTH CHARTS",
    "AT Longitudinal mood and sleep charting": "AT Longitudinal Tracking Schema",
    "AT Thyroid function tests": "AT Lab tests", "AT comprehensive metabolic panel": "AT Lab tests",
    "AT CBC": "AT Lab tests", "AT LFTs": "AT Lab tests", "AT RFTs": "AT Lab tests",
    "AT urinalysis": "AT Lab tests", "AT toxicology screens": "AT Lab tests",
    "AT urine or drug screens": "AT Lab tests",
    "AT genetic and metabolic screening": "AT genetic screening tests",
    "AT detailed seizure semiology history": "AT EEG",
    "AT MiniQ brain map": "AT Mini-Q Brain Tool", "AT neurological ex.": "AT NEUROLOGICAL EXAM",
    "AT vanderbilt": "AT NICHQ Vanderbilt Assessment Scales", "AT SIA": "AT SIAS",
    "AT fagerstrom test": "AT FTND", "post partum bonding scale": "AT Postpartum Bonding Scale",
    "AT Longitudinal Mood Charts": "AT Longitudinal Tracking Schema", "AT mood charts": "AT MOOD CHART",
    "AT dexa scan": "AT DEXA Scan", "AT dental anxiety scale": "AT Dental Anxiety Scales",
    "AT head CT": "AT Head CT", "AT lab tests": "AT Lab tests",
    "AT lorazepam challenge test": "AT Lorazepam Challenge Test",
    "AT oral glucose tolerence test": "AT Oral Glucose Tolerance Test",
    "AT orthostatic vitals": "AT Orthostatic Vitals", "AT video eeg": "AT Video-EEG",
    "AT vitals": "AT VITALS", "AT wada test": "AT WADA TEST",
    "AT yale food addiction scale": "AT Yale Food Addiction Scale",
    "AT cardiac echo": "AT ECG", "AT EKG": "AT ECG",
}
DIS_MAP = {"Bilumia Nervosa": "Bulimia Nervosa", "Social Anxiety": "Social Anxiety Disorder", "Phobias": "Phobia"}
SYM_MAP = {"innatention": "inattention", "obssesions": "obsessions"}
PAID_WORDS = ("paid", "copyright", "©", "commercial", "restricted", "licensed")

s_clean = lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip().lower() in ("", "none", "nan") else str(v).strip()
norm = lambda s: re.sub(r"[^a-z0-9]", "", s_clean(s).lower())
h_clean = lambda s: re.sub(r"\s*[:]+$", "", re.sub(r"\s+", " ", s_clean(s)))
find_match = lambda d, k: d.get(k) or next((v for m, v in d.items() if k in m or m in k), None)


def secret_url(key: str) -> str:
    try:
        return s_clean(st.secrets["drive_urls"].get(key) if "drive_urls" in st.secrets else st.secrets.get(key))
    except Exception:
        return ""


@st.cache_data(show_spinner="Loading clinical files...")
def load_bytes(key: str) -> bytes:
    path = LOCAL_FILES.get(key, "")
    if path and os.path.exists(path):
        return open(path, "rb").read()
    url = secret_url(key)
    if not url:
        raise ValueError(f"Missing secret URL for '{key}'.")
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor())
    opener.addheaders = [("User-Agent", "Mozilla/5.0")]
    data = opener.open(url, timeout=30).read()
    if data.lstrip().startswith(b"<!DOCTYPE html") or b"<html" in data[:400].lower():
        html = data.decode("utf-8", errors="ignore")
        m = re.search(r'href="(/uc\?export=download[^"]+)"', html) or re.search(r'action="([^"]+/uc)"', html)
        if m:
            link = m.group(1).replace("&amp;", "&")
            data = opener.open(("https://drive.google.com" + link) if link.startswith("/") else link, timeout=30).read()
    if data.lstrip().startswith(b"<!DOCTYPE html") or b"<html" in data[:400].lower():
        raise ValueError(f"'{key}' returned HTML. Check Drive sharing (Anyone with link: Viewer) and Secrets.")
    return data


def split_subs(lines):
    lines = [s_clean(x) for x in lines if s_clean(x)]
    if not any(re.match(r"^\d+[\.)]\s+", x) for x in lines):
        return []
    subs, lbl, buf = [], None, []
    flush = lambda: subs.append((s_clean(lbl), "\n".join(buf).strip())) if (lbl or buf) else None
    for line in lines:
        m = re.match(r"^(\d+[\.)])\s*(.+)$", line)
        if m:
            flush()
            h, t = m.group(2).split(":", 1) if ":" in m.group(2) else (m.group(2)[:50], m.group(2))
            lbl, buf = f"{m.group(1)} {h.strip()}", [t.strip()]
        elif lbl:
            buf.append(line)
    flush()
    return [(a, b) for a, b in subs if a or b]


@st.cache_data
def parse_word(doc_bytes: bytes):
    paras = docx.Document(io.BytesIO(doc_bytes)).paragraphs
    tx_starts = [(i, re.sub(r"\s+", " ", s_clean(p.text))) for i, p in enumerate(paras) if re.match(r"^TX\b", s_clean(p.text), re.I)]
    tx_blocks = {}
    for idx, (s_i, title) in enumerate(tx_starts):
        e_i = tx_starts[idx + 1][0] if idx + 1 < len(tx_starts) else len(paras)
        outlines, raw, cur = [], {}, None
        for p in paras[s_i + 1 : e_i]:
            txt = s_clean(p.text)
            if not txt:
                continue
            bolds = [s_clean(r.text) for r in p.runs if r.bold and s_clean(r.text)]
            if bolds and len(txt) <= 80 and not txt.endswith("."):
                cur = h_clean(" ".join(bolds))
                raw.setdefault(cur, [])
                if cur not in outlines:
                    outlines.append(cur)
            else:
                cur = cur or "Overview"
                raw.setdefault(cur, []).append(txt)
                if cur not in outlines:
                    outlines.insert(0, cur)
        subs_m = {k: split_subs(v) for k, v in raw.items() if v}
        sec_m = {
            k: ("\n\n".join(f"- {a}\n  {b}" if b else f"- {a}" for a, b in subs_m[k]) if subs_m.get(k) else "\n".join(v))
            for k, v in raw.items() if v
        }
        valid = [o for o in outlines if s_clean(sec_m.get(o))]
        if title and valid:
            tx_blocks[norm(title)] = {"title": title, "outlines": valid, "sections": sec_m, "subs": subs_m}

    ats, crits = {}, {}
    mode, key, buf = None, None, []

    def flush():
        content = "\n".join(buf).strip()
        if mode and key and content:
            (ats if mode == "AT" else crits)[norm(key)] = {"title": s_clean(key), "content": content}

    for p in paras:
        t = s_clean(p.text)
        st_name = s_clean(p.style.name if p.style else "")
        if not t:
            continue
        if t.lower() == "diagnostic criteria":
            flush(); mode, key, buf = "CRIT", None, []; continue
        if "symptom clusters" in t.lower() or re.match(r"^TX\b", t, re.I):
            flush(); mode, key, buf = None, None, []; continue
        if st_name == "Heading 3" and t.upper().startswith("AT "):
            flush(); mode, key, buf = "AT", re.sub(r"\s+", " ", t), []; continue
        if mode == "CRIT" and (st_name.startswith("Heading") or (len(t) < 45 and not t.endswith(".") and ":" not in t)):
            flush(); key, buf = t, []
        elif mode:
            buf.append(t)
    flush()
    return tx_blocks, ats, crits


left, right = st.columns([4, 1])
left.title("SeptaMind Clinical Hub")
if right.button("Refresh Drive data", use_container_width=True):
    st.cache_data.clear()
    st.rerun()

try:
    main_bytes, doc_bytes, reg_bytes = load_bytes("main_xlsx"), load_bytes("manual_docx"), load_bytes("reg_xlsx")
except Exception as exc:
    st.error(f"Data error: {exc}")
    st.stop()

xls = pd.ExcelFile(io.BytesIO(main_bytes))
sheets = {}
for s in xls.sheet_names:
    d = pd.read_excel(xls, sheet_name=s).pipe(lambda x: x.loc[:, ~x.columns.str.contains("^Unnamed", na=False)])
    if "DISORDER NAME" in d.columns:
        d["DISORDER NAME"] = d["DISORDER NAME"].map(s_clean)
        d = d[d["DISORDER NAME"] != ""]
        if not d.empty:
            sheets[s_clean(s)] = d

tx_blocks, ats, crits = parse_word(doc_bytes)
exprs = {}
for _, r in pd.read_excel(io.BytesIO(reg_bytes), sheet_name="Sheet1").iterrows():
    sym, ph = s_clean(r.get("symptom")), s_clean(r.get("common phrases"))
    items = [s_clean(x) for x in ph.split(";") if s_clean(x)]
    if sym and items:
        exprs[norm(sym)] = items

c1, c2 = st.columns(2)
pop_name = c1.selectbox("Population", list(sheets.keys()))
df = sheets[pop_name]
disorder = c2.selectbox("Disorder", sorted(df["DISORDER NAME"].unique().tolist()))

row = df[df["DISORDER NAME"] == disorder].iloc[0]
syms, rfs, at_cols, tx_cols = [], [], [], []
for col in df.columns:
    c = s_clean(col)
    if c and c != "DISORDER NAME" and pd.notna(row[col]) and float(row[col]) == 1.0:
        if c.startswith("RF ") and s_clean(c[3:]):
            rfs.append(s_clean(c[3:]))
        elif c.startswith("TX "):
            tx_cols.append(c)
        elif c.startswith("AT ") or "scale" in c.lower():
            at_cols.append(c)
        else:
            syms.append(c)

t_sym, t_rf, t_crit, t_at, t_tx = st.tabs(["Symptoms", "Risk Factors", "Criteria", "Assess Tools", "Treatments"])

with t_sym:
    ss = sorted([s for s in syms if s_clean(s)])
    if ss:
        sel = st.selectbox("Select symptom", ["Choose a symptom..."] + ss)
        st.write(", ".join(ss))
        if sel != "Choose a symptom...":
            found = find_match(exprs, norm(SYM_MAP.get(sel.lower(), sel))) or []
            st.write("\n".join(f"- {x}" for x in found) if found else "No expressions recorded.")
    else:
        st.info("No symptoms listed.")

with t_rf:
    rf_list = sorted([x for x in rfs if s_clean(x)])
    st.write("\n".join(f"- {x}" for x in rf_list) if rf_list else "No risk factors listed.")

with t_crit:
    cr = find_match(crits, norm(DIS_MAP.get(disorder, disorder))) or find_match(crits, norm(disorder))
    st.write(s_clean(cr["content"]) if cr and s_clean(cr.get("content")) else "Diagnostic criteria not matched.")

with t_at:
    is_paed = "paed" in pop_name.lower()
    free_l, rest_l = [], []
    for a in sorted([x for x in at_cols if s_clean(x)]):
        prot = find_match(ats, norm(AT_MAP.get(a, a))) or find_match(ats, norm(a))
        title, body = (s_clean(prot["title"]) if prot else a), (s_clean(prot["content"]) if prot else "")
        paid = any(w in body.lower() for w in PAID_WORDS)
        if len(body) >= 25 and not paid:
            free_l.append((title, body))
        else:
            tag = "[Paid / ©]" if (paid or not is_paed) else "[Not in docs yet / Paid or ©]"
            fallback = "Not yet in Word manual or paid/©." if is_paed else "Paid for or ©."
            rest_l.append((f"{title} {tag}", body or fallback))
    for title, body in free_l + rest_l:
        with st.expander(title):
            st.write(body)

with t_tx:
    for t in sorted([x for x in tx_cols if s_clean(x)]):
        blk = find_match(tx_blocks, norm(t if t.lower().startswith("tx ") else f"TX {t}"))
        with st.expander(blk["title"] if blk else t):
            if not blk or not blk.get("outlines"):
                st.write("No treatment details found.")
            else:
                ch = st.selectbox("Section", blk["outlines"], key=f"{pop_name}_{disorder}_{t}")
                if s_clean(blk["sections"].get(ch)):
                    st.write(s_clean(blk["sections"][ch]))
                for s_lbl, s_det in blk["subs"].get(ch, []):
                    st.markdown(f"**{s_lbl}**")
                    if s_det:
                        st.write(s_det)
box("Select symptom", ["Choose a symptom..."] + ss)
        st.write(", ".join(ss))
        if sel != "Choose a symptom...":
            found = find_match(exprs, norm(SYM_MAP.get(sel.lower(), sel))) or []
            st.write("\n".join(f"- {x}" for x in found) if found else "No expressions recorded.")
    else:
        st.info("No symptoms listed.")

if t_rf is not None:
    with t_rf:
        rf_list = sorted([x for x in rfs if s_clean(x)])
        st.write("\n".join(f"- {x}" for x in rf_list) if rf_list else "No risk factors listed.")

with t_crit:
    cr = find_match(crits, norm(DIS_MAP.get(disorder, disorder))) or find_match(
        crits, norm(disorder)
    )
    if cr and s_clean(cr.get("content")):
        st.write(s_clean(cr["content"]))
    else:
        st.write("Diagnostic criteria not matched.")

with t_at:
    free_l, rest_l = [], []
    for a in sorted([x for x in at_cols if s_clean(x)]):
        prot = find_match(ats, norm(AT_MAP.get(a, a))) or find_match(ats, norm(a))
        title = s_clean(prot["title"]) if prot else a
        body = s_clean(prot["content"]) if prot else ""
        paid = any(w in body.lower() for w in PAID_WORDS)
        if len(body) >= 25 and not paid:
            free_l.append((title, body))
        else:
            tag = "[Paid / ©]" if (paid or not is_paed) else "[Not in docs yet / Paid or ©]"
            fallback = "Not yet in Word manual or paid/©." if is_paed else "Paid for or ©."
            rest_l.append((f"{title} {tag}", body or fallback))
    for title, body in free_l + rest_l:
        with st.expander(title):
            st.write(body)

with t_tx:
    for t in sorted([x for x in tx_cols if s_clean(x)]):
        lookup_key = norm(t if t.lower().startswith("tx ") else f"TX {t}")
        blk = find_match(tx_blocks, lookup_key)
        with st.expander(blk["title"] if blk else t):
            if not blk or not blk.get("outlines"):
                st.write("No treatment details found.")
            else:
                ch = st.selectbox("Section", blk["outlines"], key=f"{pop_name}_{disorder}_{t}")
                if s_clean(blk["sections"].get(ch)):
                    st.write(s_clean(blk["sections"][ch]))
                for s_lbl, s_det in blk["subs"].get(ch, []):
                    st.markdown(f"**{s_lbl}**")
                    if s_det:
                        st.write(s_det)
ions"][ch]))
                for s_lbl, s_det in blk["subs"].get(ch, []):
                    st.markdown(f"**{s_lbl}**")
                    if s_det:
                        st.write(s_det)

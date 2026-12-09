import io, os, re, urllib.request
import docx, pandas as pd, streamlit as st

st.set_page_config(page_title="SeptaMind Clinical Hub", layout="wide")

DRIVE_URLS = {
    "main_xlsx": "https://drive.google.com/uc?export=download&id=1sUSERHtHQMiWDRUfA93pHvbgNZMFZUsw",
    "reg_xlsx": "https://drive.google.com/uc?export=download&id=1aM95WTtqcoqLqLRf6ZIz7fYx5SyFV6kS",
    "manual_docx": "https://drive.google.com/uc?export=download&id=1UHwk5tG6f49-6kREMa9tUNrtqsUHBift",
}

LOCAL_FILES = {
    "main_xlsx": "SeptaMind final.xlsx",
    "reg_xlsx": "SeptaMind registery.xlsx",
    "manual_docx": "DOC-20261130-WA0016.docx",
}

AT_MAP = {
    "AT ASRS": "AT ASRS-v1.1", "AT ASRSv1.1": "AT ASRS-v1.1", "AT diva 5 interview": "AT DIVA-5",
    "AT Y BOCS": "AT Y-BOCS", "AT PCL C": "AT PCL-C", "AT K SADS PL": "AT K-SADS-PL",
    "AT K-SADS": "AT K-SADS-PL", "AT BDI-Y": "AT BDI", "AT BPRS-C": "AT BPRS",
    "AT GAD 7": "AT GAD-7", "AT EDEQ": "AT EDE-Q", "AT EDE": "AT EDE-Q",
    "AT growth charts": "AT GROWTH CHARTS", "AT Longitudinal mood and sleep charting": "AT Longitudinal Tracking Schema",
    "AT Thyroid function tests": "AT Lab tests", "AT comprehensive metabolic panel": "AT Lab tests",
    "AT CBC": "AT Lab tests", "AT LFTs": "AT Lab tests", "AT RFTs": "AT Lab tests",
    "AT urinalysis": "AT Lab tests", "AT toxicology screens": "AT Lab tests",
    "AT urine or drug screens": "AT Lab tests", "AT genetic and metabolic screening": "AT genetic screening tests",
    "AT detailed seizure semiology history": "AT EEG", "AT MiniQ brain map": "AT Mini-Q Brain Tool",
    "AT neurological ex.": "AT NEUROLOGICAL EXAM", "AT vanderbilt": "AT NICHQ Vanderbilt Assessment Scales",
    "AT SIA": "AT SIAS", "AT fagerstrom test": "AT FTND", "post partum bonding scale": "AT Postpartum Bonding Scale",
    "AT Longitudinal Mood Charts": "AT Longitudinal Tracking Schema", "AT mood charts": "AT MOOD CHART",
    "AT dexa scan": "AT DEXA Scan", "AT dental anxiety scale": "AT Dental Anxiety Scales",
    "AT head CT": "AT Head CT", "AT lab tests": "AT Lab tests",
    "AT lorazepam challenge test": "AT Lorazepam Challenge Test",
    "AT oral glucose tolerence test": "AT Oral Glucose Tolerance Test",
    "AT orthostatic vitals": "AT Orthostatic Vitals", "AT video eeg": "AT Video-EEG",
    "AT vitals": "AT VITALS", "AT wada test": "AT WADA TEST",
    "AT yale food addiction scale": "AT Yale Food Addiction Scale", "AT cardiac echo": "AT ECG", "AT EKG": "AT ECG",
}

norm = lambda s: re.sub(r"[^a-z0-9]", "", str(s).lower())
clean_h = lambda s: re.sub(r"\s*[:]+$", "", re.sub(r"\s+", " ", str(s)).strip())


@st.cache_data(show_spinner="Loading SeptaMind clinical files...")
def load_bytes(key: str) -> bytes:
    if os.path.exists(LOCAL_FILES[key]):
        with open(LOCAL_FILES[key], "rb") as f:
            return f.read()
    req = urllib.request.Request(DRIVE_URLS[key], headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        return resp.read()


def split_subs(lines):
    clean = [x.strip() for x in lines if x.strip()]
    if not any(re.match(r"^\d+[\.)]\s+", x) for x in clean):
        return []
    subs, lbl, buf = [], None, []
    flush = lambda: subs.append((lbl, "\n".join(buf).strip())) if (lbl or buf) else None
    for line in clean:
        m = re.match(r"^(\d+[\.)])\s*(.+)$", line)
        if m:
            flush()
            h, t = m.group(2).split(":", 1) if ":" in m.group(2) else (m.group(2)[:50], m.group(2))
            lbl, buf = f"{m.group(1)} {h.strip()}", [t.strip()]
        elif lbl:
            buf.append(line)
    flush()
    return subs


@st.cache_data
def parse_word(doc_bytes: bytes):
    paras = docx.Document(io.BytesIO(doc_bytes)).paragraphs
    tx_starts = [(i, re.sub(r"\s+", " ", p.text).strip()) for i, p in enumerate(paras) if re.match(r"^TX\b", p.text.strip(), re.I)]
    tx_blocks = {}
    for idx, (s_i, title) in enumerate(tx_starts):
        e_i = tx_starts[idx + 1][0] if idx + 1 < len(tx_starts) else len(paras)
        outlines, raw, cur = [], {}, None
        for p in paras[s_i + 1 : e_i]:
            txt = p.text.strip()
            if not txt:
                continue
            bolds = [r.text.strip() for r in p.runs if r.bold and r.text.strip()]
            if bolds and len(txt) <= 80 and not txt.endswith("."):
                cur = clean_h(" ".join(bolds))
                outlines.append(cur) if cur not in outlines else None
                raw.setdefault(cur, [])
            else:
                cur = cur or "Overview"
                outlines.insert(0, cur) if cur not in outlines else None
                raw.setdefault(cur, []).append(txt)
        subs_m = {k: split_subs(v) for k, v in raw.items() if v}
        sec_m = {
            k: ("\n\n".join(f"- {a}\n  {b}" if b else f"- {a}" for a, b in subs_m[k]) if subs_m[k] else "\n".join(v))
            for k, v in raw.items() if v
        }
        tx_blocks[norm(title)] = {"title": title, "outlines": [o for o in outlines if o in sec_m], "sections": sec_m, "subs": subs_m}

    ats, crits = {}, {}
    mode, key, buf = None, None, []
    flush = lambda: (ats if mode == "AT" else crits).update({norm(key): {"title": key, "content": "\n".join(buf).strip()}}) if (mode and key and buf) else None

    for p in paras:
        t, st = p.text.strip(), (p.style.name if p.style else "")
        if not t:
            continue
        if t.lower() == "diagnostic criteria":
            flush(); mode, key, buf = "CRIT", None, []; continue
        if "symptom clusters" in t.lower() or re.match(r"^TX\b", t, re.I):
            flush(); mode, key, buf = None, None, []; continue
        if st == "Heading 3" and t.upper().startswith("AT "):
            flush(); mode, key, buf = "AT", re.sub(r"\s+", " ", t).strip(), []; continue
        if mode == "CRIT" and (st.startswith("Heading") or (len(t) < 45 and not t.endswith(".") and ":" not in t)):
            flush(); key, buf = t, []
        elif mode:
            buf.append(t)
    flush()
    return tx_blocks, ats, crits


main_bytes = load_bytes("main_xlsx")
doc_bytes = load_bytes("manual_docx")
reg_bytes = load_bytes("reg_xlsx")

xls = pd.ExcelFile(io.BytesIO(main_bytes))
sheets = {s: pd.read_excel(xls, sheet_name=s).pipe(lambda d: d.loc[:, ~d.columns.str.contains("^Unnamed", na=False)]) for s in xls.sheet_names}
for d in sheets.values():
    d["DISORDER NAME"] = d["DISORDER NAME"].astype(str).str.strip()

tx_blocks, ats, crits = parse_word(doc_bytes)

exprs = {}
reg_df = pd.read_excel(io.BytesIO(reg_bytes), sheet_name="Sheet1")
for _, r in reg_df.iterrows():
    s, ph = str(r.get("symptom", "")).strip(), str(r.get("common phrases", "")).strip()
    if s and s.lower() != "nan":
        exprs[norm(s)] = [x.strip() for x in ph.split(";") if x.strip() and x.strip().lower() != "nan"]

st.title("SeptaMind Clinical Hub")
c1, c2 = st.columns(2)
pop_name = c1.selectbox("Population", list(sheets.keys()))
df = sheets[pop_name]
disorder = c2.selectbox("Disorder", sorted(df["DISORDER NAME"].tolist()))

row = df[df["DISORDER NAME"] == disorder].iloc[0]
syms, rfs, at_cols, tx_cols = [], [], [], []
for col in df.columns:
    if col != "DISORDER NAME" and pd.notna(row[col]) and float(row[col]) == 1.0:
        c = str(col).strip()
        (rfs.append(c[3:].strip()) if c.startswith("RF ") else
         tx_cols.append(c) if c.startswith("TX ") else
         at_cols.append(c) if (c.startswith("AT ") or "scale" in c.lower()) else
         syms.append(c))

t_sym, t_rf, t_crit, t_at, t_tx = st.tabs(["Symptoms", "Risk Factors", "Criteria", "Assess Tools", "Treatments"])

with t_sym:
    sel_sym = st.selectbox("Symptom", ["None"] + sorted(syms))
    st.write(", ".join(sorted(syms)) or "None.")
    if sel_sym != "None":
        k = norm(sel_sym)
        ex = exprs.get(k) or next((v for m, v in exprs.items() if k in m or m in k), [])
        st.write("\n".join(f"- {x}" for x in ex) or "No expressions.")

with t_rf:
    st.write("\n".join(f"- {x}" for x in sorted(rfs)) or "None.")

with t_crit:
    cr = crits.get(norm(disorder))
    st.write(cr["content"] if cr else "Not matched.")

with t_at:
    is_paed = "paed" in pop_name.lower()
    free_list, restricted_list = [], []
    for a in sorted(at_cols):
        prot = ats.get(norm(AT_MAP.get(a, a)))
        title = prot["title"] if prot else a
        body = prot["content"].strip() if prot else ""
        is_paid_c = any(w in body.lower() for w in ["paid", "copyright", "©", "commercial", "restricted", "licensed"])
        if body and len(body) >= 25 and not is_paid_c:
            free_list.append((title, body))
        else:
            tag = "[Paid / ©]" if (is_paid_c or not is_paed) else "[Not in docs yet / Paid or ©]"
            msg = body if body else ("Not yet in Word manual or paid for / ©." if is_paed else "Paid for or © (details not available).")
            restricted_list.append((f"{title} {tag}", msg))

    for title, body in free_list + restricted_list:
        with st.expander(title):
            st.write(body)

with t_tx:
    for t in sorted(tx_cols):
        k = norm(t if t.lower().startswith("tx ") else f"TX {t}")
        blk = tx_blocks.get(k) or next((v for m, v in tx_blocks.items() if k in m or m in k), None)
        with st.expander(blk["title"] if blk else t):
            if not blk or not blk["outlines"]:
                st.write("No details in Word manual.")
            else:
                choice = st.selectbox("Section", blk["outlines"], key=f"{pop_name}_{disorder}_{t}")
                st.write(blk["sections"].get(choice, ""))
                for s_lbl, s_det in blk["subs"].get(choice, []):
                    st.markdown(f"**{s_lbl}**")
                    st.write(s_det)

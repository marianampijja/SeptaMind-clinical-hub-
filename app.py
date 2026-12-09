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

clean_str = lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip().lower() in ("", "none", "nan") else str(v).strip()
norm = lambda s: re.sub(r"[^a-z0-9]", "", clean_str(s).lower())


@st.cache_data(show_spinner="Loading clinical data...")
def load_bytes(key: str) -> bytes:
    if os.path.exists(LOCAL_FILES[key]):
        with open(LOCAL_FILES[key], "rb") as f:
            return f.read()
    req = urllib.request.Request(DRIVE_URLS[key], headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = resp.read()
    if data.lstrip().startswith(b"<!DOCTYPE html") or b"<html" in data[:300].lower():
        raise ValueError(f"Drive link for {key} returned HTML. Check sharing permissions ('Anyone with the link can view').")
    return data


@st.cache_data
def parse_word(doc_bytes: bytes):
    paras = docx.Document(io.BytesIO(doc_bytes)).paragraphs
    tx_starts = [(i, re.sub(r"\s+", " ", clean_str(p.text))) for i, p in enumerate(paras) if re.match(r"^TX\b", clean_str(p.text), re.I)]
    tx_blocks = {}
    for idx, (s_i, title) in enumerate(tx_starts):
        e_i = tx_starts[idx + 1][0] if idx + 1 < len(tx_starts) else len(paras)
        outlines, sections, cur = [], {}, None
        for p in paras[s_i + 1 : e_i]:
            txt = clean_str(p.text)
            if not txt:
                continue
            bolds = [clean_str(r.text) for r in p.runs if r.bold and clean_str(r.text)]
            if bolds and len(txt) <= 80 and not txt.endswith("."):
                cur = re.sub(r"\s*[:]+$", "", re.sub(r"\s+", " ", " ".join(bolds)))
                if cur:
                    sections.setdefault(cur, [])
                    if cur not in outlines:
                        outlines.append(cur)
            else:
                cur = cur or "Overview"
                sections.setdefault(cur, []).append(txt)
                if cur not in outlines:
                    outlines.insert(0, cur)
        valid_outlines = [o for o in outlines if sections.get(o)]
        if title and valid_outlines:
            tx_blocks[norm(title)] = {"title": title, "outlines": valid_outlines, "sections": {k: "\n".join(v) for k, v in sections.items() if v}}

    ats, crits = {}, {}
    mode, key, buf = None, None, []
    flush = lambda: (ats if mode == "AT" else crits).update({norm(key): {"title": key, "content": "\n".join(buf).strip()}}) if (mode and key and buf) else None

    for p in paras:
        t, st = clean_str(p.text), clean_str(p.style.name if p.style else "")
        if not t:
            continue
        if t.lower() == "diagnostic criteria":
            flush(); mode, key, buf = "CRIT", None, []; continue
        if "symptom clusters" in t.lower() or re.match(r"^TX\b", t, re.I):
            flush(); mode, key, buf = None, None, []; continue
        if st == "Heading 3" and t.upper().startswith("AT "):
            flush(); mode, key, buf = "AT", re.sub(r"\s+", " ", t), []; continue
        if mode == "CRIT" and (st.startswith("Heading") or (len(t) < 45 and not t.endswith(".") and ":" not in t)):
            flush(); key, buf = t, []
        elif mode:
            buf.append(t)
    flush()
    return tx_blocks, ats, crits


try:
    main_bytes = load_bytes("main_xlsx")
    doc_bytes = load_bytes("manual_docx")
    reg_bytes = load_bytes("reg_xlsx")
except Exception as e:
    st.error(f"Data load error: {e}")
    st.stop()

xls = pd.ExcelFile(io.BytesIO(main_bytes))
sheets = {}
for s in xls.sheet_names:
    d = pd.read_excel(xls, sheet_name=s).pipe(lambda x: x.loc[:, ~x.columns.str.contains("^Unnamed", na=False)])
    if "DISORDER NAME" in d.columns:
        d["DISORDER NAME"] = d["DISORDER NAME"].map(clean_str)
        d = d[d["DISORDER NAME"] != ""]
        if not d.empty:
            sheets[clean_str(s)] = d

if not sheets:
    st.error("No valid disorder sheets found in the main Excel file.")
    st.stop()

tx_blocks, ats, crits = parse_word(doc_bytes)

exprs = {}
reg_df = pd.read_excel(io.BytesIO(reg_bytes), sheet_name="Sheet1")
for _, r in reg_df.iterrows():
    s = clean_str(r.get("symptom"))
    ph = clean_str(r.get("common phrases"))
    if s:
        items = [clean_str(x) for x in ph.split(";") if clean_str(x)]
        if items:
            exprs[norm(s)] = items

st.title("SeptaMind Clinical Hub")
c1, c2 = st.columns(2)
pop_name = c1.selectbox("Population", list(sheets.keys()))
df = sheets[pop_name]
disorders = sorted(df["DISORDER NAME"].unique().tolist())
disorder = c2.selectbox("Disorder", disorders)

row = df[df["DISORDER NAME"] == disorder].iloc[0]
syms, rfs, at_cols, tx_cols = [], [], [], []
for col in df.columns:
    c = clean_str(col)
    if c and c != "DISORDER NAME" and pd.notna(row[col]):
        try:
            val = float(row[col])
        except (ValueError, TypeError):
            val = 1.0 if clean_str(row[col]).lower() in ("1", "1.0", "yes", "true") else 0.0
        if val == 1.0:
            if c.startswith("RF "):
                rfs.append(c[3:].strip())
            elif c.startswith("TX "):
                tx_cols.append(c)
            elif c.startswith("AT ") or "scale" in c.lower():
                at_cols.append(c)
            else:
                syms.append(c)

t_sym, t_rf, t_crit, t_at, t_tx = st.tabs(["Symptoms", "Risk Factors", "Criteria", "Assess Tools", "Treatments"])

with t_sym:
    clean_syms = sorted([s for s in syms if clean_str(s)])
    if not clean_syms:
        st.info("No symptoms listed for this disorder.")
    else:
        sel_sym = st.selectbox("Select symptom", ["Choose a symptom..."] + clean_syms)
        st.write(", ".join(clean_syms))
        if sel_sym != "Choose a symptom...":
            k = norm(sel_sym)
            found = exprs.get(k) or next((v for m, v in exprs.items() if k in m or m in k), [])
            st.write("\n".join(f"- {x}" for x in found) if found else "No symptom expressions recorded.")

with t_rf:
    clean_rfs = sorted([x for x in rfs if clean_str(x)])
    st.write("\n".join(f"- {x}" for x in clean_rfs) if clean_rfs else "No risk factors listed.")

with t_crit:
    cr = crits.get(norm(disorder))
    st.write(cr["content"] if (cr and cr.get("content")) else "Diagnostic criteria not matched.")

with t_at:
    free_list, restricted_list = [], []
    for a in sorted([x for x in at_cols if clean_str(x)]):
        prot = ats.get(norm(a))
        title = clean_str(prot["title"]) if prot else a
        body = clean_str(prot["content"]) if prot else ""
        is_paid_c = any(w in body.lower() for w in ["paid", "copyright", "©", "commercial", "restricted", "licensed"])
        if len(body) >= 25 and not is_paid_c:
            free_list.append((title, body))
        else:
            restricted_list.append((f"{title} [Paid / © or not in docs]", body or "Paid for, ©, or not yet added to the Word document."))
    for title, body in free_list + restricted_list:
        with st.expander(title):
            st.write(body)

with t_tx:
    clean_txs = sorted([x for x in tx_cols if clean_str(x)])
    if not clean_txs:
        st.info("No treatments listed for this disorder.")
    for t in clean_txs:
        k = norm(t if t.lower().startswith("tx ") else f"TX {t}")
        blk = tx_blocks.get(k) or next((v for m, v in tx_blocks.items() if k in m or m in k), None)
        with st.expander(blk["title"] if blk else t):
            if not blk or not blk.get("outlines"):
                st.write("No treatment details found in the Word document.")
            else:
                choice = st.selectbox("Outline", blk["outlines"], key=f"{pop_name}_{disorder}_{t}")
                st.write(blk["sections"].get(choice, "No content for this section."))

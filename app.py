import io, re, html
from collections import Counter

import streamlit as st
from docx import Document
from docx.shared import Pt
from pypdf import PdfReader

st.set_page_config(page_title="Ceza Kararı Analiz Merkezi", page_icon="⚖️", layout="wide")

LEGAL_CONCEPTS = {
    "Haksız Tahrik": ["haksız tahrik", "tahrik indirimi", "TCK 29", "hiddet", "şiddetli elem"],
    "Meşru Savunma": ["meşru savunma", "meşru müdafaa", "TCK 25", "haksız saldırı"],
    "Olası Kast": ["olası kast", "TCK 21"],
    "Bilinçli Taksir": ["bilinçli taksir", "TCK 22"],
    "Kasten Öldürme": ["kasten öldürme", "TCK 81", "TCK 82"],
    "Kasten Yaralama": ["kasten yaralama", "TCK 86", "TCK 87"],
    "Hakaret": ["hakaret", "TCK 125"],
    "Tehdit": ["tehdit", "TCK 106"],
    "Dolandırıcılık": ["dolandırıcılık", "TCK 157", "TCK 158"],
    "Uyuşturucu Ticareti": ["uyuşturucu madde ticareti", "TCK 188"],
    "Hukuka Aykırı Delil": ["hukuka aykırı delil", "CMK 206", "CMK 217", "yasak delil"],
    "Tutuklama": ["tutuklama", "CMK 100", "kuvvetli suç şüphesi"],
    "Şüpheden Sanık Yararlanır": ["şüpheden sanık yararlanır", "in dubio pro reo", "her türlü şüpheden uzak"],
}

RESULT_PATTERNS = {
    "Düzeltilerek Onama": [r"düzeltilerek onan", r"düzeltilmek suretiyle onan"],
    "Bozma": [r"\bbozulmasına\b", r"\bbozma\b"],
    "Onama": [r"\bonanmasına\b", r"\bonama\b"],
    "Beraat": [r"\bberaat\b", r"\bberaatine\b"],
    "Mahkûmiyet": [r"\bmahk[ûu]miyet\b", r"\bmahk[ûu]miyetine\b"],
    "Düşme": [r"\bdüşmesine\b", r"\bdavanın düşmesi\b"],
    "Red": [r"\breddine\b", r"\btemyiz isteminin reddi\b"],
}

def clean(text):
    text = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()

def read_upload(uploaded):
    if uploaded is None:
        return ""
    data = uploaded.read()
    name = uploaded.name.lower()

    if name.endswith(".txt"):
        for enc in ("utf-8", "utf-8-sig", "cp1254", "latin1"):
            try:
                return data.decode(enc)
            except Exception:
                pass

    if name.endswith(".docx"):
        doc = Document(io.BytesIO(data))
        return "\n".join(p.text for p in doc.paragraphs)

    if name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(data))
        return "\n\n".join((p.extract_text() or "") for p in reader.pages)

    return ""

def metadata(text):
    sample = text[:12000]

    def first(patterns):
        for p in patterns:
            m = re.search(p, sample, re.I)
            if m:
                return m.group(1).strip()
        return ""

    return {
        "daire": first([r"((?:Ceza Genel Kurulu|\d{1,2}\.\s*Ceza Dairesi))"]),
        "esas": first([r"Esas\s*(?:No|Sayısı|Numarası)?\s*[:\-]?\s*(\d{4}/\d+)",
                       r"\bE\.\s*(\d{4}/\d+)", r"\b(\d{4}/\d+)\s*E\."]),
        "karar": first([r"Karar\s*(?:No|Sayısı|Numarası)?\s*[:\-]?\s*(\d{4}/\d+)",
                        r"\bK\.\s*(\d{4}/\d+)", r"\b(\d{4}/\d+)\s*K\."]),
        "tarih": first([r"Karar\s*Tarihi\s*[:\-]?\s*(\d{1,2}[./]\d{1,2}[./]\d{4})",
                        r"\b(\d{1,2}[./]\d{1,2}[./]\d{4})\b"]),
    }

def articles(text):
    found = []
    for code in ("TCK", "CMK"):
        for m in re.finditer(rf"\b{code}\s*(?:m\.?|madde)?\s*(\d{{1,3}}(?:/\d+)?)", text, re.I):
            found.append(f"{code} {m.group(1)}")
    return list(dict.fromkeys(found))

def concepts(text):
    low = text.lower()
    out = []
    for label, terms in LEGAL_CONCEPTS.items():
        hits = [t for t in terms if t.lower() in low]
        if hits:
            out.append((label, hits))
    out.sort(key=lambda x: len(x[1]), reverse=True)
    return out

def decision_result(text):
    tail = text[-15000:]
    scored = []
    for label, pats in RESULT_PATTERNS.items():
        count = sum(len(re.findall(p, tail, re.I)) for p in pats)
        if count:
            scored.append((count, label))
    if not scored:
        return "Tespit edilemedi", "Düşük"
    scored.sort(reverse=True)
    count, label = scored[0]
    return label, ("Yüksek" if count >= 2 else "Orta")

def sentences(text):
    return [s.strip() for s in re.split(r"(?<=[.!?])\s+(?=[A-ZÇĞİÖŞÜ])", clean(text))
            if 40 <= len(s.strip()) <= 1200]

def summary(text, n=7):
    sents = sentences(text)
    if not sents:
        return []

    legal = ["sanık", "mağdur", "mahkeme", "yargıtay", "temyiz", "bozma", "onama",
             "beraat", "mahkûmiyet", "tck", "cmk", "delil", "kast", "tahrik",
             "savunma", "suç", "ceza", "hüküm", "gerekçe"]

    freq = Counter(re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{4,}", text.lower()))
    top = {w for w, _ in freq.most_common(40)}
    scored = []

    for i, s in enumerate(sents):
        low = s.lower()
        score = sum(2 for k in legal if k in low)
        score += len(set(re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{4,}", low)) & top) * .1
        if i >= len(sents) * .75:
            score += 2
        if re.search(r"\b(bozulmasına|onanmasına|beraat|mahk[ûu]miyet|reddine)\b", low):
            score += 5
        scored.append((score, i, s))

    best = sorted(scored, reverse=True)[:n]
    return [x[2] for x in sorted(best, key=lambda x: x[1])]

def issues(text):
    keys = ["uyuşmazlık", "çözülmesi gereken", "hukuki sorun", "hukukî sorun",
            "değerlendirilmesi gereken", "tartışılması gereken", "itirazın konusu"]
    out = []
    for s in sentences(text):
        if any(k in s.lower() for k in keys):
            out.append(s)
        if len(out) >= 5:
            break
    return out

def highlighted(text, terms):
    safe = html.escape(text)
    for term in sorted(set(t for t in terms if t), key=len, reverse=True):
        safe = re.sub(re.escape(html.escape(term)),
                      lambda m: f'<mark class="hit">{m.group(0)}</mark>',
                      safe, flags=re.I)
    return '<div class="decision">' + safe.replace("\n", "<br>") + "</div>"

def word_report(meta, result, confidence, arts, cons, summ, iss, text):
    doc = Document()
    doc.styles["Normal"].font.name = "Arial"
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_heading("Ceza Kararı Analiz Raporu", 1)

    doc.add_heading("Karar Bilgileri", 2)
    for label, key in [("Daire/Kurul", "daire"), ("Esas No", "esas"),
                       ("Karar No", "karar"), ("Karar Tarihi", "tarih")]:
        doc.add_paragraph(f"{label}: {meta[key] or '-'}")

    doc.add_heading("Karar Sonucu", 2)
    doc.add_paragraph(f"{result} (tespit güveni: {confidence})")

    doc.add_heading("TCK / CMK Maddeleri", 2)
    for a in arts or ["Açık madde atfı tespit edilemedi."]:
        doc.add_paragraph(a, style="List Bullet" if arts else None)

    doc.add_heading("Hukukî Kavramlar", 2)
    for c in cons or [("Belirgin kavram eşleşmesi tespit edilemedi.", [])]:
        doc.add_paragraph(c[0], style="List Bullet" if cons else None)

    doc.add_heading("Kısa Özet", 2)
    for s in summ or ["Özet üretilemedi."]:
        doc.add_paragraph(s)

    doc.add_heading("Hukukî Sorun / Uyuşmazlık", 2)
    for s in iss or ["Açık uyuşmazlık cümlesi tespit edilemedi."]:
        doc.add_paragraph(s, style="List Bullet" if iss else None)

    doc.add_heading("Tam Karar Metni", 2)
    for block in re.split(r"\n{2,}", text):
        if block.strip():
            doc.add_paragraph(block.strip())

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

st.markdown("""
<style>
.block-container{max-width:1750px;padding-top:1.2rem}
.decision{font-family:Georgia,"Times New Roman",serif;font-size:17px;line-height:1.72;
height:650px;overflow-y:auto;padding:24px 28px;border:1px solid rgba(128,128,128,.25);
border-radius:12px;background:rgba(128,128,128,.035)}
.hit{background:#ffd600;color:#111;text-decoration:underline 2px #ce8b00;
text-underline-offset:3px;font-weight:650;padding:0 2px}
div[data-testid="stMetric"]{border:1px solid rgba(128,128,128,.18);border-radius:10px;padding:10px}
</style>
""", unsafe_allow_html=True)

if "text" not in st.session_state:
    st.session_state.text = ""
if "ready" not in st.session_state:
    st.session_state.ready = False

st.title("⚖️ Ceza Kararı Analiz Merkezi")
st.caption("Yargıtay/UYAP kararlarını yükle, yapılandır, analiz et ve Word raporuna dönüştür.")

t1, t2 = st.tabs(["📋 Metin Yapıştır", "📂 Dosya Yükle"])

with t1:
    pasted = st.text_area("Karar metni", value=st.session_state.text, height=250,
                          placeholder="Kararın tam metnini buraya yapıştır...")

with t2:
    uploaded = st.file_uploader("PDF, DOCX veya TXT yükle", type=["pdf", "docx", "txt"])
    if uploaded:
        extracted = clean(read_upload(uploaded))
        if extracted:
            st.success(f"{len(extracted):,} karakter okundu.".replace(",", "."))
            if st.button("Dosyayı analize aktar", use_container_width=True):
                st.session_state.text = extracted
                st.session_state.ready = False
                st.rerun()
        else:
            st.warning("Dosyadan metin çıkarılamadı.")

a, b = st.columns([5, 1])
with a:
    analyse = st.button("🔎 Kararı Analiz Et", type="primary", use_container_width=True)
with b:
    clear = st.button("Temizle", use_container_width=True)

if clear:
    st.session_state.text = ""
    st.session_state.ready = False
    st.rerun()

if analyse:
    text = clean(pasted if pasted.strip() else st.session_state.text)
    if not text:
        st.warning("Önce karar metni yapıştır veya dosya yükle.")
        st.stop()
    st.session_state.text = text
    st.session_state.ready = True
    st.rerun()

if st.session_state.ready and st.session_state.text:
    text = st.session_state.text
    meta = metadata(text)
    arts = articles(text)
    cons = concepts(text)
    result, confidence = decision_result(text)
    summ = summary(text)
    iss = issues(text)

    st.markdown("---")
    st.subheader("Karar Bilgileri")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Daire/Kurul", meta["daire"] or "—")
    c2.metric("Esas", meta["esas"] or "—")
    c3.metric("Karar", meta["karar"] or "—")
    c4.metric("Tarih", meta["tarih"] or "—")

    left, right = st.columns([.42, .58], gap="large")

    with left:
        st.subheader("Analiz")
        st.markdown("### Karar Sonucu")
        st.success(result)
        st.caption(f"Tespit güveni: {confidence}")

        st.markdown("### TCK / CMK Maddeleri")
        st.write(" • ".join(arts) if arts else "Açık madde atfı tespit edilemedi.")

        st.markdown("### Hukukî Kavramlar")
        if cons:
            for label, hits in cons[:12]:
                with st.container(border=True):
                    st.markdown(f"**{label}**")
                    st.caption("Eşleşen: " + ", ".join(hits))
        else:
            st.info("Belirgin kavram eşleşmesi tespit edilemedi.")

        st.markdown("### Hukukî Sorun / Uyuşmazlık")
        if iss:
            for s in iss:
                st.write("• " + s)
        else:
            st.info("Açık uyuşmazlık cümlesi tespit edilemedi.")

        st.markdown("### Kısa Özet")
        if summ:
            for s in summ:
                st.write("• " + s)

    with right:
        st.subheader("Karar Metni")
        terms = arts[:]
        for label, hits in cons[:10]:
            terms.append(label)
            terms.extend(hits[:3])
        terms.append(result)
        st.markdown(highlighted(text, terms), unsafe_allow_html=True)

    st.markdown("---")
    st.subheader("Dışa Aktarma")
    report = word_report(meta, result, confidence, arts, cons, summ, iss, text)
    e = (meta["esas"] or "Esas").replace("/", "_")
    k = (meta["karar"] or "Karar").replace("/", "_")

    d1, d2 = st.columns(2)
    with d1:
        st.download_button("⬇️ Analiz Raporunu Word İndir", report,
                           file_name=f"Ceza_Karari_Analizi_E_{e}_K_{k}.docx",
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                           use_container_width=True)
    with d2:
        st.download_button("⬇️ Tam Kararı TXT İndir", text.encode("utf-8"),
                           file_name="ceza_karari.txt", mime="text/plain",
                           use_container_width=True)

    with st.expander("📋 Kopyalanabilir tam karar metni"):
        st.text_area("Tam metin", value=text, height=500, key="copy_full")

with st.expander("🚀 Sonraki modüller"):
    st.markdown("""
- **Karar Sepeti**
- **2–10 Karar Karşılaştırma**
- **Benzer İçtihat Analizi**
- **İçtihat Çizgisi**
- **Lehe / Aleyhe Analiz**
- **Toplu Word Raporu**
- **Not ve Etiket Sistemi**
- **Gelişmiş AI hukukî analiz katmanı**
""")

import io
import re
import html
import os
import json
import hashlib
from collections import Counter, defaultdict
from datetime import datetime

import pandas as pd
import streamlit as st
from docx import Document
from docx.shared import Pt
from pypdf import PdfReader
from openai import OpenAI


# ============================================================
# ⚖️ CEZA KARARI ANALİZ MERKEZİ V2
# ============================================================

st.set_page_config(
    page_title="Ceza Kararı Analiz Merkezi V3",
    page_icon="⚖️",
    layout="wide",
)

# ============================================================
# HUKUKİ KAVRAM / MADDE HARİTASI
# ============================================================

ARTICLE_MAP = {
    "TCK 21": "Kast / Olası Kast",
    "TCK 22": "Taksir / Bilinçli Taksir",
    "TCK 25": "Meşru Savunma ve Zorunluluk Hali",
    "TCK 27": "Sınırın Aşılması",
    "TCK 29": "Haksız Tahrik",
    "TCK 31": "Yaş Küçüklüğü",
    "TCK 32": "Akıl Hastalığı",
    "TCK 35": "Teşebbüs",
    "TCK 37": "Faillik",
    "TCK 38": "Azmettirme",
    "TCK 39": "Yardım Etme",
    "TCK 43": "Zincirleme Suç",
    "TCK 50": "Kısa Süreli Hapis Cezasına Seçenek Yaptırımlar",
    "TCK 51": "Hapis Cezasının Ertelenmesi",
    "TCK 53": "Belli Hakları Kullanmaktan Yoksun Bırakılma",
    "TCK 58": "Tekerrür",
    "TCK 61": "Cezanın Belirlenmesi",
    "TCK 62": "Takdiri İndirim",
    "TCK 81": "Kasten Öldürme",
    "TCK 82": "Nitelikli Kasten Öldürme",
    "TCK 85": "Taksirle Öldürme",
    "TCK 86": "Kasten Yaralama",
    "TCK 87": "Neticesi Sebebiyle Ağırlaşmış Yaralama",
    "TCK 89": "Taksirle Yaralama",
    "TCK 102": "Cinsel Saldırı",
    "TCK 103": "Çocuğun Cinsel İstismarı",
    "TCK 106": "Tehdit",
    "TCK 109": "Kişiyi Hürriyetinden Yoksun Kılma",
    "TCK 125": "Hakaret",
    "TCK 141": "Hırsızlık",
    "TCK 142": "Nitelikli Hırsızlık",
    "TCK 148": "Yağma",
    "TCK 149": "Nitelikli Yağma",
    "TCK 157": "Dolandırıcılık",
    "TCK 158": "Nitelikli Dolandırıcılık",
    "TCK 188": "Uyuşturucu veya Uyarıcı Madde İmal ve Ticareti",
    "TCK 191": "Kullanmak İçin Uyuşturucu Bulundurma / Kullanma",
    "TCK 204": "Resmî Belgede Sahtecilik",
    "TCK 220": "Suç İşlemek Amacıyla Örgüt Kurma",
    "TCK 247": "Zimmet",
    "TCK 252": "Rüşvet",
    "TCK 257": "Görevi Kötüye Kullanma",
    "CMK 100": "Tutuklama Nedenleri",
    "CMK 109": "Adli Kontrol",
    "CMK 116": "Arama",
    "CMK 119": "Arama Kararı",
    "CMK 127": "Elkoyma",
    "CMK 135": "İletişimin Tespiti, Dinlenmesi ve Kayda Alınması",
    "CMK 206": "Delillerin Ortaya Konulması / Reddi",
    "CMK 217": "Delilleri Takdir Yetkisi ve Hukuka Uygun Delil",
    "CMK 223": "Hüküm Türleri",
    "CMK 230": "Hükmün Gerekçesi",
    "CMK 272": "İstinaf",
    "CMK 286": "Temyiz",
    "CMK 289": "Hukuka Kesin Aykırılık Halleri",
}

LEGAL_CONCEPTS = {
    "Haksız Tahrik": ["haksız tahrik", "tahrik indirimi", "TCK 29", "hiddet", "şiddetli elem"],
    "Meşru Savunma": ["meşru savunma", "meşru müdafaa", "TCK 25", "haksız saldırı"],
    "Olası Kast": ["olası kast", "TCK 21", "kabullenme", "neticeyi öngörme"],
    "Bilinçli Taksir": ["bilinçli taksir", "TCK 22", "öngörülen neticeyi istememe"],
    "Kasten Öldürme": ["kasten öldürme", "TCK 81", "TCK 82"],
    "Kasten Yaralama": ["kasten yaralama", "TCK 86", "TCK 87"],
    "Hakaret": ["hakaret", "TCK 125"],
    "Tehdit": ["tehdit", "TCK 106"],
    "Dolandırıcılık": ["dolandırıcılık", "TCK 157", "TCK 158"],
    "Yağma": ["yağma", "TCK 148", "TCK 149"],
    "Hırsızlık": ["hırsızlık", "TCK 141", "TCK 142"],
    "Uyuşturucu Ticareti": ["uyuşturucu madde ticareti", "TCK 188"],
    "Uyuşturucu Kullanma": ["kullanmak için uyuşturucu", "TCK 191"],
    "Görevi Kötüye Kullanma": ["görevi kötüye kullanma", "TCK 257"],
    "Zimmet": ["zimmet", "TCK 247"],
    "Rüşvet": ["rüşvet", "TCK 252"],
    "Suç Örgütü": ["suç işlemek amacıyla örgüt", "örgüt üyeliği", "TCK 220"],
    "Hukuka Aykırı Delil": ["hukuka aykırı delil", "CMK 206", "CMK 217", "yasak delil"],
    "Tutuklama": ["tutuklama", "CMK 100", "kuvvetli suç şüphesi"],
    "Şüpheden Sanık Yararlanır": ["şüpheden sanık yararlanır", "in dubio pro reo", "her türlü şüpheden uzak", "kesin ve inandırıcı delil"],
}

RESULT_PATTERNS = {
    "Düzeltilerek Onama": [r"düzeltilerek onan", r"düzeltilmek suretiyle onan"],
    "Bozma": [r"\bbozulmasına\b", r"\bbozma\b", r"\bbozulması\b"],
    "Onama": [r"\bonanmasına\b", r"\bonama\b", r"\bonanması\b"],
    "Beraat": [r"\bberaat\b", r"\bberaatine\b"],
    "Mahkûmiyet": [r"\bmahk[ûu]miyet\b", r"\bmahk[ûu]miyetine\b"],
    "Düşme": [r"\bdüşmesine\b", r"\bdavanın düşmesi\b"],
    "Red": [r"\breddine\b", r"\btemyiz isteminin reddi\b"],
}

# ============================================================
# TEMEL YARDIMCILAR
# ============================================================

def clean(text):
    text = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()

def safe_key(text):
    text = re.sub(r"[^A-Za-z0-9ÇĞİÖŞÜçğıöşü_-]+", "_", str(text or ""))
    return text[:120]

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

def first_match(sample, patterns):
    for p in patterns:
        m = re.search(p, sample, re.I)
        if m:
            return m.group(1).strip()
    return ""

# ============================================================
# METADATA
# ============================================================

def metadata(text):
    sample = text[:15000]
    return {
        "daire": first_match(sample, [
            r"((?:Ceza Genel Kurulu|\d{1,2}\.\s*Ceza Dairesi))",
            r"((?:Hukuk Genel Kurulu|\d{1,2}\.\s*Hukuk Dairesi))",
        ]),
        "esas": first_match(sample, [
            r"Esas\s*(?:No|Sayısı|Numarası)?\s*[:\-]?\s*(\d{4}/\d+)",
            r"\bE\.\s*(\d{4}/\d+)",
            r"\b(\d{4}/\d+)\s*E\.",
        ]),
        "karar": first_match(sample, [
            r"Karar\s*(?:No|Sayısı|Numarası)?\s*[:\-]?\s*(\d{4}/\d+)",
            r"\bK\.\s*(\d{4}/\d+)",
            r"\b(\d{4}/\d+)\s*K\.",
        ]),
        "tarih": first_match(sample, [
            r"Karar\s*Tarihi\s*[:\-]?\s*(\d{1,2}[./]\d{1,2}[./]\d{4})",
            r"\b(\d{1,2}[./]\d{1,2}[./]\d{4})\b",
        ]),
    }

def decision_year(meta):
    for source in (meta.get("tarih"), meta.get("karar"), meta.get("esas")):
        m = re.search(r"(19|20)\d{2}", str(source or ""))
        if m:
            return int(m.group(0))
    return None

# ============================================================
# MADDE / KAVRAM / SONUÇ
# ============================================================

def articles(text):
    found = []
    for code in ("TCK", "CMK"):
        for m in re.finditer(
            rf"\b{code}\s*(?:m\.?|madde)?\s*(\d{{1,3}}(?:/\d+)?)",
            text,
            re.I
        ):
            found.append(f"{code} {m.group(1)}")
    return list(dict.fromkeys(found))

def article_map(arts):
    return [(a, ARTICLE_MAP.get(a, "Madde açıklaması tanımlı değil")) for a in arts]

def concepts(text):
    low = text.lower()
    out = []
    for label, terms in LEGAL_CONCEPTS.items():
        hits = [t for t in terms if t.lower() in low]
        if hits:
            out.append({"kavram": label, "eslesen": hits, "skor": len(hits)})
    out.sort(key=lambda x: x["skor"], reverse=True)
    return out

def decision_result(text):
    tail = text[-18000:]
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

# ============================================================
# LEHE / ALEYHE
# ============================================================

def favorable_analysis(text, result):
    low_tail = text[-18000:].lower()

    lehe_markers = [
        "beraat", "bozulmasına", "cezanın kaldırılması", "cezanın azaltılması",
        "haksız tahrik", "takdiri indirim", "lehe", "sanık yararına",
        "hükmün bozulması", "mahkumiyet hükmünün bozulması", "mahkûmiyet hükmünün bozulması",
    ]
    aleyhe_markers = [
        "onanmasına", "mahkûmiyet", "mahkumiyet", "cezanın artırılması",
        "aleyhe", "sanık aleyhine", "beraat hükmünün bozulması",
    ]

    lehe = sum(low_tail.count(x) for x in lehe_markers)
    aleyhe = sum(low_tail.count(x) for x in aleyhe_markers)

    if result == "Beraat":
        lehe += 5
    elif result == "Onama":
        aleyhe += 2
    elif result == "Bozma":
        # Bozmanın yönü her zaman sanık lehine değildir; nötr bonus yok.
        pass

    if lehe >= aleyhe + 2:
        direction = "Sanık Lehine Eğilim"
    elif aleyhe >= lehe + 2:
        direction = "Sanık Aleyhine Eğilim"
    else:
        direction = "Yön Net Değil / Karma"

    return {
        "yon": direction,
        "lehe_skor": lehe,
        "aleyhe_skor": aleyhe,
        "not": "Bu sınıflandırma metindeki sonuç ve anahtar ifadeler üzerinden heuristik olarak üretilir."
    }

# ============================================================
# CÜMLE / ÖZET / UYUŞMAZLIK
# ============================================================

def sentences(text):
    return [
        s.strip()
        for s in re.split(r"(?<=[.!?])\s+(?=[A-ZÇĞİÖŞÜ])", clean(text))
        if 40 <= len(s.strip()) <= 1400
    ]

def summary(text, n=7):
    sents = sentences(text)
    if not sents:
        return []

    legal = [
        "sanık", "mağdur", "katılan", "mahkeme", "yargıtay", "temyiz",
        "bozma", "onama", "beraat", "mahkûmiyet", "mahkumiyet",
        "tck", "cmk", "delil", "kast", "tahrik", "savunma",
        "suç", "ceza", "hüküm", "gerekçe", "uyuşmazlık"
    ]

    freq = Counter(re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{4,}", text.lower()))
    top = {w for w, _ in freq.most_common(45)}
    scored = []

    for i, s in enumerate(sents):
        low = s.lower()
        score = sum(2 for k in legal if k in low)
        score += len(set(re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]{4,}", low)) & top) * .1

        if i >= len(sents) * .72:
            score += 2.2

        if re.search(r"\b(bozulmasına|onanmasına|beraat|mahk[ûu]miyet|reddine)\b", low):
            score += 5

        scored.append((score, i, s))

    best = sorted(scored, reverse=True)[:n]
    return [x[2] for x in sorted(best, key=lambda x: x[1])]

def issues(text):
    keys = [
        "uyuşmazlık", "çözülmesi gereken", "hukuki sorun", "hukukî sorun",
        "değerlendirilmesi gereken", "tartışılması gereken",
        "itirazın konusu", "temyiz nedenleri", "uyuşmazlık konusu"
    ]
    out = []
    for s in sentences(text):
        if any(k in s.lower() for k in keys):
            out.append(s)
        if len(out) >= 6:
            break
    return out

# ============================================================
# GEREKÇE AYRIŞTIRMA
# ============================================================

def reasoning_sections(text):
    sents = sentences(text)

    buckets = {
        "Olay / Maddi Vakıa": [],
        "Yerel Mahkeme Yaklaşımı": [],
        "Yargıtay Değerlendirmesi": [],
        "Sonuç / Hüküm": [],
    }

    event_terms = [
        "olay günü", "olay tarihinde", "sanığın", "mağdurun", "katılanın",
        "eylem", "fiil", "iddianame", "iddia"
    ]
    local_terms = [
        "yerel mahkeme", "ilk derece", "mahkemece", "mahkemenin",
        "hüküm kurul", "mahkûmiyet kararı", "beraat kararı"
    ]
    yargitay_terms = [
        "yargıtay", "dairemizce", "ceza genel kurulu", "temyiz",
        "inceleme", "değerlendirildi", "kabul edilmelidir", "isabet"
    ]
    result_terms = [
        "bozulmasına", "onanmasına", "beraat", "mahkûmiyet",
        "reddine", "düşmesine", "oybirliği", "oy çokluğu", "sonuç"
    ]

    for s in sents:
        low = s.lower()

        if any(k in low for k in result_terms):
            buckets["Sonuç / Hüküm"].append(s)
        elif any(k in low for k in local_terms):
            buckets["Yerel Mahkeme Yaklaşımı"].append(s)
        elif any(k in low for k in yargitay_terms):
            buckets["Yargıtay Değerlendirmesi"].append(s)
        elif any(k in low for k in event_terms):
            buckets["Olay / Maddi Vakıa"].append(s)

    for key in buckets:
        buckets[key] = buckets[key][:6]

    return buckets

# ============================================================
# KARŞI OY
# ============================================================

def dissent_analysis(text):
    patterns = [
        r"karşı\s*oy",
        r"karşıoy",
        r"muhalefet\s*şerhi",
        r"muhalif\s*kal",
        r"çoğunluk\s*görüşüne\s*katılm",
        r"oyçokluğuyla",
        r"oy çokluğuyla",
    ]

    found = any(re.search(p, text, re.I) for p in patterns)

    excerpts = []
    if found:
        sents = sentences(text)
        for s in sents:
            low = s.lower()
            if any(re.search(p, low, re.I) for p in patterns):
                excerpts.append(s)
            if len(excerpts) >= 5:
                break

    return {
        "var": found,
        "ozet": excerpts
    }

# ============================================================
# EMSAL ÖNEM PUANI
# ============================================================

def precedent_score(meta, text, cons, arts, dissent):
    score = 40
    reasons = []

    chamber = (meta.get("daire") or "").lower()

    if "ceza genel kurulu" in chamber:
        score += 25
        reasons.append("Ceza Genel Kurulu kararı (+25)")
    elif "ceza dairesi" in chamber:
        score += 10
        reasons.append("Yargıtay Ceza Dairesi kararı (+10)")

    year = decision_year(meta)
    if year:
        current_year = datetime.now().year
        age = current_year - year

        if age <= 3:
            score += 12
            reasons.append("Çok güncel karar (+12)")
        elif age <= 7:
            score += 8
            reasons.append("Güncel sayılabilecek karar (+8)")
        elif age <= 12:
            score += 4
            reasons.append("Görece yakın tarihli karar (+4)")

    if len(text) >= 15000:
        score += 8
        reasons.append("Ayrıntılı gerekçe / uzun metin (+8)")
    elif len(text) >= 7000:
        score += 4
        reasons.append("Orta-uzun gerekçe (+4)")

    if len(arts) >= 3:
        score += 5
        reasons.append("Birden fazla TCK/CMK maddesi tartışılıyor (+5)")

    if len(cons) >= 3:
        score += 5
        reasons.append("Birden fazla hukukî kavram içeriyor (+5)")

    if dissent["var"]:
        score += 5
        reasons.append("Karşı oy / oyçokluğu unsuru (+5)")

    score = max(0, min(100, score))

    if score >= 80:
        level = "Çok Yüksek"
    elif score >= 65:
        level = "Yüksek"
    elif score >= 50:
        level = "Orta"
    else:
        level = "Sınırlı"

    return {
        "puan": score,
        "seviye": level,
        "gerekceler": reasons
    }

# ============================================================
# KARAR ANALİZİ
# ============================================================

def analyze_decision(text, source_name=""):
    text = clean(text)
    meta = metadata(text)
    arts = articles(text)
    cons = concepts(text)
    result, confidence = decision_result(text)
    favor = favorable_analysis(text, result)
    summ = summary(text)
    iss = issues(text)
    reasoning = reasoning_sections(text)
    dissent = dissent_analysis(text)
    precedent = precedent_score(meta, text, cons, arts, dissent)

    title = source_name.strip()
    if not title:
        title_parts = [
            meta["daire"] or "Karar",
            f"E.{meta['esas']}" if meta["esas"] else "",
            f"K.{meta['karar']}" if meta["karar"] else "",
        ]
        title = " - ".join(x for x in title_parts if x)

    return {
        "baslik": title,
        "text": text,
        "meta": meta,
        "articles": arts,
        "article_map": article_map(arts),
        "concepts": cons,
        "result": result,
        "confidence": confidence,
        "favor": favor,
        "summary": summ,
        "issues": iss,
        "reasoning": reasoning,
        "dissent": dissent,
        "precedent": precedent,
        "year": decision_year(meta),
        "notes": "",
        "tags": [],
    }

# ============================================================
# VURGULAMA
# ============================================================

def highlighted(text, terms):
    safe = html.escape(text)
    unique_terms = list(dict.fromkeys(t for t in terms if t))
    for term in sorted(unique_terms, key=len, reverse=True):
        safe = re.sub(
            re.escape(html.escape(term)),
            lambda m: f'<mark class="hit">{m.group(0)}</mark>',
            safe,
            flags=re.I
        )
    return '<div class="decision">' + safe.replace("\n", "<br>") + "</div>"

# ============================================================
# WORD
# ============================================================

def add_analysis_to_doc(doc, item, include_full_text=True):
    meta = item["meta"]

    doc.add_heading(item["baslik"], 1)
    doc.add_paragraph(f"Daire/Kurul: {meta['daire'] or '-'}")
    doc.add_paragraph(f"Esas No: {meta['esas'] or '-'}")
    doc.add_paragraph(f"Karar No: {meta['karar'] or '-'}")
    doc.add_paragraph(f"Karar Tarihi: {meta['tarih'] or '-'}")
    doc.add_paragraph(f"Sonuç: {item['result']} ({item['confidence']})")
    doc.add_paragraph(f"Lehe/Aleyhe: {item['favor']['yon']}")
    doc.add_paragraph(
        f"İçtihat Önemi: {item['precedent']['puan']}/100 - {item['precedent']['seviye']}"
    )

    doc.add_heading("Kısa Özet", 2)
    for s in item["summary"] or ["Özet üretilemedi."]:
        doc.add_paragraph(s)

    doc.add_heading("TCK / CMK Madde Haritası", 2)
    if item["article_map"]:
        for code, desc in item["article_map"]:
            doc.add_paragraph(f"{code} — {desc}", style="List Bullet")
    else:
        doc.add_paragraph("Açık madde atfı tespit edilemedi.")

    doc.add_heading("Hukukî Kavramlar", 2)
    if item["concepts"]:
        for c in item["concepts"]:
            doc.add_paragraph(
                f"{c['kavram']} | Eşleşen: {', '.join(c['eslesen'])}",
                style="List Bullet"
            )
    else:
        doc.add_paragraph("Belirgin kavram eşleşmesi tespit edilemedi.")

    doc.add_heading("Gerekçe Ayrıştırma", 2)
    for section, rows in item["reasoning"].items():
        doc.add_heading(section, 3)
        if rows:
            for s in rows:
                doc.add_paragraph(s, style="List Bullet")
        else:
            doc.add_paragraph("Açık biçimde ayrıştırılamadı.")

    doc.add_heading("Karşı Oy / Muhalefet", 2)
    if item["dissent"]["var"]:
        doc.add_paragraph("Karşı oy / oyçokluğu unsuru tespit edildi.")
        for s in item["dissent"]["ozet"]:
            doc.add_paragraph(s, style="List Bullet")
    else:
        doc.add_paragraph("Belirgin karşı oy / muhalefet şerhi tespit edilmedi.")

    if item.get("notes"):
        doc.add_heading("Kullanıcı Notu", 2)
        doc.add_paragraph(item["notes"])

    if item.get("tags"):
        doc.add_heading("Etiketler", 2)
        doc.add_paragraph(", ".join(item["tags"]))

    if include_full_text:
        doc.add_heading("Tam Karar Metni", 2)
        for block in re.split(r"\n{2,}", item["text"]):
            if block.strip():
                doc.add_paragraph(block.strip())

def make_single_word(item):
    doc = Document()
    doc.styles["Normal"].font.name = "Arial"
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_heading("Ceza Kararı Analiz Raporu", 0)
    add_analysis_to_doc(doc, item, include_full_text=True)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def make_bulk_word(items, include_full_text=False):
    doc = Document()
    doc.styles["Normal"].font.name = "Arial"
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_heading("Toplu Ceza Kararı İçtihat Raporu", 0)
    doc.add_paragraph(f"Toplam karar: {len(items)}")

    for i, item in enumerate(items):
        if i > 0:
            doc.add_page_break()
        add_analysis_to_doc(doc, item, include_full_text=include_full_text)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

# ============================================================
# KARŞILAŞTIRMA
# ============================================================

def comparison_dataframe(items):
    rows = []
    for item in items:
        rows.append({
            "Karar": item["baslik"],
            "Daire/Kurul": item["meta"]["daire"],
            "Esas": item["meta"]["esas"],
            "Karar No": item["meta"]["karar"],
            "Tarih": item["meta"]["tarih"],
            "Yıl": item["year"],
            "Sonuç": item["result"],
            "Lehe/Aleyhe": item["favor"]["yon"],
            "İçtihat Puanı": item["precedent"]["puan"],
            "Maddeler": ", ".join(item["articles"]),
            "Kavramlar": ", ".join(c["kavram"] for c in item["concepts"][:5]),
            "Karşı Oy": "Var" if item["dissent"]["var"] else "Yok",
        })
    return pd.DataFrame(rows)

def common_and_distinct(items):
    concept_sets = [
        set(c["kavram"] for c in item["concepts"])
        for item in items
    ]
    article_sets = [set(item["articles"]) for item in items]

    if not items:
        return set(), set(), set(), set()

    common_concepts = set.intersection(*concept_sets) if concept_sets else set()
    common_articles = set.intersection(*article_sets) if article_sets else set()

    all_concepts = set.union(*concept_sets) if concept_sets else set()
    all_articles = set.union(*article_sets) if article_sets else set()

    return (
        common_concepts,
        all_concepts - common_concepts,
        common_articles,
        all_articles - common_articles,
    )


# ============================================================
# OPENAI / AI HUKUKİ ANALİZ
# ============================================================

def get_openai_settings():
    api_key = ""
    model = "gpt-5.6"
    try:
        api_key = st.secrets.get("OPENAI_API_KEY", "")
        model = st.secrets.get("OPENAI_MODEL", model)
    except Exception:
        pass
    if not api_key:
        api_key = os.getenv("OPENAI_API_KEY", "")
    model = os.getenv("OPENAI_MODEL", model)
    return api_key, model


def openai_client():
    api_key, _ = get_openai_settings()
    if not api_key:
        return None
    return OpenAI(api_key=api_key)


def decision_fingerprint(item):
    raw = "|".join([
        item.get("baslik", ""),
        item.get("meta", {}).get("esas", ""),
        item.get("meta", {}).get("karar", ""),
        item.get("text", "")[:120000],
    ])
    return hashlib.sha256(raw.encode("utf-8", errors="ignore")).hexdigest()[:24]


def parse_json_response(text):
    text = str(text or "").strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.I)
        text = re.sub(r"\s*```$", "", text)
    try:
        return json.loads(text)
    except Exception:
        match = re.search(r"\{.*\}", text, flags=re.S)
        if not match:
            raise ValueError("AI yanıtı geçerli JSON biçiminde çözümlenemedi.")
        return json.loads(match.group(0))


def ai_single_analysis(item):
    client = openai_client()
    if client is None:
        raise RuntimeError("OPENAI_API_KEY tanımlı değil.")

    _, model = get_openai_settings()
    text = item["text"][:120000]

    instructions = (
        "Sen Türk ceza hukuku ve ceza muhakemesi kararlarını inceleyen bir hukukî analiz yardımcısısın. "
        "Yalnızca verilen karar metnine dayan. Metinde bulunmayan olay, madde, gerekçe veya içtihat uydurma. "
        "Bir husus açık değilse 'Karar metninden açıkça belirlenemiyor' de. "
        "Çıktıyı yalnızca geçerli JSON olarak üret; markdown kod bloğu kullanma."
    )

    prompt = (
        "Aşağıdaki ceza kararını analiz et.\n\n"
        f"Başlık: {item['baslik']}\n"
        f"Daire/Kurul: {item['meta']['daire']}\n"
        f"Esas: {item['meta']['esas']}\n"
        f"Karar: {item['meta']['karar']}\n"
        f"Tarih: {item['meta']['tarih']}\n\n"
        "KARAR METNİ:\n" + text + "\n\n"
        "Şu JSON şemasını eksiksiz doldur:\n"
        '{"olay_ozeti":"","temel_hukuki_sorun":"",'
        '"sanik_veya_taraf_iddialari":[""],'
        '"yerel_mahkeme_yaklasimi":"",'
        '"yargitay_degerlendirmesi":"",'
        '"bozma_onama_nedeni":"",'
        '"uygulanan_maddeler_ve_rolleri":[{"madde":"","rol":""}],'
        '"sanik_lehine_unsurlar":[""],'
        '"sanik_aleyhine_unsurlar":[""],'
        '"emsal_ilke":"",'
        '"hangi_durumlarda_kullanilabilir":[""],'
        '"olasi_hukuki_argumanlar":[""],'
        '"tartismali_veya_zayif_noktalar":[""],'
        '"karsi_oy_analizi":"",'
        '"sonuc_ve_pratik_anlam":"",'
        '"guven_notu":""}'
    )

    response = client.responses.create(
        model=model,
        instructions=instructions,
        input=prompt,
    )
    return parse_json_response(response.output_text)


def ai_comparison_synthesis(items):
    client = openai_client()
    if client is None:
        raise RuntimeError("OPENAI_API_KEY tanımlı değil.")

    _, model = get_openai_settings()
    blocks = []
    for i, item in enumerate(items[:10], 1):
        block = (
            f"KARAR {i}\n"
            f"Başlık: {item['baslik']}\n"
            f"Daire/Kurul: {item['meta']['daire']}\n"
            f"Esas/Karar: {item['meta']['esas']} / {item['meta']['karar']}\n"
            f"Tarih: {item['meta']['tarih']}\n"
            "Metin:\n" + item['text'][:50000]
        )
        blocks.append(block)

    instructions = (
        "Yalnızca sağlanan Yargıtay/UYAP karar metinlerine dayanarak karşılaştırmalı içtihat sentezi yap. "
        "Kararlarda bulunmayan bir kural veya olayı uydurma. Ayrışma yoksa ayrışma varmış gibi gösterme. "
        "Çıktıyı yalnızca geçerli JSON olarak üret."
    )

    schema = (
        '{"ortak_hukuki_sorun":"",'
        '"ortak_ictihat_ilkeleri":[""],'
        '"ortak_madde_yaklasimi":[""],'
        '"kararlar_arasi_ayrisma":[""],'
        '"kronolojik_yaklasim_degisimleri":[""],'
        '"lehe_aleyhe_farkliliklar":[""],'
        '"emsal_acisindan_en_guclu_karar":{"karar":"","neden":""},'
        '"birlikte_kullanilabilecek_argumanlar":[""],'
        '"dikkat_edilmesi_gereken_sinirlar":[""],'
        '"genel_sentez":""}'
    )
    prompt = (
        "Aşağıdaki kararları birlikte incele ve karşılaştırmalı içtihat sentezi üret.\n\n"
        + "\n\n".join(blocks)
        + "\n\nŞu JSON şemasını doldur:\n"
        + schema
    )

    response = client.responses.create(
        model=model,
        instructions=instructions,
        input=prompt,
    )
    return parse_json_response(response.output_text)


def ai_analysis_word(item, analysis):
    doc = Document()
    doc.styles["Normal"].font.name = "Arial"
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_heading("AI Hukukî Karar Analizi", 0)
    doc.add_paragraph(item["baslik"])

    scalar_sections = [
        ("Olay Özeti", "olay_ozeti"),
        ("Temel Hukukî Sorun", "temel_hukuki_sorun"),
        ("Yerel Mahkeme Yaklaşımı", "yerel_mahkeme_yaklasimi"),
        ("Yargıtay Değerlendirmesi", "yargitay_degerlendirmesi"),
        ("Bozma / Onama Nedeni", "bozma_onama_nedeni"),
        ("Emsal İlke", "emsal_ilke"),
        ("Karşı Oy Analizi", "karsi_oy_analizi"),
        ("Sonuç ve Pratik Anlam", "sonuc_ve_pratik_anlam"),
        ("Güven Notu", "guven_notu"),
    ]
    for title, key in scalar_sections:
        doc.add_heading(title, 2)
        doc.add_paragraph(str(analysis.get(key) or "Karar metninden açıkça belirlenemiyor."))

    list_sections = [
        ("Sanık / Taraf İddiaları", "sanik_veya_taraf_iddialari"),
        ("Sanık Lehine Unsurlar", "sanik_lehine_unsurlar"),
        ("Sanık Aleyhine Unsurlar", "sanik_aleyhine_unsurlar"),
        ("Kullanım Alanları", "hangi_durumlarda_kullanilabilir"),
        ("Olası Hukukî Argümanlar", "olasi_hukuki_argumanlar"),
        ("Tartışmalı / Zayıf Noktalar", "tartismali_veya_zayif_noktalar"),
    ]
    for title, key in list_sections:
        doc.add_heading(title, 2)
        for value in analysis.get(key) or []:
            doc.add_paragraph(str(value), style="List Bullet")

    doc.add_heading("Uygulanan Maddeler ve Rolleri", 2)
    for entry in analysis.get("uygulanan_maddeler_ve_rolleri") or []:
        doc.add_paragraph(
            f"{entry.get('madde','')} — {entry.get('rol','')}",
            style="List Bullet"
        )

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def ai_synthesis_word(synthesis):
    doc = Document()
    doc.styles["Normal"].font.name = "Arial"
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_heading("AI Karşılaştırmalı İçtihat Sentezi", 0)

    doc.add_heading("Ortak Hukukî Sorun", 2)
    doc.add_paragraph(str(synthesis.get("ortak_hukuki_sorun") or "-"))

    list_sections = [
        ("Ortak İçtihat İlkeleri", "ortak_ictihat_ilkeleri"),
        ("Ortak Madde Yaklaşımı", "ortak_madde_yaklasimi"),
        ("Kararlar Arası Ayrışma", "kararlar_arasi_ayrisma"),
        ("Kronolojik Yaklaşım Değişimleri", "kronolojik_yaklasim_degisimleri"),
        ("Lehe / Aleyhe Farklılıklar", "lehe_aleyhe_farkliliklar"),
        ("Birlikte Kullanılabilecek Argümanlar", "birlikte_kullanilabilecek_argumanlar"),
        ("Dikkat Edilmesi Gereken Sınırlar", "dikkat_edilmesi_gereken_sinirlar"),
    ]
    for title, key in list_sections:
        doc.add_heading(title, 2)
        for value in synthesis.get(key) or []:
            doc.add_paragraph(str(value), style="List Bullet")

    strongest = synthesis.get("emsal_acisindan_en_guclu_karar") or {}
    doc.add_heading("Emsal Açısından En Güçlü Karar", 2)
    doc.add_paragraph(f"Karar: {strongest.get('karar','-')}")
    doc.add_paragraph(f"Neden: {strongest.get('neden','-')}")

    doc.add_heading("Genel Sentez", 2)
    doc.add_paragraph(str(synthesis.get("genel_sentez") or "-"))

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ============================================================
# CSS
# ============================================================

st.markdown("""
<style>
.block-container{max-width:1780px;padding-top:1.15rem}
.decision{
  font-family:Georgia,"Times New Roman",serif;
  font-size:17px;line-height:1.72;height:650px;overflow-y:auto;
  padding:24px 28px;border:1px solid rgba(128,128,128,.25);
  border-radius:12px;background:rgba(128,128,128,.035)
}
.hit{
  background:#ffd600;color:#111;text-decoration:underline 2px #ce8b00;
  text-underline-offset:3px;font-weight:650;padding:0 2px
}
div[data-testid="stMetric"]{
  border:1px solid rgba(128,128,128,.18);border-radius:10px;padding:10px
}
</style>
""", unsafe_allow_html=True)

# ============================================================
# SESSION STATE
# ============================================================

if "basket" not in st.session_state:
    st.session_state.basket = []

if "active_single" not in st.session_state:
    st.session_state.active_single = None

if "paste_text" not in st.session_state:
    st.session_state.paste_text = ""

if "ai_single_results" not in st.session_state:
    st.session_state.ai_single_results = {}

if "ai_synthesis_results" not in st.session_state:
    st.session_state.ai_synthesis_results = {}

# ============================================================
# HEADER
# ============================================================

st.title("⚖️ Ceza Kararı Analiz Merkezi V3")
st.caption(
    "Karar analizi, sepet, karşılaştırma, içtihat çizgisi, filtreleme, toplu raporlama ve AI hukukî analiz."
)

tabs = st.tabs([
    "🔎 Tek Karar Analizi",
    "🧺 Karar Sepeti",
    "⚖️ Karşılaştırma",
    "📈 İçtihat Çizgisi",
    "🗂️ Arşiv / Filtre",
    "📄 Toplu Rapor",
    "🤖 AI Hukukî Analiz",
])

# ============================================================
# 1) TEK KARAR ANALİZİ
# ============================================================

with tabs[0]:
    input1, input2 = st.tabs(["📋 Metin Yapıştır", "📂 Dosya Yükle"])

    with input1:
        pasted = st.text_area(
            "Karar metni",
            value=st.session_state.paste_text,
            height=240,
            placeholder="Yargıtay/UYAP kararının tam metnini buraya yapıştır..."
        )

        custom_title = st.text_input(
            "Karara özel başlık (isteğe bağlı)",
            placeholder="Örn: Haksız tahrik - bıçakla yaralama"
        )

    with input2:
        uploaded = st.file_uploader(
            "PDF, DOCX veya TXT yükle",
            type=["pdf", "docx", "txt"],
            key="single_upload"
        )

        if uploaded:
            extracted = clean(read_upload(uploaded))
            if extracted:
                st.success(f"{len(extracted):,} karakter okundu.".replace(",", "."))
                if st.button("Dosyayı tek karar analizine aktar", use_container_width=True):
                    st.session_state.paste_text = extracted
                    st.rerun()
            else:
                st.warning("Dosyadan metin çıkarılamadı.")

    a, b = st.columns([5, 1])

    with a:
        analyse = st.button("🔎 Kararı Analiz Et", type="primary", use_container_width=True)

    with b:
        if st.button("Temizle", use_container_width=True):
            st.session_state.paste_text = ""
            st.session_state.active_single = None
            st.rerun()

    if analyse:
        active_text = clean(pasted if pasted.strip() else st.session_state.paste_text)

        if not active_text:
            st.warning("Önce karar metni yapıştır veya dosya yükle.")
        else:
            st.session_state.paste_text = active_text
            st.session_state.active_single = analyze_decision(active_text, custom_title)
            st.rerun()

    item = st.session_state.active_single

    if item:
        meta = item["meta"]

        st.markdown("---")
        st.subheader(item["baslik"])

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Daire/Kurul", meta["daire"] or "—")
        m2.metric("Esas", meta["esas"] or "—")
        m3.metric("Karar", meta["karar"] or "—")
        m4.metric("Tarih", meta["tarih"] or "—")
        m5.metric("İçtihat Puanı", f"{item['precedent']['puan']}/100")

        left, right = st.columns([.43, .57], gap="large")

        with left:
            st.markdown("### Karar Sonucu")
            st.success(f"{item['result']} · Güven: {item['confidence']}")

            st.markdown("### Lehe / Aleyhe Analizi")
            st.info(item["favor"]["yon"])
            st.caption(
                f"Lehe skor: {item['favor']['lehe_skor']} · "
                f"Aleyhe skor: {item['favor']['aleyhe_skor']}"
            )

            st.markdown("### İçtihat Önemi")
            st.progress(item["precedent"]["puan"] / 100)
            st.write(f"**{item['precedent']['seviye']}**")
            for reason in item["precedent"]["gerekceler"]:
                st.write("• " + reason)

            st.markdown("### TCK / CMK Madde Haritası")
            if item["article_map"]:
                for code, desc in item["article_map"]:
                    with st.container(border=True):
                        st.markdown(f"**{code}**")
                        st.caption(desc)
            else:
                st.info("Açık TCK/CMK madde atfı tespit edilemedi.")

            st.markdown("### Hukukî Kavramlar")
            if item["concepts"]:
                for c in item["concepts"][:12]:
                    with st.container(border=True):
                        st.markdown(f"**{c['kavram']}**")
                        st.caption("Eşleşen: " + ", ".join(c["eslesen"]))
            else:
                st.info("Belirgin kavram eşleşmesi tespit edilemedi.")

            st.markdown("### Karşı Oy / Muhalefet")
            if item["dissent"]["var"]:
                st.warning("Karşı oy / oyçokluğu unsuru tespit edildi.")
                for s in item["dissent"]["ozet"]:
                    st.write("• " + s)
            else:
                st.info("Belirgin karşı oy / muhalefet şerhi tespit edilmedi.")

        with right:
            st.markdown("### Kısa Özet")
            for s in item["summary"] or ["Özet üretilemedi."]:
                st.write("• " + s)

            st.markdown("### Hukukî Sorun / Uyuşmazlık")
            if item["issues"]:
                for s in item["issues"]:
                    st.write("• " + s)
            else:
                st.info("Açık uyuşmazlık cümlesi tespit edilemedi.")

            st.markdown("### Gerekçe Ayrıştırma")
            section_tabs = st.tabs(list(item["reasoning"].keys()))
            for tab, (section, rows) in zip(section_tabs, item["reasoning"].items()):
                with tab:
                    if rows:
                        for s in rows:
                            st.write("• " + s)
                    else:
                        st.info("Bu bölüm açık biçimde ayrıştırılamadı.")

            st.markdown("### Karar Metni")
            terms = item["articles"][:]
            for c in item["concepts"][:10]:
                terms.append(c["kavram"])
                terms.extend(c["eslesen"][:3])
            terms.append(item["result"])

            st.markdown(
                highlighted(item["text"], terms),
                unsafe_allow_html=True
            )

        st.markdown("---")
        note_col, tag_col = st.columns(2)

        with note_col:
            note = st.text_area(
                "Karar notu",
                value=item.get("notes", ""),
                key="single_note"
            )

        with tag_col:
            tag_text = st.text_input(
                "Etiketler (virgülle)",
                value=", ".join(item.get("tags", [])),
                key="single_tags"
            )

        item["notes"] = note
        item["tags"] = [x.strip() for x in tag_text.split(",") if x.strip()]

        d1, d2, d3 = st.columns(3)

        with d1:
            report = make_single_word(item)
            e = (meta["esas"] or "Esas").replace("/", "_")
            k = (meta["karar"] or "Karar").replace("/", "_")

            st.download_button(
                "⬇️ Analiz Raporunu Word İndir",
                data=report,
                file_name=f"Ceza_Karari_Analizi_E_{e}_K_{k}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )

        with d2:
            if st.button("🧺 Karar Sepetine Ekle", use_container_width=True):
                duplicate = any(
                    x["meta"]["esas"] == item["meta"]["esas"]
                    and x["meta"]["karar"] == item["meta"]["karar"]
                    and x["baslik"] == item["baslik"]
                    for x in st.session_state.basket
                )

                if not duplicate:
                    st.session_state.basket.append(item.copy())
                    st.success("Karar sepete eklendi.")
                else:
                    st.info("Bu karar zaten sepette.")

        with d3:
            st.download_button(
                "⬇️ Tam Kararı TXT İndir",
                data=item["text"].encode("utf-8"),
                file_name="ceza_karari.txt",
                mime="text/plain",
                use_container_width=True
            )

        with st.expander("📋 Kopyalanabilir tam karar metni"):
            st.text_area(
                "Tam metin",
                value=item["text"],
                height=500,
                key="copy_full"
            )

# ============================================================
# 2) KARAR SEPETİ
# ============================================================

with tabs[1]:
    st.subheader("🧺 Karar Sepeti")

    uploaded_many = st.file_uploader(
        "Sepete toplu karar ekle (PDF/DOCX/TXT)",
        type=["pdf", "docx", "txt"],
        accept_multiple_files=True,
        key="bulk_upload"
    )

    if uploaded_many:
        if st.button("Yüklenen dosyaları sepete analiz ederek ekle", use_container_width=True):
            added = 0
            for uploaded in uploaded_many:
                text = clean(read_upload(uploaded))
                if not text:
                    continue
                item = analyze_decision(text, uploaded.name)
                st.session_state.basket.append(item)
                added += 1
            st.success(f"{added} karar sepete eklendi.")
            st.rerun()

    st.metric("Sepetteki Karar", len(st.session_state.basket))

    if not st.session_state.basket:
        st.info("Sepet boş.")
    else:
        remove_indexes = []

        for idx, item in enumerate(st.session_state.basket):
            with st.expander(
                f"{idx+1}. {item['baslik']} · {item['result']} · "
                f"{item['precedent']['puan']}/100"
            ):
                c1, c2, c3, c4 = st.columns(4)
                c1.write(f"**Esas:** {item['meta']['esas'] or '—'}")
                c2.write(f"**Karar:** {item['meta']['karar'] or '—'}")
                c3.write(f"**Tarih:** {item['meta']['tarih'] or '—'}")
                c4.write(f"**Yön:** {item['favor']['yon']}")

                new_note = st.text_area(
                    "Not",
                    value=item.get("notes", ""),
                    key=f"note_{idx}"
                )

                new_tags = st.text_input(
                    "Etiketler",
                    value=", ".join(item.get("tags", [])),
                    key=f"tags_{idx}"
                )

                st.session_state.basket[idx]["notes"] = new_note
                st.session_state.basket[idx]["tags"] = [
                    x.strip() for x in new_tags.split(",") if x.strip()
                ]

                if st.button("Sepetten Çıkar", key=f"remove_{idx}"):
                    remove_indexes.append(idx)

        if remove_indexes:
            for idx in sorted(remove_indexes, reverse=True):
                st.session_state.basket.pop(idx)
            st.rerun()

        if st.button("Sepeti Tamamen Temizle"):
            st.session_state.basket = []
            st.rerun()

# ============================================================
# 3) KARŞILAŞTIRMA
# ============================================================

with tabs[2]:
    st.subheader("⚖️ Karar Karşılaştırma")

    if len(st.session_state.basket) < 2:
        st.info("Karşılaştırma için sepete en az 2 karar ekle.")
    else:
        labels = [
            f"{i+1}. {item['baslik']}"
            for i, item in enumerate(st.session_state.basket)
        ]

        selected_labels = st.multiselect(
            "Karşılaştırılacak kararlar (2–10)",
            labels,
            default=labels[:min(2, len(labels))]
        )

        selected_indexes = [
            labels.index(label)
            for label in selected_labels[:10]
        ]

        selected_items = [
            st.session_state.basket[i]
            for i in selected_indexes
        ]

        if len(selected_items) < 2:
            st.warning("En az 2 karar seç.")
        else:
            df = comparison_dataframe(selected_items)
            st.dataframe(df, use_container_width=True, hide_index=True)

            common_c, distinct_c, common_a, distinct_a = common_and_distinct(selected_items)

            x1, x2 = st.columns(2)

            with x1:
                st.markdown("### Ortak Unsurlar")
                st.write("**Ortak Kavramlar:** " + (", ".join(sorted(common_c)) or "Yok"))
                st.write("**Ortak Maddeler:** " + (", ".join(sorted(common_a)) or "Yok"))

            with x2:
                st.markdown("### Ayrışan Unsurlar")
                st.write("**Farklı Kavramlar:** " + (", ".join(sorted(distinct_c)) or "Yok"))
                st.write("**Farklı Maddeler:** " + (", ".join(sorted(distinct_a)) or "Yok"))

            st.markdown("### Gerekçe Karşılaştırması")
            for item in selected_items:
                with st.expander(item["baslik"]):
                    for section, rows in item["reasoning"].items():
                        st.markdown(f"**{section}**")
                        if rows:
                            for s in rows[:4]:
                                st.write("• " + s)
                        else:
                            st.caption("Açık biçimde ayrıştırılamadı.")

# ============================================================
# 4) İÇTİHAT ÇİZGİSİ
# ============================================================

with tabs[3]:
    st.subheader("📈 İçtihat Çizgisi")

    if len(st.session_state.basket) < 2:
        st.info("İçtihat çizgisi için sepete en az 2 karar ekle.")
    else:
        concept_options = sorted({
            c["kavram"]
            for item in st.session_state.basket
            for c in item["concepts"]
        })

        chosen_concept = st.selectbox(
            "Konu / Kavram",
            ["Tümü"] + concept_options
        )

        timeline_items = []

        for item in st.session_state.basket:
            if chosen_concept != "Tümü":
                item_concepts = {c["kavram"] for c in item["concepts"]}
                if chosen_concept not in item_concepts:
                    continue

            timeline_items.append(item)

        timeline_items.sort(
            key=lambda x: (
                x["year"] if x["year"] is not None else 9999,
                x["meta"]["tarih"] or ""
            )
        )

        if not timeline_items:
            st.info("Bu kavram için sepette karar bulunamadı.")
        else:
            timeline_df = comparison_dataframe(timeline_items)
            st.dataframe(
                timeline_df[
                    ["Yıl", "Tarih", "Daire/Kurul", "Esas", "Karar No",
                     "Sonuç", "Lehe/Aleyhe", "İçtihat Puanı"]
                ],
                use_container_width=True,
                hide_index=True
            )

            st.markdown("### Kronolojik İçtihat Akışı")
            for item in timeline_items:
                year = item["year"] or "Tarih?"
                with st.container(border=True):
                    st.markdown(f"**{year} — {item['baslik']}**")
                    st.write(
                        f"Sonuç: **{item['result']}** · "
                        f"Yön: **{item['favor']['yon']}** · "
                        f"Önem: **{item['precedent']['puan']}/100**"
                    )
                    if item["summary"]:
                        st.caption(item["summary"][-1])

            # Yaklaşım değişikliği için basit sinyal
            result_sequence = [x["result"] for x in timeline_items]
            direction_sequence = [x["favor"]["yon"] for x in timeline_items]

            if len(set(result_sequence)) > 1 or len(set(direction_sequence)) > 1:
                st.warning(
                    "Kronolojik kararlar arasında sonuç veya lehe/aleyhe yön bakımından "
                    "farklılaşma tespit edildi. Bu durum içtihat yaklaşımında ayrışma/değişim "
                    "olabileceğine işaret eder; metinler birlikte incelenmelidir."
                )
            else:
                st.success(
                    "Seçili kararlar sonuç ve yön bakımından görece tutarlı bir çizgi gösteriyor."
                )

# ============================================================
# 5) ARŞİV / FİLTRE
# ============================================================

with tabs[4]:
    st.subheader("🗂️ Karar Arşivi ve Filtreleme")

    if not st.session_state.basket:
        st.info("Arşiv için önce kararları sepete ekle.")
    else:
        search_text = st.text_input(
            "Arşivde ara",
            placeholder="Örn: TCK 29, haksız tahrik, bozma, Ceza Genel Kurulu"
        )

        col1, col2, col3 = st.columns(3)

        results_filter = sorted(set(item["result"] for item in st.session_state.basket))
        chambers = sorted(set(item["meta"]["daire"] for item in st.session_state.basket if item["meta"]["daire"]))
        article_options = sorted(set(a for item in st.session_state.basket for a in item["articles"]))

        with col1:
            result_filter = st.multiselect("Sonuç", results_filter)

        with col2:
            chamber_filter = st.multiselect("Daire/Kurul", chambers)

        with col3:
            article_filter = st.multiselect("TCK/CMK Maddesi", article_options)

        tag_filter = st.text_input("Etiket filtresi", placeholder="Örn: sanık lehine")

        filtered = []

        for item in st.session_state.basket:
            haystack = " ".join([
                item["baslik"],
                item["text"],
                item["result"],
                item["favor"]["yon"],
                " ".join(item["articles"]),
                " ".join(c["kavram"] for c in item["concepts"]),
                " ".join(item.get("tags", [])),
                item.get("notes", ""),
            ]).lower()

            if search_text and search_text.lower() not in haystack:
                continue

            if result_filter and item["result"] not in result_filter:
                continue

            if chamber_filter and item["meta"]["daire"] not in chamber_filter:
                continue

            if article_filter and not set(article_filter).issubset(set(item["articles"])):
                continue

            if tag_filter and tag_filter.lower() not in " ".join(item.get("tags", [])).lower():
                continue

            filtered.append(item)

        st.metric("Filtre Sonucu", len(filtered))

        if filtered:
            st.dataframe(
                comparison_dataframe(filtered),
                use_container_width=True,
                hide_index=True
            )

            for item in filtered:
                with st.expander(item["baslik"]):
                    st.write("**Özet:**")
                    for s in item["summary"][:4]:
                        st.write("• " + s)
                    if item.get("notes"):
                        st.write("**Not:** " + item["notes"])
                    if item.get("tags"):
                        st.write("**Etiketler:** " + ", ".join(item["tags"]))

# ============================================================
# 6) TOPLU RAPOR
# ============================================================

with tabs[5]:
    st.subheader("📄 Toplu Word Raporu")

    if not st.session_state.basket:
        st.info("Toplu rapor için sepete karar ekle.")
    else:
        labels = [
            f"{i+1}. {item['baslik']}"
            for i, item in enumerate(st.session_state.basket)
        ]

        selected_report_labels = st.multiselect(
            "Rapora eklenecek kararlar",
            labels,
            default=labels
        )

        include_full = st.checkbox(
            "Tam karar metinlerini de rapora ekle",
            value=False,
            help="Çok sayıda uzun karar seçildiğinde Word dosyası oldukça büyüyebilir."
        )

        selected_report_items = [
            st.session_state.basket[labels.index(label)]
            for label in selected_report_labels
        ]

        if selected_report_items:
            bulk = make_bulk_word(
                selected_report_items,
                include_full_text=include_full
            )

            st.download_button(
                "⬇️ Toplu İçtihat Raporunu Word İndir",
                data=bulk,
                file_name="Toplu_Ceza_Ictihat_Raporu.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )

            st.caption(
                f"{len(selected_report_items)} karar rapora dahil edilecek."
            )
        else:
            st.warning("En az bir karar seç.")


# ============================================================
# 7) AI HUKUKİ ANALİZ
# ============================================================

with tabs[6]:
    st.subheader("🤖 AI Hukukî Analiz")
    api_key, model_name = get_openai_settings()

    if not api_key:
        st.warning(
            "AI katmanı hazır, ancak OPENAI_API_KEY henüz Streamlit Secrets içinde tanımlı değil."
        )
        st.code('OPENAI_API_KEY = "sk-..."\nOPENAI_MODEL = "gpt-5.6"', language="toml")
        st.caption("API anahtarını GitHub koduna veya requirements.txt dosyasına yazma.")
    else:
        st.success(f"AI bağlantısı hazır · Model: {model_name}")

    ai_mode = st.radio(
        "AI çalışma modu",
        ["Tek Karar Derin Analiz", "2–10 Karar İçtihat Sentezi"],
        horizontal=True
    )

    if ai_mode == "Tek Karar Derin Analiz":
        choices = []
        choice_map = {}

        if st.session_state.active_single:
            label = "Aktif Tek Karar — " + st.session_state.active_single["baslik"]
            choices.append(label)
            choice_map[label] = st.session_state.active_single

        for i, item in enumerate(st.session_state.basket):
            label = f"Sepet {i+1} — {item['baslik']}"
            choices.append(label)
            choice_map[label] = item

        if not choices:
            st.info("Önce Tek Karar Analizi bölümünde bir karar analiz et veya sepete karar ekle.")
        else:
            chosen = st.selectbox("AI ile analiz edilecek karar", choices)
            item = choice_map[chosen]
            fingerprint = decision_fingerprint(item)

            if st.button(
                "🤖 AI ile Derin Hukukî Analiz Et",
                type="primary",
                use_container_width=True
            ):
                if not api_key:
                    st.error("Önce Streamlit Secrets içine OPENAI_API_KEY eklenmeli.")
                else:
                    try:
                        with st.spinner("Karar anlam düzeyinde analiz ediliyor..."):
                            st.session_state.ai_single_results[fingerprint] = ai_single_analysis(item)
                        st.rerun()
                    except Exception as exc:
                        st.error(f"AI analizi tamamlanamadı: {type(exc).__name__}: {exc}")

            analysis = st.session_state.ai_single_results.get(fingerprint)

            if analysis:
                st.markdown("### Olay ve Hukukî Sorun")
                st.write("**Olay Özeti:**", analysis.get("olay_ozeti", "-"))
                st.write("**Temel Hukukî Sorun:**", analysis.get("temel_hukuki_sorun", "-"))

                c1, c2 = st.columns(2)
                with c1:
                    st.markdown("### Yerel Mahkeme")
                    st.write(analysis.get("yerel_mahkeme_yaklasimi", "-"))
                with c2:
                    st.markdown("### Yargıtay Değerlendirmesi")
                    st.write(analysis.get("yargitay_degerlendirmesi", "-"))

                st.markdown("### Bozma / Onama Nedeni")
                st.info(analysis.get("bozma_onama_nedeni", "-"))

                st.markdown("### Uygulanan Maddeler ve Karardaki Rolleri")
                for entry in analysis.get("uygulanan_maddeler_ve_rolleri") or []:
                    with st.container(border=True):
                        st.markdown(f"**{entry.get('madde','—')}**")
                        st.write(entry.get("rol", ""))

                l1, l2 = st.columns(2)
                with l1:
                    st.markdown("### Sanık Lehine Unsurlar")
                    for value in analysis.get("sanik_lehine_unsurlar") or []:
                        st.write("• " + str(value))
                with l2:
                    st.markdown("### Sanık Aleyhine Unsurlar")
                    for value in analysis.get("sanik_aleyhine_unsurlar") or []:
                        st.write("• " + str(value))

                st.markdown("### Emsal İlke")
                st.success(analysis.get("emsal_ilke", "-"))

                st.markdown("### Bu Karar Hangi Durumlarda Kullanılabilir?")
                for value in analysis.get("hangi_durumlarda_kullanilabilir") or []:
                    st.write("• " + str(value))

                st.markdown("### Olası Hukukî Argümanlar")
                for value in analysis.get("olasi_hukuki_argumanlar") or []:
                    st.write("• " + str(value))

                st.markdown("### Tartışmalı / Zayıf Noktalar")
                for value in analysis.get("tartismali_veya_zayif_noktalar") or []:
                    st.write("• " + str(value))

                st.markdown("### Karşı Oy Analizi")
                st.write(analysis.get("karsi_oy_analizi", "-"))

                st.markdown("### Sonuç ve Pratik Anlam")
                st.write(analysis.get("sonuc_ve_pratik_anlam", "-"))
                st.caption("AI güven notu: " + str(analysis.get("guven_notu", "-")))

                ai_doc = ai_analysis_word(item, analysis)
                st.download_button(
                    "⬇️ AI Hukukî Analizini Word İndir",
                    data=ai_doc,
                    file_name="AI_Hukuki_Karar_Analizi.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )

    else:
        if len(st.session_state.basket) < 2:
            st.info("AI içtihat sentezi için sepette en az 2 karar olmalı.")
        else:
            labels = [
                f"{i+1}. {item['baslik']}"
                for i, item in enumerate(st.session_state.basket)
            ]
            selected_labels = st.multiselect(
                "Senteze dahil edilecek kararlar (2–10)",
                labels,
                default=labels[:min(3, len(labels))]
            )
            selected_items = [
                st.session_state.basket[labels.index(label)]
                for label in selected_labels[:10]
            ]

            synthesis_key = ""
            if selected_items:
                synthesis_key = hashlib.sha256(
                    "|".join(decision_fingerprint(x) for x in selected_items).encode("utf-8")
                ).hexdigest()[:24]

            if st.button(
                "🧠 AI İçtihat Sentezi Oluştur",
                type="primary",
                use_container_width=True
            ):
                if len(selected_items) < 2:
                    st.warning("En az 2 karar seç.")
                elif not api_key:
                    st.error("Önce Streamlit Secrets içine OPENAI_API_KEY eklenmeli.")
                else:
                    try:
                        with st.spinner("Kararlar birlikte karşılaştırılıyor..."):
                            st.session_state.ai_synthesis_results[synthesis_key] = ai_comparison_synthesis(selected_items)
                        st.rerun()
                    except Exception as exc:
                        st.error(f"AI içtihat sentezi tamamlanamadı: {type(exc).__name__}: {exc}")

            synthesis = st.session_state.ai_synthesis_results.get(synthesis_key)

            if synthesis:
                st.markdown("### Ortak Hukukî Sorun")
                st.write(synthesis.get("ortak_hukuki_sorun", "-"))

                sections = [
                    ("Ortak İçtihat İlkeleri", "ortak_ictihat_ilkeleri"),
                    ("Ortak Madde Yaklaşımı", "ortak_madde_yaklasimi"),
                    ("Kararlar Arası Ayrışma", "kararlar_arasi_ayrisma"),
                    ("Kronolojik Yaklaşım Değişimleri", "kronolojik_yaklasim_degisimleri"),
                    ("Lehe / Aleyhe Farklılıklar", "lehe_aleyhe_farkliliklar"),
                    ("Birlikte Kullanılabilecek Argümanlar", "birlikte_kullanilabilecek_argumanlar"),
                    ("Dikkat Edilmesi Gereken Sınırlar", "dikkat_edilmesi_gereken_sinirlar"),
                ]
                for title, key in sections:
                    st.markdown(f"### {title}")
                    values = synthesis.get(key) or []
                    if values:
                        for value in values:
                            st.write("• " + str(value))
                    else:
                        st.caption("Belirgin unsur tespit edilmedi.")

                strongest = synthesis.get("emsal_acisindan_en_guclu_karar") or {}
                st.markdown("### Emsal Açısından En Güçlü Karar")
                st.success(strongest.get("karar", "-"))
                st.write(strongest.get("neden", "-"))

                st.markdown("### Genel Sentez")
                st.write(synthesis.get("genel_sentez", "-"))

                syn_doc = ai_synthesis_word(synthesis)
                st.download_button(
                    "⬇️ AI İçtihat Sentezini Word İndir",
                    data=syn_doc,
                    file_name="AI_Karsilastirmali_Ictihat_Sentezi.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )


st.markdown("---")
st.caption("Not: Kural tabanlı ve AI analizleri yardımcı niteliktedir; nihai hukukî değerlendirme yerine geçmez.")

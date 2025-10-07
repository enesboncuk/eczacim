# sut_streamlit_advanced.py
# Gelişmiş Streamlit uygulaması — SUT otomatik çekme + gelişmiş NLP ile reçete kontrolü + görselleştirme
# Gereksinimler:
# pip install streamlit pandas python-docx openpyxl rapidfuzz requests pdfplumber plotly

import streamlit as st
import pandas as pd
import re
import os
import json
import requests
from io import BytesIO
from docx import Document
from rapidfuzz import fuzz
import pdfplumber
from urllib.parse import urljoin, urlparse
from typing import List
from datetime import datetime, timedelta
import plotly.express as px
import plotly.figure_factory as ff

st.set_page_config(page_title="SUT Reçete Kontrol (Gelişmiş)", layout="wide")

# -----------------------
# Diznler / Dosya yolları
# -----------------------
DATA_DIR = "data"
SUT_DIR = os.path.join(DATA_DIR, "sut_docs")
SNIPPET_FILE = os.path.join(DATA_DIR, "sut_snippets.json")
os.makedirs(SUT_DIR, exist_ok=True)
os.makedirs(DATA_DIR, exist_ok=True)

# -----------------------
# Ayarlar / Anahtar kelimeler
# -----------------------
RISK_SYNONYMS = {
    "kalp krizi öyküsü": ["kalp krizi öyküsü", "kalp krizi", "mi geçirme", "myokard infarktüsü"],
    "diyabet": ["diyabet", "şeker hastalığı", "tip 2 diyabet", "tip2 diyabet"],
    "hipertansiyon": ["hipertansiyon", "yüksek tansiyon", "hipertansiyon öyküsü"],
    "obezite": ["obezite", "aşırı kilo", "şişmanlık"],
    "sigara öyküsü": ["sigara", "sigara öyküsü", "smoker", "tütün kullanımı"],
    "ailede kalp hastalığı": ["ailede kalp", "ailevi kalp hastalığı", "ailede miyokard"],
}

SUT_KEYWORDS = ["statin", "atorvastatin", "rosuvastatin", "ldl", "ödenmez", "risk faktör", "ödenebilir", "SUT"]
FUZZY_THRESHOLD = 75

# -----------------------
# Yardımcı fonksiyonlar
# -----------------------
def normalize(text: str) -> str:
    if not text:
        return ""
    t = text.lower()
    t = re.sub(r"\s+", " ", t)
    t = t.replace("’", "'").replace("“", "\"").replace("”", "\"")
    return t.strip()

def extract_text_from_docx(uploaded_file) -> str:
    try:
        doc = Document(uploaded_file)
        return "\n".join([p.text for p in doc.paragraphs])
    except:
        try:
            uploaded_file.seek(0)
            doc = Document(BytesIO(uploaded_file.read()))
            return "\n".join([p.text for p in doc.paragraphs])
        except:
            return ""

def detect_age(aciklama: str):
    text = normalize(aciklama)
    m = re.search(r"(\d{2})\s*ya[şs](?:ında|da|de)?", text)
    if m:
        try:
            return int(m.group(1))
        except:
            pass
    m = re.search(r"ya[şs][^\d]{0,3}(\d{2})", text)
    if m:
        try:
            return int(m.group(1))
        except:
            pass
    return None

def fuzzy_match_any(target: str, candidates: List[str], threshold=FUZZY_THRESHOLD) -> List[str]:
    found = []
    for cand in candidates:
        score = fuzz.partial_ratio(cand, target)
        if score >= threshold:
            found.append((cand, score))
    return [c for c, s in sorted(found, key=lambda x: x[1], reverse=True)]

def detect_risk_factors_advanced(text: str):
    text_norm = normalize(text)
    found = set()
    for canonical, synonyms in RISK_SYNONYMS.items():
        for syn in synonyms:
            if syn in text_norm:
                found.add(canonical)
                break
        else:
            matches = fuzzy_match_any(text_norm, synonyms)
            if matches:
                found.add(canonical)
    age = detect_age(text)
    if age is not None and age >= 65:
        found.add("yaş > 65")
    return sorted(found)

# -----------------------
# SUT dokümanı çekme & snippet çıkarma
# -----------------------
def find_pdf_links_from_page(url: str, session=None):
    if session is None:
        session = requests.Session()
    try:
        r = session.get(url, timeout=15)
        r.raise_for_status()
        html = r.text
    except Exception as e:
        raise RuntimeError(f"URL açılamıyor: {e}")
    links = set()
    for m in re.finditer(r'href=["\']([^"\']+\.pdf)["\']', html, flags=re.IGNORECASE):
        links.add(urljoin(url, m.group(1)))
    for m in re.finditer(r'src=["\']([^"\']+\.pdf)["\']', html, flags=re.IGNORECASE):
        links.add(urljoin(url, m.group(1)))
    for m in re.finditer(r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>[^<]*sut[^<]*</a>', html, flags=re.IGNORECASE):
        links.add(urljoin(url, m.group(1)))
    return list(links)

def download_file(url: str, dst_folder: str):
    session = requests.Session()
    local_filename = os.path.join(dst_folder, os.path.basename(urlparse(url).path) or "downloaded.pdf")
    try:
        r = session.get(url, timeout=30)
        r.raise_for_status()
        with open(local_filename, "wb") as f:
            f.write(r.content)
        return local_filename
    except Exception as e:
        raise RuntimeError(f"İndirilemedi: {e}")

def extract_text_from_pdf(path: str) -> str:
    text_parts = []
    try:
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    text_parts.append(text)
    except:
        return ""
    return "\n".join(text_parts)

def extract_sut_snippets_from_text(text: str, keywords=SUT_KEYWORDS, window=200):
    text_norm = text.replace("\r", " ")
    snippets = []
    for kw in keywords:
        for m in re.finditer(re.escape(kw), text_norm, flags=re.IGNORECASE):
            start = max(0, m.start() - window)
            end = min(len(text_norm), m.end() + window)
            snippet = text_norm[start:end]
            snippets.append({"keyword": kw, "snippet": snippet.strip()})
    return snippets

def update_sut_documents(source_url: str = "https://www.teb.org.tr/content/75/SUT"):
    session = requests.Session()
    pdf_links = find_pdf_links_from_page(source_url, session=session)
    all_snippets = []
    downloaded = []
    for link in pdf_links:
        try:
            local = download_file(link, SUT_DIR)
            downloaded.append(local)
            text = extract_text_from_pdf(local)
            snippets = extract_sut_snippets_from_text(text)
            for s in snippets:
                s["source"] = os.path.basename(local)
            all_snippets.extend(snippets)
        except Exception:
            continue
    unique_snips = []
    seen = set()
    for s in all_snippets:
        key = (s.get("keyword"), s.get("snippet"))
        if key not in seen:
            seen.add(key)
            unique_snips.append(s)
    with open(SNIPPET_FILE, "w", encoding="utf-8") as f:
        json.dump({"source_url": source_url, "snippets": unique_snips}, f, ensure_ascii=False, indent=2)
    return {"downloaded": downloaded, "snippets_saved": SNIPPET_FILE, "snippets_count": len(unique_snips)}

# -----------------------
# Mevcut recete kontrol fonksiyonları
# -----------------------
def kontrol_statins(ldl, aciklama):
    if ldl is None or (isinstance(ldl, str) and not ldl.strip()):
        return False, "LDL değeri bulunamadı veya girilmedi."
    try:
        ldl_v = float(str(ldl).replace(",", "."))
    except:
        return False, f"LDL değeri sayısal değil: {ldl}"
    if ldl_v < 70:
        return False, f"LDL {ldl_v} < 70 → Statin ödenmez."
    elif 70 <= ldl_v < 85:
        min_risk = 3
    elif 85 <= ldl_v < 90:
        min_risk = 2
    else:
        return True, f"LDL {ldl_v} → Ek risk faktörü gerekmeden statin ödenebilir."
    bulunan = detect_risk_factors_advanced(aciklama)
    if len(bulunan) >= min_risk:
        return True, f"LDL {ldl_v}, gerekli risk: {min_risk}, bulunan: {bulunan}"
    else:
        eksik = min_risk - len(bulunan)
        return False, f"LDL {ldl_v}, gerekli risk: {min_risk}, bulunan: {len(bulunan)} -> {bulunan}. Eksik: {eksik}"

def kontrol_amlodipin(aciklama):
    text = normalize(aciklama)
    if "kronik böbrek" in text or "kronik böbrek yetmezliği" in text:
        return False, "Kronik böbrek yetmezliği olan hastalarda ödenmez."
    return True, "Koşullar uygun, ödenebilir."

def kontrol_metformin(hba1c, aciklama):
    if hba1c is None or (isinstance(hba1c, str) and not hba1c.strip()):
        return False, "HbA1c değeri bulunamadı veya girilmedi."
    try:
        val = float(str(hba1c).replace(",", "."))
    except:
        return False, f"HbA1c sayısal değil: {hba1c}"
    if val <= 6.5:
        return False, f"HbA1c {val} → Ödeme için yeterli değil."
    return True, f"HbA1c {val} → Ödeme için uygun."

def kontrol_tiotropium(fev1, aciklama):
    if fev1 is None or (isinstance(fev1, str) and not fev1.strip()):
        return False, "FEV1 değeri bulunamadı veya girilmedi."
    try:
        val = float(str(fev1).replace(",", "."))
    except:
        return False, f"FEV1 sayısal değil: {fev1}"
    if val <= 60:
        return True, f"FEV1 {val} → Ödeme için uygun."
    return False, f"FEV1 {val} > 60 → Uygun değil."

def kontrol_warfarin(aciklama):
    text = normalize(aciklama)
    if "atri" in text and "fibril" in text:
        return True, "Atrial fibrilasyon var → Warfarin ödenebilir."
    return False, "Atrial fibrilasyon yok → Warfarin ödenmez."

def recete_kontrolu(record: dict):
    ilac = normalize(record.get("ilac", "")) or ""
    etken = normalize(record.get("etken", "")) or ""
    aciklama = record.get("aciklama", "") or ""
    if "statin" in etken or "ator" in ilac or "atorvastatin" in etken:
        return kontrol_statins(record.get("ldl"), aciklama)
    if "amlodipin" in etken or "amlor" in ilac:
        return kontrol_amlodipin(aciklama)
    if "metformin" in etken or "glifor" in ilac:
        return kontrol_metformin(record.get("hba1c"), aciklama)
    if "tiotropium" in etken or "spiriva" in ilac:
        return kontrol_tiotropium(record.get("fev1"), aciklama)
    if "warfarin" in etken or "coumadin" in ilac:
        return kontrol_warfarin(aciklama)
    return None, "Bu ilaç için SUT kuralı tanımlı değil."

# -----------------------
# Streamlit UI
# -----------------------
st.title("SUT Reçete Kontrol — Gelişmiş (NLP + SUT Otomatik İndirici + Grafik)")
st.markdown("Bu uygulama: 1) TEB sitesinden SUT dokümanlarını indirip snippet'lar çıkarır; 2) Reçeteleri gelişmiş NLP ile kontrol eder ve grafikle raporlar.")

col_main, col_side = st.columns([3,1])

with col_side:
    st.header("SUT Dokümanları")
    sut_url_input = st.text_input("SUT Sayfası (varsayılan TEB SUT sayfası)", value="https://www.teb.org.tr/content/75/SUT")
    if st.button("SUT Dokümanlarını İndir & Güncelle"):
        try:
            with st.spinner("SUT dokümanları indiriliyor ve işleniyor..."):
                res = update_sut_documents(sut_url_input)
            st.success(f"Tamamlandı. İndirilen: {len(res.get('downloaded',[]))} dosya. Snippet'lar: {res.get('snippets_count','-')}.")
        except Exception as e:
            st.error(f"SUT güncelleme hatası: {e}")
    if os.path.exists(SNIPPET_FILE):
        try:
            with open(SNIPPET_FILE, "r", encoding="utf-8") as f:
                snippets_obj = json.load(f)
            st.markdown("**SUT Snippet Önizleme (otomatik çıkarılan parçalar)**")
            show_snips = snippets_obj.get("snippets", [])[:8]
            for s in show_snips:
                st.write(f"- **{s.get('keyword')}** — {s.get('source')}")
                st.caption(s.get("snippet")[:300] + ("..." if len(s.get("snippet",""))>300 else ""))
            st.markdown(f"*Toplam snippet:* {len(snippets_obj.get('snippets',[]))}")
        except Exception as e:
            st.write("Snippet dosyası okunamadı:", e)
    st.markdown("---")
    st.header("Kılavuz")
    st.markdown("""
    - Reçete dosyası: `.docx` (tek reçete), `.xlsx`/`.csv` (toplu reçete) veya `.txt`.
    - Excel sütunları önerisi: `ilac, etken, ldl, hba1c, fev1, aciklama`.
    - SUT-snippet'larını manuel kontrol edip gerektiğinde `data/sut_snippets.json`'ı güncelle.
    """)
    st.markdown("---")

with col_main:
    uploaded = st.file_uploader("Reçete dosyası yükle (docx / xlsx / csv / txt)", type=["docx","xlsx","csv","txt"])
    if uploaded is None:
        st.info("Örnek test dosyası yüklemek için soldaki paneli kullan veya 'SUT Dokümanlarını İndir & Güncelle' ile SUT güncellemesi yap.")
    else:
        filename = uploaded.name.lower()
        results = []

        if filename.endswith(".docx") or filename.endswith(".txt"):
            text = extract_text_from_docx(uploaded) if filename.endswith(".docx") else uploaded.getvalue().decode("utf-8", errors="ignore")
            st.subheader("Çıkarılan Metin (Önizleme)")
            st.text_area("Metin", value=text, height=260)
            st.subheader("Reçete Bilgilerini Doldurun (manuel)")
            ilac = st.text_input("İlaç", key="ilac_input_1")
            etken = st.text_input("Etken Madde", key="etken_input_1")
            ldl = st.text_input("LDL (varsa)", key="ldl_input_1")
            hba1c = st.text_input("HbA1c (varsa)", key="hba1c_input_1")
            fev1 = st.text_input("FEV1 (varsa)", key="fev1_input_1")
            aciklama = st.text_area("Açıklama (metinden kopyala ya da düzenle)", value=text)

            if st.button("Kontrol Et (Tek)"):
                rec = {"ilac": ilac, "etken": etken, "ldl": ldl or None, "hba1c": hba1c or None, "fev1": fev1 or None, "aciklama": aciklama}
                uygun, mesaj = recete_kontrolu(rec)
                found = detect_risk_factors_advanced(aciklama)
                st.write("**Sonuç:**", "✅ Uygun" if uygun else "❌ Uygun Değil")
                st.write("**Mesaj:**", mesaj)
                st.write("**Tespit edilen risk faktörleri:**", found)

                # --- Tek Reçete Grafik ---
                df_single = pd.DataFrame([{
                    "İlaç": ilac,
                    "Durum": "Uygun" if uygun else "Uygun Değil",
                    "Bulunan Riskler": ", ".join(found)
                }])
                fig1 = px.pie(df_single, names="Durum", title="SUT Uygunluk Durumu (Tek Reçete)",
                              color="Durum", color_discrete_map={"Uygun":"green","Uygun Değil":"red"})
                st.plotly_chart(fig1, use_container_width=True)

                fig2 = px.bar(df_single, x="İlaç", y=[1], color="Durum",
                              title="Risk Faktörleri / Uygunluk",
                              hover_data=["Bulunan Riskler"],
                              color_discrete_map={"Uygun":"green","Uygun Değil":"red"})
                st.plotly_chart(fig2, use_container_width=True)

        elif filename.endswith(".xlsx") or filename.endswith(".csv"):
            df = pd.read_excel(uploaded) if filename.endswith(".xlsx") else pd.read_csv(uploaded)
            st.subheader("Toplu Reçete Önizleme")
            st.dataframe(df.head(8))

            run_bulk = st.button("Toplu Kontrol Et")
            if run_bulk:
                results = []
                for i, row in df.iterrows():
                    rec = {
                        "ilac": row.get("ilac",""),
                        "etken": row.get("etken",""),
                        "ldl": row.get("ldl", None),
                        "hba1c": row.get("hba1c", None),
                        "fev1": row.get("fev1", None),
                        "aciklama": row.get("aciklama", "")
                    }
                    uygun, mesaj = recete_kontrolu(rec)
                    found = detect_risk_factors_advanced(rec["aciklama"])
                    results.append({
                        "ilac": rec["ilac"],
                        "uygun": uygun,
                        "mesaj": mesaj,
                        "bulunan_riskler": ", ".join(found)
                    })
                res_df = pd.DataFrame(results)
                st.subheader("Toplu Kontrol Sonuçları")
                st.dataframe(res_df)

                # --- Toplu Reçete Grafik ---
                fig1 = px.pie(res_df, names="uygun", title="Toplu Reçete SUT Uygunluk Dağılımı",
                              color="uygun", color_discrete_map={True:"green", False:"red"})
                st.plotly_chart(fig1, use_container_width=True)

                fig2 = px.bar(res_df, x="ilac", y=[1]*len(res_df), color="uygun",
                              title="İlaç Bazlı SUT Uygunluğu",
                              hover_data=["mesaj","bulunan_riskler"],
                              color_discrete_map={True:"green", False:"red"})
                st.plotly_chart(fig2, use_container_width=True)

                gantt_data = []
                start_date = datetime.today()
                for i, row in res_df.iterrows():
                    gantt_data.append(dict(
                        Task=row["ilac"],
                        Start=start_date.strftime("%Y-%m-%d"),
                        Finish=(start_date + timedelta(days=30)).strftime("%Y-%m-%d")
                    ))
                    start_date += timedelta(days=5)
                if gantt_data:
                    fig3 = ff.create_gantt(gantt_data, title="İlaç Kullanım Süresi Çizelgesi",
                                           show_colorbar=True, group_tasks=True)
                    st.plotly_chart(fig3, use_container_width=True)

                # --- Raporlama ---
                st.subheader("📑 Otomatik Rapor")
                uygun_count = res_df[res_df["uygun"]==True].shape[0]
                uygunsuz_count = res_df[res_df["uygun"]==False].shape[0]
                st.markdown(f"- ✅ Uygun ilaç sayısı: **{uygun_count}**  \n- ❌ Uygun olmayan ilaç sayısı: **{uygunsuz_count}**")

st.markdown("---")
st.caption("© 2025 Enes Boncuk | Streamlit + Plotly ile gelişmiş SUT kontrol sistemi")




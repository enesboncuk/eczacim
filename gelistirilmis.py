# sut_streamlit_advanced.py
# Gelişmiş Streamlit uygulaması — SUT otomatik çekme + gelişmiş NLP ile reçete kontrolü
# Gereksinimler:
# pip install streamlit pandas python-docx openpyxl rapidfuzz requests pdfplumber

import streamlit as st
import pandas as pd
import re
import os
import json
import requests
from io import BytesIO
from docx import Document
from rapidfuzz import fuzz, process
import pdfplumber
from urllib.parse import urljoin, urlparse
from typing import List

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
# Genişletilmiş risk faktörleri ve eşanlamlılar (Türkçe için örnek liste; gerektiğinde genişlet)
RISK_SYNONYMS = {
    "kalp krizi öyküsü": ["kalp krizi öyküsü", "kalp krizi", "mi geçirme", "myokard infarktüsü"],
    "diyabet": ["diyabet", "şeker hastalığı", "tip 2 diyabet", "tip2 diyabet"],
    "hipertansiyon": ["hipertansiyon", "yüksek tansiyon", "hipertansiyon öyküsü"],
    "obezite": ["obezite", "aşırı kilo", "şişmanlık"],
    "sigara öyküsü": ["sigara", "sigara öyküsü", "smoker", "tütün kullanımı"],
    "ailede kalp hastalığı": ["ailede kalp", "ailevi kalp hastalığı", "ailede miyokard"],
    # ... gerektiğinde ekle
}

# Kural tespiti için aranan kelimeler (SUT dokümanından snippet çıkarmada kullanılır)
SUT_KEYWORDS = ["statin", "atorvastatin", "rosuvastatin", "ldl", "ödenmez", "risk faktör", "ödenebilir", "SUT"]

# NLP eşikleri
FUZZY_THRESHOLD = 75  # rapidfuzz eşik değeri; 0-100 arası

# -----------------------
# Yardımcı fonksiyonlar: metin işlemleri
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
        paragraphs = [p.text for p in doc.paragraphs]
        return "\n".join(paragraphs)
    except Exception:
        # try reading from bytes if needed
        try:
            uploaded_file.seek(0)
            doc = Document(BytesIO(uploaded_file.read()))
            paragraphs = [p.text for p in doc.paragraphs]
            return "\n".join(paragraphs)
        except Exception:
            return ""

def detect_age(aciklama: str):
    text = normalize(aciklama)
    # 'yaş 67' , '67 yaşında', '67 yaş'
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
    """
    target: metin
    candidates: liste halinde eşanlamlı ifadeler
    döner: eşleşen candidate'lar (threshold üzerinde)
    """
    found = []
    for cand in candidates:
        score = fuzz.partial_ratio(cand, target)
        if score >= threshold:
            found.append((cand, score))
    # sort by score desc
    found_sorted = [c for c, s in sorted(found, key=lambda x: x[1], reverse=True)]
    return found_sorted

def detect_risk_factors_advanced(text: str):
    """
    Gelişmiş risk faktörü tespiti:
    - RISK_SYNONYMS içindeki her canonical-key için fuzzy eşleştirme yapar.
    - Ayrıca sayı/yaş kontrollerini ekler.
    """
    text_norm = normalize(text)
    found = set()

    # Doğrudan synonym kontrolü
    for canonical, synonyms in RISK_SYNONYMS.items():
        # doğrudan substring kontrolü hızlı yol
        for syn in synonyms:
            if syn in text_norm:
                found.add(canonical)
                break
        else:
            # fuzzy ile daha geniş yakalama
            matches = fuzzy_match_any(text_norm, synonyms)
            if matches:
                found.add(canonical)

    # age check
    age = detect_age(text)
    if age is not None and age >= 65:
        found.add("yaş > 65")

    return sorted(found)

# -----------------------
# SUT dokümanı çekme & snippet çıkarma
# -----------------------
def find_pdf_links_from_page(url: str, session=None):
    """
    Verilen sayfayı indirip içindeki .pdf linklerini ayıklar.
    Basit HTML parsing (regex) kullanıyoruz; daha sağlam istenirse BeautifulSoup eklenebilir.
    """
    if session is None:
        session = requests.Session()
    try:
        r = session.get(url, timeout=15)
        r.raise_for_status()
        html = r.text
    except Exception as e:
        raise RuntimeError(f"URL açılamıyor: {e}")

    # basit pdf linkleri ayıkla
    # href="...pdf" veya src="...pdf"
    links = set()
    for m in re.finditer(r'href=["\']([^"\']+\.pdf)["\']', html, flags=re.IGNORECASE):
        links.add(urljoin(url, m.group(1)))
    for m in re.finditer(r'src=["\']([^"\']+\.pdf)["\']', html, flags=re.IGNORECASE):
        links.add(urljoin(url, m.group(1)))
    # ayrıca tıklama bağlantı metinleri içinde "SUT" geçen bağlantılar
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
    except Exception as e:
        # hata olursa boş string dön
        return ""
    return "\n".join(text_parts)

def extract_sut_snippets_from_text(text: str, keywords=SUT_KEYWORDS, window=200):
    """
    Metin içinde keywords geçen yerlerin etrafından snippet alır.
    window: keyword etrafında kaç karakter alınacağı
    """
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
    """
    1) source_url sayfasından PDF linkleri bulur
    2) İndirir -> SUT_DIR içine kaydeder
    3) PDF'den metin çıkarır, anahtar kelime snippet'ları ayıklar
    4) SNIPPET_FILE içine JSON olarak kaydeder (güncellenmiş)
    """
    session = requests.Session()
    pdf_links = []
    try:
        pdf_links = find_pdf_links_from_page(source_url, session=session)
    except Exception as e:
        # Sayfa açılamadı, hata döndür
        raise RuntimeError(f"SUT sayfası açılamıyor: {e}")

    if not pdf_links:
        # Eğer pdf linki bulamadıysak, kaydet sayfayı html olarak
        html_path = os.path.join(SUT_DIR, "sut_page.html")
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(session.get(source_url).text)
        # yine de döndür
        return {"downloaded": [], "snippets_saved": SNIPPET_FILE, "note": "PDF linki bulunamadı; sayfa kaydedildi."}

    all_snippets = []
    downloaded = []
    for link in pdf_links:
        try:
            local = download_file(link, SUT_DIR)
            downloaded.append(local)
            text = extract_text_from_pdf(local)
            snippets = extract_sut_snippets_from_text(text)
            # de-duplicate snippetlar
            for s in snippets:
                s["source"] = os.path.basename(local)
            all_snippets.extend(snippets)
        except Exception as e:
            # indirme veya işleme hatasını logla (örn. geç)
            print("Hata:", e)
            continue

    # uniq by snippet text
    unique_snips = []
    seen = set()
    for s in all_snippets:
        key = (s.get("keyword"), s.get("snippet"))
        if key not in seen:
            seen.add(key)
            unique_snips.append(s)

    # kaydet
    with open(SNIPPET_FILE, "w", encoding="utf-8") as f:
        json.dump({"source_url": source_url, "snippets": unique_snips}, f, ensure_ascii=False, indent=2)

    return {"downloaded": downloaded, "snippets_saved": SNIPPET_FILE, "snippets_count": len(unique_snips)}

# -----------------------
# Mevcut recete kontrol fonksiyonları (gelişmiş risk tespit ile entegre)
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

    # statin kontrolü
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
st.title("SUT Reçete Kontrol — Gelişmiş (NLP + SUT Otomatik İndirici)")
st.markdown("Bu uygulama: 1) TEB sitesinden SUT dokümanlarını indirip snippet'lar çıkarır; 2) Reçeteleri gelişmiş NLP ile kontrol eder.")

col_main, col_side = st.columns([3,1])

with col_side:
    st.header("SUT Dokümanları")
    st.markdown("Aşağıdan SUT sayfasını tarayıp PDF dosyalarını indirip kural-snippet'larını çıkarabilirsin.")
    sut_url_input = st.text_input("SUT Sayfası (varsayılan TEB SUT sayfası)", value="https://www.teb.org.tr/content/75/SUT")
    if st.button("SUT Dokümanlarını İndir & Güncelle"):
        try:
            with st.spinner("SUT dokümanları indiriliyor ve işleniyor..."):
                res = update_sut_documents(sut_url_input)
            st.success(f"Tamamlandı. İndirilen: {len(res.get('downloaded',[]))} dosya. Snippet'lar: {res.get('snippets_count','-')}.")
        except Exception as e:
            st.error(f"SUT güncelleme hatası: {e}")

    # göster snippet'lar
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

        elif filename.endswith(".xlsx") or filename.endswith(".csv"):
            try:
                if filename.endswith(".csv"):
                    df = pd.read_csv(uploaded)
                else:
                    df = pd.read_excel(uploaded)
            except Exception as e:
                st.error(f"Dosya okunurken hata: {e}")
                st.stop()

            st.subheader("Okunan Dosya (ilk 10 satır)")
            st.dataframe(df.head(10))

            # normalize sütun isimleri
            df_columns = {c: c.lower().strip() for c in df.columns}
            df.rename(columns=df_columns, inplace=True)

            required_cols = ["ilac", "etken", "aciklama"]
            if not any(col in df.columns for col in ["ldl", "hba1c", "fev1"]) and not all(c in df.columns for c in required_cols):
                st.warning("İdeal sütunlar: ilac, etken, ldl, hba1c, fev1, aciklama. Eğer yoksa bazı kontroller atlanabilir.")

            st.subheader("Toplu Kontrol")
            run_bulk = st.button("Toplu Kontrolü Başlat")
            if run_bulk:
                for i, row in df.iterrows():
                    rec = {
                        "ilac": row.get("ilac","") if "ilac" in row.index else "",
                        "etken": row.get("etken","") if "etken" in row.index else "",
                        "ldl": row.get("ldl", None) if "ldl" in row.index else None,
                        "hba1c": row.get("hba1c", None) if "hba1c" in row.index else None,
                        "fev1": row.get("fev1", None) if "fev1" in row.index else None,
                        "aciklama": row.get("aciklama","") if "aciklama" in row.index else ""
                    }
                    uygun, mesaj = recete_kontrolu(rec)
                    found = detect_risk_factors_advanced(rec["aciklama"])
                    results.append({
                        "ilac": rec["ilac"],
                        "etken": rec["etken"],
                        "uygun": uygun,
                        "mesaj": mesaj,
                        "bulunan_riskler": ", ".join(found)
                    })

                res_df = pd.DataFrame(results)
                st.subheader("Toplu Kontrol Sonuçları")
                st.dataframe(res_df)

                csv = res_df.to_csv(index=False).encode("utf-8")
                st.download_button("Sonuçları CSV indir", data=csv, file_name="sut_kontrol_sonuclari.csv", mime="text/csv")

# Footer
st.markdown("---")
st.caption("Gelişmiş prototip — otomatik çıkarılan SUT-snippet'ları insan tarafından doğrulanmalıdır. Üretim kullanımı öncesi SUT kuralları kurumunuz tarafından onaylanmalıdır.")

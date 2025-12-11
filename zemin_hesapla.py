import streamlit as st
import math
from datetime import datetime
import io

# Word kütüphanesi kontrolü
try:
    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    st.error("Gerekli kütüphane eksik. Lütfen terminalde şu komutu çalıştırın: pip install python-docx")
    st.stop()

# --- AYARLAR VE SABİTLER ---
st.set_page_config(page_title="Zemin Etüd Hesaplama", page_icon="🏗️", layout="wide")

METRE_TABLOSU = [
    [14.0, 15.0, 17.0, 17.0, 18.0, 18.0, 19.0, 19.0, 20.0, 20.0, 20.0, 21.0, 21.0, 21.0, 21.0, 21.0, 22.0, 22.0, 22.0, 22.0],
    [14.0, 15.0, 17.0, 17.0, 18.0, 18.0, 19.0, 19.0, 20.0, 20.0, 20.0, 21.0, 21.0, 21.0, 21.0, 21.0, 22.0, 22.0, 22.0, 22.0],
    [14.0, 15.0, 17.0, 17.0, 18.0, 18.0, 19.0, 19.0, 20.0, 20.0, 20.0, 21.0, 21.0, 21.0, 21.0, 21.0, 22.0, 22.0, 22.0, 22.0],
    [16.0, 18.0, 19.0, 20.0, 21.0, 22.0, 22.0, 23.0, 23.0, 24.0, 24.0, 25.0, 25.0, 25.0, 26.0, 26.0, 26.0, 26.0, 26.0, 27.0],
    [17.0, 20.0, 22.0, 23.0, 24.0, 25.0, 25.0, 26.0, 27.0, 27.0, 28.0, 28.0, 29.0, 29.0, 29.0, 30.0, 30.0, 30.0, 30.0, 31.0],
    [19.0, 22.0, 24.0, 25.0, 26.0, 27.0, 28.0, 29.0, 30.0, 30.0, 31.0, 31.0, 32.0, 32.0, 33.0, 33.0, 33.0, 34.0, 34.0, 34.0],
    [20.0, 24.0, 26.0, 28.0, 29.0, 30.0, 30.0, 32.0, 32.0, 33.0, 34.0, 34.0, 35.0, 35.0, 36.0, 36.0, 37.0, 37.0, 37.0, 38.0],
    [22.0, 25.0, 28.0, 29.0, 31.0, 32.0, 32.0, 34.0, 35.0, 36.0, 36.0, 37.0, 38.0, 38.0, 39.0, 39.0, 40.0, 40.0, 40.0, 41.0],
    [23.0, 27.0, 29.0, 31.0, 33.0, 34.0, 35.0, 36.0, 37.0, 38.0, 39.0, 40.0, 40.0, 41.0, 41.0, 42.0, 42.0, 43.0, 43.0, 43.0],
    [24.0, 28.0, 31.0, 33.0, 34.0, 36.0, 36.0, 38.0, 39.0, 40.0, 41.0, 42.0, 43.0, 43.0, 44.0, 44.0, 45.0, 45.0, 46.0, 46.0],
    [25.0, 29.0, 32.0, 34.0, 36.0, 37.0, 38.0, 40.0, 41.0, 42.0, 43.0, 44.0, 45.0, 45.0, 46.0, 47.0, 47.0, 48.0, 48.0, 49.0],
    [26.0, 30.0, 34.0, 36.0, 38.0, 39.0, 40.0, 42.0, 43.0, 44.0, 45.0, 46.0, 47.0, 48.0, 48.0, 49.0, 49.0, 50.0, 51.0, 51.0],
    [27.0, 32.0, 35.0, 37.0, 39.0, 41.0, 42.0, 44.0, 45.0, 46.0, 47.0, 48.0, 49.0, 50.0, 50.0, 51.0, 52.0, 52.0, 53.0, 53.0],
    [28.0, 33.0, 36.0, 39.0, 41.0, 42.0, 43.0, 45.0, 46.0, 48.0, 49.0, 50.0, 51.0, 52.0, 52.0, 53.0, 54.0, 54.0, 55.0, 55.0],
    [28.0, 34.0, 37.0, 40.0, 42.0, 43.0, 45.0, 47.0, 48.0, 50.0, 51.0, 52.0, 53.0, 54.0, 54.0, 55.0, 56.0, 56.0, 57.0, 57.0],
    [29.0, 35.0, 38.0, 41.0, 43.0, 45.0, 46.0, 48.0, 50.0, 51.0, 52.0, 53.0, 54.0, 55.0, 56.0, 57.0, 58.0, 58.0, 59.0, 59.0],
    [30.0, 36.0, 40.0, 42.0, 44.0, 46.0, 48.0, 50.0, 51.0, 53.0, 54.0, 55.0, 56.0, 57.0, 58.0, 59.0, 59.0, 60.0, 61.0, 61.0],
    [31.0, 36.0, 41.0, 43.0, 46.0, 47.0, 49.0, 51.0, 53.0, 54.0, 55.0, 57.0, 58.0, 59.0, 60.0, 60.0, 61.0, 62.0, 63.0, 63.0],
    [31.0, 37.0, 42.0, 45.0, 47.0, 49.0, 50.0, 53.0, 54.0, 56.0, 57.0, 58.0, 59.0, 60.0, 61.0, 62.0, 63.0, 64.0, 64.0, 65.0],
    [32.0, 38.0, 43.0, 46.0, 48.0, 50.0, 51.0, 54.0, 55.0, 57.0, 58.0, 60.0, 61.0, 62.0, 63.0, 64.0, 65.0, 65.0, 66.0, 67.0],
    [33.0, 39.0, 43.0, 47.0, 49.0, 51.0, 53.0, 55.0, 57.0, 58.0, 60.0, 61.0, 62.0, 63.0, 64.0, 65.0, 66.0, 67.0, 68.0, 68.0],
    [33.0, 40.0, 44.0, 48.0, 50.0, 52.0, 54.0, 56.0, 58.0, 60.0, 61.0, 63.0, 64.0, 65.0, 66.0, 67.0, 68.0, 69.0, 69.0, 70.0]
]

FIYAT_SONDAJ = [
    (20.0, 1250.0), (25.0, 1500.0), (30.0, 1750.0), (35.0, 2000.0),
    (40.0, 2500.0), (45.0, 3000.0), (50.0, 3000.0), (55.0, 3500.0),
    (60.0, 4000.0), (65.0, 5000.0)
]

FIYAT_RAPOR = [
    (300, 10000), (600, 12500), (900, 15000), (1200, 17500),
    (1500, 20000), (1800, 22500), (2100, 25000), (2400, 27500),
    (2700, 30000), (3000, 32500), (3300, 35000), (6000, 35000)
]

# --- FONKSİYONLAR ---
def hesapla_gerekli_derinlik(en, boy, kat, temel_derinligi):
    if en <= 0 or boy <= 0 or kat <= 0: return 0
    gamma_zemin = 1.8
    kat_yuku = 2.0
    q_bina = kat * kat_yuku
    z = 0.5
    while True:
        derinlik_toplam = temel_derinligi + z
        sigma_v = gamma_zemin * derinlik_toplam
        limit_deger = sigma_v * 0.10
        delta_sigma = (q_bina * en * boy) / ((en + z) * (boy + z))
        if delta_sigma <= limit_deger:
            return math.ceil(derinlik_toplam * 2) / 2
        z += 0.5
        if z > 100: return 100

def fiyat_hesapla(alan, kat, en=0, boy=0, temel_derinligi=2.5):
    if alan <= 0 or kat <= 0:
        return 0, 0, 0, 0, 0, "Yok"
    
    raw_kuyu_sayisi = math.ceil(alan / 300.0)
    kuyu_sayisi = max(3, raw_kuyu_sayisi)
    
    derinlik_per_kuyu = 0
    hesap_yontemi = ""
    
    if en > 0 and boy > 0:
        derinlik_per_kuyu = hesapla_gerekli_derinlik(en, boy, kat, temel_derinligi)
        hesap_yontemi = f"Bilimsel (T:{temel_derinligi}m)"
    else:
        sutun_index = min(max(raw_kuyu_sayisi - 1, 0), 19)
        satir_index = min(max(kat - 1, 0), 21)
        derinlik_per_kuyu = METRE_TABLOSU[satir_index][sutun_index]
        hesap_yontemi = "Tablo Değeri"
    
    toplam_derinlik = kuyu_sayisi * derinlik_per_kuyu
    
    birim_fiyat_sondaj = 5000.0
    for limit, fiyat in FIYAT_SONDAJ:
        if derinlik_per_kuyu <= limit:
            birim_fiyat_sondaj = fiyat
            break
            
    maliyet_sondaj = toplam_derinlik * birim_fiyat_sondaj
    
    maliyet_rapor = 35000.0
    for limit, fiyat in FIYAT_RAPOR:
        if alan <= limit:
            maliyet_rapor = fiyat
            break
            
    toplam_maliyet = maliyet_sondaj + maliyet_rapor
    return toplam_maliyet, maliyet_sondaj, maliyet_rapor, kuyu_sayisi, derinlik_per_kuyu, hesap_yontemi

def word_olustur(firma, proje, bina_data, oto_data, maliyetler):
    doc = Document()
    
    # Başlık
    title = doc.add_heading(f'TEKLİF MEKTUBU', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    doc.add_paragraph(f"Tarih: {datetime.now().strftime('%d.%m.%Y')}")
    doc.add_paragraph(f"Sayın Yetkili,\n\n{firma} firmasına ait {proje} projesi için zemin etüdü teklifimiz aşağıdadır.")
    
    # Tablo Oluşturma
    table = doc.add_table(rows=1, cols=4)
    table.style = 'Table Grid'
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Bölüm'
    hdr_cells[1].text = 'Kuyu Sayısı x Derinlik'
    hdr_cells[2].text = 'Toplam Metraj'
    hdr_cells[3].text = 'Tutar (TL)'
    
    toplam_metraj = 0
    
    if bina_data['aktif']:
        row = table.add_row().cells
        row[0].text = "Bina Alanı"
        row[1].text = f"{bina_data['kuyu']} adet x {bina_data['derinlik']} m"
        metraj = bina_data['kuyu'] * bina_data['derinlik']
        toplam_metraj += metraj
        row[2].text = f"{metraj} m"
        row[3].text = f"{bina_data['tutar']:,.2f} TL"

    if oto_data['aktif']:
        row = table.add_row().cells
        row[0].text = "Otopark Alanı"
        row[1].text = f"{oto_data['kuyu']} adet x {oto_data['derinlik']} m"
        metraj = oto_data['kuyu'] * oto_data['derinlik']
        toplam_metraj += metraj
        row[2].text = f"{metraj} m"
        row[3].text = f"{oto_data['tutar']:,.2f} TL"

    # Toplamlar
    doc.add_paragraph("\n")
    p_total = doc.add_paragraph()
    p_total.add_run(f"ARA TOPLAM: {maliyetler['ara_toplam']:,.2f} TL\n").bold = True
    p_total.add_run(f"KDV (%20): {maliyetler['kdv']:,.2f} TL\n")
    p_total.add_run(f"GENEL TOPLAM: {maliyetler['genel']:,.2f} TL").bold = True
    p_total.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_paragraph("\nSaygılarımızla,\nZemin Etüd Firması")
    
    bio = io.BytesIO()
    doc.save(bio)
    return bio

# --- ARAYÜZ (GUI) ---

st.title("🏗️ Zemin Etüdü Hesaplama & Teklif Aracı")
st.markdown("---")

col_main1, col_main2 = st.columns([1, 1])

with col_main1:
    st.subheader("📋 Müşteri Bilgileri")
    firma_adi = st.text_input("Firma / Müşteri Adı")
    proje_yeri = st.text_input("Proje Yeri / Bilgisi")
    
    st.subheader("🏢 Bina Bilgileri")
    col1, col2 = st.columns(2)
    b_alan = col1.number_input("Bina Taban Alanı (m²)", min_value=0.0, step=10.0)
    b_kat = col2.number_input("Bina Kat Adedi", min_value=0, step=1)
    col3, col4, col5 = st.columns(3)
    b_en = col3.number_input("Bina En (m)", min_value=0.0)
    b_boy = col4.number_input("Bina Boy (m)", min_value=0.0)
    b_temel = col5.number_input("Temel Derinliği (m)", value=2.5)

with col_main2:
    st.subheader("🚗 Otopark Bilgileri (Varsa)")
    col6, col7 = st.columns(2)
    o_alan = col6.number_input("Otopark Alanı (m²)", min_value=0.0, step=10.0)
    o_kat = col7.number_input("Otopark Kat Adedi", min_value=0, step=1)
    col8, col9, col10 = st.columns(3)
    o_en = col8.number_input("Otopark En (m)", min_value=0.0)
    o_boy = col9.number_input("Otopark Boy (m)", min_value=0.0)
    o_temel = col10.number_input("Oto. Temel Derinliği (m)", value=2.5)

st.markdown("---")

# Hesaplama Butonu Yok - Otomatik Hesapla
b_sonuc = fiyat_hesapla(b_alan, b_kat, b_en, b_boy, b_temel)
o_sonuc = fiyat_hesapla(o_alan, o_kat, o_en, o_boy, o_temel)

genel_ara_toplam = b_sonuc[0] + o_sonuc[0]
kdv_tutar = genel_ara_toplam * 0.20
genel_toplam = genel_ara_toplam + kdv_tutar

# Sonuçları Göster
if genel_ara_toplam > 0:
    st.subheader("💰 Hesaplama Sonuçları")
    c1, c2, c3 = st.columns(3)
    c1.metric("Ara Toplam", f"{genel_ara_toplam:,.2f} TL")
    c2.metric("KDV (%20)", f"{kdv_tutar:,.2f} TL")
    c3.metric("GENEL TOPLAM", f"{genel_toplam:,.2f} TL", delta_color="normal")
    
    with st.expander("Detaylı Döküm", expanded=True):
        if b_alan > 0:
            st.info(f"**BİNA:** {b_sonuc[3]} Kuyu x {b_sonuc[4]} m (Yöntem: {b_sonuc[5]}) | Tutar: {b_sonuc[0]:,.2f} TL")
        if o_alan > 0:
            st.warning(f"**OTOPARK:** {o_sonuc[3]} Kuyu x {o_sonuc[4]} m (Yöntem: {o_sonuc[5]}) | Tutar: {o_sonuc[0]:,.2f} TL")

    # Word İndirme
    bina_dict = {'aktif': b_alan > 0, 'kuyu': b_sonuc[3], 'derinlik': b_sonuc[4], 'tutar': b_sonuc[0]}
    oto_dict = {'aktif': o_alan > 0, 'kuyu': o_sonuc[3], 'derinlik': o_sonuc[4], 'tutar': o_sonuc[0]}
    maliyet_dict = {'ara_toplam': genel_ara_toplam, 'kdv': kdv_tutar, 'genel': genel_toplam}
    
    word_file = word_olustur(firma_adi, proje_yeri, bina_dict, oto_dict, maliyet_dict)
    
    st.download_button(
        label="📄 Teklif Mektubunu Word Olarak İndir",
        data=word_file,
        file_name=f"Teklif_{firma_adi if firma_adi else 'Taslak'}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
else:
    st.info("Hesaplama yapmak için lütfen bina veya otopark bilgilerini giriniz.")
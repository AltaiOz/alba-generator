# ALBA Generator Pro

Profesyonel araştırma raporu ve sunum oluşturma platformu.

## Ozellikler
- 4 hazir sablon (NGS, Kamu Sagligi, Yatirimci, Politika)
- Gercek veri entegrasyonu (NGS pazari, Turkiye halk sagligi)
- Proje kaydetme/yukleme
- Geri alma (son 15 islem)
- Word ve PowerPoint disa aktarma
- GitHub sablon destegi
- Plotly grafikler

## Kurulum
pip install streamlit python-docx python-pptx plotly pandas requests openpyxl

## Calistirma
cd ~/Desktop/Projeler/ALBA_Generator
streamlit run app.py

## Klasor Yapisi
- app.py (ana uygulama)
- templates/ (JSON sablonlar)
- data/ (gercek veri dosyalari)
- saves/ (kullanici projeleri)
- uploads/ (excel yuklemeleri)

## Lisans
2026 ALBA Is Gelistirme
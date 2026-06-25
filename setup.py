#!/usr/bin/env python3
"""ALBA Generator - Kurulum Script'i
Şablonları, veri dosyalarını ve proje yapısını otomatik oluşturur.
"""
import os
import json

BASE_DIR = os.path.expanduser("~/Desktop/Projeler/ALBA_Generator")
TEMPLATE_DIR = os.path.join(BASE_DIR, "templates")
DATA_DIR = os.path.join(BASE_DIR, "data")

os.makedirs(TEMPLATE_DIR, exist_ok=True)
os.makedirs(DATA_DIR, exist_ok=True)

# ==========================================
# ŞABLON 1: NGS DİSTRİBÜTÖRLÜK
# ==========================================
template_ngs = {
    "name": "NGS Distribütörlük İş Planı",
    "description": "Yatırım Modeli SİGMA.docx tabanlı - 4 bileşenli entegre çözüm",
    "style": {
        "primary_color": "#0B2B3C",
        "secondary_color": "#0E7C7B",
        "accent_color": "#4ECDC4",
        "text_color": "#1B2730",
        "muted_color": "#6B7B82",
        "title_font": "Cambria",
        "body_font": "Calibri"
    },
    "sections": [
        {"type": "Başlık", "title": "GENETİK TANI VE NGS TEKNOLOJİLERİNDE ENTEGRE DİSTRİBÜTÖRLÜK", "content": ""},
        {"type": "Alt Başlık", "title": "Yatırım Modeli, Pazar Analizi ve Risk Değerlendirmesi", "content": ""},
        {"type": "Metin", "title": "Vizyon", "content": "Türkiye'de NGS ekosisteminin 4 temel bileşenini (kısa okuma + uzun okuma + kit/sarf + biyoinformatik) tek bir distribütörlük çatısı altında birleştirerek, kamu segmentine uçtan uca çözüm sunmak."},
        {"type": "Metin", "title": "Ürün Seti: Dört Bileşenli Çözüm", "content": "1. Kısa Okuma DNA Dizileme Cihazları (Illumina, MGI)\n2. Uzun Okuma DNA Dizileme Cihazları (Oxford Nanopore, PacBio)\n3. NGS Kitleri ve Sarf Malzemeleri (tekrarlayan gelir)\n4. Biyoinformatik Analiz Yazılımları (Sophia Genetics, QIAGEN)"},
        {"type": "Metin", "title": "Hedef Müşteri Segmentasyonu", "content": "KAMU (Yüksek Öncelik): Kamu Hastaneleri, Üniversite Hastaneleri, TÜSEB, TÜRKÖK, NIPT Ulusal Projesi\nÖZEL (Düşük Öncelik): Mevcut oyunculara yatırım yapmış, geçiş maliyeti yüksek"},
        {"type": "Metin", "title": "Küresel Pazar Bağlamı", "content": "Küresel NGS pazarı 2025-2030 arası %14,6 YBBO ile 14,9 milyar $'dan 29,5 milyar $'a genişliyor. Illumina %90+ klinik genomik pazar payına sahip, ancak MGI, Oxford Nanopore ve Roche (SBX teknolojisi ile 2026 lansmanı) baskısı artıyor."},
        {"type": "Metin", "title": "Türkiye Pazar Potansiyeli", "content": "Teorik toplam: 328M+ USD (Genetik İhaleler 70M, TÜSEB 23M, TÜRKÖK ?, NIPT 65M, Moleküler Onkoloji 170M). Yıl 1 gerçekçi gelir: 5,4-12,5M USD (%2-4 pazar penetrasyonu)."},
        {"type": "Metin", "title": "Somut Fırsat #1: TÜRKÖK", "content": "TÜRKÖK (Türkiye Kök Hücre Koordinasyon Merkezi) - 69 nakil merkezi, 355.000+ donör, NGS tabanlı HLA tipleme laboratuvarı. Teklif: HLA tiplendirmeye özel NGS panel kiti + analiz yazılımı + validasyon desteği."},
        {"type": "Metin", "title": "Somut Fırsat #2: NIPT", "content": "YOL A (Hemen): Özel sektöre NIPT kit satışı (9.000-15.000 TL/test), Yıl 1 gelir: 250K-800K USD.\nYOL B (Orta-Uzun Vade): SUT kapsamına dahil edilme savunuculuğu, üst potansiyel: 65M USD."},
        {"type": "Metin", "title": "Risk Yönetimi", "content": "Operasyonel: Aplikasyon ekibi, teknik servis, lojistik.\nFinansal: Döviz kuru, kamu ödeme gecikmeleri, stok riski.\nStratejik: Ürün portföyü seçimi, distribütör seçimi.\nPolitik: Sağlık Bakanlığı politikaları, ulusal tarama projelerinin yönü."},
        {"type": "Metin", "title": "Sonuç ve Öneriler", "content": "Doğru ürün + doğru kanal + doğru organizasyonel yapı = sürdürülebilir iş modeli. İlk 6 ayda TÜRKÖK ve NIPT somut projelere dönüştürülmeli. Teorik potansiyel (328M$) ile Yıl 1 gerçekçi gelir (5,4-12,5M$) yatırımcı sunumunda ayrı gösterilmeli."}
    ],
    "tables": {
        "fixed": [
            {
                "name": "Kuruluş Yatırımı (Tek Seferlik)",
                "columns": ["Gider Başlığı", "Tahmini Maliyet (USD)"],
                "rows": 5,
                "placeholder_rows": [
                    ["Mekânsal Altyapı", "80K – 150K"],
                    ["Distribütörlük Ücretleri", "50K – 200K"],
                    ["Yasal/Regülasyon Giderleri", "40K – 80K"],
                    ["İlk Personel İstihdamı", "60K – 100K"],
                    ["TOPLAM", "250K – 570K"]
                ]
            },
            {
                "name": "Yıllık İşletme Giderleri",
                "columns": ["Gider Başlığı", "Tahmini Maliyet (USD)"],
                "rows": 6,
                "placeholder_rows": [
                    ["Personel Maaşları", "250K – 450K"],
                    ["Ofis/Depo Kira", "30K – 60K"],
                    ["Araç + Saha Giderleri", "40K – 80K"],
                    ["Cihaz Demo/Bakım/Lisans", "60K – 150K"],
                    ["Lojistik + İhale + Danışmanlık", "70K – 150K"],
                    ["TOPLAM", "500K – 985K"]
                ]
            },
            {
                "name": "Rakip Haritası (Türkiye)",
                "columns": ["Marka", "Distribütör", "Alan"],
                "rows": 5,
                "placeholder_rows": [
                    ["Illumina", "Genera", "Kısa okuma — tıbbi genetik, kanser, NIPT"],
                    ["MGI (BGI)", "Nukleus", "Kısa okuma — fiyat odaklı"],
                    ["Oxford Nanopore", "Nukleus", "Uzun okuma — BAP, halk sağlığı, HLA"],
                    ["Roche (YENİ 2026)", "Belirsiz", "SBX teknolojisi — izlenmeli"],
                    ["PacBio", "EYS Medikal", "Uzun okuma — 2. distribütör"]
                ]
            }
        ],
        "flexible": [
            {"name": "Kullanıcı Tanımlı Tablo", "columns": ["Sütun 1", "Sütun 2", "Sütun 3"], "rows": 2}
        ]
    },
    "charts": [
        {
            "name": "Küresel NGS Pazar Büyümesi (2025-2030)",
            "type": "Çubuk",
            "x_label": "Yıllar",
            "y_label": "Milyar USD",
            "data": {
                "Yıl": ["2025", "2026", "2027", "2028", "2029", "2030"],
                "Değer": [14.94, 17.1, 19.6, 22.5, 25.7, 29.53]
            }
        },
        {
            "name": "Yıl 1 Gelir: Teorik vs Gerçekçi",
            "type": "Çubuk",
            "x_label": "Kanal",
            "y_label": "Milyon USD",
            "data": {
                "Kanal": ["Genetik İhaleler", "TÜSEB", "TÜRKÖK", "NIPT", "Mol. Onkoloji"],
                "Teorik": [70, 23, 2.5, 7.5, 170],
                "Gerçekçi": [2.8, 1.7, 0.49, 0.53, 3.4]
            }
        }
    ]
}

# ==========================================
# ŞABLON 2: KAMU SAĞLIĞI TARAMA RAPORU
# ==========================================
template_kamu = {
    "name": "Kamu Sağlığı Tarama Raporu",
    "description": "AlbaProjeCa.docx tabanlı - Mevcut durum, emsaller ve genişleme fırsatları",
    "style": {
        "primary_color": "#0B2B3C",
        "secondary_color": "#0E7C7B",
        "accent_color": "#4ECDC4",
        "text_color": "#1B2730",
        "muted_color": "#6B7B82",
        "title_font": "Cambria",
        "body_font": "Calibri"
    },
    "sections": [
        {"type": "Başlık", "title": "TÜRKİYE'DE KAMU SAĞLIĞI TARAMA PROGRAMLARI", "content": ""},
        {"type": "Alt Başlık", "title": "Mevcut Durum, Küresel Emsaller ve Genişleme Fırsatları", "content": ""},
        {"type": "Metin", "title": "Yönetici Özeti", "content": "Türkiye, dünya standartlarında kamu sağlığı tarama altyapısına sahip: yenidoğan metabolik taraması 1987'den beri, üç kanser türü için toplum tabanlı tarama 2009'dan beri, kan güvenliği (NAT dahil) onlarca yıldır, evlilik öncesi talasemi taraması zorunlu. Ancak üç kategoride belirgin boşluklar var: (A) Bilim camiasının talep ettiği genişlemeler (akciğer kanseri, genişletilmiş yenidoğan), (B) Yerel epidemiyolojiye rağmen taranmayan alanlar (hepatit B/C, geniş genetik panel), (C) NGS-tabanlı yeni nesil yaklaşımlar (WGS yenidoğan, geniş panel evlilik öncesi)."},
        {"type": "Metin", "title": "Mevcut Durum: Ulusal Kanser Tarama Programı", "content": "202 KETEM aracılığıyla 3 kanser türü: Serviks (30-65 yaş, 5 yılda HPV-DNA), Meme (40-69 yaş, 2 yılda mamografi), Kolorektal (50-70 yaş, 2 yılda gaitada gizli kan). DİKKAT: Akciğer, prostat, mide, karaciğer kanserleri ulusal taramada YOK."},
        {"type": "Metin", "title": "Mevcut Durum: Yenidoğan Tarama Programı", "content": "1987 FKU → 2006 Hipotiroidi → 2008 Biyotinidaz → 2015 Kistik Fibrozis → 2017-22 Adrenal Hiperplazi → 2022 SMA. Toplam 5 hastalık, yılda ~4.500 çocuk sağlıklı hayata kavuşuyor. Aynı topuk kanıyla 40-60 hastalık taranabilir."},
        {"type": "Metin", "title": "Küresel Emsal: Mısır '100 Milyon Sehha'", "content": "2018'de başlatıldı, 9 ayda 60M+ kişi tarandı, 4,1M+ hasta tedavi edildi (%99 kür), yeni enfeksiyon oranı 300/100K'dan 9/100K'ya düştü. WHO hepatit C eliminasyon doğrulaması alan ilk ülke. Türkiye'nin 4,25M teşhis edilmemiş hepatit B/C hastası için doğrudan uygulanabilir model."},
        {"type": "Metin", "title": "Küresel Emsal: İngiltere WGS Yenidoğan", "content": "Genomics England 'Generation Study': 100.000 yenidoğan, 500+ gen, 200+ nadir hastalık. Her 200 bebekten 1'inde tedavi edilebilir nadir hastalık. NHS 2026'da TÜM yenidoğanlara WGS sunmayı duyurdu (650M£). Türkiye 2. veya 3. uygulayıcı olabilir."},
        {"type": "Metin", "title": "Küresel Emsal: Dubai Geniş Panel Evlilik Öncesi", "content": "782 gen, 840+ otozomal resesif hastalık. 1.000 çift tarandı, %7,9 riskli bulundu. Türkiye'nin mevcut zorunlu evlilik öncesi talasemi taraması, bu modele genişletilebilir doğal platform."},
        {"type": "Metin", "title": "Öneri 1: NGS-Tabanlı Genişletilmiş Yenidoğan", "content": "Mevcut 5 hastalıktan 40-60'a çıkarma. Türkiye nadir hastalık taşıyıcılık oranı 1/16 (dünya ortalaması üzerinde). İngiltere 2026'da ulusal uygulamaya geçiyor. Aşamalı strateji: Önce tandem MS (40-60 hastalık), sonra NGS/WGS pilot (yüksek akraba evliliği illeri)."},
        {"type": "Metin", "title": "Öneri 2: Geniş Panel Evlilik Öncesi Genetik Tarama", "content": "Mevcut talasemi-odaklı taramayı Dubai modeline benzer 500-800 gen kapsamına çıkarma. Şanlıurfa (%16,9 akraba evliliği) ve Doğu/GD Anadolu'da (7 il %10 üzerinde) pilot. Kritik: Test evlilik kararından ÖNCE yapılmalı (Suudi Arabistan dersi)."},
        {"type": "Metin", "title": "Öneri 3: Ulusal Akciğer Kanseri Taraması (LDCT)", "content": "Türk Tıbbi Onkoloji Derneği resmi talebi var. Aralık 2024 maliyet-etkinlik analizi: 7.576 erken ölüm önlenebilir, 13.636 vaka erken evrede yakalanabilir. Sigara prevalansı %30,1. Hedef: 50-80 yaş, ≥20-25 paket/yıl öykü."},
        {"type": "Metin", "title": "Öneri 4: Toplum Tabanlı Hepatit B/C Taraması", "content": "Mısır modeli: mobil üniteler + sabit noktalar + 20 dakikada sonuç + 1 hafta içinde tedavi. 4,25M teşhis edilmemiş hasta. Dünya Bankası'ndan 250M$ finansman emsali var. Cumhurbaşkanlığı himayesinde yürütülürse güçlü görünürlük."},
        {"type": "Metin", "title": "Öneri 5: Farmakogenomik Test Entegrasyonu", "content": "Reçete öncesi ilaç-gen etkileşimi taraması (CYP2D6, CYP2C19). Özellikle kardiyovasküler (klopidogrel), psikiyatrik, onkoloji ilaçları. Türkiye yüksek kardiyovasküler yük (78.700+/yıl) ile öncü olabilir. Dünyada da erken aşamada — fırsat ve risk."},
        {"type": "Metin", "title": "Kamu Görünürlüğü Değerlendirmesi", "content": "Büyük ölçekli, ölçülebilir sonuçlu kampanyalar güçlü görünürlük sağlar: Mısır hepatit C (WHO altın sertifika), Avustralya serviks eliminasyonu ('dünyada ilk'), İngiltere genomik yenidoğan (bilim liderliği anlatısı). Türkiye için akciğer kanseri ve hepatit eliminasyonu çift yönlü değer taşır."},
        {"type": "Metin", "title": "Sonuç ve Sonraki Adımlar", "content": "1. ALBA için: 5 öncelikli alandan NGS/IVD uzmanlığıyla en iyi örtüşeni seç, HSGM/TÜSEB/derneklerle ön temas kur.\n2. Politika notu: Bulguları akademik derneklerin resmi talepleriyle ilişkilendir, kamu-özel ortaklık modeli öner.\n3. Bölgesel pilot: Genetik taramaları Şanlıurfa ve benzeri illerde Halk Sağlığı Müdürlükleriyle istişare et."}
    ],
    "tables": {
        "fixed": [
            {
                "name": "Ulusal Kanser Tarama Programları",
                "columns": ["Kanser Türü", "Hedef Grup", "Yöntem ve Sıklık", "Durum / Veri"],
                "rows": 3,
                "placeholder_rows": [
                    ["Serviks", "30-65 yaş kadınlar", "5 yılda bir HPV-DNA", "Yılda 2.300+ yeni tanı"],
                    ["Meme", "40-69 yaş kadınlar", "2 yılda bir mamografi", "Erken evre 5 yıllık sağkalım %97,9"],
                    ["Kolorektal", "50-70 yaş", "2 yılda gaitada gizli kan", "Tüm TSM, Aile Hekimleri, KETEM'lerde ücretsiz"]
                ]
            },
            {
                "name": "Küresel Emsaller Karşılaştırması",
                "columns": ["Ülke/Program", "Kapsam", "Sonuç", "Türkiye İçin Anlamı"],
                "rows": 4,
                "placeholder_rows": [
                    ["Mısır - 100M Sehha", "60M+ taranan", "4,1M tedavi, %99 kür", "4,25M teşhis edilmemiş hasta için model"],
                    ["İngiltere - WGS Yenidoğan", "100K yenidoğan", "Her 200'de 1 nadir hastalık", "Türkiye 2./3. uygulayıcı olabilir"],
                    ["Dubai - Evlilik Öncesi", "782 gen, 840+ hastalık", "%7,9 riskli çift", "Mevcut talasemi taraması genişletilebilir"],
                    ["Avustralya - Serviks", "HPV aşı + tarama", "2035 eliminasyon hedefi", "Katılım oranları ve kendi-örnekleme farkı"]
                ]
            },
            {
                "name": "Yerel Risk Profili",
                "columns": ["Gösterge", "Değer", "Kaynak / Not"],
                "rows": 10,
                "placeholder_rows": [
                    ["Nadir hastalık taşıyıcılık oranı", "Her 16 kişiden 1'i", "Çukurova Üniversitesi, Şubat 2026"],
                    ["FKU sıklığı", "4.000'de 1 (dünya lideri)", "Türkiye dünyada en sık"],
                    ["Akraba evliliği (ulusal)", "%3,0 (2025)", "TÜİK, düşüş trendinde"],
                    ["Akraba evliliği (Şanlıurfa)", "%16,9", "TÜİK 2025; en yüksek il"],
                    ["Obezite (15+ yaş)", "%21,8", "TÜİK 2025; kadınlarda %24,8"],
                    ["Günlük tütün kullanımı", "%30,1", "TÜİK 2025"],
                    ["Teşhis edilmemiş Hepatit B/C", "~4,25 milyon", "Viral Hepatit Kontrol Programı"],
                    ["Yıllık akciğer kanseri", "41.000 yeni tanı", "TTOD / AstraZeneca 2025"],
                    ["İskemik kalp hastalığı ölümleri", "~78.700/yıl", "TÜİK; tüm ölümlerin lideri"],
                    ["Serviks kanseri", "Yüz binde 4,5", "HSGM; yılda 2.300+ tanı"]
                ]
            },
            {
                "name": "Öncelikli Öneriler Matrisi",
                "columns": ["Öneri", "Neden Şimdi / Neden Türkiye", "Öncelik"],
                "rows": 5,
                "placeholder_rows": [
                    ["NGS-Tabanlı Genişletilmiş Yenidoğan", "1/16 taşıyıcılık oranı, İngiltere öncü", "⭐⭐⭐⭐⭐"],
                    ["Geniş Panel Evlilik Öncesi", "Şanlıurfa %16,9, mevcut altyapı var", "⭐⭐⭐⭐⭐"],
                    ["Ulusal Akciğer Kanseri (LDCT)", "TTOD talebi, %30,1 sigara, 7.576 önlenebilir ölüm", "⭐⭐⭐⭐⭐"],
                    ["Toplum Tabanlı Hepatit B/C", "4,25M hasta, Mısır modeli kanıtlanmış", "⭐⭐⭐⭐"],
                    ["Farmakogenomik Entegrasyonu", "78.700 KVH ölümü, dünyada erken aşama", "⭐⭐⭐⭐"]
                ]
            }
        ],
        "flexible": [
            {"name": "Kullanıcı Tanımlı Tablo", "columns": ["Sütun 1", "Sütun 2", "Sütun 3"], "rows": 2}
        ]
    },
    "charts": [
        {
            "name": "Öneri Öncelik Matrisi",
            "type": "Çubuk",
            "x_label": "Öneriler",
            "y_label": "Etki Skoru",
            "data": {
                "Öneri": ["NGS Yenidoğan", "Evlilik Öncesi", "Akciğer Kanseri", "Hepatit B/C", "Farmakogenomik"],
                "Etki": [9.5, 9.2, 8.8, 8.5, 7.5]
            }
        },
        {
            "name": "Türkiye Yerel Risk Göstergeleri",
            "type": "Çubuk",
            "x_label": "Gösterge",
            "y_label": "Değer",
            "data": {
                "Gösterge": ["Nadir Hastalık (1/16)", "FKU (1/4000)", "Akraba Evl. URFA (%16,9)", "Obezite (%21,8)", "Tütün (%30,1)"],
                "Değer": [6.25, 25, 16.9, 21.8, 30.1]
            }
        }
    ]
}

# ==========================================
# ŞABLON 3: YATIRIMCI SUNUMU
# ==========================================
template_yatirimci = {
    "name": "Yatırımcı Sunumu (Kısa)",
    "description": "Kısa, etkileyici, sayı odaklı - 8 slayt",
    "style": {
        "primary_color": "#0B2B3C",
        "secondary_color": "#0E7C7B",
        "accent_color": "#E8553A",
        "text_color": "#1B2730",
        "title_font": "Cambria",
        "body_font": "Calibri"
    },
    "sections": [
        {"type": "Başlık", "title": "ALBA İŞ GELİŞTİRME", "content": ""},
        {"type": "Alt Başlık", "title": "Yatırımcı Sunumu", "content": ""},
        {"type": "Metin", "title": "Problem", "content": "Türkiye'de NGS ve moleküler tanı pazarı parçalı: Her bileşeni farklı distribütör satıyor, kamu kurumları entegre çözüm alamıyor, yabancı üreticiler Türkiye pazarına girmekte zorlanıyor."},
        {"type": "Metin", "title": "Çözüm", "content": "4 bileşeni (cihaz + kit + yazılım + servis) tek çatı altında birleştiren, kamu odaklı entegre distribütörlük modeli. Danışmanlık + lojistik + % komisyon esnek gelir yapısı."},
        {"type": "Metin", "title": "Pazar Büyüklüğü", "content": "Küresel NGS: 14,9B$ (2025) → 29,5B$ (2030), %14,6 CAGR.\nTürkiye teorik: 328M+ USD.\nYıl 1 gerçekçi: 5,4-12,5M USD."},
        {"type": "Metin", "title": "İş Modeli", "content": "1. Danışmanlık & Pazar Girişi\n2. Master Distribütörlük & Lojistik\n3. Hacim Bazlı % Komisyon\n4. Stratejik İş Ortaklığı (JV)"},
        {"type": "Metin", "title": "Rekabet Avantajı", "content": "✓ Hibrit kanal (kamu + özel)\n✓ Güçlü network ve regülasyon uzmanlığı\n✓ 2 kişilik çevik ekip, yüksek etki\n✓ Entegre çözüm yaklaşımı"},
        {"type": "Metin", "title": "Finansal Projeksiyon", "content": "Kurulum: 250K-570K USD\nYıllık OPEX: 500K-985K USD\nYıl 1 Ciro: 5,4-12,5M USD\nYıl 3 Ciro: 20M+ USD\nBreak-even: 18-24 ay"},
        {"type": "Metin", "title": "Ekip", "content": "2 kişilik çekirdek ekip: Moleküler biyoloji + ticari operasyon uzmanlığı. Sektörde 15+ yıl deneyim. Güçlü network (Genera, Nukleus, Gazigen bağlantıları)."},
        {"type": "Metin", "title": "Talep", "content": "Yatırım: 2-5M USD\nKullanım: Distribütörlük hakları, ilk stok, operasyonel sermaye\nÇıkış: 5 yıl içinde stratejik satış veya IPO"}
    ],
    "tables": {
        "fixed": [
            {
                "name": "3 Yıllık Finansal Projeksiyon",
                "columns": ["Kalem", "Yıl 1", "Yıl 2", "Yıl 3"],
                "rows": 4,
                "placeholder_rows": [
                    ["Ciro (M USD)", "8.9", "15.0", "22.0"],
                    ["OPEX (M USD)", "0.9", "1.2", "1.5"],
                    ["Net Kâr (M USD)", "1.5", "3.5", "6.0"],
                    ["Kâr Marjı (%)", "17%", "23%", "27%"]
                ]
            }
        ],
        "flexible": []
    },
    "charts": [
        {
            "name": "Gelir Büyüme Eğrisi",
            "type": "Çizgi",
            "x_label": "Yıllar",
            "y_label": "Milyon USD",
            "data": {
                "Yıl": ["Yıl 1", "Yıl 2", "Yıl 3", "Yıl 4", "Yıl 5"],
                "Ciro": [8.9, 15.0, 22.0, 32.0, 45.0]
            }
        }
    ]
}

# ==========================================
# ŞABLON 4: POLİTİKA ÖNERİ NOTU
# ==========================================
template_politika = {
    "name": "Politika Öneri Notu",
    "description": "Bakanlık/SGK/Sağlık Bakanlığı'na sunulmak üzere",
    "style": {
        "primary_color": "#0B2B3C",
        "secondary_color": "#0E7C7B",
        "accent_color": "#C8932A",
        "text_color": "#1B2730",
        "title_font": "Cambria",
        "body_font": "Calibri"
    },
    "sections": [
        {"type": "Başlık", "title": "POLİTİKA ÖNERİ NOTU", "content": ""},
        {"type": "Alt Başlık", "title": "Türkiye Kamu Sağlığı Tarama Programlarının Genişletilmesi", "content": ""},
        {"type": "Metin", "title": "Mevcut Durum", "content": "Türkiye güçlü tarama altyapısına sahip: yenidoğan (5 hastalık), kanser (3 tür), kan güvenliği (NAT), evlilik öncesi talasemi. Ancak yerel epidemiyoloji ve küresel gelişmeler ışığında genişleme alanları mevcut."},
        {"type": "Metin", "title": "Kanıt Tabanı", "content": "1. Nadir hastalık taşıyıcılık oranı 1/16 (dünya ortalaması üzerinde)\n2. FKU sıklığı 4.000'de 1 (dünya lideri)\n3. Akraba evliliği Şanlıurfa'da %16,9\n4. 4,25M teşhis edilmemiş hepatit B/C hastası\n5. Yılda 41.000 akciğer kanseri, 78.700 KVH ölümü"},
        {"type": "Metin", "title": "Öneri", "content": "Beş öncelikli genişleme alanı:\n1. NGS-tabanlı genişletilmiş yenidoğan taraması (5 → 40-60 hastalık)\n2. Geniş panel evlilik öncesi genetik tarama (500-800 gen)\n3. Ulusal akciğer kanseri taraması (LDCT)\n4. Toplum tabanlı hepatit B/C taraması (Mısır modeli)\n5. Farmakogenomik test entegrasyonu (SUT kapsamı)"},
        {"type": "Metin", "title": "Maliyet-Fayda Analizi", "content": "NGS Yenidoğan: Test maliyeti 200-400 USD/çift, bir hasta çocuğun yaşam boyu maliyeti 500K-2M USD. ROI: 10-50x.\nAkciğer Kanseri: 7.576 erken ölüm önlenebilir, 13.636 vaka erken evrede yakalanabilir.\nHepatit B/C: Mısır modeli 250M$ finansmanla 60M kişi taradı, %99 kür."},
        {"type": "Metin", "title": "Uygulama Yol Haritası", "content": "Kısa Vade (0-12 ay): Akciğer kanseri LDCT pilotu, hepatit B/C toplum taraması başlangıcı.\nOrta Vade (1-3 yıl): NGS yenidoğan tandem MS genişletmesi, evlilik öncesi geniş panel pilotu (Şanlıurfa).\nUzun Vade (3-5 yıl): WGS yenidoğan ulusal uygulama, farmakogenomik SUT entegrasyonu."},
        {"type": "Metin", "title": "Sonuç", "content": "Önerilen genişlemeler hem halk sağlığı kazancı hem de uluslararası görünürlük fırsatı sunmaktadır. Kamu-özel sektör ortaklığı modeli ile finansman ve uygulama riskleri minimize edilebilir."}
    ],
    "tables": {
        "fixed": [
            {
                "name": "Maliyet-Fayda Analizi",
                "columns": ["Program", "Tahmini Maliyet", "Beklenen Fayda", "ROI"],
                "rows": 5,
                "placeholder_rows": [
                    ["NGS Yenidoğan", "120-240M USD/yıl", "Binlerce hasta çocuk önlenir", "10-50x"],
                    ["Evlilik Öncesi Geniş Panel", "50-100M USD/yıl", "Nadir hastalıklar azalır", "8-20x"],
                    ["Akciğer Kanseri LDCT", "200-400M USD/yıl", "7.576 erken ölüm önlenir", "5-15x"],
                    ["Hepatit B/C Taraması", "250-500M USD", "4,25M hasta tedavi", "WHO prestiji"],
                    ["Farmakogenomik", "100-200M USD/yıl", "Yan etkiler azalır", "3-8x"]
                ]
            }
        ],
        "flexible": []
    },
    "charts": [
        {
            "name": "Maliyet-Fayda Karşılaştırması",
            "type": "Çubuk",
            "x_label": "Programlar",
            "y_label": "ROI Kat",
            "data": {
                "Program": ["NGS Yenidoğan", "Evlilik Öncesi", "Akciğer Kanseri", "Hepatit B/C", "Farmakogenomik"],
                "ROI": [30, 14, 10, 8, 5]
            }
        }
    ]
}

# ==========================================
# VERİ DOSYALARI
# ==========================================
data_ngs = {
    "global_market": {
        "2025": 14.94, "2026": 17.1, "2027": 19.6, "2028": 22.5, "2029": 25.7, "2030": 29.53,
        "cagr": 14.6,
        "source": "MarketsandMarkets 2026"
    },
    "turkey_market": {
        "theoretical_total_usd": 328000000,
        "year1_realistic_usd": {"low": 5400000, "high": 12500000},
        "breakdown": {
            "genetik_ihaletler": 70000000,
            "tuseb": 23000000,
            "turkok": 2500000,
            "nipt_ozel": 7500000,
            "molekuler_onkoloji": 170000000
        }
    },
    "competitors": [
        {"brand": "Illumina", "distributor": "Genera", "area": "Kısa okuma — tıbbi genetik, kanser, NIPT", "market_share": ">90%"},
        {"brand": "MGI (BGI)", "distributor": "Nukleus", "area": "Kısa okuma — fiyat odaklı", "market_share": "Büyüyen"},
        {"brand": "Oxford Nanopore", "distributor": "Nukleus", "area": "Uzun okuma — BAP, halk sağlığı, HLA", "market_share": "Lider uzun okuma"},
        {"brand": "Roche", "distributor": "Belirsiz", "area": "SBX teknolojisi — 2026 lansmanı", "market_share": "Yeni giriş"},
        {"brand": "PacBio", "distributor": "EYS Medikal", "area": "Uzun okuma — 2. distribütör", "market_share": "Niş"}
    ],
    "setup_costs_usd": {
        "mekansal_altyapi": [80000, 150000],
        "distributorluk_ucretleri": [50000, 200000],
        "yasal_regulasyon": [40000, 80000],
        "ilk_personel": [60000, 100000],
        "kurumsal_kimlik": [20000, 40000],
        "toplam": [250000, 570000]
    },
    "annual_opex_usd": {
        "personel": [250000, 450000],
        "ofis_depo": [30000, 60000],
        "arac_saha": [40000, 80000],
        "cihaz_demo_bakim": [60000, 150000],
        "lojistik_ihale": [70000, 150000],
        "pazarlama": [40000, 80000],
        "toplam": [500000, 985000]
    }
}

data_public_health = {
    "local_risk_profile": [
        {"indicator": "Nadir hastalık taşıyıcılık oranı", "value": "Her 16 kişiden 1'i", "source": "Çukurova Üniversitesi, Şubat 2026"},
        {"indicator": "FKU sıklığı", "value": "4.000'de 1 (dünya lideri)", "source": "Türkiye dünyada en sık"},
        {"indicator": "Akraba evliliği (ulusal)", "value": "%3,0 (2025)", "source": "TÜİK, düşüş trendinde"},
        {"indicator": "Akraba evliliği (Şanlıurfa)", "value": "%16,9", "source": "TÜİK 2025; en yüksek il"},
        {"indicator": "Obezite (15+ yaş)", "value": "%21,8", "source": "TÜİK 2025; kadınlarda %24,8"},
        {"indicator": "Günlük tütün kullanımı", "value": "%30,1", "source": "TÜİK 2025"},
        {"indicator": "Teşhis edilmemiş Hepatit B/C", "value": "~4,25 milyon", "source": "Viral Hepatit Kontrol Programı"},
        {"indicator": "Yıllık akciğer kanseri", "value": "41.000 yeni tanı", "source": "TTOD / AstraZeneca 2025"},
        {"indicator": "Akciğer kanseri ekonomik yük", "value": "129 milyar TL/yıl", "source": "Aynı rapor"},
        {"indicator": "İskemik kalp hastalığı ölümleri", "value": "~78.700/yıl", "source": "TÜİK; tüm ölümlerin lideri"},
        {"indicator": "Serviks kanseri", "value": "Yüz binde 4,5", "source": "HSGM; yılda 2.300+ tanı"}
    ],
    "global_benchmarks": [
        {"country": "Mısır", "program": "100 Milyon Sehha", "scope": "60M+ taranan", "result": "4,1M tedavi, %99 kür", "relevance": "4,25M hasta için model"},
        {"country": "İngiltere", "program": "WGS Yenidoğan", "scope": "100K yenidoğan", "result": "Her 200'de 1 nadir hastalık", "relevance": "Türkiye 2./3. uygulayıcı"},
        {"country": "Dubai", "program": "Evlilik Öncesi", "scope": "782 gen, 840+ hastalık", "result": "%7,9 riskli çift", "relevance": "Mevcut talasemi genişletilebilir"},
        {"country": "Avustralya", "program": "Serviks Eliminasyonu", "scope": "HPV aşı + tarama", "result": "2035 eliminasyon hedefi", "relevance": "Katılım ve kendi-örnekleme farkı"},
        {"country": "ABD", "program": "Akciğer Kanseri (USPSTF)", "scope": "50-80 yaş, LDCT", "result": "NELSON/NLST kanıtı", "relevance": "TTOD resmi talebi"}
    ],
    "recommendations": [
        {"name": "NGS-Tabanlı Genişletilmiş Yenidoğan", "priority": 5, "impact": 9.5, "rationale": "1/16 taşıyıcılık, İngiltere öncü"},
        {"name": "Geniş Panel Evlilik Öncesi", "priority": 5, "impact": 9.2, "rationale": "Şanlıurfa %16,9, mevcut altyapı"},
        {"name": "Ulusal Akciğer Kanseri (LDCT)", "priority": 5, "impact": 8.8, "rationale": "TTOD talebi, 7.576 önlenebilir ölüm"},
        {"name": "Toplum Tabanlı Hepatit B/C", "priority": 4, "impact": 8.5, "rationale": "4,25M hasta, Mısır modeli"},
        {"name": "Farmakogenomik Entegrasyonu", "priority": 4, "impact": 7.5, "rationale": "78.700 KVH ölümü, dünyada erken"}
    ]
}

# ==========================================
# DOSYALARI YAZ
# ==========================================
def write_json(filepath, data):
    with open(filepath, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"✅ {filepath}")

print("\n🎨 Şablonlar oluşturuluyor...")
write_json(os.path.join(TEMPLATE_DIR, "template_ngs_distributorluk.json"), template_ngs)
write_json(os.path.join(TEMPLATE_DIR, "template_kamu_sagligi.json"), template_kamu)
write_json(os.path.join(TEMPLATE_DIR, "template_yatirimci_sunumu.json"), template_yatirimci)
write_json(os.path.join(TEMPLATE_DIR, "template_politika_notu.json"), template_politika)

print("\n📊 Veri dosyaları oluşturuluyor...")
write_json(os.path.join(DATA_DIR, "ngs_market.json"), data_ngs)
write_json(os.path.join(DATA_DIR, "public_health_tr.json"), data_public_health)

print("\n📄 .gitignore oluşturuluyor...")
gitignore_content = """# ALBA Generator - Git Ignore
saves/
uploads/
__pycache__/
*.pyc
.DS_Store
"""
with open(os.path.join(BASE_DIR, ".gitignore"), 'w') as f:
    f.write(gitignore_content)
print(f"✅ {os.path.join(BASE_DIR, '.gitignore')}")

print("\n📖 README.md oluşturuluyor...")
print("\n📖 README.md oluşturuluyor...")
readme_lines = [
    "# ALBA Generator Pro",
    "",
    "Profesyonel araştırma raporu ve sunum oluşturma platformu.",
    "",
    "## Ozellikler",
    "- 4 hazir sablon (NGS, Kamu Sagligi, Yatirimci, Politika)",
    "- Gercek veri entegrasyonu (NGS pazari, Turkiye halk sagligi)",
    "- Proje kaydetme/yukleme",
    "- Geri alma (son 15 islem)",
    "- Word ve PowerPoint disa aktarma",
    "- GitHub sablon destegi",
    "- Plotly grafikler",
    "",
    "## Kurulum",
    "pip install streamlit python-docx python-pptx plotly pandas requests openpyxl",
    "",
    "## Calistirma",
    "cd ~/Desktop/Projeler/ALBA_Generator",
    "streamlit run app.py",
    "",
    "## Klasor Yapisi",
    "- app.py (ana uygulama)",
    "- templates/ (JSON sablonlar)",
    "- data/ (gercek veri dosyalari)",
    "- saves/ (kullanici projeleri)",
    "- uploads/ (excel yuklemeleri)",
    "",
    "## Lisans",
    "2026 ALBA Is Gelistirme",
]
readme_content = "\n".join(readme_lines)
with open(os.path.join(BASE_DIR, "README.md"), "w", encoding="utf-8") as f:
    f.write(readme_content)
print(f"✅ {os.path.join(BASE_DIR, 'README.md')}")
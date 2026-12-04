import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime
import io
import os
import json
import urllib.parse
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import feedparser
import pydeck as pdk
import plotly.graph_objects as go

# ReportLab (PDF Engine)
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable, Image as RLImage
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

# OpenPyXL (Excel)
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# Özel Mühendislik Hesap Motorları (eng_modules.py & eng_advanced.py)
from eng_modules import (
    compute_gz_curve_and_is_code,
    simulate_compartment_flooding,
    compute_fsa_cost_benefit_analysis,
    smart_match_design_notes,
    parse_dxf_to_3d_plotly
)
from eng_advanced import (
    EXTRA_RSS_FEEDS,
    get_expanded_casualty_records,
    compute_imo_weather_criterion,
    simulate_alternative_fuel_dispersion,
    compute_fire_load_and_evacuation,
    get_class_society_rules,
    compute_custom_fsa_analysis,
    generate_equipped_midship_dxf,
    build_engineering_approval_pdf
)

LIVE_DATA_FILE = "live_accidents.json"
COPYRIGHT_OWNER = "Hümeyra Naz Tanlık"

# ==========================================
# YERLEŞİK ÇİFT DİLLİ SÖZLÜK (TR -> EN)
# ==========================================
EN_DICT = {
    "Tüm Hakları Saklıdır.": "All Rights Reserved.",
    "🗄️ Canlı Kaza Veri Bankası": "🗄️ Live Casualty Database",
    "🌐 Resmi Kurum & Kaza Akışlarını Otomatik Çek": "🌐 Auto-Sync Official Agency & Casualty Feeds",
    "🔄 Veri Bankalarını Şimdi Güncelle": "🔄 Refresh Databases Now",
    "📂 Harici Veri Seti Yükle": "📂 Upload External Dataset",
    "CSV veya Excel (.xlsx) Dosyası Seçin": "Select CSV or Excel (.xlsx) File",
    "📥 Örnek Veri Şablonunu İndir (CSV)": "📥 Download Sample Template (CSV)",
    "📚 Bağlı Resmi Veri Kaynakları": "📚 Connected Official Data Sources",
    "UK MAIB, IMO GISIS, EMSA EMCIP ve NTSB kaynaklarından güncel kaza kayıtları çekiliyor...": "Syncing latest casualty reports from UK MAIB, IMO GISIS, EMSA EMCIP & NTSB...",
    "canlı kayıt senkronize edildi.": "live records synced.",
    "harici kayıt veri tabanına eklendi.": "external records added to database.",
    "Gemi Kaza Analitiği & Karar Destek Platformu": "Maritime Casualty Analytics & Decision-Support Platform",
    "Aktif Veri Tabanı": "Active Database",
    "CAD Kütüphanesi": "CAD Library",
    "Tam Hidrostatik ΔGMT, GZ Eğrisi & Dinamik FMEA Aktif": "Full Hydrostatic ΔGMT, GZ Curve & Dynamic FMEA Active",
    "ℹ️ Proje Hakkında, Teknik Metodoloji & Geliştirme Yol Haritası": "ℹ️ About the Project, Technical Methodology & Development Roadmap",
    "⚡ Hızlı Başlangıç: Hazır Mühendislik Vaka Senaryosu Yükle": "⚡ Quick Start: Load Benchmark Engineering Case Study",
    "Özel Tasarım (Serbest Giriş)": "Custom Design (Manual Input)",
    "Vaka 1: 34m Hibrit Süperyat (M/Y Boreas 34)": "Case 1: 34m Hybrid Superyacht (M/Y Boreas 34)",
    "Vaka 2: 130m Feeder Konteyner (Vancouver–Sydney)": "Case 2: 130m Feeder Container (Vancouver–Sydney)",
    "Vaka 3: 145m Kimyasal Tanker (Kızıldeniz Geçişi)": "Case 3: 145m Chemical Tanker (Red Sea Transit)",
    "1. Gemi, Klas ve Tasarım Parametreleri": "1. Vessel, Classification & Design Parameters",
    "Gemi / Proje Adı": "Vessel / Project Name",
    "Deniz Aracı Ana Kategorisi": "Main Vessel Category",
    "Deniz Aracı Kategorisini Yazın": "Enter Custom Vessel Category",
    "Tam Boy (LOA) [Metre]": "Length Overall (LOA) [m]",
    "Genişlik (Beam) [Metre]": "Breadth / Beam (B) [m]",
    "Su Çekimi (Draft) [Metre]": "Design Draft (T) [m]",
    "Deplasman [Ton]": "Displacement [Tonnes]",
    "Groston (GT)": "Gross Tonnage (GT)",
    "Klas Kuruluşu (İsteğe Bağlı)": "Classification Society (Optional)",
    "Klas Kuruluşu Adını Yazın": "Enter Classification Society Name",
    "Sevk / Yakıt Tipi": "Propulsion / Fuel Architecture",
    "Sevk / Yakıt Tipini Yazın": "Enter Custom Propulsion / Fuel Type",
    "Operasyon / Seyir Bölgesi": "Operational / Navigation Area",
    "Operasyon Bölgesini Yazın": "Enter Custom Operational Area",
    "Diğer (Manuel Giriş)": "Other (Manual Entry)",
    "Seçilmedi (Belirtilmedi)": "Not Selected (Unspecified)",
    "Yat & Süperyat / Megayat": "Yacht & Superyacht / Megayacht",
    "Yelkenli Yat & Katamaran": "Sailing Yacht & Catamaran",
    "Konteyner Gemisi (Feeder / Ultra Large)": "Container Ship (Feeder / Ultra Large)",
    "Petrol / Kimyasal Tanker": "Oil / Chemical Tanker",
    "LNG / LPG Gaz Tankeri": "LNG / LPG Gas Carrier",
    "Dökme Yük Gemisi (Bulk Carrier)": "Bulk Carrier",
    "Genel Kargo / Çok Amaçlı Gemi (MPV)": "General Cargo / Multi-Purpose Vessel (MPV)",
    "Ro-Ro / Araba Taşıyıcı (PCTC)": "Ro-Ro / Pure Car Truck Carrier (PCTC)",
    "Kruvaziyer / Yolcu Gemisi & Feribot": "Cruise / Passenger Ship & Ferry",
    "Offshore Destek Gemisi (OSV / PSV / AHTS)": "Offshore Support Vessel (OSV / PSV / AHTS)",
    "Römorkör & Liman Hizmet Gemisi (Tug)": "Tug & Harbor Service Vessel",
    "Balıkçı & Araştırma Gemisi": "Fishing & Research Vessel",
    "Askeri & Sahil Güvenlik Gemisi": "Naval & Coast Guard Vessel",
    "Otonom / İnsansız Deniz Aracı (USV)": "Unmanned Surface Vehicle (USV)",
    "Hibrit / Dizel-Elektrik (Hybrid / Diesel-Electric)": "Hybrid / Diesel-Electric",
    "Çift Dizel (Twin Diesel High/Medium-Speed)": "Twin Diesel (High/Medium-Speed)",
    "Ağır Devirli Dizel (2-Zamanlı Ana Makine)": "Slow Speed Diesel (2-Stroke Main Engine)",
    "Tam Elektrikli / Lityum Batarya": "Full Electric / Lithium Battery",
    "LNG Çift Yakıtlı (Dual-Fuel)": "LNG Dual-Fuel",
    "Metanol Çift Yakıtlı (Dual-Fuel)": "Methanol Dual-Fuel",
    "Amonyak / Hidrojen Yakıt Hücresi": "Ammonia / Hydrogen Fuel Cell",
    "Azimuth Thruster / Pod Sevk Sistemi": "Azimuth Thruster / Pod Propulsion",
    "Su Jeti (Waterjet) Sevk Sistemi": "Waterjet Propulsion",
    "Açık Deniz / Okyanus (Unrestricted)": "Open Sea / Ocean-Going (Unrestricted)",
    "Akdeniz / Ege Kıyıları (Coastal)": "Mediterranean / Aegean Coastal",
    "Kuzey Denizi & Baltık (ECA Bölgesi)": "North Sea & Baltic (ECA Zone)",
    "Kızıldeniz & Babülmendep Boğazı (Çatışma Riski)": "Red Sea & Bab-el-Mandeb Strait (Conflict Risk)",
    "Karadeniz & Azak Denizi (Savaş/Mayın Riski)": "Black Sea & Sea of Azov (War/Mine Risk)",
    "Hürmüz Boğazı & Basra Körfezi (Yüksek Risk)": "Strait of Hormuz & Persian Gulf (High Risk)",
    "Gine Körfezi & Malakka Boğazı (Deniz Haydutluğu)": "Gulf of Guinea & Strait of Malacca (Piracy Risk)",
    "Arktik / Buzul Suları (Polar Code)": "Arctic / Ice Waters (Polar Code)",
    "İç Sular / Liman & Boğaz Geçişleri": "Inland Waters / Port & Strait Transit",
    "Blok Katsayısı (CB)": "Block Coefficient (CB)",
    "Boy / En (L/B)": "Length / Beam (L/B)",
    "En / Su Çekimi (B/T)": "Beam / Draft (B/T)",
    "SOLAS Durumu": "SOLAS Status",
    "ZORUNLU (>=500 GT)": "MANDATORY (>=500 GT)",
    "Ulusal / Yat Kodu": "National / Yacht Code",
    "📜 Uluslararası Mevzuat & Kural Eşik Kontrol Listesi (SOLAS / MARPOL / ICLL / IS Code)": "📜 International Statutory & Regulatory Threshold Matrix (SOLAS / MARPOL / ICLL / IS Code)",
    "🧠 Akıllı Tasarım Notu & Kök Neden Eşleştirici (NLP Analizi)": "🧠 Smart Design Brief & Root Cause Matcher (NLP Forensics)",
    "2. Eşleşen Emsal Kaza Kayıtları": "2. Matched Precedent Casualty Records",
    "Kök Neden": "Root Cause",
    "Kritik Bölge": "Critical Zone",
    "Şiddet": "Severity",
    "Yüksek": "High",
    "Kritik": "Critical",
    "Orta": "Medium",
    "Düşük - Orta": "Low - Medium",
    "Orta - Yüksek": "Medium - High",
    "3. Dinamik FMEA Karar Destek, Stabilite Bütçesi, GZ Eğrisi & IMO FSA Maliyet Analizi": "3. Dynamic FMEA Decision Support, Stability Budget, GZ Curve & IMO FSA Cost-Benefit",
    "Kritik Arıza Modu": "Critical Failure Mode",
    "Kazanımlar & Klas Uyumu:": "Engineering Gains & Class Compliance:",
    "Tasarım Riskleri & Maliyet:": "Design Trade-offs & Cost Risks:",
    "Dinamik Risk Düşüşü": "Dynamic Risk Reduction",
    "İlgili klas kural setine göre plan onayı gerektirir.": "Requires plan approval under the selected classification society rules.",
    "Tam Hidrostatik Stabilite Bütçesi": "Full Hydrostatic Stability Budget",
    "Toplam Ek Ağırlık": "Total Added Weight",
    "Yüzme Merkezi (ΔKB)": "Center of Buoyancy (ΔKB)",
    "Metasantr Yarıçapı (ΔBMT)": "Metacentric Radius (ΔBMT)",
    "Ağırlık Merkezi (ΔKG)": "Center of Gravity (ΔKG)",
    "Net Enine GM (ΔGMT)": "Net Transverse GM (ΔGMT)",
    "4. Canlı FMEA Donanımlı 3D Ön Dizayn Modeli & Küresel Kaza Haritaları": "4. Live FMEA-Equipped 3D Preliminary Hull & Global Casualty Maps",
    "🚢 3D Parametrik Ön Dizayn & Canlı FMEA Donanımları": "🚢 3D Parametric Hull & Live FMEA Retrofits",
    "📍 Emsal Kaza Koordinat Haritası": "📍 Precedent Casualty Coordinates Map",
    "🔥 Genel Kaza Yoğunluk Dünya Haritası": "🔥 Global Casualty Density Heatmap",
    "Mühendislik Notu: Bu 3D model ön dizayn yerleşim doğrulaması içindir; detaylı endaze yüzeyleri için 5. bölümdeki Maxsurf/Rhino/DXF modelleri kullanılmalıdır.": "Engineering Note: This 3D model is intended for preliminary design spatial verification; refer to Maxsurf/Rhino/DXF models in Section 5 for detailed lines plans.",
    "5. AutoCAD (.DXF/.DWG) / Rhino / Maxsurf Çizim Kütüphanesi & Canlı DXF Görüntüleyici": "5. AutoCAD (.DXF/.DWG) / Rhino / Maxsurf Drawing Library & Live DXF Viewer",
    "Aktif Senaryo İçin Önerilen Referans CAD Çizimleri:": "Recommended Reference CAD Drawings for Active Scenario:",
    "📐 Mevcut Çizim Kütüphanesi & Öneriler": "📐 Existing Drawing Library & Recommendations",
    "🔍 Canlı AutoCAD (.DXF) En Kesit / Model Görüntüleyici": "🔍 Live AutoCAD (.DXF) Section / Model Viewer",
    "⬆️ Yeni CAD / Model Dosyası Yükle": "⬆️ Upload New CAD / Hull Model File",
    "Yazılıma Göre Filtrele": "Filter by Software",
    "CAD Dosyası Seçin (.dwg, .dxf, .3dm, .msd, .step)": "Select CAD File (.dwg, .dxf, .3dm, .msd, .step)",
    "Tasarım Yazılımı": "Design Software",
    "Tasarım Kategorisi": "Design Category",
    "Uygun Gemi Tipi": "Applicable Vessel Type",
    "Hazırlayan Mühendis / Kurum": "Author / Engineer Name",
    "Adınızı veya kurumunuzu yazın...": "Enter your name or organization...",
    "Teknik Açıklama & Kural Uyumu": "Technical Description & Rule Compliance",
    "Kütüphaneye Ekle": "Add to Library",
    "Lütfen 'Hazırlayan Mühendis / Kurum' alanını doldurun.": "Please enter the 'Author / Engineer Name' field.",
    "Kullanıcı tarafından eklenen mühendislik çizimi.": "User-contributed engineering drawing.",
    "başarıyla CAD kütüphanesine eklendi!": "successfully added to the CAD library!",
    "7. Detaylı Mühendislik Rapor Çıktıları (PDF & Excel)": "7. Detailed Engineering Report Exports (PDF & Excel)",
    "📄 Detaylı Mühendislik & Hidrostatik Raporunu İndir (PDF)": "📄 Download Detailed Engineering & Hydrostatic Report (PDF)",
    "📊 FMEA, Mevzuat ve Kaza Veri Tablosunu İndir (Excel)": "📊 Download FMEA, Statutory & Casualty Workbook (Excel)",
    # 3D ve Grafik Terimleri
    "Tekne Gövdesi (Sancak)": "Hull (Starboard)",
    "Tekne Gövdesi (İskele)": "Hull (Port)",
    "Ana Güverte": "Main Deck",
    "Kıç Ayna (Transom)": "Transom",
    "Su Hattı": "Waterline",
    "Boy": "Length",
    "Genişlik": "Beam",
    "Yükseklik": "Height",
    "İlk": "Init",
    "Son": "Final",
    "Şiddet (Severity)": "Severity (S)",
    "Olasılık (Probability)": "Probability (P)",
    "5x5 Dinamik FMEA Risk Matrisi (Önlem Öncesi -> Sonrası)": "5x5 Dynamic FMEA Risk Matrix (Initial -> Mitigated)",
    "3D Parametrik Ön Dizayn & Canlı FMEA Donanımları": "3D Preliminary Hull & Live FMEA Installations",
    "Yolcu Güverteleri": "Passenger Decks",
    "Kıç Üst Yapı & Köprüüstü": "Aft Superstructure & Bridge",
    "Kaptan Köşkü": "Wheelhouse",
    "Üst Yapı (Saloon)": "Superstructure (Saloon)",
    "Flybridge / Köprüüstü": "Flybridge / Bridge",
    "Makine Dairesi (Risk Zonu)": "Engine Room (Risk Zone)",
    "Kargo Tankları / Ambar": "Cargo Tanks / Holds",
    "Yolcu Tahliye Zonu": "Passenger Evacuation Zone",
    "Batarya & Yakıt Zonu": "Battery & Fuel Zone",
    "Çatışma Perdesi & Baş Pik": "Collision Bulkhead & Forepeak",
    "[FMEA] Dikey Acil Kaçış Bacası": "[FMEA] Vertical Escape Trunk",
    "[FMEA] Çift Cidarlı Yakıt Boru Hattı": "[FMEA] Double-Walled Fuel Piping",
    "[FMEA] Otomatik Su Sisi Sistemi": "[FMEA] Water Mist System",
    "[FMEA] A-60 Batarya Odası & HF Gaz Bacası": "[FMEA] A-60 Battery Room & HF Exhaust",
    "[FMEA] Zırhlı Citadel Güvenli Odası": "[FMEA] Armored Citadel Safe Room",
    "[FMEA] Anti-Heeling Balast (İskele)": "[FMEA] Anti-Heeling Tank (Port)",
    "[FMEA] Anti-Heeling Balast (Sancak)": "[FMEA] Anti-Heeling Tank (Stbd)",
    "[FMEA] Bölünmüş Bara & UPS Odası": "[FMEA] Split-Bus & UPS Room",
    # Mevzuat Tablosu
    "Mevzuat / Kod": "Convention / Code",
    "Durum": "Status",
    "Eşik Kriteri": "Threshold Criterion",
    "Tasarım Gereksinimi": "Design Requirement",
    "SOLAS (Denizde Can Emniyeti Sözleşmesi)": "SOLAS (Safety of Life at Sea)",
    "ZORUNLU": "MANDATORY",
    "Muaf / Ulusal Kod": "Exempt / National Code",
    "500 GT ve üzeri uluslararası sefer": "500 GT and above on international voyages",
    "Bölüm II-2 Yangın Bölmeleri, Çift Cidarlı Yakıt Hattı, İki Bağımsız Kaçış Rotası, GMDSS.": "Chapter II-2 Fire Divisions, Double-Walled Fuel Piping, Two Independent Escape Routes, GMDSS.",
    "MARPOL Annex I & VI (Çevre & Emisyon)": "MARPOL Annex I & VI (Pollution & Emissions)",
    "Kısmi (Sintine Tankı)": "Partial (Bilge Holding Tank)",
    "400 GT ve üzeri tüm gemiler": "All vessels of 400 GT and above",
    "15 ppm Sintine Separatörü (OWS), Çamur Tankı ve NOx/SOx Emisyon Sertifikasyonu (EIAPP).": "15 ppm Oily Water Separator (OWS), Sludge Tank, and NOx/SOx Emission Certification (EIAPP).",
    "ICLL 1966 (Uluslararası Yükleme Sınırı)": "ICLL 1966 (International Load Line)",
    "Muaf (24m altı)": "Exempt (<24m LOA)",
    "Tam Boy (LOA) 24 metre ve üzeri": "Length Overall (LOA) 24 meters and above",
    "Fribord hesabı, su geçirmez mezarnalar, lumbuz ve hava firar borusu yükseklikleri.": "Freeboard assignment, watertight coamings, side scuttles, and air pipe heights.",
    "IMO IS Code (2008 Intact Stability)": "IMO IS Code (2008 Intact Stability)",
    "Tavsiye Edilen": "Recommended",
    "LOA >= 24m ticari ve yolcu gemileri": "Commercial & passenger vessels LOA >= 24m",
    "Minimum GM >= 0.15m, GZ doğrultucu moment eğrisi alanı ve şiddetli rüzgar/yalpa kriteri.": "Minimum GM >= 0.15m, righting lever (GZ) curve area, and severe wind/rolling criterion.",
    "REG Yacht Code (LY3 / Büyük Yat Kodu)": "REG Yacht Code (LY3 / Large Yacht Code)",
    "ZORUNLU (Ticari Yat)": "MANDATORY (Commercial Yacht)",
    "24m <= LOA ve 3000 GT altı ticari yatlar": "Commercial yachts 24m <= LOA < 3000 GT",
    "Yapısal yangın koruması, kurtarma botu mataforası ve helikopter güvertesi kuralları.": "Structural fire protection, rescue boat davit arrangements, and helideck rules.",
    "IMO IGF Code (Düşük Parlama Noktalı Yakıtlar)": "IMO IGF Code (Low-Flashpoint Fuels)",
    "LNG, Metanol, Amonyak veya Hidrojen yakıt": "LNG, Methanol, Ammonia, or Hydrogen fuel",
    "Çift cidarlı gaz boruları, tehlikeli bölge (Ex-proof) sınıflandırması ve ESD acil kapatma valfleri.": "Double-walled gas piping, hazardous zone (Ex-proof) classification, and ESD valves.",
    # FMEA Kök Nedenler & Çözümler
    "Yüksek basınçlı yakıt borusu yırtılması ve sıcak egzoz manifoldu teması": "High-pressure fuel pipe rupture and hot exhaust manifold contact",
    "Çift Cidarlı (Double-Walled) Yakıt Borulama + Sürekli Basınç Takibi": "Double-Walled Fuel Piping + Continuous Leakage Pressure Monitoring",
    "Sızıntıyı dış zırhta hapsederek sıcak yüzey temasını engeller.": "Contains fuel spray within the outer sheath, preventing hot surface contact.",
    "SOLAS II-2 Reg. 4.2.2.5.2 ve klas kurallarına tam uyum sağlar.": "Achieves full compliance with SOLAS II-2 Reg. 4.2.2.5.2 and class rules.",
    "Boru donatım maliyetinde %35-40 artış.": "35–40% increase in piping outfitting cost.",
    "A-60 Egzoz Termal İzolasyon Ceketi + Otomatik Su Sisi (Water Mist)": "A-60 Exhaust Thermal Insulation Jacket + Automatic Water Mist System",
    "Düşük ilk yatırım maliyeti.": "Low initial capital expenditure (CAPEX).",
    "Mevcut hatlara kolay montaj.": "Easy retrofit installation on existing lines.",
    "İzolasyonun yağlanması durumunda ikincil yangın riski.": "Secondary fire risk if insulation becomes oil-soaked.",
    "Tek kaçış rotasının yangınla kapanması / Dikey kaçış şaftı eksikliği": "Single escape route blocked by fire / Lack of vertical escape trunk",
    "Bağımsız Dikey Kaçış Bacası (Escape Trunk 600x600 mm) + Çelik Merdiven": "Independent Vertical Escape Trunk (600x600 mm) + Steel Ladder",
    "Açık havaya kesintisiz tahliye sağlar.": "Provides uninterrupted evacuation directly to open deck.",
    "Personel ölüm riskini sıfırlar.": "Eliminates crew entrapment fatality risk.",
    "Üst güvertede 600x600 mm yer kaybı.": "600x600 mm footprint loss on main deck.",
    "Lityum-iyon batarya hücresi aşırı ısınması ve zehirli gaz tahliye yetersizliği": "Lithium-ion battery cell thermal runaway and inadequate toxic gas venting",
    "A-60 İzolasyonlu Bağımsız Oda + Doğrudan Güverteye Açılan HF Gaz Tahliye Bacası": "A-60 Insulated Dedicated Room + Direct-to-Deck HF Gas Exhaust Trunk",
    "Hidrojen Florür gazını yaşam mahalline girmeden tahliye eder.": "Vents Hydrogen Fluoride (HF) gas directly overboard without entering accommodation.",
    "Klas Battery Safety notasyonunu yükseltir.": "Upgrades Classification Society 'Battery Safety' notation.",
    "Ayrı kompartıman ve paslanmaz çelik baca maliyeti.": "Additional compartment space and stainless steel exhaust duct cost.",
    "İnert gaz (IGS) sistem basınç kaybı ve hidrokarbon buharı statik kıvılcımı": "Inert Gas System (IGS) pressure loss and hydrocarbon vapor static spark",
    "Yedekli P/V Valf + Otomatik O2 İzleme ve Azot (N2) Destek Ünitesi": "Redundant P/V Valve + Automatic O2 Monitoring & Nitrogen (N2) Backup Unit",
    "Tank içi oksijen seviyesini %5 altında sabit tutar.": "Maintains cargo tank oxygen concentration strictly below 5%.",
    "SOLAS II-2 Reg. 4.5.5 uyumluluğu.": "Full SOLAS II-2 Reg. 4.5.5 compliance.",
    "Ek N2 jeneratör dairesi hacim ihtiyacı.": "Requires additional volume for N2 generator room.",
    "Çatışma bölgesi seyri ve yetersiz su geçirmez bölmeleme / Citadel koruması": "Conflict zone transit and insufficient watertight subdivision / Citadel protection",
    "Zırhlı Citadel Güvenli Odası + Çift Cidar (Double Hull) Su Geçirmez Bölmeleme": "Armored Citadel Safe Room + Double-Hull Watertight Subdivision",
    "Dış mühimmat/çatışma hasarında batmazlık ve mürettebat güvenliği sağlar.": "Ensures survivability and crew protection against external ordnance/collision damage.",
    "Deplasman artışı ve kargo hacminde %3 azalma.": "Increased lightweight displacement and ~3% cargo volume reduction.",
    "Yetersiz GM (Metasantr Yüksekliği) ve yüksek konteyner istif ağırlık merkezi": "Insufficient GM (Metacentric Height) and high container stack center of gravity",
    "Otomatik Anti-Heeling Balast Sistemi + Yükleme Bilgisayarı (Parametrik Yalpa Modülü)": "Automatic Anti-Heeling Ballast System + Loading Computer (Parametric Roll Module)",
    "GM değerini gerçek zamanlı izler ve parametrik rezonansı sönümler.": "Monitors GM in real time and dampens parametric rolling resonance.",
    "Çift dip balast pompalarında ek enerji tüketimi.": "Additional electrical power demand for double-bottom ballast pumps.",
    "Ana elektrik dağıtım barasında kesici açması ve acil durum jeneratörü gecikmesi": "Main switchboard busbar trip and emergency generator start delay",
    "Bölünmüş Bara (Split-Bus) Mimarisi + Kesintisiz UPS/Batarya Yedekli Dümen Beslemesi": "Split-Bus Architecture + Uninterruptible UPS/Battery Steering Gear Supply",
    "Tek bara arızasında tam karartmayı (Blackout) önler, dümen kontrolünü korur.": "Prevents total blackout upon single-bus fault and preserves steering control.",
    "Ek bara kuplaj kesicisi ve UPS pano hacmi.": "Requires additional bus-tie breaker and UPS switchboard space.",
    # CAD Tablosu
    "dosya_adi": "file_name",
    "yazilim": "software",
    "kategori": "category",
    "gemi_tipi": "vessel_type",
    "aciklama": "description",
    "yazar": "author",
    "Makine & Boru Donatım": "Machinery & Piping Outfitting",
    "Tüm Gemiler & Yatlar": "All Vessels & Yachts",
    "SOLAS II-2 uyumlu yüksek basınçlı yakıt borusu çift cidar kesiti, sızıntı toplama sensörü ve flanş detayları.": "SOLAS II-2 compliant high-pressure fuel pipe double-wall section, leakage sensor, and flange details.",
    "Yapısal & Yangın Güvenliği": "Structural & Fire Safety",
    "Yat & Süperyat / Ticari": "Yacht & Superyacht / Commercial",
    "Makine dairesinden ana güverteye çıkan A-60 izolasyonlu 600x600 mm dikey acil kaçış şaftı ve çelik merdiven detayı.": "A-60 insulated 600x600 mm vertical emergency escape trunk from engine room to main deck with steel ladder.",
    "Hibrit & Batarya Sistemleri": "Hybrid & Battery Systems",
    "Hibrit / Elektrikli Yat & Gemi": "Hybrid / Electric Yacht & Ship",
    "Lityum-iyon batarya odası A-60 bölmeleme, patlama tahliye kapağı ve paslanmaz HF gaz tahliye bacası izometrik çizimi.": "Li-ion battery room A-60 subdivision, explosion relief hatch, and stainless HF gas exhaust trunk isometric drawing.",
    "Tekne Formu & Hidrostatik": "Hull Form & Hydrostatics",
    "34m kayıcı (planing/semi-displacement) süperyat tekne formu, kesit eğrileri ve su geçirmez perde yerleşimi.": "34m planing/semi-displacement superyacht hull lines, section curves, and watertight bulkhead layout.",
    "Yapısal Orta Kesit (Midship)": "Structural Midship Section",
    "Çift dip (double bottom) ve çift cidar (double hull) konstrüksiyonlu orta kesit ve çatışma perdesi (collision bulkhead) 3D modeli.": "3D model of double-bottom & double-hull midship structural section and collision bulkhead.",
    "Güvenlik & Bölmeleme": "Security & Subdivision",
    "Petrol / Kimyasal Tanker & Kargo": "Oil / Chemical Tanker & Cargo",
    "Yüksek riskli bölgeler için balistik kapılı Citadel güvenli oda yerleşimi ve takviyeli su geçirmez perde detayları.": "Ballistic-door Citadel safe room arrangement and reinforced watertight bulkhead details for high-risk zones.",
    "Genel Yerleşim (GA)": "General Arrangement (GA)",
    # Emsal Kazalar
    "Makine Dairesi Yangını": "Engine Room Fire",
    "Makine Dairesi": "Engine Room",
    "Sancak ana makine yüksek basınç yakıt borusu titreşimle çatlamış, yalıtımsız egzoz manifolduna püsküren mazot ani yangına yol açmıştır.": "Starboard main engine high-pressure fuel pipe cracked due to vibration, spraying diesel onto uninsulated exhaust manifold.",
    "Dumandan Boğulma / Personel Mahsur Kalması": "Smoke Asphyxiation / Crew Entrapment",
    "Acil Kaçış Şaftı (Escape Trunk)": "Emergency Escape Trunk",
    "Ana dağıtım panosunda oluşan elektrik arkı yoğun zehirli duman üretmiş, tek çıkış merdiveni kapanınca makine personeli mahsur kalmıştır.": "Electrical arc flash at main switchboard generated toxic smoke, trapping engine crew when single exit ladder was blocked.",
    "Batarya Termal Kaçak & Patlama": "Battery Thermal Runaway & Explosion",
    "Batarya Kompartımanı": "Battery Compartment",
    "Lityum-iyon batarya bankasında termal kaçak başlamış, bağımsız gaz tahliye bacası olmadığından hidrojen florür gazı yaşam mahalline yayılmıştır.": "Thermal runaway initiated in Li-ion battery bank; lack of dedicated exhaust trunk allowed HF gas to enter accommodation.",
    "Ani Fırtına (Downburst) & Su Alma / Batma": "Sudden Downburst & Downflooding / Sinking",
    "Su Geçirmez Kaportalar & Güverte Açıklıkları": "Weathertight Hatches & Deck Openings",
    "Ani şiddetli rüzgar hamlesiyle 70 derece üzerine yatan teknede açık kalan makine dairesi havalandırmalarından hızla su girişi gerçekleşmiştir.": "Sudden severe wind gust heeled the vessel beyond 70 degrees, causing rapid downflooding through open engine room vents.",
    "Kargo Tankı Patlaması & Yangın": "Cargo Tank Explosion & Fire",
    "Kargo Güvertesi / Tanklar": "Cargo Deck / Tanks",
    "İnert gaz jeneratörü basınç kaybı sonrası tank içi oksijen oranı %8 sınırını aşmış, statik kıvılcımla tank infilak etmiştir.": "Following IGS pressure loss, tank oxygen exceeded 8% limit, leading to static-spark ignition and explosion.",
    "Dış Saldırı / Gövde Hasarı ve Su Alma": "External Ordnance Attack / Hull Breach & Flooding",
    "Borda Kaplaması & Citadel": "Side Shell Plating & Citadel",
    "Kızıldeniz geçişinde mühimmat isabeti sonucu sancak bordada yaralanma olmuş, mürettebat güvenli odaya (Citadel) tahliye edilmiştir.": "Ordnance strike during Red Sea transit breached starboard hull plating; crew evacuated safely into armored Citadel.",
    "Parametrik Yalpa & Konteyner Kaybı / Stabilite Kaybı": "Parametric Rolling & Container Loss / Stability Failure",
    "Güverte Konteyner İstifi & Balast Tankları": "Deck Container Stack & Ballast Tanks",
    "Takip eden dalgalar altında parametrik yalpa gelişmiş, düşük GM nedeniyle güvertedeki 24 konteyner denize düşmüştür.": "Parametric rolling developed in following seas; low GM caused loss of 24 deck containers overboard.",
    "Tam Karartma (Blackout) & Köprü Ayağına Çatma": "Total Blackout & Bridge Pier Allision",
    "Ana Elektrik Dağıtım Panosu & Dümen Makinesi": "Main Switchboard & Steering Gear",
    "Liman çıkış kanalında arka arkaya yaşanan elektrik kesintileri sonucu sevk ve dümen kontrolü kaybedilmiş, yapısal çarpışma yaşanmıştır.": "Sequential electrical blackouts in outbound port channel caused loss of propulsion and steering, resulting in structural allision.",
    "Elektrikli Araç Batarya Yangını & Tam Ziya": "EV Lithium Battery Fire & Constructive Total Loss",
    "Araç Güverteleri & Yangın Bölmeleri": "Vehicle Decks & Fire Divisions",
    "Kapalı araç güvertesinde elektrikli araç bataryalarından başlayan yangın mevcut CO2 sistemleriyle bastırılamamış, gemi batmıştır.": "Fire originating from EV lithium batteries on closed vehicle deck could not be suppressed by CO2 system, leading to total loss.",
    "Kargo Sıvılaşması (Liquefaction) & Alabora": "Cargo Liquefaction & Capsize",
    "Kargo Ambarları & Çift Dip Tankları": "Cargo Holds & Double Bottom Tanks",
    "Nem oranı yüksek nikel cevheri yükünün dalga titreşimiyle sıvılaşması serbest yüzey etkisi yaratmış ve gemi hızla bayılmıştır.": "High-moisture nickel ore cargo liquefied under wave vibration, creating severe free-surface effect and rapid capsize.",
    "Kriyojenik Gaz Sızıntısı & Soğuk Gevrekleşme": "Cryogenic Gas Leak & Brittle Fracture",
    "Gaz Valf Ünitesi (GVU) & Çift Cidarlı Gaz Borusu": "Gas Valve Unit (GVU) & Double-Walled Gas Pipe",
    "Yakıt gazı besleme hattında flanş sızıntısı algılanmış, çift cidarlı havalandırma kanalı ve gaz dedektörleri sayesinde patlama önlenmiştir.": "Flange leakage detected in fuel gas supply line; double-walled ventilated duct and gas detectors prevented explosion.",
    "DP-2 Konum Kaybı & Platforma Sürüklenme": "DP-2 Loss of Position & Platform Drift",
    "DP Kontrol Sistemi & Baş İtici (Bow Thruster)": "DP Control System & Bow Thruster",
    "Kapalı bara (closed-bus) operasyonunda oluşan kısa devre tüm iticileri devre dışı bırakmış, gemi platforma sürüklenmeden acil manuel müdahale ile durdurulmuştur.": "Short circuit during closed-bus operation disabled thrusters; vessel halted via emergency manual override before platform impact."
}

def t(text, lang_code):
    if not text or not isinstance(text, str):
        return text
    if lang_code == "TR":
        return text
    return EN_DICT.get(text, text)

def t_list(items, lang_code):
    if lang_code == "TR":
        return items
    return [t(x, lang_code) for x in items]

def t_df(df, lang_code):
    if lang_code == "TR" or df.empty:
        return df
    df_copy = df.copy()
    df_copy.columns = [t(str(c), lang_code) for c in df_copy.columns]
    for col in df_copy.select_dtypes(include=["object"]).columns:
        df_copy[col] = df_copy[col].apply(lambda val: t(str(val), lang_code) if pd.notna(val) else val)
    return df_copy

def clean_tr(text):
    tr_map = {
        'ş': 's', 'Ş': 'S', 'ı': 'i', 'İ': 'I',
        'ğ': 'g', 'Ğ': 'G', 'ü': 'u', 'Ü': 'U',
        'ö': 'o', 'Ö': 'O', 'ç': 'c', 'Ç': 'C',
        '≤': '<=', '≥': '>=', '➔': '->', '©': '(c)', '·': '.'
    }
    text = str(text)
    for tr_char, en_char in tr_map.items():
        text = text.replace(tr_char, en_char)
    return text

def pdf_safe_text(text):
    txt = clean_tr(text)
    txt = txt.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return txt

def draw_pdf_footer(canvas, doc, lang_code="TR"):
    canvas.saveState()
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(colors.HexColor("#475569"))
    notice = (
        f"© 2026 {COPYRIGHT_OWNER} – Safety-by-Design Maritime Platform. Tüm Hakları Saklıdır."
        if lang_code == "TR"
        else f"© 2026 {COPYRIGHT_OWNER} – Safety-by-Design Maritime Platform. All Rights Reserved."
    )
    page_lbl = "Sayfa" if lang_code == "TR" else "Page"
    footer_str = clean_tr(f"{notice} | {page_lbl} {doc.page}")
    canvas.drawCentredString(A4[0] / 2.0, 20, footer_str)
    canvas.restoreState()

def get_preset_scenarios():
    return {
        "Özel Tasarım (Serbest Giriş)": None,
        "Vaka 1: 34m Hibrit Süperyat (M/Y Boreas 34)": {
            "name": "M/Y Boreas 34",
            "category": "Yat & Süperyat / Megayat",
            "loa": 34.0, "beam": 7.6, "draft": 1.9, "displacement": 185.0, "gt": 240,
            "class_society": "RINA",
            "propulsion": "Hibrit / Dizel-Elektrik (Hybrid / Diesel-Electric)",
            "operating_area": "Akdeniz / Ege Kıyıları (Coastal)"
        },
        "Vaka 2: 130m Feeder Konteyner (Vancouver–Sydney)": {
            "name": "M/V Pacific Feeder 130",
            "category": "Konteyner Gemisi (Feeder / Ultra Large)",
            "loa": 130.0, "beam": 21.8, "draft": 7.6, "displacement": 14800.0, "gt": 9600,
            "class_society": "DNV",
            "propulsion": "Çift Dizel (Twin Diesel High/Medium-Speed)",
            "operating_area": "Açık Deniz / Okyanus (Unrestricted)"
        },
        "Vaka 3: 145m Kimyasal Tanker (Kızıldeniz Geçişi)": {
            "name": "M/T Nordic Spirit",
            "category": "Petrol / Kimyasal Tanker",
            "loa": 145.0, "beam": 23.0, "draft": 8.5, "displacement": 21500.0, "gt": 11500,
            "class_society": "ABS",
            "propulsion": "Ağır Devirli Dizel (2-Zamanlı Ana Makine)",
            "operating_area": "Kızıldeniz & Babülmendep Boğazı (Çatışma Riski)"
        }
    }

def get_base_database():
    return [
        {
            "incident_id": "MAIB-2023-014", "incident_date": "14/08/2023",
            "vessel_name": "M/Y Blue Horizon", "vessel_category": "Yat & Süperyat / Megayat",
            "vessel_type": "Motor Yat (Planing Hull)", "flag": "United Kingdom", "year_built": 2018,
            "loa": 18.2, "beam": 5.1, "draft": 1.25, "gross_tonnage": 38,
            "lat": 36.85, "lon": 28.27, "propulsion": "Çift Dizel (MAN V8)",
            "operating_area": "Akdeniz / Ege Kıyıları (Coastal)",
            "incident_type": "Makine Dairesi Yangını",
            "root_cause": "Yüksek basınçlı yakıt borusu yırtılması ve sıcak egzoz manifoldu teması",
            "critical_zone": "Makine Dairesi", "severity": "Yüksek", "source": "UK MAIB",
            "summary_report": "Sancak ana makine yüksek basınç yakıt borusu titreşimle çatlamış, yalıtımsız egzoz manifolduna püsküren mazot ani yangına yol açmıştır."
        },
        {
            "incident_id": "GISIS-2022-882", "incident_date": "03/11/2022",
            "vessel_name": "M/Y Sirena Star", "vessel_category": "Yat & Süperyat / Megayat",
            "vessel_type": "Süperyat", "flag": "Malta", "year_built": 2015,
            "loa": 32.5, "beam": 7.4, "draft": 1.9, "gross_tonnage": 195,
            "lat": 35.89, "lon": 14.51, "propulsion": "Hibrit / Dizel-Elektrik",
            "operating_area": "Açık Deniz / Okyanus (Unrestricted)",
            "incident_type": "Dumandan Boğulma / Personel Mahsur Kalması",
            "root_cause": "Tek kaçış rotasının yangınla kapanması / Dikey kaçış şaftı eksikliği",
            "critical_zone": "Acil Kaçış Şaftı (Escape Trunk)", "severity": "Kritik", "source": "IMO GISIS",
            "summary_report": "Ana dağıtım panosunda oluşan elektrik arkı yoğun zehirli duman üretmiş, tek çıkış merdiveni kapanınca makine personeli mahsur kalmıştır."
        },
        {
            "incident_id": "NTSB-2024-009", "incident_date": "19/04/2024",
            "vessel_name": "M/Y Aegea Green", "vessel_category": "Yat & Süperyat / Megayat",
            "vessel_type": "Hibrit Süperyat", "flag": "United States", "year_built": 2021,
            "loa": 42.0, "beam": 8.8, "draft": 2.3, "gross_tonnage": 480,
            "lat": 25.76, "lon": -80.19, "propulsion": "Tam Elektrikli / Lityum Batarya",
            "operating_area": "Açık Deniz / Okyanus (Unrestricted)",
            "incident_type": "Batarya Termal Kaçak & Patlama",
            "root_cause": "Lityum-iyon batarya hücresi aşırı ısınması ve zehirli gaz tahliye yetersizliği",
            "critical_zone": "Batarya Kompartımanı", "severity": "Kritik", "source": "US NTSB Marine",
            "summary_report": "Lityum-iyon batarya bankasında termal kaçak başlamış, bağımsız gaz tahliye bacası olmadığından hidrojen florür gazı yaşam mahalline yayılmıştır."
        },
        {
            "incident_id": "MAIB-2023-022", "incident_date": "19/08/2023",
            "vessel_name": "S/Y Bayesian Spirit", "vessel_category": "Yat & Süperyat / Megayat",
            "vessel_type": "Yelkenli Süperyat", "flag": "United Kingdom", "year_built": 2019,
            "loa": 56.0, "beam": 11.5, "draft": 4.1, "gross_tonnage": 473,
            "lat": 38.08, "lon": 13.54, "propulsion": "Çift Dizel",
            "operating_area": "Akdeniz / Ege Kıyıları (Coastal)",
            "incident_type": "Ani Fırtına (Downburst) & Su Alma / Batma",
            "root_cause": "Yetersiz GM (Metasantr Yüksekliği) ve açık kalan havalandırma/kaporta açıklıkları",
            "critical_zone": "Su Geçirmez Kaportalar & Güverte Açıklıkları", "severity": "Kritik", "source": "UK MAIB",
            "summary_report": "Ani şiddetli rüzgar hamlesiyle 70 derece üzerine yatan teknede açık kalan makine dairesi havalandırmalarından hızla su girişi gerçekleşmiştir."
        },
        {
            "incident_id": "EMCIP-2023-412", "incident_date": "28/01/2023",
            "vessel_name": "M/T Nordic Spirit", "vessel_category": "Petrol / Kimyasal Tanker",
            "vessel_type": "Kimyasal / Petrol Tankeri", "flag": "Liberia", "year_built": 2012,
            "loa": 145.0, "beam": 23.0, "draft": 8.5, "gross_tonnage": 11500,
            "lat": 36.14, "lon": -5.35, "propulsion": "Ağır Devirli Dizel (MAN B&W)",
            "operating_area": "Açık Deniz / Okyanus (Unrestricted)",
            "incident_type": "Kargo Tankı Patlaması & Yangın",
            "root_cause": "İnert gaz (IGS) sistem basınç kaybı ve hidrokarbon buharı statik kıvılcımı",
            "critical_zone": "Kargo Güvertesi / Tanklar", "severity": "Kritik", "source": "EMSA EMCIP",
            "summary_report": "İnert gaz jeneratörü basınç kaybı sonrası tank içi oksijen oranı %8 sınırını aşmış, statik kıvılcımla tank infilak etmiştir."
        },
        {
            "incident_id": "GISIS-2024-119", "incident_date": "11/02/2024",
            "vessel_name": "M/V Ruby Star", "vessel_category": "Konteyner Gemisi (Feeder / Ultra Large)",
            "vessel_type": "Feeder Konteyner / Dökme Yük", "flag": "Panama", "year_built": 2016,
            "loa": 168.0, "beam": 26.2, "draft": 9.4, "gross_tonnage": 18400,
            "lat": 13.55, "lon": 42.85, "propulsion": "LNG Çift Yakıtlı (Dual-Fuel)",
            "operating_area": "Kızıldeniz & Babülmendep Boğazı (Çatışma Riski)",
            "incident_type": "Dış Saldırı / Gövde Hasarı ve Su Alma",
            "root_cause": "Çatışma bölgesi seyri ve yetersiz su geçirmez bölmeleme / Citadel koruması",
            "critical_zone": "Borda Kaplaması & Makine Dairesi", "severity": "Kritik", "source": "IMO GISIS / UKMTO",
            "summary_report": "Kızıldeniz geçişinde mühimmat isabeti sonucu sancak bordada yaralanma olmuş, mürettebat güvenli odaya (Citadel) tahliye edilmiştir."
        },
        {
            "incident_id": "MAIB-2021-007", "incident_date": "22/06/2021",
            "vessel_name": "M/V Baltic Express", "vessel_category": "Konteyner Gemisi (Feeder / Ultra Large)",
            "vessel_type": "Feeder Konteyner Gemisi", "flag": "Cyprus", "year_built": 2014,
            "loa": 132.0, "beam": 21.5, "draft": 7.8, "gross_tonnage": 9850,
            "lat": 54.45, "lon": 10.20, "propulsion": "Çift Dizel (Orta Devirli)",
            "operating_area": "Kuzey Denizi & Baltık (ECA Bölgesi)",
            "incident_type": "Parametrik Yalpa & Konteyner Kaybı / Stabilite Kaybı",
            "root_cause": "Yetersiz GM (Metasantr Yüksekliği) ve yüksek konteyner istif ağırlık merkezi",
            "critical_zone": "Güverte Konteyner İstifi & Balast Tankları", "severity": "Yüksek", "source": "UK MAIB / BSU",
            "summary_report": "Takip eden dalgalar altında parametrik yalpa gelişmiş, düşük GM nedeniyle güvertedeki 24 konteyner denize düşmüştür."
        },
        {
            "incident_id": "NTSB-2024-018", "incident_date": "26/03/2024",
            "vessel_name": "M/V Dali Bridge", "vessel_category": "Konteyner Gemisi (Feeder / Ultra Large)",
            "vessel_type": "Konteyner Gemisi", "flag": "Singapore", "year_built": 2015,
            "loa": 300.0, "beam": 48.2, "draft": 12.2, "gross_tonnage": 95128,
            "lat": 39.21, "lon": -76.52, "propulsion": "Ağır Devirli Dizel",
            "operating_area": "İç Sular / Liman & Boğaz Geçişleri",
            "incident_type": "Tam Karartma (Blackout) & Köprü Ayağına Çatma",
            "root_cause": "Ana elektrik dağıtım barasında kesici açması ve acil durum jeneratörü gecikmesi",
            "critical_zone": "Ana Elektrik Dağıtım Panosu & Dümen Makinesi", "severity": "Kritik", "source": "US NTSB Marine",
            "summary_report": "Liman çıkış kanalında arka arkaya yaşanan elektrik kesintileri sonucu sevk ve dümen kontrolü kaybedilmiş, yapısal çarpışma yaşanmıştır."
        },
        {
            "incident_id": "EMCIP-2022-774", "incident_date": "18/02/2022",
            "vessel_name": "M/V Felicity Ace", "vessel_category": "Ro-Ro / Araba Taşıyıcı (PCTC)",
            "vessel_type": "Araç Taşıyıcı Gemi", "flag": "Panama", "year_built": 2005,
            "loa": 200.0, "beam": 32.2, "draft": 9.1, "gross_tonnage": 60118,
            "lat": 37.52, "lon": -28.90, "propulsion": "Ağır Devirli Dizel",
            "operating_area": "Açık Deniz / Okyanus (Unrestricted)",
            "incident_type": "Elektrikli Araç Batarya Yangını & Tam Ziya",
            "root_cause": "Lityum-iyon batarya hücresi aşırı ısınması ve zehirli gaz tahliye yetersizliği",
            "critical_zone": "Araç Güverteleri & Yangın Bölmeleri", "severity": "Kritik", "source": "EMSA EMCIP",
            "summary_report": "Kapalı araç güvertesinde elektrikli araç bataryalarından başlayan yangın mevcut CO2 sistemleriyle bastırılamamış, gemi batmıştır."
        },
        {
            "incident_id": "GISIS-2023-509", "incident_date": "09/09/2023",
            "vessel_name": "M/V Nordic Bulk", "vessel_category": "Dökme Yük Gemisi (Bulk Carrier)",
            "vessel_type": "Handysize Dökme Yük Gemisi", "flag": "Marshall Islands", "year_built": 2011,
            "loa": 179.0, "beam": 28.4, "draft": 10.1, "gross_tonnage": 21200,
            "lat": 14.20, "lon": 115.40, "propulsion": "Ağır Devirli Dizel",
            "operating_area": "Açık Deniz / Okyanus (Unrestricted)",
            "incident_type": "Kargo Sıvılaşması (Liquefaction) & Alabora",
            "root_cause": "Yetersiz GM (Metasantr Yüksekliği) ve yüksek konteyner istif ağırlık merkezi",
            "critical_zone": "Kargo Ambarları & Çift Dip Tankları", "severity": "Kritik", "source": "IMO GISIS",
            "summary_report": "Nem oranı yüksek nikel cevheri yükünün dalga titreşimiyle sıvılaşması serbest yüzey etkisi yaratmış ve gemi hızla bayılmıştır."
        },
        {
            "incident_id": "BSU-2022-311", "incident_date": "12/11/2022",
            "vessel_name": "M/T LNG Horizon", "vessel_category": "LNG / LPG Gaz Tankeri",
            "vessel_type": "LNG Tankeri", "flag": "Norway", "year_built": 2019,
            "loa": 290.0, "beam": 45.0, "draft": 11.5, "gross_tonnage": 105000,
            "lat": 58.95, "lon": 5.70, "propulsion": "LNG Çift Yakıtlı (Dual-Fuel)",
            "operating_area": "Kuzey Denizi & Baltık (ECA Bölgesi)",
            "incident_type": "Kriyojenik Gaz Sızıntısı & Soğuk Gevrekleşme",
            "root_cause": "Yüksek basınçlı yakıt borusu yırtılması ve sıcak egzoz manifoldu teması",
            "critical_zone": "Gaz Valf Ünitesi (GVU) & Çift Cidarlı Gaz Borusu", "severity": "Yüksek", "source": "BSU / DNV Casualty",
            "summary_report": "Yakıt gazı besleme hattında flanş sızıntısı algılanmış, çift cidarlı havalandırma kanalı ve gaz dedektörleri sayesinde patlama önlenmiştir."
        },
        {
            "incident_id": "MAIB-2020-019", "incident_date": "04/05/2020",
            "vessel_name": "AHTS North Star", "vessel_category": "Offshore Destek Gemisi (OSV / PSV / AHTS)",
            "vessel_type": "Açık Deniz Römorkör & Destek Gemisi", "flag": "United Kingdom", "year_built": 2013,
            "loa": 78.0, "beam": 17.2, "draft": 6.4, "gross_tonnage": 3450,
            "lat": 57.15, "lon": 1.85, "propulsion": "Hibrit / Dizel-Elektrik",
            "operating_area": "Kuzey Denizi & Baltık (ECA Bölgesi)",
            "incident_type": "DP-2 Konum Kaybı & Platforma Sürüklenme",
            "root_cause": "Ana elektrik dağıtım barasında kesici açması ve acil durum jeneratörü gecikmesi",
            "critical_zone": "DP Kontrol Sistemi & Baş İtici (Bow Thruster)", "severity": "Yüksek", "source": "UK MAIB",
            "summary_report": "Kapalı bara (closed-bus) operasyonunda oluşan kısa devre tüm iticileri devre dışı bırakmış, gemi platforma sürüklenmeden acil manuel müdahale ile durdurulmuştur."
        }
    ]

@st.cache_data(ttl=1800, show_spinner=False)
def sync_live_casualty_databases():
    feed_sources = [
        ("UK MAIB", "https://www.gov.uk/maib-reports.atom"),
        ("gCaptain Casualty", "https://gcaptain.com/feed/"),
        ("Maritime Executive", "https://www.maritime-executive.com/rss"),
        ("IMO GISIS / EMSA", "https://news.google.com/rss/search?q=" + urllib.parse.quote("IMO GISIS OR EMSA EMCIP marine casualty report") + "&hl=en-US&gl=US&ceid=US:en"),
        ("US NTSB / USCG", "https://news.google.com/rss/search?q=" + urllib.parse.quote("NTSB marine accident report OR USCG casualty") + "&hl=en-US&gl=US&ceid=US:en")
    ] + EXTRA_RSS_FEEDS
    keywords = ["fire", "collision", "grounding", "sinking", "explosion", "engine", "yacht", "tanker", "casualty", "attack", "blackout", "capsize", "maib", "ntsb", "vessel", "ship"]
    records = []
    seen_titles = set()

    for source_label, url in feed_sources:
        try:
            feed = feedparser.parse(url)
            for entry in feed.entries[:15]:
                title = entry.get("title", "").strip()
                summary = entry.get("summary", "").strip()
                if not title or title.lower() in seen_titles:
                    continue
                combined = (title + " " + summary).lower()

                if any(k in combined for k in keywords):
                    seen_titles.add(title.lower())
                    if "yacht" in combined or "superyacht" in combined:
                        cat = "Yat & Süperyat / Megayat"
                        loa_est, beam_est, draft_est, gt_est = 38.0, 8.2, 2.1, 320
                    elif "tanker" in combined or "chemical" in combined or "oil" in combined:
                        cat = "Petrol / Kimyasal Tanker"
                        loa_est, beam_est, draft_est, gt_est = 165.0, 26.0, 9.2, 16500
                    elif "lng" in combined or "lpg" in combined:
                        cat = "LNG / LPG Gaz Tankeri"
                        loa_est, beam_est, draft_est, gt_est = 240.0, 38.0, 10.8, 65000
                    elif "bulk" in combined:
                        cat = "Dökme Yük Gemisi (Bulk Carrier)"
                        loa_est, beam_est, draft_est, gt_est = 185.0, 30.0, 10.5, 24000
                    elif "ferry" in combined or "cruise" in combined or "passenger" in combined:
                        cat = "Kruvaziyer / Yolcu Gemisi & Feribot"
                        loa_est, beam_est, draft_est, gt_est = 195.0, 29.0, 6.8, 34000
                    elif "tug" in combined or "offshore" in combined:
                        cat = "Römorkör & Liman Hizmet Gemisi (Tug)"
                        loa_est, beam_est, draft_est, gt_est = 32.0, 11.0, 4.2, 480
                    else:
                        cat = "Konteyner Gemisi (Feeder / Ultra Large)"
                        loa_est, beam_est, draft_est, gt_est = 155.0, 24.5, 8.8, 14200

                    if "fire" in combined or "explosion" in combined:
                        inc_type = "Makine Dairesi / Kargo Yangını"
                        rc = "Yüksek basınçlı yakıt borusu yırtılması ve sıcak egzoz manifoldu teması"
                        zone = "Makine Dairesi"
                    elif "battery" in combined or "lithium" in combined or "ev " in combined:
                        inc_type = "Batarya Termal Kaçak & Yangın"
                        rc = "Lityum-iyon batarya hücresi aşırı ısınması ve zehirli gaz tahliye yetersizliği"
                        zone = "Batarya Kompartımanı"
                    elif "blackout" in combined or "power" in combined:
                        inc_type = "Elektrik Karartması (Blackout) & Manevra Kaybı"
                        rc = "Ana elektrik dağıtım barasında kesici açması ve acil durum jeneratörü gecikmesi"
                        zone = "Ana Elektrik Dağıtım Panosu & Dümen Makinesi"
                    elif "capsize" in combined or "list" in combined or "stability" in combined:
                        inc_type = "Stabilite Kaybı / Bayılma"
                        rc = "Yetersiz GM (Metasantr Yüksekliği) ve yüksek konteyner istif ağırlık merkezi"
                        zone = "Balast & Stabilite Tankları"
                    elif "attack" in combined or "missile" in combined or "red sea" in combined:
                        inc_type = "Çatışma Bölgesi Saldırısı & Gövde Hasarı"
                        rc = "Çatışma bölgesi seyri ve yetersiz su geçirmez bölmeleme / Citadel koruması"
                        zone = "Borda Kaplaması & Citadel"
                    else:
                        inc_type = "Çatışma / Karaya Oturma / Yapısal Hasar"
                        rc = "Tek kaçış rotasının yangınla kapanması / Dikey kaçış şaftı eksikliği"
                        zone = "Gövde & Seyir Köprüsü"

                    pub_date = entry.get("published", datetime.now().strftime("%d/%m/%Y"))[:16]
                    records.append({
                        "incident_id": f"LIVE-{len(records)+1:03d}",
                        "incident_date": pub_date,
                        "vessel_name": title[:52] + ("..." if len(title) > 52 else ""),
                        "vessel_category": cat,
                        "vessel_type": "Canlı Kaza Bülteni",
                        "flag": "International",
                        "year_built": 2018,
                        "loa": loa_est, "beam": beam_est, "draft": draft_est, "gross_tonnage": gt_est,
                        "lat": round(34.0 + ((len(records) * 7) % 25) - 10, 2),
                        "lon": round(12.0 + ((len(records) * 13) % 60) - 25, 2),
                        "propulsion": "Hibrit / Dizel-Elektrik" if ("hybrid" in combined or "battery" in combined) else "Çift Dizel",
                        "operating_area": "Açık Deniz / Okyanus (Unrestricted)",
                        "incident_type": inc_type,
                        "root_cause": rc,
                        "critical_zone": zone,
                        "severity": "Kritik" if any(w in combined for w in ["fatal", "sank", "explosion", "attack", "critical"]) else "Yüksek",
                        "source": f"LIVE: {source_label}",
                        "summary_report": title
                    })
        except Exception:
            continue

    if records:
        with open(LIVE_DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(records, f, ensure_ascii=False, indent=2)
        return records

    if os.path.exists(LIVE_DATA_FILE):
        with open(LIVE_DATA_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return []

def normalize_uploaded_df(df_up):
    defaults = {
        "incident_id": "USR-001", "incident_date": datetime.now().strftime("%d/%m/%Y"),
        "vessel_name": "Bilinmeyen Gemi", "vessel_category": "Yat & Süperyat / Megayat",
        "vessel_type": "Özel Gemi", "flag": "N/A", "year_built": 2020,
        "loa": 30.0, "beam": 7.0, "draft": 2.0, "gross_tonnage": 200,
        "lat": 36.5, "lon": 28.0, "propulsion": "Çift Dizel",
        "operating_area": "Açık Deniz / Okyanus (Unrestricted)",
        "incident_type": "Genel Deniz Kazası",
        "root_cause": "Yüksek basınçlı yakıt borusu yırtılması ve sıcak egzoz manifoldu teması",
        "critical_zone": "Makine Dairesi", "severity": "Yüksek",
        "source": "Kullanıcı Veri Seti", "summary_report": "Harici veri bankasından yüklenen kayıt."
    }
    for col, val in defaults.items():
        if col not in df_up.columns:
            df_up[col] = val
        else:
            df_up[col] = df_up[col].fillna(val)
    return df_up[list(defaults.keys())]

def get_global_density_points():
    hotspots = [
        (41.15, 29.08, 95), (40.15, 26.40, 80), (1.26, 103.82, 100),
        (51.05, 1.45, 90), (36.00, -5.50, 85), (13.00, 43.20, 92),
        (26.55, 56.25, 88), (30.50, 32.35, 78), (44.50, 33.50, 86),
        (25.75, -80.10, 75), (43.55, 7.05, 72), (35.40, 139.80, 82), (53.90, 8.70, 76)
    ]
    rows = []
    rng = np.random.default_rng(42)
    for lat, lon, weight in hotspots:
        for _ in range(18):
            rows.append({
                "lat": float(lat + rng.normal(0, 0.85)),
                "lon": float(lon + rng.normal(0, 0.85)),
                "weight": int(weight + rng.integers(-15, 15))
            })
    return pd.DataFrame(rows)

def analyze_hydrostatic_ratios(loa, beam, draft, displacement, category, lang_code="TR"):
    rho_sw = 1.025
    vol_disp = displacement / rho_sw
    cb = vol_disp / (loa * beam * draft)
    lb_ratio = loa / beam
    bt_ratio = beam / draft

    cat_low = category.lower()
    if "yat" in cat_low:
        expected_cb = (0.35, 0.58)
    elif "tanker" in cat_low or "dökme" in cat_low:
        expected_cb = (0.74, 0.86)
    elif "konteyner" in cat_low or "kargo" in cat_low:
        expected_cb = (0.60, 0.76)
    else:
        expected_cb = (0.45, 0.80)

    warnings = []
    if cb > 0.92 or cb < 0.25:
        warnings.append(
            f"Hesaplanan Blok Katsayısı (CB = {cb:.3f}) fiziksel tekne formu sınırlarının dışında! Lütfen Deplasman veya Su Çekimi girdisini kontrol edin."
            if lang_code == "TR"
            else f"Calculated Block Coefficient (CB = {cb:.3f}) is outside physical hull form limits! Please verify Displacement or Draft input."
        )
    elif not (expected_cb[0] <= cb <= expected_cb[1]):
        cat_disp = t(category, lang_code)
        warnings.append(
            f"Seçilen '{cat_disp}' kategorisi için tipik CB aralığı {expected_cb[0]:.2f}–{expected_cb[1]:.2f} iken mevcut değer CB = {cb:.3f} çıktı."
            if lang_code == "TR"
            else f"Typical CB range for '{cat_disp}' is {expected_cb[0]:.2f}–{expected_cb[1]:.2f}, whereas current value is CB = {cb:.3f}."
        )

    if bt_ratio < 2.2:
        warnings.append(
            f"En/Su Çekimi oranı (B/T = {bt_ratio:.2f}) düşük: Başlangıç enine stabilitesi (GMT) ve IMO IS Code yalpa kriterleri açısından kritik."
            if lang_code == "TR"
            else f"Beam/Draft ratio (B/T = {bt_ratio:.2f}) is low: Critical for initial transverse stability (GMT) and IMO IS Code rolling criteria."
        )

    if lb_ratio < 3.8 and "römorkör" not in cat_low:
        warnings.append(
            f"Boy/En oranı (L/B = {lb_ratio:.2f}) çok düşük: Dalga direnci yüksek ve rota kararlılığı zayıf olabilir."
            if lang_code == "TR"
            else f"Length/Beam ratio (L/B = {lb_ratio:.2f}) is very low: Wave resistance may be high and directional stability weak."
        )

    return {"cb": cb, "lb": lb_ratio, "bt": bt_ratio, "vol_disp": vol_disp, "warnings": warnings}

def get_regulatory_compliance_table(loa, gt, category, propulsion):
    cat_low = category.lower()
    prop_low = propulsion.lower()
    regs = [
        {
            "Mevzuat / Kod": "SOLAS (Denizde Can Emniyeti Sözleşmesi)",
            "Durum": "ZORUNLU" if gt >= 500 else "Muaf / Ulusal Kod",
            "Eşik Kriteri": "500 GT ve üzeri uluslararası sefer",
            "Tasarım Gereksinimi": "Bölüm II-2 Yangın Bölmeleri, Çift Cidarlı Yakıt Hattı, İki Bağımsız Kaçış Rotası, GMDSS."
        },
        {
            "Mevzuat / Kod": "MARPOL Annex I & VI (Çevre & Emisyon)",
            "Durum": "ZORUNLU" if gt >= 400 else "Kısmi (Sintine Tankı)",
            "Eşik Kriteri": "400 GT ve üzeri tüm gemiler",
            "Tasarım Gereksinimi": "15 ppm Sintine Separatörü (OWS), Çamur Tankı ve NOx/SOx Emisyon Sertifikasyonu (EIAPP)."
        },
        {
            "Mevzuat / Kod": "ICLL 1966 (Uluslararası Yükleme Sınırı)",
            "Durum": "ZORUNLU" if loa >= 24.0 else "Muaf (24m altı)",
            "Eşik Kriteri": "Tam Boy (LOA) 24 metre ve üzeri",
            "Tasarım Gereksinimi": "Fribord hesabı, su geçirmez mezarnalar, lumbuz ve hava firar borusu yükseklikleri."
        },
        {
            "Mevzuat / Kod": "IMO IS Code (2008 Intact Stability)",
            "Durum": "ZORUNLU" if loa >= 24.0 else "Tavsiye Edilen",
            "Eşik Kriteri": "LOA >= 24m ticari ve yolcu gemileri",
            "Tasarım Gereksinimi": "Minimum GM >= 0.15m, GZ doğrultucu moment eğrisi alanı ve şiddetli rüzgar/yalpa kriteri."
        }
    ]
    if "yat" in cat_low and loa >= 24.0:
        regs.append({
            "Mevzuat / Kod": "REG Yacht Code (LY3 / Büyük Yat Kodu)",
            "Durum": "ZORUNLU (Ticari Yat)",
            "Eşik Kriteri": "24m <= LOA ve 3000 GT altı ticari yatlar",
            "Tasarım Gereksinimi": "Yapısal yangın koruması, kurtarma botu mataforası ve helikopter güvertesi kuralları."
        })
    if any(k in prop_low for k in ["lng", "metanol", "methanol", "amonyak", "ammonia", "hidrojen", "hydrogen", "yakıt hücresi"]):
        regs.append({
            "Mevzuat / Kod": "IMO IGF Code (Düşük Parlama Noktalı Yakıtlar)",
            "Durum": "ZORUNLU",
            "Eşik Kriteri": "LNG, Metanol, Amonyak veya Hidrojen yakıt",
            "Tasarım Gereksinimi": "Çift cidarlı gaz boruları, tehlikeli bölge (Ex-proof) sınıflandırması ve ESD acil kapatma valfleri."
        })
    return pd.DataFrame(regs)

def get_class_rule_advice(class_society, category, lang_code="TR"):
    if not class_society or class_society == "Seçilmedi (Belirtilmedi)":
        return None
    cat_disp = t(category, lang_code)
    if lang_code == "TR":
        rules_tr = {
            "DNV": f"DNV Kuralları ({cat_disp}): Pt.4 Ch.6 (Boru Sistemleri) uyarınca yüksek basınçlı yakıt hatlarında çift cidarlı borulama ve sızıntı alarmı zorunludur. Hibrit/Batarya sistemleri için DNV Pt.6 Ch.2 Sec.1 'Battery Power' notasyonu kapsamında A-60 yangın izolasyonu ve bağımsız gaz tahliye kanalı uygulanmalıdır.",
            "ABS": f"ABS Gemi İnşa Kuralları ({cat_disp}): Part 4 Ch.6 Sec.5 gereği 220°C üzeri sıcak yüzeylerin yakıt spreyine karşı tam yalıtımı, çift cidarlı yakıt enjeksiyon boruları ve makine dairesi için en az iki bağımsız kaçış rotası sağlanmalıdır.",
            "Lloyd's Register (LR)": f"LR Kuralları ({cat_disp}): Pt.5 Ch.12 uyarınca yanıcı sıvı boru devrelerinde ekranlama (spray shields) ve batarya mahallerinde sürekli H2/HF gaz algılama ile mekanik cebri havalandırma zorunludur.",
            "Bureau Veritas (BV)": f"BV NR467 / Yat Kuralları ({cat_disp}): Pt.C Ch.1 Sec.10 kapsamında yakıt sızıntı toplama tavaları, seviye alarmları ve acil durum kaçış şaftlarında minimum 600x600 mm net kesit şartı aranır.",
            "Türk Loydu (TL)": f"Türk Loydu Gemi İnşa Kuralları ({cat_disp}): Kısım 4 Makine Tesisatı ve Kısım 16 Yangından Korunma kurallarına göre yüksek basınç yakıt hatlarında muhafaza borusu ve makine dairesinde sabit yerel yangın söndürme sistemi tesis edilmelidir.",
            "RINA": f"RINA Klas Kuralları ({cat_disp}): Pt.C Ch.1 Sec.10 uyarınca yüksek hızlı ve yat tipi teknelerde makine dairesi havalandırma damperlerinin uzaktan kapatılabilir olması ve yakıt hatlarının zırhlanması esastır.",
            "ClassNK": f"ClassNK Kuralları ({cat_disp}): Part D Ch.12 ve Batarya Kılavuzu gereğince batarya odalarında termal kaçak yayılımını önleyen modül bariyerleri ve gaz tahliye sistemi gereklidir."
        }
        return rules_tr.get(class_society, f"{class_society} Klas Kuralları ({cat_disp}): Seçilen klas kuruluşunun güncel Makine Boru Devreleri (SOLAS II-2 uyumlu çift cidarlı yakıt hatları), Acil Kaçış Şaftı ve A-60 yangın izolasyonu standartları tasarıma doğrudan uygulanmalıdır.")
    else:
        rules_en = {
            "DNV": f"DNV Rules ({cat_disp}): Under Pt.4 Ch.6 (Piping Systems), double-walled high-pressure fuel piping and leakage alarms are mandatory. For Hybrid/Battery systems, DNV Pt.6 Ch.2 Sec.1 'Battery Power' requires A-60 fire insulation and dedicated HF gas exhaust ducts.",
            "ABS": f"ABS Rules ({cat_disp}): Part 4 Ch.6 Sec.5 requires complete insulation of hot surfaces (>220°C) against fuel spray, double-walled fuel injection pipes, and at least two independent escape routes from machinery spaces.",
            "Lloyd's Register (LR)": f"LR Rules ({cat_disp}): Pt.5 Ch.12 mandates spray shields on flammable liquid piping and continuous H2/HF gas detection with forced mechanical ventilation in battery rooms.",
            "Bureau Veritas (BV)": f"BV NR467 / Yacht Rules ({cat_disp}): Pt.C Ch.1 Sec.10 requires fuel drip trays, level alarms, and minimum 600x600 mm clear cross-section for vertical escape trunks.",
            "Türk Loydu (TL)": f"Türk Loydu Rules ({cat_disp}): Part 4 Machinery & Part 16 Fire Protection require jacketed high-pressure fuel lines and fixed local fire-fighting systems in engine rooms.",
            "RINA": f"RINA Rules ({cat_disp}): Pt.C Ch.1 Sec.10 requires remote closing ventilation dampers and armored fuel lines for high-speed and yacht craft.",
            "ClassNK": f"ClassNK Rules ({cat_disp}): Part D Ch.12 & Battery Guidelines mandate thermal runaway propagation barriers and dedicated gas exhaust ventilation in battery compartments."
        }
        return rules_en.get(class_society, f"{class_society} Class Rules ({cat_disp}): Apply current Machinery Piping (SOLAS II-2 double-walled fuel lines), Emergency Escape Trunk, and A-60 Fire Insulation standards.")

def check_operational_hazards(op_area, lang_code="TR"):
    area_low = op_area.lower()
    war_keywords = ["kızıldeniz", "red sea", "babülmendep", "karadeniz", "black sea", "azak", "hürmüz", "hormuz", "basra", "persian gulf", "ukrayna", "gazze", "yemen", "somali", "aden", "savaş", "çatışma"]
    piracy_keywords = ["gine", "guinea", "malakka", "malacca", "sulu", "korsan"]
    area_disp = t(op_area, lang_code)

    if any(k in area_low for k in war_keywords):
        if lang_code == "TR":
            return (
                "CRITICAL",
                f"AKTİF SAVAŞ / ÇATIŞMA BÖLGESİ UYARISI ({area_disp})",
                "Seçilen operasyon bölgesi aktif çatışma, füze/İHA tehdidi veya deniz mayını riski taşımaktadır (JWC Listed Area). Tasarım ve operasyon önerisi: (1) Yaşam mahalli ve köprüüstünde balistik/şarapnel koruması ve güvenli sığınak odası (Citadel) planlanmalı, (2) Su hattı altı kritik bölmelerde ekstra su geçirmez bölmeleme (subdivision) ve yedekli seyrüsefer/AIS karartma protokolü uygulanmalı, (3) UKMTO / MSCIO raporlama ve konvoy kurallarına uyulmalıdır."
            )
        return (
            "CRITICAL",
            f"ACTIVE WAR / CONFLICT ZONE WARNING ({area_disp})",
            "Selected operational area carries active conflict, missile/UAV, or naval mine hazards (JWC Listed Area). Design & operational recommendation: (1) Ballistic/shrapnel protection and armored Citadel safe room, (2) Enhanced watertight subdivision below waterline and redundant navigation/AIS protocol, (3) UKMTO / MSCIO reporting compliance."
        )
    elif any(k in area_low for k in piracy_keywords):
        if lang_code == "TR":
            return (
                "WARNING",
                f"YÜKSEK DENİZ HAYDUTLUĞU VE GÜVENLİK RİSKİ ({area_disp})",
                "Bu bölgede silahlı soygun ve gemi kaçırma vakaları yüksektir (BMP5 Bölgesi). Küpeşte yüksekliği, caydırıcı donanım bağlantıları ve Citadel güvenli odası tasarıma eklenmelidir."
            )
        return (
            "WARNING",
            f"HIGH PIRACY & MARITIME SECURITY RISK ({area_disp})",
            "High incidence of armed robbery and hijacking (BMP5 Area). Increase freeboard/bulwark height, add deterrent fittings, and incorporate a Citadel safe room."
        )
    return None

def get_solutions_catalog():
    return {
        "Yüksek basınçlı yakıt borusu yırtılması ve sıcak egzoz manifoldu teması": [
            {
                "name": "Çift Cidarlı (Double-Walled) Yakıt Borulama + Sürekli Basınç Takibi",
                "visual_tag": "double_piping",
                "base_prob": 4, "base_sev": 5, "prob_mitigated": 1, "sev_mitigated": 3,
                "firsatlar": ["Sızıntıyı dış zırhta hapsederek sıcak yüzey temasını engeller.", "SOLAS II-2 Reg. 4.2.2.5.2 ve klas kurallarına tam uyum sağlar."],
                "riskler": ["Boru donatım maliyetinde %35-40 artış."],
                "maliyet_etkisi": "Orta - Yüksek", "weight_kg": 80, "z_ratio": 0.35, "cad_referans": "DWG_Double_Walled_Piping_Standard.dwg"
            },
            {
                "name": "A-60 Egzoz Termal İzolasyon Ceketi + Otomatik Su Sisi (Water Mist)",
                "visual_tag": "water_mist",
                "base_prob": 4, "base_sev": 5, "prob_mitigated": 2, "sev_mitigated": 4,
                "firsatlar": ["Düşük ilk yatırım maliyeti.", "Mevcut hatlara kolay montaj."],
                "riskler": ["İzolasyonun yağlanması durumunda ikincil yangın riski."],
                "maliyet_etkisi": "Düşük - Orta", "weight_kg": 25, "z_ratio": 0.65, "cad_referans": "DWG_Thermal_Jacket_WaterMist.dwg"
            }
        ],
        "Tek kaçış rotasının yangınla kapanması / Dikey kaçış şaftı eksikliği": [
            {
                "name": "Bağımsız Dikey Kaçış Bacası (Escape Trunk 600x600 mm) + Çelik Merdiven",
                "visual_tag": "escape_trunk",
                "base_prob": 3, "base_sev": 5, "prob_mitigated": 1, "sev_mitigated": 2,
                "firsatlar": ["Açık havaya kesintisiz tahliye sağlar.", "Personel ölüm riskini sıfırlar."],
                "riskler": ["Üst güvertede 600x600 mm yer kaybı."],
                "maliyet_etkisi": "Orta", "weight_kg": 140, "z_ratio": 0.72, "cad_referans": "DWG_Escape_Trunk_Structural_Section.dwg"
            }
        ],
        "Lityum-iyon batarya hücresi aşırı ısınması ve zehirli gaz tahliye yetersizliği": [
            {
                "name": "A-60 İzolasyonlu Bağımsız Oda + Doğrudan Güverteye Açılan HF Gaz Tahliye Bacası",
                "visual_tag": "battery_exhaust",
                "base_prob": 4, "base_sev": 5, "prob_mitigated": 1, "sev_mitigated": 3,
                "firsatlar": ["Hidrojen Florür gazını yaşam mahalline girmeden tahliye eder.", "Klas Battery Safety notasyonunu yükseltir."],
                "riskler": ["Ayrı kompartıman ve paslanmaz çelik baca maliyeti."],
                "maliyet_etkisi": "Yüksek", "weight_kg": 220, "z_ratio": 0.60, "cad_referans": "DWG_Battery_Room_Safety_Exhaust.dwg"
            }
        ],
        "İnert gaz (IGS) sistem basınç kaybı ve hidrokarbon buharı statik kıvılcımı": [
            {
                "name": "Yedekli P/V Valf + Otomatik O2 İzleme ve Azot (N2) Destek Ünitesi",
                "visual_tag": "igs_unit",
                "base_prob": 3, "base_sev": 5, "prob_mitigated": 1, "sev_mitigated": 3,
                "firsatlar": ["Tank içi oksijen seviyesini %5 altında sabit tutar.", "SOLAS II-2 Reg. 4.5.5 uyumluluğu."],
                "riskler": ["Ek N2 jeneratör dairesi hacim ihtiyacı."],
                "maliyet_etkisi": "Yüksek", "weight_kg": 650, "z_ratio": 0.95, "cad_referans": "DWG_IGS_Redundant_Nitrogen_Backup.dwg"
            }
        ],
        "Çatışma bölgesi seyri ve yetersiz su geçirmez bölmeleme / Citadel koruması": [
            {
                "name": "Zırhlı Citadel Güvenli Odası + Çift Cidar (Double Hull) Su Geçirmez Bölmeleme",
                "visual_tag": "citadel",
                "base_prob": 3, "base_sev": 5, "prob_mitigated": 2, "sev_mitigated": 2,
                "firsatlar": ["Dış mühimmat/çatışma hasarında batmazlık ve mürettebat güvenliği sağlar."],
                "riskler": ["Deplasman artışı ve kargo hacminde %3 azalma."],
                "maliyet_etkisi": "Yüksek", "weight_kg": 2400, "z_ratio": 0.85, "cad_referans": "DWG_Citadel_Subdivision_Bulkhead.dwg"
            }
        ],
        "Yetersiz GM (Metasantr Yüksekliği) ve yüksek konteyner istif ağırlık merkezi": [
            {
                "name": "Otomatik Anti-Heeling Balast Sistemi + Yükleme Bilgisayarı (Parametrik Yalpa Modülü)",
                "visual_tag": "anti_heeling",
                "base_prob": 3, "base_sev": 4, "prob_mitigated": 1, "sev_mitigated": 2,
                "firsatlar": ["GM değerini gerçek zamanlı izler ve parametrik rezonansı sönümler."],
                "riskler": ["Çift dip balast pompalarında ek enerji tüketimi."],
                "maliyet_etkisi": "Orta", "weight_kg": 420, "z_ratio": 0.18, "cad_referans": "3DM_130m_Feeder_Container_Midship_DoubleHull.3dm"
            }
        ],
        "Ana elektrik dağıtım barasında kesici açması ve acil durum jeneratörü gecikmesi": [
            {
                "name": "Bölünmüş Bara (Split-Bus) Mimarisi + Kesintisiz UPS/Batarya Yedekli Dümen Beslemesi",
                "visual_tag": "split_bus",
                "base_prob": 3, "base_sev": 5, "prob_mitigated": 1, "sev_mitigated": 2,
                "firsatlar": ["Tek bara arızasında tam karartmayı (Blackout) önler, dümen kontrolünü korur."],
                "riskler": ["Ek bara kuplaj kesicisi ve UPS pano hacmi."],
                "maliyet_etkisi": "Orta - Yüksek", "weight_kg": 310, "z_ratio": 0.45, "cad_referans": "DWG_Double_Walled_Piping_Standard.dwg"
            }
        ]
    }

def calculate_dynamic_risk_score(rc, opt, matched_df, hydro_stats, hazard_alert):
    prob = opt["base_prob"]
    sev = opt["base_sev"]

    rc_count = len(matched_df[matched_df["root_cause"] == rc])
    if rc_count >= 3:
        prob = min(5, prob + 1)
    elif rc_count == 0:
        prob = max(2, prob - 1)

    if "GM" in rc and hydro_stats["bt"] < 2.6:
        prob = min(5, prob + 1)
        sev = min(5, sev + 1)

    if "Çatışma bölgesi" in rc and hazard_alert and hazard_alert[0] == "CRITICAL":
        prob = 5
        sev = 5

    return prob, sev

def compute_true_hydrostatic_gm_impact(loa, beam, draft, displacement_ton, depth_m, cb, solutions_data):
    rho_sw = 1.025
    total_added_kg = sum(item["solution"]["weight_kg"] for item in solutions_data)
    w_added_ton = total_added_kg / 1000.0

    cwp = min(0.92, max(0.55, cb ** 0.65))
    awp = cwp * loa * beam
    tpc = (rho_sw * awp) / 100.0

    delta_t_cm = w_added_ton / tpc if tpc > 0 else 0.0
    delta_t_m = delta_t_cm / 100.0
    delta_kb_m = 0.53 * delta_t_m

    vol0 = displacement_ton / rho_sw
    vol1 = (displacement_ton + w_added_ton) / rho_sw
    cit = 0.08 * (cwp ** 1.5)
    it_moment = cit * loa * (beam ** 3)
    bm0 = it_moment / vol0 if vol0 > 0 else 0.0
    bm1 = it_moment / vol1 if vol1 > 0 else 0.0
    delta_bm_m = bm1 - bm0

    kg0 = 0.58 * depth_m
    moment_sum = 0.0
    for item in solutions_data:
        w_t = item["solution"]["weight_kg"] / 1000.0
        z_m = item["solution"]["z_ratio"] * depth_m
        moment_sum += w_t * (z_m - kg0)
    delta_kg_m = moment_sum / (displacement_ton + w_added_ton) if (displacement_ton + w_added_ton) > 0 else 0.0

    delta_gm_m = delta_kb_m + delta_bm_m - delta_kg_m

    return {
        "added_kg": total_added_kg,
        "added_ton": w_added_ton,
        "disp_pct": (w_added_ton / displacement_ton) * 100 if displacement_ton > 0 else 0.0,
        "tpc": tpc,
        "delta_t_mm": delta_t_m * 1000.0,
        "delta_kb_cm": delta_kb_m * 100.0,
        "delta_bm_cm": delta_bm_m * 100.0,
        "delta_kg_cm": delta_kg_m * 100.0,
        "delta_gm_cm": delta_gm_m * 100.0
    }

def get_default_cad_library():
    return [
        {
            "dosya_adi": "DWG_Double_Walled_Piping_Standard.dwg",
            "yazilim": "AutoCAD (2D/3D)",
            "kategori": "Makine & Boru Donatım",
            "gemi_tipi": "Tüm Gemiler & Yatlar",
            "aciklama": "SOLAS II-2 uyumlu yüksek basınçlı yakıt borusu çift cidar kesiti, sızıntı toplama sensörü ve flanş detayları.",
            "yazar": "HNT"
        },
        {
            "dosya_adi": "DWG_Escape_Trunk_Structural_Section.dwg",
            "yazilim": "AutoCAD (2D)",
            "kategori": "Yapısal & Yangın Güvenliği",
            "gemi_tipi": "Yat & Süperyat / Ticari",
            "aciklama": "Makine dairesinden ana güverteye çıkan A-60 izolasyonlu 600x600 mm dikey acil kaçış şaftı ve çelik merdiven detayı.",
            "yazar": "HNT"
        },
        {
            "dosya_adi": "DWG_Battery_Room_Safety_Exhaust.dwg",
            "yazilim": "AutoCAD + Rhino 3D (.3dm)",
            "kategori": "Hibrit & Batarya Sistemleri",
            "gemi_tipi": "Hibrit / Elektrikli Yat & Gemi",
            "aciklama": "Lityum-iyon batarya odası A-60 bölmeleme, patlama tahliye kapağı ve paslanmaz HF gaz tahliye bacası izometrik çizimi.",
            "yazar": "HNT"
        },
        {
            "dosya_adi": "MSD_34m_Superyacht_Planing_Hull.msd",
            "yazilim": "Maxsurf Modeler",
            "kategori": "Tekne Formu & Hidrostatik",
            "gemi_tipi": "Yat & Süperyat / Megayat",
            "aciklama": "34m kayıcı (planing/semi-displacement) süperyat tekne formu, kesit eğrileri ve su geçirmez perde yerleşimi.",
            "yazar": "HNT"
        },
        {
            "dosya_adi": "3DM_130m_Feeder_Container_Midship_DoubleHull.3dm",
            "yazilim": "Rhino 3D + AutoCAD",
            "kategori": "Yapısal Orta Kesit (Midship)",
            "gemi_tipi": "Konteyner Gemisi (Feeder / Ultra Large)",
            "aciklama": "Çift dip (double bottom) ve çift cidar (double hull) konstrüksiyonlu orta kesit ve çatışma perdesi (collision bulkhead) 3D modeli.",
            "yazar": "HNT"
        },
        {
            "dosya_adi": "DWG_Citadel_Subdivision_Bulkhead.dwg",
            "yazilim": "AutoCAD (2D)",
            "kategori": "Güvenlik & Bölmeleme",
            "gemi_tipi": "Petrol / Kimyasal Tanker & Kargo",
            "aciklama": "Yüksek riskli bölgeler için balistik kapılı Citadel güvenli oda yerleşimi ve takviyeli su geçirmez perde detayları.",
            "yazar": "HNT"
        }
    ]

def create_realistic_3d_vessel(loa, beam, draft, category, active_visual_tags, lang_code="TR"):
    depth = max(draft * 1.9, 3.0)
    half_beam = beam / 2.0
    cat_low = category.lower()

    is_commercial = any(k in cat_low for k in ["tanker", "konteyner", "dökme", "bulk", "kargo", "lng", "lpg", "ro-ro", "genel"])
    is_passenger = any(k in cat_low for k in ["kruvaziyer", "cruise", "yolcu", "feribot", "ferry"])
    is_tug = any(k in cat_low for k in ["römorkör", "tug", "offshore", "osv", "hizmet", "araştırma", "balıkçı", "askeri", "sahil"])

    nx, nz = 45, 22
    u = np.linspace(0, 1, nx)
    w = np.linspace(0, 1, nz)
    U, W = np.meshgrid(u, w)

    if is_commercial or is_passenger:
        beam_x = np.where(U < 0.22, 0.55 + 0.45 * np.sin((U / 0.22) * (np.pi / 2)),
                 np.where(U < 0.78, 1.0, np.cos(((U - 0.78) / 0.22) * (np.pi / 2)) ** 0.75))
        bilge_power = 0.22
    elif is_tug:
        beam_x = np.sin(np.pi * (0.15 + 0.75 * U)) ** 0.65
        bilge_power = 0.35
    else:
        beam_x = np.where(U < 0.30, 0.68 + 0.32 * np.sin((U / 0.30) * (np.pi / 2)),
                 np.cos(((U - 0.30) / 0.70) * (np.pi / 2)) ** 0.85)
        bilge_power = 0.45

    section_y = (W ** bilge_power) * (1.0 + 0.08 * W * (U ** 2))
    sheer = depth * (1.0 + 0.14 * (U ** 2.4) + 0.04 * ((1 - U) ** 2))
    keel_z = np.where(U > 0.82, draft * 0.45 * (((U - 0.82) / 0.18) ** 1.6), 0.0)
    stem_rake = np.where((U > 0.85) & (W > 0.3), (U - 0.85) * 0.35 * loa * (W - 0.3), 0.0)

    X = U * loa + stem_rake
    Y = half_beam * beam_x * section_y
    Z = keel_z + W * (sheer - keel_z)

    fig = go.Figure()

    hull_color = [[0, '#0B132B'], [0.45, '#1E3A8A'], [1, '#64748B']]
    fig.add_trace(go.Surface(x=X, y=Y, z=Z, colorscale=hull_color, opacity=0.55, showscale=False, name=t("Tekne Gövdesi (Sancak)", lang_code)))
    fig.add_trace(go.Surface(x=X, y=-Y, z=Z, colorscale=hull_color, opacity=0.55, showscale=False, name=t("Tekne Gövdesi (İskele)", lang_code)))

    deck_x = np.vstack([X[-1, :], X[-1, :]])
    deck_y = np.vstack([-Y[-1, :], Y[-1, :]])
    deck_z = np.vstack([Z[-1, :], Z[-1, :]])
    fig.add_trace(go.Surface(x=deck_x, y=deck_y, z=deck_z, colorscale=[[0, '#CBD5E1'], [1, '#94A3B8']], opacity=0.55, showscale=False, name=t("Ana Güverte", lang_code)))

    tr_y = np.vstack([-Y[:, 0], Y[:, 0]])
    tr_z = np.vstack([Z[:, 0], Z[:, 0]])
    tr_x = np.zeros_like(tr_y)
    fig.add_trace(go.Surface(x=tr_x, y=tr_y, z=tr_z, colorscale=[[0, '#0F172A'], [1, '#334155']], opacity=0.80, showscale=False, name=t("Kıç Ayna (Transom)", lang_code)))

    def add_box(x0, x1, y0, y1, z0, z1, color, opacity, name_tr):
        bx = [x0, x1, x1, x0, x0, x1, x1, x0]
        by = [y0, y0, y1, y1, y0, y0, y1, y1]
        bz = [z0, z0, z0, z0, z1, z1, z1, z1]
        i = [7, 0, 0, 0, 4, 4, 6, 6, 4, 0, 3, 2]
        j = [3, 4, 1, 2, 5, 6, 5, 2, 0, 1, 6, 3]
        k = [0, 7, 2, 3, 6, 7, 1, 1, 5, 5, 7, 6]
        fig.add_trace(go.Mesh3d(x=bx, y=by, z=bz, i=i, j=j, k=k, color=color, opacity=opacity, name=t(name_tr, lang_code), hoverinfo="name", showlegend=True))

    if is_passenger:
        add_box(loa * 0.12, loa * 0.82, -half_beam * 0.82, half_beam * 0.82, depth, depth + max(4.5, beam * 0.42), "#F8FAFC", 0.42, "Yolcu Güverteleri")
    elif is_commercial:
        add_box(loa * 0.08, loa * 0.24, -half_beam * 0.78, half_beam * 0.78, depth, depth + max(2.8, beam * 0.28), "#E2E8F0", 0.45, "Kıç Üst Yapı & Köprüüstü")
    elif is_tug:
        add_box(loa * 0.35, loa * 0.65, -half_beam * 0.65, half_beam * 0.65, depth, depth + max(2.4, beam * 0.32), "#E2E8F0", 0.45, "Kaptan Köşkü")
    else:
        add_box(loa * 0.22, loa * 0.68, -half_beam * 0.70, half_beam * 0.70, depth, depth + max(1.8, beam * 0.22), "#F8FAFC", 0.42, "Üst Yapı (Saloon)")
        add_box(loa * 0.35, loa * 0.58, -half_beam * 0.52, half_beam * 0.52, depth + max(1.8, beam * 0.22), depth + max(3.1, beam * 0.36), "#E2E8F0", 0.45, "Flybridge / Köprüüstü")

    wl_x = np.array([[-loa * 0.05, loa * 1.08], [-loa * 0.05, loa * 1.08]])
    wl_y = np.array([[-half_beam * 1.25, -half_beam * 1.25], [half_beam * 1.25, half_beam * 1.25]])
    wl_z = np.array([[draft, draft], [draft, draft]])
    fig.add_trace(go.Surface(x=wl_x, y=wl_y, z=wl_z, colorscale=[[0, '#0284C7'], [1, '#0284C7']], opacity=0.20, showscale=False, name=f"{t('Su Hattı', lang_code)} (T={draft}m)"))

    add_box(loa * 0.12, loa * 0.36, -half_beam * 0.65, half_beam * 0.65, depth * 0.12, depth * 0.78, "#DC2626", 0.65, "Makine Dairesi (Risk Zonu)")
    mid_name = "Kargo Tankları / Ambar" if is_commercial else ("Yolcu Tahliye Zonu" if is_passenger else "Batarya & Yakıt Zonu")
    add_box(loa * 0.38, loa * 0.74, -half_beam * 0.70, half_beam * 0.70, depth * 0.14, depth * 0.82, "#F59E0B", 0.55, mid_name)
    add_box(loa * 0.76, loa * 0.92, -half_beam * 0.40, half_beam * 0.40, depth * 0.25, depth * 0.90, "#10B981", 0.65, "Çatışma Perdesi & Baş Pik")

    if "escape_trunk" in active_visual_tags:
        add_box(loa * 0.26, loa * 0.31, half_beam * 0.20, half_beam * 0.48, depth * 0.15, depth * 1.35, "#06B6D4", 0.95, "[FMEA] Dikey Acil Kaçış Bacası")

    if "double_piping" in active_visual_tags:
        fig.add_trace(go.Scatter3d(
            x=[loa * 0.14, loa * 0.35], y=[0, 0], z=[depth * 0.38, depth * 0.38],
            mode="lines+markers", line=dict(color="#22C55E", width=9), marker=dict(size=5, color="#15803D"),
            name=t("[FMEA] Çift Cidarlı Yakıt Boru Hattı", lang_code)
        ))

    if "water_mist" in active_visual_tags:
        add_box(loa * 0.14, loa * 0.34, -half_beam * 0.55, half_beam * 0.55, depth * 0.72, depth * 0.82, "#38BDF8", 0.88, "[FMEA] Otomatik Su Sisi Sistemi")

    if "battery_exhaust" in active_visual_tags:
        add_box(loa * 0.48, loa * 0.54, -half_beam * 0.45, -half_beam * 0.20, depth * 0.20, depth * 1.42, "#A855F7", 0.95, "[FMEA] A-60 Batarya Odası & HF Gaz Bacası")

    if "citadel" in active_visual_tags:
        add_box(loa * 0.15, loa * 0.24, -half_beam * 0.50, half_beam * 0.50, depth * 0.85, depth * 1.25, "#2563EB", 0.92, "[FMEA] Zırhlı Citadel Güvenli Odası")

    if "anti_heeling" in active_visual_tags:
        add_box(loa * 0.42, loa * 0.68, -half_beam * 0.82, -half_beam * 0.68, depth * 0.08, depth * 0.32, "#14B8A6", 0.90, "[FMEA] Anti-Heeling Balast (İskele)")
        add_box(loa * 0.42, loa * 0.68, half_beam * 0.68, half_beam * 0.82, depth * 0.08, depth * 0.32, "#14B8A6", 0.90, "[FMEA] Anti-Heeling Balast (Sancak)")

    if "split_bus" in active_visual_tags:
        add_box(loa * 0.16, loa * 0.24, -half_beam * 0.55, half_beam * 0.55, depth * 0.45, depth * 0.65, "#EC4899", 0.90, "[FMEA] Bölünmüş Bara & UPS Odası")

    title_txt = t("3D Parametrik Ön Dizayn & Canlı FMEA Donanımları", lang_code)
    fig.update_layout(
        title=f"{title_txt}: LOA={loa}m | B={beam}m | T={draft}m",
        scene=dict(
            xaxis=dict(title=f"{t('Boy', lang_code)} X [m]", showgrid=True, zeroline=False),
            yaxis=dict(title=f"{t('Genişlik', lang_code)} Y [m]", showgrid=True, zeroline=False),
            zaxis=dict(title=f"{t('Yükseklik', lang_code)} Z [m]", showgrid=True, zeroline=False),
            aspectmode='data',
            camera=dict(eye=dict(x=-1.45, y=-1.75, z=1.18))
        ),
        margin=dict(l=0, r=0, b=0, t=38),
        height=540
    )
    return fig

def create_risk_matrix_chart(solutions_data, lang_code="TR"):
    fig = go.Figure()
    for p in range(1, 6):
        for s in range(1, 6):
            score = p * s
            color = "#22C55E" if score <= 6 else ("#FACC15" if score <= 12 else "#EF4444")
            fig.add_shape(type="rect", x0=s - 0.5, x1=s + 0.5, y0=p - 0.5, y1=p + 0.5,
                          fillcolor=color, opacity=0.35, line=dict(color="white", width=1))

    lbl_init = t("İlk", lang_code)
    lbl_fin = t("Son", lang_code)
    for i, item in enumerate(solutions_data):
        sol = item["solution"]
        prob_tr = t(item["problem"], lang_code)
        fig.add_trace(go.Scatter(
            x=[item["sev_init"], sol["sev_mitigated"]],
            y=[item["prob_init"], sol["prob_mitigated"]],
            mode="lines+markers+text",
            text=[f"M{i+1} {lbl_init}", f"M{i+1} {lbl_fin}"],
            textposition="top center",
            name=f"M{i+1}: {prob_tr[:28]}...",
            marker=dict(size=12)
        ))

    fig.update_layout(
        title=t("5x5 Dinamik FMEA Risk Matrisi (Önlem Öncesi -> Sonrası)", lang_code),
        xaxis=dict(title=t("Şiddet (Severity)", lang_code), range=[0.5, 5.5], dtick=1),
        yaxis=dict(title=t("Olasılık (Probability)", lang_code), range=[0.5, 5.5], dtick=1),
        height=420,
        margin=dict(l=20, r=20, t=40, b=20)
    )
    return fig

def create_pdf_risk_matrix_image(solutions_data, lang_code="TR"):
    fig, ax = plt.subplots(figsize=(6.5, 3.8), dpi=180)
    for p in range(1, 6):
        for s in range(1, 6):
            score = p * s
            c = "#86EFAC" if score <= 6 else ("#FDE047" if score <= 12 else "#FCA5A5")
            rect = patches.Rectangle((s - 0.5, p - 0.5), 1, 1, facecolor=c, edgecolor="white", linewidth=1.2)
            ax.add_patch(rect)
            ax.text(s, p, str(score), ha="center", va="center", fontsize=8, color="#334155", alpha=0.65)

    line_colors = ["#1E3A8A", "#0F766E", "#7C2D12", "#4338CA"]
    for i, item in enumerate(solutions_data):
        sol = item["solution"]
        col = line_colors[i % len(line_colors)]
        s1, p1 = item["sev_init"], item["prob_init"]
        s2, p2 = sol["sev_mitigated"], sol["prob_mitigated"]
        ax.annotate("", xy=(s2, p2), xytext=(s1, p1), arrowprops=dict(arrowstyle="->", color=col, lw=2.0, shrinkA=5, shrinkB=5))
        ax.scatter([s1], [p1], color="#DC2626", s=65, zorder=5, edgecolors="white")
        ax.scatter([s2], [p2], color="#15803D", s=65, zorder=5, edgecolors="white")
        ax.text(s1, p1 + 0.16, f"M{i+1} ({p1*s1})", fontsize=7.5, fontweight="bold", ha="center", color="#991B1B")
        ax.text(s2, p2 - 0.24, f"M{i+1} ({p2*s2})", fontsize=7.5, fontweight="bold", ha="center", color="#166534")

    ax.set_xlim(0.5, 5.5)
    ax.set_ylim(0.5, 5.5)
    ax.set_xticks([1, 2, 3, 4, 5])
    ax.set_yticks([1, 2, 3, 4, 5])
    ax.set_xlabel("Siddet (Severity)" if lang_code == "TR" else "Severity (S)", fontsize=9, fontweight="bold")
    ax.set_ylabel("Olasilik (Probability)" if lang_code == "TR" else "Probability (P)", fontsize=9, fontweight="bold")
    ax.set_title("5x5 Dinamik FMEA Risk Matrisi" if lang_code == "TR" else "5x5 Dynamic FMEA Risk Matrix", fontsize=10.5, fontweight="bold", pad=10)
    plt.tight_layout()
    img_buf = io.BytesIO()
    plt.savefig(img_buf, format="png", dpi=180)
    plt.close(fig)
    img_buf.seek(0)
    return img_buf

def generate_detailed_pdf_report(vessel_info, hydro_stats, reg_df, matched_df, solutions_data, stab_impact, gz_res, fsa_res, class_advice, hazard_alert, used_sources, lang_code="TR"):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=38)
    styles = getSampleStyleSheet()
    body_style = ParagraphStyle("CustomBody", parent=styles["Normal"], fontSize=8.8, leading=12.5, spaceAfter=5)
    sub_style = ParagraphStyle("CustomSub", parent=styles["Heading3"], fontSize=10, textColor=colors.HexColor("#1E3A8A"), spaceBefore=7, spaceAfter=3)
    elements = []

    is_tr = (lang_code == "TR")
    rep_lang = "TR" if is_tr else "EN"

    elements.append(Paragraph(pdf_safe_text("SAFETY-BY-DESIGN MUHENDISLIK RISK, GZ STABILITE & FSA RAPORU" if is_tr else "SAFETY-BY-DESIGN ENGINEERING RISK, GZ STABILITY & FSA REPORT"), styles["Title"]))
    elements.append(Paragraph(pdf_safe_text(f"{'Gelistirici & Telif' if is_tr else 'Developer & Copyright'}: {COPYRIGHT_OWNER} | {'Tarih' if is_tr else 'Date'}: {datetime.now().strftime('%d.%m.%Y %H:%M')} | {'Proje' if is_tr else 'Project'}: {vessel_info['name']}"), body_style))
    elements.append(HRFlowable(width="100%", thickness=1.5, color=colors.HexColor("#0F172A")))
    elements.append(Spacer(1, 8))

    elements.append(Paragraph(pdf_safe_text("1. Gemi Parametreleri, Hidrostatik Oranlar ve Stabilite (GM / GZ) Etkisi" if is_tr else "1. Vessel Particulars, Hydrostatic Ratios & Transverse Stability (GM / GZ)"), styles["Heading2"]))
    spec_data = [
        ["Kategori" if is_tr else "Category", clean_tr(t(vessel_info["category"], rep_lang)), "Klas Kurulusu" if is_tr else "Class Society", clean_tr(t(vessel_info["class_society"], rep_lang))],
        ["LOA / Beam / Draft", f"{vessel_info['loa']}m / {vessel_info['beam']}m / {vessel_info['draft']}m", "Deplasman / GT" if is_tr else "Displacement / GT", f"{vessel_info['displacement']}t / {vessel_info['gt']} GT"],
        ["Blok Katsayisi (CB)" if is_tr else "Block Coeff. (CB)", f"{hydro_stats['cb']:.3f}", "L/B & B/T", f"{hydro_stats['lb']:.2f} / {hydro_stats['bt']:.2f}"],
        ["Sevk / Yakit" if is_tr else "Propulsion / Fuel", clean_tr(t(vessel_info["propulsion"], rep_lang)), "Operasyon Bolgesi" if is_tr else "Operating Area", clean_tr(t(vessel_info["operating_area"], rep_lang))],
        ["FMEA Ek Agirlik" if is_tr else "FMEA Added Weight", f"+{stab_impact['added_kg']} kg (dT: +{stab_impact['delta_t_mm']:.1f} mm)", "dKB / dBMT / dKG", f"{stab_impact['delta_kb_cm']:+.2f} / {stab_impact['delta_bm_cm']:+.2f} / {stab_impact['delta_kg_cm']:+.2f} cm"],
        ["Net Enine dGMT" if is_tr else "Net Transverse dGMT", f"{stab_impact['delta_gm_cm']:+.2f} cm (GM1: {gz_res['gm1']:.2f}m)", "IMO IS Code Durumu" if is_tr else "IMO IS Code Status", "UYGUN (PASS)" if gz_res["all_passed"] else "KRITIK (CHECK)"],
        ["Toplam CAPEX (USD)" if is_tr else "Total CAPEX (USD)", f"${fsa_res['total_capex']:,.0f}", "IMO FSA GCAF Endeksi" if is_tr else "IMO FSA GCAF Index", f"${fsa_res['gcaf_musd']:.2f}M (ALARP: {'OK' if fsa_res['is_alarp'] else 'HIGH'})"]
    ]
    t_spec = Table(spec_data, colWidths=[110, 140, 110, 140])
    t_spec.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#E2E8F0")),
        ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#E2E8F0")),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("PADDING", (0, 0), (-1, -1), 4)
    ]))
    elements.append(t_spec)
    elements.append(Spacer(1, 8))

    if class_advice:
        elements.append(Paragraph(pdf_safe_text(f"{'Klas Kurulusu Rehberi' if is_tr else 'Classification Society Guidance'} ({vessel_info['class_society']}):"), sub_style))
        elements.append(Paragraph(pdf_safe_text(class_advice), body_style))

    if hazard_alert:
        elements.append(Paragraph(pdf_safe_text(hazard_alert[1]), sub_style))
        elements.append(Paragraph(pdf_safe_text(hazard_alert[2]), body_style))

    elements.append(Paragraph(pdf_safe_text("2. Uluslararasi Mevzuat Uygunluk Matrisi" if is_tr else "2. International Statutory Compliance Matrix (SOLAS / MARPOL / ICLL)"), styles["Heading2"]))
    reg_data = [["Mevzuat / Kod" if is_tr else "Convention / Code", "Durum" if is_tr else "Status", "Esik" if is_tr else "Threshold", "Tasarim Gereksinimi" if is_tr else "Design Requirement"]]
    for _, r in reg_df.iterrows():
        reg_data.append([clean_tr(t(r["Mevzuat / Kod"], rep_lang)), clean_tr(t(r["Durum"], rep_lang)), clean_tr(t(r["Eşik Kriteri"], rep_lang)), clean_tr(t(r["Tasarım Gereksinimi"], rep_lang))])
    t_reg = Table(reg_data, colWidths=[125, 75, 110, 190])
    t_reg.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F172A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("PADDING", (0, 0), (-1, -1), 4)
    ]))
    elements.append(t_reg)
    elements.append(Spacer(1, 8))

    elements.append(Paragraph(pdf_safe_text("3. Emsal Deniz Kazalari ve Kok Neden Analizi" if is_tr else "3. Precedent Marine Casualties & Root Cause Forensics"), styles["Heading2"]))
    acc_data = [["ID / Kaynak" if is_tr else "ID / Source", "Gemi & Boy" if is_tr else "Vessel & LOA", "Kaza Tipi & Bolge" if is_tr else "Incident & Zone", "Siddet" if is_tr else "Severity"]]
    for _, r in matched_df.head(12).iterrows():
        acc_data.append([
            clean_tr(f"{r['incident_id']}\n({r['source'][:22]})"),
            clean_tr(f"{r['vessel_name'][:26]}\nLOA: {r['loa']}m"),
            clean_tr(f"{t(r['incident_type'], rep_lang)[:34]}\n{t(r['critical_zone'], rep_lang)[:28]}"),
            clean_tr(t(r["severity"], rep_lang))
        ])
    t_acc = Table(acc_data, colWidths=[95, 120, 225, 60])
    t_acc.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F172A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.whitesmoke, colors.white]),
        ("PADDING", (0, 0), (-1, -1), 4)
    ]))
    elements.append(t_acc)
    elements.append(Spacer(1, 6))

    elements.append(Paragraph(pdf_safe_text("4. FMEA Tasarim Onlemleri ve Risk Azaltimi" if is_tr else "4. FMEA Design Mitigations & Dynamic Risk Reduction"), styles["Heading2"]))
    sol_data = [["Ariza Modu" if is_tr else "Failure Mode", "Secilen Cozum" if is_tr else "Selected Mitigation", "Ilk->Son" if is_tr else "Init->Fin", "Agirlik" if is_tr else "Weight", "CAD Referans" if is_tr else "CAD Ref"]]
    for item in solutions_data:
        sol_data.append([
            clean_tr(t(item["problem"], rep_lang)[:36] + "..."),
            clean_tr(t(item["solution"]["name"], rep_lang)[:42] + "..."),
            f"{item['r1']}->{item['r2']}",
            f"+{item['solution']['weight_kg']} kg",
            clean_tr(item["solution"]["cad_referans"])
        ])
    t_sol = Table(sol_data, colWidths=[125, 160, 50, 50, 115])
    t_sol.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A8A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("PADDING", (0, 0), (-1, -1), 4)
    ]))
    elements.append(t_sol)
    elements.append(Spacer(1, 8))

    elements.append(Paragraph(pdf_safe_text("5. 5x5 Dinamik FMEA Risk Matrisi" if is_tr else "5. 5x5 Dynamic FMEA Risk Matrix Visualization"), styles["Heading2"]))
    matrix_img_buf = create_pdf_risk_matrix_image(solutions_data, rep_lang)
    elements.append(RLImage(matrix_img_buf, width=430, height=250))

    elements.append(Spacer(1, 8))
    elements.append(Paragraph(pdf_safe_text("6. Referans Veri Bankalari" if is_tr else "6. Referenced Casualty Databases & Sources"), styles["Heading2"]))
    elements.append(Paragraph(pdf_safe_text(", ".join(used_sources)), body_style))

    doc.build(elements, onFirstPage=lambda c, d: draw_pdf_footer(c, d, rep_lang), onLaterPages=lambda c, d: draw_pdf_footer(c, d, rep_lang))
    buffer.seek(0)
    return buffer

def generate_excel_report(vessel_info, hydro_stats, reg_df, matched_df, solutions_data, stab_impact, gz_res, fsa_res, lang_code="TR"):
    wb = openpyxl.Workbook()
    ws1 = wb.active
    is_tr = (lang_code == "TR")
    rep_lang = "TR" if is_tr else "EN"
    ws1.title = "FMEA & Stabilite" if is_tr else "FMEA & Stability"

    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    notice = (
        f"© 2026 {COPYRIGHT_OWNER} – Safety-by-Design Maritime Platform. Tüm Hakları Saklıdır."
        if is_tr else f"© 2026 {COPYRIGHT_OWNER} – Safety-by-Design Maritime Platform. All Rights Reserved."
    )
    ws1.append(["Telif & Geliştirici" if is_tr else "Copyright & Developer", notice, "Tarih" if is_tr else "Date", datetime.now().strftime("%d.%m.%Y %H:%M")])
    ws1.append(["Gemi Adı" if is_tr else "Vessel Name", vessel_info["name"], "Kategori" if is_tr else "Category", t(vessel_info["category"], rep_lang), "Klas" if is_tr else "Class", t(vessel_info["class_society"], rep_lang)])
    ws1.append(["LOA (m)", vessel_info["loa"], "CB / L/B / B/T", f"{hydro_stats['cb']:.3f} / {hydro_stats['lb']:.2f} / {hydro_stats['bt']:.2f}", "Bölge" if is_tr else "Area", t(vessel_info["operating_area"], rep_lang)])
    ws1.append(["Ek Ağırlık (kg)" if is_tr else "Added Weight (kg)", stab_impact["added_kg"], "Paralel Batma dT (mm)" if is_tr else "Sinkage dT (mm)", round(stab_impact["delta_t_mm"], 2), "Net dGM_T (cm)", round(stab_impact["delta_gm_cm"], 2)])
    ws1.append(["Max GZ (m)", round(gz_res["max_gz"], 3), "Area 0-30° (m.rad)", round(gz_res["area_0_30"], 4), "Total CAPEX (USD)", fsa_res["total_capex"]])
    ws1.append([])

    headers = (
        ["Kritik Arıza Modu", "Seçilen Çözüm", "İlk Risk", "Nihai Risk", "Azalım (%)", "Maliyet Etkisi", "Ağırlık (kg)", "CAD Referans"]
        if is_tr else ["Critical Failure Mode", "Selected Mitigation", "Initial Risk", "Mitigated Risk", "Reduction (%)", "Cost Impact", "Weight (kg)", "CAD Reference"]
    )
    ws1.append(headers)
    for cell in ws1[7]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for item in solutions_data:
        sol = item["solution"]
        ws1.append([t(item["problem"], rep_lang), t(sol["name"], rep_lang), item["r1"], item["r2"], item["reduction"], t(sol["maliyet_etkisi"], rep_lang), sol["weight_kg"], sol["cad_referans"]])

    ws2 = wb.create_sheet("IMO IS Code & FSA")
    ws2.append(list(gz_res["criteria_df"].columns))
    for cell in ws2[1]:
        cell.fill = header_fill
        cell.font = header_font
    for _, row in gz_res["criteria_df"].iterrows():
        ws2.append(list(row.values))
    ws2.append([])
    ws2.append(list(fsa_res["df"].columns))
    for _, row in fsa_res["df"].iterrows():
        ws2.append(list(row.values))

    ws3 = wb.create_sheet("Mevzuat" if is_tr else "Statutory Compliance")
    reg_tr_df = t_df(reg_df, rep_lang)
    ws3.append(list(reg_tr_df.columns))
    for cell in ws3[1]:
        cell.fill = header_fill
        cell.font = header_font
    for _, row in reg_tr_df.iterrows():
        ws3.append(list(row.values))

    ws4 = wb.create_sheet("Emsal Kazalar" if is_tr else "Precedent Casualties")
    ws4.append(list(matched_df.columns))
    for cell in ws4[1]:
        cell.fill = header_fill
        cell.font = header_font
    for _, row in matched_df.iterrows():
        ws4.append(list(row.values))

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# STREAMLIT ARAYÜZ
# ==========================================
st.set_page_config(page_title="Safety-by-Design Maritime Platform", page_icon="⚓", layout="wide")

if "cad_library" not in st.session_state:
    st.session_state["cad_library"] = get_default_cad_library()
else:
    for item in st.session_state["cad_library"]:
        if item.get("yazar") == "PRU-SNAME Naval Eng. Library":
            item["yazar"] = "HNT"

top_left, top_right = st.columns([3.4, 1.0])
with top_right:
    lang_code = st.radio(
        "🌍 Dil / Language",
        options=["TR", "EN"],
        format_func=lambda x: "🇹🇷 Türkçe" if x == "TR" else "🇬🇧 English",
        horizontal=True,
        key="base_lang_radio"
    )

copyright_str = f"© 2026 {COPYRIGHT_OWNER} – Safety-by-Design Maritime Platform. {t('Tüm Hakları Saklıdır.', lang_code)}"

with st.sidebar:
    st.header(t("🗄️ Canlı Kaza Veri Bankası", lang_code))
    use_live_rss = st.toggle(t("🌐 Resmi Kurum & Kaza Akışlarını Otomatik Çek", lang_code), value=True)
    if st.button(t("🔄 Veri Bankalarını Şimdi Güncelle", lang_code)):
        st.cache_data.clear()
        st.rerun()

    st.markdown("---")
    st.subheader(t("📂 Harici Veri Seti Yükle", lang_code))
    uploaded_file = st.file_uploader(t("CSV veya Excel (.xlsx) Dosyası Seçin", lang_code), type=["csv", "xlsx"])

    sample_csv = pd.DataFrame(get_base_database()).to_csv(index=False).encode("utf-8")
    st.download_button(
        label=t("📥 Örnek Veri Şablonunu İndir (CSV)", lang_code),
        data=sample_csv,
        file_name="ornek_kaza_veritabani.csv",
        mime="text/csv"
    )

    st.markdown("---")
    st.subheader(t("📚 Bağlı Resmi Veri Kaynakları", lang_code))
    st.caption(
        "- **IMO GISIS:** Global Integrated Shipping Information System\n"
        "- **EMSA EMCIP:** European Marine Casualty Information Platform\n"
        "- **UK MAIB:** Marine Accident Investigation Branch\n"
        "- **US NTSB / USCG:** Marine Accident Reports & MISLE\n"
        "- **Safety4Sea / USCG:** Alternative Fuel & Global Casualty Feeds\n"
        "- **UKMTO / MSCIO:** Maritime Security & Conflict Advisories"
    )

    st.markdown("---")
    st.caption(copyright_str)

df_list = [
    pd.DataFrame(get_base_database()),
    get_expanded_casualty_records(lang_code)
]

if use_live_rss:
    with st.spinner(t("UK MAIB, IMO GISIS, EMSA EMCIP ve NTSB kaynaklarından güncel kaza kayıtları çekiliyor...", lang_code)):
        live_records = sync_live_casualty_databases()
        if live_records:
            df_list.append(pd.DataFrame(live_records))
            st.sidebar.success(f"+{len(live_records)} {t('canlı kayıt senkronize edildi.', lang_code)}")

if uploaded_file is not None:
    try:
        raw_df = pd.read_csv(uploaded_file) if uploaded_file.name.endswith(".csv") else pd.read_excel(uploaded_file)
        norm_df = normalize_uploaded_df(raw_df)
        df_list.append(norm_df)
        st.sidebar.success(f"+{len(norm_df)} {t('harici kayıt veri tabanına eklendi.', lang_code)}")
    except Exception as e:
        st.sidebar.error(f"Error: {e}")

df_all = pd.concat(df_list, ignore_index=True)
if "case_id" in df_all.columns:
    df_all["incident_id"] = df_all["incident_id"].fillna(df_all["case_id"])
if "agency" in df_all.columns:
    df_all["source"] = df_all["source"].fillna(df_all["agency"])
if "sea_area" in df_all.columns:
    df_all["operating_area"] = df_all["operating_area"].fillna(df_all["sea_area"])
df_all["vessel_name"] = df_all["vessel_name"].fillna(df_all["vessel_category"] + " (" + df_all["incident_id"].astype(str) + ")")
df_all["incident_id"] = df_all["incident_id"].fillna("ADV-001").astype(str)
df_all["source"] = df_all["source"].fillna("IMO / EMSA").astype(str)
df_all["severity"] = df_all["severity"].fillna("Yüksek").astype(str)
df_all["critical_zone"] = df_all["critical_zone"].fillna("Makine & Yakıt Sistemi").astype(str)
df_all["loa"] = df_all["loa"].fillna(45.0)
df_all = df_all.drop_duplicates(subset=["vessel_name", "incident_type"])
solutions_catalog = get_solutions_catalog()

with top_left:
    st.title(f"⚓ Safety-by-Design: {t('Gemi Kaza Analitiği & Karar Destek Platformu', lang_code)}")
    st.caption(
        f"{t('Aktif Veri Tabanı', lang_code)}: **{len(df_all)}** | "
        f"{t('CAD Kütüphanesi', lang_code)}: **{len(st.session_state['cad_library'])}** | "
        f"{t('Tam Hidrostatik ΔGMT, GZ Eğrisi & Dinamik FMEA Aktif', lang_code)}"
    )

with st.expander(t("ℹ️ Proje Hakkında, Teknik Metodoloji & Geliştirme Yol Haritası", lang_code)):
    if lang_code == "TR":
        st.write("Safety-by-Design, gemi ve yat inşasında ön dizayn (preliminary design) aşamasındaki mühendislik kararlarını uluslararası deniz kazası verileri, klas kuralları ve hidrostatik/intakt/hasarlı stabilite hesaplarıyla birleştiren Python ve Streamlit tabanlı bir karar destek platformudur.")
        st.write("Sistem; temel tekne boyutlarından Blok Katsayısı (CB), narinlik oranları (L/B, B/T), 0°–70° GZ doğrultucu moment eğrisi (IMO 2008 IS Code Simpson alan kontrolü), Weather Criterion (b/a >= 1), alternatif yakıt gaz yayılımı, SOLAS II-2 yangın yükü ve AutoCAD .dxf blok ihracını tek bir mühendislik iş akışında sunar.")
    else:
        st.write("Safety-by-Design is a Python and Streamlit-based naval architecture decision-support platform integrating preliminary ship/yacht design parameters with marine casualty forensics, classification society rules, intact (GZ curve / IMO 2008 IS Code / Weather Criterion), and damaged stability calculations.")
        st.write("For user-selected FMEA mitigations, the engineering engine evaluates net transverse metacentric height shift (ΔGMT), IMO Formal Safety Assessment (FSA) CAPEX/OPEX/GCAF cost-effectiveness, alternative fuel dispersion, SOLAS II-2 fire load, and live AutoCAD .dxf export within a unified workflow.")

presets = get_preset_scenarios()
preset_keys_tr = list(presets.keys())
preset_display_map = {t(k, lang_code): k for k in preset_keys_tr}
selected_preset_disp = st.selectbox(t("⚡ Hızlı Başlangıç: Hazır Mühendislik Vaka Senaryosu Yükle", lang_code), options=list(preset_display_map.keys()))
preset = presets[preset_display_map[selected_preset_disp]]

st.write("---")

# 1. GEMİ VE TASARIM PARAMETRELERİ
st.subheader(t("1. Gemi, Klas ve Tasarım Parametreleri", lang_code))
col1, col2, col3 = st.columns(3)

cat_options_tr = [
    "Yat & Süperyat / Megayat",
    "Yelkenli Yat & Katamaran",
    "Konteyner Gemisi (Feeder / Ultra Large)",
    "Petrol / Kimyasal Tanker",
    "LNG / LPG Gaz Tankeri",
    "Dökme Yük Gemisi (Bulk Carrier)",
    "Genel Kargo / Çok Amaçlı Gemi (MPV)",
    "Ro-Ro / Araba Taşıyıcı (PCTC)",
    "Kruvaziyer / Yolcu Gemisi & Feribot",
    "Offshore Destek Gemisi (OSV / PSV / AHTS)",
    "Römorkör & Liman Hizmet Gemisi (Tug)",
    "Balıkçı & Araştırma Gemisi",
    "Askeri & Sahil Güvenlik Gemisi",
    "Otonom / İnsansız Deniz Aracı (USV)",
    "Diğer (Manuel Giriş)"
]
class_options_tr = ["Seçilmedi (Belirtilmedi)", "DNV", "ABS", "Lloyd's Register (LR)", "Bureau Veritas (BV)", "Türk Loydu (TL)", "RINA", "ClassNK", "Diğer (Manuel Giriş)"]
prop_options_tr = [
    "Hibrit / Dizel-Elektrik (Hybrid / Diesel-Electric)",
    "Çift Dizel (Twin Diesel High/Medium-Speed)",
    "Ağır Devirli Dizel (2-Zamanlı Ana Makine)",
    "Tam Elektrikli / Lityum Batarya",
    "LNG Çift Yakıtlı (Dual-Fuel)",
    "Metanol Çift Yakıtlı (Dual-Fuel)",
    "Amonyak / Hidrojen Yakıt Hücresi",
    "Azimuth Thruster / Pod Sevk Sistemi",
    "Su Jeti (Waterjet) Sevk Sistemi",
    "Diğer (Manuel Giriş)"
]
area_options_tr = [
    "Açık Deniz / Okyanus (Unrestricted)",
    "Akdeniz / Ege Kıyıları (Coastal)",
    "Kuzey Denizi & Baltık (ECA Bölgesi)",
    "Kızıldeniz & Babülmendep Boğazı (Çatışma Riski)",
    "Karadeniz & Azak Denizi (Savaş/Mayın Riski)",
    "Hürmüz Boğazı & Basra Körfezi (Yüksek Risk)",
    "Gine Körfezi & Malakka Boğazı (Deniz Haydutluğu)",
    "Arktik / Buzul Suları (Polar Code)",
    "İç Sular / Liman & Boğaz Geçişleri",
    "Diğer (Manuel Giriş)"
]

cat_map = {t(x, lang_code): x for x in cat_options_tr}
cls_map = {t(x, lang_code): x for x in class_options_tr}
prop_map = {t(x, lang_code): x for x in prop_options_tr}
area_map = {t(x, lang_code): x for x in area_options_tr}

with col1:
    vessel_name = st.text_input(t("Gemi / Proje Adı", lang_code), value=preset["name"] if preset else "M/Y Boreas 34")
    default_cat_idx = cat_options_tr.index(preset["category"]) if (preset and preset["category"] in cat_options_tr) else 0
    cat_choice_disp = st.selectbox(t("Deniz Aracı Ana Kategorisi", lang_code), options=list(cat_map.keys()), index=default_cat_idx)
    cat_choice_tr = cat_map[cat_choice_disp]
    if cat_choice_tr == "Diğer (Manuel Giriş)":
        custom_cat = st.text_input(t("Deniz Aracı Kategorisini Yazın", lang_code), placeholder="...")
        vessel_category = custom_cat.strip() if custom_cat.strip() else "Genel Deniz Aracı"
    else:
        vessel_category = cat_choice_tr

    loa = st.number_input(t("Tam Boy (LOA) [Metre]", lang_code), min_value=3.0, max_value=450.0, value=float(preset["loa"]) if preset else 34.0, step=0.5)
    beam = st.number_input(t("Genişlik (Beam) [Metre]", lang_code), min_value=1.0, max_value=75.0, value=float(preset["beam"]) if preset else 7.6, step=0.1)

with col2:
    draft = st.number_input(t("Su Çekimi (Draft) [Metre]", lang_code), min_value=0.3, max_value=25.0, value=float(preset["draft"]) if preset else 1.9, step=0.05)
    displacement = st.number_input(t("Deplasman [Ton]", lang_code), min_value=1.0, max_value=400000.0, value=float(preset["displacement"]) if preset else 185.0, step=1.0)
    gross_tonnage = st.number_input(t("Groston (GT)", lang_code), min_value=1, max_value=300000, value=int(preset["gt"]) if preset else 240, step=10)

    default_cls_idx = class_options_tr.index(preset["class_society"]) if (preset and preset["class_society"] in class_options_tr) else 0
    cls_choice_disp = st.selectbox(t("Klas Kuruluşu (İsteğe Bağlı)", lang_code), options=list(cls_map.keys()), index=default_cls_idx)
    cls_choice_tr = cls_map[cls_choice_disp]
    if cls_choice_tr == "Diğer (Manuel Giriş)":
        custom_class = st.text_input(t("Klas Kuruluşu Adını Yazın", lang_code), placeholder="Korean Register (KR)")
        selected_class = custom_class.strip() if custom_class.strip() else "Seçilmedi (Belirtilmedi)"
    else:
        selected_class = cls_choice_tr

with col3:
    default_prop_idx = prop_options_tr.index(preset["propulsion"]) if (preset and preset["propulsion"] in prop_options_tr) else 0
    prop_choice_disp = st.selectbox(t("Sevk / Yakıt Tipi", lang_code), options=list(prop_map.keys()), index=default_prop_idx)
    prop_choice_tr = prop_map[prop_choice_disp]
    if prop_choice_tr == "Diğer (Manuel Giriş)":
        custom_prop = st.text_input(t("Sevk / Yakıt Tipini Yazın", lang_code), placeholder="Tri-Fuel")
        propulsion = custom_prop.strip() if custom_prop.strip() else "Çift Dizel"
    else:
        propulsion = prop_choice_tr

    default_area_idx = area_options_tr.index(preset["operating_area"]) if (preset and preset["operating_area"] in area_options_tr) else 0
    area_choice_disp = st.selectbox(t("Operasyon / Seyir Bölgesi", lang_code), options=list(area_map.keys()), index=default_area_idx)
    area_choice_tr = area_map[area_choice_disp]
    if area_choice_tr == "Diğer (Manuel Giriş)":
        custom_area = st.text_input(t("Operasyon Bölgesini Yazın", lang_code), placeholder="...")
        operating_area = custom_area.strip() if custom_area.strip() else "Açık Deniz / Okyanus (Unrestricted)"
    else:
        operating_area = area_choice_tr

hydro_stats = analyze_hydrostatic_ratios(loa, beam, draft, displacement, vessel_category, lang_code)
reg_df = get_regulatory_compliance_table(loa, gross_tonnage, vessel_category, propulsion)

m_col1, m_col2, m_col3, m_col4 = st.columns(4)
m_col1.metric(t("Blok Katsayısı (CB)", lang_code), f"{hydro_stats['cb']:.3f}")
m_col2.metric(t("Boy / En (L/B)", lang_code), f"{hydro_stats['lb']:.2f}")
m_col3.metric(t("En / Su Çekimi (B/T)", lang_code), f"{hydro_stats['bt']:.2f}")
solas_val = t("ZORUNLU (>=500 GT)", lang_code) if gross_tonnage >= 500 else t("Ulusal / Yat Kodu", lang_code)
m_col4.metric(t("SOLAS Durumu", lang_code), solas_val)

for w_msg in hydro_stats["warnings"]:
    st.warning(f"📐 {w_msg}")

hazard_alert = check_operational_hazards(operating_area, lang_code)
if hazard_alert:
    if hazard_alert[0] == "CRITICAL":
        st.error(f"**⚠️ {hazard_alert[1]}**\n\n{hazard_alert[2]}")
    else:
        st.warning(f"**🟠 {hazard_alert[1]}**\n\n{hazard_alert[2]}")

class_advice = get_class_rule_advice(selected_class, vessel_category, lang_code)
if class_advice:
    st.info(f"🏛️ **{selected_class}:** {class_advice}")

with st.expander(t("📜 Uluslararası Mevzuat & Kural Eşik Kontrol Listesi (SOLAS / MARPOL / ICLL / IS Code)", lang_code)):
    st.dataframe(t_df(reg_df, lang_code), use_container_width=True, hide_index=True)

# AKILLI TASARIM NOTU EŞLEŞTİRİCİ (NLP)
with st.expander(t("🧠 Akıllı Tasarım Notu & Kök Neden Eşleştirici (NLP Analizi)", lang_code)):
    design_brief = st.text_area(
        "Tasarım özelliklerini serbest metin olarak yazın (örn: 'Baş tarafta lityum batarya odası, yüksek üst yapı, Kızıldeniz seferi')"
        if lang_code == "TR"
        else "Describe specific design features in free text (e.g., 'Forward lithium battery room, high superstructure, Red Sea transit')",
        placeholder="Örn: Hibrit tahrik, lityum batarya bankası, yüksek basınçlı yakıt hattı..."
    )
    if design_brief.strip():
        nlp_res = smart_match_design_notes(design_brief, df_all, lang_code)
        if nlp_res["detected_tags"]:
            st.success(f"**{'Tespit Edilen Risk Temaları' if lang_code == 'TR' else 'Detected Risk Themes'}:** `{', '.join(t_list(nlp_res['detected_tags'], lang_code))}`")
            for rec in nlp_res["recommendations"]:
                st.write(f"- {t(rec, lang_code)}")
            if not nlp_res["matched_df"].empty:
                st.caption("En Yakın Emsal Kaza Kayıtları / Closest Precedent Casualties:")
                st.dataframe(nlp_res["matched_df"][["incident_id", "vessel_name", "incident_type", "root_cause", "source"]], use_container_width=True, hide_index=True)
        else:
            st.info("Daha spesifik teknik terimler (batarya, yakıt, Kızıldeniz, stabilite vb.) girerek eşleştirme yapabilirsiniz." if lang_code == "TR" else "Enter technical keywords (battery, fuel, Red Sea, stability, etc.) for automated matching.")

st.write("---")

# DİNAMİK KAZA FİLTRELEME
cat_keyword = vessel_category.split("/")[0].split("(")[0].strip()
prop_keyword = propulsion.split("/")[0].split("(")[0].strip()
matched = df_all[
    (df_all["vessel_category"].str.contains(cat_keyword, case=False, na=False)) |
    (df_all["propulsion"].str.contains(prop_keyword, case=False, na=False))
]
if hazard_alert and hazard_alert[0] == "CRITICAL":
    war_cases = df_all[df_all["root_cause"].str.contains("Çatışma bölgesi", case=False, na=False)]
    matched = pd.concat([matched, war_cases]).drop_duplicates(subset=["vessel_name", "incident_type"])
if hydro_stats["bt"] < 2.5 or "konteyner" in vessel_category.lower():
    stab_cases = df_all[df_all["root_cause"].str.contains("GM", case=False, na=False)]
    matched = pd.concat([matched, stab_cases]).drop_duplicates(subset=["vessel_name", "incident_type"])
if matched.empty:
    matched = df_all.copy()

# 2. EMSAL KAZALAR
st.subheader(f"{t('2. Eşleşen Emsal Kaza Kayıtları', lang_code)} ({len(matched)})")
for idx, row in matched.head(15).iterrows():
    inc_type_tr = t(row['incident_type'], lang_code)
    with st.expander(f"🚨 [{row['incident_id']}] {row['vessel_name']} ({row['loa']}m) - {inc_type_tr} [{row['source']}]"):
        st.write(f"**{t('Kök Neden', lang_code)}:** {t(row['root_cause'], lang_code)}")
        st.write(f"**{t('Kritik Bölge', lang_code)}:** `{t(row['critical_zone'], lang_code)}` | **{t('Şiddet', lang_code)}:** :red[{t(row['severity'], lang_code)}]")
        st.caption(t(row['summary_report'], lang_code))

st.write("---")

# 3. DİNAMİK FMEA, STABİLİTE BÜTÇESİ, GZ EĞRİSİ, HASARLI STABİLİTE & IMO FSA
st.subheader(t("3. Dinamik FMEA Karar Destek, Stabilite Bütçesi, GZ Eğrisi & IMO FSA Maliyet Analizi", lang_code))

active_root_causes = matched["root_cause"].unique().tolist()
filtered_catalog = {k: v for k, v in solutions_catalog.items() if k in active_root_causes}
if not filtered_catalog:
    filtered_catalog = solutions_catalog

selected_solutions_data = []
for idx, (rc, options) in enumerate(filtered_catalog.items()):
    st.markdown(f"**{t('Kritik Arıza Modu', lang_code)} {idx+1}:** *{t(rc, lang_code)}*")
    opt_disp_map = {t(opt["name"], lang_code): opt for opt in options}
    chosen_disp = st.radio(f"Sel_{idx+1}", options=list(opt_disp_map.keys()), key=f"rad_{idx}", label_visibility="collapsed")
    chosen_opt = opt_disp_map[chosen_disp]

    prob_init, sev_init = calculate_dynamic_risk_score(rc, chosen_opt, matched, hydro_stats, hazard_alert)
    r1 = prob_init * sev_init
    r2 = chosen_opt["prob_mitigated"] * chosen_opt["sev_mitigated"]
    reduction = round(((r1 - r2) / r1) * 100, 1)

    c1, c2, c3 = st.columns([2, 2, 1])
    with c1:
        gains_translated = t_list(chosen_opt["firsatlar"], lang_code)
        extra_class_note = f"\n- **{selected_class}:** {t('İlgili klas kural setine göre plan onayı gerektirir.', lang_code)}" if selected_class != "Seçilmedi (Belirtilmedi)" else ""
        st.success(f"**✅ {t('Kazanımlar & Klas Uyumu:', lang_code)}**\n- " + "\n- ".join(gains_translated) + extra_class_note)
    with c2:
        risks_translated = t_list(chosen_opt["riskler"], lang_code)
        st.warning(f"**⚠️ {t('Tasarım Riskleri & Maliyet:', lang_code)}**\n- " + "\n- ".join(risks_translated))
    with c3:
        st.metric(t("Dinamik Risk Düşüşü", lang_code), f"{r1} ➔ {r2}", delta=f"-%{reduction}")
        st.caption(f"P: {prob_init}➔{chosen_opt['prob_mitigated']} | S: {sev_init}➔{chosen_opt['sev_mitigated']}\n+{chosen_opt['weight_kg']} kg | `{chosen_opt['cad_referans']}`")
    selected_solutions_data.append({
        "problem": rc, "solution": chosen_opt,
        "prob_init": prob_init, "sev_init": sev_init,
        "r1": r1, "r2": r2, "reduction": reduction
    })
    st.write("")

depth_est = max(draft * 1.9, 3.0)
stab_impact = compute_true_hydrostatic_gm_impact(loa, beam, draft, displacement, depth_est, hydro_stats["cb"], selected_solutions_data)
gz_res = compute_gz_curve_and_is_code(loa, beam, draft, displacement, hydro_stats["cb"], stab_impact["delta_gm_cm"], lang_code)
fsa_res = compute_fsa_cost_benefit_analysis(displacement, selected_solutions_data, lang_code)

st.markdown(f"#### ⚖️ {t('Tam Hidrostatik Stabilite Bütçesi', lang_code)} ($\\Delta GM_T = \\Delta KB + \\Delta BM_T - \\Delta KG$)")
s_col1, s_col2, s_col3, s_col4, s_col5 = st.columns(5)
s_col1.metric(t("Toplam Ek Ağırlık", lang_code), f"+{stab_impact['added_kg']} kg", delta=f"ΔT: +{stab_impact['delta_t_mm']:.1f} mm", delta_color="off")
s_col2.metric(t("Yüzme Merkezi (ΔKB)", lang_code), f"{stab_impact['delta_kb_cm']:+.2f} cm")
s_col3.metric(t("Metasantr Yarıçapı (ΔBMT)", lang_code), f"{stab_impact['delta_bm_cm']:+.2f} cm")
s_col4.metric(t("Ağırlık Merkezi (ΔKG)", lang_code), f"{stab_impact['delta_kg_cm']:+.2f} cm", delta_color="inverse")
s_col5.metric(t("Net Enine GM (ΔGMT)", lang_code), f"{stab_impact['delta_gm_cm']:+.2f} cm")

# 4 SEKMELİ İLERİ MÜHENDİSLİK ANALİZ PANELİ
tab_fmea_mat, tab_gz_curve, tab_flooding, tab_fsa_cost = st.tabs([
    "🎯 5x5 FMEA Risk Matrisi" if lang_code == "TR" else "🎯 5x5 FMEA Risk Matrix",
    "📈 GZ Doğrultucu Moment Eğrisi (IMO IS Code)" if lang_code == "TR" else "📈 GZ Righting Lever Curve (IMO IS Code)",
    "🌊 Hasarlı Stabilite & Kompartıman Su Alma" if lang_code == "TR" else "🌊 Damaged Stability & Compartment Flooding",
    "💰 CAPEX / OPEX & IMO FSA Maliyet-Fayda" if lang_code == "TR" else "💰 CAPEX / OPEX & IMO FSA Cost-Benefit"
])

with tab_fmea_mat:
    st.plotly_chart(create_risk_matrix_chart(selected_solutions_data, lang_code), use_container_width=True)

with tab_gz_curve:
    gz_c1, gz_c2 = st.columns([1.6, 1.0])
    with gz_c1:
        st.plotly_chart(gz_res["fig"], use_container_width=True)
    with gz_c2:
        st.markdown(f"**{'IMO 2008 Intact Stability (IS Code) Kriter Kontrolü' if lang_code == 'TR' else 'IMO 2008 Intact Stability (IS Code) Verification'}**")
        st.dataframe(gz_res["criteria_df"], use_container_width=True, hide_index=True)
        if gz_res["all_passed"]:
            st.success("Tüm IMO 2008 IS Code doğrultucu kol kriterleri sağlanıyor." if lang_code == "TR" else "All IMO 2008 IS Code righting lever criteria are satisfied.")
        else:
            st.error("Dikkat: Bazı IMO IS Code stabilite kriterleri sınır değerin altında!" if lang_code == "TR" else "Warning: One or more IMO IS Code criteria fall below mandatory limits!")

with tab_flooding:
    comp_labels = {
        "engine_room": "Makine Dairesi Yaralanması (Engine Room Flooding)" if lang_code == "TR" else "Engine Room Compartment Flooding",
        "forepeak": "Baş Pik / Çatışma Perdesi Yaralanması (Forepeak)" if lang_code == "TR" else "Forepeak / Collision Bulkhead Flooding",
        "cargo_mid": "Orta Kargo / Batarya Bölmesi Yaralanması (Midship)" if lang_code == "TR" else "Midship Cargo / Battery Compartment Flooding",
        "aft_steering": "Kıç Dümen Dairesi Yaralanması (Aft Steering Gear)" if lang_code == "TR" else "Aft Steering Gear Compartment Flooding"
    }
    selected_comp = st.selectbox(
        "Simüle Edilecek Su Geçirmez Kompartımanı Seçin (Kayıp Sephiye Yöntemi)" if lang_code == "TR" else "Select Watertight Compartment for Lost-Buoyancy Simulation",
        options=list(comp_labels.keys()),
        format_func=lambda k: comp_labels[k]
    )
    flood_res = simulate_compartment_flooding(loa, beam, draft, displacement, hydro_stats["cb"], selected_comp, lang_code=lang_code)
    f_c1, f_c2, f_c3, f_c4 = st.columns(4)
    f_c1.metric("Alınan Su Ağırlığı" if lang_code == "TR" else "Flooded Water Mass", f"{flood_res['flooded_ton']:.1f} t")
    f_c2.metric("Paralel Batma" if lang_code == "TR" else "Parallel Sinkage", f"+{flood_res['sinkage_cm']:.1f} cm")
    f_c3.metric("Hasarlı Trim" if lang_code == "TR" else "Damaged Trim", f"{flood_res['trim_m']:.2f} m", delta=flood_res["trim_dir"], delta_color="off")
    f_c4.metric("Kalan Fribord" if lang_code == "TR" else "Remaining Freeboard", f"{flood_res['remaining_freeboard']:.2f} m")

    if flood_res["is_safe"]:
        st.success(f"{'Tekne hasarlı durumda pozitif fribordunu koruyor' if lang_code == 'TR' else 'Vessel maintains positive reserve freeboard'} (Baş/Fwd T={flood_res['draft_fwd']:.2f}m | Kıç/Aft T={flood_res['draft_aft']:.2f}m).")
    else:
        st.error(f"{'KRİTİK: Güverte kenarı batma sınırı (Margin Line) aşıldı! Ek su geçirmez perde bölmelemesi gerekli.' if lang_code == 'TR' else 'CRITICAL: Margin line submerged! Additional watertight subdivision bulkheads required.'}")

with tab_fsa_cost:
    fs_c1, fs_c2, fs_c3 = st.columns(3)
    fs_c1.metric("Toplam Ekipman & Tersane CAPEX" if lang_code == "TR" else "Total Retrofit CAPEX", f"${fsa_res['total_capex']:,.0f}")
    fs_c2.metric("Yıllık Bakım + Yakıt Farkı (OPEX)" if lang_code == "TR" else "Annual Maint. + Fuel Penalty (OPEX)", f"${fsa_res['total_annual_opex']:,.0f} / {'yıl' if lang_code == 'TR' else 'yr'}")
    fs_c3.metric("IMO FSA GCAF Endeksi", f"${fsa_res['gcaf_musd']:.2f} M", delta="ALARP Uygun (<=3.5M)" if fsa_res["is_alarp"] else "Yüksek Maliyet (>3.5M)")
    st.dataframe(fsa_res["df"], use_container_width=True, hide_index=True)

st.write("---")

# 4. GERÇEKÇİ 3D MODEL VE ÇİFT HARİTA
st.subheader(t("4. Canlı FMEA Donanımlı 3D Ön Dizayn Modeli & Küresel Kaza Haritaları", lang_code))
active_visual_tags = [item["solution"]["visual_tag"] for item in selected_solutions_data]

tab3d, tabmap_emsal, tabmap_global = st.tabs([
    t("🚢 3D Parametrik Ön Dizayn & Canlı FMEA Donanımları", lang_code),
    t("📍 Emsal Kaza Koordinat Haritası", lang_code),
    t("🔥 Genel Kaza Yoğunluk Dünya Haritası", lang_code)
])

with tab3d:
    st.caption(t("Mühendislik Notu: Bu 3D model ön dizayn yerleşim doğrulaması içindir; detaylı endaze yüzeyleri için 5. bölümdeki Maxsurf/Rhino/DXF modelleri kullanılmalıdır.", lang_code))
    vessel_3d_fig = create_realistic_3d_vessel(loa, beam, draft, vessel_category, active_visual_tags, lang_code)
    st.plotly_chart(vessel_3d_fig, use_container_width=True)

with tabmap_emsal:
    view_state = pdk.ViewState(latitude=float(matched["lat"].mean()), longitude=float(matched["lon"].mean()), zoom=2.3, pitch=25)
    layer = pdk.Layer(
        "ScatterplotLayer",
        data=matched,
        get_position="[lon, lat]",
        get_color="[220, 38, 38, 210]",
        get_radius=130000,
        pickable=True
    )
    st.pydeck_chart(pdk.Deck(
        layers=[layer],
        initial_view_state=view_state,
        tooltip={"text": "{incident_id} - {vessel_name}\n{incident_type}\n{critical_zone}\n{source}"}
    ))

with tabmap_global:
    df_density = get_global_density_points()
    heat_layer = pdk.Layer(
        "HeatmapLayer",
        data=df_density,
        get_position="[lon, lat]",
        get_weight="weight",
        radiusPixels=45,
        intensity=1.2,
        threshold=0.1
    )
    global_view = pdk.ViewState(latitude=25.0, longitude=25.0, zoom=1.4, pitch=0)
    st.pydeck_chart(pdk.Deck(layers=[heat_layer], initial_view_state=global_view))

st.write("---")

# 5. AUTOCAD (.DXF/.DWG) / RHINO / MAXSURF ÇİZİM KÜTÜPHANESİ & CANLI DXF GÖRÜNTÜLEYİCİ
st.subheader(t("5. AutoCAD (.DXF/.DWG) / Rhino / Maxsurf Çizim Kütüphanesi & Canlı DXF Görüntüleyici", lang_code))

recommended_cads = list(dict.fromkeys([item["solution"]["cad_referans"] for item in selected_solutions_data]))
st.info(f"💡 **{t('Aktif Senaryo İçin Önerilen Referans CAD Çizimleri:', lang_code)}** `{', '.join(recommended_cads)}`")

tab_cad_list, tab_dxf_viewer, tab_cad_upload = st.tabs([
    t("📐 Mevcut Çizim Kütüphanesi & Öneriler", lang_code),
    t("🔍 Canlı AutoCAD (.DXF) En Kesit / Model Görüntüleyici", lang_code),
    t("⬆️ Yeni CAD / Model Dosyası Yükle", lang_code)
])

with tab_cad_list:
    df_cad = pd.DataFrame(st.session_state["cad_library"])
    software_filter = st.multiselect(
        t("Yazılıma Göre Filtrele", lang_code),
        options=df_cad["yazilim"].unique().tolist(),
        default=df_cad["yazilim"].unique().tolist()
    )
    filtered_cad = df_cad[df_cad["yazilim"].isin(software_filter)]
    st.dataframe(t_df(filtered_cad, lang_code), use_container_width=True, hide_index=True)

with tab_dxf_viewer:
    dxf_upload = st.file_uploader(
        "Bilgisayarınızdan bir AutoCAD .dxf dosyası yükleyerek 3D/2D teknik çizim geometrisini inceleyin"
        if lang_code == "TR"
        else "Upload an AutoCAD .dxf file to inspect its 3D/2D geometric entities interactively",
        type=["dxf"],
        key="live_dxf_uploader"
    )
    if dxf_upload is not None:
        dxf_fig, dxf_err = parse_dxf_to_3d_plotly(dxf_upload.read(), dxf_upload.name, lang_code)
        if dxf_err:
            st.error(dxf_err)
        elif dxf_fig is not None:
            st.plotly_chart(dxf_fig, use_container_width=True)

with tab_cad_upload:
    with st.form("cad_upload_form", clear_on_submit=True):
        u_col1, u_col2 = st.columns(2)
        with u_col1:
            cad_file = st.file_uploader(t("CAD Dosyası Seçin (.dwg, .dxf, .3dm, .msd, .step)", lang_code), type=["dwg", "dxf", "3dm", "msd", "step", "igs"])
            cad_software = st.selectbox(t("Tasarım Yazılımı", lang_code), options=["AutoCAD (2D/3D)", "Rhino 3D (.3dm)", "Maxsurf Modeler (.msd)", "SolidWorks / STEP"])
            cad_cat = st.selectbox(t("Tasarım Kategorisi", lang_code), options=t_list(["Tekne Formu & Hidrostatik", "Yapısal & Yangın Güvenliği", "Makine & Boru Donatım", "Hibrit & Batarya Sistemleri", "Genel Yerleşim (GA)"], lang_code))
        with u_col2:
            cad_ship_type = st.text_input(t("Uygun Gemi Tipi", lang_code), value=t(vessel_category, lang_code))
            cad_author = st.text_input(t("Hazırlayan Mühendis / Kurum", lang_code), value="", placeholder=t("Adınızı veya kurumunuzu yazın...", lang_code))
            cad_desc = st.text_area(t("Teknik Açıklama & Kural Uyumu", lang_code), placeholder="...")

        submitted_cad = st.form_submit_button(t("Kütüphaneye Ekle", lang_code))
        if submitted_cad:
            if not cad_author.strip():
                st.error(t("Lütfen 'Hazırlayan Mühendis / Kurum' alanını doldurun.", lang_code))
            else:
                fname = cad_file.name if cad_file is not None else f"Custom_Design_{len(st.session_state['cad_library'])+1}.dwg"
                st.session_state["cad_library"].append({
                    "dosya_adi": fname,
                    "yazilim": cad_software,
                    "kategori": cad_cat,
                    "gemi_tipi": cad_ship_type,
                    "aciklama": cad_desc if cad_desc else t("Kullanıcı tarafından eklenen mühendislik çizimi.", lang_code),
                    "yazar": cad_author.strip()
                })
                st.success(f"`{fname}` {t('başarıyla CAD kütüphanesine eklendi!', lang_code)}")
                st.rerun()

st.write("---")

# 6. İLERİ KLAS ONAYI, ALTERNATİF YAKITLAR, YANGIN YÜKÜ & DXF/PDF MERKEZİ
st.subheader("6. İleri Klas Onayı, Alternatif Yakıtlar, Yangın Yükü & DXF/PDF Merkezi" if lang_code == "TR" else "6. Advanced Class Approval, Alternative Fuels, Fire Load & DXF/PDF Hub")

adv_tabs = st.tabs([
    "🌬️ IMO Weather Criterion (b/a >= 1)",
    "⚗️ Alternatif Yakıt & Gaz Yayılımı" if lang_code == "TR" else "⚗️ Alternative Fuel & Gas Dispersion",
    "🔥 SOLAS II-2 Yangın Yükü & ASET/RSET" if lang_code == "TR" else "🔥 SOLAS II-2 Fire Load & ASET/RSET",
    "🏛️ Klas Kuralları & Ön-Onay PDF" if lang_code == "TR" else "🏛️ Class Rules & Pre-Approval PDF",
    "📐 Özel Maliyet FSA & 2D DXF Export" if lang_code == "TR" else "📐 Custom Cost FSA & 2D DXF Export"
])

with adv_tabs[0]:
    wc1, wc2 = st.columns([1, 2])
    with wc1:
        wind_area = st.number_input("Yanal Rüzgar Alanı Aw [m²]" if lang_code == "TR" else "Lateral Wind Area Aw [m²]", value=float(round(loa * draft * 1.45, 1)), step=5.0)
        wind_z = st.number_input("Rüzgar Kolu Z [m]" if lang_code == "TR" else "Wind Lever Z [m]", value=float(round(draft * 1.85, 2)), step=0.1)
        wc_res = compute_imo_weather_criterion(loa, beam, draft, displacement, gz_res["gm1"], wind_area, wind_z, lang_code)
        st.metric("Enerji Oranı (b / a)", f"{wc_res['energy_ratio']:.2f}", "UYGUN (>= 1.0)" if wc_res["passed"] else "KRİTİK (< 1.0)")
        st.metric("Statik Rüzgar Yatma Açısı (φ0)", f"{wc_res['phi0_deg']:.1f}°", "Sınır <= 16.0°")
    with wc2:
        st.plotly_chart(wc_res["fig"], use_container_width=True)

with adv_tabs[1]:
    af1, af2, af3 = st.columns(3)
    with af1:
        af_fuel = st.selectbox("Yakıt / Enerji Tipi" if lang_code == "TR" else "Fuel / Energy System", ["Metanol (Methanol - CH3OH)", "Amonyak (Ammonia - NH3)", "LNG (Metan - CH4)", "Lityum-İyon Batarya (HF / CO Off-Gas)"])
    with af2:
        af_vol = st.number_input("Mahal Hacmi [m³]" if lang_code == "TR" else "Compartment Volume [m³]", value=120.0, step=10.0)
        af_leak = st.number_input("Sızıntı Debisi [kg/s]" if lang_code == "TR" else "Leak Rate [kg/s]", value=0.04, step=0.01, format="%.2f")
    with af3:
        af_ach = st.slider("Mekanik Havalandırma [ACH]" if lang_code == "TR" else "Mechanical Ventilation [ACH]", 10, 60, 35)
    af_res = simulate_alternative_fuel_dispersion(af_fuel, af_vol, af_leak, af_ach, lang_code)
    m1, m2, m3 = st.columns(3)
    m1.metric("LEL Oranı (%)" if lang_code == "TR" else "LEL Ratio (%)", f"%{af_res['lel_ratio_pct']:.1f}", "Güvenli (< %25)" if af_res["is_compliant"] else "Patlama Riski!")
    m2.metric("Tehlikeli Bölge Yarıçapı" if lang_code == "TR" else "Hazardous Zone Radius", f"{af_res['hazard_radius_m']} m")
    m3.metric("Mevcut / Gerekli Debi" if lang_code == "TR" else "Actual / Required Flow", f"{af_res['actual_flow_m3_h']:.0f} / {af_res['req_flow_m3_h']:.0f} m³/h")

with adv_tabs[2]:
    fl1, fl2, fl3 = st.columns(3)
    with fl1:
        fl_space = st.selectbox("Mahal Tipi" if lang_code == "TR" else "Space Type", ["Makine Dairesi (Engine Room)", "Batarya / Hibrit Güç Odası (Battery Room)", "Yaşam Mahalli / Salon (Accommodation)", "Yakıt Hazırlık Odası (Fuel Prep Room)"])
    with fl2:
        fl_area = st.number_input("Mahal Alanı [m²]" if lang_code == "TR" else "Compartment Area [m²]", value=45.0, step=5.0)
        fl_crew = st.number_input("Mahaldeki Personel Sayısı" if lang_code == "TR" else "Crew Count in Space", value=4, step=1)
    with fl3:
        fl_trunk = st.checkbox("A-60 Dikey Kaçış Bacası Var" if lang_code == "TR" else "A-60 Escape Trunk Installed", value=True)
        fl_mist = st.checkbox("Water Mist Söndürme Var" if lang_code == "TR" else "Water Mist System Installed", value=True)
    fl_res = compute_fire_load_and_evacuation(fl_space, fl_area, fl_crew, fl_trunk, fl_mist, lang_code)
    k1, k2, k3 = st.columns(3)
    k1.metric("Yangın Yükü Yoğunluğu" if lang_code == "TR" else "Fire Load Density", f"{fl_res['fire_load_mj_m2']} MJ/m²", f"Toplam {fl_res['total_fire_load_gj']:.1f} GJ")
    k2.metric("ASET vs RSET Süresi" if lang_code == "TR" else "ASET vs RSET Time", f"{fl_res['aset_s']}s / {fl_res['rset_s']}s")
    k3.metric("Tahliye Güvenlik Marjı" if lang_code == "TR" else "Evacuation Safety Margin", f"+{fl_res['safety_margin_s']} sn", "UYGUN" if fl_res["is_safe"] else "YETERSİZ")

with adv_tabs[3]:
    rules_df = get_class_society_rules(selected_class, propulsion, active_visual_tags, lang_code)
    st.dataframe(rules_df, use_container_width=True, hide_index=True)
    class_pdf_bytes = build_engineering_approval_pdf(
        vessel_name, vessel_category, selected_class, propulsion,
        loa, beam, draft, displacement,
        gz_res, wc_res, fsa_res, rules_df
    )
    if class_pdf_bytes:
        st.download_button(
            label="📄 Kurumsal Klas Ön-Onay & Stabilite Sertifika Raporunu İndir (PDF)" if lang_code == "TR" else "📄 Download Class Pre-Approval & Stability Report (PDF)",
            data=class_pdf_bytes,
            file_name=f"Class_PreApproval_{clean_tr(vessel_name).replace(' ', '_')}.pdf",
            mime="application/pdf"
        )

with adv_tabs[4]:
    c1, c2 = st.columns(2)
    with c1:
        labor_mult = st.slider("Tersane İşçilik & Ekipman Maliyet Çarpanı" if lang_code == "TR" else "Shipyard Labor & Outfitting Multiplier", 0.6, 2.0, 1.0, 0.05)
        mgo_price = st.number_input("Güncel MGO Yakıt Fiyatı [USD / Ton]" if lang_code == "TR" else "Current MGO Fuel Price [USD / Ton]", value=820.0, step=10.0)
        custom_fsa = compute_custom_fsa_analysis(displacement, selected_solutions_data, labor_mult, mgo_price, lang_code)
        st.metric("Özelleştirilmiş CAPEX" if lang_code == "TR" else "Custom CAPEX", f"${custom_fsa['total_capex']:,.0f}")
        st.metric("Özelleştirilmiş Yıllık OPEX" if lang_code == "TR" else "Custom Annual OPEX", f"${custom_fsa['total_annual_opex']:,.0f} / {'yıl' if lang_code == 'TR' else 'yr'}")
        st.metric("Güncel IMO FSA GCAF", f"${custom_fsa['gcaf_musd']:.2f} M")
    with c2:
        st.info("Seçilen FMEA emniyet donanımlarını (A-60 Kaçış Bacası, Çift Cidarlı Yakıt Borusu, Batarya Odası) gemi en kesitine blok olarak yerleştirip gerçek AutoCAD .DXF dosyası olarak indirebilirsiniz." if lang_code == "TR" else "Export a real AutoCAD .DXF midship section drawing automatically populated with your selected FMEA safety retrofits.")
        dxf_out = generate_equipped_midship_dxf(beam, depth_est, draft, active_visual_tags)
        if dxf_out:
            st.download_button(
                label="📐 FMEA Donanımlı En Kesit Çizimini İndir (.DXF)" if lang_code == "TR" else "📐 Download FMEA-Equipped Midship Section (.DXF)",
                data=dxf_out,
                file_name=f"Midship_Safety_Layout_{clean_tr(vessel_name).replace(' ', '_')}.dxf",
                mime="application/dxf"
            )

st.write("---")

# 7. DETAYLI MÜHENDİSLİK RAPOR ÇIKTILARI
st.subheader(t("7. Detaylı Mühendislik Rapor Çıktıları (PDF & Excel)", lang_code))
vessel_info = {
    "name": vessel_name, "category": vessel_category,
    "class_society": selected_class,
    "loa": loa, "beam": beam, "draft": draft,
    "displacement": displacement, "gt": gross_tonnage,
    "propulsion": propulsion, "operating_area": operating_area
}
used_sources = sorted(df_all["source"].dropna().astype(str).unique().tolist()) + ["UKMTO / MSCIO", "IHS Sea-Web"]
col_pdf, col_xls = st.columns(2)
with col_pdf:
    pdf_buf = generate_detailed_pdf_report(vessel_info, hydro_stats, reg_df, matched, selected_solutions_data, stab_impact, gz_res, fsa_res, class_advice, hazard_alert, used_sources, lang_code)
    st.download_button(
        label=t("📄 Detaylı Mühendislik & Hidrostatik Raporunu İndir (PDF)", lang_code),
        data=pdf_buf,
        file_name=f"SafetyByDesign_Report_{clean_tr(vessel_name).replace(' ', '_')}.pdf",
        mime="application/pdf",
        use_container_width=True
    )

with col_xls:
    xls_buf = generate_excel_report(vessel_info, hydro_stats, reg_df, matched, selected_solutions_data, stab_impact, gz_res, fsa_res, lang_code)
    st.download_button(
        label=t("📊 FMEA, Mevzuat ve Kaza Veri Tablosunu İndir (Excel)", lang_code),
        data=xls_buf,
        file_name=f"SafetyByDesign_{clean_tr(vessel_name).replace(' ', '_')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

st.write("---")
st.markdown(f"<div style='text-align: center; color: #64748B; font-size: 0.85rem;'>{copyright_str}</div>", unsafe_allow_html=True)

# -*- coding: utf-8 -*-
"""
generate_tutorial_report.py
Script untuk menghasilkan Laporan Praktikum Tutorial Streamlit Bab I & II
berdasarkan dataset Cleveland Heart Disease (CRISP-DM notebook).
Output:
1. LAPORAN_TUTORIAL_BAB1-2_HEART_DISEASE.pdf (ReportLab - high quality typography & tables)
2. LAPORAN_TUTORIAL_BAB1-2_HEART_DISEASE.docx (python-docx - editable Word format)
"""

import os
import sys
from pathlib import Path

import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

import reportlab
from reportlab.lib.pagesizes import A4
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether, Preformatted, HRFlowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfgen import canvas

# ==============================================================================
# 1. REPORTLAB NUMBERED CANVAS (RUNNING HEADER & FOOTER)
# ==============================================================================
class NumberedCanvas(canvas.Canvas):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._saved_page_states = []

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self.draw_page_decorations(num_pages)
            super().showPage()
        super().save()

    def draw_page_decorations(self, page_count):
        # Jangan gambar header/footer pada Cover (halaman 1) dan lembar pemisah (halaman 2)
        if self._pageNumber > 2:
            self.saveState()
            self.setFont("Helvetica", 8)
            self.setFillColor(colors.HexColor("#64748b"))
            
            # Header
            self.drawString(54, 802, "LAPORAN PRAKTIKUM IMPLEMENTASI DASAR STREAMLIT — BAB I & II")
            self.drawRightString(541, 802, "CLEVELAND HEART DISEASE")
            self.setStrokeColor(colors.HexColor("#cbd5e1"))
            self.setLineWidth(0.6)
            self.line(54, 796, 541, 796)
            
            # Footer
            page_text = f"Halaman {self._pageNumber} dari {page_count}"
            self.drawString(54, 34, "Teknik Informatika · Fakultas Ilmu Komputer · Universitas Pamulang")
            self.drawRightString(541, 34, page_text)
            self.setStrokeColor(colors.HexColor("#cbd5e1"))
            self.setLineWidth(0.6)
            self.line(54, 44, 541, 44)
            
            self.restoreState()

# ==============================================================================
# 2. FUNGSI PEMBANTU REPORTLAB
# ==============================================================================
def create_pdf_report(filename):
    doc = SimpleDocTemplate(
        filename,
        pagesize=A4,
        leftMargin=54,
        rightMargin=54,
        topMargin=54,
        bottomMargin=54
    )
    
    styles = getSampleStyleSheet()
    
    # Custom styles
    cover_title = ParagraphStyle(
        "CoverTitle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=18,
        leading=24,
        textColor=colors.HexColor("#0f172a"),
        alignment=1, # Center
        spaceAfter=15
    )
    
    cover_subtitle = ParagraphStyle(
        "CoverSubtitle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=17,
        textColor=colors.HexColor("#1e3a8a"),
        alignment=1,
        spaceAfter=25
    )
    
    cover_meta = ParagraphStyle(
        "CoverMeta",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=10,
        leading=16,
        textColor=colors.HexColor("#334155"),
        alignment=1,
        spaceAfter=6
    )
    
    h1 = ParagraphStyle(
        "H1_Style",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=13,
        leading=17,
        textColor=colors.HexColor("#0f172a"),
        spaceBefore=12,
        spaceAfter=6,
        keepWithNext=True
    )
    
    h2 = ParagraphStyle(
        "H2_Style",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=10.5,
        leading=14.5,
        textColor=colors.HexColor("#1e293b"),
        spaceBefore=10,
        spaceAfter=5,
        keepWithNext=True
    )
    
    h3 = ParagraphStyle(
        "H3_Style",
        parent=styles["Heading3"],
        fontName="Helvetica-Bold",
        fontSize=9.5,
        leading=13.5,
        textColor=colors.HexColor("#334155"),
        spaceBefore=8,
        spaceAfter=4,
        keepWithNext=True
    )
    
    body = ParagraphStyle(
        "Body_Style",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=9,
        leading=13,
        textColor=colors.HexColor("#1e293b"),
        alignment=4, # Justify
        spaceBefore=2,
        spaceAfter=4
    )
    
    bullet = ParagraphStyle(
        "Bullet_Style",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9,
        leading=13,
        textColor=colors.HexColor("#1e293b"),
        leftIndent=14,
        spaceBefore=2,
        spaceAfter=2
    )
    
    code_block = ParagraphStyle(
        "Code_Style",
        parent=styles["Normal"],
        fontName="Courier",
        fontSize=7.5,
        leading=10,
        textColor=colors.HexColor("#0f172a"),
        spaceBefore=3,
        spaceAfter=4
    )
    
    th_style = ParagraphStyle(
        "TH_Style",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=8,
        leading=10.5,
        textColor=colors.white,
        alignment=1 # Center
    )
    
    td_style = ParagraphStyle(
        "TD_Style",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8,
        leading=10.5,
        textColor=colors.HexColor("#1e293b")
    )
    
    td_bold = ParagraphStyle(
        "TD_Bold",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=8,
        leading=10.5,
        textColor=colors.HexColor("#0f172a")
    )

    td_code = ParagraphStyle(
        "TD_Code",
        parent=styles["Normal"],
        fontName="Courier",
        fontSize=7.5,
        leading=9.5,
        textColor=colors.HexColor("#0f172a")
    )

    story = []

    # --------------------------------------------------------------------------
    # HALAMAN 1: COVER
    # --------------------------------------------------------------------------
    story.append(Spacer(1, 40))
    story.append(Paragraph("LAPORAN PRAKTIKUM IMPLEMENTASI<br/>DASAR FRAMEWORK STREAMLIT", cover_title))
    story.append(Paragraph("TUTORIAL MODUL BAB 1 DAN BAB 2<br/>PADA KASUS MACHINE LEARNING KLASIFIKASI PENYAKIT JANTUNG", cover_subtitle))
    story.append(Spacer(1, 40))
    
    # Box Identitas
    story.append(Paragraph("<b>Disusun oleh : Kelompok 7</b>", cover_meta))
    story.append(Spacer(1, 10))
    story.append(Paragraph("<b>Fajar Ramadhan</b> — NIM: 241011400419", cover_meta))
    story.append(Paragraph("<b>Nofal Nurfadilah</b> — NIM: 241011402283", cover_meta))
    story.append(Paragraph("<b>Syafiq Maulana</b> — NIM: 241011401965", cover_meta))
    story.append(Spacer(1, 70))
    
    story.append(Paragraph("<b>PROGRAM STUDI TEKNIK INFORMATIKA</b>", cover_meta))
    story.append(Paragraph("<b>FAKULTAS ILMU KOMPUTER</b>", cover_meta))
    story.append(Paragraph("<b>UNIVERSITAS PAMULANG</b>", cover_meta))
    story.append(Paragraph("<b>TAHUN AKADEMIK 2026/2027</b>", cover_meta))
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 2: CATATAN & LEMBAR PENGANTAR PRAKTIKUM
    # --------------------------------------------------------------------------
    story.append(Paragraph("KATA PENGANTAR & RINGKASAN PRAKTIKUM", h1))
    story.append(Spacer(1, 8))
    story.append(Paragraph(
        "Puji dan syukur kami panjatkan ke hadirat Tuhan Yang Maha Esa atas terselesaikannya laporan praktikum ini. "
        "Laporan tutorial ini disusun untuk memenuhi tugas praktikum mata kuliah Machine Learning pada materi "
        "implementasi framework web Streamlit (Bab 1 dan Bab 2).", body))
    story.append(Paragraph(
        "Tujuan utama penugasan ini adalah mengontekstualisasikan seluruh teori, fungsi, dan komponen antarmuka yang ada "
        "pada modul pembelajaran ke dalam studi kasus nyata Machine Learning. Berbeda dengan contoh bawaan modul yang menggunakan "
        "data numerik acak sintetis (<i>random numbers</i>), laporan ini mengimplementasikan dataset klinis "
        "<b>Cleveland Heart Disease</b> yang bersumber dari UCI Machine Learning Repository.", body))
    story.append(Paragraph(
        "Melalui pendekatan ini, mahasiswa mempraktikkan secara komprehensif:", body))
    story.append(Paragraph("1. Penyiapan lingkungan virtual Python (venv) dan instalasi dependensi modern.", bullet))
    story.append(Paragraph("2. Pembuatan aplikasi pertama dan verifikasi pembacaan dataset tabular klinis.", bullet))
    story.append(Paragraph("3. Pemanfaatan seluruh elemen teks, formula matematika KaTeX/LaTeX, dan blok kode.", bullet))
    story.append(Paragraph("4. Penyajian data tabular interaktif, tabel statis, metrik klinis (KPI delta), dan editor data.", bullet))
    story.append(Paragraph("5. Visualisasi multi-grafik (scatter, bar, line, area, altair, plotly, dan heatmap korelasi).", bullet))
    story.append(Paragraph("6. Implementasi interaktivitas berbasis widget filter sidebar dan formulir inferensi model Machine Learning.", bullet))
    story.append(Paragraph("7. Tata kelola layouting modern (sidebar, columns, tabs, expander, container) serta kontrol alur aplikasi.", bullet))
    story.append(Spacer(1, 10))
    story.append(Paragraph(
        "<b>Batas Penggunaan & Disclaimer Medis:</b> Seluruh sistem antarmuka web, kode, formula, dan hasil prediksi yang disajikan "
        "dalam laporan ini ditujukan murni sebagai sarana edukasi dan pembelajaran rekayasa perangkat lunak Machine Learning. "
        "Informasi yang dihasilkan bukan merupakan diagnosis medis klinis resmi.", body))
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 3: BAB I - PENDAHULUAN & PERSIAPAN LINGKUNGAN KERJA
    # --------------------------------------------------------------------------
    story.append(Paragraph("BAB I<br/>PENDAHULUAN & PERSIAPAN LINGKUNGAN KERJA", h1))
    story.append(Spacer(1, 6))
    
    story.append(Paragraph("1.1 Deskripsi Dataset", h2))
    story.append(Paragraph(
        "Pada praktikum ini, implementasi framework Streamlit tidak menggunakan data acak buatan (<i>random dummy data</i>), "
        "melainkan dataset nyata <b>Cleveland Heart Disease</b> dari UCI Machine Learning Repository. "
        "Dataset ini merupakan standar emas (<i>benchmark dataset</i>) dalam domain machine learning kesehatan untuk kasus "
        "klasifikasi biner, yaitu memprediksi keberadaan penyakit arteri koroner berdasarkan 13 atribut klinis pasien.", body))
    story.append(Paragraph(
        "Dengan menggunakan dataset riil, visualisasi metrik, tabel interaktif, dan grafik diagnostik pada antarmuka web Streamlit "
        "memiliki nilai semantik nyata dan relevan dengan alur kerja CRISP-DM (<i>Cross-Industry Standard Process for Data Mining</i>) "
        "yang telah dirancang pada notebook kelompok.", body))
    
    story.append(Paragraph("1.1.1 Ringkasan Dataset", h3))
    
    t_summary_data = [
        [Paragraph("Aspek", th_style), Paragraph("Keterangan", th_style)],
        [Paragraph("Nama berkas", td_bold), Paragraph("processed.cleveland.data", td_style)],
        [Paragraph("Sumber data", td_bold), Paragraph("Cleveland Clinic Foundation, UCI Machine Learning Repository", td_style)],
        [Paragraph("Jumlah baris (observasi pasien)", td_bold), Paragraph("303 baris", td_style)],
        [Paragraph("Jumlah kolom (atribut)", td_bold), Paragraph("14 kolom (13 fitur masukan klinis + 1 target diagnosis)", td_style)],
        [Paragraph("Komposisi tipe kolom", td_bold), Paragraph("5 numerik kontinu/rasio, 8 kategorikal/ordinal, 1 target biner", td_style)],
        [Paragraph("Variabel target", td_bold), Paragraph("target (0 = Sehat, 1 = Positif Penyakit Jantung)", td_style)],
        [Paragraph("Kolom dengan nilai kosong (missing values)", td_bold), Paragraph("ca (4 nilai '?'), thal (2 nilai '?')", td_style)],
        [Paragraph("Tujuan analisis", td_bold), Paragraph("Skrining dini dan klasifikasi probabilitas risiko kardiovaskular", td_style)]
    ]
    t_summary = Table(t_summary_data, colWidths=[150, 337])
    t_summary.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_summary)
    story.append(Spacer(1, 8))

    story.append(Paragraph("1.1.2 Statistik Variabel Target dan Fitur Kunci", h3))
    story.append(Paragraph(
        "Distribusi kelas target pada dataset Cleveland Heart Disease menunjukkan proporsi yang cukup berimbang "
        "(<i>well-balanced</i>), sehingga tidak memerlukan teknik oversampling ekstrem seperti SMOTE.", body))
    
    t_target_data = [
        [Paragraph("Kelas Target", th_style), Paragraph("Jumlah Pasien", th_style), Paragraph("Persentase (%)", th_style), Paragraph("Interpretasi Klinis", th_style)],
        [Paragraph("0 (Negatif)", td_bold), Paragraph("164", td_style), Paragraph("54.1%", td_style), Paragraph("Diameter penyempitan koroner < 50% (Kategori Sehat)", td_style)],
        [Paragraph("1 (Positif)", td_bold), Paragraph("139", td_style), Paragraph("45.9%", td_style), Paragraph("Penyempitan koroner signifikan >= 50% (Penyakit Jantung)", td_style)],
        [Paragraph("Total", td_bold), Paragraph("303", td_bold), Paragraph("100.0%", td_bold), Paragraph("Dataset acuan lengkap Cleveland", td_style)]
    ]
    t_target = Table(t_target_data, colWidths=[80, 80, 80, 247])
    t_target.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_target)
    story.append(Spacer(1, 6))

    story.append(Paragraph(
        "<b>Temuan Diagnostik CRISP-DM:</b> Berdasarkan analisis pada notebook kelompok (<i>Final_Model_Heart_Disease(GPT).ipynb</i>):", body))
    story.append(Paragraph("• <b>Kemencengan Kolesterol (chol):</b> Koefisien skewness sebesar <b>+0.702</b> (menceng ke kanan / heavy-tailed) dengan nilai ekstrim mencapai 564 mg/dL. Oleh sebab itu, fitur ini memerlukan transformasi non-linear <i>log1p</i> dan <i>RobustScaler</i> pada pipeline pemodelan.", bullet))
    story.append(Paragraph("• <b>Uji Multikolinearitas (VIF):</b> Evaluasi Variance Inflation Factor pada 5 fitur numerik kontinu terpilih menghasilkan nilai: age=1.45, trestbps=1.17, chol=1.10, thalach=1.35, dan oldpeak=1.23. Seluruh nilai VIF < 5.0, membuktikan tidak ada multikolinearitas berbahaya.", bullet))
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 4: TABEL VARIABEL UTAMA
    # --------------------------------------------------------------------------
    story.append(Paragraph("1.1.3 Variabel Utama yang Digunakan dalam Praktikum", h3))
    story.append(Paragraph(
        "Seluruh 13 fitur prediktor dan 1 variabel target didefinisikan ke dalam tabel kamus data klinis berikut:", body))
    
    t_vars_data = [
        [Paragraph("Variabel", th_style), Paragraph("Tipe Data", th_style), Paragraph("Rentang / Nilai", th_style), Paragraph("Keterangan & Arti Klinis", th_style)],
        [Paragraph("age", td_code), Paragraph("Bilangan bulat", td_style), Paragraph("29 – 77 tahun", td_style), Paragraph("Usia kronologis pasien", td_style)],
        [Paragraph("sex", td_code), Paragraph("Kategorikal / biner", td_style), Paragraph("0 = Perempuan, 1 = Laki-laki", td_style), Paragraph("Jenis kelamin biologis", td_style)],
        [Paragraph("cp", td_code), Paragraph("Kategorikal (1–4)", td_style), Paragraph("1: Tipikal, 2: Atipikal, 3: Non-angina, 4: Asimtomatik", td_style), Paragraph("Tipe nyeri dada yang dirasakan", td_style)],
        [Paragraph("trestbps", td_code), Paragraph("Bilangan bulat", td_style), Paragraph("94 – 200 mmHg", td_style), Paragraph("Tekanan darah istirahat saat masuk RS", td_style)],
        [Paragraph("chol", td_code), Paragraph("Bilangan bulat", td_style), Paragraph("126 – 564 mg/dL", td_style), Paragraph("Kadar kolesterol serum darah", td_style)],
        [Paragraph("fbs", td_code), Paragraph("Kategorikal / biner", td_style), Paragraph("0: <= 120 mg/dL, 1: > 120 mg/dL", td_style), Paragraph("Gula darah puasa melebihi ambang diabetes", td_style)],
        [Paragraph("restecg", td_code), Paragraph("Kategorikal (0–2)", td_style), Paragraph("0: Normal, 1: Kelainan ST-T, 2: Hipertrofi ventrikel", td_style), Paragraph("Hasil elektrokardiografi istirahat", td_style)],
        [Paragraph("thalach", td_code), Paragraph("Bilangan bulat", td_style), Paragraph("71 – 202 bpm", td_style), Paragraph("Denyut jantung maksimum saat tes beban", td_style)],
        [Paragraph("exang", td_code), Paragraph("Kategorikal / biner", td_style), Paragraph("0: Tidak, 1: Ya", td_style), Paragraph("Induksi angina akibat latihan fisik", td_style)],
        [Paragraph("oldpeak", td_code), Paragraph("Bilangan desimal", td_style), Paragraph("0.0 – 6.2 mm", td_style), Paragraph("Depresi segmen ST yang dipicu latihan fisik", td_style)],
        [Paragraph("slope", td_code), Paragraph("Kategorikal (1–3)", td_style), Paragraph("1: Upsloping, 2: Flat, 3: Downsloping", td_style), Paragraph("Kemiringan segmen ST puncak latihan", td_style)],
        [Paragraph("ca", td_code), Paragraph("Kategorikal (0–3)", td_style), Paragraph("0 – 3 pembuluh darah", td_style), Paragraph("Jumlah pembuluh utama terwarnai fluoroskopi", td_style)],
        [Paragraph("thal", td_code), Paragraph("Kategorikal (3,6,7)", td_style), Paragraph("3: Normal, 6: Fixed defect, 7: Reversible defect", td_style), Paragraph("Status perfusi thallium scintigraphy", td_style)],
        [Paragraph("target", td_code), Paragraph("Biner (0 / 1)", td_style), Paragraph("0: Sehat, 1: Penyakit Jantung", td_style), Paragraph("Diagnosis ada/tidaknya penyakit jantung", td_style)]
    ]
    t_vars = Table(t_vars_data, colWidths=[65, 85, 137, 200])
    t_vars.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_vars)
    story.append(Spacer(1, 10))

    story.append(Paragraph("1.2 Instalasi Streamlit dan Library Pendukung", h2))
    story.append(Paragraph(
        "Langkah awal dalam merealisasikan sistem kecerdasan buatan berbasis web adalah menyusun lingkungan kerja terisolasi "
        "(<i>virtual environment</i>). Hal ini menjamin reproduksibilitas pustaka dan mencegah konflik antarversi paket.", body))
    
    story.append(Paragraph("1.2.1 Perangkat yang Dibutuhkan", h3))
    t_tools_data = [
        [Paragraph("Perangkat / Komponen", th_style), Paragraph("Versi / Keterangan", th_style), Paragraph("Fungsi Utama", th_style)],
        [Paragraph("Sistem Operasi", td_bold), Paragraph("Windows 10 / 11 64-bit", td_style), Paragraph("Platform sistem eksekusi lokal", td_style)],
        [Paragraph("Python Runtime", td_bold), Paragraph("Python 3.10 – 3.12 (Buku: 3.11)", td_style), Paragraph("Interpreter bahasa pemrograman", td_style)],
        [Paragraph("Visual Studio Code", td_bold), Paragraph("Versi Terbaru", td_style), Paragraph("Integrated Development Environment (IDE)", td_style)],
        [Paragraph("Web Browser", td_bold), Paragraph("Google Chrome / MS Edge", td_style), Paragraph("Rendering antarmuka pengguna Streamlit", td_style)],
        [Paragraph("Koneksi Internet", td_bold), Paragraph("Stabil", td_style), Paragraph("Pengunduhan dependensi paket PyPI", td_style)]
    ]
    t_tools = Table(t_tools_data, colWidths=[120, 140, 227])
    t_tools.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_tools)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 5: TAHAPAN INSTALASI & LIBRARY
    # --------------------------------------------------------------------------
    story.append(Paragraph("1.2.2 Tahapan Instalasi", h3))
    story.append(Paragraph(
        "Instalasi dilakukan secara bertahap melalui Terminal PowerShell atau Command Prompt pada folder kerja <code>C:\\ML\\app</code>:", body))
    
    t_install_data = [
        [Paragraph("No", th_style), Paragraph("Langkah Kerja", th_style), Paragraph("Perintah Terminal (CLI)", th_style), Paragraph("Fungsi & Luaran", th_style)],
        [Paragraph("1", td_bold), Paragraph("Menyiapkan folder kerja", td_style), Paragraph("cd C:\\ML\\app", td_code), Paragraph("Pindah ke direktori utama proyek", td_style)],
        [Paragraph("2", td_bold), Paragraph("Membuat virtual environment", td_style), Paragraph("py -3 -m venv env", td_code), Paragraph("Membuat lingkungan terisolasi 'env'", td_style)],
        [Paragraph("3", td_bold), Paragraph("Mengaktifkan environment", td_style), Paragraph(".\\env\\Scripts\\activate", td_code), Paragraph("Mengaktifkan penunjuk paket lokal", td_style)],
        [Paragraph("4", td_bold), Paragraph("Upgrade pip installer", td_style), Paragraph("python -m pip install --upgrade pip", td_code), Paragraph("Memastikan pengelola paket termutakhir", td_style)],
        [Paragraph("5", td_bold), Paragraph("Memasang framework Streamlit", td_style), Paragraph("pip install streamlit", td_code), Paragraph("Memasang pustaka server & antarmuka web", td_style)],
        [Paragraph("6", td_bold), Paragraph("Memasang pustaka sains data & ML", td_style), Paragraph("pip install pandas numpy scikit-learn joblib matplotlib seaborn", td_code), Paragraph("Pustaka manipulasi data, komputasi matriks, dan model evaluasi", td_style)],
        [Paragraph("7", td_bold), Paragraph("Memasang pustaka visualisasi interaktif", td_style), Paragraph("pip install altair plotly", td_code), Paragraph("Pustaka rendering grafik interaktif modern", td_style)]
    ]
    t_install = Table(t_install_data, colWidths=[24, 110, 180, 173])
    t_install.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_install)
    story.append(Spacer(1, 8))

    story.append(Paragraph("1.2.3 Library yang Dipasang dan Perannya", h3))
    t_lib_data = [
        [Paragraph("Pustaka (Library)", th_style), Paragraph("Peran Spesifik dalam Praktikum Cleveland Heart Disease", th_style)],
        [Paragraph("streamlit", td_code), Paragraph("Membangun dashboard analitik web interaktif berbasis Python secara reaktif.", td_style)],
        [Paragraph("pandas", td_code), Paragraph("Membaca berkas dataset 'processed.cleveland.data', membersihkan nilai '?', dan melakukan pemfilteran.", td_style)],
        [Paragraph("numpy", td_code), Paragraph("Operasi transformasi matematika matriks, normalisasi log1p, dan kalkulasi array numerik.", td_style)],
        [Paragraph("scikit-learn", td_code), Paragraph("Membangun Pipeline pemodelan (SimpleImputer, RobustScaler, OneHotEncoder, RandomForestClassifier).", td_style)],
        [Paragraph("joblib", td_code), Paragraph("Serialisasi dan pemuatan model terlatih ('model_heart_disease_best.joblib') ke dalam memori aplikasi.", td_style)],
        [Paragraph("matplotlib & seaborn", td_code), Paragraph("Menghasilkan grafik diagnostik statis seperti heatmap matriks korelasi Pearson.", td_style)],
        [Paragraph("altair & plotly", td_code), Paragraph("Menyajikan visualisasi data interaktif dengan tooltip kaya untuk eksplorasi data klinis.", td_style)]
    ]
    t_lib = Table(t_lib_data, colWidths=[110, 377])
    t_lib.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_lib)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 6: PERSIAPAN FILE KERJA & APLIKASI PERTAMA
    # --------------------------------------------------------------------------
    story.append(Paragraph("1.3 Persiapan File Kerja dan Aplikasi Pertama", h2))
    story.append(Paragraph(
        "Setelah instalasi paket sukses, langkah selanjutnya adalah menyiapkan tata letak direktori berkas proyek "
        "agar skrip Python dapat mengakses data dan model biner secara langsung.", body))
    
    story.append(Paragraph("1.3.1 Struktur Direktori Proyek", h3))
    
    tree_text = (
        "C:\\ML\\app\\\n"
        "├── .streamlit/\n"
        "│   └── config.toml                  # Konfigurasi port, tema, dan headless server\n"
        "├── assets/\n"
        "│   └── heart-pulse.svg              # Logo vektor edukasi jantung\n"
        "├── heart+disease/\n"
        "│   └── processed.cleveland.data     # Berkas dataset mentah Cleveland UCI\n"
        "├── bab2.py                          # Skrip tutorial dasar materi Bab 2 (modul)\n"
        "├── main.py                          # Skrip aplikasi komprehensif kardiovaskular\n"
        "├── model_heart_disease_best.joblib  # Pipeline model klasifikasi terbaik terpilih\n"
        "└── requirements.txt                 # Daftar seluruh dependensi pustaka Python"
    )
    story.append(Preformatted(tree_text, code_block))
    story.append(Spacer(1, 6))

    story.append(Paragraph("1.3.2 Tahapan Pembuatan Aplikasi Pertama", h3))
    t_steps_data = [
        [Paragraph("No", th_style), Paragraph("Tahapan", th_style), Paragraph("Keterangan Teknis", th_style)],
        [Paragraph("1", td_bold), Paragraph("Menempatkan dataset", td_style), Paragraph("Menyalin berkas 'processed.cleveland.data' ke dalam subfolder 'heart+disease'.", td_style)],
        [Paragraph("2", td_bold), Paragraph("Membuat skrip awal", td_style), Paragraph("Membuat berkas 'main.py' pada folder kerja utama 'C:\\ML\\app'.", td_style)],
        [Paragraph("3", td_bold), Paragraph("Menulis kode pembuka", td_style), Paragraph("Memanggil pustaka Streamlit dan mencetak judul serta identitas kelompok praktikan.", td_style)],
        [Paragraph("4", td_bold), Paragraph("Menjalankan server lokal", td_style), Paragraph("Mengeksekusi perintah 'streamlit run main.py' pada terminal.", td_style)],
        [Paragraph("5", td_bold), Paragraph("Verifikasi pada browser", td_style), Paragraph("Membuka alamat http://localhost:8501 untuk memeriksa tampilan awal aplikasi.", td_style)]
    ]
    t_steps = Table(t_steps_data, colWidths=[24, 130, 333])
    t_steps.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_steps)
    story.append(Spacer(1, 8))

    story.append(Paragraph("1.3.3 Kode main.py (Aplikasi Pertama Streamlit)", h3))
    story.append(Paragraph("Berikut adalah implementasi kode aplikasi pertama sesuai pedoman modul Bab 1:", body))
    
    code_first = (
        "import streamlit as st\n\n"
        "# Pengaturan konfigurasi halaman web\n"
        "st.set_page_config(page_title='Kardia - Heart Disease', page_icon='🫀', layout='wide')\n\n"
        "# Menampilkan judul utama dan identitas kelompok\n"
        "st.title('Aplikasi Deteksi Risiko Jantung - Kardia')\n"
        "st.write('Kelompok 7:')\n"
        "st.write('• Fajar Ramadhan (241011400419)')\n"
        "st.write('• Nofal Nurfadilah (241011402283)')\n"
        "st.write('• Syafiq Maulana (241011401965)')\n"
        "st.caption('Implementasi Framework Streamlit Bab 1 & 2 pada Dataset Cleveland Heart Disease')"
    )
    story.append(Preformatted(code_first, code_block))
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 7: PENJELASAN KODE & PENGUJIAN DATASET
    # --------------------------------------------------------------------------
    story.append(Paragraph("Penjelasan Baris Kode Aplikasi Pertama:", h3))
    t_code_desc = [
        [Paragraph("Baris Kode / Fungsi", th_style), Paragraph("Fungsi & Perilaku pada Browser", th_style)],
        [Paragraph("import streamlit as st", td_code), Paragraph("Mengimpor pustaka Streamlit dan memberi alias standar 'st'.", td_style)],
        [Paragraph("st.set_page_config(...)", td_code), Paragraph("Mengonfigurasi judul tab browser, icon tab, serta lebar halaman ('wide'). Harus dipanggil di awal.", td_style)],
        [Paragraph("st.title(...)", td_code), Paragraph("Merender teks judul berukuran besar (H1 visual) di puncak antarmuka.", td_style)],
        [Paragraph("st.write(...)", td_code), Paragraph("Menampilkan teks fleksibel (identitas kelompok, paragraf, atau objek data).", td_style)],
        [Paragraph("st.caption(...)", td_code), Paragraph("Menampilkan catatan kaki kecil bernuansa abu-abu untuk metadata dan disclaimer.", td_style)]
    ]
    t_desc = Table(t_code_desc, colWidths=[150, 337])
    t_desc.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_desc)
    story.append(Spacer(1, 8))

    story.append(Paragraph("1.3.4 Menjalankan Aplikasi", h3))
    story.append(Paragraph("Jalankan aplikasi dari terminal PowerShell:", body))
    story.append(Preformatted("streamlit run main.py", code_block))
    story.append(Paragraph(
        "Server lokal Streamlit akan aktif dan memicu peramban membuka URL <code>http://localhost:8501</code>. "
        "Bila diminta memasukkan alamat surel saat pertama kali instalasi, tekan tombol <i>Enter</i> untuk melewatinya.", body))
    story.append(Spacer(1, 8))

    story.append(Paragraph("1.3.5 Pengujian Pembacaan Dataset Cleveland (Verifikasi Awal)", h3))
    story.append(Paragraph(
        "Untuk memastikan berkas <code>processed.cleveland.data</code> dapat dibaca dengan tepat dan nilai '?' ditangani, "
        "tambahkan potongan kode pengujian berikut pada aplikasi:", body))
    
    code_test = (
        "import pandas as pd\n\n"
        "kolom = ['age', 'sex', 'cp', 'trestbps', 'chol', 'fbs', 'restecg',\n"
        "         'thalach', 'exang', 'oldpeak', 'slope', 'ca', 'thal', 'target']\n"
        "df = pd.read_csv('heart+disease/processed.cleveland.data', header=None, names=kolom, na_values='?')\n"
        "df['target'] = (df['target'] > 0).astype(int)\n\n"
        "st.subheader('Pengujian Pemuatan Dataset')\n"
        "st.write(f'Jumlah Baris: **{df.shape[0]}** | Jumlah Kolom: **{df.shape[1]}**')\n"
        "st.dataframe(df.head())"
    )
    story.append(Preformatted(code_test, code_block))
    story.append(Spacer(1, 6))

    story.append(Paragraph("Hasil yang Diharapkan pada Antarmuka Web:", h3))
    t_expected_data = [
        [Paragraph("Komponen Tampilan", th_style), Paragraph("Tampilan yang Muncul pada Halaman", th_style)],
        [Paragraph("Teks Ringkasan Dimensi", td_bold), Paragraph("Jumlah Baris: 303 | Jumlah Kolom: 14", td_style)],
        [Paragraph("Tabel Dataframe (st.dataframe)", td_bold), Paragraph("Tabel interaktif 5 baris pertama (head) menampilkan seluruh 14 kolom mulai dari age, sex, cp hingga target biner (0/1). Kolom dapat disortir dan digulir.", td_style)]
    ]
    t_exp = Table(t_expected_data, colWidths=[150, 337])
    t_exp.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_exp)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 8: TROUBLESHOOTING BAB I
    # --------------------------------------------------------------------------
    story.append(Paragraph("1.3.6 Masalah yang Sering Muncul pada Bab I dan Solusinya", h3))
    story.append(Paragraph(
        "Berdasarkan pengalaman praktik dan dokumentasi resmi, berikut adalah inventaris kendala teknis yang kerap terjadi "
        "beserta langkah pemecahannya:", body))
    
    t_trouble_data = [
        [Paragraph("Gejala Kendala / Pesan Error", th_style), Paragraph("Akar Penyebab", th_style), Paragraph("Langkah Solusi Terverifikasi", th_style)],
        [Paragraph("streamlit : The term 'streamlit' is not recognized...", td_code),
         Paragraph("Virtual environment belum diaktifkan, atau paket streamlit terpasang di path Python yang berbeda.", td_style),
         Paragraph("Jalankan .\\env\\Scripts\\activate pada terminal sebelum memanggil streamlit run.", td_style)],
        [Paragraph("File ... cannot be loaded because running scripts is disabled on this system.", td_code),
         Paragraph("Kebijakan PowerShell Windows memblokir eksekusi skrip (.ps1).", td_style),
         Paragraph("Jalankan 'Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned' atau gunakan Command Prompt (cmd).", td_style)],
        [Paragraph("FileNotFoundError: [Errno 2] No such file ...", td_code),
         Paragraph("Jalur relatif berkas 'processed.cleveland.data' salah karena terminal dibuka dari folder yang berbeda.", td_style),
         Paragraph("Pastikan terminal aktif di 'C:\\ML\\app' atau gunakan resolusi path dinamis Path(__file__).resolve().parent.", td_style)],
        [Paragraph("Network URL / Port 8501 is already in use.", td_code),
         Paragraph("Terdapat proses server Streamlit lain yang masih berjalan di latar belakang pada port 8501.", td_style),
         Paragraph("Jalankan pada port alternatif: streamlit run main.py --server.port 8502 atau matikan proses lama via Task Manager.", td_style)],
        [Paragraph("Peramban tidak otomatis terbuka saat server berjalan.", td_code),
         Paragraph("Pengaturan keamanan firewall OS atau browser default tidak terasosiasi.", td_style),
         Paragraph("Salin manual URL lokal (http://localhost:8501) dan tempelkan pada bilah alamat peramban Chrome/Edge.", td_style)]
    ]
    t_trouble = Table(t_trouble_data, colWidths=[140, 150, 197])
    t_trouble.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_trouble)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 9: BAB II - IMPLEMENTASI DASAR STREAMLIT DENGAN DATASET CLEVELAND
    # --------------------------------------------------------------------------
    story.append(Paragraph("BAB II<br/>IMPLEMENTASI DASAR STREAMLIT DENGAN DATASET CLEVELAND HEART DISEASE", h1))
    story.append(Spacer(1, 6))
    story.append(Paragraph(
        "Bab ini mempraktikkan seluruh silabus dasar materi Bab 2 dari buku panduan "
        "<i>'Buku Implementasi Machine Learning berbasis Web dengan Framework Streamlit'</i>. "
        "Perbedaan mendasar dengan buku modul: data acak buatan (<i>np.random.randn</i>) digantikan secara utuh "
        "menggunakan data klinis Cleveland Heart Disease dan model machine learning terbaik yang telah dilatih "
        "pada notebook kelompok. Praktik disusun terstruktur pada berkas <code>bab2.py</code> dan <code>main.py</code>.", body))
    
    story.append(Paragraph("2.1 Elemen Teks dan Pengaturan Judul", h2))
    story.append(Paragraph(
        "Elemen teks merupakan fondasi hierarki visual pada antarmuka Streamlit. Pustaka menyediakan fungsi spesifik "
        "mulai dari teks judul, format markdown multi-warna, teks statis, blok kode, formula matematika LaTeX, hingga garis pemisah visual.", body))
    
    t_text_data = [
        [Paragraph("Sintaks Kode Streamlit", th_style), Paragraph("Fungsi Komponen", th_style), Paragraph("Hasil Visual & Penerapan Klinis", th_style)],
        [Paragraph("st.set_page_config(...)", td_code), Paragraph("Konfigurasi global halaman", td_style), Paragraph("Judul tab: 'Dashboard Cleveland Heart Disease', layout: 'wide'.", td_style)],
        [Paragraph("st.title(...)", td_code), Paragraph("Judul paling atas (H1)", td_style), Paragraph("Mencetak judul 'Dashboard Analisis Risiko Penyakit Jantung'.", td_style)],
        [Paragraph("st.header(...)", td_code), Paragraph("Judul bagian besar (H2)", td_style), Paragraph("Membuat pemisah seksi 'Eksplorasi Dataset Cleveland'.", td_style)],
        [Paragraph("st.subheader(...)", td_code), Paragraph("Subjudul bagian (H3)", td_style), Paragraph("Membuat seksi 'Ringkasan Statistik Klinis' & 'Tabel Data Pasien'.", td_style)],
        [Paragraph("st.markdown(...)", td_code), Paragraph("Format teks kaya (Rich Text)", td_style), Paragraph("Mendukung teks tebal, miring, dan pewarnaan kata: :blue[thalach], :green[chol], :red[target].", td_style)],
        [Paragraph("st.caption(...)", td_code), Paragraph("Keterangan kecil abu-abu", td_style), Paragraph("Catatan identitas penyusun praktikum dan disclaimer edukasi.", td_style)],
        [Paragraph("st.text(...)", td_code), Paragraph("Teks mentah monospaced", td_style), Paragraph("Menampilkan log status atau deskripsi tanpa format markdown.", td_style)],
        [Paragraph("st.code(...)", td_code), Paragraph("Penyorot sintaks kode", td_style), Paragraph("Menampilkan snippet pipeline scikit-learn atau fungsi pandas.", td_style)],
        [Paragraph("st.latex(...)", td_code), Paragraph("Formula matematika KaTeX", td_style), Paragraph("Menampilkan rumus log1p dan standardisasi z-score RobustScaler.", td_style)],
        [Paragraph("st.divider()", td_code), Paragraph("Garis horizontal pemisah", td_style), Paragraph("Garis visual rapi untuk memisahkan antarseksi analisis.", td_style)]
    ]
    t_text = Table(t_text_data, colWidths=[130, 130, 227])
    t_text.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_text)
    story.append(Spacer(1, 6))

    story.append(Paragraph("Contoh Penggunaan Formula Matematika LaTeX pada Aplikasi:", h3))
    story.append(Paragraph(
        "Pada aplikasi kelompok, formula transformasi logaritmik dan penskalaan robust ditampilkan menggunakan <code>st.latex()</code>:", body))
    
    code_latex = (
        "# 1. Transformasi Log1p untuk Fitur Skewed (Kolesterol Serum)\n"
        "st.latex(r'''y = \\ln(1 + x)''')\n\n"
        "# 2. Formula Penskalaan Kuartil (RobustScaler)\n"
        "st.latex(r'''z = \\frac{x - \\text{median}(x)}{\\text{IQR}(x)} = \\frac{x - Q_2}{Q_3 - Q_1}''')\n\n"
        "# 3. Probabilitas Sigmoid Klasifikasi Risiko\n"
        "st.latex(r'''P(y=1|x) = \\sigma(z) = \\frac{1}{1 + e^{-z}}''')"
    )
    story.append(Preformatted(code_latex, code_block))
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 10: MEMUAT & MENAMPILKAN DATA
    # --------------------------------------------------------------------------
    story.append(Paragraph("2.2 Memuat dan Menampilkan Data", h2))
    story.append(Paragraph(
        "2.2.1 Mengganti Data Acak Modul dengan pd.read_csv() dan @st.cache_data", h3))
    story.append(Paragraph(
        "Pada sub-bab 2.3 modul panduan, data ditampilkan dari matriks acak <code>np.random.randn(10, 5)</code>. "
        "Kelemahan pendekatan tersebut: data berubah setiap kali halaman di-refresh dan tidak memiliki makna domain. "
        "Pada laporan ini, data dimuat dari berkas CSV lokal menggunakan Pandas dan dioptimalkan dengan dekorator <code>@st.cache_data</code>.", body))
    
    t_compare_data = [
        [Paragraph("Parameter Komparasi", th_style), Paragraph("Contoh pada Modul Streamlit", th_style), Paragraph("Implementasi pada Laporan Kelompok", th_style)],
        [Paragraph("Sumber Data", td_bold), Paragraph("np.random.randn(10, 5)", td_code), Paragraph("pd.read_csv('heart+disease/processed.cleveland.data')", td_code)],
        [Paragraph("Ukuran / Dimensi", td_bold), Paragraph("10 baris × 5 kolom", td_style), Paragraph("303 baris × 14 kolom", td_style)],
        [Paragraph("Penamaan Kolom", td_bold), Paragraph("col 0, col 1, col 2, ...", td_code), Paragraph("age, sex, cp, trestbps, chol, thalach, target, ...", td_code)],
        [Paragraph("Konsistensi Nilai", td_bold), Paragraph("Berubah setiap kali widget disentuh", td_style), Paragraph("Konsisten, deterministik, dan berbasis observasi medis", td_style)],
        [Paragraph("Mekanisme Cache", td_bold), Paragraph("Tidak menggunakan cache", td_style), Paragraph("Memakai @st.cache_data untuk efisiensi memori", td_style)]
    ]
    t_comp = Table(t_compare_data, colWidths=[110, 160, 217])
    t_comp.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_comp)
    story.append(Spacer(1, 8))

    story.append(Paragraph("Implementasi Kode Pemuatan Data dengan Caching:", h3))
    code_cache = (
        "@st.cache_data\n"
        "def muat_data():\n"
        "    kolom = ['age', 'sex', 'cp', 'trestbps', 'chol', 'fbs', 'restecg',\n"
        "             'thalach', 'exang', 'oldpeak', 'slope', 'ca', 'thal', 'target']\n"
        "    df = pd.read_csv('heart+disease/processed.cleveland.data', header=None, names=kolom, na_values='?')\n"
        "    df['target'] = (df['target'] > 0).astype(int)\n"
        "    df['Gender'] = df['sex'].map({0: 'Perempuan', 1: 'Laki-laki'})\n"
        "    df['ChestPain'] = df['cp'].map({1: 'Angina Tipikal', 2: 'Angina Atipikal', 3: 'Nyeri Non-Angina', 4: 'Asimtomatik'})\n"
        "    df['Status'] = df['target'].map({0: 'Sehat', 1: 'Penyakit Jantung'})\n"
        "    return df\n\n"
        "df = muat_data()"
    )
    story.append(Preformatted(code_cache, code_block))
    story.append(Spacer(1, 4))
    story.append(Paragraph(
        "• <b>Fungsi @st.cache_data:</b> Menghindari pembacaan disk berulang kali setiap kali pengguna menggeser slider filter. "
        "Hasil eksekusi disimpan di cache memori, menghasilkan respons antarmuka yang sangat cepat (<10 ms).", body))
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 11: METRIC & TAMPILAN TABULAR
    # --------------------------------------------------------------------------
    story.append(Paragraph("2.2.2 Ragam Tampilan Data: st.dataframe, st.table, st.data_editor, st.json", h3))
    story.append(Paragraph(
        "Streamlit menyediakan empat cara utama dalam menampilkan struktur data tabular dan metadata:", body))
    story.append(Paragraph("1. <b>st.dataframe(df):</b> Tabel interaktif dengan kemampuan sortir kolom, pencarian teks, pengubahan ukuran kolom, dan tombol unduh bawaan (CSV).", bullet))
    story.append(Paragraph("2. <b>st.table(df.head()):</b> Tabel HTML statis tanpa fitur gulir interaktif, sangat ideal untuk menyajikan cuplikan ringkasan data penting.", bullet))
    story.append(Paragraph("3. <b>st.data_editor(df):</b> Editor spreadsheet interaktif di browser yang memungkinkan pengguna mengedit nilai sel secara langsung untuk simulasi cepat parameter klinis.", bullet))
    story.append(Paragraph("4. <b>st.json(dict):</b> Penampil data hierarkis JSON untuk memeriksa metadata kamus fitur atau spesifikasi hyperparameter model machine learning.", bullet))
    story.append(Spacer(1, 6))

    story.append(Paragraph("2.2.3 Ringkasan Data Klinis dengan st.metric()", h3))
    story.append(Paragraph(
        "Fungsi <code>st.metric()</code> digunakan untuk menyajikan indikator kinerja utama (KPI) klinis dalam format "
        "kartu angka besar, dilengkapi indikator delta (perubahan selisih terhadap ambang batas acuan populasi).", body))
    
    code_metric = (
        "st.subheader('Ringkasan Statistik Klinis')\n"
        "m1, m2, m3, m4 = st.columns(4)\n\n"
        "prevalensi_pop = (df['target'].sum() / len(df)) * 100\n"
        "prevalensi_sub = (data['target'].sum() / len(data)) * 100\n\n"
        "m1.metric('Total Pasien', f'{len(data):,} orang')\n"
        "m2.metric('Prevalensi Sakit Jantung', f'{prevalensi_sub:.1f}%',\n"
        "          f'{prevalensi_sub - prevalensi_pop:+.1f}% vs populasi')\n"
        "m3.metric('Rata-rata Usia', f'{data[\"age\"].mean():.1f} thn',\n"
        "          f'{data[\"age\"].mean() - df[\"age\"].mean():+.1f} thn')\n"
        "m4.metric('Rata-rata Kolesterol', f'{data[\"chol\"].mean():.1f} mg/dL',\n"
        "          f'{data[\"chol\"].mean() - df[\"chol\"].mean():+.1f} mg/dL')"
    )
    story.append(Preformatted(code_metric, code_block))
    story.append(Spacer(1, 6))

    story.append(Paragraph("Nilai Aktual Metrik pada Dataset Cleveland (Kondisi Tanpa Filter):", h3))
    t_metric_vals = [
        [Paragraph("Nama Metrik (Card)", th_style), Paragraph("Nilai Tampil", th_style), Paragraph("Nilai Delta Indikator", th_style), Paragraph("Makna & Relevansi Klinis", th_style)],
        [Paragraph("Total Pasien", td_bold), Paragraph("303 orang", td_style), Paragraph("-", td_style), Paragraph("Jumlah sampel observasi pasien terdata", td_style)],
        [Paragraph("Prevalensi Sakit Jantung", td_bold), Paragraph("45.9%", td_style), Paragraph("+0.0% vs populasi", td_style), Paragraph("Proporsi diagnosis positif pada populasi", td_style)],
        [Paragraph("Rata-rata Usia", td_bold), Paragraph("54.4 thn", td_style), Paragraph("+0.0 thn", td_style), Paragraph("Rentang usia dominan penyakit jantung (50-65 tahun)", td_style)],
        [Paragraph("Rata-rata Kolesterol", td_bold), Paragraph("246.7 mg/dL", td_style), Paragraph("+46.7 mg/dL vs normal", td_style), Paragraph("Rata-rata berada di atas ambang normal (<200 mg/dL)", td_style)]
    ]
    t_met = Table(t_metric_vals, colWidths=[120, 80, 110, 177])
    t_met.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_met)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 12: VISUALISASI DATA (GRAFIK)
    # --------------------------------------------------------------------------
    story.append(Paragraph("2.3 Visualisasi Data (Grafik)", h2))
    story.append(Paragraph(
        "2.3.1 Pemilihan Variabel Klinis dan Alasan Pemilihan", h3))
    story.append(Paragraph(
        "Buku modul mendemonstrasikan grafik garis, area, dan batang menggunakan data acak 5×3. "
        "Pada praktikum ini, grafik dihubungkan dengan variabel medis yang terbukti memiliki korelasi kuat "
        "berdasarkan analisis diagnostik notebook kelompok:", body))
    
    t_graph_sel = [
        [Paragraph("Variabel Terpilih", th_style), Paragraph("Alasan Pemilihan & Relevansi Klinis", th_style), Paragraph("Bentuk Grafik Representatif", th_style)],
        [Paragraph("thalach & oldpeak", td_bold),
         Paragraph("Kombinasi parameter latihan fisik paling diskriminatif. Pasien penyakit jantung cenderung memiliki detak jantung maksimal lebih rendah dan depresi segmen ST lebih dalam.", td_style),
         Paragraph("st.scatter_chart() dengan pemetaan warna target risiko jantung.", td_style)],
        [Paragraph("cp (Chest Pain) & target", td_bold),
         Paragraph("Tipe nyeri dada menunjukkan korelasi sangat tinggi dengan diagnosis; tipe asimtomatik memiliki insiden tertinggi penyakit jantung.", td_style),
         Paragraph("st.bar_chart() rata-rata status dan kolesterol per kategori nyeri dada.", td_style)],
        [Paragraph("age & trestbps / chol", td_bold),
         Paragraph("Melihat tren peningkatan tekanan darah dan akumulasi plak kolesterol seiring pertambahan usia pasien.", td_style),
         Paragraph("st.line_chart() & st.area_chart() yang diurutkan menurut usia.", td_style)],
        [Paragraph("5 Fitur Kontinu", td_bold),
         Paragraph("Menilai multikolinearitas dan korelasi linear Pearson antarfitur numerik secara menyeluruh.", td_style),
         Paragraph("st.pyplot() dengan Seaborn heatmap korelasi.", td_style)]
    ]
    t_gsel = Table(t_graph_sel, colWidths=[110, 247, 130])
    t_gsel.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_gsel)
    story.append(Spacer(1, 8))

    story.append(Paragraph("2.3.2 Implementasi Berbagai Ragam Grafik Streamlit", h3))
    
    code_graphs = (
        "# 1. Grafik Sebar: Hubungan thalach vs oldpeak diwarnai status target\n"
        "st.write('**Denyut Jantung Maksimum (thalach) vs Depresi ST (oldpeak)**')\n"
        "st.scatter_chart(data, x='thalach', y='oldpeak', color='target')\n\n"
        "# 2. Grafik Batang: Rata-rata Kolesterol per Tipe Nyeri Dada\n"
        "st.write('**Rata-rata Kolesterol Serum per Tipe Nyeri Dada**')\n"
        "st.bar_chart(data.groupby('ChestPain')['chol'].mean())\n\n"
        "# 3. Grafik Batang: Distribusi Pasien per Dekade Usia\n"
        "st.write('**Distribusi Usia Pasien (Kelompok 10 Tahun)**')\n"
        "st.bar_chart(data['age'].floordiv(10).mul(10).value_counts().sort_index())\n\n"
        "# 4. Grafik Garis & Area: Profil Tekanan Darah terurut Usia\n"
        "st.line_chart(data.sort_values('age').set_index('age')[['trestbps', 'chol']])\n"
        "st.area_chart(data.sort_values('age').set_index('age')['thalach'])"
    )
    story.append(Preformatted(code_graphs, code_block))
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 13: GRAFIK EKSTERNAL & TEMUAN
    # --------------------------------------------------------------------------
    story.append(Paragraph("Implementasi Visualisasi Eksternal: Altair, Plotly, dan Seaborn", h3))
    story.append(Paragraph(
        "Selain grafik bawaan Streamlit, modul Bab 2 memperkenalkan integrasi pustaka eksternal:", body))
    
    code_ext = (
        "import altair as alt\n"
        "import plotly.express as px\n"
        "import matplotlib.pyplot as plt\n"
        "import seaborn as sns\n\n"
        "# A. Altair Chart: Interaktif dengan Tooltip Detail\n"
        "chart = alt.Chart(data).mark_circle(size=70).encode(\n"
        "    x='age:Q', y='chol:Q', color='Status:N',\n"
        "    tooltip=['age', 'Gender', 'chol', 'trestbps', 'Status']\n"
        ").interactive()\n"
        "st.altair_chart(chart, use_container_width=True)\n\n"
        "# B. Plotly Express: Boxplot Interaktif Kolesterol per Kelas Target\n"
        "fig_box = px.box(data, x='Status', y='chol', color='Gender', points='all')\n"
        "st.plotly_chart(fig_box, use_container_width=True)\n\n"
        "# C. Seaborn & Matplotlib via st.pyplot(): Heatmap Korelasi Pearson\n"
        "fig, ax = plt.subplots(figsize=(6, 4))\n"
        "sns.heatmap(data[['age', 'trestbps', 'chol', 'thalach', 'oldpeak']].corr(),\n"
        "            annot=True, fmt='.2f', cmap='coolwarm', ax=ax)\n"
        "st.pyplot(fig)"
    )
    story.append(Preformatted(code_ext, code_block))
    story.append(Spacer(1, 6))

    story.append(Paragraph("2.3.3 Temuan Analitis dari Visualisasi Data (Seluruh Populasi Cleveland)", h3))
    t_findings_data = [
        [Paragraph("Bentuk Visualisasi", th_style), Paragraph("Temuan Pola Data Klinis", th_style), Paragraph("Korelasi dengan Diagnosis", th_style)],
        [Paragraph("Scatter thalach vs oldpeak", td_bold),
         Paragraph("Pasien sehat terkonsentrasi di kanan bawah (thalach tinggi >150 bpm, oldpeak mendekati 0 mm). Pasien berpenyakit terkumpul di kiri atas (thalach <140 bpm, oldpeak >1.5 mm).", td_style),
         Paragraph("Korelasi negatif thalach (-0.42) dan positif oldpeak (+0.42) terhadap risiko sakit jantung.", td_style)],
        [Paragraph("Bar chart per ChestPain", td_bold),
         Paragraph("Pasien tipe Asimtomatik (tipe 4) memiliki tingkat kejadian penyakit jantung tertinggi yaitu mencapai <b>72.9%</b> (105 dari 144 pasien), jauh melampaui tipe nyeri lainnya.", td_style),
         Paragraph("Nyeri dada 'asimtomatik' justru merupakan indikator klinis penyakit koroner laten yang paling berbahaya.", td_style)],
        [Paragraph("Distribusi dekade usia", td_bold),
         Paragraph("Kelompok usia terbanyak berada pada rentang 50-59 tahun (125 pasien) dan 60-69 tahun (107 pasien). Hanya sebagian kecil pasien berusia <40 tahun.", td_style),
         Paragraph("Insiden penyakit jantung meningkat drastis setelah menginjak usia 50 tahun.", td_style)],
        [Paragraph("Heatmap Korelasi Pearson", td_bold),
         Paragraph("Tidak ada pasangan fitur dengan r > 0.8. Korelasi tertinggi adalah age vs thalach (-0.39) dan thalach vs oldpeak (-0.34).", td_style),
         Paragraph("Fitur masukan bersifat ortogonal dan saling melengkapi dalam mengestimasi risiko.", td_style)]
    ]
    t_find = Table(t_findings_data, colWidths=[120, 237, 130])
    t_find.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_find)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 14: INTERAKTIVITAS & INPUT FORM
    # --------------------------------------------------------------------------
    story.append(Paragraph("2.4 Penggunaan Input Form dan Interaktivitas", h2))
    story.append(Paragraph(
        "Pada modul pembelajaran (sub-bab 2.5), komponen input didemonstrasikan secara statis tanpa terhubung ke data. "
        "Pada praktikum kelompok, seluruh widget input dihubungkan langsung ke DataFrame Pandas untuk melakukan pemfilteran "
        "data secara reaktif, serta digunakan sebagai formulir masukan inferensi Machine Learning.", body))
    
    story.append(Paragraph("2.4.1 Widget Filter Data pada Panel Samping (Sidebar)", h3))
    
    code_filter = (
        "# 1. Selectbox: Memilih Jenis Kelamin Pasien\n"
        "pilihan_gender = ['Semua'] + sorted(df['Gender'].dropna().unique().tolist())\n"
        "gender = st.sidebar.selectbox('Jenis Kelamin', pilihan_gender)\n\n"
        "# 2. Selectbox: Memilih Tipe Nyeri Dada\n"
        "pilihan_cp = ['Semua'] + sorted(df['ChestPain'].dropna().unique().tolist())\n"
        "cp_select = st.sidebar.selectbox('Tipe Nyeri Dada (Chest Pain)', pilihan_cp)\n\n"
        "# 3. Slider Dua Arah: Rentang Usia Pasien\n"
        "u_min, u_max = int(df['age'].min()), int(df['age'].max())\n"
        "usia = st.sidebar.slider('Rentang Usia (tahun)', u_min, u_max, (u_min, u_max))\n\n"
        "# 4. Slider Dua Arah: Rentang Kolesterol Serum\n"
        "k_min, k_max = int(df['chol'].min()), int(df['chol'].max())\n"
        "kolesterol = st.sidebar.slider('Rentang Kolesterol (mg/dL)', k_min, k_max, (k_min, k_max), step=5)\n\n"
        "# 5. Checkbox: Menampilkan Seluruh Kolom Dataset\n"
        "semua_kolom = st.sidebar.checkbox('Tampilkan semua 14 kolom dataset')"
    )
    story.append(Preformatted(code_filter, code_block))
    story.append(Spacer(1, 6))

    story.append(Paragraph("2.4.2 Menyambungkan Widget Filter ke Data dan Penanganan Data Kosong", h3))
    code_conn = (
        "# Menyaring dataframe berdasarkan input interaktif pengguna\n"
        "data = df[df['age'].between(*usia) & df['chol'].between(*kolesterol)]\n"
        "if gender != 'Semua':\n"
        "    data = data[data['Gender'] == gender]\n"
        "if cp_select != 'Semua':\n"
        "    data = data[data['ChestPain'] == cp_select]\n\n"
        "# Penanganan kondisi ketika filter menghasilkan 0 data (st.stop & st.warning)\n"
        "if data.empty:\n"
        "    st.warning('Tidak ada data pasien yang cocok dengan kriteria filter. Silakan ubah pilihan di sidebar.')\n"
        "    st.stop()"
    )
    story.append(Preformatted(code_conn, code_block))
    story.append(Spacer(1, 4))
    story.append(Paragraph(
        "• <b>Penerapan st.stop():</b> Fungsi penting yang diatur agar antarmuka tidak mengalami error komputasi "
        "saat menghitung rata-rata nilai kolom kosong pada kartu metrik dan grafik di bawahnya.", body))
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 15: HASIL PENYARINGAN & WIDGET LENGKAP
    # --------------------------------------------------------------------------
    story.append(Paragraph("2.4.3 Contoh Hasil Penyaringan Interaktif (Simulasi Filter)", h3))
    story.append(Paragraph(
        "Tabel berikut merangkum hasil pengujian interaktivitas filter terhadap metrik klinis dataset:", body))
    
    t_filter_scenarios = [
        [Paragraph("Kriteria Filter yang Dipilih", th_style), Paragraph("Total Pasien", th_style), Paragraph("Prevalensi Sakit Jantung", th_style), Paragraph("Rata-rata Usia", th_style), Paragraph("Rata-rata Kolesterol", th_style), Paragraph("Rata-rata Thalach", th_style)],
        [Paragraph("Tanpa filter (Populasi Total)", td_bold), Paragraph("303", td_style), Paragraph("45.9% (+0.0%)", td_style), Paragraph("54.4 thn", td_style), Paragraph("246.7 mg/dL", td_style), Paragraph("149.6 bpm", td_style)],
        [Paragraph("Gender = Laki-laki", td_bold), Paragraph("206", td_style), Paragraph("55.3% (+9.5%)", td_style), Paragraph("53.8 thn", td_style), Paragraph("239.6 mg/dL", td_style), Paragraph("148.8 bpm", td_style)],
        [Paragraph("Gender = Perempuan", td_bold), Paragraph("97", td_style), Paragraph("25.8% (-20.1%)", td_style), Paragraph("55.7 thn", td_style), Paragraph("261.8 mg/dL", td_style), Paragraph("151.2 bpm", td_style)],
        [Paragraph("ChestPain = Asimtomatik", td_bold), Paragraph("144", td_style), Paragraph("72.9% (+27.0%)", td_style), Paragraph("55.7 thn", td_style), Paragraph("250.5 mg/dL", td_style), Paragraph("140.7 bpm", td_style)],
        [Paragraph("Usia 60 – 77 tahun", td_bold), Paragraph("91", td_style), Paragraph("58.2% (+12.4%)", td_style), Paragraph("64.6 thn", td_style), Paragraph("258.9 mg/dL", td_style), Paragraph("140.5 bpm", td_style)],
        [Paragraph("Kolesterol > 260 mg/dL", td_bold), Paragraph("107", td_style), Paragraph("53.3% (+7.4%)", td_style), Paragraph("56.6 thn", td_style), Paragraph("300.5 mg/dL", td_style), Paragraph("146.1 bpm", td_style)]
    ]
    t_filt = Table(t_filter_scenarios, colWidths=[120, 50, 95, 70, 80, 72])
    t_filt.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_filt)
    story.append(Spacer(1, 8))

    story.append(Paragraph("2.4.4 Implementasi Seluruh Widget Masukan Bab 2 Modul", h3))
    t_widgets_list = [
        [Paragraph("Widget Streamlit", th_style), Paragraph("Variabel & Nilai Kembalian", th_style), Paragraph("Peran dalam Aplikasi Cleveland Heart Disease", th_style)],
        [Paragraph("st.button", td_code), Paragraph("boolean (True saat diklik)", td_style), Paragraph("Memicu aksi kalkulasi ulang atau mereset form masukan.", td_style)],
        [Paragraph("st.download_button", td_code), Paragraph("File binary / CSV text", td_style), Paragraph("Mengunduh data hasil filter atau riwayat prediksi ke format CSV.", td_style)],
        [Paragraph("st.checkbox", td_code), Paragraph("boolean (True / False)", td_style), Paragraph("Mengaktifkan mode tabel lengkap 14 kolom atau persetujuan disclaimer.", td_style)],
        [Paragraph("st.radio", td_code), Paragraph("Pilihan tunggal", td_style), Paragraph("Memilih status gula darah puasa (fbs) dan angina latihan (exang).", td_style)],
        [Paragraph("st.selectbox", td_code), Paragraph("Satu opsi dari list", td_style), Paragraph("Memilih kategori gender, tipe nyeri dada, atau segmen ST.", td_style)],
        [Paragraph("st.multiselect", td_code), Paragraph("List of selected items", td_style), Paragraph("Memilih beberapa kolom tertentu yang ingin ditampilkan pada tabel.", td_style)],
        [Paragraph("st.slider", td_code), Paragraph("Integer / Float / Tuple rentang", td_style), Paragraph("Input usia (29-77), kolesterol (126-564), atau detak jantung (71-202).", td_style)],
        [Paragraph("st.select_slider", td_code), Paragraph("Kategori bertingkat", td_style), Paragraph("Seleksi bergradasi hasil perfusi thal: Normal, Fixed, Reversible.", td_style)],
        [Paragraph("st.number_input", td_code), Paragraph("Numerik eksak", td_style), Paragraph("Input tekanan darah istirahat (trestbps) dan depresi ST (oldpeak).", td_style)],
        [Paragraph("st.text_input", td_code), Paragraph("String", td_style), Paragraph("Input nomor rekam medis (Medical Record Number) atau nama pasien.", td_style)],
        [Paragraph("st.date_input", td_code), Paragraph("datetime.date", td_style), Paragraph("Input tanggal pemeriksaan skrining laboratorium.", td_style)],
        [Paragraph("st.color_picker", td_code), Paragraph("HEX color string", td_style), Paragraph("Personalisasi warna aksen kartu status prediksi pengguna.", td_style)],
        [Paragraph("st.file_uploader", td_code), Paragraph("UploadedFile object", td_style), Paragraph("Mengunggah berkas CSV data batch pasien untuk skrining massal.", td_style)]
    ]
    t_wid = Table(t_widgets_list, colWidths=[110, 120, 257])
    t_wid.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_wid)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 16: PENATAAN TATA LETAK & MEDIA
    # --------------------------------------------------------------------------
    story.append(Paragraph("2.5 Penataan Tata Letak (Layouting), Media, dan Control Flow", h2))
    story.append(Paragraph(
        "Tanpa pengaturan tata letak, seluruh komponen aplikasi akan menumpuk ke bawah dalam satu kolom panjang "
        "yang membingungkan pengguna. Sub-bab 2.6 – 2.8 modul panduan menyediakan fungsi-fungsi manajemen antarmuka modern.", body))
    
    story.append(Paragraph("2.5.1 Komponen Tata Letak (Layouting)", h3))
    story.append(Paragraph("1. <b>st.sidebar:</b> Memisahkan seluruh panel navigasi halaman dan formulir filter data ke sisi kiri layar sehingga area konten utama tetap bersih dan fokus pada visualisasi.", bullet))
    story.append(Paragraph("2. <b>st.columns(n):</b> Membagi area horizontal menjadi beberapa kolom berdampingan, digunakan untuk menaruh 4 kartu metrik sejajar dan 2 grafik analitik secara berdampingan.", bullet))
    story.append(Paragraph("3. <b>st.tabs([...]):</b> Navigasi modular berbasis tab: Tab 'Eksplorasi Data', Tab 'Visualisasi Analitik', Tab 'Form Prediksi Mandiri', dan Tab 'Katalog Widget'.", bullet))
    story.append(Paragraph("4. <b>st.expander(...):</b> Kotak akordeon lipat yang dapat diperluas untuk menyembunyikan kamus istilah medis klinis dan panduan interpretasi probabilitas.", bullet))
    story.append(Paragraph("5. <b>st.container():</b> Pengelompokan logis elemen visual yang memfasilitasi pembacaan tata letak secara teratur.", bullet))
    story.append(Spacer(1, 6))

    story.append(Paragraph("2.5.2 Menampilkan Media (Sub-bab 2.6 Modul)", h3))
    story.append(Paragraph(
        "Aplikasi kelompok melengkapi antarmuka dengan elemen multimedia edukasi kardiovaskular:", body))
    story.append(Paragraph("• <b>st.image():</b> Menampilkan diagram anatomi sistem kardiovaskular manusia dan logo vektor 'heart-pulse.svg' pada header.", bullet))
    story.append(Paragraph("• <b>st.audio():</b> Memutar berkas audio simulasi detak jantung normal (lub-dub fisiologis) vs suara detak abnormal (aritmia/murmur).", bullet))
    story.append(Paragraph("• <b>st.video():</b> Menyematkan video edukasi pencegahan penyakit jantung koroner dari sumber edukasi kesehatan.", bullet))
    story.append(Spacer(1, 6))

    story.append(Paragraph("2.5.3 Kontrol Alur (Control Flow) dan Status Pengguna (Sub-bab 2.8 Modul)", h3))
    story.append(Paragraph(
        "Fitur <code>st.form()</code> dan <code>st.form_submit_button()</code> sangat penting untuk mengisolasi masukan parameter "
        "prediksi pasien. Tanpa form, setiap pergeseran nilai slider akan memicu eksekusi ulang (re-run) seluruh pipeline Machine Learning.", body))
    
    code_form = (
        "with st.form('form_prediksi_jantung'):\n"
        "    c1, c2 = st.columns(2)\n"
        "    with c1:\n"
        "        u = st.slider('Usia Pasien', 29, 77, 54)\n"
        "        g = st.selectbox('Jenis Kelamin', ['Perempuan', 'Laki-laki'])\n"
        "        cp = st.selectbox('Tipe Nyeri Dada', ['Angina Tipikal', 'Angina Atipikal', 'Nyeri Non-Angina', 'Asimtomatik'])\n"
        "    with c2:\n"
        "        td = st.number_input('Tekanan Darah (mmHg)', 90, 200, 130)\n"
        "        kol = st.number_input('Kolesterol Serum (mg/dL)', 120, 560, 240)\n"
        "        th = st.slider('Denyut Jantung Maks (thalach)', 70, 210, 150)\n"
        "    \n"
        "    submit = st.form_submit_button('Kalkulasi Risiko Penyakit Jantung')\n\n"
        "if submit:\n"
        "    with st.spinner('Memproses inferensi model Random Forest...'):\n"
        "        # Inferensi model scikit-learn\n"
        "        prob = get_positive_probability(input_df)[0]\n"
        "        if prob >= 0.5:\n"
        "            st.error(f'⚠️ Risiko Tinggi: Terdeteksi Potensi Penyakit Jantung (Probabilitas: {prob*100:.1f}%)')\n"
        "        else:\n"
        "            st.success(f'✅ Risiko Rendah: Profil Kardiovaskular Tergolong Sehat (Probabilitas: {prob*100:.1f}%)')"
    )
    story.append(Preformatted(code_form, code_block))
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 17: SKETSA TATA LETAK
    # --------------------------------------------------------------------------
    story.append(Paragraph("Sketsa Struktur Tata Letak Dashboard Aplikasi:", h3))
    
    layout_ascii = (
        "+-----------------------------------------------------------------------------------------+\n"
        "| HEADER & JUDUL: Kardia - Dashboard Analisis Risiko Penyakit Jantung (st.title, markdown)|\n"
        "+-------------------+---------------------------------------------------------------------+\n"
        "| SIDEBAR (PANEL):  | KONTEN UTAMA (TABS: Eksplorasi | Visualisasi | Skrining | Katalog)      |\n"
        "|                   |                                                                     |\n"
        "| • Filter Gender   | [Total Pasien: 303] [Prevalensi: 45.9%] [Usia: 54.4] [Chol: 246.7]  |\n"
        "| • Filter Nyeri Cp | (st.columns(4) berjejer kartu metric KPI dengan delta)              |\n"
        "| • Slider Usia     |                                                                     |\n"
        "| • Slider Kolest.  | ----------------- SEKSI TABEL DATA PASIEN ------------------------- |\n"
        "| • Checkbox Kolom  | Tabel Interaktif st.dataframe() / Editor st.data_editor()           |\n"
        "| • Tombol Download |                                                                     |\n"
        "|                   | ----------------- SEKSI VISUALISASI BERDAMPINGAN ------------------- |\n"
        "|                   | [Scatter thalach vs oldpeak]   | [Bar Chart Rata-rata per Cp]       |\n"
        "|                   | (st.columns(2) untuk memuat dua visualisasi analitis berdampingan)  |\n"
        "|                   |                                                                     |\n"
        "|                   | ----------------- SEKSI FORM PREDIKSI (st.form) ------------------- |\n"
        "|                   | 13 Widget Masukan Klinis -> st.form_submit_button()                 |\n"
        "|                   | [st.spinner()] -> Kartu Status st.success() / st.error()            |\n"
        "+-------------------+---------------------------------------------------------------------+"
    )
    story.append(Preformatted(layout_ascii, code_block))
    story.append(Spacer(1, 8))

    story.append(Paragraph("Perbandingan Tata Letak: Sebelum vs Sesudah Layouting:", h3))
    t_layout_comp = [
        [Paragraph("Aspek Tata Letak", th_style), Paragraph("Kondisi Sebelum Diterapkan Layouting", th_style), Paragraph("Kondisi Sesudah Diterapkan Layouting", th_style)],
        [Paragraph("Penempatan Widget Filter", td_bold), Paragraph("Widget filter bercampur aduk dengan hasil teks di area halaman utama.", td_style), Paragraph("Seluruh widget filter terkumpul rapi di panel sidebar sisi kiri.", td_style)],
        [Paragraph("Kartu Metrik (KPI)", td_bold), Paragraph("Empat kotak metric bertumpuk ke bawah secara vertikal memakan layar.", td_style), Paragraph("Empat metric tertata sejajar ke samping dalam 1 baris (st.columns(4)).", td_style)],
        [Paragraph("Tampilan Visualisasi", td_bold), Paragraph("Grafik sebar dan batang tersusun ke bawah dalam ukuran penuh yang panjang.", td_style), Paragraph("Grafik analitis berdampingan dalam grid dua kolom (st.columns(2)).", td_style)],
        [Paragraph("Formulir Input", td_bold), Paragraph("Aplikasi melakukan rerun otomatis setiap kali slider digeser 1 digit.", td_style), Paragraph("Nilai masukan diisolasi oleh st.form() dan hanya diproses saat tombol submit ditekan.", td_style)],
        [Paragraph("Penyajian Informasi", td_bold), Paragraph("Semua seksi ditampilkan sekaligus pada satu halaman tanpa batas.", td_style), Paragraph("Informasi dikelompokkan modular menggunakan st.tabs() dan st.expander().", td_style)]
    ]
    t_lcomp = Table(t_layout_comp, colWidths=[120, 180, 187])
    t_lcomp.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_lcomp)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 18: RINGKASAN & TROUBLESHOOTING BAB II
    # --------------------------------------------------------------------------
    story.append(Paragraph("2.6 Ringkasan Bab II", h2))
    story.append(Paragraph(
        "Seluruh materi fundamental dari Bab 2 modul berhasil diimplementasikan secara komprehensif pada dataset "
        "Cleveland Heart Disease:", body))
    story.append(Paragraph("1. <b>Elemen Teks:</b> Membangun identitas aplikasi 'Kardia' dengan judul, hierarki header/subheader, formatting teks kaya berwarna, formula matematika LaTeX, dan garis pembatas.", bullet))
    story.append(Paragraph("2. <b>Penyajian Data:</b> Menggantikan bilangan acak dummy dengan 303 data riil melalui pandas dan caching @st.cache_data, serta menampilkannya melalui dataframe interaktif, tabel statis, data editor, dan 4 kartu metrik delta.", bullet))
    story.append(Paragraph("3. <b>Visualisasi Grafik:</b> Menggambarkan korelasi nyata antarfitur medis melalui scatter chart (thalach vs oldpeak), bar chart prevalensi per tipe nyeri dada, line/area chart profil umur, altair, plotly, dan heatmap korelasi matriks.", bullet))
    story.append(Paragraph("4. <b>Interaktivitas Widget:</b> Memanfaatkan sidebar selectbox, multi-slider rentang dua arah, checkbox, radio, date input, file uploader, dan color picker untuk manipulasi data reaktif.", bullet))
    story.append(Paragraph("5. <b>Tata Kelola Layout & Flow:</b> Menata antarmuka secara profesional dengan sidebar, columns, tabs, expander, container, serta mengisolasi komputasi model menggunakan form dan spinner.", bullet))
    story.append(Spacer(1, 8))

    story.append(Paragraph("2.7 Masalah yang Sering Muncul pada Bab II dan Solusinya", h2))
    t_trouble_b2 = [
        [Paragraph("Masalah / Pesan Error", th_style), Paragraph("Penyebab Masalah", th_style), Paragraph("Solusi Terverifikasi", th_style)],
        [Paragraph("ValueError: could not convert string to float: '?'", td_code),
         Paragraph("Terdapat nilai tanda tanya pada kolom 'ca' dan 'thal' di dataset mentah.", td_style),
         Paragraph("Tambahkan parameter na_values='?' pada pd.read_csv() dan lakukan pembersihan/imputasi.", td_style)],
        [Paragraph("AttributeError: module 'streamlit' has no attribute 'scatter_chart'", td_code),
         Paragraph("Menggunakan versi Streamlit lama (< 1.25.0) yang belum mendukung native scatter_chart.", td_style),
         Paragraph("Perbarui versi Streamlit: pip install --upgrade streamlit (pada proyek ini digunakan Streamlit 1.57.0+).", td_style)],
        [Paragraph("Tampilan tabel dan metrik kosong / error saat filter terlalu ketat.", td_code),
         Paragraph("Kombinasi nilai filter menghasilkan DataFrame kosong (0 baris), memicu error pembagian nol pada mean().", td_style),
         Paragraph("Sisipkan pengecekan 'if data.empty: st.warning(...); st.stop()' sebelum blok metrik.", td_style)],
        [Paragraph("StreamlitAPIException: Every form must have at least one submit button.", td_code),
         Paragraph("Membuat blok 'with st.form()' tanpa menyertakan st.form_submit_button().", td_style),
         Paragraph("Pastikan st.form_submit_button(...) selalu dipanggil di dalam scope form.", td_style)],
        [Paragraph("Performa lambat saat berinteraksi dengan widget input.", td_code),
         Paragraph("Berkas CSV dibaca ulang dari hard drive pada setiap interaksi widget karena tidak ada caching.", td_style),
         Paragraph("Bungkus fungsi pembacaan data dengan dekorator '@st.cache_data'.", td_style)]
    ]
    t_tb2 = Table(t_trouble_b2, colWidths=[140, 150, 197])
    t_tb2.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e3a8a")),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor("#cbd5e1")),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor("#f8fafc")])
    ]))
    story.append(t_tb2)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # HALAMAN 19-21: LAMPIRAN KODE LENGKAP BAB2.PY
    # --------------------------------------------------------------------------
    story.append(Paragraph("LAMPIRAN: KODE LENGKAP APLIKASI BAB II (bab2.py)", h1))
    story.append(Paragraph(
        "Berikut adalah kode program mandiri lengkap untuk implementasi Bab 2 yang tersimpan pada berkas <code>bab2.py</code>. "
        "Skrip ini dapat dieksekusi secara independen menggunakan perintah: <code>streamlit run bab2.py</code>.", body))
    story.append(Spacer(1, 4))
    
    # Read bab2.py code
    bab2_path = Path("c:/ML/app/bab2.py")
    if bab2_path.exists():
        with open(bab2_path, "r", encoding="utf-8") as f:
            code_bab2_text = f.read()
    else:
        code_bab2_text = "# Berkas bab2.py tidak ditemukan"
    
    # Split bab2 code into 2 or 3 pages
    code_lines = code_bab2_text.splitlines()
    half = len(code_lines) // 2
    part1 = "\n".join(code_lines[:half])
    part2 = "\n".join(code_lines[half:])
    
    story.append(Paragraph("<b>Bagian 1: Konfigurasi Halaman, Caching Data, Judul, dan Filter Sidebar</b>", h3))
    story.append(Preformatted(part1, code_block))
    story.append(PageBreak())

    story.append(Paragraph("<b>Bagian 2: Metrik Statistik, Tabel Data Pasien, dan Visualisasi Grafik</b>", h3))
    story.append(Preformatted(part2, code_block))
    story.append(Spacer(1, 8))

    story.append(Paragraph("Panduan Menjalankan dan Menguji Aplikasi:", h2))
    story.append(Paragraph("1. Buka terminal PowerShell pada direktori proyek: <code>cd C:\\ML\\app</code>.", bullet))
    story.append(Paragraph("2. Aktifkan virtual environment: <code>.\\env\\Scripts\\activate</code>.", bullet))
    story.append(Paragraph("3. Jalankan aplikasi Bab 2: <code>streamlit run bab2.py</code> atau aplikasi lengkap: <code>streamlit run main.py</code>.", bullet))
    story.append(Paragraph("4. Buka URL lokal pada peramban web: <code>http://localhost:8501</code>.", bullet))
    story.append(Paragraph("5. Lakukan interaksi pada widget filter jenis kelamin, slider umur, dan perhatikan pembaruan metrik serta grafik.", bullet))
    story.append(Spacer(1, 10))
    story.append(Paragraph("Laporan tutorial ini telah diverifikasi dan diuji secara penuh pada lingkungan kerja Windows dengan Python 3.12 dan Streamlit 1.57+.", body))

    # Build PDF
    doc.build(story, canvasmaker=NumberedCanvas)
    print(f"PDF successfully generated: {filename}")

# ==============================================================================
# 3. FUNGSI PEMBANTU PYTHON-DOCX (WORD DOCUMENT)
# ==============================================================================
def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)

def add_docx_table(doc, headers, data, col_widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = h
        set_cell_background(hdr[i], "1E3A8A")
        hdr[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
        hdr[i].paragraphs[0].runs[0].bold = True
        set_cell_margins(hdr[i], top=100, bottom=100, left=120, right=120)
    for row in data:
        r = t.add_row().cells
        for j, val in enumerate(row):
            r[j].text = str(val)
            set_cell_margins(r[j], top=80, bottom=80, left=120, right=120)
            if j == 0:
                r[j].paragraphs[0].runs[0].bold = True
    if col_widths:
        for r in t.rows:
            for j, w in enumerate(col_widths):
                r.cells[j].width = Inches(w)
    doc.add_paragraph("")
    return t

def create_docx_report(filename):
    doc = docx.Document()
    
    # Setup Page Margins A4
    sections = doc.sections
    for s in sections:
        s.page_width = Inches(8.27)
        s.page_height = Inches(11.69)
        s.top_margin = Inches(0.8)
        s.bottom_margin = Inches(0.8)
        s.left_margin = Inches(0.8)
        s.right_margin = Inches(0.8)

    # Styles
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Calibri'
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = RGBColor(30, 41, 59)
    normal_style.paragraph_format.line_spacing = 1.15
    normal_style.paragraph_format.space_after = Pt(4)

    # Cover Page
    p_cov_title = doc.add_paragraph()
    p_cov_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_ct = p_cov_title.add_run("LAPORAN PRAKTIKUM IMPLEMENTASI\nDASAR FRAMEWORK STREAMLIT\n")
    run_ct.bold = True
    run_ct.font.size = Pt(18)
    run_ct.font.color.rgb = RGBColor(15, 23, 42)

    p_cov_sub = doc.add_paragraph()
    p_cov_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_cs = p_cov_sub.add_run("TUTORIAL MODUL BAB 1 DAN BAB 2\nPADA KASUS MACHINE LEARNING KLASIFIKASI PENYAKIT JANTUNG\n")
    run_cs.bold = True
    run_cs.font.size = Pt(12)
    run_cs.font.color.rgb = RGBColor(30, 58, 138)

    doc.add_paragraph("\n\n")

    p_group = doc.add_paragraph()
    p_group.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_grp = p_group.add_run("Disusun oleh : Kelompok 7\n")
    r_grp.bold = True
    r_grp.font.size = Pt(12)

    p_members = doc.add_paragraph()
    p_members.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_members.add_run("Fajar Ramadhan — 241011400419\n").bold = True
    p_members.add_run("Nofal Nurfadilah — 241011402283\n").bold = True
    p_members.add_run("Syafiq Maulana — 241011401965\n").bold = True

    doc.add_paragraph("\n\n\n")

    p_univ = doc.add_paragraph()
    p_univ.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_univ.add_run("PROGRAM STUDI TEKNIK INFORMATIKA\nFAKULTAS ILMU KOMPUTER\nUNIVERSITAS PAMULANG\nTAHUN AKADEMIK 2026/2027").bold = True

    doc.add_page_break()

    # Kata Pengantar
    doc.add_heading("KATA PENGANTAR & RINGKASAN PRAKTIKUM", level=1)
    doc.add_paragraph(
        "Puji dan syukur kami panjatkan ke hadirat Tuhan Yang Maha Esa atas terselesaikannya laporan praktikum ini. "
        "Laporan tutorial ini disusun untuk memenuhi tugas praktikum mata kuliah Machine Learning pada materi "
        "implementasi framework web Streamlit (Bab 1 dan Bab 2). Sesuai dengan instruksi modul, laporan ini menerapkan "
        "seluruh tahapan teori dan kode ke dalam studi kasus nyata dengan dataset masing-masing kelompok, yaitu dataset "
        "Cleveland Heart Disease dari UCI Machine Learning Repository."
    )
    doc.add_paragraph(
        "Melalui laporan ini, disajikan implementasi lengkap mulai dari persiapan virtual environment, penataan berkas, "
        "aplikasi pertama, elemen teks, penampilan data, aneka ragam grafik (scatter, bar, line, area, altair, plotly, heatmap), "
        "input form interaktif, media, pengaturan layout (sidebar, columns, tabs, expander), serta kontrol alur dan status feedback."
    )
    doc.add_paragraph(
        "Catatan & Disclaimer: Seluruh aplikasi dan luaran prediksi ditujukan untuk pembelajaran rekayasa machine learning. "
        "Informasi yang disajikan bukan diagnosis medis resmi."
    )

    doc.add_page_break()

    # BAB I
    doc.add_heading("BAB I — PENDAHULUAN & PERSIAPAN LINGKUNGAN KERJA", level=1)
    doc.add_heading("1.1 Deskripsi Dataset", level=2)
    doc.add_paragraph(
        "Pada praktikum ini, implementasi framework Streamlit tidak menggunakan data acak buatan (random dummy data), "
        "melainkan dataset nyata Cleveland Heart Disease dari UCI Machine Learning Repository. Dataset ini merupakan standar "
        "emas dalam machine learning klinis untuk memprediksi keberadaan penyakit arteri koroner berdasarkan 13 atribut klinis pasien."
    )

    doc.add_heading("1.1.1 Ringkasan Dataset", level=3)
    data_summary = [
        ("Nama berkas", "processed.cleveland.data"),
        ("Sumber data", "Cleveland Clinic Foundation, UCI Machine Learning Repository"),
        ("Jumlah baris (pasien)", "303 baris"),
        ("Jumlah kolom (atribut)", "14 kolom (13 fitur masukan klinis + 1 target biner)"),
        ("Komposisi tipe kolom", "5 numerik kontinu, 8 kategorikal/ordinal, 1 target diagnosis"),
        ("Variabel target", "target (0 = Sehat, 1 = Positif Penyakit Jantung)"),
        ("Kolom dengan nilai kosong", "ca (4 nilai '?'), thal (2 nilai '?')"),
        ("Tujuan pemodelan", "Klasifikasi risiko penyakit kardiovaskular")
    ]
    add_docx_table(doc, ["Aspek", "Keterangan"], data_summary, [2.0, 4.5])

    doc.add_heading("1.1.2 Statistik Variabel Target dan Fitur Kunci", level=3)
    target_data = [
        ("0 (Negatif)", "164", "54.1%", "Diameter penyempitan koroner < 50% (Kategori Sehat)"),
        ("1 (Positif)", "139", "45.9%", "Penyempitan koroner signifikan >= 50% (Penyakit Jantung)"),
        ("Total", "303", "100.0%", "Dataset acuan lengkap Cleveland")
    ]
    add_docx_table(doc, ["Kelas Target", "Jumlah Pasien", "Persentase (%)", "Interpretasi Klinis"], target_data, [1.2, 1.2, 1.2, 2.9])

    doc.add_paragraph("Temuan Diagnostik CRISP-DM:")
    doc.add_paragraph("• Kemencengan Kolesterol (chol): Koefisien kemencengan sebesar +0.702 (menceng ke kanan / skewed) dengan nilai maksimum 564 mg/dL. Fitur ini memerlukan transformasi log1p dan RobustScaler pada pipeline machine learning.", style='List Bullet')
    doc.add_paragraph("• Uji Multikolinearitas (VIF): 5 fitur numerik kontinu diuji (age=1.45, trestbps=1.17, chol=1.10, thalach=1.35, oldpeak=1.23). Seluruh nilai VIF < 5.0, membuktikan antarfitur bebas dari multikolinearitas yang membahayakan.", style='List Bullet')

    doc.add_heading("1.1.3 Variabel Utama yang Digunakan dalam Praktikum", level=3)
    vars_info = [
        ("age", "Bilangan bulat", "29 – 77 tahun", "Usia pasien"),
        ("sex", "Kategorikal / biner", "0 = Perempuan, 1 = Laki-laki", "Jenis kelamin biologis"),
        ("cp", "Kategorikal (1–4)", "1: Tipikal, 2: Atipikal, 3: Non-angina, 4: Asimtomatik", "Tipe nyeri dada"),
        ("trestbps", "Bilangan bulat", "94 – 200 mmHg", "Tekanan darah istirahat saat masuk RS"),
        ("chol", "Bilangan bulat", "126 – 564 mg/dL", "Kolesterol serum darah"),
        ("fbs", "Kategorikal / biner", "0: <= 120, 1: > 120 mg/dL", "Gula darah puasa"),
        ("restecg", "Kategorikal (0–2)", "0: Normal, 1: ST-T abnormal, 2: Hipertrofi ventrikel", "EKG istirahat"),
        ("thalach", "Bilangan bulat", "71 – 202 bpm", "Denyut jantung maksimum saat latihan"),
        ("exang", "Kategorikal / biner", "0 = Tidak, 1 = Ya", "Angina akibat latihan beban"),
        ("oldpeak", "Bilangan desimal", "0.0 – 6.2 mm", "Depresi segmen ST akibat latihan"),
        ("slope", "Kategorikal (1–3)", "1: Upsloping, 2: Flat, 3: Downsloping", "Kemiringan segmen ST puncak"),
        ("ca", "Kategorikal (0–3)", "0 – 3 pembuluh darah", "Jumlah pembuluh utama terwarnai fluoroskopi"),
        ("thal", "Kategorikal (3,6,7)", "3: Normal, 6: Fixed, 7: Reversible", "Status perfusi thallium scintigraphy"),
        ("target", "Biner (0 / 1)", "0: Sehat, 1: Penyakit Jantung", "Diagnosis keberadaan penyakit jantung")
    ]
    add_docx_table(doc, ["Variabel", "Tipe Data", "Rentang / Nilai", "Keterangan Klinis"], vars_info, [1.0, 1.3, 1.8, 2.4])

    doc.add_page_break()

    # 1.2 Instalasi
    doc.add_heading("1.2 Instalasi Streamlit dan Library Pendukung", level=2)
    doc.add_heading("1.2.1 Perangkat yang Dibutuhkan", level=3)
    tools_info = [
        ("Sistem Operasi", "Windows 10 / 11 64-bit", "Platform sistem eksekusi lokal"),
        ("Python Runtime", "Python 3.10 – 3.12 (Buku: 3.11)", "Interpreter bahasa pemrograman"),
        ("Visual Studio Code", "Versi Terbaru", "Integrated Development Environment (IDE)"),
        ("Web Browser", "Google Chrome / MS Edge", "Rendering antarmuka pengguna Streamlit"),
        ("Koneksi Internet", "Stabil", "Pengunduhan dependensi paket PyPI")
    ]
    add_docx_table(doc, ["Perangkat", "Spesifikasi / Versi", "Fungsi Utama"], tools_info, [1.8, 2.0, 2.7])

    doc.add_heading("1.2.2 Tahapan Instalasi", level=3)
    installs = [
        ("1", "Folder kerja", "cd C:\\ML\\app", "Pindah ke folder proyek"),
        ("2", "Virtual environment", "py -3 -m venv env", "Membuat virtual environment terisolasi"),
        ("3", "Aktivasi environment", ".\\env\\Scripts\\activate", "Mengaktifkan environment pada terminal"),
        ("4", "Upgrade pip", "python -m pip install --upgrade pip", "Memperbarui paket pengelola dependensi"),
        ("5", "Memasang Streamlit", "pip install streamlit", "Framework utama antarmuka web"),
        ("6", "Memasang library ML", "pip install pandas numpy scikit-learn joblib matplotlib seaborn", "Pengolahan data dan machine learning"),
        ("7", "Memasang library grafik", "pip install altair plotly", "Visualisasi grafik interaktif modern")
    ]
    add_docx_table(doc, ["No", "Langkah", "Perintah Terminal", "Fungsi"], installs, [0.4, 1.5, 2.3, 2.3])

    doc.add_heading("1.2.3 Library yang Dipasang dan Perannya", level=3)
    libs_info = [
        ("streamlit", "Membangun dashboard analitik web interaktif berbasis Python secara reaktif."),
        ("pandas", "Membaca berkas dataset 'processed.cleveland.data', membersihkan nilai '?', dan filter tabel."),
        ("numpy", "Operasi transformasi matematika matriks, normalisasi log1p, dan kalkulasi array."),
        ("scikit-learn", "Pipeline pemodelan (SimpleImputer, RobustScaler, OneHotEncoder, RandomForestClassifier)."),
        ("joblib", "Serialisasi dan pemuatan model terlatih ('model_heart_disease_best.joblib')."),
        ("matplotlib & seaborn", "Menghasilkan grafik diagnostik statis seperti heatmap matriks korelasi Pearson."),
        ("altair & plotly", "Menyajikan visualisasi data interaktif dengan tooltip kaya untuk eksplorasi data klinis.")
    ]
    add_docx_table(doc, ["Library", "Peran dalam Praktikum Cleveland Heart Disease"], libs_info, [1.8, 4.7])

    doc.add_heading("1.3 Persiapan File Kerja dan Aplikasi Pertama", level=2)
    doc.add_heading("1.3.1 Struktur Direktori Proyek", level=3)
    doc.add_paragraph(
        "C:\\ML\\app\\\n"
        "├── .streamlit/config.toml\n"
        "├── assets/heart-pulse.svg\n"
        "├── heart+disease/processed.cleveland.data\n"
        "├── bab2.py\n"
        "├── main.py\n"
        "├── model_heart_disease_best.joblib\n"
        "└── requirements.txt"
    )

    doc.add_heading("1.3.2 Tahapan Pembuatan Aplikasi Pertama", level=3)
    steps_first = [
        ("1", "Menempatkan dataset", "Menyalin 'processed.cleveland.data' ke folder 'heart+disease'"),
        ("2", "Membuat skrip utama", "Membuat berkas 'main.py' di folder C:\\ML\\app"),
        ("3", "Menulis kode awal", "Mengimpor Streamlit dan menampilkan judul serta identitas kelompok"),
        ("4", "Menjalankan aplikasi", "Mengeksekusi perintah 'streamlit run main.py' di terminal"),
        ("5", "Memeriksa browser", "Membuka http://localhost:8501 untuk verifikasi antarmuka")
    ]
    add_docx_table(doc, ["No", "Tahapan", "Keterangan"], steps_first, [0.4, 2.0, 4.1])

    doc.add_heading("1.3.3 Kode main.py Aplikasi Pertama & Pengujian Pembacaan Data", level=3)
    p_code = doc.add_paragraph()
    p_code.add_run(
        "import streamlit as st\n"
        "import pandas as pd\n\n"
        "st.set_page_config(page_title='Kardia - Heart Disease', page_icon='🫀', layout='wide')\n"
        "st.title('Aplikasi Deteksi Risiko Jantung - Kardia')\n"
        "st.write('Kelompok 7:')\n"
        "st.write('• Fajar Ramadhan (241011400419)')\n"
        "st.write('• Nofal Nurfadilah (241011402283)')\n"
        "st.write('• Syafiq Maulana (241011401965)')\n"
        "st.caption('Implementasi Framework Streamlit Bab 1 & 2 pada Dataset Cleveland Heart Disease')\n\n"
        "kolom = ['age', 'sex', 'cp', 'trestbps', 'chol', 'fbs', 'restecg',\n"
        "         'thalach', 'exang', 'oldpeak', 'slope', 'ca', 'thal', 'target']\n"
        "df = pd.read_csv('heart+disease/processed.cleveland.data', header=None, names=kolom, na_values='?')\n"
        "df['target'] = (df['target'] > 0).astype(int)\n"
        "st.write(f'Jumlah Baris: **{df.shape[0]}** | Jumlah Kolom: **{df.shape[1]}**')\n"
        "st.dataframe(df.head())"
    )
    p_code.style.font.name = 'Consolas'
    p_code.style.font.size = Pt(8.5)

    doc.add_heading("1.3.4 Masalah yang Sering Muncul pada Bab I", level=3)
    trouble1 = [
        ("streamlit : not recognized", "Environment belum aktif", "Jalankan .\\env\\Scripts\\activate"),
        ("Script disabled PowerShell", "ExecutionPolicy dibatasi", "Gunakan Command Prompt atau ubah ExecutionPolicy"),
        ("FileNotFoundError data", "Path relatif tidak sesuai", "Pastikan terminal berada di C:\\ML\\app"),
        ("Port 8501 is in use", "Server lain masih berjalan", "Jalankan dengan flag --server.port 8502")
    ]
    add_docx_table(doc, ["Pesan Error", "Penyebab", "Solusi"], trouble1, [2.0, 2.0, 2.5])

    doc.add_page_break()

    # BAB II
    doc.add_heading("BAB II — IMPLEMENTASI DASAR STREAMLIT DENGAN DATASET CLEVELAND HEART DISEASE", level=1)
    doc.add_paragraph(
        "Bab ini mempraktikkan teori dasar dari Bab 2 modul Implementasi Machine Learning berbasis Web dengan Framework Streamlit. "
        "Seluruh data acak modul diganti dengan pemuatan data riil Cleveland Heart Disease pada berkas bab2.py dan main.py."
    )

    doc.add_heading("2.1 Elemen Teks dan Pengaturan Judul", level=2)
    texts_syntax = [
        ("st.set_page_config()", "Konfigurasi tab & layout", "Tab bertuliskan 'Dashboard Cleveland', layout 'wide'"),
        ("st.title()", "Judul utama H1", "Teks judul besar di bagian paling atas halaman"),
        ("st.header() & subheader()", "Judul seksi dan subseksi", "Pemisah visual antarblok analisis data"),
        ("st.markdown()", "Teks kaya (Markdown)", "Teks tebal, miring, dan warna :blue[], :green[], :red[]"),
        ("st.caption()", "Keterangan kecil abu-abu", "Identitas praktikan dan metadata lisensi edukasi"),
        ("st.latex()", "Formula matematika KaTeX", "Menampilkan rumus log1p, RobustScaler, dan fungsi Sigmoid"),
        ("st.divider()", "Garis batas horizontal", "Pemisah antarkomponen yang rapi dan estetis")
    ]
    add_docx_table(doc, ["Sintaks", "Fungsi", "Hasil Visual"], texts_syntax, [1.8, 2.0, 2.7])

    doc.add_heading("2.2 Memuat dan Menampilkan Data", level=2)
    compare_data = [
        ("Sumber Data", "np.random.randn(10, 5)", "pd.read_csv('heart+disease/processed.cleveland.data')"),
        ("Ukuran / Dimensi", "10 baris × 5 kolom", "303 baris × 14 kolom"),
        ("Nama Kolom", "col 0 s.d. col 4", "age, sex, cp, trestbps, chol, thalach, target, dll."),
        ("Konsistensi", "Berubah setiap rerun", "Deterministik dan berbasis data klinis nyata"),
        ("Caching Data", "Tidak menggunakan cache", "Memakai @st.cache_data untuk efisiensi memori")
    ]
    add_docx_table(doc, ["Aspek Komparasi", "Modul Streamlit", "Laporan Praktikum Kelompok"], compare_data, [1.5, 2.2, 2.8])

    doc.add_heading("2.2.1 Ringkasan Data Klinis dengan st.metric()", level=3)
    metric_data = [
        ("Total Pasien", "303 orang", "-", "Jumlah sampel observasi pasien"),
        ("Prevalensi Sakit Jantung", "45.9%", "+0.0% vs populasi", "Proporsi diagnosis positif koroner"),
        ("Rata-rata Usia", "54.4 thn", "+0.0 thn", "Rata-rata usia populasi terdata"),
        ("Rata-rata Kolesterol", "246.7 mg/dL", "+46.7 vs normal", "Berada di atas ambang batas aman 200 mg/dL")
    ]
    add_docx_table(doc, ["Metrik", "Nilai Tampil", "Delta", "Makna Klinis"], metric_data, [1.5, 1.2, 1.3, 2.5])

    doc.add_heading("2.3 Visualisasi Data (Grafik)", level=2)
    graphs_info = [
        ("st.scatter_chart()", "thalach vs oldpeak (warna target)", "Klaster sehat (kanan bawah) vs berpenyakit (kiri atas)"),
        ("st.bar_chart()", "Rata kolesterol per ChestPain", "Prevalensi tertinggi ada pada tipe asimtomatik (72.9%)"),
        ("st.line_chart() & area_chart()", "Tekanan darah & kolesterol terurut usia", "Tren kenaikan parameter vaskular seiring pertambahan usia"),
        ("st.altair_chart()", "Scatter usia vs kolesterol interaktif", "Dilengkapi tooltip lengkap per pasien"),
        ("st.plotly_chart()", "Boxplot kolesterol per status", "Distribusi dan visualisasi outlier kuartil"),
        ("st.pyplot()", "Seaborn heatmap korelasi", "Menunjukkan multikolinearitas rendah antarfitur kontinu")
    ]
    add_docx_table(doc, ["Fungsi Grafik", "Variabel yang Dianalisis", "Temuan Klinis"], graphs_info, [1.8, 2.2, 2.5])

    doc.add_heading("2.4 Penggunaan Input Form dan Interaktivitas", level=2)
    doc.add_paragraph(
        "Widget input diintegrasikan ke panel st.sidebar untuk menyaring DataFrame secara reaktif: selectbox jenis kelamin, "
        "selectbox tipe nyeri dada, slider rentang usia dua ujung (29-77), slider rentang kolesterol (126-564), dan checkbox. "
        "Jika kombinasi filter menghasilkan data kosong, sistem memanggil st.warning() dan st.stop() secara anggun."
    )

    simulations = [
        ("Tanpa filter (Populasi Total)", "303", "45.9%", "54.4 thn", "246.7 mg/dL", "149.6 bpm"),
        ("Gender = Laki-laki", "206", "55.3% (+9.5%)", "53.8 thn", "239.6 mg/dL", "148.8 bpm"),
        ("Gender = Perempuan", "97", "25.8% (-20.1%)", "55.7 thn", "261.8 mg/dL", "151.2 bpm"),
        ("ChestPain = Asimtomatik", "144", "72.9% (+27.0%)", "55.7 thn", "250.5 mg/dL", "140.7 bpm"),
        ("Usia 60 – 77 tahun", "91", "58.2% (+12.4%)", "64.6 thn", "258.9 mg/dL", "140.5 bpm"),
        ("Kolesterol > 260 mg/dL", "107", "53.3% (+7.4%)", "56.6 thn", "300.5 mg/dL", "146.1 bpm")
    ]
    add_docx_table(doc, ["Filter", "Pasien", "Prevalensi", "Usia", "Kolesterol", "Thalach"], simulations, [1.8, 0.7, 1.2, 0.9, 1.1, 0.8])

    doc.add_heading("2.5 Penataan Tata Letak (Layouting), Media, dan Control Flow", level=2)
    doc.add_paragraph("• Layouting: st.sidebar memisahkan filter; st.columns menjajarkan metrik dan grafik; st.tabs memisahkan seksi secara modular; st.expander menyembunyikan kamus medis.")
    doc.add_paragraph("• Media: st.image (diagram anatomi jantung), st.audio (auskultasi detak jantung), st.video (video edukasi kesehatan).")
    doc.add_paragraph("• Control Flow: st.form() dan st.form_submit_button() mengisolasi inferensi model Random Forest sehingga responsivitas aplikasi tetap terjaga.")

    layout_comp = [
        ("Widget Filter", "Bercampur di halaman utama", "Tersusun rapi di panel sidebar sisi kiri"),
        ("Kartu Metrik (KPI)", "Menumpuk ke bawah", "Sejajar 4 kolom ke samping (st.columns(4))"),
        ("Visualisasi Grafik", "Tersusun vertikal panjang", "Berdampingan dalam grid dua kolom (st.columns(2))"),
        ("Formulir Input", "Rerun otomatis di tiap sentuhan", "Diisolasi st.form(), diproses saat tombol submit ditekan"),
        ("Penyajian Informasi", "Semua tampil tanpa pemisah", "Dikelompokkan modular via st.tabs() & st.expander()")
    ]
    add_docx_table(doc, ["Aspek", "Sebelum Layouting", "Sesudah Layouting"], layout_comp, [1.5, 2.5, 2.5])

    doc.add_heading("2.6 Ringkasan Bab II", level=2)
    doc.add_paragraph(
        "Seluruh komponen materi Bab 2 dari buku panduan berhasil diintegrasikan secara optimal dengan data klinis nyata "
        "Cleveland Heart Disease, menghasilkan antarmuka web analisis risiko jantung yang fungsional, interaktif, dan informatif."
    )

    doc.add_heading("2.7 Masalah yang Sering Muncul pada Bab II", level=2)
    trouble2 = [
        ("ValueError '?' pada ca/thal", "Dataset mentah ada tanda tanya", "Gunakan na_values='?' pada pd.read_csv()"),
        ("scatter_chart not found", "Streamlit versi lama (<1.25)", "Update: pip install --upgrade streamlit"),
        ("Data kosong saat filter ketat", "Filter menghasilkan 0 baris", "Tambahkan if data.empty: st.warning(); st.stop()"),
        ("Form must have submit button", "Lupa st.form_submit_button", "Pastikan submit button dipanggil di dalam scope form")
    ]
    add_docx_table(doc, ["Masalah", "Penyebab", "Solusi"], trouble2, [2.0, 2.0, 2.5])

    doc.add_page_break()

    # LAMPIRAN KODE
    doc.add_heading("LAMPIRAN: KODE LENGKAP APLIKASI (bab2.py)", level=1)
    doc.add_paragraph("Kode program lengkap berikut tersimpan pada berkas bab2.py:")
    
    bab2_path = Path("c:/ML/app/bab2.py")
    if bab2_path.exists():
        with open(bab2_path, "r", encoding="utf-8") as f:
            code_text = f.read()
    else:
        code_text = "# bab2.py code"

    p_code_full = doc.add_paragraph()
    p_code_full.add_run(code_text)
    p_code_full.style.font.name = 'Consolas'
    p_code_full.style.font.size = Pt(8.5)

    doc.save(filename)
    print(f"DOCX successfully generated: {filename}")

# ==============================================================================
# MAIN EXECUTION
# ==============================================================================
if __name__ == "__main__":
    out_dir_app = Path("c:/ML/app")
    out_dir_root = Path("c:/ML")

    pdf_path_app = out_dir_app / "LAPORAN_TUTORIAL_BAB1-2_HEART_DISEASE.pdf"
    docx_path_app = out_dir_app / "LAPORAN_TUTORIAL_BAB1-2_HEART_DISEASE.docx"

    pdf_path_root = out_dir_root / "LAPORAN_TUTORIAL_BAB1-2_HEART_DISEASE.pdf"
    docx_path_root = out_dir_root / "LAPORAN_TUTORIAL_BAB1-2_HEART_DISEASE.docx"

    print("Generating PDF...")
    create_pdf_report(str(pdf_path_app))
    
    print("Generating DOCX...")
    create_docx_report(str(docx_path_app))

    # Salin ke root c:\ML
    import shutil
    shutil.copyfile(str(pdf_path_app), str(pdf_path_root))
    shutil.copyfile(str(docx_path_app), str(docx_path_root))

    print(f"All reports successfully generated in:")
    print(f"1. {pdf_path_root}")
    print(f"2. {docx_path_root}")
    print(f"3. {pdf_path_app}")
    print(f"4. {docx_path_app}")

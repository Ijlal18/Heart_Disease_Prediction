from __future__ import annotations

import io
from pathlib import Path

import altair as alt
import joblib
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import plotly.express as px
from sklearn.compose import ColumnTransformer
from sklearn.decomposition import PCA
from sklearn.impute import SimpleImputer
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import FunctionTransformer, OneHotEncoder, RobustScaler
import streamlit as st


# ==============================================================================
# KONFIGURASI DIREKTORI & PATH APLIKASI
# ==============================================================================
APP_DIR = Path(__file__).resolve().parent
ASSETS_DIR = APP_DIR / "assets"
MODEL_PATH = APP_DIR / "model_heart_disease_best.joblib"
DATA_PATH = APP_DIR / "heart+disease" / "processed.cleveland.data"
ICON_PATH = ASSETS_DIR / "heart-pulse.svg"

# Gambar-gambar hasil eksekusi CRISP-DM dari Final_Model_Heart_Disease(GPT).ipynb
IMG_FASE2_EDA = ASSETS_DIR / "fase2_eda_diagnostik.png"
IMG_FASE3_PREP = ASSETS_DIR / "fase3_preprocessing_scaling.png"
IMG_FASE5_EVAL = ASSETS_DIR / "fase5_evaluation_roc_curves.png"
IMG_FASE6_CM = ASSETS_DIR / "fase6_confusion_matrix.png"

# Definisi nama kolom sesuai dataset Cleveland
DATA_COLUMNS = [
    "age",
    "sex",
    "cp",
    "trestbps",
    "chol",
    "fbs",
    "restecg",
    "thalach",
    "exang",
    "oldpeak",
    "slope",
    "ca",
    "thal",
    "target",
]
FEATURE_COLUMNS = DATA_COLUMNS[:-1]

FEATURE_LABELS = {
    "age": "Usia (tahun)",
    "sex": "Jenis kelamin",
    "cp": "Tipe nyeri dada",
    "trestbps": "Tekanan darah istirahat (mmHg)",
    "chol": "Kolesterol serum (mg/dL)",
    "fbs": "Gula darah puasa > 120 mg/dL",
    "restecg": "Hasil EKG saat istirahat",
    "thalach": "Denyut jantung maksimum (bpm)",
    "exang": "Angina akibat olahraga",
    "oldpeak": "Depresi ST akibat olahraga (mm)",
    "slope": "Kemiringan segmen ST latihan",
    "ca": "Jumlah pembuluh besar berwarna",
    "thal": "Hasil scintigraphy thallium",
}

CHOICES = {
    "sex": {0, 1},
    "cp": {1, 2, 3, 4},
    "fbs": {0, 1},
    "restecg": {0, 1, 2},
    "exang": {0, 1},
    "slope": {1, 2, 3},
    "ca": {0, 1, 2, 3},
    "thal": {3, 6, 7},
}

CHOICE_LABELS = {
    "sex": {0: "Perempuan (0)", 1: "Laki-laki (1)"},
    "cp": {
        1: "Angina tipikal (1)",
        2: "Angina atipikal (2)",
        3: "Nyeri non-angina (3)",
        4: "Asimtomatik (4)",
    },
    "fbs": {0: "Tidak / normal <= 120 mg/dL (0)", 1: "Ya / tinggi > 120 mg/dL (1)"},
    "restecg": {
        0: "Normal (0)",
        1: "Abnormalitas gelombang ST-T (1)",
        2: "Kemungkinan hipertrofi ventrikel kiri (2)",
    },
    "exang": {0: "Tidak (0)", 1: "Ya (1)"},
    "slope": {
        1: "Menanjak / upsloping (1)",
        2: "Datar / flat (2)",
        3: "Menurun / downsloping (3)",
    },
    "ca": {
        0: "0 pembuluh darah",
        1: "1 pembuluh darah",
        2: "2 pembuluh darah",
        3: "3 pembuluh darah",
    },
    "thal": {
        3: "Normal (3)",
        6: "Defek tetap / fixed defect (6)",
        7: "Defek reversibel / reversible defect (7)",
    },
}

# Hasil 5-Fold Stratified Cross-Validation dari Fase 5 Notebook
CV_RESULTS = pd.DataFrame(
    [
        ("Random Forest (Balanced, 200 trees)", 0.8097, 0.8146, 0.8058, 0.7648, 0.8063, 0.9048),
        ("Logistic Regression + PCA (90%)", 0.8429, 0.8469, 0.8400, 0.8103, 0.8407, 0.9031),
        ("Logistic Regression (Balanced)", 0.8553, 0.8625, 0.8512, 0.8099, 0.8528, 0.9028),
        ("K-Nearest Neighbors (k=7)", 0.8303, 0.8356, 0.8268, 0.7917, 0.8273, 0.8896),
        ("SVM (Kernel RBF, Balanced)", 0.8014, 0.8038, 0.7988, 0.7739, 0.7990, 0.8852),
        ("Gaussian Naive Bayes", 0.6326, 0.7524, 0.6078, 0.3079, 0.5425, 0.8787),
        ("Decision Tree (max_depth=4)", 0.7150, 0.7189, 0.7123, 0.6921, 0.7107, 0.7810),
    ],
    columns=[
        "Model",
        "Accuracy",
        "Precision-Macro",
        "Recall-Macro",
        "Recall-Kelas-1",
        "F1-Macro",
        "ROC-AUC",
    ],
)


# ==============================================================================
# KONFIGURASI TAMPILAN & TEMA STREAMLIT
# ==============================================================================
st.set_page_config(
    page_title="Kardia | Prediksi Penyakit Jantung",
    page_icon=str(ICON_PATH) if ICON_PATH.is_file() else "🫀",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    :root { --ink: #14324b; --teal: #087e8b; --mint: #e7f5f2; }
    .stApp { background: linear-gradient(180deg, #f7fbfc 0%, #ffffff 40%); }
    [data-testid="stSidebar"] { background: #edf6f7; }
    .hero {
        padding: 1.45rem 1.7rem; border-radius: 18px;
        background: linear-gradient(115deg, #123b55, #087e8b);
        color: white; margin-bottom: 1rem;
    }
    .hero h1 { color: white; margin-bottom: .3rem; }
    .hero p { color: #e5f4f4; margin: 0; }
    .note {
        padding: .8rem 1rem; border-left: 4px solid #e6a23c;
        background: #fff8e9; border-radius: 5px; color: #553d10; margin-bottom: 1rem;
    }
    .metric-badge {
        background: #e7f5f2; border: 1px solid #087e8b; border-radius: 8px;
        padding: 0.5rem 0.8rem; font-weight: 600; color: #14324b; display: inline-block;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# ENGINE UTAMA: PEMUATAN MODEL & DATASET (CACHE SCALABLE)
# ==============================================================================
def patch_imputer(obj):
    """Menjamin kompatibilitas atribut internal scikit-learn (_fill_dtype) pada SimpleImputer lintas versi Python/sklearn."""
    if obj is None:
        return
    if hasattr(obj, "statistics_") and not hasattr(obj, "_fill_dtype"):
        stats = getattr(obj, "statistics_", None)
        dtype = stats.dtype if hasattr(stats, "dtype") else np.float64
        setattr(obj, "_fill_dtype", dtype)
    if hasattr(obj, "named_steps"):
        for step in obj.named_steps.values():
            patch_imputer(step)
    if hasattr(obj, "transformers_"):
        for item in obj.transformers_:
            if len(item) >= 2:
                patch_imputer(item[1])
    elif hasattr(obj, "transformers"):
        for item in obj.transformers:
            if len(item) >= 2:
                patch_imputer(item[1])


@st.cache_resource
def load_model():
    """Memuat pipeline model final scikit-learn (.joblib) dengan patch kompatibilitas."""
    m = joblib.load(MODEL_PATH)
    patch_imputer(m)
    return m


@st.cache_data
def load_dataset() -> pd.DataFrame:
    """Memuat dataset mentah Cleveland Heart Disease dan binarisasi target."""
    data = pd.read_csv(
        DATA_PATH,
        header=None,
        names=DATA_COLUMNS,
        na_values="?",
    )
    # Binarisasi sesuai metodologi CRISP-DM: 0 -> Sehat (0), 1-4 -> Sakit (1)
    data["target_binary"] = (data["target"] > 0).astype("int64")
    return data


if not MODEL_PATH.is_file():
    st.error(f"Berkas model tidak ditemukan di: {MODEL_PATH}")
    st.stop()
if not DATA_PATH.is_file():
    st.error(f"Dataset Cleveland tidak ditemukan di: {DATA_PATH}")
    st.stop()

model = load_model()
dataset = load_dataset()


def show_medical_disclaimer() -> None:
    """Menampilkan disclaimer etika & klinis medis standar."""
    st.markdown(
        '<div class="note"><strong>Pemberitahuan Medis:</strong> Aplikasi ini '
        "adalah demonstrasi pembelajaran machine learning berbasis dataset Cleveland. "
        "Hasil klasifikasi dan skor probabilitas adalah keluaran inferensi model statistik, "
        "bukan diagnosis medis formal dan tidak dapat menggantikan pemeriksaan dokter spesialis jantung.</div>",
        unsafe_allow_html=True,
    )


def display_class_name(value: int) -> str:
    """Memberikan label yang jelas pada keluaran kelas prediksi."""
    if value == 0:
        return "Kelas 0 — Tidak Terindikasi Penyakit Jantung (Negatif)"
    return "Kelas 1 — Terindikasi Penyakit Jantung (Positif)"


def predict_patient(patient_dict: dict) -> dict:
    """
    Engine inferensi untuk satu pasien sesuai implementasi di notebook Cell 12:
    Memvalidasi masukan 13 fitur, mengeksekusi pipeline ColumnTransformer + Model,
    dan mengembalikan kelas serta probabilitas kedua kelas.
    """
    missing_features = [c for c in FEATURE_COLUMNS if c not in patient_dict]
    extra_features = [c for c in patient_dict if c not in FEATURE_COLUMNS]
    if missing_features:
        raise ValueError(f"Fitur berikut belum diberikan: {missing_features}")
    if extra_features:
        raise ValueError(f"Fitur tidak dikenal: {extra_features}")

    patient_df = pd.DataFrame([patient_dict], columns=FEATURE_COLUMNS)
    predicted_class = int(model.predict(patient_df)[0])
    class_1_index = list(model.classes_).index(1)
    class_0_index = list(model.classes_).index(0)
    probs = model.predict_proba(patient_df)[0]
    prob_class_1 = float(probs[class_1_index])
    prob_class_0 = float(probs[class_0_index])

    return {
        "predicted_class": predicted_class,
        "predicted_label": display_class_name(predicted_class),
        "prob_class_0": prob_class_0,
        "prob_class_1": prob_class_1,
        "features_df": patient_df,
    }


def get_positive_probability(features: pd.DataFrame) -> np.ndarray:
    """Mengambil vektor probabilitas Kelas 1 untuk sekumpulan sampel data."""
    class_index = list(model.classes_).index(1)
    return model.predict_proba(features)[:, class_index]


@st.cache_data
def compute_pca_projection() -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Menjalankan PCA pada fitur yang telah ditransformasikan oleh preprocessor pipeline,
    menghasilkan rasio variansi komponen dan koordinat proyeksi 2D.
    """
    clean_data = dataset.dropna(subset=FEATURE_COLUMNS).copy()
    X = clean_data[FEATURE_COLUMNS]
    y = clean_data["target_binary"]

    preprocessor = model.named_steps["prep"]
    try:
        X_transformed = preprocessor.transform(X)
        pca = PCA(n_components=0.90, random_state=42)
        X_pca = pca.fit_transform(X_transformed)

        explained_df = pd.DataFrame(
            {
                "Komponen": [f"PC{i+1}" for i in range(pca.n_components_)],
                "Rasio Variansi": pca.explained_variance_ratio_,
                "Variansi Kumulatif": np.cumsum(pca.explained_variance_ratio_),
            }
        )

        proj_df = pd.DataFrame(
            {
                "PC1": X_pca[:, 0],
                "PC2": X_pca[:, 1],
                "Status": y.map({0: "Sehat (Kelas 0)", 1: "Penyakit Jantung (Kelas 1)"}),
            }
        )
        return explained_df, proj_df
    except Exception:
        # Fallback robust jika terjadi perbedaan lingkungan server scikit-learn
        from sklearn.preprocessing import RobustScaler as RS
        X_filled = X.fillna(X.median())
        X_scaled = RS().fit_transform(X_filled)
        pca_fb = PCA(n_components=0.90, random_state=42)
        X_pca_fb = pca_fb.fit_transform(X_scaled)
        explained_df = pd.DataFrame(
            {
                "Komponen": [f"PC{i+1}" for i in range(pca_fb.n_components_)],
                "Rasio Variansi": pca_fb.explained_variance_ratio_,
                "Variansi Kumulatif": np.cumsum(pca_fb.explained_variance_ratio_),
            }
        )
        proj_df = pd.DataFrame(
            {
                "PC1": X_pca_fb[:, 0],
                "PC2": X_pca_fb[:, 1],
                "Status": y.map({0: "Sehat (Kelas 0)", 1: "Penyakit Jantung (Kelas 1)"}),
            }
        )
        return explained_df, proj_df


# ==============================================================================
# 1. PENGANTAR: BERANDA
# ==============================================================================
def render_home() -> None:
    st.markdown(
        """
        <div class="hero">
        <h1>Kardia — Sistem Klasifikasi Penyakit Jantung</h1>
        <p>Aplikasi Machine Learning berbasis Streamlit dengan metodologi CRISP-DM dan Pipeline Scikit-Learn.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.text("Implementasi Tugas Praktikum Machine Learning · Cleveland Heart Disease Dataset")
    show_medical_disclaimer()
    st.write("")

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Observasi Cleveland", f"{len(dataset):,} Pasien")
    col2.metric("Fitur Masukan", f"{len(FEATURE_COLUMNS)} Parameter")
    col3.metric("ROC-AUC 5-Fold CV", "0,9048")
    col4.metric("Recall Kelas 1 (Holdout)", "92,86%")

    st.header("Tujuan & Konteks Klinis")
    left, right = st.columns([1.25, 1])
    with left:
        st.write(
            "Aplikasi ini mengimplementasikan model machine learning klasifikasi biner "
            "untuk memprediksi risiko penyakit jantung koroner (CAD). Data asli memiliki target bertingkat 0–4, "
            "yang dikonversikan menjadi dua kelas: **Kelas 0 (Sehat)** dan **Kelas 1 (Terindikasi Penyakit Jantung)**."
        )
        st.latex(r"\mathrm{Recall}_{\text{Kelas 1}} = \frac{TP}{TP + FN} = \frac{26}{26 + 2} = 92{,}86\%")
        st.caption(
            "Dalam diagnostik medis, metrik **Recall Kelas 1 (Sensitivitas)** dan **ROC-AUC** diprioritaskan "
            "karena kegagalan mendeteksi pasien yang sakit (*False Negative*) memiliki risiko komplikasi klinis fatal."
        )
    with right:
        counts = (
            dataset["target_binary"]
            .value_counts()
            .sort_index()
            .rename(index={0: "Kelas 0 (Sehat)", 1: "Kelas 1 (Penyakit Jantung)"})
            .rename("Jumlah Pasien")
        )
        st.bar_chart(counts, color="#087e8b")
        st.caption("Distribusi seimbang: 164 pasien sehat (54,1%) dan 139 pasien sakit (45,9%).")

    with st.expander("Alur Metodologi CRISP-DM Proyek"):
        st.graphviz_chart(
            """
            digraph {
              rankdir=LR;
              node [shape=box, style="rounded,filled", fillcolor="#e7f5f2",
                    color="#087e8b", fontname="Arial", fontsize=10];
              a [label="1. Business\\nUnderstanding"];
              b [label="2. Data\\nUnderstanding"];
              c [label="3. Data\\nPreparation"];
              d [label="4. Modeling\\n(7 Algoritma)"];
              e [label="5. Evaluation\\n(5-Fold CV & ROC)"];
              f [label="6. Deployment\\n(Streamlit App)"];
              a -> b -> c -> d -> e -> f;
            }
            """
        )

    st.divider()
    with st.container(border=True):
        st.subheader("Model Klasifikasi Terbaik: Random Forest")
        st.write(
            "Berdasarkan benchmarking 7 arsitektur model pada Fase 5 notebook, **Random Forest Classifier** "
            "dengan parameter `n_estimators=200`, `max_depth=6`, dan `class_weight='balanced'` terpilih sebagai "
            "model terbaik dengan skor **ROC-AUC Cross-Validation 0,9048** dan **ROC-AUC Holdout 0,9502**."
        )
        with st.expander("Lihat Tabel Hasil 5-Fold Cross-Validation (7 Model)"):
            st.dataframe(
                CV_RESULTS.style.format(
                    {
                        "Accuracy": "{:.4f}",
                        "Precision-Macro": "{:.4f}",
                        "Recall-Macro": "{:.4f}",
                        "Recall-Kelas-1": "{:.4f}",
                        "F1-Macro": "{:.4f}",
                        "ROC-AUC": "{:.4f}",
                    }
                ),
                hide_index=True,
                width="stretch",
            )

    st.write("")
    st.header("Anggota Kelompok 3")

    col_m1, col_m2, col_m3 = st.columns(3)
    with col_m1:
        st.markdown(
            """
            <div style="background: white; border: 1px solid #e2e8f0; border-radius: 10px; padding: 1.1rem 1.25rem; min-height: 85px; box-shadow: 0 1px 2px rgba(0,0,0,0.03);">
                <div style="font-weight: 600; font-size: 1.02rem; color: #1e293b; margin-bottom: 0.6rem;">Miqdad Fairruz Haq</div>
                <div style="color: #64748b; font-size: 0.875rem;">NIM 241011400427</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col_m2:
        st.markdown(
            """
            <div style="background: white; border: 1px solid #e2e8f0; border-radius: 10px; padding: 1.1rem 1.25rem; min-height: 85px; box-shadow: 0 1px 2px rgba(0,0,0,0.03);">
                <div style="font-weight: 600; font-size: 1.02rem; color: #1e293b; margin-bottom: 0.6rem;">Mochammad Ijlal Annadhif</div>
                <div style="color: #64748b; font-size: 0.875rem;">NIM 241011401996</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col_m3:
        st.markdown(
            """
            <div style="background: white; border: 1px solid #e2e8f0; border-radius: 10px; padding: 1.1rem 1.25rem; min-height: 85px; box-shadow: 0 1px 2px rgba(0,0,0,0.03);">
                <div style="font-weight: 600; font-size: 1.02rem; color: #1e293b; margin-bottom: 0.6rem;">Muhammad Fadhil Rasya</div>
                <div style="color: #64748b; font-size: 0.875rem;">NIM 241011400418</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.write("")
    st.markdown(
        """
        <div style="margin-top: 0.3rem; margin-bottom: 0.85rem;">
            <div style="font-size: 0.95rem; color: #1e293b; margin-bottom: 0.25rem;">
                Dosen pengampu: <strong>Farizi Ilham, M.Kom.</strong>
            </div>
            <div style="font-size: 0.88rem; color: #64748b;">
                Program Studi Informatika, Fakultas Ilmu Komputer, Universitas Pamulang
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    with st.expander("Mengapa memprediksi risiko penyakit jantung penting?"):
        st.markdown(
            """
            * **Penyebab Kematian Nomor Satu**: Penyakit kardiovaskular adalah penyebab kematian tertinggi di dunia; skrining dini secara dramatis menurunkan risiko komplikasi fatal seperti infark miokard akut atau henti jantung mendadak.
            * **Efisiensi Biaya Perawatan**: Biaya tindakan kuratif darurat (*bypass* jantung, intervensi koroner perkutan / pasang ring) jauh lebih mahal dibandingkan pencegahan preventif melalui perubahan pola makan dan obat-obatan.
            * **Menjangkau Pasien Asimtomatik**: Temuan data membuktikan bahwa 72,9% pasien dengan nyeri dada asimtomatik (tanpa gejala khas) terbukti positif menderita penyakit jantung, sehingga model prediktif krusial mendeteksi bahaya laten yang tersembunyi.
            * **Optimasi Metrik Sensitivitas (Recall)**: Proporsi kelas penyakit mencapai ~45,9% dalam dataset, dan konsekuensi *false negative* (pasien sakit dinyatakan sehat) sangat fatal, sehingga model wajib dievaluasi dengan **Recall**, **F1-Score**, dan **ROC-AUC**, bukan sekadar akurasi.
            """
        )


# ==============================================================================
# 2. PENGANTAR: TENTANG DATASET
# ==============================================================================
def render_about_dataset() -> None:
    st.title("Tentang Dataset Cleveland Heart Disease")
    show_medical_disclaimer()
    st.write(
        "Dataset ini bersumber dari **UCI Machine Learning Repository** (Cleveland Clinic Foundation) "
        "yang dikumpulkan oleh Dr. Robert Detrano. Terdiri dari 303 rekam medis pasien dengan 13 parameter "
        "pemeriksaan klinis non-invasif dan semi-invasif."
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Observasi", f"{len(dataset)} baris")
    m2.metric("Jumlah Fitur", f"{len(FEATURE_COLUMNS)} kolom")
    m3.metric("Missing Values (ca)", "4 nilai")
    m4.metric("Missing Values (thal)", "2 nilai")

    st.subheader("1. Kamus Data Fitur Klinis")
    dict_df = pd.DataFrame(
        [
            ("age", "Numerik Kontinu", "29 – 77 tahun", "Usia pasien dalam tahun"),
            ("sex", "Kategorikal Biner", "0: Perempuan, 1: Laki-laki", "Jenis kelamin biologis pasien"),
            ("cp", "Kategorikal Nominal", "1: Tipikal, 2: Atipikal, 3: Non-angina, 4: Asimtomatik", "Kategori tipe nyeri dada"),
            ("trestbps", "Numerik Kontinu", "94 – 200 mmHg", "Tekanan darah istirahat saat masuk rumah sakit"),
            ("chol", "Numerik Kontinu", "126 – 564 mg/dL", "Kadar kolesterol serum darah"),
            ("fbs", "Kategorikal Biner", "0: <=120 mg/dL, 1: >120 mg/dL", "Gula darah puasa melebihi 120 mg/dL"),
            ("restecg", "Kategorikal Nominal", "0: Normal, 1: ST-T abnormal, 2: Hipertrofi ventrikel", "Hasil elektrokardiogram saat istirahat"),
            ("thalach", "Numerik Kontinu", "71 – 202 bpm", "Denyut jantung maksimum yang dicapai saat tes latihan"),
            ("exang", "Kategorikal Biner", "0: Tidak, 1: Ya", "Angina (nyeri dada) yang dipicu oleh olahraga"),
            ("oldpeak", "Numerik Kontinu", "0.0 – 6.2 mm", "Depresi segmen ST yang diinduksi oleh latihan"),
            ("slope", "Kategorikal Ordinal", "1: Upsloping, 2: Flat, 3: Downsloping", "Kemiringan puncak segmen ST saat latihan puncak"),
            ("ca", "Kategorikal Ordinal", "0, 1, 2, 3 pembuluh", "Jumlah pembuluh darah besar diwarnai fluoroskopi"),
            ("thal", "Kategorikal Nominal", "3: Normal, 6: Defek tetap, 7: Defek reversibel", "Hasil tes thallium scintigraphy"),
            ("target", "Biner (0 / 1)", "0: Sehat, 1: Penyakit Jantung", "Diagnosis penyakit jantung koroner (penyempitan pembuluh darah >50%)"),
        ],
        columns=["Nama Fitur", "Tipe Data", "Rentang / Nilai", "Deskripsi Klinis"],
    )
    st.dataframe(dict_df, hide_index=True, width="stretch")

    st.subheader("2. Pratinjau Dataframe Interaktif")
    st.dataframe(
        dataset[DATA_COLUMNS + ["target_binary"]].head(20),
        hide_index=True,
        width="stretch",
    )

    st.subheader("3. Sampel Data Terformat")
    st.table(
        dataset[["age", "sex", "cp", "trestbps", "chol", "thalach", "target_binary"]]
        .head(6)
        .rename(columns=FEATURE_LABELS | {"target_binary": "Label Target (0/1)"})
    )

    with st.expander("Editor Data Interaktif (Simulasi Masukan)"):
        edited = st.data_editor(
            dataset[FEATURE_COLUMNS].head(8),
            num_rows="dynamic",
            width="stretch",
            key="about_dataset_editor",
        )
        st.download_button(
            "Unduh Data Terpilih (CSV)",
            data=edited.to_csv(index=False).encode("utf-8"),
            file_name="sampel_data_cleveland.csv",
            mime="text/csv",
        )


# ==============================================================================
# 3. PENGANTAR: EKSPLORASI DATA (EDA)
# ==============================================================================
def render_eda() -> None:
    st.title("Eksplorasi Data (EDA Diagnostik)")
    show_medical_disclaimer()
    st.write(
        "Pada tahapan **CRISP-DM Fase 2 (Data Understanding)**, dilakukan eksplorasi diagnostik "
        "menyeluruh untuk mengevaluasi sebaran kelas target, integritas data (missing value), "
        "multikolinearitas (VIF), dan korelasi antarfitur klinis."
    )

    # OUTPUT GAMBAR DARI FINAL MODEL NOTEBOOK CELL 4
    if IMG_FASE2_EDA.is_file():
        st.subheader("Grafik Diagnostik Komprehensif (CRISP-DM Fase 2 Notebook)")
        st.image(
            str(IMG_FASE2_EDA),
            caption="Gambar 1: Output Multi-Panel EDA Diagnostik dari Notebook Final Model (Fase 2)",
            use_container_width=True,
        )
        st.caption(
            "Analisis 4 Kuadran: "
            "(1) Donut chart menunjukkan proporsi target seimbang (54.1% Kelas 0 vs 45.9% Kelas 1); "
            "(2) Bar chart missing value memperlihatkan nilai kosong hanya pada kolom ca (4 baris) dan thal (2 baris); "
            "(3) Uji VIF seluruh 5 fitur kontinu bernilai < 1.5, jauh di bawah ambang batas bahaya multikolinearitas 5.0; "
            "(4) Heatmap korelasi Pearson menunjukkan hubungan terkuat antara age vs thalach (-0.39) dan thalach vs oldpeak (-0.34)."
        )

    st.divider()

    eda_tab1, eda_tab2, eda_tab3 = st.tabs(
        ["Distribusi & Demografi", "Hubungan Fitur Klinis", "Interaktif: Kolesterol & Usia"]
    )

    with eda_tab1:
        st.subheader("1. Distribusi Kelas Target & Kelompok Usia Pasien")
        c1, c2 = st.columns(2)
        with c1:
            target_counts = (
                dataset["target_binary"]
                .value_counts()
                .sort_index()
                .rename(index={0: "Kelas 0 (Sehat)", 1: "Kelas 1 (Penyakit Jantung)"})
                .rename("Jumlah Pasien")
            )
            st.bar_chart(target_counts, color="#087e8b")
            st.caption("Distribusi seimbang: 164 pasien sehat (54,1%) dan 139 pasien sakit (45,9%).")
        with c2:
            age_data = dataset.assign(
                kelompok_usia=(dataset["age"] // 10 * 10).astype(int).astype(str) + "–"
                + (dataset["age"] // 10 * 10 + 9).astype(int).astype(str) + " th",
                Kelas=dataset["target_binary"].map({0: "Sehat", 1: "Penyakit Jantung"}),
            )
            age_counts = (
                age_data.groupby(["kelompok_usia", "Kelas"], observed=True)
                .size()
                .unstack(fill_value=0)
            )
            st.area_chart(age_counts, color=["#087e8b", "#e08e45"])
            st.caption("Kelompok usia 50-69 tahun memiliki konsentrasi kasus penyakit jantung tertinggi.")

        st.subheader("2. Sebaran Kolesterol Serum (mg/dL)")
        fig_chol, ax_chol = plt.subplots(figsize=(8, 3))
        ax_chol.hist(dataset["chol"].dropna(), bins=22, color="#087e8b", edgecolor="white")
        ax_chol.axvline(200, color="#f59e0b", linestyle="--", linewidth=1.5, label="Batas Normal (<200 mg/dL)")
        ax_chol.axvline(240, color="#ef4444", linestyle="--", linewidth=1.5, label="Batas Risiko Tinggi (>240 mg/dL)")
        ax_chol.set_title("Histogram Kolesterol Serum Pasien Cleveland")
        ax_chol.set_xlabel("Kolesterol (mg/dL)")
        ax_chol.set_ylabel("Frekuensi")
        ax_chol.legend()
        fig_chol.tight_layout()
        st.pyplot(fig_chol, clear_figure=True)
        plt.close(fig_chol)

    with eda_tab2:
        st.subheader("1. Denyut Jantung Maksimum (thalach) vs Depresi ST (oldpeak)")
        scatter_data = dataset.assign(
            Status=dataset["target_binary"].map({0: "Sehat", 1: "Penyakit Jantung"})
        )
        st.scatter_chart(scatter_data, x="thalach", y="oldpeak", color="Status")
        st.caption(
            "Pemisahan klaster jelas: Pasien sehat cenderung memiliki thalach tinggi (>150 bpm) "
            "dan oldpeak rendah (<1 mm), sedangkan pasien berpenyakit jantung menunjukkan respon sebaliknya."
        )

        st.subheader("2. Prevalensi Kasus Berdasarkan Tipe Nyeri Dada (cp)")
        cp_labels = {1: "Angina Tipikal", 2: "Angina Atipikal", 3: "Nyeri Non-Angina", 4: "Asimtomatik"}
        cp_df = dataset.assign(ChestPain=dataset["cp"].map(cp_labels))
        cp_summary = cp_df.groupby("ChestPain")["target_binary"].agg(
            Total="count",
            Positif="sum",
            Prevalensi=lambda x: round(x.mean() * 100, 1),
        ).reset_index()
        st.dataframe(cp_summary, hide_index=True, width="stretch")
        st.caption(
            "Temuan Kunci: Pasien 'Asimtomatik' memiliki prevalensi penyakit jantung tertinggi (72,9%), "
            "menegaskan bahaya serangan jantung tanpa keluhan nyeri dada konvensional."
        )

    with eda_tab3:
        st.subheader("Visualisasi Interaktif Plotly: Kolesterol per Status Pasien")
        fig_box = px.box(
            scatter_data,
            x="Status",
            y="chol",
            color="Status",
            points="all",
            title="Boxplot Sebaran Kolesterol Serum (Sehat vs Penyakit Jantung)",
            color_discrete_map={"Sehat": "#087e8b", "Penyakit Jantung": "#e08e45"},
        )
        st.plotly_chart(fig_box, width="stretch")


# ==============================================================================
# 4. PENGOLAHAN & MODEL: PREPROCESSING
# ==============================================================================
def render_preprocessing() -> None:
    st.title("Preprocessing & Rekayasa Fitur")
    show_medical_disclaimer()
    st.write(
        "Pada tahapan **CRISP-DM Fase 3 (Data Preparation)**, seluruh rekayasa fitur "
        "dienkapsulasi ke dalam arsitektur `ColumnTransformer` scikit-learn. "
        "Hal ini menjamin proses imputasi, transformasi non-linear, penskalaan, "
        "dan *one-hot encoding* terisolasi sempurna dari data uji untuk mencegah *data leakage*."
    )

    # OUTPUT GAMBAR DARI FINAL MODEL NOTEBOOK CELL 6
    if IMG_FASE3_PREP.is_file():
        st.subheader("Visualisasi Hasil Penskalaan & Transformasi (CRISP-DM Fase 3)")
        st.image(
            str(IMG_FASE3_PREP),
            caption="Gambar 2: Output Preprocessing dari Notebook Final Model (Fase 3)",
            use_container_width=True,
        )
        st.caption(
            "Analisis Grafik: "
            "(Kiri) Boxplot menunjukkan 5 fitur kontinu setelah penskalaan RobustScaler berpusat pada median 0 dengan IQR [-1, 1], "
            "menjaga kekebalan model terhadap outlier ekstrem; "
            "(Kanan) Distribusi KDE kolesterol serum membuktikan transformasi non-linear log1p berhasil "
            "mengurangi kemencengan (skewness dari +0.702 menjadi mendekati normal)."
        )

    st.divider()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Data Latih (Train 80%)", "242 baris")
    c2.metric("Data Uji (Holdout 20%)", "61 baris")
    c3.metric("Dimensi Pasca-Encoding", "32 kolom")
    c4.metric("Metode Pembagian", "Stratified Split (80:20)")

    st.subheader("1. Pipeline ColumnTransformer Scikit-Learn")
    st.write(
        "Arsitektur pipeline preprocessing membagi 13 fitur masukan ke dalam 4 jalur transformasi terpisah:"
    )

    prep_table = pd.DataFrame(
        [
            ("Jalur 1: Skewed Numeric (`chol`)", "Kolesterol serum (+0.702 skewness)", "log1p Transform -> RobustScaler", "Menormalisasi heavy-tail dan menstabilkan variansi"),
            ("Jalur 2: Regular Numeric (`age`, `trestbps`, `thalach`, `oldpeak`)", "Fitur kontinu reguler", "RobustScaler (IQR-based)", "Kebal terhadap nilai-nilai ekstrem (outlier)"),
            ("Jalur 3: Categorical with Missing (`ca`, `thal`)", "Fitur memiliki missing values", "SimpleImputer(most_frequent, indicator) -> OneHotEncoder", "Imputasi berbasis modus dan tracking nilai hilang"),
            ("Jalur 4: Regular Categorical (`sex`, `cp`, `fbs`, `restecg`, `exang`, `slope`)", "Kategori bersih tanpa missing", "OneHotEncoder(handle_unknown='ignore')", "Ekspansi representasi biner tanpa asumsi ordinalitas"),
        ],
        columns=["Jalur Pipeline", "Fitur Input", "Metode Transformasi", "Tujuan & Alasan Teknis"],
    )
    st.dataframe(prep_table, hide_index=True, width="stretch")

    st.subheader("2. Formulasi Matematis Transformasi")
    col_f1, col_f2 = st.columns(2)
    with col_f1:
        st.markdown("**Transformasi Non-Linear Kolesterol (log1p):**")
        st.latex(r"y = \ln(1 + x)")
        st.caption("Mereduksi koefisien kemencengan kolesterol dari +0,702 menjadi berdistribusi normal.")
    with col_f2:
        st.markdown("**Penskalaan Robust (IQR-Based Scaling):**")
        st.latex(r"z = \frac{x - \text{median}(x)}{\text{IQR}(x)} = \frac{x - Q_2}{Q_3 - Q_1}")
        st.caption("Penskalaan kebal terhadap outlier karena menggunakan median dan rentang interkuartil.")

    with st.expander("Lihat Potongan Kode Pipeline Asli dari Notebook"):
        st.code(
            """
preprocessor = ColumnTransformer(
    transformers=[
        # Jalur 1: Skewed numeric (chol)
        ("num_skewed", Pipeline([
            ("log", FunctionTransformer(np.log1p, feature_names_out="one-to-one")),
            ("scale", RobustScaler())
        ]), ["chol"]),

        # Jalur 2: Regular numeric
        ("num_regular", RobustScaler(), ["age", "trestbps", "thalach", "oldpeak"]),

        # Jalur 3: Categorical with missing values
        ("cat_impute", Pipeline([
            ("imputer", SimpleImputer(strategy="most_frequent", add_indicator=True)),
            ("ohe", OneHotEncoder(handle_unknown="ignore", sparse_output=False))
        ]), ["ca", "thal"]),

        # Jalur 4: Regular categorical
        ("cat_regular", OneHotEncoder(handle_unknown="ignore", sparse_output=False),
         ["sex", "cp", "fbs", "restecg", "exang", "slope"])
    ],
    remainder="drop"
)
            """,
            language="python",
        )


# ==============================================================================
# 5. PENGOLAHAN & MODEL: REDUKSI DIMENSI (PCA)
# ==============================================================================
def render_pca() -> None:
    st.title("Reduksi Dimensi (Principal Component Analysis)")
    show_medical_disclaimer()
    st.write(
        "Principal Component Analysis (PCA) diujikan pada **CRISP-DM Fase 4** "
        "untuk mereduksi dimensi 32 kolom hasil One-Hot Encoding dengan mempertahankan "
        "**90% variansi kumulatif** data (`n_components=0.90`)."
    )

    ev_df, proj_df = compute_pca_projection()

    c1, c2, c3 = st.columns(3)
    c1.metric("Dimensi Awal (Pasca-Encoding)", "32 Fitur")
    c2.metric("Komponen Utama Terpilih (90% Variansi)", f"{len(ev_df)} Komponen")
    c3.metric("Total Variansi Terjelaskan", f"{ev_df['Variansi Kumulatif'].iloc[-1]*100:.2f}%")

    st.subheader("1. Uji Multikolinearitas (Variance Inflation Factor - VIF)")
    vif_table = pd.DataFrame(
        {
            "Fitur Kontinu": ["age", "trestbps", "chol", "thalach", "oldpeak"],
            "VIF (dengan konstanta)": [1.45, 1.17, 1.10, 1.35, 1.23],
            "Ambang Batas VIF": ["< 5.0", "< 5.0", "< 5.0", "< 5.0", "< 5.0"],
            "Status": ["Bebas Multikolinearitas", "Bebas Multikolinearitas", "Bebas Multikolinearitas", "Bebas Multikolinearitas", "Bebas Multikolinearitas"],
        }
    )
    st.dataframe(vif_table, hide_index=True, width="stretch")
    st.caption("Seluruh nilai VIF < 1.5 membuktikan tidak ada risiko kolinearitas berlebih pada fitur kontinu.")

    st.subheader("2. Scree Plot & Variansi Kumulatif PCA")
    col_l, col_r = st.columns([1.2, 1])
    with col_l:
        st.bar_chart(ev_df.set_index("Komponen")["Rasio Variansi"], color="#087e8b")
        st.caption("PC1 menjelaskan 21,36% variansi, disusul PC2 sebesar 12,77%, dan PC3 sebesar 9,16%.")
    with col_r:
        st.line_chart(ev_df.set_index("Komponen")["Variansi Kumulatif"], color="#e08e45")
        st.caption(f"Dengan {len(ev_df)} komponen utama, lebih dari 90% total informasi data berhasil dipertahankan.")

    st.subheader("3. Proyeksi Spasial 2D (PC1 vs PC2)")
    st.scatter_chart(proj_df, x="PC1", y="PC2", color="Status")
    st.caption(
        "Proyeksi 2D memperlihatkan pemisahan klaster antara pasien sehat dan pasien penyakit jantung, "
        "yang memvalidasi bahwa ruang fitur memiliki daya diskriminasi yang kuat."
    )


# ==============================================================================
# 6. PENGOLAHAN & MODEL: MODELLING & EVALUASI
# ==============================================================================
def render_modeling_evaluation() -> None:
    st.title("Modelling & Evaluasi Komparatif")
    show_medical_disclaimer()
    st.write(
        "Pada **CRISP-DM Fase 5 (Evaluation)**, tujuh model kandidat diuji menggunakan "
        "**5-Fold Stratified Cross-Validation** pada 242 data latih, dan model terbaik "
        "dievaluasi pada 61 sampel data uji independen (*Holdout Test Set*)."
    )

    # OUTPUT GAMBAR DARI FINAL MODEL NOTEBOOK CELL 10
    if IMG_FASE5_EVAL.is_file():
        st.subheader("1. Evaluasi Komparatif 7 Model & Kurva ROC Out-of-Fold (Fase 5)")
        st.image(
            str(IMG_FASE5_EVAL),
            caption="Gambar 3: Perbandingan ROC-AUC vs Recall dan Kurva ROC Out-of-Fold 7 Model dari Notebook Final Model (Fase 5)",
            use_container_width=True,
        )
        st.caption(
            "Interpretasi Evaluasi: "
            "(Kiri) Random Forest mencapai ROC-AUC tertinggi (0.9048) di antara seluruh kandidat; "
            "(Kanan) Kurva ROC Out-of-Fold memperlihatkan seluruh model melengkung tajam ke sudut kiri atas, "
            "dengan Random Forest dan Logistic Regression menunjukkan stabilitas diskriminasi probabilitas terbaik."
        )

    st.divider()

    st.subheader("2. Tabel Metrik 5-Fold Stratified Cross-Validation")
    st.dataframe(
        CV_RESULTS.style.format(
            {
                "Accuracy": "{:.4f}",
                "Precision-Macro": "{:.4f}",
                "Recall-Macro": "{:.4f}",
                "Recall-Kelas-1": "{:.4f}",
                "F1-Macro": "{:.4f}",
                "ROC-AUC": "{:.4f}",
            }
        ),
        hide_index=True,
        width="stretch",
    )

    st.subheader("3. Evaluasi Akhir pada Holdout Test Set (61 Sampel)")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Akurasi Holdout", "86,89%")
    c2.metric("ROC-AUC Holdout", "0,9502")
    c3.metric("Recall Kelas 1 (Sensitivitas)", "92,86%")
    c4.metric("F1-Macro Holdout", "86,86%")

    # OUTPUT GAMBAR DARI FINAL MODEL NOTEBOOK CELL 12
    if IMG_FASE6_CM.is_file():
        st.subheader("4. Confusion Matrix Holdout Test Set (Fase 6 Notebook)")
        st.image(
            str(IMG_FASE6_CM),
            caption="Gambar 4: Confusion Matrix Data Uji Holdout dari Notebook Final Model (Fase 6)",
            use_container_width=True,
        )

    st.write("")
    st.subheader("5. Rincian Matriks Konfusi (Confusion Matrix)")
    cm_df = pd.DataFrame(
        [
            ("Aktual Sehat (Kelas 0)", "True Negative (TN) = 30", "False Positive (FP) = 3"),
            ("Aktual Sakit (Kelas 1)", "False Negative (FN) = 2", "True Positive (TP) = 26"),
        ],
        columns=["Kondisi Aktual", "Prediksi Kelas 0 (Sehat)", "Prediksi Kelas 1 (Sakit)"],
    )
    st.dataframe(cm_df, hide_index=True, width="stretch")
    st.caption(
        "Kinerja Sangat Unggul: Dari 28 pasien yang sebenarnya memiliki penyakit jantung pada data uji, "
        "model berhasil mendeteksi 26 pasien (TP=26) dan hanya melewatkan 2 pasien (FN=2), "
        "menghasilkan Sensitivitas (Recall Kelas 1) sebesar **92,86%**."
    )


# ==============================================================================
# 7. PENERAPAN: PREDIKSI SATU PELANGGAN
# ==============================================================================
def render_prediction() -> None:
    st.title("Form Prediksi Satu Pasien (Inferensi Mandiri)")
    st.write(
        "Masukkan parameter hasil pemeriksaan klinis pasien pada formulir di bawah ini. "
        "Kolom `ca` dan `thal` dapat dibiarkan kosong/tidak diketahui; "
        "pipeline Scikit-Learn akan mengimputasinya secara otomatis."
    )
    show_medical_disclaimer()

    with st.form("heart_prediction_form"):
        st.subheader("Parameter Klinis Pasien")
        left, right = st.columns(2)
        with left:
            age = st.slider("Usia pasien (tahun)", 29, 77, 55)
            sex = st.selectbox(
                "Jenis kelamin biologis", [1, 0], format_func=lambda value: CHOICE_LABELS["sex"][value]
            )
            cp = st.selectbox(
                "Tipe nyeri dada", [4, 1, 2, 3],
                format_func=lambda value: CHOICE_LABELS["cp"][value],
            )
            trestbps = st.number_input(
                "Tekanan darah istirahat (mmHg)", 94, 200, 145, step=1
            )
            chol = st.number_input("Kolesterol serum (mg/dL)", 126, 564, 260, step=1)
            fbs = st.selectbox(
                "Gula darah puasa > 120 mg/dL",
                [0, 1],
                format_func=lambda value: CHOICE_LABELS["fbs"][value],
            )
            restecg = st.selectbox(
                "Hasil elektrokardiogram (EKG) istirahat",
                [1, 0, 2],
                format_func=lambda value: CHOICE_LABELS["restecg"][value],
            )
        with right:
            thalach = st.number_input("Denyut jantung maksimum yang dicapai (bpm)", 71, 202, 130, step=1)
            exang = st.selectbox(
                "Angina yang diinduksi oleh olahraga",
                [1, 0],
                format_func=lambda value: CHOICE_LABELS["exang"][value],
            )
            oldpeak = st.number_input(
                "Depresi ST akibat latihan fisik (mm)", 0.0, 6.2, 2.2, step=0.1
            )
            slope = st.selectbox(
                "Kemiringan segmen ST latihan",
                [2, 1, 3],
                format_func=lambda value: CHOICE_LABELS["slope"][value],
            )
            ca = st.selectbox(
                "Jumlah pembuluh darah besar diwarnai fluoroskopi",
                [1, 0, 2, 3, None],
                format_func=lambda value: (
                    "Tidak diketahui (akan diimputasi pipeline)" if value is None
                    else CHOICE_LABELS["ca"][value]
                ),
            )
            thal = st.selectbox(
                "Hasil scintigraphy thallium",
                [7, 3, 6, None],
                format_func=lambda value: (
                    "Tidak diketahui (akan diimputasi pipeline)" if value is None
                    else CHOICE_LABELS["thal"][value]
                ),
            )
            sample_code = st.text_input(
                "ID / Kode Sampel Pasien (Opsional, Tanpa Identitas Pribadi)", value="SAMPLE-MED-001", max_chars=40
            )

        consent = st.checkbox(
            "Saya memahami bahwa aplikasi ini adalah demonstrasi model edukatif dan bukan diagnosis klinis resmi."
        )
        submitted = st.form_submit_button(
            "Jalankan Inferensi Model", type="primary", width="stretch"
        )

    if not submitted:
        st.info("Lengkapi parameter klinis di atas lalu klik **Jalankan Inferensi Model**.")
        return
    if not consent:
        st.warning("Anda harus mencentang persetujuan penggunaan edukatif sebelum menjalankan prediksi.")
        st.stop()

    patient_dict = {
        "age": float(age),
        "sex": float(sex),
        "cp": float(cp),
        "trestbps": float(trestbps),
        "chol": float(chol),
        "fbs": float(fbs),
        "restecg": float(restecg),
        "thalach": float(thalach),
        "exang": float(exang),
        "oldpeak": float(oldpeak),
        "slope": float(slope),
        "ca": np.nan if ca is None else float(ca),
        "thal": np.nan if thal is None else float(thal),
    }

    result = predict_patient(patient_dict)
    predicted_class = result["predicted_class"]
    prob_class_0 = result["prob_class_0"]
    prob_class_1 = result["prob_class_1"]

    st.divider()
    st.subheader("Hasil Klasifikasi & Analisis Probabilitas")

    if predicted_class == 1:
        st.error(
            f"**Hasil Prediksi: KELAS 1 — TERINDIKASI PENYAKIT JANTUNG**  \n"
            f"Probabilitas Model Kelas 1: **{prob_class_1:.1%}** (Tinggi)"
        )
    else:
        st.success(
            f"**Hasil Prediksi: KELAS 0 — TIDAK TERINDIKASI PENYAKIT JANTUNG (SEHAT)**  \n"
            f"Probabilitas Model Kelas 0: **{prob_class_0:.1%}** (Rendah)"
        )

    col_res1, col_res2, col_res3 = st.columns(3)
    col_res1.metric("Kelas Prediksi", f"Kelas {predicted_class}")
    col_res2.metric("Keyakinan Model (Confidence)", f"{max(prob_class_0, prob_class_1):.1%}")
    col_res3.metric("Probabilitas Kelas 1 (Sakit)", f"{prob_class_1:.1%}")

    # Visualisasi Bar Chart Probabilitas Sesuai Implementasi ax6b Notebook Cell 12
    st.write("")
    st.markdown("**Visualisasi Probabilitas Keluaran Model (Sesuai Fase 6 Notebook):**")

    fig_prob, ax_prob = plt.subplots(figsize=(7, 3.8))
    labels = ["Kelas 0\n(Sehat)", "Kelas 1\n(Penyakit Jantung)"]
    probs = [prob_class_0, prob_class_1]
    colors = ["#10b981", "#ef4444"]
    bars = ax_prob.bar(labels, probs, color=colors, width=0.42, edgecolor="black", linewidth=0.8)

    for bar, p in zip(bars, probs):
        ax_prob.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 0.02,
            f"{p * 100:.1f}%",
            ha="center",
            fontweight="bold",
            fontsize=11,
        )

    ax_prob.axhline(0.5, color="gray", linestyle="--", linewidth=0.8, alpha=0.7, label="Ambang Keputusan 0.5")
    ax_prob.set_ylim(0, 1.15)
    ax_prob.set_ylabel("Probabilitas Model", fontsize=10)
    ax_prob.set_title(
        f"Distribusi Probabilitas Model: {display_class_name(predicted_class)}\n"
        f"(Tingkat Keyakinan: {max(prob_class_0, prob_class_1) * 100:.1f}%)",
        fontsize=11,
        fontweight="bold",
    )
    ax_prob.legend(loc="upper right", fontsize=8)
    fig_prob.tight_layout()
    st.pyplot(fig_prob, clear_figure=True)
    plt.close(fig_prob)

    with st.expander("Lihat Data JSON yang Dikirim ke Model"):
        st.json(
            {
                "kode_sampel": sample_code or None,
                "predicted_class": predicted_class,
                "label_deskriptif": display_class_name(predicted_class),
                "probabilitas_kelas_0": round(prob_class_0, 6),
                "probabilitas_kelas_1": round(prob_class_1, 6),
                "raw_inputs": {k: (None if pd.isna(v) else v) for k, v in patient_dict.items()},
            }
        )


# ==============================================================================
# 8. PENERAPAN: PREDIKSI MASSAL (CSV)
# ==============================================================================
def render_batch_prediction() -> None:
    st.title("Prediksi Massal (Batch Processing via CSV)")
    st.write(
        "Unggah file berekstensi CSV berisi daftar pasien dengan 13 parameter klinis yang sesuai. "
        "File tidak boleh menyertakan kolom target atau identitas pribadi pasien."
    )
    show_medical_disclaimer()

    st.code(", ".join(FEATURE_COLUMNS), language="text")

    # Template CSV download
    template_df = dataset[FEATURE_COLUMNS].head(5)
    st.download_button(
        "Unduh Format Template CSV (5 Baris Contoh)",
        data=template_df.to_csv(index=False).encode("utf-8"),
        file_name="template_prediksi_jantung.csv",
        mime="text/csv",
    )

    uploaded = st.file_uploader(
        "Pilih file CSV data pasien",
        type=["csv"],
        help="Pastikan file memiliki 13 kolom fitur sesuai standar Cleveland.",
        key="batch_csv_upload",
    )

    if uploaded is None:
        st.info("Silakan unggah berkas CSV untuk memulai prediksi massal.")
        return

    input_data = pd.read_csv(io.BytesIO(uploaded.getvalue()))
    missing_columns = [col for col in FEATURE_COLUMNS if col not in input_data.columns]
    extra_columns = [col for col in input_data.columns if col not in FEATURE_COLUMNS]

    if missing_columns:
        st.error(f"Kolom wajib belum lengkap: {', '.join(missing_columns)}")
        st.stop()
    if extra_columns:
        st.error(
            f"Kolom tidak dikenal ditemukan: {', '.join(extra_columns)}. "
            "Harap unggah hanya 13 fitur tanpa kolom target atau identitas pribadi."
        )
        st.stop()
    if input_data.empty:
        st.error("Berkas CSV tidak memiliki baris data.")
        st.stop()

    input_data = input_data[FEATURE_COLUMNS].copy()

    # Validasi numerik
    for column in FEATURE_COLUMNS:
        original = input_data[column]
        numeric = pd.to_numeric(original, errors="coerce")
        invalid_text = original.notna() & numeric.isna()
        if invalid_text.any():
            st.error(f"Kolom `{column}` memuat nilai non-numerik yang tidak valid.")
            st.stop()
        input_data[column] = numeric
        if not np.isfinite(numeric.dropna()).all():
            st.error(f"Kolom `{column}` memuat nilai tak terhingga (infinity).")
            st.stop()

    predictions = model.predict(input_data).astype(int)
    probabilities = get_positive_probability(input_data)

    output = input_data.copy()
    output["predicted_class"] = predictions
    output["predicted_label"] = [display_class_name(v) for v in predictions]
    output["probability_class_1"] = probabilities

    st.success(f"Berhasil mengklasifikasikan {len(output)} pasien secara otomatis!")

    c1, c2, c3 = st.columns(3)
    pos_count = int((predictions == 1).sum())
    neg_count = int((predictions == 0).sum())
    c1.metric("Total Pasien Diproses", f"{len(output)} Pasien")
    c2.metric("Terindikasi (Kelas 1)", f"{pos_count} ({pos_count/len(output):.1%})")
    c3.metric("Tidak Terindikasi (Kelas 0)", f"{neg_count} ({neg_count/len(output):.1%})")

    st.subheader("Tabel Hasil Klasifikasi Batch")
    st.dataframe(output, hide_index=True, width="stretch")

    st.download_button(
        "Unduh Hasil Klasifikasi Lengkap (CSV)",
        data=output.to_csv(index=False).encode("utf-8"),
        file_name="hasil_klasifikasi_batch_jantung.csv",
        mime="text/csv",
    )


# ==============================================================================
# 9. PENERAPAN: KESIMPULAN & SARAN
# ==============================================================================
def render_conclusion() -> None:
    st.title("Kesimpulan & Rekomendasi")
    show_medical_disclaimer()

    st.subheader("1. Kesimpulan Teknis & Hasil Pemodelan")
    st.write(
        """
        - **Model Terbaik**: Algoritma **Random Forest Classifier** terpilih sebagai model terbaik dengan skor **ROC-AUC Cross-Validation 0,9048** dan **ROC-AUC Holdout 0,9502**.
        - **Sensitivitas Tinggi (Recall Kelas 1 = 92,86%)**: Pada data uji independen (61 pasien), model berhasil mendeteksi 26 dari 28 pasien berpenyakit jantung dan hanya menghasilkan 2 false negative, sangat aman untuk konteks penapisan awal.
        - **Fitur Kunci Diskriminatif**: Respon kardiovaskular terhadap latihan fisik—khususnya depresi segmen ST (`oldpeak`) dan denyut jantung maksimum (`thalach`)—bersama dengan fluoroskopi pembuluh darah (`ca`) dan tipe nyeri dada (`cp`) menjadi prediktor paling signifikan.
        - **Pipeline Terisolasi**: Penerapan `ColumnTransformer` scikit-learn dengan `log1p` transformation untuk kolesterol yang *skewed* serta `RobustScaler` berhasil menangani outlier dan mencegah kebocoran data (*data leakage*).
        """
    )

    st.subheader("2. Panduan Interpretasi Metrik Evaluasi Medis")
    with st.expander("Klik untuk membaca panduan membaca metrik klasifikasi"):
        st.markdown(
            """
            1. **Accuracy (86,89%)**: Proporsi keseluruhan tebakan benar dari total sampel data uji.
            2. **Precision-Macro (86,79%)**: Kemampuan model menghindari alarm palsu (*False Positive*).
            3. **Recall Kelas 1 / Sensitivitas (92,86%)**: Kemampuan mendeteksi orang yang benar-benar sakit. Dalam ranah medis, metrik ini paling vital guna mencegah pasien sakit luput dari observasi (*False Negative*).
            4. **F1-Macro (86,86%)**: Keseimbangan harmonik antara Precision dan Recall.
            5. **ROC-AUC (0,9502)**: Kemampuan menyeluruh model membedakan pasien sakit dan sehat pada seluruh kemungkinan threshold.
            """
        )

    st.subheader("3. Saran & Rekomendasi Pengembangan")
    st.write(
        """
        - **Validasi Multi-Senter Eksternal**: Menguji performa pipeline model pada dataset populasi pasien lokal di Indonesia guna memastikan ketahanan terhadap variasi demografi dan gaya hidup.
        - **Penambahan Biomarker Spesifik**: Mengintegrasikan parameter darah modern seperti Troponin I/T, hs-CRP, dan profil lipid fraksional (HDL, LDL, Trigliserida).
        - **Integrasi Rekam Medis Elektronik (RME)**: Menghubungkan engine prediksi ini ke API backend (FastAPI/HL7 FHIR) agar dapat langsung diakses oleh sistem rekam medis rumah sakit.
        """
    )

    st.divider()
    with st.container(border=True):
        st.subheader("Informasi Pengembang")
        st.write("**Tugas Machine Learning - Kelompok 3**")
        st.write(
            "• **Miqdad Fairruz Haq** (241011400427)  \n"
            "• **Mochammad Ijlal Annadhif** (241011401996)  \n"
            "• **Muhammad Fadhil Rasya** (241011400418)"
        )
        st.write("Dosen pengampu: **Farizi Ilham, M.Kom.**")
        st.caption(
            "Program Studi Informatika · Fakultas Ilmu Komputer · Universitas Pamulang"
        )


# ==============================================================================
# KONFIGURASI NAVIGASI SIDEBAR (SESUAI GAMBAR REFERENSI USER)
# ==============================================================================
pages = {
    "Pengantar": [
        st.Page(render_home, title="Beranda", icon=":material/home:", default=True),
        st.Page(render_about_dataset, title="Tentang Dataset", icon=":material/database:"),
        st.Page(render_eda, title="Eksplorasi Data (EDA)", icon=":material/bar_chart:"),
    ],
    "Pengolahan & Model": [
        st.Page(render_preprocessing, title="Preprocessing", icon=":material/tune:"),
        st.Page(render_pca, title="Reduksi Dimensi (PCA)", icon=":material/bubble_chart:"),
        st.Page(render_modeling_evaluation, title="Modelling & Evaluasi", icon=":material/model_training:"),
    ],
    "Penerapan": [
        st.Page(render_prediction, title="Prediksi Satu Pelanggan", icon=":material/person_search:"),
        st.Page(render_batch_prediction, title="Prediksi Massal (CSV)", icon=":material/post_add:"),
        st.Page(render_conclusion, title="Kesimpulan & Saran", icon=":material/check_circle:"),
    ],
}

pg = st.navigation(pages)

with st.sidebar:
    st.divider()
    st.markdown(
        """
        <div style="font-size: 0.85rem; color: #64748b; line-height: 1.4;">
            Tugas Machine Learning - Kelompok 3<br>
            Informatika, Universitas Pamulang
        </div>
        """,
        unsafe_allow_html=True,
    )

pg.run()

from datetime import datetime
import os
import re
import pandas as pd
import streamlit as st

# Güvenlik ve Yetkilendirme Modülü İçe Aktarımı
from auth import check_login, load_users_df, KULLANICI_DOSYASI

# Modül içe aktarımları
from modules.asbest import render_asbest_module
from modules.ayp import render_ayp_module
from modules.kalite import render_kalite_yonetim_module
from modules.toz import render_toz_module
from modules.yikim_plani_modulu import render as render_yikim_module
from modules.gurultu import render_gurultu_module  # Çevresel Gürültü Modülü

# PDF Parser Modülü İçe Aktarımı
from utils.pdf_parser import parse_asbestos_pdf_report

# Sayfa Konfigürasyonu
st.set_page_config(
    page_title="ASYA Asbest & Laboratuvar Otomasyonu",
    page_icon="🧪",
    layout="wide",
)

# Rol - Kategori Yetki Tanımları
ROL_KATEGORILERI = {
    "yonetici": [
        "📊 Raporlama İşlemleri",
        "🏗️ Yıkım Planı ve Yasal Evrak Modülü",
        "🔊 Çevresel Gürültü Modülü",
        "🧪 ISO/IEC 17025 Kalite Yönetimi",
        "⚙️ Yönetici Paneli (Kullanıcı Yönetimi)",
    ],
    "kalite_asbest_yoneticisi": [
        "📊 Raporlama İşlemleri",
        "🔊 Çevresel Gürültü Modülü",
        "🧪 ISO/IEC 17025 Kalite Yönetimi",
    ],
    "asbest_uzmani": [
        "📊 Raporlama İşlemleri",
    ],
    "yikim_uzmani": [
        "🏗️ Yıkım Planı ve Yasal Evrak Modülü",
    ],
    "cevresel_gurultu_uzmani": [
        "🔊 Çevresel Gürültü Modülü",
    ],
    "misafir": [
        "📊 Raporlama İşlemleri",
        "🏗️ Yıkım Planı ve Yasal Evrak Modülü",
        "🔊 Çevresel Gürültü Modülü",
        "🧪 ISO/IEC 17025 Kalite Yönetimi",
    ],
}


# ---------------------------------------------------------
# GÜVENLİK KONTROLÜ (Giriş Yapılmadıysa Alt Kodlar Çalışmaz)
# ---------------------------------------------------------
if check_login():

    # Sol Menü - Kullanıcı Bilgisi ve Çıkış Butonu
    st.sidebar.title("🧪 Laboratuvar Modülü")
    st.sidebar.write(f"👤 Kullanıcı: **{st.session_state['username']}**")
    st.sidebar.write(f"🏷️ Rol: **{st.session_state['role']}**")

    if st.sidebar.button("Çıkış Yap"):
        st.session_state["logged_in"] = False
        st.session_state["username"] = ""
        st.session_state["role"] = ""
        st.rerun()

    st.sidebar.markdown("---")
    st.sidebar.caption(
        "ASYA Asbest Danışmanlık ve Laboratuvar Hizmetleri Otomasyon Paneli"
    )
    st.sidebar.markdown("---")

    # 📄 Global Belge / PDF Yükleme Alanı
    st.sidebar.subheader("📥 Hızlı Belge Okuyucu")
    uploaded_pdf = st.sidebar.file_uploader("Asbest Deney Raporu (PDF)", type=["pdf"])

    parsed_pdf_data = None
    if uploaded_pdf is not None:
        temp_pdf_path = "temp_rapor.pdf"
        with open(temp_pdf_path, "wb") as f:
            f.write(uploaded_pdf.getbuffer())
        try:
            parsed_pdf_data = parse_asbestos_pdf_report(temp_pdf_path)

            ada_val = parsed_pdf_data.get("ada", "-")
            parsel_val = parsed_pdf_data.get("parsel", "-")
            ada_parsel_str = (
                f"{ada_val} Ada {parsel_val} Parsel"
                if ada_val != "-" or parsel_val != "-"
                else "-"
            )

            st.session_state["son_okunan_pdf_data"] = {
                "yapi_adresi": parsed_pdf_data.get("adres", "-"),
                "ada_parsel": ada_parsel_str,
                "musteri_adi": parsed_pdf_data.get("musteri_adi", ""),
            }

            st.sidebar.success("✅ PDF Raporu Başarıyla Okundu ve Hafızaya Alındı!")
        except Exception as e:
            st.sidebar.error(f"❌ PDF Okuma Hatası: {e}")
        finally:
            if os.path.exists(temp_pdf_path):
                os.remove(temp_pdf_path)

    st.sidebar.markdown("---")

    # --- ROL BAZLI KATEGORİ FİLTRELEME ---
    rol = st.session_state["role"]
    kategori_secenekleri = ["-- Seçiniz --"] + ROL_KATEGORILERI.get(rol, [])

    ana_kategori = st.sidebar.selectbox(
        "📂 İşlem Kategorisi Seçin:",
        kategori_secenekleri,
    )

    if rol == "misafir":
        st.info("ℹ️ Gözlemci (Misafir) modundasınız. Yalnızca görüntüleme yapabilirsiniz.")

    # ---------------------------------------------------------
    # 1. KATEGORİ: RAPORLAMA İŞLEMLERİ (Asbest, Toz, AYP)
    # ---------------------------------------------------------
    if ana_kategori == "📊 Raporlama İşlemleri":
        rapor_turu = st.sidebar.selectbox(
            "📄 Rapor Türü Seçin:",
            [
                "-- Seçiniz --",
                "🔬 Asbest Tür Tayini Raporu",
                "💨 Toz Ölçüm Raporu",
                "♻️ AYP (Atık Yönetim Planı) Raporu",
            ],
        )

        if rapor_turu == "-- Seçiniz --":
            st.title("📊 Raporlama İşlemleri")
            st.warning("⚠️ Lütfen sol menüden oluşturmak istediğiniz **Rapor Türünü** seçin.")
        elif rapor_turu == "🔬 Asbest Tür Tayini Raporu":
            if parsed_pdf_data:
                st.info(
                    f"💡 Yüklenen PDF'ten gelen Müşteri: **{parsed_pdf_data.get('musteri_adi')}** | "
                    f"Adres: **{parsed_pdf_data.get('adres')}**"
                )
            render_asbest_module()
        elif rapor_turu == "💨 Toz Ölçüm Raporu":
            render_toz_module()
        elif rapor_turu == "♻️ AYP (Atık Yönetim Planı) Raporu":
            render_ayp_module()

    # ---------------------------------------------------------
    # 2. KATEGORİ: YIKIM PLAN VE YASAL EVRAK MODÜLÜ
    # ---------------------------------------------------------
    elif ana_kategori == "🏗️ Yıkım Planı ve Yasal Evrak Modülü":
        render_yikim_module()

    # ---------------------------------------------------------
    # 3. KATEGORİ: ÇEVRESEL GÜRÜLTÜ MODÜLÜ
    # ---------------------------------------------------------
    elif ana_kategori == "🔊 Çevresel Gürültü Modülü":
        render_gurultu_module()

    # ---------------------------------------------------------
    # 4. KATEGORİ: ISO/IEC 17025 KALİTE YÖNETİMİ
    # ---------------------------------------------------------
    elif ana_kategori == "🧪 ISO/IEC 17025 Kalite Yönetimi":
        st.title("🧪 ISO/IEC 17025 Kalite Yönetimi ve Operasyonel Evraklar")

        kalite_tab = st.selectbox(
            "📑 Kalite Evrak Sekmesi Seçin:",
            [
                "📋 Genel Kalite Yönetimi",
                "📄 Teklif Formları",
                "📜 Sözleşme Formları",
                "📝 Saha Kayıt Formları",
            ],
        )

        if kalite_tab == "📋 Genel Kalite Yönetimi":
            render_kalite_yonetim_module()
        elif kalite_tab == "📄 Teklif Formları":
            st.subheader("📄 Teklif Formları Yönetimi")
            st.info("💡 Rapor tutanaklarından gelen verilerle entegre teklif formları.")
        elif kalite_tab == "📜 Sözleşme Formları":
            st.subheader("📜 Sözleşme Formları Yönetimi")
            st.info("💡 Onaylanan tekliflere ait sözleşme ve şartname metinleri.")
        elif kalite_tab == "📝 Saha Kayıt Formları":
            st.subheader("📝 Saha Kayıt ve Ön İnceleme Formları")
            st.info("💡 Numune alımı öncesi risk analizleri ve saha kontrol formları.")

    # ---------------------------------------------------------
    # 5. KATEGORİ: YÖNETİCİ PANELİ (Excel Düzenleme)
    # ---------------------------------------------------------
    elif ana_kategori == "⚙️ Yönetici Paneli (Kullanıcı Yönetimi)":
        if rol == "yonetici":
            st.title("⚙️ Yönetici Paneli - Kullanıcı ve Yetki Yönetimi")
            st.info(
                f"Aşağıdaki tablo üzerinden '{KULLANICI_DOSYASI}' dosyasındaki kullanıcıları ve rolleri düzenleyebilirsiniz."
            )

            if os.path.exists(KULLANICI_DOSYASI):
                df_users_edit = load_users_df(KULLANICI_DOSYASI)
                mevcut_roller = sorted(
                    set(ROL_KATEGORILERI.keys()) | set(df_users_edit["rol"].unique())
                )

                duzenlenen_df = st.data_editor(
                    df_users_edit,
                    num_rows="dynamic",
                    use_container_width=True,
                    column_config={
                        "kullanici_adi": st.column_config.TextColumn(
                            "Kullanıcı Adı", required=True
                        ),
                        "sifre": st.column_config.TextColumn(
                            "Şifre", required=True
                        ),
                        "rol": st.column_config.SelectboxColumn(
                            "Rol", options=mevcut_roller, required=True
                        ),
                    },
                )

                if st.button("Değişiklikleri Kaydet"):
                    temiz_df = duzenlenen_df.copy()
                    for col in ["kullanici_adi", "sifre", "rol"]:
                        temiz_df[col] = temiz_df[col].fillna("").astype(str).str.strip()
                    temiz_df = temiz_df[temiz_df["kullanici_adi"] != ""]
                    temiz_df.to_excel(KULLANICI_DOSYASI, index=False)
                    st.success("Kullanıcı listesi başarıyla güncellendi!")
            else:
                st.error(f"{KULLANICI_DOSYASI} dosyası bulunamadı!")
        else:
            st.error("🚫 Bu sayfaya erişim yetkiniz yok.")

    # ---------------------------------------------------------
    # SEÇİM YAPILMADIĞINDA GÖSTERİLECEK KARŞILAMA EKRANI
    # ---------------------------------------------------------
    else:
        st.title("🏢 Asbest ve Atık Yönetim Rapor Sistemi")
        st.info("💡 Lütfen sol menüden yapacağınız işlem kategorisini seçerek devam edin.")


# --- ORİJİNAL EXCEL PARSER (Fonksiyon olarak kalmaya devam ediyor) ---
def parse_asbest_tutanak(file):
    df_raw = pd.read_excel(file, header=None)

    info = {
        "musteri_adi": "",
        "adres": "-",
        "pafta": "-",
        "ada": "-",
        "parsel": "-",
        "numune_tarihi": datetime.now().strftime("%d.%m.%Y"),
        "teklif_no": "",
        "telefon": "-",
    }

    for idx in range(min(25, len(df_raw))):
        row_values = [
            str(x).strip() for x in df_raw.iloc[idx].values if pd.notna(x)
        ]
        row_text = " ".join(row_values)

        if "Talep Numarası" in row_text or "Teklif" in row_text:
            for cell in row_values:
                m = re.search(r"(\d{2}-\d{2}-\d+)", cell)
                if m:
                    info["teklif_no"] = m.group(1)

        if "Firma Adı:" in row_text:
            m = re.search(
                r"Firma Adı:\s*(.*?)(?:Telefon|Adres|$)", row_text, re.IGNORECASE
            )
            if m and m.group(1).strip():
                info["musteri_adi"] = m.group(1).strip()

        if "Telefon Numarası:" in row_text:
            m = re.search(r"Telefon Numarası:\s*(.*)", row_text, re.IGNORECASE)
            if m and m.group(1).strip():
                info["telefon"] = m.group(1).strip()

        if "Firma Adresi:" in row_text:
            m = re.search(r"Firma Adresi:\s*(.*)", row_text, re.IGNORECASE)
            if m and m.group(1).strip():
                info["adres"] = m.group(1).strip()

        if "Pafta No:" in row_text or "Parsel No:" in row_text:
            p = re.search(r"Pafta\s*No:\s*([^\s|]*)(?=\s*Ada|$)", row_text, re.IGNORECASE)
            a = re.search(r"Ada\s*No:\s*([^\s|]*)(?=\s*Parsel|$)", row_text, re.IGNORECASE)
            pr = re.search(r"Parsel\s*No:\s*([^\s|]*)(?=$)", row_text, re.IGNORECASE)

            if p and p.group(1).strip():
                info["pafta"] = p.group(1).strip()
            if a and a.group(1).strip():
                info["ada"] = a.group(1).strip()
            if pr and pr.group(1).strip():
                info["parsel"] = pr.group(1).strip()

        if "Tarih" in row_text:
            for cell in row_values:
                if re.match(r"\d{2}\.\d{2}\.\d{4}", cell):
                    info["numune_tarihi"] = cell

    samples = []
    seen_codes = set()
    debug_detected_rows = []

    for idx in range(len(df_raw)):
        row = df_raw.iloc[idx]
        non_empty = [
            str(x).strip() for x in row.values if pd.notna(x) and str(x).strip() != ""
        ]
        row_str = " ".join(non_empty)

        if "NK" in row_str:
            debug_detected_rows.append(f"Satır {idx}: {non_empty}")

            code_match = re.search(r"(NK[^\s,]*)", row_str)
            if code_match:
                code = code_match.group(1)
                if code not in seen_codes:
                    seen_codes.add(code)

                    code_idx = -1
                    for i, val in enumerate(non_empty):
                        if code in val:
                            code_idx = i
                            break

                    tur = (
                        non_empty[code_idx + 1]
                        if len(non_empty) > code_idx + 1
                        else "-"
                    )
                    yer = (
                        non_empty[code_idx + 2]
                        if len(non_empty) > code_idx + 2
                        else "-"
                    )
                    yontem = (
                        non_empty[code_idx + 3]
                        if len(non_empty) > code_idx + 3
                        else "TS EN ISO 16000-7"
                    )
                    strateji = (
                        non_empty[code_idx + 4]
                        if len(non_empty) > code_idx + 4
                        else "Görsel ve Alansal"
                    )

                    samples.append({
                        "kod": code,
                        "tur": tur,
                        "yer": yer,
                        "yontem": yontem,
                        "strateji": strateji,
                    })

    st.expander(
        "🔍 Hata Ayıklama: Excel'den Okunan Tüm NK Satırları", expanded=True
    ).write(debug_detected_rows)

    return info, samples

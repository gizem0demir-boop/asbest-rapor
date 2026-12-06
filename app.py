from datetime import datetime
import os
import re
from google import genai
from google.genai import types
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
from modules.gurultu import render_gurultu_module
try:
    from modules.gurultu_harita import render_gurultu_harita_module
except ImportError:  # modül dosyası depoda yoksa Haritalama menüsü gizlenir
    render_gurultu_harita_module = None

# Sayfa Konfigürasyonu
st.set_page_config(
    page_title="ASYA Asbest & Laboratuvar Otomasyonu",
    page_icon="🧪",
    layout="wide",
)

# Rol - Kategori Yetki Tanımları
# Çevresel Gürültü ve Gürültü Haritalaması yalnızca 'yonetici' ve
# 'cevre_gurultu_yoneticisi' rollerine açıktır. Başka bir rolün de girmesi gerekirse o rolün listesine
# "🔊 Çevresel Gürültü Modülü" ve "📐 Gürültü Haritalaması" satırlarını ekleyin.
ROL_KATEGORILERI = {
    "yonetici": [
        "📊 Raporlama İşlemleri",
        "🏗️ Yıkım Planı ve Yasal Evrak Modülü",
        "🔊 Çevresel Gürültü Modülü",
        "📐 Gürültü Haritalaması",
        "🧪 ISO/IEC 17025 Kalite Yönetimi",
        "⚙️ Yönetici Paneli (Kullanıcı Yönetimi)",
    ],
    "kalite_asbest_yoneticisi": [
        "📊 Raporlama İşlemleri",
        "🧪 ISO/IEC 17025 Kalite Yönetimi",
    ],
    "asbest_uzmani": [
        "📊 Raporlama İşlemleri",
    ],
    "yikim_uzmani": [
        "🏗️ Yıkım Planı ve Yasal Evrak Modülü",
    ],
    "cevre_gurultu_yoneticisi": [
        "🔊 Çevresel Gürültü Modülü",
        "📐 Gürültü Haritalaması",
    ],
    "misafir": [
        "📊 Raporlama İşlemleri",
        "🏗️ Yıkım Planı ve Yasal Evrak Modülü",
        "🧪 ISO/IEC 17025 Kalite Yönetimi",
    ],
}

# TÜRKAK Akreditasyon Kapsam Özeti (AB-1358-T)
AKREDITASYON_KAPSAM_OZETI = """
Kurum: ASYA Asbest Danışmanlık ve Laboratuvar Hizmetleri İnşaat Ticaret Ltd. Şti.
Akreditasyon No: AB-1358-T | Standart: TS EN ISO/IEC 17025:2017 | Revizyon: 08 (25.09.2026)

Akredite Kapsam ve Metotlar:
1. İş Hijyeni - Cihaz ile Gaz Ölçümü:
   - Oksijen (O2) Tayini: NIOSH NMAM 6601 (Elektrokimyasal Hücre Metodu)
   - Karbon Monoksit (CO) Tayini: NIOSH NMAM 6604 (Elektrokimyasal Hücre Metodu)
   - Hidrojen Sülfür (H2S) Tayini: İşletme İçi Metot "TL.70.22.02" (Elektrokimyasal Hücre Metodu)
   - Metan (CH4 %LEL) Tayini: İşletme İçi Metot "TL.70.22.02" (Katalitik Hücre Metodu)
2. İş Hijyeni - Dedektör Tüple Gaz Ölçümü:
   - Zehirli Gaz veya Buhar Konsantrasyonlarının Tayini (Toluen, Benzen, Karbon Monoksit, Hidrojen Sülfit, Oksijen, Ksilen, Karbon Dioksit): ASTM D4490-23 (Dedektör Tüple Anlık Ölçüm)
3. İş Hijyeni - Toz Ölçümü:
   - Toplam ve Solunabilir Toz Tayini: HSE-MDHS 14/3, MDHS 14/4 (Pompa ile Filtreye Numune Alma, Gravimetrik Metot)
4. İş Hijyeni - Gürültü:
   - Çalışma Ortamında Maruz Kalınan Gürültünün Ölçülmesi: TS EN ISO 9612
   - Endüstriyel Tesislerde Ortam Gürültü Seviyesinin Tespiti: TS ISO 1996-2 (Madde 9.2.2)
5. İş Hijyeni - Titreşim:
   - Elle İletilen Titreşimin Ölçülmesi ve Değerlendirilmesi: TS EN ISO 5349-1, TS EN ISO 5349-2
   - Tüm Vücudun Titreşime Maruz Kalmasının Ölçülmesi ve Değerlendirilmesi: TS ISO 2631-1 (TS EN 1032+A1 ile birlikte)
6. İş Hijyeni - Aydınlatma:
   - İş Yerlerindeki Aydınlatma/Işık Şiddeti Düzeyinin Ölçümü: COHSR-928-1-IPG-039
7. İş Hijyeni - Termal Konfor:
   - PMV ve PPD İndislerinin Tayini: TS EN ISO 7730
   - WBGT Isı Stresi Değerlendirilmesi: TS EN ISO 7243
8. İş Hijyeni - Asbest ve Diğer Lifsi Tozlar:
   - Liflerin Sayımı (PCM): NIOSH NMAM 7400, HSG 248 2/5+A1 (Aseton ile Filtre Şeffaflaştırma ve Triasetin ile Gömme, Faz Kontrast Mikroskobu)
   - Katı Malzemelerde Asbest Tür Tayini ve Yarı Kantitatif Analiz (Krizotil, Amosit, Krosidolit, Aktinolit, Antofilit, Tremolit - PLM): NIOSH NMAM 9002
   - Katı Malzemelerde Asbest Tür Tayini (Krizotil, Amosit, Krosidolit, Aktinolit, Antofilit, Tremolit - PLM): HSG 248 2/4+A2
9. Çevresel Deneyler - Akustik-Gürültü:
   - Çevre Gürültüsünün Tarifi, Ölçülmesi ve Değerlendirilmesi - Bölüm 1: TS ISO 1996-1
   - Çevre Gürültüsünün Tanımı, Ölçümü ve Değerlendirilmesi - Bölüm 2: TS ISO 1996-2
"""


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

    # --- ROL BAZLI KATEGORİ FİLTRELEME ---
    rol = str(st.session_state["role"]).strip().lower()
    if rol not in ROL_KATEGORILERI:
        st.sidebar.warning(
            f"⚠️ '{rol}' rolü için yetki tanımlı değil. Yöneticiyle iletişime geçin."
        )
    kategori_secenekleri = ["-- Seçiniz --"] + [
        k
        for k in ROL_KATEGORILERI.get(rol, [])
        if not (k == "📐 Gürültü Haritalaması" and render_gurultu_harita_module is None)
    ]

    ana_kategori = st.sidebar.selectbox(
        "📂 İşlem Kategorisi Seçin:",
        kategori_secenekleri,
    )

    st.sidebar.markdown("---")

    # 🤖 Yapay Zekâ Teknik & Mevzuat Analiz Asistanı
    st.sidebar.subheader("🤖 Teknik & Mevzuat Asistanı")

    if "ai_messages" not in st.session_state:
        st.session_state["ai_messages"] = []

    with st.sidebar.form("ai_soru_formu", clear_on_submit=True):
        kullanici_sorusu = st.text_area(
            "Teknik analiz veya mevzuat sorusu:",
            placeholder="Örn: PLM analizinde RI sıvısı seçimi ve krizotil/antofilit ayrımında kritik noktalar...",
            height=90,
        )
        col_gonder, col_temizle = st.columns([2, 1])
        soru_gonder = col_gonder.form_submit_button("Analiz Et", use_container_width=True)
        sohbet_temizle = col_temizle.form_submit_button("Temizle", use_container_width=True)

    if sohbet_temizle:
        st.session_state["ai_messages"] = []
        st.rerun()

    if soru_gonder and kullanici_sorusu.strip():
        api_key = os.getenv("GEMINI_API_KEY") or st.secrets.get("GEMINI_API_KEY", "")
        if not api_key:
            st.sidebar.error("🔑 GEMINI_API_KEY tanımlı değil.")
        else:
            try:
                client = genai.Client(api_key=api_key)
                sistem_talimati = (
                    "Sen ASYA Asbest Danışmanlık ve Laboratuvar Hizmetleri (TÜRKAK AB-1358-T, TS EN ISO/IEC 17025:2017) "
                    "bünyesinde çalışan kıdemli bir laboratuvar teknik uzmanı ve kalite yönetim danışmanısın. "
                    "Kullanıcının sorularına yüzeysel mevzuat özeti vermek yerine, doğrudan mühendislik ve laboratuvar "
                    "pratiğine dayalı KAPSAMLI TEKNİK ANALİZ sun.\n\n"
                    "Yanıtlarında şu ilkeleri uygula:\n"
                    "1. Sorunun teknik kök nedenini, ölçüm/analiz fiziğini veya metodolojik gerekçesini detaylı açıkla.\n"
                    "2. İlgili ulusal mevzuat (yönetmelik/tebliğ) ile uluslararası standartları (TS ISO 1996-1/2, HSG 248, "
                    "NIOSH 7400/9002, MDHS 14/3-4, ISO 9612, ISO 5349, ISO 2631, ISO 7730/7243 vb.) madde ve uygulama "
                    "detaylarıyla ilişkilendir.\n"
                    "3. Laboratuvarın AB-1358-T akreditasyon kapsamındaki metotları, cihaz/numune hazırlık adımlarını ve "
                    "kalite kontrol (belirsizlik, kalibrasyon, doğrulama, girişim/hata kaynakları) noktalarını vurgula.\n"
                    "4. Yanıtları okunaklı alt başlıklar, maddeler ve gerektiğinde karşılaştırmalı açıklamalarla yapılandır; "
                    "kısa geçiştirme yapma.\n\n"
                    "Kurum Akreditasyon Kapsamı:\n"
                    + AKREDITASYON_KAPSAM_OZETI
                )

                gecmis_metni = ""
                for msg in st.session_state["ai_messages"][-4:]:
                    gecmis_metni += f"Önceki Soru: {msg['soru']}\nÖnceki Analiz: {msg['cevap']}\n---\n"

                tam_icerik = (
                    f"{gecmis_metni}Güncel Soru:\n{kullanici_sorusu.strip()}"
                    if gecmis_metni
                    else kullanici_sorusu.strip()
                )

                with st.sidebar.spinner("Kapsamlı teknik analiz hazırlanıyor..."):
                    yanit = client.models.generate_content(
                        model="gemini-3.5-flash-lite",
                        contents=tam_icerik,
                        config=types.GenerateContentConfig(
                            system_instruction=sistem_talimati,
                            temperature=0.35,
                            max_output_tokens=2048,
                        ),
                    )

                cevap_metni = yanit.text or "Yanıt üretilemedi."
                st.session_state["ai_messages"].append(
                    {"soru": kullanici_sorusu.strip(), "cevap": cevap_metni}
                )
            except Exception as e:
                st.sidebar.error(f"❌ Yapay zekâ yanıt hatası: {e}")

    for idx, item in enumerate(reversed(st.session_state["ai_messages"][-5:])):
        with st.sidebar.expander(f"📌 {item['soru'][:45]}...", expanded=(idx == 0)):
            st.markdown(f"**Soru:** {item['soru']}")
            st.markdown(item["cevap"])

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
    # 3B. KATEGORİ: GÜRÜLTÜ HARİTALAMASI
    # ---------------------------------------------------------
    elif ana_kategori == "📐 Gürültü Haritalaması":
        render_gurultu_harita_module()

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

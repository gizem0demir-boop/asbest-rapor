import os
import pandas as pd
import streamlit as st

KULLANICI_DOSYASI = "kullanicilar.xlsx"


def load_users_df(excel_path: str = KULLANICI_DOSYASI) -> pd.DataFrame:
    df = pd.read_excel(excel_path)
    df.columns = [str(c).strip().lower() for c in df.columns]
    for col in ["kullanici_adi", "sifre", "rol"]:
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].fillna("").astype(str).str.strip()
    df = df[df["kullanici_adi"] != ""].reset_index(drop=True)
    return df


def check_login(excel_path: str = KULLANICI_DOSYASI) -> bool:
    """kullanicilar.xlsx dosyasından kullanıcı doğrulaması ve oturum yönetimi yapar."""
    if "logged_in" not in st.session_state:
        st.session_state["logged_in"] = False
        st.session_state["username"] = ""
        st.session_state["role"] = ""

    if not st.session_state["logged_in"]:
        st.markdown("## 🔐 ASYA Otomasyon Sistemi - Güvenli Giriş")

        if not os.path.exists(excel_path):
            st.error(f"⚠️ '{excel_path}' dosyası bulunamadı! Lütfen ana dizine ekleyin.")
            return False

        try:
            df_users = load_users_df(excel_path)
        except Exception as e:
            st.error(f"Excel dosyası okunurken hata oluştu: {e}")
            return False

        with st.form("login_form"):
            username_input = st.text_input("Kullanıcı Adı").strip()
            password_input = st.text_input("Şifre", type="password").strip()
            submit_button = st.form_submit_button("Giriş Yap")

            if submit_button:
                user_row = df_users[df_users["kullanici_adi"] == username_input]

                if not user_row.empty:
                    gercek_sifre = user_row.iloc[0]["sifre"]
                    kullanici_rolu = user_row.iloc[0]["rol"] or "misafir"

                    if gercek_sifre == password_input:
                        st.session_state["logged_in"] = True
                        st.session_state["username"] = username_input
                        st.session_state["role"] = kullanici_rolu
                        st.success(f"Hoş geldiniz, {username_input}!")
                        st.rerun()
                    else:
                        st.error("Hatalı şifre!")
                else:
                    st.error("Böyle bir kullanıcı adı bulunamadı!")
        return False

    return True

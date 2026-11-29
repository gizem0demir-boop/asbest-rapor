import io
import os
from copy import copy

import openpyxl
import streamlit as st
from openpyxl.formula.translate import Translator

TEMPLATE_PATH = "Hesaplama Verisi.xlsx"

# Şablondaki HESAPLAMA sayfaları:
#   "sayfa adı": (örnek satır no, kopyalanacak sütun sayısı)
# Sayfa adı zaman diliminin adıyla başlamalıdır (Gündüz / Akşam / Gece).
# Kendi şablonunuzdaki gerçek sayfa adlarına göre düzenleyin.
# Örnek:
#   "Gündüz Hesap": (2, 25),
#   "Akşam Hesap": (2, 25),
#   "Gece Hesap": (2, 25),
HESAPLAMA_SAYFALARI = {}


def parse_csv_file(uploaded_file):
  """Cesva SC250 CSV dosyasını okur; başlangıç, bitiş saatleri, tüm metrikler,

  N sütunu için 'L 10 t' ve O sütunu için 'L 95 t' değerlerini çıkartır.
  """
  try:
    content = uploaded_file.getvalue().decode("latin1")
    lines = content.splitlines()

    start_time, end_time = "", ""
    final_results_header = []
    final_results_values = []

    for i, line in enumerate(lines):
      if "Start Time;End Time" in line or (
          "Start Time" in line and "End Time" in line
      ):
        if i + 1 < len(lines):
          parts = lines[i + 1].split(";")
          if len(parts) >= 2:
            start_full = parts[0].strip()
            end_full = parts[1].strip()
            start_time = (
                start_full.split(" ")[1] if " " in start_full else start_full
            )
            end_time = end_full.split(" ")[1] if " " in end_full else end_full
      if line.startswith("Final Results"):
        if i + 1 < len(lines):
          final_results_header = [h.strip() for h in lines[i + 1].split(";")]
        if i + 2 < len(lines):
          final_results_values = [v.strip() for v in lines[i + 2].split(";")]
        break

    data_map = {}
    if final_results_header and final_results_values:
      for h, v in zip(final_results_header, final_results_values):
        data_map[h] = v

    def num(key):
      raw = (data_map.get(key, "") or "0").replace(",", ".")
      try:
        return float(raw)
      except ValueError:
        return 0.0

    return {
        "baslangic": start_time,
        "bitis": end_time,
        "LC_MAX": num("L C F max t"),
        "LAFmaxtt": num("L A F max t"),
        "LASmaxtt": num("L A S max t"),
        "LAImaxtt": num("L A I max t"),
        "LAItt": num("L A I t"),
        "LAtt": num("L A t"),
        "LCtt": num("L C t"),
        "LZtt": num("L Z t"),
        "L10": num("L 10 t"),  # N Sütunu
        "L95": num("L 95 t"),  # O Sütunu
        "freq_63": num("63 Hz"),
        "freq_80": num("80 Hz"),
        "freq_100": num("100 Hz"),
        "freq_125": num("125 Hz"),
        "freq_160": num("160 Hz"),
        "freq_200": num("200 Hz"),
    }
  except Exception as e:
    st.error(f"CSV okuma hatası: {e}")
    return None


def safe_set_cell(ws, row, col, value):
  """Birleştirilmiş hücreleri koruyarak güvenli hücre yazma fonksiyonu."""
  cell = ws.cell(row=row, column=col)
  for rng in ws.merged_cells.ranges:
    if cell.coordinate in rng:
      top_left_cell = ws.cell(row=rng.min_row, column=rng.min_col)
      top_left_cell.value = value
      return
  cell.value = value


def copy_row(ws, src_row, dst_row, max_col, copy_formulas=True):
  """src_row'un stilini (ve istenirse formüllerini) dst_row'a kopyalar."""
  if src_row == dst_row:
    return
  for c in range(1, max_col + 1):
    src = ws.cell(row=src_row, column=c)
    dst = ws.cell(row=dst_row, column=c)
    if src.has_style:
      dst._style = copy(src._style)
    v = src.value
    if copy_formulas and isinstance(v, str) and v.startswith("="):
      # Formüldeki göreli satır referanslarını kaydırır (A2 -> A3 gibi)
      dst.value = Translator(v, origin=src.coordinate).translate_formula(
          dst.coordinate
      )
  if ws.row_dimensions[src_row].height:
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height


def ensure_rows(ws, template_row, needed, max_col, copy_formulas=True):
  """template_row'dan başlayarak 'needed' kadar satırı hazırlar."""
  for i in range(1, needed):
    copy_row(ws, template_row, template_row + i, max_col, copy_formulas)


def nokta_formu(zaman, tip, adet, anahtar_on_eki, varsayilan_ad):
  """Bir zaman dilimi için iç/dış ölçüm noktası giriş alanlarını çizer."""
  noktalar = []
  for i in range(int(adet)):
    c_name, c_dno, c_bg, c_files = st.columns([3, 1, 2, 4])
    with c_name:
      ad = st.text_input(
          f"{tip} Nokta {i+1} Adı",
          value=varsayilan_ad.format(n=i + 1),
          key=f"{anahtar_on_eki}_ad_{zaman}_{i}",
      )
    with c_dno:
      dno = st.number_input(
          "Data No",
          min_value=1,
          max_value=100,
          value=2,
          key=f"{anahtar_on_eki}_dno_{zaman}_{i}",
      )
    with c_bg:
      st.markdown("<div style='height: 28px'></div>", unsafe_allow_html=True)
      arkaplan_var = st.checkbox(
          "Arka Plan Var", key=f"{anahtar_on_eki}_bg_check_{zaman}_{i}"
      )
    with c_files:
      dosya = st.file_uploader(
          f"{tip} Nokta {i+1} (.csv)",
          type=["csv"],
          key=f"{anahtar_on_eki}_file_{zaman}_{i}",
      )

    bg_file = None
    bg_dno = 2
    if arkaplan_var:
      bg_dno = st.number_input(
          "Arka Plan Data No",
          min_value=1,
          max_value=100,
          value=2,
          key=f"{anahtar_on_eki}_bg_dno_{zaman}_{i}",
      )
      bg_file = st.file_uploader(
          f"-> {ad} Arka Plan (.csv)",
          type=["csv"],
          key=f"{anahtar_on_eki}_bg_file_{zaman}_{i}",
      )

    noktalar.append({
        "tip": tip,
        "ad": ad,
        "data_no": dno,
        "file": dosya,
        "bg_var": arkaplan_var,
        "bg_data_no": bg_dno,
        "bg_file": bg_file,
    })
  return noktalar


def render_gurultu_module():
  st.title("🔊 Çevresel Gürültü ve Müzik Yayın Ruhsatı Modülü")
  st.markdown(
      "Orijinal Şablon Entegrasyon Motoru (Gönderdiğin Rapor Formatıyla Birebir"
      " Uyumlu)"
  )

  secilen_zamanlar = st.multiselect(
      "Değerlendirme Yapılacak Zaman Dilimleri:",
      ["Gündüz", "Akşam", "Gece"],
      default=["Gündüz"],
  )

  if not secilen_zamanlar:
    st.warning("⚠️ Lütfen en az bir zaman dilimi seçin.")
    return

  st.markdown("---")
  col1, col2 = st.columns(2)
  with col1:
    ic_nokta_sayisi = st.number_input(
        "İşletme İçi Ölçüm Noktası Sayısı", min_value=0, max_value=20, value=1
    )
  with col2:
    dis_nokta_sayisi = st.number_input(
        "İşletme Dışı / Çevre Ölçüm Noktası Sayısı",
        min_value=0,
        max_value=20,
        value=1,
    )

  tum_olcumpet_tanimlari = {}

  for zaman in secilen_zamanlar:
    st.markdown(f"### 🕒 Periyot: {zaman}")
    periyot_noktalari = []

    if ic_nokta_sayisi > 0:
      st.markdown(f"##### 🏢 {zaman} - İşletme İçi Ölçüm Noktaları")
      periyot_noktalari += nokta_formu(
          zaman, "İç", ic_nokta_sayisi, "ic", "İşletme İçi {n}. Ölçüm Noktası"
      )

    if dis_nokta_sayisi > 0:
      st.markdown(f"##### 🌳 {zaman} - İşletme Dışı / Çevre Noktaları")
      periyot_noktalari += nokta_formu(
          zaman, "Dış", dis_nokta_sayisi, "dis", "Çevre Ölçüm Noktası {n}"
      )

    tum_olcumpet_tanimlari[zaman] = periyot_noktalari
    st.markdown("---")

  if st.button(
      "🚀 Orijinal Şablon Formatında Excel Raporunu Üret", type="primary"
  ):
    if not os.path.exists(TEMPLATE_PATH):
      st.error(
          f"⚠️ '{TEMPLATE_PATH}' şablon dosyası sunucu dizininde bulunamadı!"
      )
      return

    try:
      wb = openpyxl.load_workbook(TEMPLATE_PATH)

      # 1. Ham veri sayfalarını doldur (nokta sayısı kadar satır)
      for zaman in ["Gündüz", "Akşam", "Gece"]:
        for is_bg in [False, True]:
          sheet_name = f"{zaman} Arka Plan" if is_bg else zaman
          if sheet_name not in wb.sheetnames:
            continue

          ws = wb[sheet_name]

          # Şablondaki eski değerleri temizle
          for r in range(2, max(ws.max_row, 30) + 1):
            for c in range(1, 22):
              safe_set_cell(ws, r, c, None)

          if zaman not in secilen_zamanlar:
            continue

          nokta_listesi = tum_olcumpet_tanimlari.get(zaman, [])

          satir_sayisi = (
              sum(1 for n in nokta_listesi if n["bg_var"])
              if is_bg
              else len(nokta_listesi)
          )

          # Yeni satırların biçimini 2. satırdan kopyala
          ensure_rows(ws, 2, satir_sayisi, 21, copy_formulas=False)

          row_idx = 2
          idx = 1
          for nokta in nokta_listesi:
            if is_bg and not nokta["bg_var"]:
              idx += 1
              continue

            target_file = nokta["bg_file"] if is_bg else nokta["file"]
            parsed = parse_csv_file(target_file) if target_file else None

            current_dno = nokta["bg_data_no"] if is_bg else nokta["data_no"]
            nokta_adi = nokta["ad"] + (" [ARKA PLAN]" if is_bg else "")

            safe_set_cell(ws, row_idx, 1, idx)
            safe_set_cell(ws, row_idx, 2, nokta_adi)
            safe_set_cell(ws, row_idx, 3, current_dno)

            # Dosya yüklenmediyse hücreler boş kalır (sahte veri yazılmaz)
            if parsed:
              safe_set_cell(ws, row_idx, 4, parsed["baslangic"])
              safe_set_cell(ws, row_idx, 5, parsed["bitis"])
              safe_set_cell(ws, row_idx, 6, parsed["LC_MAX"])
              safe_set_cell(ws, row_idx, 7, parsed["LAFmaxtt"])
              safe_set_cell(ws, row_idx, 8, parsed["LASmaxtt"])
              safe_set_cell(ws, row_idx, 9, parsed["LAImaxtt"])
              safe_set_cell(ws, row_idx, 10, parsed["LAItt"])
              safe_set_cell(ws, row_idx, 11, parsed["LAtt"])
              safe_set_cell(ws, row_idx, 12, parsed["LCtt"])
              safe_set_cell(ws, row_idx, 13, parsed["LZtt"])
              safe_set_cell(ws, row_idx, 14, parsed["L10"])  # N Sütunu
              safe_set_cell(ws, row_idx, 15, parsed["L95"])  # O Sütunu
              safe_set_cell(ws, row_idx, 16, parsed["freq_63"])
              safe_set_cell(ws, row_idx, 17, parsed["freq_80"])
              safe_set_cell(ws, row_idx, 18, parsed["freq_100"])
              safe_set_cell(ws, row_idx, 19, parsed["freq_125"])
              safe_set_cell(ws, row_idx, 20, parsed["freq_160"])
              safe_set_cell(ws, row_idx, 21, parsed["freq_200"])

            row_idx += 1
            idx += 1

      # 2. Hesaplama sayfalarında satır ve formülleri nokta sayısı kadar çoğalt
      for hs_adi, (tpl_row, cols) in HESAPLAMA_SAYFALARI.items():
        if hs_adi not in wb.sheetnames:
          continue
        for zaman in secilen_zamanlar:
          if hs_adi.startswith(zaman):
            adet = len(tum_olcumpet_tanimlari.get(zaman, []))
            ensure_rows(wb[hs_adi], tpl_row, adet, cols)

      output = io.BytesIO()
      wb.save(output)
      output.seek(0)

      st.success(
          "🎉 Gönderdiğin örnek rapora birebir uyumlu Excel dosyan başarıyla"
          " üretildi!"
      )
      st.download_button(
          label="📥 Hesaplama Excel Raporunu İndir",
          data=output,
          file_name="Cevresel_Gurultu_Hesaplama_Raporu.xlsx",
          mime=(
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          ),
      )
    except Exception as e:
      st.error(f"Excel işlenirken hata oluştu: {e}")

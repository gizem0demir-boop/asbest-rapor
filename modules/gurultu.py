import io
import os
from copy import copy

import openpyxl
import streamlit as st
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils import column_index_from_string

TEMPLATE_PATH = "Hesaplama Verisi.xlsx"

ZAMANLAR = ["Gündüz", "Akşam", "Gece"]

# 1/3 oktav bant değerleri CSV'deki sabit hücrelerde Z (ağırlıksız) olarak
# durur. Excel'e A ağırlıklı değer yazılır:
#     A değeri = CSV hücresi - A_AGIRLIK_DUZELTME
# anahtar: (sütun harfi, satır no, çıkarılacak A-ağırlık düzeltmesi, dB)
# Excel çıktısında P..V sütunlarına sırasıyla yazılır.
FREKANS_HUCRELERI = {
    "freq_63": ("DL", 14, 26.2),
    "freq_80": ("DM", 14, 22.5),
    "freq_100": ("DN", 14, 19.1),
    "freq_125": ("DO", 14, 16.1),
    "freq_160": ("DP", 14, 13.4),
    "freq_200": ("DQ", 14, 10.9),
    "freq_250": ("DR", 14, 8.6),
}

# ----------------------------------------------------------------------------
# ŞABLON YAPISI
# ----------------------------------------------------------------------------
# Her hesaplama sayfası için şablondaki (Gündüz / Akşam / Gece) blokların
# satır konumları:  (başlık satırları, veri satırları, alt satırlar | None)
#   kind : bloğa hangi noktaların yazılacağı
#          "all" -> tüm noktalar (iç + dış)
#          "dis" -> sadece işletme dışı / çevre noktaları
#          "bg"  -> sadece arka planı olan noktalar
#   gap  : bloklar arasındaki boş satır sayısı
#   head : bloklardan önce gelen sabit başlık satırları

S_IF = "İşletme Faaliyetteyken"
S_DEG = "İşletme Faaliyette Değilken"
S_DAR = "Darbesellik"
S_DF = "Düşük Frekans"
S_SAF = "Saf Kaynak Gürültüsü"
S_LR = "Ses Etkilenim Seviyesi (Lr)"
S_SON = "Sonuç Değerlendirme"
S_BIT = "Bitişik Nizam"
S_DFD = "Düşük Frekans Değerlendirmesi"
S_LC = "LC MAX"
S_CEV = "Çevre Şartları"


def _bloklar_3(g_pre, g_data, a_pre, a_data, e_pre, e_data):
  return {
      "Gündüz": (g_pre, g_data, None),
      "Akşam": (a_pre, a_data, None),
      "Gece": (e_pre, e_data, None),
  }


SPECS = {
    S_IF: dict(
        kind="all", gap=5, head=None,
        blocks=_bloklar_3((1, 6), (7, 12), (18, 23), (24, 29),
                          (35, 40), (41, 46)),
    ),
    S_DEG: dict(
        kind="bg", gap=5, head=None,
        blocks=_bloklar_3((1, 6), (7, 9), (15, 20), (21, 23),
                          (29, 34), (35, 37)),
    ),
    S_DAR: dict(
        kind="all", gap=0, head=(1, 1),
        blocks=_bloklar_3((2, 2), (3, 8), (9, 9), (10, 15),
                          (16, 16), (17, 22)),
    ),
    S_DF: dict(
        kind="all", gap=0, head=(1, 1),
        blocks=_bloklar_3((2, 2), (3, 8), (9, 9), (10, 15),
                          (16, 16), (17, 22)),
    ),
    S_SAF: dict(
        kind="dis", gap=0, head=(1, 2),
        blocks=_bloklar_3((3, 3), (4, 6), (7, 7), (8, 10), (11, 11), (12, 14)),
    ),
    S_LR: dict(
        kind="dis", gap=0, head=(1, 2),
        blocks=_bloklar_3((3, 3), (4, 6), (7, 7), (8, 10), (11, 11), (12, 14)),
    ),
    S_SON: dict(
        kind="dis", gap=0, head=(1, 2),
        blocks=_bloklar_3((3, 3), (4, 6), (7, 7), (8, 10), (11, 11), (12, 14)),
    ),
    S_BIT: dict(
        kind="dis", gap=0, head=(1, 2),
        blocks=_bloklar_3((3, 3), (4, 6), (7, 7), (8, 10), (11, 11), (12, 14)),
    ),
    S_CEV: dict(
        kind="dis", gap=0, head=(1, 2),
        blocks=_bloklar_3((3, 3), (4, 6), (7, 7), (8, 10), (11, 11), (12, 14)),
    ),
    S_LC: dict(
        kind="dis", gap=0, head=(1, 2),
        blocks=_bloklar_3((3, 3), (4, 6), (7, 7), (8, 10), (11, 11), (12, 14)),
    ),
    S_DFD: dict(
        kind="dis", gap=0, head=(1, 2),
        blocks={
            "Gündüz": ((3, 3), (4, 6), (7, 7)),
            "Akşam": ((8, 8), (9, 11), (12, 12)),
            "Gece": ((13, 13), (14, 16), (17, 17)),
        },
    ),
}


# ----------------------------------------------------------------------------
# CSV OKUMA
# ----------------------------------------------------------------------------
def ayrac_bul(content):
  """CSV ayracını tahmin eder (Cesva genelde ';' kullanır)."""
  if content.count(";") > 0:
    return ";"
  if content.count("\t") > 0:
    return "\t"
  return ","


def hucre_ham(lines, sutun_harfi, satir_no, ayrac=";"):
  """CSV'de (Excel'de açılmış gibi) verilen hücrenin ham metnini döndürür."""
  if satir_no > len(lines):
    return None
  parcalar = lines[satir_no - 1].split(ayrac)
  idx = column_index_from_string(sutun_harfi) - 1
  if idx >= len(parcalar):
    return None
  return parcalar[idx].strip()


def hucre_oku(lines, sutun_harfi, satir_no, ayrac=";"):
  """Hücrenin sayısal değerini döndürür; yoksa / sayı değilse None."""
  ham = hucre_ham(lines, sutun_harfi, satir_no, ayrac)
  if not ham:
    return None
  try:
    return float(ham.replace(",", "."))
  except ValueError:
    return None


def parse_csv_file(uploaded_file):
  """Cesva SC250 CSV dosyasını okur; başlangıç, bitiş saatleri ve metrikleri çıkarır."""
  try:
    content = uploaded_file.getvalue().decode("latin1").lstrip("\ufeff\xef\xbb\xbf")
    lines = content.splitlines()
    ayrac = ayrac_bul(content)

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

    parsed_data = {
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
    }
    # Excel "sep=;" satırını göstermez: Excel'deki satır numaraları dosyadaki
    # satırlardan 1 eksiktir.
    excel_lines = (
        lines[1:] if lines and lines[0].strip().lower().startswith("sep=")
        else lines
    )
    for anahtar, (sutun, satir, duzeltme) in FREKANS_HUCRELERI.items():
      hz = anahtar.replace("freq_", "")
      # 1) Önce başlığa göre oku: "L TO_63 t" (Z ağırlıklı 1/3 oktav bandı)
      z_degeri = None
      ham = data_map.get(f"L TO_{hz} t")
      if ham:
        try:
          z_degeri = float(ham.replace(",", "."))
        except ValueError:
          z_degeri = None
      # 2) Bulunamazsa sabit hücreden oku (Excel'deki konum)
      if z_degeri is None:
        ham = hucre_ham(excel_lines, sutun, satir, ayrac)
        z_degeri = hucre_oku(excel_lines, sutun, satir, ayrac)
      parsed_data[anahtar] = (
          None if z_degeri is None else round(z_degeri - duzeltme, 1)
      )
    return parsed_data
  except Exception as e:
    st.error(f"CSV okuma hatası: {e}")
    return None


# ----------------------------------------------------------------------------
# EXCEL YARDIMCILARI
# ----------------------------------------------------------------------------
def reset_sheet(ws, min_rows=0):
  """Sayfadaki tüm değer, stil, birleştirme ve satır yüksekliklerini temizler."""
  for rng in list(ws.merged_cells.ranges):
    ws.unmerge_cells(str(rng))
  max_r = max(ws.max_row, min_rows)
  for r in range(1, max_r + 1):
    for c in range(1, ws.max_column + 1):
      cell = ws.cell(row=r, column=c)
      cell.value = None
      cell._style = StyleArray()
    ws.row_dimensions[r].height = None


def proto_index(k, n, length):
  """n satırlık bloğun k. satırı için şablondaki hangi satırın stili alınır."""
  if length == 1 or n == 1 or k == 0:
    return 0
  if k == n - 1:
    return length - 1
  return 1 if length > 2 else 0


def copy_cell_style(src, dst):
  if src.has_style:
    dst._style = copy(src._style)


def paste_rows(ws, tws, src_r1, src_r2, dst_top, ncols):
  """Şablondaki satırları (değer + stil + yükseklik + birleştirme) kopyalar."""
  for off in range(src_r2 - src_r1 + 1):
    sr, dr = src_r1 + off, dst_top + off
    for c in range(1, ncols + 1):
      s = tws.cell(row=sr, column=c)
      d = ws.cell(row=dr, column=c)
      copy_cell_style(s, d)
      if s.value is not None and not type(s).__name__ == "MergedCell":
        d.value = s.value
    h = tws.row_dimensions[sr].height
    if h:
      ws.row_dimensions[dr].height = h
  for rng in tws.merged_cells.ranges:
    if rng.min_row >= src_r1 and rng.max_row <= src_r2:
      ws.merge_cells(
          start_row=rng.min_row - src_r1 + dst_top,
          end_row=rng.max_row - src_r1 + dst_top,
          start_column=rng.min_col,
          end_column=rng.max_col,
      )


def q(sheet):
  return "'" + sheet + "'"


# ----------------------------------------------------------------------------
# SATIR FORMÜLLERİ (her sayfa için bir satırın içeriği)
# ----------------------------------------------------------------------------
def build_entries(sheet, pt, r, z, rowmap):
  """Bir noktanın 'sheet' sayfasındaki r. satırına yazılacak {sütun: değer}."""
  Z = q(z)
  ZB = q(f"{z} Arka Plan")
  m = pt["main_row"]
  b = pt["bg_row"]

  if sheet in (S_IF, S_DEG):
    src = Z if sheet == S_IF else ZB
    k = m if sheet == S_IF else b
    return {
        2: f"={src}!A{k}", 3: f"={src}!B{k}", 4: f"={src}!D{k}",
        5: f"={src}!E{k}", 6: f"={src}!K{k}", 7: f"={src}!N{k}",
        8: f"={src}!O{k}", 9: f"={src}!L{k}", 10: f"={src}!F{k}",
    }
  if sheet == S_DAR:
    return {
        1: f"={Z}!A{m}", 2: f"={Z}!B{m}", 3: f"={Z}!G{m}",
        4: f"={Z}!I{m}", 5: f"=D{r}-C{r}", 6: f"=E{r}-2",
    }
  if sheet == S_DF:
    return {
        1: f"={Z}!A{m}", 2: f"={Z}!B{m}", 3: f"={Z}!K{m}",
        4: f"={Z}!L{m}", 5: f"=D{r}-C{r}", 6: 0,
    }
  if sheet == S_SAF:
    e = {1: f"={Z}!A{m}", 2: f"={Z}!B{m}", 3: f"={Z}!K{m}"}
    if b:
      e[4] = f"={ZB}!K{b}"
      e[5] = f"=C{r}-D{r}"
      e[6] = (
          f"=IF(OR(D{r}+3>=C{r}),C{r},"
          f"LOG10((10^(C{r}/10))-(10^(D{r}/10)))*10)"
      )
    else:  # arka plan yok: saf kaynak = ölçülen değer
      e[6] = f"=C{r}"
    return e
  if sheet == S_LR:
    return {
        1: f"={Z}!A{m}", 2: f"={Z}!B{m}", 3: f"={Z}!K{m}",
        4: f"={ZB}!K{b}" if b else None,
        5: f"={q(S_SAF)}!F{rowmap(S_SAF, z, pt)}",
        6: f"=Darbesellik!F{rowmap(S_DAR, z, pt)}",
        7: 0,
        8: f"={q(S_DF)}!F{rowmap(S_DF, z, pt)}",
        9: f"=E{r}+F{r}+G{r}+H{r}",
    }
  if sheet == S_SON:
    lr = rowmap(S_LR, z, pt)
    return {
        1: f"={Z}!A{m}", 2: f"={Z}!B{m}",
        3: f"={q(S_LR)}!C{lr}", 4: f"={q(S_LR)}!D{lr}",
        5: f"={q(S_LR)}!I{lr}", 6: f"=E{r}-D{r}",
    }
  if sheet == S_BIT:
    return {4: f"={q(S_SON)}!E{rowmap(S_SON, z, pt)}"}
  if sheet == S_CEV:
    return {1: f"={Z}!A{m}", 2: f"={Z}!B{m}"}
  if sheet == S_LC:
    return {1: f"={Z}!A{m}", 2: f"={Z}!B{m}", 3: f"={Z}!F{m}"}
  if sheet == S_DFD:
    e = {1: f"={Z}!A{m}", 2: f"={Z}!B{m}"}
    for col, letter in zip(range(3, 10), "PQRSTUV"):
      e[col] = f"={Z}!{letter}{m}"
    return e
  return {}


# ----------------------------------------------------------------------------
# ANA MOTOR
# ----------------------------------------------------------------------------
def kind_count(kind, pts):
  if kind == "all":
    return len(pts)
  if kind == "dis":
    return sum(1 for p in pts if p["tip"] == "Dış")
  return sum(1 for p in pts if p["bg_var"])


def kind_points(kind, pts):
  if kind == "all":
    return list(pts)
  if kind == "dis":
    return [p for p in pts if p["tip"] == "Dış"]
  return [p for p in pts if p["bg_var"]]


def kind_index(kind, pt):
  return {"all": pt["gi"], "dis": pt["di"], "bg": pt["bi"]}[kind]


def prepare_points(tanimlar, secilen_zamanlar):
  """Her noktaya ham veri sayfasındaki satır numaralarını (ve sıralarını) ekler."""
  out = {}
  for z in secilen_zamanlar:
    pts = [dict(p) for p in tanimlar.get(z, [])]
    di = bi = 0
    for gi, p in enumerate(pts):
      p["gi"] = gi
      p["main_row"] = 2 + gi
      p["idx"] = gi + 1
      p["di"] = di if p["tip"] == "Dış" else None
      if p["tip"] == "Dış":
        di += 1
      if p["bg_var"]:
        p["bi"] = bi
        p["bg_row"] = 2 + bi
        bi += 1
      else:
        p["bi"] = None
        p["bg_row"] = None
    out[z] = pts
  return out


def fill_raw_sheet(ws, tws, rows, is_bg):
  """Ham veri sayfasını (örn. 'Gündüz') nokta sayısı kadar satırla doldurur."""
  ncols = max(tws.max_column, 22)
  proto_rows = list(range(2, max(tws.max_row, 2) + 1))
  reset_sheet(ws, min_rows=1 + len(rows))
  # Başlık satırı (1) şablondan aynen geri yazılır
  paste_rows(ws, tws, 1, 1, 1, ncols)

  n = len(rows)
  for k, (pt, parsed) in enumerate(rows):
    r = 2 + k
    src_r = proto_rows[proto_index(k, n, len(proto_rows))]
    for c in range(1, ncols + 1):
      copy_cell_style(tws.cell(row=src_r, column=c), ws.cell(row=r, column=c))
    h = tws.row_dimensions[src_r].height
    if h:
      ws.row_dimensions[r].height = h

    dno = pt["bg_data_no"] if is_bg else pt["data_no"]
    ws.cell(row=r, column=1, value=pt["idx"])
    ws.cell(row=r, column=2, value=pt["ad"] + (" [ARKA PLAN]" if is_bg else ""))
    ws.cell(row=r, column=3, value=dno)
    if parsed:
      anahtarlar = [
          "baslangic", "bitis", "LC_MAX", "LAFmaxtt", "LASmaxtt", "LAImaxtt",
          "LAItt", "LAtt", "LCtt", "LZtt", "L10", "L95",
          "freq_63", "freq_80", "freq_100", "freq_125", "freq_160",
          "freq_200", "freq_250",
      ]
      for col, key in enumerate(anahtarlar, start=4):
        ws.cell(row=r, column=col, value=parsed.get(key))


def build_workbook(template_path, tanimlar, secilen_zamanlar):
  """Şablonu yükler, nokta sayısına göre tüm sayfaları yeniden kurar.

  tanimlar[zaman] = [ {tip, ad, data_no, parsed, bg_var, bg_data_no,
                       bg_parsed}, ... ]   (önce iç, sonra dış noktalar)
  """
  wb = openpyxl.load_workbook(template_path)
  tpl = openpyxl.load_workbook(template_path)  # sadece okunacak kopya
  secili = [z for z in ZAMANLAR if z in secilen_zamanlar]
  pts_by_z = prepare_points(tanimlar, secili)

  # 1) Ham veri sayfaları
  for z in ZAMANLAR:
    for is_bg in (False, True):
      name = f"{z} Arka Plan" if is_bg else z
      if name not in wb.sheetnames:
        continue
      rows = []
      if z in secili:
        for pt in pts_by_z[z]:
          if is_bg:
            if pt["bg_var"]:
              rows.append((pt, pt.get("bg_parsed")))
          else:
            rows.append((pt, pt.get("parsed")))
      fill_raw_sheet(wb[name], tpl[name], rows, is_bg)

  # 2) Blok konumlarını hesapla (hangi sayfada hangi blok kaçıncı satırda)
  pos = {}
  for sheet, spec in SPECS.items():
    cursor = spec["head"][1] + 1 if spec["head"] else 1
    for z in secili:
      pre, data, post = spec["blocks"][z]
      n = kind_count(spec["kind"], pts_by_z[z])
      if n == 0:
        continue
      pre_len = pre[1] - pre[0] + 1
      post_len = (post[1] - post[0] + 1) if post else 0
      pos[(sheet, z)] = dict(
          pre_top=cursor, data_top=cursor + pre_len, n=n,
          post_top=cursor + pre_len + n,
      )
      cursor += pre_len + n + post_len + spec["gap"]

  def rowmap(sheet, z, pt):
    return pos[(sheet, z)]["data_top"] + kind_index(SPECS[sheet]["kind"], pt)

  # 3) Hesaplama sayfalarını yeniden kur
  for sheet, spec in SPECS.items():
    if sheet not in wb.sheetnames:
      continue
    ws, tws = wb[sheet], tpl[sheet]
    ncols = tws.max_column
    reset_sheet(ws)

    if spec["head"]:
      paste_rows(ws, tws, spec["head"][0], spec["head"][1], 1, ncols)

    for z in secili:
      if (sheet, z) not in pos:
        continue
      p = pos[(sheet, z)]
      pre, data, post = spec["blocks"][z]
      n = p["n"]
      length = data[1] - data[0] + 1

      paste_rows(ws, tws, pre[0], pre[1], p["pre_top"], ncols)

      pts = kind_points(spec["kind"], pts_by_z[z])
      for k, pt in enumerate(pts):
        r = p["data_top"] + k
        src_r = data[0] + proto_index(k, n, length)
        for c in range(1, ncols + 1):
          copy_cell_style(tws.cell(row=src_r, column=c), ws.cell(row=r, column=c))
        h = tws.row_dimensions[src_r].height
        if h:
          ws.row_dimensions[r].height = h
        for col, val in build_entries(sheet, pt, r, z, rowmap).items():
          if val is not None:
            ws.cell(row=r, column=col, value=val)

      # Şablonda veri satırlarının tamamını kapsayan dikey birleştirmeler
      # (etiket / sınır değeri sütunları) yeni satır sayısına genişletilir
      for rng in tws.merged_cells.ranges:
        if rng.min_row == data[0] and rng.max_row == data[1]:
          anchor = tws.cell(row=rng.min_row, column=rng.min_col).value
          ws.cell(
              row=p["data_top"], column=rng.min_col, value=anchor
          )
          if n > 1:
            ws.merge_cells(
                start_row=p["data_top"], end_row=p["data_top"] + n - 1,
                start_column=rng.min_col, end_column=rng.max_col,
            )

      if post:
        paste_rows(ws, tws, post[0], post[1], p["post_top"], ncols)

  return wb, pts_by_z


# ----------------------------------------------------------------------------
# STREAMLIT ARAYÜZÜ
# ----------------------------------------------------------------------------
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


def render_hesaplama_sekmesi():
  """Excel hesaplama raporu sekmesi. (zaman dilimleri, noktalar) döndürür."""
  st.markdown(
      "Orijinal Şablon Entegrasyon Motoru (Gönderdiğin Rapor Formatıyla Birebir"
      " Uyumlu)"
  )

  secilen_zamanlar = st.multiselect(
      "Değerlendirme Yapılacak Zaman Dilimleri:",
      ZAMANLAR,
      default=["Gündüz"],
  )

  if not secilen_zamanlar:
    st.warning("⚠️ Lütfen en az bir zaman dilimi seçin.")
    return None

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
      return secilen_zamanlar, tum_olcumpet_tanimlari

    try:
      # CSV dosyalarını oku
      eksik = 0
      for zaman in secilen_zamanlar:
        for nokta in tum_olcumpet_tanimlari[zaman]:
          nokta["parsed"] = (
              parse_csv_file(nokta["file"]) if nokta["file"] else None
          )
          nokta["bg_parsed"] = (
              parse_csv_file(nokta["bg_file"]) if nokta["bg_file"] else None
          )
          if nokta["parsed"] is None:
            eksik += 1
          if nokta["bg_var"] and nokta["bg_parsed"] is None:
            eksik += 1

      wb, pts_by_z = build_workbook(
          TEMPLATE_PATH, tum_olcumpet_tanimlari, secilen_zamanlar
      )

      output = io.BytesIO()
      wb.save(output)
      output.seek(0)

      st.success("🎉 Excel raporu şablon formatında başarıyla üretildi!")
      for z in ZAMANLAR:
        if z in pts_by_z:
          pts = pts_by_z[z]
          st.caption(
              f"{z}: {len(pts)} ölçüm noktası, "
              f"{sum(1 for p in pts if p['bg_var'])} arka plan ölçümü, "
              f"{sum(1 for p in pts if p['tip'] == 'Dış')} çevre noktası"
          )
      if eksik:
        st.warning(
            f"⚠️ {eksik} ölçüm için CSV yüklenmedi; bu satırların değer"
            " hücreleri boş bırakıldı."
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
  return secilen_zamanlar, tum_olcumpet_tanimlari


# ----------------------------------------------------------------------------
# EK-4 ÖLÇÜM FOTOĞRAFLARI (Word çıktısı)
# ----------------------------------------------------------------------------
FOTO_FONT = "Verdana"
FOTO_GORSEL_TIPLERI = ["jpg", "jpeg", "png"]
SAYFA_ICERIK_GENISLIGI_CM = 17.0  # A4 (21 cm) - sol/sağ 2'şer cm
SAYFA_ICERIK_YUKSEKLIGI_CM = 26.0  # A4 (29.7 cm) - üst/alt 1,5'ar cm (pay dahil)
NOKTA_SATIR_YUKSEKLIGI_CM = 8.7  # sayfada 3 ölçüm noktası
NOKTA_FOTO_MAX_YUKSEKLIK_CM = 7.6  # başlık satırı için pay bırakılmış


def foto_hazirla(yuklenen, max_px=1400):
  """Fotoğrafı döndürme bilgisine göre düzeltir, küçültür, JPEG'e çevirir."""
  from PIL import Image, ImageOps

  img = Image.open(io.BytesIO(yuklenen.getvalue()))
  img = ImageOps.exif_transpose(img).convert("RGB")
  img.thumbnail((max_px, max_px))
  buf = io.BytesIO()
  img.save(buf, "JPEG", quality=85)
  buf.seek(0)
  return buf, img.size


def foto_sigdir(boyut, max_w_cm, max_h_cm):
  """En-boy oranını koruyarak kutuya sığan boyutu (cm) hesaplar."""
  w, h = boyut
  olcek = min(max_w_cm / w, max_h_cm / h)
  return w * olcek, h * olcek


def _docx_hazirla():
  from docx import Document
  from docx.oxml.ns import qn
  from docx.shared import Cm, Pt

  doc = Document()
  sec = doc.sections[0]
  sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
  sec.left_margin = sec.right_margin = Cm(2.0)
  sec.top_margin = sec.bottom_margin = Cm(1.5)
  sec.header_distance = sec.footer_distance = Cm(0.8)

  normal = doc.styles["Normal"]
  normal.font.name = FOTO_FONT
  normal.font.size = Pt(10)
  normal.element.rPr.rFonts.set(qn("w:eastAsia"), FOTO_FONT)
  normal.paragraph_format.space_before = Pt(0)
  normal.paragraph_format.space_after = Pt(0)
  return doc


def _sayfa_baslat(doc, sayfa_sonu=True):
  """Yeni sayfayı başlatan, 1 pt yüksekliğinde görünmez paragraf ekler."""
  from docx.enum.text import WD_LINE_SPACING
  from docx.shared import Pt

  p = doc.add_paragraph()
  pf = p.paragraph_format
  pf.page_break_before = sayfa_sonu
  pf.space_before = pf.space_after = Pt(0)
  pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
  pf.line_spacing = Pt(1)
  return p


def _tablo(doc, satir, sutun, genislik_cm):
  from docx.enum.table import WD_TABLE_ALIGNMENT
  from docx.shared import Cm

  t = doc.add_table(rows=satir, cols=sutun)
  t.style = "Table Grid"
  t.alignment = WD_TABLE_ALIGNMENT.CENTER
  t.autofit = False
  for row in t.rows:
    for c in row.cells:
      c.width = Cm(genislik_cm / sutun)
  return t


def _satir_yuksekligi(row, cm):
  from docx.enum.table import WD_ROW_HEIGHT_RULE
  from docx.shared import Cm

  row.height = Cm(cm)
  row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY


def _hucreye_foto(paragraf, foto, max_w_cm, max_h_cm):
  from docx.enum.text import WD_ALIGN_PARAGRAPH
  from docx.shared import Cm

  buf, boyut = foto_hazirla(foto)
  w, h = foto_sigdir(boyut, max_w_cm, max_h_cm)
  paragraf.alignment = WD_ALIGN_PARAGRAPH.CENTER
  paragraf.add_run().add_picture(buf, width=Cm(w), height=Cm(h))


def build_foto_docx(zaman_noktalar, genel_gruplar):
  """Ek-4 ölçüm fotoğrafları Word dosyasını üretir.

  zaman_noktalar: {zaman: [{"no": 1, "ad": "...", "foto": dosya|None}, ...]}
  genel_gruplar : [(sütun_sayısı, [fotoğraf dosyaları]), ...]
  """
  import math

  from docx.enum.table import WD_ALIGN_VERTICAL
  from docx.enum.text import WD_ALIGN_PARAGRAPH
  from docx.shared import Pt

  doc = _docx_hazirla()

  # Kapak başlığı
  for metin in ("EK – 4", "Ölçüm Fotoğrafları"):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(metin)
    r.bold = True
    r.font.size = Pt(14)

  # Zaman dilimi başına, sayfada 3 nokta
  for zaman, noktalar in zaman_noktalar.items():
    for i in range(0, len(noktalar), 3):
      grup = noktalar[i : i + 3]
      _sayfa_baslat(doc)
      t = _tablo(doc, len(grup), 1, SAYFA_ICERIK_GENISLIGI_CM)
      for row, n in zip(t.rows, grup):
        _satir_yuksekligi(row, NOKTA_SATIR_YUKSEKLIGI_CM)
        cell = row.cells[0]
        baslik = cell.paragraphs[0]
        baslik.alignment = WD_ALIGN_PARAGRAPH.CENTER
        baslik.add_run(f"{n['no']}.Nokta - {n['ad']} {zaman}:")
        if n.get("foto") is not None:
          _hucreye_foto(
              cell.add_paragraph(),
              n["foto"],
              SAYFA_ICERIK_GENISLIGI_CM - 1.0,
              NOKTA_FOTO_MAX_YUKSEKLIK_CM,
          )

  # Genel fotoğraflar (başlıksız, ızgara düzeni)
  for sutun, fotolar in genel_gruplar:
    if not fotolar:
      continue
    satir_sayfada = 2 if sutun <= 2 else 3
    kapasite = sutun * satir_sayfada
    hucre_w = SAYFA_ICERIK_GENISLIGI_CM / sutun
    hucre_h = SAYFA_ICERIK_YUKSEKLIGI_CM / satir_sayfada
    for i in range(0, len(fotolar), kapasite):
      grup = fotolar[i : i + kapasite]
      _sayfa_baslat(doc)
      t = _tablo(
          doc, math.ceil(len(grup) / sutun), sutun, SAYFA_ICERIK_GENISLIGI_CM
      )
      for row in t.rows:
        _satir_yuksekligi(row, hucre_h)
      for k, f in enumerate(grup):
        cell = t.rows[k // sutun].cells[k % sutun]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _hucreye_foto(
            cell.paragraphs[0], f, hucre_w - 0.5, hucre_h - 0.5
        )

  _sayfa_baslat(doc, sayfa_sonu=False)  # Word, tablodan sonra paragraf ister
  out = io.BytesIO()
  doc.save(out)
  out.seek(0)
  return out


def render_foto_sekmesi(hesap_girdileri):
  """Ek-4 fotoğraf raporu sekmesi."""
  st.markdown(
      "Fotoğrafları ilgili noktalara yükleyin; nokta başlıkları ve sayıları"
      " **Excel Hesaplama** sekmesindeki girişlerden gelir, buradan"
      " düzenleyebilirsiniz."
  )
  if not hesap_girdileri:
    st.info("Önce 'Excel Hesaplama' sekmesinde bir zaman dilimi seçin.")
    return
  secilen_zamanlar, tanimlar = hesap_girdileri
  if not any(tanimlar.get(z) for z in secilen_zamanlar):
    st.info("Önce 'Excel Hesaplama' sekmesinde ölçüm noktası sayısı girin.")
    return

  zaman_noktalar = {}
  for z in secilen_zamanlar:
    st.markdown(f"### 🕒 {z}")
    liste = []
    for i, p in enumerate(tanimlar.get(z, [])):
      c_ad, c_foto = st.columns([3, 4])
      with c_ad:
        ad = st.text_input(
            f"{i+1}. Nokta başlığı",
            value=p["ad"],
            # İlk sekmedeki ad değişince varsayılan metin de yenilensin
            key=f"foto_ad_{z}_{i}_{abs(hash(p['ad']))}",
        )
      with c_foto:
        foto = st.file_uploader(
            f"{i+1}. Nokta fotoğrafı",
            type=FOTO_GORSEL_TIPLERI,
            key=f"foto_file_{z}_{i}",
        )
      liste.append({"no": i + 1, "ad": ad, "foto": foto})
    zaman_noktalar[z] = liste
    st.markdown("---")

  st.markdown("### 🏢 Genel Fotoğraflar (başlıksız)")
  genel_1 = st.file_uploader(
      "İşletme genel görünüm fotoğrafları (sayfada 2 sütun)",
      type=FOTO_GORSEL_TIPLERI,
      accept_multiple_files=True,
      key="foto_genel_1",
  )
  genel_2 = st.file_uploader(
      "Ses sistemi / hoparlör fotoğrafları (sayfada 3 sütun)",
      type=FOTO_GORSEL_TIPLERI,
      accept_multiple_files=True,
      key="foto_genel_2",
  )

  if st.button(
      "📄 Ek-4 Fotoğraf Raporunu Üret (Word)", type="primary", key="foto_btn"
  ):
    try:
      docx_cikti = build_foto_docx(
          zaman_noktalar, [(2, list(genel_1 or [])), (3, list(genel_2 or []))]
      )
      eksik = sum(
          1 for l in zaman_noktalar.values() for n in l if n["foto"] is None
      )
      st.success("🎉 Ek-4 ölçüm fotoğrafları raporu hazır!")
      if eksik:
        st.warning(
            f"⚠️ {eksik} noktaya fotoğraf yüklenmedi; o satırlar boş"
            " bırakıldı."
        )
      st.download_button(
          label="📥 Ek-4 Ölçüm Fotoğrafları (Word) İndir",
          data=docx_cikti,
          file_name="EK-4_Olcum_Fotograflari.docx",
          mime=(
              "application/vnd.openxmlformats-officedocument."
              "wordprocessingml.document"
          ),
      )
    except ImportError:
      st.error(
          "Word çıktısı için 'python-docx' gerekli. requirements.txt dosyasına"
          " 'python-docx' satırını ekleyin."
      )
    except Exception as e:
      st.error(f"Fotoğraf raporu üretilirken hata oluştu: {e}")


def render_gurultu_module():
  st.title("🔊 Çevresel Gürültü ve Müzik Yayın Ruhsatı Modülü")
  sekme_hesap, sekme_foto = st.tabs(
      ["📊 Excel Hesaplama Raporu", "📸 Ek-4 Ölçüm Fotoğrafları"]
  )
  with sekme_hesap:
    girdiler = render_hesaplama_sekmesi()
  with sekme_foto:
    render_foto_sekmesi(girdiler)

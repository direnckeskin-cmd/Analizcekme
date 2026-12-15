import os
import re
import streamlit as st
import pandas as pd
import numpy as np

# Sayfa Ayarları (Telefona Tam Uyumlu)
st.set_page_config(page_title="Oran Analiz Pro AI", page_icon="⚽", layout="centered")

# CSS Tasarımı (Optimum Font ve Okunabilir Kontrastlı Uyarı Bandı)
st.markdown("""
    <style>
    .stApp { background-color: #0b0f19; color: #e2e8f0; }
    .stat-card { background-color: #111827; border: 1px solid #1f2937; border-radius: 8px; padding: 8px 10px; margin-bottom: 6px; font-family: sans-serif; font-size: 11px; box-shadow: 0 2px 4px rgba(0,0,0,0.3); }
    .neon-alert-danger {
        background: linear-gradient(135deg, #500 0%, #200 100%);
        color: #ffdd57;
        padding: 9px;
        border-radius: 8px;
        font-size: 11px;
        font-weight: bold;
        text-align: center;
        margin-top: 6px;
        border: 2px solid #ff3333;
        box-shadow: 0 0 10px rgba(255, 51, 51, 0.5);
    }
    .neon-alert-success {
        background: linear-gradient(135deg, #064e3b 0%, #022c22 100%);
        color: #34d399;
        padding: 9px;
        border-radius: 8px;
        font-size: 11px;
        font-weight: bold;
        text-align: center;
        margin-top: 6px;
        border: 2px solid #10b981;
        box-shadow: 0 0 10px rgba(16, 185, 129, 0.4);
    }
    </style>
""", unsafe_allow_html=True)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(BASE_DIR, "ORAN ANALİZ TABLOSU.xlsb")


def norm_col_name(col):
    return re.sub(r'[^A-Z0-9]', '', str(col).upper().replace('İ', 'I'))


def find_odd_column(columns, patterns):
    """Sütun adlarını normalize edip verilen desenlere uyan ilk sütunu döndürür."""
    for pat in patterns:
        for col in columns:
            if norm_col_name(col) == pat:
                return col
    for pat in patterns:
        for col in columns:
            if pat in norm_col_name(col):
                return col
    return None


def find_kg_var_column(columns):
    """Karşılıklı Gol (KG) bloğundaki VAR sütununu döndürür."""
    cols_list = list(columns)
    for col in cols_list:
        norm = norm_col_name(col)
        if ('KARSILIKLI' in norm or 'KG' in norm) and 'VAR' in norm and 'YARI' not in norm and '1Y' not in norm and '2Y' not in norm:
            return col

    for idx, col in enumerate(cols_list):
        up = str(col).strip().upper()
        if up == 'VAR':
            next_up = str(cols_list[idx + 1]).strip().upper() if idx + 1 < len(cols_list) else ''
            if 'YOK' in next_up or idx > 30:
                return col

    return find_odd_column(cols_list, ['KGVAR', 'KARSILIKLIGOLVAR', 'VAR'])


def skor_ayir(s):
    try:
        p = str(s).strip().split('-')
        return int(p[0]), int(p[1])
    except Exception:
        return 0, 0


def ht_ft_from_scores(iy_skor, ms_skor):
    e_iy, d_iy = skor_ayir(iy_skor)
    e_ms, d_ms = skor_ayir(ms_skor)
    h = '1' if e_iy > d_iy else ('2' if d_iy > e_iy else 'X')
    f = '1' if e_ms > d_ms else ('2' if d_ms > e_ms else 'X')
    return f"{h}/{f}"


def build_band_mask(df_analysis, field_map, tol):
    """Dolu girilen tüm oran kutuları için [val - tol, val + tol] tam kesişim maskesi üretir."""
    maske = pd.Series(True, index=df_analysis.index)
    active_count = 0
    for col_name, val in field_map.items():
        if col_name and val is not None and col_name in df_analysis.columns:
            seri = pd.to_numeric(df_analysis[col_name], errors='coerce')
            if seri.notna().sum() == 0:
                continue
            active_count += 1
            maske &= seri.notna() & (seri >= val - tol) & (seri <= val + tol)
    return maske, active_count


def build_partial_match_score(df_analysis, field_map, tol):
    """Tam kesişim çıkmadığında kaç dolu oranın [val - tol, val + tol] bandına girdiğini sayar."""
    puan = pd.Series(0, index=df_analysis.index, dtype=int)
    for col_name, val in field_map.items():
        if col_name and val is not None and col_name in df_analysis.columns:
            seri = pd.to_numeric(df_analysis[col_name], errors='coerce')
            if seri.notna().sum() == 0:
                continue
            puan += (seri.notna() & (seri >= val - tol) & (seri <= val + tol)).astype(int)
    return puan


def auto_tolerance_candidates(base_tol):
    """Dardan başlayıp adım adım açılan tolerans aday listesi üretir."""
    adimlar = [
        0.02, 0.04, 0.06, 0.08, 0.10, 0.12, 0.15, 0.20,
        0.25, 0.35, 0.50, 0.75, 1.00, 1.50, 2.00
    ]
    if base_tol > 0:
        adimlar.append(round(float(base_tol), 4))
    return sorted({round(x, 4) for x in adimlar if x > 0})


def excel_filtre_sirala(df_analysis, field_map, base_tol, secilen_limit, tumunu_goster, akilli_tolerans):
    """
    - Boş kutular filtre dışı kalır, dolu kutuların tamamı tolerans aralığında olmalıdır.
    - Akıllı Tolerans açıksa dar toleranstan başlayıp hedef maç sayısına ulaştığı noktada kendi ayarlar.
    - 1/2 ve 2/1 dönüşler en üste dizilir, altında oran yakınlığına (Mesafe) göre sıralanır.
    """
    limit_sayi = max(int(secilen_limit), 1)
    hedef_adet = 999999 if tumunu_goster else limit_sayi
    aktif_tol = base_tol

    if akilli_tolerans:
        adaylar = auto_tolerance_candidates(base_tol)
        en_iyi_maske = None
        en_iyi_sayi = -1
        en_iyi_tol = adaylar[0] if adaylar else base_tol

        for t in adaylar:
            temp_maske, active_count = build_band_mask(df_analysis, field_map, t)
            if active_count == 0:
                en_iyi_maske = temp_maske
                en_iyi_tol = t
                break

            uygun_sayi = int(temp_maske.sum())
            if uygun_sayi > en_iyi_sayi:
                en_iyi_sayi = uygun_sayi
                en_iyi_maske = temp_maske
                en_iyi_tol = t

            if uygun_sayi >= hedef_adet:
                maske = temp_maske
                aktif_tol = t
                break
        else:
            maske = en_iyi_maske if en_iyi_maske is not None else pd.Series(False, index=df_analysis.index)
            aktif_tol = en_iyi_tol

        _, active_count = build_band_mask(df_analysis, field_map, aktif_tol)
    else:
        maske, active_count = build_band_mask(df_analysis, field_map, aktif_tol)

    filtered = df_analysis[maske].copy()

    if filtered.empty and akilli_tolerans and active_count > 0:
        en_genis_tol = max(base_tol, 2.00)
        puan_serisi = build_partial_match_score(df_analysis, field_map, en_genis_tol)
        max_puan = int(puan_serisi.max())
        if max_puan > 0:
            esik = max(1, max_puan - 1)
            filtered = df_analysis[puan_serisi >= esik].copy()
            filtered['_uyum_puani'] = puan_serisi[puan_serisi >= esik]
            aktif_tol = en_genis_tol

    if filtered.empty:
        return filtered, aktif_tol, False

    ht_serisi = filtered.apply(lambda r: ht_ft_from_scores(r['İY SKOR'], r['MS SKOR']), axis=1)
    filtered['_donus_oncelik'] = np.where(ht_serisi.isin(['1/2', '2/1']), 0, 1)

    if '_uyum_puani' in filtered.columns:
        sort_cols = ['_donus_oncelik', '_uyum_puani', 'Mesafe']
        asc_flags = [True, False, True]
    elif 'Mesafe' in filtered.columns and active_count > 0:
        sort_cols = ['_donus_oncelik', 'Mesafe', 'MS1']
        asc_flags = [True, True, True]
    else:
        sort_cols = ['_donus_oncelik', 'MS1']
        asc_flags = [True, True]

    sorted_df = filtered.sort_values(by=sort_cols, ascending=asc_flags).copy()
    drop_cols = [c for c in ['_uyum_puani', '_donus_oncelik'] if c in sorted_df.columns]
    if drop_cols:
        sorted_df = sorted_df.drop(columns=drop_cols)

    if tumunu_goster:
        return sorted_df, aktif_tol, True
    return sorted_df.head(limit_sayi).copy(), aktif_tol, True


@st.cache_data(show_spinner=False)
def load_data():
    if not os.path.exists(EXCEL_PATH):
        return None
    try:
        try:
            xl = pd.ExcelFile(EXCEL_PATH, engine='pyxlsb')
            sayfa = next((s for s in xl.sheet_names if s.lower() == 'veri'), xl.sheet_names[0])
            df = xl.parse(sayfa, header=1)
        except Exception:
            df = pd.read_excel(EXCEL_PATH, header=1)
        return df
    except Exception:
        return None


st.markdown("<h2 style='text-align: center; color: #38bdf8; font-size: 18px; margin-bottom: 8px;'>⚽ ORAN ANALİZ VE AKILLI PATTERN MOTORU</h2>", unsafe_allow_html=True)

with st.spinner("📊 Tüm veritabanı (geçmiş sezonlar dahil) yükleniyor..."):
    df_all = load_data()

if df_all is None:
    st.error("❌ Excel verisi yüklenemedi! Lütfen dosya yolunu kontrol edin.")
    st.stop()

df_calc_base = df_all.copy()

ms1_col = find_odd_column(df_calc_base.columns, ['MS1']) or 'MS1'
msx_col = find_odd_column(df_calc_base.columns, ['MSX']) or 'MSX'
ms2_col = find_odd_column(df_calc_base.columns, ['MS2']) or 'MS2'

for c in [ms1_col, msx_col, ms2_col]:
    if c in df_calc_base.columns:
        df_calc_base[c] = pd.to_numeric(df_calc_base[c], errors='coerce')

df_calc_base['MS1'] = df_calc_base[ms1_col] if ms1_col in df_calc_base.columns else np.nan
df_calc_base['MSX'] = df_calc_base[msx_col] if msx_col in df_calc_base.columns else np.nan
df_calc_base['MS2'] = df_calc_base[ms2_col] if ms2_col in df_calc_base.columns else np.nan

iy1_col = find_odd_column(df_calc_base.columns, ['IY1', '1Y1', 'IYMS1'])
iyx_col = find_odd_column(df_calc_base.columns, ['IYX', '1YX', 'IYMSX'])
iy2_col = find_odd_column(df_calc_base.columns, ['IY2', '1Y2', 'IYMS2'])

y2_1_col = find_odd_column(df_calc_base.columns, ['2Y1', '2IY1', 'IY21'])
y2_x_col = find_odd_column(df_calc_base.columns, ['2YX', '2IYX', 'IY2X'])
y2_2_col = find_odd_column(df_calc_base.columns, ['2Y2', '2IY2', 'IY22'])

kg_var_col = find_kg_var_column(df_calc_base.columns)

for c in [iy1_col, iyx_col, iy2_col, y2_1_col, y2_x_col, y2_2_col, kg_var_col]:
    if c and c in df_calc_base.columns:
        df_calc_base[c] = pd.to_numeric(df_calc_base[c], errors='coerce')

iy_skor_col = find_odd_column(df_calc_base.columns, ['IYSKOR', 'IY']) if 'İY SKOR' not in df_calc_base.columns else 'İY SKOR'
ms_skor_col = find_odd_column(df_calc_base.columns, ['MSSKOR', 'MS']) if 'MS SKOR' not in df_calc_base.columns else 'MS SKOR'

if iy_skor_col and iy_skor_col != 'İY SKOR' and iy_skor_col in df_calc_base.columns:
    df_calc_base['İY SKOR'] = df_calc_base[iy_skor_col]
if ms_skor_col and ms_skor_col != 'MS SKOR' and ms_skor_col in df_calc_base.columns:
    df_calc_base['MS SKOR'] = df_calc_base[ms_skor_col]

skor_gereksinimi = [col for col in ['İY SKOR', 'MS SKOR'] if col in df_calc_base.columns]
df_clean = df_calc_base.dropna(subset=skor_gereksinimi).copy()

lig_kolonu = None
for col in ['ÜLKE / LİG', 'ÜLKE/LİG', 'LİG', 'LIG', 'Lig', 'Lig Adı']:
    if col in df_clean.columns:
        lig_kolonu = col
        break

if lig_kolonu:
    df_clean[lig_kolonu] = df_clean[lig_kolonu].astype(str).str.strip()
    tum_ligler = sorted(df_clean[lig_kolonu].dropna().unique().tolist())

    st.markdown("### 🏆 Lig Filtreleme")
    secilen_ligler = st.multiselect(
        "Analize dahil etmek istediğin ligleri seç (Boş bırakırsan hepsi taranır):",
        options=tum_ligler,
        default=tum_ligler
    )

    if secilen_ligler:
        df_analysis = df_clean[df_clean[lig_kolonu].isin(secilen_ligler)]
    else:
        df_analysis = df_clean
else:
    df_analysis = df_clean

st.markdown("---")

st.markdown("<p style='font-size: 12px; font-weight: bold; color: #38bdf8; margin-bottom: 4px;'>📌 ANALİZ EDİLEN MAÇ (Örn: Lyon)</p>", unsafe_allow_html=True)
mac_adi_input = st.text_input("Maç Adını Yazın", value="", placeholder="Örn: LYON veya MAN.UTD...")

st.markdown("<p style='font-size: 12px; font-weight: bold; color: #38bdf8; margin-bottom: 4px;'>🎯 MAÇ SONUCU (MS) ORANLARI</p>", unsafe_allow_html=True)
col1, col2, col3 = st.columns(3)
with col1:
    ms1_input = st.text_input("MS 1", value="1.67")
with col2:
    msx_input = st.text_input("MS X", value="3.03")
with col3:
    ms2_input = st.text_input("MS 2", value="3.91")

st.markdown("<p style='font-size: 12px; font-weight: bold; color: #38bdf8; margin: 6px 0 4px 0;'>⚡ İLK YARI (İY) ORANLARI (Boş bırakılabilir)</p>", unsafe_allow_html=True)
col4, col5, col6 = st.columns(3)
with col4:
    iy1_input = st.text_input("İY 1", value="")
with col5:
    iyx_input = st.text_input("İY X", value="")
with col6:
    iy2_input = st.text_input("İY 2", value="")

st.markdown("<p style='font-size: 12px; font-weight: bold; color: #38bdf8; margin: 6px 0 4px 0;'>🔥 İKİNCİ YARI (2Y) ORANLARI (Boş bırakılabilir)</p>", unsafe_allow_html=True)
col7, col8, col9 = st.columns(3)
with col7:
    y2_1_input = st.text_input("2Y 1", value="")
with col8:
    y2_x_input = st.text_input("2Y X", value="")
with col9:
    y2_2_input = st.text_input("2Y 2", value="")

st.markdown("<p style='font-size: 12px; font-weight: bold; color: #38bdf8; margin: 6px 0 4px 0;'>🏆 KARŞILIKLI GOL (KG VAR) & TOLERANS</p>", unsafe_allow_html=True)
col_kg, col_tol = st.columns(2)
with col_kg:
    kg_var_input = st.text_input("KG VAR", value="")
with col_tol:
    tolerans_input = st.text_input("Tolerans (±)", value="0.5")

liste_limiti = int(st.selectbox("🔢 Listelenecek Maç Sayısı", options=[20, 30, 50], index=0))
akilli_tolerans = st.checkbox("🤖 Akıllı Tolerans (AI)", value=True)
tumunu_goster = st.checkbox("📋 Bulunan tüm maçları listede göster (Sınır olmasın)", value=False)
btn_analiz = st.button("ANALİZ ET 🚀", use_container_width=True, type="primary")


def parse_optional_float(raw_str):
    s = raw_str.strip().replace(',', '.')
    if not s:
        return None
    return float(s)


if btn_analiz:
    try:
        tol_val = parse_optional_float(tolerans_input)
        if tol_val is None or tol_val < 0:
            st.error("Lütfen geçerli bir tolerans değeri girin (Örn: 0.5).")
            st.stop()

        field_map = {
            ms1_col: parse_optional_float(ms1_input),
            msx_col: parse_optional_float(msx_input),
            ms2_col: parse_optional_float(ms2_input),
            iy1_col: parse_optional_float(iy1_input),
            iyx_col: parse_optional_float(iyx_input),
            iy2_col: parse_optional_float(iy2_input),
            y2_1_col: parse_optional_float(y2_1_input),
            y2_x_col: parse_optional_float(y2_x_input),
            y2_2_col: parse_optional_float(y2_2_input),
            kg_var_col: parse_optional_float(kg_var_input),
        }
    except ValueError:
        st.error("Lütfen tüm oran ve tolerans değerlerini geçerli sayı olarak girin!")
        st.stop()

    df_calc = df_analysis.copy()
    sq_terms = []
    for col_name, val in field_map.items():
        if col_name and val is not None and col_name in df_calc.columns:
            seri = pd.to_numeric(df_calc[col_name], errors='coerce')
            if seri.notna().sum() > 0:
                sq_terms.append((seri - val) ** 2)

    df_calc['Mesafe'] = np.sqrt(sum(sq_terms)) if sq_terms else 0.0

    benzerler, aktif_tol, bulundu = excel_filtre_sirala(
        df_calc, field_map, tol_val, liste_limiti, tumunu_goster, akilli_tolerans
    )

    if not bulundu or benzerler.empty:
        st.session_state["last_analysis"] = {
            "benzerler": pd.DataFrame(),
            "info_msg": "",
            "warn_msg": "Maç Bulunamadı",
            "mac_adi": mac_adi_input.strip(),
        }
    else:
        mod_etiketi = "🤖 Akıllı Tolerans (Otomatik)" if akilli_tolerans else "🎯 Sabit Tolerans"
        if tumunu_goster:
            info_msg = f"{mod_etiketi} (±{aktif_tol}): {len(benzerler)} maç bulundu. Hepsi listeleniyor."
        else:
            info_msg = f"{mod_etiketi} (±{aktif_tol}): En fazla {liste_limiti} maç listeleniyor ({len(benzerler)} maç gösteriliyor)."

        st.session_state["last_analysis"] = {
            "benzerler": benzerler,
            "info_msg": info_msg,
            "warn_msg": "",
            "mac_adi": mac_adi_input.strip(),
        }


if "last_analysis" in st.session_state:
    res = st.session_state["last_analysis"]
    benzerler = res["benzerler"].copy()
    mac_adi_kayitli = res["mac_adi"]

    if res.get("warn_msg") == "Maç Bulunamadı":
        st.warning("Maç Bulunamadı")
    elif not benzerler.empty:
        if res.get("info_msg"):
            st.info(res["info_msg"])

        benzerler[['iy_e', 'iy_d']] = benzerler['İY SKOR'].apply(lambda x: pd.Series(skor_ayir(x)))
        benzerler[['ms_e', 'ms_d']] = benzerler['MS SKOR'].apply(lambda x: pd.Series(skor_ayir(x)))

        benzerler['iy_toplam'] = benzerler['iy_e'] + benzerler['iy_d']
        benzerler['ms_toplam'] = benzerler['ms_e'] + benzerler['ms_d']
        benzerler['kg_var'] = (benzerler['ms_e'] > 0) & (benzerler['ms_d'] > 0)

        iy_kg_var = (benzerler['iy_e'] > 0) & (benzerler['iy_d'] > 0)
        ikinci_yari_e = benzerler['ms_e'] - benzerler['iy_e']
        ikinci_yari_d = benzerler['ms_d'] - benzerler['iy_d']
        ikinci_yari_kg_var = (ikinci_yari_e > 0) & (ikinci_yari_d > 0)

        benzerler['her_iki_yari_kg_var'] = iy_kg_var & ikinci_yari_kg_var

        def get_ht_ft(row):
            ht = '1' if row['iy_e'] > row['iy_d'] else ('2' if row['iy_d'] > row['iy_e'] else 'X')
            ft = '1' if row['ms_e'] > row['ms_d'] else ('2' if row['ms_d'] > row['ms_e'] else 'X')
            return f"{ht}/{ft}"

        benzerler['HT/FT'] = benzerler.apply(get_ht_ft, axis=1)

        toplam_mac = len(benzerler)
        iy_05 = round((benzerler['iy_toplam'] >= 1).mean() * 100)
        iy_15 = round((benzerler['iy_toplam'] >= 2).mean() * 100)
        ms_25 = round((benzerler['ms_toplam'] >= 3).mean() * 100)
        ms_35 = round((benzerler['ms_toplam'] >= 4).mean() * 100)
        ms_6plus_pct = round((benzerler['ms_toplam'] >= 6).mean() * 100)
        her_iki_yari_kg_pct = round(benzerler['her_iki_yari_kg_var'].mean() * 100)
        kg_v = round(benzerler['kg_var'].mean() * 100)

        st.markdown(f"""
        <div style="display: flex; gap: 6px; margin-bottom: 4px;">
            <div class="stat-card" style="flex: 1; margin-bottom: 0;">
                <b>🟢 İY 0.5+</b> : %{iy_05} <span style="color:#9ca3af;">[60-90]</span><br>
                <b>🟢 İY 1.5+</b> : %{iy_15} <span style="color:#9ca3af;">[15-45]</span><br>
                <b>🔥 6+ GOL</b> : %{ms_6plus_pct} <span style="color:#f59e0b;">[SÜRPRİZ]</span><br>
                <b>🏆 KG VAR</b> : %{kg_v} <span style="color:#9ca3af;">[50-80]</span>
            </div>
            <div class="stat-card" style="flex: 1; margin-bottom: 0;">
                <b>🟢 MS 2.5+</b> : %{ms_25} <span style="color:#9ca3af;">[20-50]</span><br>
                <b>🟢 MS 3.5+</b> : %{ms_35} <span style="color:#9ca3af;">[5-35]</span><br>
                <b>⚡ İY/2Y KG</b> : %{her_iki_yari_kg_pct} <span style="color:#f59e0b;">[İKİ YARI]</span>
            </div>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("<p style='font-size: 11px; font-weight: bold; color: #38bdf8; margin: 0 0 2px 0;'>📊 SKOR TRENDLERİ (ÖZET)</p>", unsafe_allow_html=True)

        iy_counts = benzerler['İY SKOR'].value_counts().head(6)
        ms_counts = benzerler['MS SKOR'].value_counts().head(6)

        iy_lines = [f"🟢 <b>{sk}:</b> {c} (%{int((c/toplam_mac)*100)})" for sk, c in iy_counts.items()]
        ms_lines = [f"🟢 <b>{sk}:</b> {c} (%{int((c/toplam_mac)*100)})" for sk, c in ms_counts.items()]

        st.markdown(f"""
        <div style="display: flex; gap: 6px; margin-bottom: 6px;">
            <div style="flex: 1; background-color: #111827; border: 1px solid #1f2c47; padding: 6px 8px; border-radius: 6px; font-size: 10px; font-family: sans-serif; box-shadow: 0 2px 4px rgba(0,0,0,0.3);">
                <b style="color: #38bdf8;">⚽ İY SKOR</b><br>{"<br>".join(iy_lines)}
            </div>
            <div style="flex: 1; background-color: #111827; border: 1px solid #1f2c47; padding: 6px 8px; border-radius: 6px; font-size: 10px; font-family: sans-serif; box-shadow: 0 2px 4px rgba(0,0,0,0.3);">
                <b style="color: #38bdf8;">⚽ MS SKOR</b><br>{"<br>".join(ms_lines)}
            </div>
        </div>
        """, unsafe_allow_html=True)

        if mac_adi_kayitli:
            st.markdown(f"""
            <div style="background: linear-gradient(135deg, #0369a1 0%, #0f172a 100%); color: #38bdf8; padding: 8px 12px; border-radius: 6px; font-size: 13px; font-weight: bold; text-align: center; margin-bottom: 6px; border: 1px solid #38bdf8; box-shadow: 0 0 8px rgba(56, 189, 248, 0.4);">
                📌 ANALİZ EDİLEN MAÇ : {mac_adi_kayitli.upper()}
            </div>
            """, unsafe_allow_html=True)

        lines = []
        header_line = f"{'EV - DEPLASMAN':<22} | {'İY':<4} | {'MS':<4} | {'HT/FT'}"
        sep_line = "-" * 48

        lines.append(f"<span style='color:#00FF66;'><b>{header_line}</b></span>")
        lines.append(f"<span style='color:#00FF66;'>{sep_line}</span>")

        donus_sayisi = 0
        for _, row in benzerler.iterrows():
            ev = str(row.get('EV SAHİBİ', ''))[:10]
            dep = str(row.get('DEPLASMAN', ''))[:10]
            mac_adi = f"{ev}-{dep}".ljust(22)
            iy_s = str(row.get('İY SKOR', '')).ljust(4)
            ms_s = str(row.get('MS SKOR', '')).ljust(4)
            ht_ft = str(row.get('HT/FT', ''))
            ms_toplam = row['ms_toplam']

            is_donus = ht_ft in ['1/2', '2/1']
            is_1x = ht_ft == '1/X'
            is_2x = ht_ft == '2/X'
            is_6plus = ms_toplam >= 6

            if is_donus:
                donus_sayisi += 1
                ht_ft_disp = f"{ht_ft} 🔥"
            elif is_1x or is_2x:
                ht_ft_disp = f"{ht_ft} ⚡"
            else:
                ht_ft_disp = ht_ft

            line_str = f"{mac_adi} | {iy_s} | {ms_s} | {ht_ft_disp}"

            renk = "#00FF66"
            font_weight = "normal"
            if is_6plus:
                renk = "#FF3333"
                font_weight = "bold"
            elif is_donus:
                renk = "#FF8C00"
                font_weight = "bold"
            elif is_1x:
                renk = "#FFD700"
                font_weight = "bold"
            elif is_2x:
                renk = "#00BFFF"
                font_weight = "bold"

            lines.append(f"<span style='color:{renk}; font-weight:{font_weight};'>{line_str}</span>")

        terminal_box = f"""
        <div style="background-color: #000000; padding: 8px; border-radius: 6px; font-family: 'Courier New', monospace; font-size: 10.5px; line-height: 1.35; white-space: pre; overflow-x: auto; border: 1px solid #333;">
        {"<br>".join(lines)}
        </div>
        """
        st.markdown(terminal_box, unsafe_allow_html=True)

        donus_orani = round((donus_sayisi / toplam_mac) * 100) if toplam_mac > 0 else 0
        if donus_orani >= 8 or donus_sayisi >= 2:
            uyari_mesaji = f"🚨 KRİTİK ALARM : Bu Oran Havuzu %{donus_orani} Oranında ({donus_sayisi} Maç) Maç İçi Ters Köşe (1/2 veya 2/1) Potansiyeli Taşıyor!"
            st.markdown(f'<div class="neon-alert-danger">{uyari_mesaji}</div>', unsafe_allow_html=True)
        else:
            uyari_mesaji = "✅ PİYASA DENGELİ : Bu Liste İstikrarlı Seyrediyor (Ters köşe riski düşük)."
            st.markdown(f'<div class="neon-alert-success">{uyari_mesaji}</div>', unsafe_allow_html=True)

st.markdown("---")
st.markdown("<h3 style='color: #38bdf8; font-size: 16px;'>🔍 İki Takım Arasındaki Geçmiş Maçları Listele</h3>", unsafe_allow_html=True)
st.caption("Aramak istediğin iki takımın adını yaz ve aşağıdaki butona bas, geçmişteki TÜM sezonlarındaki maçlarını orijinal oranları ve skorlarıyla listelesin.")

col_srch1, col_srch2 = st.columns(2)
with col_srch1:
    takim_a = st.text_input("1. Takım", value="").strip().upper()
with col_srch2:
    takim_b = st.text_input("2. Takım", value="").strip().upper()

btn_takim_ara = st.button("🔍 GEÇMİŞ MAÇLARI LİSTELE", use_container_width=True)

if btn_takim_ara:
    if not takim_a or not takim_b:
        st.warning("⚠️ Lütfen her iki takımın adını da eksiksiz girin.")
    else:
        kosul_gecmis = (
            (df_all['EV SAHİBİ'].astype(str).str.upper().str.contains(takim_a, na=False) & df_all['DEPLASMAN'].astype(str).str.upper().str.contains(takim_b, na=False)) |
            (df_all['EV SAHİBİ'].astype(str).str.upper().str.contains(takim_b, na=False) & df_all['DEPLASMAN'].astype(str).str.upper().str.contains(takim_a, na=False))
        )
        bulunan_gecmis = df_all[kosul_gecmis]

        if not bulunan_gecmis.empty:
            st.success(f"🎉 Aralarındaki toplam {len(bulunan_gecmis)} adet geçmiş maç bulundu (Tüm Sezonlar):")
            for _, m in bulunan_gecmis.iterrows():
                sezon_bilgi = str(m.get('SEZON', ''))
                lig_kolonu_bul = None
                for col in ['ÜLKE / LİG', 'ÜLKE/LİG', 'LİG', 'LIG', 'Lig', 'Lig Adı']:
                    if col in df_all.columns:
                        lig_kolonu_bul = col
                        break
                lig_bilgi = str(m.get(lig_kolonu_bul, '')) if lig_kolonu_bul else ''

                ev_sahibi = str(m['EV SAHİBİ'])
                deplasman = str(m['DEPLASMAN'])

                ms1_oran = m.get('MS1', '-')
                msx_oran = m.get('MSX', '-')
                ms2_oran = m.get('MS2', '-')
                if pd.isna(ms1_oran) or str(ms1_oran).strip() == '':
                    ms1_oran = "-"
                if pd.isna(msx_oran) or str(msx_oran).strip() == '':
                    msx_oran = "-"
                if pd.isna(ms2_oran) or str(ms2_oran).strip() == '':
                    ms2_oran = "-"

                iy_skor_str = str(m.get('İY SKOR', '-'))
                ms_skor_str = str(m.get('MS SKOR', '-'))
                if iy_skor_str == 'nan' or not iy_skor_str.strip():
                    iy_skor_str = "0-0"
                if ms_skor_str == 'nan' or not ms_skor_str.strip():
                    ms_skor_str = "0-0"

                try:
                    iy_p = iy_skor_str.strip().split('-')
                    ms_p = ms_skor_str.strip().split('-')
                    iy_e, iy_d = int(iy_p[0]), int(iy_p[1])
                    ms_e, ms_d = int(ms_p[0]), int(ms_p[1])
                except Exception:
                    iy_e, iy_d, ms_e, ms_d = 0, 0, 0, 0

                ht_val = '1' if iy_e > iy_d else ('2' if iy_d > iy_e else 'X')
                ft_val = '1' if ms_e > ms_d else ('2' if ms_d > ms_e else 'X')
                ht_ft_str = f"{ht_val}/{ft_val}"
                ms_toplam_gol = ms_e + ms_d

                is_alev = False
                alev_etiketleri = []

                if ht_ft_str in ['1/2', '2/1']:
                    is_alev = True
                    alev_etiketleri.append(f"Ters Köşe ({ht_ft_str})")
                elif ht_ft_str == '1/X':
                    is_alev = True
                    alev_etiketleri.append("1/X Sürpriz")
                elif ht_ft_str == '2/X':
                    is_alev = True
                    alev_etiketleri.append("2/X Sürpriz")

                if ms_toplam_gol >= 6:
                    is_alev = True
                    alev_etiketleri.append(f"{ms_toplam_gol} Gol (6+)")

                alev_icon = " 🔥" if is_alev else ""
                etiket_yazi = f" — <span style='color:#f59e0b; font-weight:bold;'>{' | '.join(alev_etiketleri)}</span>" if is_alev else ""

                st.markdown(f"""
                <div style="background-color: #111827; border: 2px solid {'#f59e0b' if is_alev else '#1f2937'}; padding: 12px; border-radius: 8px; margin-bottom: 10px; font-size: 13px;">
                    <b style="color: #38bdf8; font-size: 13px;">🏆 Lig/Sezon: {lig_bilgi}</b> | <span style="color:#9ca3af;">{sezon_bilgi}</span><br>
                    <span style="color:#34d399; font-weight:bold; font-size:15px;">⚽ {ev_sahibi} vs {deplasman}</span>{alev_icon}{etiket_yazi}<br>
                    <span style="color:#f43f5e; font-weight:bold; font-size:12px;">Oranlar ➔ MS1: {ms1_oran} | MSX: {msx_oran} | MS2: {ms2_oran}</span><br>
                    <span style="color:#e2e8f0; font-weight:bold; font-size:12px;">Skorlar ➔ İlk Yarı (İY): {iy_skor_str} | Maç Sonu (MS): {ms_skor_str} (Toplam: {ms_toplam_gol} Gol)</span>
                </div>
                """, unsafe_allow_html=True)
        else:
            st.warning("⚠️ Bu iki takım arasında veritabanında eşleşen geçmiş maç bulunamadı. (Takım isimlerinin tam yazılışını kontrol edebilirsin)")

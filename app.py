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

# AI modunda sırayla denenecek MUTLAK tolerans adımları (Excel'deki C2 hücresi gibi: ±)
TOL_ADIMLARI = [0.05, 0.1, 0.2, 0.3, 0.5, 0.75, 1.0, 1.5, 2.0, 3.0]


# ----------------------------------------------------------------------------
# Yardımcı fonksiyonlar
# ----------------------------------------------------------------------------
def norm_col(col):
    s = str(col).replace('İ', 'I').replace('ı', 'I').upper()
    return re.sub(r'[^A-Z0-9]', '', s)


def find_odd_column(columns, patterns):
    """Önce TAM eşleşme arar (IY1 != IY1.5 UST), sonra 'içerir' eşleşmesine bakar."""
    cols = list(columns)
    for pat in patterns:
        for col in cols:
            if norm_col(col) == pat:
                return col
    for pat in patterns:
        rx = re.compile(re.escape(pat) + r'(?![0-9])')
        for col in cols:
            if rx.search(norm_col(col)):
                return col
    return None


def find_kg_var_column(columns):
    """Karşılıklı Gol (KG) bloğundaki VAR sütununu döndürür."""
    cols_list = list(columns)
    for col in cols_list:
        if norm_col(col) == 'KGVAR':
            return col

    for col in cols_list:
        norm = norm_col(col)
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


def to_num(s):
    """Virgüllü / metin oranları da sayıya çevirir. '-' ve boşlar NaN olur."""
    if s.dtype == object:
        s = s.astype(str).str.strip().str.replace(',', '.', regex=False)
    return pd.to_numeric(s, errors='coerce')


def load_data():
    try:
        try:
            df = pd.read_excel(EXCEL_PATH, engine='pyxlsb', header=1)
        except Exception:
            df = pd.read_excel(EXCEL_PATH, header=1)
        return df
    except Exception:
        return None


@st.cache_resource(show_spinner=False)
def load_prepared():
    """Veriyi bir kez yükler ve tüm ağır hesapları (skor ayrıştırma, HT/FT, öncelik) bir kez yapar."""
    df_all = load_data()
    if df_all is None:
        return None

    df = df_all.copy()
    cols = df.columns

    kolon = {
        'ms1': find_odd_column(cols, ['MS1']),
        'msx': find_odd_column(cols, ['MSX']),
        'ms2': find_odd_column(cols, ['MS2']),
        'iy1': find_odd_column(cols, ['IY1']),
        'iyx': find_odd_column(cols, ['IYX']),
        'iy2': find_odd_column(cols, ['IY2']),
        'y2_1': find_odd_column(cols, ['2Y1', '2IY1', 'IY21']),
        'y2_x': find_odd_column(cols, ['2YX', '2IYX', 'IY2X']),
        'y2_2': find_odd_column(cols, ['2Y2', '2IY2', 'IY22']),
        'kg_var': find_kg_var_column(cols),
    }

    # Oranlar: sayıya çevir, 0 / '-' / boş => NaN (oran yok demek)
    for c in set(v for v in kolon.values() if v):
        df[c] = to_num(df[c])
        df[c] = df[c].where(df[c] > 0)

    # Skorlar: sadece geçerli "a-b" formatındakileri tut
    for kaynak, on in [('İY SKOR', 'iy'), ('MS SKOR', 'ms')]:
        ex = df[kaynak].astype(str).str.extract(r'^\s*(\d+)\s*-\s*(\d+)\s*$')
        df[f'{on}_e'] = pd.to_numeric(ex[0], errors='coerce')
        df[f'{on}_d'] = pd.to_numeric(ex[1], errors='coerce')

    # ÖNEMLİ: Sadece SKORU olmayan satırları at. Oranı eksik olan satırları (ör. MS1 boş olan
    # ağır favori maçları) ATMIYORUZ; zaten kullanıcı o oranı girdiyse filtrede elenirler.
    df = df.dropna(subset=['iy_e', 'iy_d', 'ms_e', 'ms_d']).copy()
    for c in ['iy_e', 'iy_d', 'ms_e', 'ms_d']:
        df[c] = df[c].astype(int)

    df['iy_toplam'] = df['iy_e'] + df['iy_d']
    df['ms_toplam'] = df['ms_e'] + df['ms_d']
    df['kg_var'] = (df['ms_e'] > 0) & (df['ms_d'] > 0)

    iy_kg = (df['iy_e'] > 0) & (df['iy_d'] > 0)
    y2_e = df['ms_e'] - df['iy_e']
    y2_d = df['ms_d'] - df['iy_d']
    df['her_iki_yari_kg_var'] = iy_kg & (y2_e > 0) & (y2_d > 0)

    ht = np.where(df['iy_e'] > df['iy_d'], '1', np.where(df['iy_d'] > df['iy_e'], '2', 'X'))
    ft = np.where(df['ms_e'] > df['ms_d'], '1', np.where(df['ms_d'] > df['ms_e'], '2', 'X'))
    df['HT/FT'] = pd.Series(ht, index=df.index) + '/' + pd.Series(ft, index=df.index)

    # Sürpriz önceliği: 1/2 ve 2/1 => 2, 1/X ve 2/X => 1, diğerleri => 0
    df['oncelik_skoru'] = df['HT/FT'].map({'1/2': 2, '2/1': 2, '1/X': 1, '2/X': 1}).fillna(0).astype(int)

    lig_kolonu = None
    for col in ['ÜLKE / LİG', 'ÜLKE/LİG', 'LİG', 'LIG', 'Lig', 'Lig Adı']:
        if col in df.columns:
            lig_kolonu = col
            break
    if lig_kolonu:
        df[lig_kolonu] = df[lig_kolonu].astype(str).str.strip()

    return df_all, df, kolon, lig_kolonu


def benzer_maclari_bul(df, kriterler, limit, otomatik_mod, sabit_tol, tumunu_goster):
    """
    kriterler: [(sütun_adı, girilen_oran), ...]  (sadece dolu girilen oranlar)

    Mantık (Excel formülüyle aynı):
      - Her girilen oran için satırdaki değer girilen ± tolerans aralığında olmalı (VE).
      - Boş bırakılan oran filtreye girmez.
    Sıralama:
      1) Önce havuz = tolerans içindeki maçlar
      2) Havuzdan GERÇEK olarak en yakın N maç seçilir (göreceli mesafe ile)
      3) Seçilen N maç içinde sürprizler (1/2, 2/1, 1/X, 2/X) üste alınır
    """
    cols = [c for c, _ in kriterler]
    d = df[df[cols].notna().all(axis=1)].copy()
    if d.empty:
        return d, "", "⚠️ Girilen oranların hepsini içeren maç bulunamadı (bazı sütunlar boş olabilir)."

    farklar = pd.concat([(d[c] - v).abs() for c, v in kriterler], axis=1)
    d['MaxFark'] = farklar.max(axis=1)  # Excel'deki ± tolerans kontrolü için
    # Göreceli mesafe: 1.22'deki 0.05 sapma ile 17.15'teki 0.05 sapma aynı ağırlıkta sayılmaz
    d['Mesafe'] = np.sqrt(sum(((d[c] - v) / v) ** 2 for c, v in kriterler) / len(kriterler))

    if otomatik_mod:
        kullanilan = TOL_ADIMLARI[-1]
        for t in TOL_ADIMLARI:
            if (d['MaxFark'] <= t + 1e-9).sum() >= limit:
                kullanilan = t
                break
    else:
        kullanilan = sabit_tol

    havuz = d[d['MaxFark'] <= kullanilan + 1e-9]
    mod_adi = "🤖 AI Modu" if otomatik_mod else "🎯 Standart Mod"

    if not havuz.empty:
        secilen = havuz if tumunu_goster else havuz.nsmallest(limit, 'Mesafe')
        info = (f"{mod_adi}: tüm oranlar ±{kullanilan} içinde {len(havuz)} maç bulundu. "
                + ("Hepsi listeleniyor." if tumunu_goster else f"En yakın {len(secilen)} tanesi listeleniyor.")
                + " Sürprizler üstte.")
        warn = ""
    else:
        secilen = d.nsmallest(limit, 'Mesafe')
        info = ""
        warn = (f"⚠️ ±{kullanilan} aralığında hiç maç yok. Tolerans dışında, mesafe olarak en yakın "
                f"{len(secilen)} maç listeleniyor (sürpriz sırası sadece bu liste içinde uygulandı).")

    secilen = secilen.sort_values(by=['oncelik_skoru', 'Mesafe'], ascending=[False, True])
    return secilen, info, warn


# ----------------------------------------------------------------------------
# Arayüz
# ----------------------------------------------------------------------------
st.markdown("<h2 style='text-align: center; color: #38bdf8; font-size: 18px; margin-bottom: 8px;'>⚽ ORAN ANALİZ VE AKILLI PATTERN MOTORU</h2>", unsafe_allow_html=True)

with st.spinner("📊 Tüm veritabanı (geçmiş sezonlar dahil) yükleniyor..."):
    prepared = load_prepared()

if prepared is None:
    st.error("❌ Excel verisi yüklenemedi! Lütfen dosya yolunu kontrol edin.")
    st.stop()

df_all, df_clean, kolon, lig_kolonu = prepared

with st.expander("🛠 Veri kontrolü (algılanan sütunlar)"):
    st.write(f"Toplam satır: {len(df_all)} | Skoru geçerli satır: {len(df_clean)}")
    st.write({k: (str(v) if v else "❌ BULUNAMADI") for k, v in kolon.items()})
    st.caption("Burada ❌ görünen bir oran kutusuna değer girersen o oran filtreye katılmaz.")

if lig_kolonu:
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
    ms1_input = st.text_input("MS 1", value="")
with col2:
    msx_input = st.text_input("MS X", value="")
with col3:
    ms2_input = st.text_input("MS 2", value="")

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

st.markdown("<p style='font-size: 12px; font-weight: bold; color: #38bdf8; margin: 6px 0 4px 0;'>🏆 KARŞILIKLI GOL (KG VAR) ORANI (Boş bırakılabilir)</p>", unsafe_allow_html=True)
kg_var_input = st.text_input("KG VAR", value="")

liste_limiti = st.selectbox("🔢 Listelenecek Maç Sayısı", options=[20, 30, 50], index=0)
otomatik_mod = st.checkbox("🤖 Akıllı Tolerans (AI)", value=True)
tol_input = 0.5
if not otomatik_mod:
    tol_input = st.number_input("Tolerans (±) — Excel'deki C2 hücresi", min_value=0.01, max_value=5.0, value=0.5, step=0.05)
tumunu_goster = st.checkbox("📋 Bulunan tüm maçları listede göster (Sınır olmasın)", value=False)
btn_analiz = st.button("ANALİZ ET 🚀", use_container_width=True, type="primary")

if btn_analiz:
    def _f(txt):
        txt = txt.strip().replace(',', '.')
        return float(txt) if txt else 0.0

    try:
        girdiler = [
            ('ms1', 'MS1', _f(ms1_input)), ('msx', 'MSX', _f(msx_input)), ('ms2', 'MS2', _f(ms2_input)),
            ('iy1', 'İY1', _f(iy1_input)), ('iyx', 'İYX', _f(iyx_input)), ('iy2', 'İY2', _f(iy2_input)),
            ('y2_1', '2Y1', _f(y2_1_input)), ('y2_x', '2YX', _f(y2_x_input)), ('y2_2', '2Y2', _f(y2_2_input)),
            ('kg_var', 'KG VAR', _f(kg_var_input)),
        ]
    except ValueError:
        st.error("Lütfen tüm değerleri geçerli sayı olarak girin!")
        st.stop()

    kriterler = []
    yok_sayilan = []
    for key, label, v in girdiler:
        if v > 0:
            col = kolon.get(key)
            if col:
                kriterler.append((col, v))
            else:
                yok_sayilan.append(label)

    if not kriterler:
        st.session_state.pop("last_analysis", None)
        st.warning("Lütfen en az bir oran girin.")
    else:
        benzerler, info_msg, warn_msg = benzer_maclari_bul(
            df_analysis, kriterler, int(liste_limiti), otomatik_mod, float(tol_input), tumunu_goster
        )
        if yok_sayilan:
            warn_msg = (warn_msg + " " if warn_msg else "") + \
                f"⚠️ Şu oranlar için Excel'de sütun bulunamadı, filtreye katılmadı: {', '.join(yok_sayilan)}"

        st.session_state["last_analysis"] = {
            "benzerler": benzerler,
            "info_msg": info_msg,
            "warn_msg": warn_msg,
            "mac_adi": mac_adi_input.strip(),
        }


if "last_analysis" in st.session_state:
    res = st.session_state["last_analysis"]
    benzerler = res["benzerler"].copy()
    mac_adi_kayitli = res["mac_adi"]

    if res.get("info_msg"):
        st.info(res["info_msg"])
    if res.get("warn_msg"):
        st.warning(res["warn_msg"])

if "last_analysis" in st.session_state and not st.session_state["last_analysis"]["benzerler"].empty:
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

    st.markdown("<p style='font-size: 11px; font-weight: bold; color: #38bdf8; margin: 0 0 2px 0;'>📊 SKOR TRENDLERİ (ÖZET - STANDART/AI MODU)</p>", unsafe_allow_html=True)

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
        uyari_mesaji = "✅ PİYASA DENGELİ : Oran Havuzu İstikrarlı Seyrediyor (Ters köşe riski düşük)."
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
        ev_up = df_all['EV SAHİBİ'].astype(str).str.upper()
        dep_up = df_all['DEPLASMAN'].astype(str).str.upper()
        kosul_gecmis = (
            (ev_up.str.contains(takim_a, na=False, regex=False) & dep_up.str.contains(takim_b, na=False, regex=False)) |
            (ev_up.str.contains(takim_b, na=False, regex=False) & dep_up.str.contains(takim_a, na=False, regex=False))
        )
        bulunan_gecmis = df_all[kosul_gecmis]

        if not bulunan_gecmis.empty:
            st.success(f"🎉 Aralarındaki toplam {len(bulunan_gecmis)} adet geçmiş maç bulundu (Tüm Sezonlar):")
            lig_kolonu_bul = None
            for col in ['ÜLKE / LİG', 'ÜLKE/LİG', 'LİG', 'LIG', 'Lig', 'Lig Adı']:
                if col in df_all.columns:
                    lig_kolonu_bul = col
                    break

            for _, m in bulunan_gecmis.iterrows():
                sezon_bilgi = str(m.get('SEZON', m.get('HAFTA', '')))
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

                iy_e, iy_d = skor_ayir(iy_skor_str)
                ms_e, ms_d = skor_ayir(ms_skor_str)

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

import os
import unicodedata
import streamlit as st
import pandas as pd
import numpy as np

st.set_page_config(page_title="Oran Analiz Pro AI", page_icon="⚽", layout="centered")

st.markdown("""
    <style>
    .stApp { background-color: #0b0f19; color: #e2e8f0; }
    .stat-card { background-color: #111827; border: 1px solid #1f2937; border-radius: 8px; padding: 8px 10px; margin-bottom: 6px; font-family: sans-serif; font-size: 11px; box-shadow: 0 2px 4px rgba(0,0,0,0.3); }
    .neon-alert-danger {
        background: linear-gradient(135deg, #500 0%, #200 100%);
        color: #ffdd57; padding: 9px; border-radius: 8px; font-size: 11px; font-weight: bold;
        text-align: center; margin-top: 6px; border: 2px solid #ff3333; box-shadow: 0 0 10px rgba(255, 51, 51, 0.5);
    }
    .neon-alert-success {
        background: linear-gradient(135deg, #064e3b 0%, #022c22 100%);
        color: #34d399; padding: 9px; border-radius: 8px; font-size: 11px; font-weight: bold;
        text-align: center; margin-top: 6px; border: 2px solid #10b981; box-shadow: 0 0 10px rgba(16, 185, 129, 0.4);
    }
    .pool-box { background-color: #111827; border: 1px solid #f59e0b; border-radius: 8px; padding: 8px 10px; margin: 6px 0; font-family: sans-serif; font-size: 12px; }
    </style>
""", unsafe_allow_html=True)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(BASE_DIR, "ORAN ANALİZ TABLOSU.xlsb")

# Excel'deki sütun başlıkları (veri sayfası, 2. satır) -> iç anahtar
KOLON_ADLARI = {
    'ms1': 'MS1', 'msx': 'MSX', 'ms2': 'MS2',
    'cs1x': '1X', 'cs12': '1-2', 'csx2': 'X-2',
    'iy1': 'İY1', 'iyx': 'İYX', 'iy2': 'İY2',
    'y2_1': '2Y1', 'y2_x': '2YX', 'y2_2': '2Y2',
    'iy05u': 'İY 0.5ÜST', 'iy05a': 'İY 0.5ALT',
    'iy15u': 'İY 1.5ÜST', 'iy15a': 'İY 1.5ALT',
    'iy_kg': 'İLK YARI KG GOL VAR',
    'kg_var': 'KARŞILIKLI GOL VAR',
}
ETIKET = {
    'ms1': 'MS1', 'msx': 'MSX', 'ms2': 'MS2', 'cs1x': '1X', 'cs12': '1-2', 'csx2': 'X-2',
    'iy1': 'İY1', 'iyx': 'İYX', 'iy2': 'İY2', 'y2_1': '2Y1', 'y2_x': '2YX', 'y2_2': '2Y2',
    'iy05u': 'İY 0.5 Üst', 'iy05a': 'İY 0.5 Alt', 'iy15u': 'İY 1.5 Üst', 'iy15a': 'İY 1.5 Alt',
    'iy_kg': 'İY KG Var', 'kg_var': 'KG Var',
}
GENISLETME_ADIMLARI = [0.75, 1.0, 1.5, 2.0, 3.0]   # havuz çok küçükse (AI)
DARALTMA_ADIMLARI = [0.4, 0.3, 0.2, 0.15, 0.1, 0.05]  # havuz çok büyükse (AI)
HAVUZ_UST = 300            # AI modu: havuz bundan büyükse tolerans daraltılır
ADAY_CARPANI = 3           # sürprizler, havuzdaki en yakın (limit x 3) maç içinden seçilir
TUMUNU_GOSTER_SINIR = 300  # "hepsini göster" açıkken ekranda en fazla bu kadar satır


def skor_ayir(s):
    try:
        p = str(s).strip().split('-')
        return int(p[0]), int(p[1])
    except Exception:
        return 0, 0


def to_num(s):
    """'3,70' / '1.12' / '-' gibi karışık değerleri sayıya çevirir. '-' ve boşlar NaN, 0 ve altı NaN."""
    if s.dtype == object:
        s = s.astype(str).str.strip().str.replace(',', '.', regex=False)
    s = pd.to_numeric(s, errors='coerce')
    return s.where(s > 0)


def load_data():
    """veri sayfası: 1. satır grup başlığı, 2. satır sütun adı, 3. satırdan itibaren veri."""
    try:
        try:
            raw = pd.read_excel(EXCEL_PATH, engine='pyxlsb', header=None)
        except Exception:
            raw = pd.read_excel(EXCEL_PATH, header=None)
    except Exception:
        return None

    grp = raw.iloc[0].ffill().astype(str).str.strip()
    isimler = raw.iloc[1].astype(str).str.strip()
    cols = []
    for g, n in zip(grp, isimler):
        # VAR / YOK / EVET birden çok blokta tekrar ediyor: grup adıyla ayırt et
        ad = f"{g} {n}" if n in ('VAR', 'YOK', 'EVET') else n
        cols.append(unicodedata.normalize('NFC', ad))
    df = raw.iloc[2:].copy()
    df.columns = cols
    return df.reset_index(drop=True)


@st.cache_resource(show_spinner=False)
def load_prepared():
    df_all = load_data()
    if df_all is None:
        return None

    df = df_all.copy()
    kolon = {k: (v if v in df.columns else None) for k, v in KOLON_ADLARI.items()}
    for c in set(v for v in kolon.values() if v):
        df[c] = to_num(df[c])

    for kaynak, on in [('İY SKOR', 'iy'), ('MS SKOR', 'ms')]:
        ex = df[kaynak].astype(str).str.extract(r'^\s*(\d+)\s*-\s*(\d+)\s*$')
        df[f'{on}_e'] = pd.to_numeric(ex[0], errors='coerce')
        df[f'{on}_d'] = pd.to_numeric(ex[1], errors='coerce')

    # Sadece skoru olmayan satırlar atılır; oranı eksik satırlar atılmaz.
    df = df.dropna(subset=['iy_e', 'iy_d', 'ms_e', 'ms_d']).copy()
    for c in ['iy_e', 'iy_d', 'ms_e', 'ms_d']:
        df[c] = df[c].astype(int)

    df['iy_toplam'] = df['iy_e'] + df['iy_d']
    df['ms_toplam'] = df['ms_e'] + df['ms_d']
    df['kg_var'] = (df['ms_e'] > 0) & (df['ms_d'] > 0)
    iy_kg = (df['iy_e'] > 0) & (df['iy_d'] > 0)
    df['her_iki_yari_kg_var'] = iy_kg & ((df['ms_e'] - df['iy_e']) > 0) & ((df['ms_d'] - df['iy_d']) > 0)

    ht = np.where(df['iy_e'] > df['iy_d'], '1', np.where(df['iy_d'] > df['iy_e'], '2', 'X'))
    ft = np.where(df['ms_e'] > df['ms_d'], '1', np.where(df['ms_d'] > df['ms_e'], '2', 'X'))
    df['HT/FT'] = pd.Series(ht, index=df.index) + '/' + pd.Series(ft, index=df.index)
    # Sürpriz önceliği: 1/2 ve 2/1 => 2, 1/X ve 2/X => 1, diğerleri => 0
    df['oncelik_skoru'] = df['HT/FT'].map({'1/2': 2, '2/1': 2, '1/X': 1, '2/X': 1}).fillna(0).astype(int)

    lig_kolonu = 'ÜLKE / LİG' if 'ÜLKE / LİG' in df.columns else None
    if lig_kolonu:
        df[lig_kolonu] = df[lig_kolonu].astype(str).str.strip()

    baz_donus = round(float((df['oncelik_skoru'] == 2).mean() * 100), 1)
    return df_all, df, kolon, lig_kolonu, baz_donus


def benzer_maclari_bul(df, kriterler, limit, otomatik_mod, tol, tumunu_goster):
    """
    Excel mantığı: girilen her oran için satırdaki değer girilen ± tolerans içinde olmalı (VE).
    Boş bırakılan oran filtreye girmez. Havuz = bu şartı sağlayan TÜM maçlar.
    Liste: havuzdaki en yakın maçlar içinden sürprizler en üstte, ardından en yakın normal maçlar.
    İstatistikler listeye değil HAVUZUN TAMAMINA göre hesaplanır.
    """
    cols = [c for c, _ in kriterler]
    d = df[df[cols].notna().all(axis=1)].copy()
    if d.empty:
        return None, None, "", "⚠️ Girilen oranların hepsi aynı anda dolu olan maç bulunamadı."

    d['MaxFark'] = pd.concat([(d[c] - v).abs() for c, v in kriterler], axis=1).max(axis=1)
    d['Mesafe'] = np.sqrt(sum(((d[c] - v) / v) ** 2 for c, v in kriterler) / len(kriterler))

    def say(t):
        return int((d['MaxFark'] <= t + 1e-9).sum())

    kullanilan = tol
    if otomatik_mod:
        n = say(tol)
        if n < limit:      # havuz çok küçük: genişlet
            for t in GENISLETME_ADIMLARI:
                if t > tol:
                    kullanilan = t
                    if say(t) >= limit:
                        break
        elif n > HAVUZ_UST:  # havuz çok büyük: daralt (ama limit'in altına inme)
            for t in DARALTMA_ADIMLARI:
                if t < tol:
                    if say(t) < limit:
                        break
                    kullanilan = t
                    if say(t) <= HAVUZ_UST:
                        break

    havuz = d[d['MaxFark'] <= kullanilan + 1e-9]
    warn = ""
    if havuz.empty:
        havuz = d.nsmallest(limit, 'Mesafe')
        warn = (f"⚠️ ±{kullanilan} aralığında hiç maç yok. Aralık dışında, mesafe olarak en yakın "
                f"{len(havuz)} maç havuz olarak alındı.")

    if tumunu_goster:
        aday = havuz
    else:
        aday = havuz.nsmallest(limit * ADAY_CARPANI, 'Mesafe')  # havuzdaki en yakın maçlar

    sup = aday[aday['oncelik_skoru'] > 0].sort_values(['oncelik_skoru', 'Mesafe'], ascending=[False, True])
    norm = aday[aday['oncelik_skoru'] == 0].sort_values('Mesafe')

    if tumunu_goster:
        liste = pd.concat([sup, norm]).head(TUMUNU_GOSTER_SINIR)
    else:
        sup_goster = sup.head(limit)
        liste = pd.concat([sup_goster, norm.head(max(0, limit - len(sup_goster)))])

    mod = "🤖 AI" if otomatik_mod else "🎯 Standart"
    if kullanilan > tol:
        genis = " (havuz küçük olduğu için tolerans genişletildi)"
    elif kullanilan < tol:
        genis = " (havuz çok büyük olduğu için tolerans daraltıldı)"
    else:
        genis = ""
    kapsam = "havuzun tamamı" if tumunu_goster else f"havuzdaki en yakın {len(aday)} maç"
    info = (f"{mod}: tüm oranlar ±{kullanilan} içinde{genis}. Havuz: {len(havuz)} maç. "
            f"Liste: {kapsam} içinden, sürprizler üstte.")

    gerekli = ['İY SKOR', 'MS SKOR', 'iy_toplam', 'ms_toplam', 'kg_var', 'her_iki_yari_kg_var',
               'HT/FT', 'oncelik_skoru']
    havuz_ozet = havuz[gerekli].copy()
    liste_ozet = liste[gerekli + ['EV SAHİBİ', 'DEPLASMAN', 'Mesafe']].copy()
    return havuz_ozet, liste_ozet, info, warn


# ----------------------------------------------------------------------------
# Arayüz
# ----------------------------------------------------------------------------
st.markdown("<h2 style='text-align: center; color: #38bdf8; font-size: 18px; margin-bottom: 8px;'>⚽ ORAN ANALİZ VE AKILLI PATTERN MOTORU</h2>", unsafe_allow_html=True)

with st.spinner("📊 Tüm veritabanı (geçmiş sezonlar dahil) yükleniyor..."):
    prepared = load_prepared()

if prepared is None:
    st.error("❌ Excel verisi yüklenemedi! Lütfen dosya yolunu kontrol edin.")
    st.stop()

df_all, df_clean, kolon, lig_kolonu, baz_donus = prepared

with st.expander("🛠 Veri kontrolü"):
    st.write(f"Toplam satır: {len(df_all)} | Skoru geçerli satır: {len(df_clean)}")
    st.write({ETIKET[k]: (v if v else "❌ BULUNAMADI") for k, v in kolon.items()})
    st.caption("Bir oran için ❌ görünüyorsa o kutuya değer girsen de filtreye katılmaz.")

df_analysis = df_clean
if lig_kolonu:
    tum_ligler = sorted(df_clean[lig_kolonu].dropna().unique().tolist())
    st.markdown("### 🏆 Lig Filtreleme")
    secilen_ligler = st.multiselect("Sadece seçtiğin ligler taransın (boş bırakırsan TÜM ligler taranır):",
                                    options=tum_ligler, default=[])
    if secilen_ligler:
        df_analysis = df_clean[df_clean[lig_kolonu].isin(secilen_ligler)]

st.markdown("---")


def baslik(txt, ust=False):
    st.markdown(f"<p style='font-size: 12px; font-weight: bold; color: #38bdf8; margin: {'6px' if ust else '0'} 0 4px 0;'>{txt}</p>", unsafe_allow_html=True)


def oran_kutulari(anahtarlar):
    kolonlar = st.columns(len(anahtarlar))
    for c, k in zip(kolonlar, anahtarlar):
        with c:
            st.text_input(ETIKET[k], value="", key=f"in_{k}")


baslik("📌 ANALİZ EDİLEN MAÇ (Örn: Boluspor - İstanbulspor)")
mac_adi_input = st.text_input("Maç Adını Yazın", value="", placeholder="Örn: LYON veya MAN.UTD...")

baslik("🎯 MAÇ SONUCU (MS) ORANLARI")
oran_kutulari(['ms1', 'msx', 'ms2'])
baslik("⚡ İLK YARI (İY) ORANLARI (Boş bırakılabilir)", True)
oran_kutulari(['iy1', 'iyx', 'iy2'])
baslik("🔥 İKİNCİ YARI (2Y) ORANLARI (Boş bırakılabilir)", True)
oran_kutulari(['y2_1', 'y2_x', 'y2_2'])
baslik("🏆 KARŞILIKLI GOL (Boş bırakılabilir)", True)
oran_kutulari(['kg_var'])

with st.expander("➕ Gelişmiş oranlar (Çifte Şans, İY Alt/Üst, İY KG) — Excel'deki diğer kutular"):
    baslik("ÇİFTE ŞANS")
    oran_kutulari(['cs1x', 'cs12', 'csx2'])
    baslik("İLK YARI ALT / ÜST", True)
    oran_kutulari(['iy05u', 'iy05a'])
    oran_kutulari(['iy15u', 'iy15a'])
    baslik("İLK YARI KG", True)
    oran_kutulari(['iy_kg'])

tol_input = st.number_input("📏 Tolerans (±) — Excel'deki C2 hücresi", min_value=0.01, max_value=5.0, value=0.5, step=0.05)
liste_limiti = st.selectbox("🔢 Listelenecek Maç Sayısı", options=[20, 30, 50, 100], index=0)
otomatik_mod = st.checkbox("🤖 Akıllı Tolerans (AI) — havuz çok küçükse toleransı otomatik genişlet", value=True)
tumunu_goster = st.checkbox("📋 Havuzdaki tüm maçları listele (sürprizler üstte, en fazla 300 satır)", value=False)
btn_analiz = st.button("ANALİZ ET 🚀", use_container_width=True, type="primary")

if btn_analiz:
    try:
        girdiler = {}
        for k in KOLON_ADLARI:
            txt = str(st.session_state.get(f"in_{k}", "")).strip().replace(',', '.')
            girdiler[k] = float(txt) if txt else 0.0
    except ValueError:
        st.error("Lütfen tüm değerleri geçerli sayı olarak girin!")
        st.stop()

    kriterler, yok_sayilan = [], []
    for k, v in girdiler.items():
        if v > 0:
            if kolon.get(k):
                kriterler.append((kolon[k], v))
            else:
                yok_sayilan.append(ETIKET[k])

    if not kriterler:
        st.session_state.pop("last_analysis", None)
        st.warning("Lütfen en az bir oran girin.")
    else:
        havuz, liste, info_msg, warn_msg = benzer_maclari_bul(
            df_analysis, kriterler, int(liste_limiti), otomatik_mod, float(tol_input), tumunu_goster)
        if yok_sayilan:
            warn_msg = (warn_msg + " " if warn_msg else "") + \
                f"⚠️ Excel'de sütunu bulunamadığı için filtreye katılmayan oranlar: {', '.join(yok_sayilan)}"
        if havuz is None:
            st.session_state.pop("last_analysis", None)
            st.warning(warn_msg)
        else:
            st.session_state["last_analysis"] = {
                "havuz": havuz, "liste": liste, "info_msg": info_msg, "warn_msg": warn_msg,
                "mac_adi": mac_adi_input.strip(), "limit": int(liste_limiti),
            }

if "last_analysis" in st.session_state:
    res = st.session_state["last_analysis"]
    havuz, liste = res["havuz"], res["liste"]
    toplam_mac = len(havuz)

    st.info(res["info_msg"])
    if res.get("warn_msg"):
        st.warning(res["warn_msg"])

    donus_sayisi = int(havuz['HT/FT'].isin(['1/2', '2/1']).sum())
    yarim_sayisi = int(havuz['HT/FT'].isin(['1/X', '2/X']).sum())
    donus_orani = round(donus_sayisi / toplam_mac * 100, 1)
    yarim_orani = round(yarim_sayisi / toplam_mac * 100, 1)

    st.markdown(f"""
    <div class="pool-box">
        📦 <b>Havuz: {toplam_mac} maç</b> &nbsp;|&nbsp;
        🔥 <b>Ters köşe (1/2, 2/1): {donus_sayisi}</b> (%{donus_orani}) &nbsp;|&nbsp;
        ⚡ <b>1/X, 2/X: {yarim_sayisi}</b> (%{yarim_orani})<br>
        <span style="color:#9ca3af;">Tüm veritabanında ters köşe ortalaması: %{baz_donus} &nbsp;|&nbsp; Aşağıdaki listede sürprizler en üstte.</span>
    </div>
    """, unsafe_allow_html=True)

    iy_05 = round((havuz['iy_toplam'] >= 1).mean() * 100)
    iy_15 = round((havuz['iy_toplam'] >= 2).mean() * 100)
    ms_25 = round((havuz['ms_toplam'] >= 3).mean() * 100)
    ms_35 = round((havuz['ms_toplam'] >= 4).mean() * 100)
    ms_6plus_pct = round((havuz['ms_toplam'] >= 6).mean() * 100)
    her_iki_yari_kg_pct = round(havuz['her_iki_yari_kg_var'].mean() * 100)
    kg_v = round(havuz['kg_var'].mean() * 100)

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

    st.markdown("<p style='font-size: 11px; font-weight: bold; color: #38bdf8; margin: 0 0 2px 0;'>📊 SKOR TRENDLERİ (HAVUZUN TAMAMI)</p>", unsafe_allow_html=True)
    iy_lines = [f"🟢 <b>{sk}:</b> {c} (%{int(c / toplam_mac * 100)})" for sk, c in havuz['İY SKOR'].value_counts().head(6).items()]
    ms_lines = [f"🟢 <b>{sk}:</b> {c} (%{int(c / toplam_mac * 100)})" for sk, c in havuz['MS SKOR'].value_counts().head(6).items()]
    st.markdown(f"""
    <div style="display: flex; gap: 6px; margin-bottom: 6px;">
        <div style="flex: 1; background-color: #111827; border: 1px solid #1f2c47; padding: 6px 8px; border-radius: 6px; font-size: 10px; font-family: sans-serif;">
            <b style="color: #38bdf8;">⚽ İY SKOR</b><br>{"<br>".join(iy_lines)}
        </div>
        <div style="flex: 1; background-color: #111827; border: 1px solid #1f2c47; padding: 6px 8px; border-radius: 6px; font-size: 10px; font-family: sans-serif;">
            <b style="color: #38bdf8;">⚽ MS SKOR</b><br>{"<br>".join(ms_lines)}
        </div>
    </div>
    """, unsafe_allow_html=True)

    if res["mac_adi"]:
        st.markdown(f"""
        <div style="background: linear-gradient(135deg, #0369a1 0%, #0f172a 100%); color: #38bdf8; padding: 8px 12px; border-radius: 6px; font-size: 13px; font-weight: bold; text-align: center; margin-bottom: 6px; border: 1px solid #38bdf8;">
            📌 ANALİZ EDİLEN MAÇ : {res["mac_adi"].upper()}
        </div>
        """, unsafe_allow_html=True)

    lines = []
    header_line = f"{'EV - DEPLASMAN':<22} | {'İY':<4} | {'MS':<4} | {'HT/FT'}"
    lines.append(f"<span style='color:#00FF66;'><b>{header_line}</b></span>")
    lines.append(f"<span style='color:#00FF66;'>{'-' * 48}</span>")

    for _, row in liste.iterrows():
        ev = str(row['EV SAHİBİ'])[:10]
        dep = str(row['DEPLASMAN'])[:10]
        mac_adi = f"{ev}-{dep}".ljust(22)
        iy_s = str(row['İY SKOR']).ljust(4)
        ms_s = str(row['MS SKOR']).ljust(4)
        ht_ft = row['HT/FT']

        is_donus = ht_ft in ['1/2', '2/1']
        is_1x = ht_ft == '1/X'
        is_2x = ht_ft == '2/X'
        is_6plus = row['ms_toplam'] >= 6

        ht_ft_disp = f"{ht_ft} 🔥" if is_donus else (f"{ht_ft} ⚡" if (is_1x or is_2x) else ht_ft)
        line_str = f"{mac_adi} | {iy_s} | {ms_s} | {ht_ft_disp}"

        renk, font_weight = "#00FF66", "normal"
        if is_6plus:
            renk, font_weight = "#FF3333", "bold"
        elif is_donus:
            renk, font_weight = "#FF8C00", "bold"
        elif is_1x:
            renk, font_weight = "#FFD700", "bold"
        elif is_2x:
            renk, font_weight = "#00BFFF", "bold"
        lines.append(f"<span style='color:{renk}; font-weight:{font_weight};'>{line_str}</span>")

    st.markdown(f"""
    <div style="background-color: #000000; padding: 8px; border-radius: 6px; font-family: 'Courier New', monospace; font-size: 10.5px; line-height: 1.35; white-space: pre; overflow-x: auto; border: 1px solid #333;">
    {"<br>".join(lines)}
    </div>
    """, unsafe_allow_html=True)

    if donus_sayisi >= 2 and donus_orani >= baz_donus * 1.5:
        msg = f"🚨 KRİTİK ALARM : Havuzun %{donus_orani}'i ({donus_sayisi} maç) ters köşe (1/2 veya 2/1) bitmiş. Genel ortalama %{baz_donus}."
        st.markdown(f'<div class="neon-alert-danger">{msg}</div>', unsafe_allow_html=True)
    else:
        msg = f"✅ PİYASA DENGELİ : Havuzda ters köşe oranı %{donus_orani} (genel ortalama %{baz_donus})."
        st.markdown(f'<div class="neon-alert-success">{msg}</div>', unsafe_allow_html=True)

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
        kosul = (
            (ev_up.str.contains(takim_a, na=False, regex=False) & dep_up.str.contains(takim_b, na=False, regex=False)) |
            (ev_up.str.contains(takim_b, na=False, regex=False) & dep_up.str.contains(takim_a, na=False, regex=False))
        )
        bulunan = df_all[kosul]

        if not bulunan.empty:
            st.success(f"🎉 Aralarındaki toplam {len(bulunan)} adet geçmiş maç bulundu (Tüm Sezonlar):")
            for _, m in bulunan.iterrows():
                sezon_bilgi = str(m.get('SEZON', ''))
                lig_bilgi = str(m.get('ÜLKE / LİG', ''))
                ev_sahibi, deplasman = str(m['EV SAHİBİ']), str(m['DEPLASMAN'])

                def oran_goster(v):
                    return "-" if (pd.isna(v) or str(v).strip() == '') else v

                ms1_oran, msx_oran, ms2_oran = (oran_goster(m.get(c, '-')) for c in ['MS1', 'MSX', 'MS2'])

                iy_skor_str = str(m.get('İY SKOR', '-'))
                ms_skor_str = str(m.get('MS SKOR', '-'))
                iy_e, iy_d = skor_ayir(iy_skor_str)
                ms_e, ms_d = skor_ayir(ms_skor_str)
                ht_val = '1' if iy_e > iy_d else ('2' if iy_d > iy_e else 'X')
                ft_val = '1' if ms_e > ms_d else ('2' if ms_d > ms_e else 'X')
                ht_ft_str = f"{ht_val}/{ft_val}"
                ms_toplam_gol = ms_e + ms_d

                alev_etiketleri = []
                if ht_ft_str in ['1/2', '2/1']:
                    alev_etiketleri.append(f"Ters Köşe ({ht_ft_str})")
                elif ht_ft_str in ['1/X', '2/X']:
                    alev_etiketleri.append(f"{ht_ft_str} Sürpriz")
                if ms_toplam_gol >= 6:
                    alev_etiketleri.append(f"{ms_toplam_gol} Gol (6+)")
                is_alev = bool(alev_etiketleri)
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

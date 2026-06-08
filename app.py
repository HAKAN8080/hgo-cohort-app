import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
from io import BytesIO
from datetime import datetime, timedelta
import cohort

st.set_page_config(
    page_title="HGO Kohort Analizi",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── CSS ──────────────────────────────────────────────────────────
st.markdown("""
<style>
[data-testid="stMetricValue"] { font-size: 2rem; font-weight: 700; }
.kpi-red   { color: #C0392B; }
.kpi-green { color: #1E8449; }
.section-header {
    background: #1A2B4A; color: white; padding: 8px 14px;
    border-radius: 6px; font-weight: 700; margin: 16px 0 8px 0;
}
</style>
""", unsafe_allow_html=True)

# ── SIDEBAR ──────────────────────────────────────────────────────
with st.sidebar:
    st.image("https://via.placeholder.com/200x50/1A2B4A/D4AF37?text=HGO+Analiz", width=200)
    st.markdown("---")
    st.header("⚙️ Ayarlar")

    uploaded = st.file_uploader(
        "📂 Excel Dosyası Yükle",
        type=["xlsx"],
        help="Beklenen format: Her sekme bir metrik. İlk sütun mağaza adı, sonrası günlük tarih sütunları.",
    )

    st.markdown("---")
    st.subheader("📅 Dönem Tanımları")

    col1, col2 = st.columns(2)
    with col1:
        atama_start = st.date_input("Atama Başlangıç", value=datetime(2026, 4, 1))
        placebo_start = st.date_input("Placebo Başlangıç", value=datetime(2026, 4, 15))
        takip_start = st.date_input("Takip Başlangıç", value=datetime(2026, 4, 29))
    with col2:
        atama_end = st.date_input("Atama Bitiş", value=datetime(2026, 4, 14))
        placebo_end = st.date_input("Placebo Bitiş", value=datetime(2026, 4, 28))
        takip_end = st.date_input("Takip Bitiş", value=datetime(2026, 5, 21))

    st.markdown("---")

    # ── KOHORT EŞİKLERİ ──
    st.subheader("🎯 Kohort Eşikleri")
    with st.expander("ℹ️ Kohort nedir, nasıl ayarlanır?", expanded=False):
        st.markdown("""
**Kohort**, mağazaları atama dönemindeki HGO'ya göre 4 gruba ayırır:

| Grup | Anlam |
|------|-------|
| **A** | En iyi — kontrol grubu (≥ Hedef HGO) |
| **B** | İyi ama hedef altı |
| **C** | Orta risk |
| **D** | Kritik — en kötü mağazalar |

**D üst sınırı:** Bu değerin ALTINDA kalan mağazalar D grubuna girer.
Örnek: %90 seçersen → HGO < %90 olan mağazalar D grubu.

**C üst sınırı:** D ile C arasındaki band. Örnek: %90–%95 arası C grubu.

**B üst sınırı:** C ile B arasındaki band. Bu değerin üzeri A grubu.

**Min Rotalanan:** Çok az sipariş gelen mağazalar analize dahil edilmez — küçük hacimlerde HGO çok oynak olur.
        """)

    hgo_target = st.slider("Hedef HGO (%)", 90, 100, 98,
        help="Şirketin HGO hedefi. A grubu bu değerin üzerindeki mağazaları kapsar.") / 100
    kohort_d = st.slider("D grubu (Kritik) — HGO üst sınırı (%)", 70, 95, 90,
        help="D = En kötü mağazalar. Bu değerin ALTINDA kalan mağazalar D grubuna girer. Örnek: %90 seçersen HGO < %90 olan mağazalar D (Kritik) grubu olur.") / 100
    kohort_c = st.slider("C grubu (Orta risk) — HGO üst sınırı (%)", 90, 97, 95,
        help="C = Orta riskli mağazalar. D eşiği ile bu değer arasındaki mağazalar C grubuna girer. Örnek: HGO %90–%95 arası.") / 100
    kohort_b = st.slider("B grubu (İyi) — HGO üst sınırı (%)", 95, 99, 98,
        help="B = Hedef altında ama iyi mağazalar. Bu değerin üzeri A (en iyi) grubu. Bu değerin altı B grubu.") / 100
    min_routed = st.number_input("Min Rotalanan (atama dönemi)", value=50, step=10,
        help="Atama döneminde bu adetten az sipariş gelen mağazalar kohort dışı bırakılır.")

    st.markdown(f"""
    <div style='background:#F4F6F9;padding:8px 10px;border-radius:6px;font-size:12px;line-height:1.9;margin-top:4px'>
    <b>Mevcut Kohort Yapısı:</b><br>
    🟢 A &nbsp;≥ %{kohort_b*100:.0f} &nbsp;·&nbsp;
    🔵 B &nbsp;%{kohort_c*100:.0f}–{kohort_b*100:.0f} &nbsp;·&nbsp;
    🟠 C &nbsp;%{kohort_d*100:.0f}–{kohort_c*100:.0f} &nbsp;·&nbsp;
    🔴 D &nbsp;&lt; %{kohort_d*100:.0f}
    </div>
    """, unsafe_allow_html=True)

    st.markdown("---")

    # ── RİSK EŞİKLERİ ──
    st.subheader("🔴 Risk Eşikleri")
    with st.expander("ℹ️ Risk seviyeleri nasıl belirlenir?", expanded=False):
        st.markdown("""
Risk etiketi **HGO + Gap adedi** birlikte değerlendirilerek atanır.
Sadece HGO düşük ama hacim küçük bir mağaza otomatik Kritik çıkmaz.

| Seviye | Kural | Ne yapılır? |
|--------|-------|-------------|
| 🔴 **Kritik** | HGO < eşik **VE** Gap ≥ min | Hemen müdahale |
| 🟠 **Yüksek** | HGO < eşik **VEYA** Gap ≥ min | 7 gün içinde aksiyon |
| 🟡 **Orta** | HGO < %98 veya Gap ≥ 75 | Haftalık takip |
| 🟢 **İzle** | Diğerleri | Rutin takip |

**Kritik HGO eşiği:** Düşürürsen daha az mağaza Kritik çıkar. Artırırsan daha fazla.

**Kritik Min Gap:** Gap bu değerin altındaysa, HGO ne kadar kötü olursa olsun Kritik değil.
Operasyon ekibinin kapasitesine göre ayarla.
        """)

    risk_kritik_hgo = st.slider("Kritik: HGO üst sınırı (%)", 80, 95, 90,
        help="HGO bu değerin altındaki mağazalar Kritik adayı. Gap koşuluyla birlikte değerlendirilir.") / 100
    risk_kritik_gap = st.number_input("Kritik: Min Gap adedi", value=100, step=10,
        help="Kritik etiket için gereken minimum gap adedi. Gap bu değerin altındaysa Kritik değil.")
    risk_yuksek_hgo = st.slider("Yüksek: HGO üst sınırı (%)", 90, 97, 95,
        help="HGO bu değerin altındaki mağazalar (Kritik olmayan) Yüksek riskli sayılır.") / 100
    risk_yuksek_gap = st.number_input("Yüksek: Min Gap adedi", value=150, step=10,
        help="Bu değerin üzerinde gap olan mağazalar Yüksek riske girer (HGO'dan bağımsız).")

    st.markdown(f"""
    <div style='background:#FFF8E7;padding:8px 10px;border-radius:6px;font-size:12px;line-height:1.9;margin-top:4px'>
    <b>Mevcut Risk Kuralları:</b><br>
    🔴 Kritik: HGO &lt; %{risk_kritik_hgo*100:.0f} <b>VE</b> Gap ≥ {risk_kritik_gap:.0f}<br>
    🟠 Yüksek: HGO &lt; %{risk_yuksek_hgo*100:.0f} <b>VEYA</b> Gap ≥ {risk_yuksek_gap:.0f}<br>
    🟡 Orta &nbsp;: HGO &lt; %98 veya Gap ≥ 75<br>
    🟢 İzle &nbsp;: Diğerleri
    </div>
    """, unsafe_allow_html=True)

# ── ANA İÇERİK ───────────────────────────────────────────────────
st.title("📦 HGO Kohort Analiz Paneli")

if uploaded is None:
    st.info("👈 Sol panelden Excel dosyanızı yükleyin.")
    st.markdown("""
    **Beklenen dosya yapısı:**
    | Sekme | İçerik |
    |---|---|
    | `HGO` | Mağaza bazlı günlük HGO değerleri |
    | `oms rotalanan ürün adedi` | Günlük rotalanan adet |
    | `oms kargolanan ürün adedi` | Günlük kargolanan adet |
    | `Trendyol eksik kusurlu adet` | Trendyol kayıpları |
    | `mağaza perakende ciro` | Günlük mağaza cirosu |
    | `mağaza müşteri girişi` | Günlük trafik |
    | `mağ müşteri dönüşüm oranı` | Günlük dönüşüm oranı |
    
    **Format:** İlk sütun mağaza adı, sonraki sütunlar günlük tarihler (`1.04.2026` formatında), son sütun `Genel Toplam`.
    """)
    st.stop()

# ── VERİ YÜKLE ───────────────────────────────────────────────────
with st.spinner("Veri yükleniyor..."):
    try:
        data = cohort.load_data(uploaded)
        periods = {
            "atama": (pd.Timestamp(atama_start), pd.Timestamp(atama_end)),
            "placebo": (pd.Timestamp(placebo_start), pd.Timestamp(placebo_end)),
            "takip": (pd.Timestamp(takip_start), pd.Timestamp(takip_end)),
        }
        thresholds = {
            "D": kohort_d, "C": kohort_c, "B": kohort_b,
            "target": hgo_target, "min_routed": min_routed,
        }
        risk_cfg = {
            "kritik_hgo": risk_kritik_hgo, "kritik_gap": risk_kritik_gap,
            "yuksek_hgo": risk_yuksek_hgo, "yuksek_gap": risk_yuksek_gap,
        }
        results = cohort.run_analysis(data, periods, thresholds, risk_cfg)
    except Exception as e:
        st.error(f"Veri işleme hatası: {e}")
        st.exception(e)
        st.stop()

# ── TAB YAPISI ───────────────────────────────────────────────────
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📊 CEO Özeti", "🏪 Mağaza Risk Listesi",
    "📈 Haftalık Trend", "🔬 Kohort Analizi", "⬇️ İndir"
])

# ════════════════════════════════════════════════════════════════
# TAB 1 — CEO ÖZETİ
# ════════════════════════════════════════════════════════════════
with tab1:
    s = results["summary"]

    # KPI'lar
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Ağırlıklı HGO", f"{s['weighted_hgo']:.1%}", help="Toplam kargolanan / toplam rotalanan")
    delta_gap = s['period_gap']
    c2.metric("Hedef Fark (adet)", f"{delta_gap:,.0f}", delta=f"Hedef: {hgo_target:.0%}", delta_color="inverse")
    c3.metric("Kritik Mağaza", f"{s['n_kritik']} mağaza", help=f"HGO<{risk_kritik_hgo:.0%} ve Gap≥{risk_kritik_gap}")
    c4.metric("Top-20 Gap Payı", f"{s['top20_gap_share']:.1%}", help="İlk 20 mağazanın toplam gap'e katkısı")

    st.markdown("---")

    # TL Senaryo
    st.markdown('<div class="section-header">💰 Tahmini Ciro Etkisi (Senaryo)</div>', unsafe_allow_html=True)
    sc1, sc2, sc3 = st.columns(3)
    sc1.metric("Konservatif (650 TL/ürün)", f"{delta_gap * 650:,.0f} TL")
    sc2.metric("Orta (1.500 TL/ürün)", f"{delta_gap * 1500:,.0f} TL")
    sc3.metric("Üst (1.800 TL/ürün)", f"{delta_gap * 1800:,.0f} TL")

    st.markdown("---")

    # Pareto chart
    st.markdown('<div class="section-header">📊 Gap Pareto — Mağaza Yoğunlaşması</div>', unsafe_allow_html=True)
    risk_df = results["risk_df"].sort_values("gap", ascending=False).head(30)
    risk_df["cumulative_pct"] = risk_df["gap"].cumsum() / results["risk_df"]["gap"].sum() * 100

    fig = go.Figure()
    fig.add_bar(x=risk_df["magaza"], y=risk_df["gap"],
                marker_color="#1A2B4A", name="Gap Adedi")
    fig.add_scatter(x=risk_df["magaza"], y=risk_df["cumulative_pct"],
                    mode="lines+markers", yaxis="y2",
                    line=dict(color="#D4AF37", width=2), name="Kümülatif %")
    fig.update_layout(
        height=400, showlegend=True,
        yaxis=dict(title="Gap Adedi"),
        yaxis2=dict(title="Kümülatif %", overlaying="y", side="right", range=[0, 110]),
        xaxis=dict(tickangle=-45),
        margin=dict(b=120),
    )
    st.plotly_chart(fig, width='stretch')

    # Hafta içi / sonu
    st.markdown('<div class="section-header">📅 Hafta İçi / Hafta Sonu Karşılaştırması</div>', unsafe_allow_html=True)
    wd = results["weekday_summary"]
    wc1, wc2 = st.columns(2)
    wc1.dataframe(wd.style.format({"HGO": "{:.1%}", "Gap Payı": "{:.1%}", "Rota Payı": "{:.1%}",
                                    "Ort. Günlük Gap": "{:.0f}"}), width='stretch')
    wc2.plotly_chart(
        px.bar(wd.reset_index(), x="Gün Tipi", y="Gap Payı",
               color="Gün Tipi", color_discrete_map={"Hafta İçi": "#1A2B4A", "Hafta Sonu": "#D4AF37"},
               title="Gap Payı Dağılımı"),
        width='stretch'
    )

# ════════════════════════════════════════════════════════════════
# TAB 2 — MAĞAZA RİSK LİSTESİ
# ════════════════════════════════════════════════════════════════
with tab2:
    st.markdown('<div class="section-header">🏪 Mağaza Risk Listesi (Gap × HGO Önceliği)</div>', unsafe_allow_html=True)

    risk_df = results["risk_df"].copy()

    # Filtreler
    f1, f2, f3 = st.columns(3)
    risk_filter = f1.multiselect("Risk Seviyesi", ["Kritik", "Yüksek", "Orta", "İzle"],
                                  default=["Kritik", "Yüksek"])
    min_gap_filter = f2.number_input("Min Gap", value=0, step=10)
    search = f3.text_input("Mağaza Ara", "")

    filtered = risk_df[risk_df["risk"].isin(risk_filter)]
    filtered = filtered[filtered["gap"] >= min_gap_filter]
    if search:
        filtered = filtered[filtered["magaza"].str.contains(search.upper())]

    # Renk fonksiyonu
    def color_risk(val):
        if val == "Kritik": return "background-color: #FDECEA; color: #C0392B; font-weight: bold"
        if val == "Yüksek": return "background-color: #FFF8E7; color: #7D6608; font-weight: bold"
        if val == "Orta":   return "background-color: #EAF7EA; color: #1E8449"
        return ""

    display_df = filtered[["rank", "magaza", "risk", "hgo_donem", "gap", "gun_95_alti", "son14_rota"]].copy()
    display_df.columns = ["Sıra", "Mağaza", "Risk", "HGO (%)", "Gap (Adet)", "<95 Gün", "Son 14g Rota"]
    display_df["HGO (%)"] = display_df["HGO (%)"].apply(lambda x: f"{x:.1%}")

    st.dataframe(
        display_df.style.map(color_risk, subset=["Risk"]),
        width='stretch', height=500,
    )

    st.caption(f"Toplam {len(filtered)} mağaza gösteriliyor. Toplam {len(risk_df)} mağaza.")

    # Scatter plot
    st.markdown('<div class="section-header">🎯 Öncelik Matrisi: Gap × HGO</div>', unsafe_allow_html=True)
    color_map = {"Kritik": "#C0392B", "Yüksek": "#E67E22", "Orta": "#27AE60", "İzle": "#85929E"}
    fig2 = px.scatter(
        risk_df, x="gap", y="hgo_donem",
        color="risk", color_discrete_map=color_map,
        hover_name="magaza",
        hover_data={"gap": True, "hgo_donem": ":.1%"},
        labels={"gap": "Gap (Adet)", "hgo_donem": "HGO"},
        title="Sağ-Alt = Yüksek Gap + Düşük HGO = Öncelik 1",
        height=500,
    )
    fig2.add_hline(y=hgo_target, line_dash="dash", line_color="red",
                   annotation_text=f"Hedef {hgo_target:.0%}")
    st.plotly_chart(fig2, width='stretch')

# ════════════════════════════════════════════════════════════════
# TAB 3 — HAFTALIK TREND
# ════════════════════════════════════════════════════════════════
with tab3:
    st.markdown('<div class="section-header">📈 Haftalık HGO ve Gap Trendi</div>', unsafe_allow_html=True)

    weekly = results["weekly_trend"]

    fig3 = go.Figure()
    fig3.add_bar(x=weekly["hafta"], y=weekly["gap"],
                 name="Gap Adedi", marker_color="#1A2B4A", yaxis="y2", opacity=0.6)
    fig3.add_scatter(x=weekly["hafta"], y=weekly["hgo"],
                     mode="lines+markers+text", name="HGO (%)",
                     line=dict(color="#D4AF37", width=3),
                     text=weekly["hgo"].apply(lambda x: f"{x:.1%}"),
                     textposition="top center")
    fig3.add_hline(y=hgo_target, line_dash="dash", line_color="red",
                   annotation_text=f"Hedef {hgo_target:.0%}")
    fig3.update_layout(
        height=450,
        yaxis=dict(title="HGO", tickformat=".0%", range=[0.8, 1.02]),
        yaxis2=dict(title="Gap Adedi", overlaying="y", side="right"),
        legend=dict(orientation="h"),
    )
    st.plotly_chart(fig3, width='stretch')

    st.dataframe(
        weekly.style.format({"hgo": "{:.1%}", "gap": "{:,.0f}",
                              "rotalanan": "{:,.0f}", "kargolanan": "{:,.0f}"}),
        width='stretch',
    )

    # Günlük HGO heatmap
    st.markdown('<div class="section-header">🗓️ Günlük HGO Takvimi</div>', unsafe_allow_html=True)
    daily = results["daily_hgo"]
    fig4 = px.bar(daily, x="tarih", y="hgo",
                  color="hgo", color_continuous_scale=["#C0392B","#E67E22","#27AE60"],
                  range_color=[0.85, 1.0],
                  labels={"tarih": "Tarih", "hgo": "HGO"},
                  height=300)
    fig4.add_hline(y=hgo_target, line_dash="dash", line_color="red")
    st.plotly_chart(fig4, width='stretch')

# ════════════════════════════════════════════════════════════════
# TAB 4 — KOHORT ANALİZİ
# ════════════════════════════════════════════════════════════════
with tab4:
    st.markdown('<div class="section-header">🔬 Kohort Analizi (A/B/C/D)</div>', unsafe_allow_html=True)

    kohort_df = results["kohort_df"]

    # Ana tablo
    display_k = kohort_df.copy()
    for col in ["atama_hgo", "placebo_hgo", "takip_hgo"]:
        display_k[col] = display_k[col].apply(lambda x: f"{x:.1%}")
    for col in ["placebo_degisim", "takip_degisim", "rtm_beklenti", "rtm_net"]:
        display_k[col] = display_k[col].apply(lambda x: f"{x:+.1f} pp")

    st.dataframe(display_k.style.map(
        lambda v: "background-color: #EAF7EA; color: #1E8449; font-weight: bold"
        if "D" in str(v) else "", subset=["kohort"]
    ), width='stretch')

    st.info("""
    **RTM (Ortalamaya Geri Dönüş) Düzeltmesi:**
    Brüt iyileşmenin bir kısmı istatistiksel artefakttır.
    `RTM Net pp = Takip Değişim - (Placebo Değişim × Takip Gün / Placebo Gün)`
    """)

    # Kohort zaman serisi
    st.markdown('<div class="section-header">📈 Kohort HGO Seyri</div>', unsafe_allow_html=True)
    kohort_ts = results["kohort_timeseries"]
    fig5 = go.Figure()
    colors = {"A ≥%98": "#1A2B4A", "B %95-98": "#2E86C1", "C %90-95": "#E67E22", "D <%90": "#C0392B"}
    for k, color in colors.items():
        if k in kohort_ts.columns:
            fig5.add_scatter(x=kohort_ts.index, y=kohort_ts[k],
                             mode="lines+markers", name=k,
                             line=dict(color=color, width=2))
    fig5.add_hline(y=hgo_target, line_dash="dash", line_color="gray",
                   annotation_text=f"Hedef {hgo_target:.0%}")
    fig5.update_layout(
        height=400, yaxis=dict(tickformat=".0%", title="HGO"),
        xaxis=dict(title="Tarih"),
    )
    st.plotly_chart(fig5, width='stretch')

    # D Kohortu detay
    st.markdown('<div class="section-header">🔴 D Kohortu Mağaza Detayı (<{:.0%} HGO)</div>'.format(kohort_d),
                unsafe_allow_html=True)
    d_stores = results["d_kohort_stores"]
    st.dataframe(d_stores.style.format({
        "atama_hgo": "{:.1%}", "takip_hgo": "{:.1%}",
        "brut_degisim": "{:+.1f} pp", "rtm_net": "{:+.1f} pp"
    }), width='stretch')

# ════════════════════════════════════════════════════════════════
# TAB 5 — İNDİR
# ════════════════════════════════════════════════════════════════
with tab5:
    st.markdown('<div class="section-header">⬇️ Rapor İndir</div>', unsafe_allow_html=True)

    excel_buffer = cohort.export_excel(results, hgo_target, risk_kritik_hgo, risk_kritik_gap)

    st.download_button(
        label="📥 CEO Özet Raporu İndir (.xlsx)",
        data=excel_buffer,
        file_name=f"HGO_Rapor_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.markdown("**Rapor içeriği:**")
    st.markdown("""
    - **Sekme 1:** CEO KPI Özeti
    - **Sekme 2:** Mağaza Risk Listesi (tüm mağazalar)
    - **Sekme 3:** Haftalık Trend
    - **Sekme 4:** Kohort Analizi (A/B/C/D)
    - **Sekme 5:** D Kohortu Detay
    """)

    # Raw data preview
    st.markdown("---")
    st.markdown('<div class="section-header">🔍 Ham Veri Önizleme</div>', unsafe_allow_html=True)
    selected_sheet = st.selectbox("Sekme Seç", list(data.keys()))
    st.dataframe(data[selected_sheet].head(20), width='stretch')

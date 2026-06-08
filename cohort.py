"""
cohort.py — HGO Kohort Analiz Motoru
Tüm hesaplamalar burada. app.py sadece görsel.
"""
import pandas as pd
import numpy as np
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ─────────────────────────────────────────────
# VERİ YÜKLEME
# ─────────────────────────────────────────────

SHEET_MAP = {
    "hgo":          ["HGO"],
    "rotalanan":    ["oms rotalanan ürün adedi", "rotalanan"],
    "kargolanan":   ["oms kargolanan ürün adedi", "kargolanan"],
    "trendyol":     ["Trendyol eksik kusurlu adet", "trendyol"],
    "ciro":         ["mağaza perakende ciro", "ciro"],
    "trafik":       ["mağaza müşteri girişi", "trafik"],
    "donusum":      ["mağ müşteri dönüşüm oranı", "donusum"],
}

STORE_COL_ALIASES = ["Magaza_Adi", "LocationName", "StoreName", "Mağaza Ad", "magaza"]


def _find_sheet(xl, candidates):
    for name in candidates:
        if name in xl.sheet_names:
            return name
    return None


def _parse_date_col(col):
    """'1.04.2026' → pd.Timestamp"""
    for fmt in ["%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"]:
        try:
            return pd.to_datetime(col, format=fmt)
        except Exception:
            pass
    return None


def _wide_to_long(df, value_name):
    """Wide formatı (mağaza x tarih) long formata (mağaza, tarih, değer) çevir."""
    store_col = None
    for alias in STORE_COL_ALIASES:
        if alias in df.columns:
            store_col = alias
            break
    if store_col is None:
        store_col = df.columns[0]

    # Tarih sütunlarını bul (son sütun "Genel Toplam" olabilir)
    date_cols = []
    for col in df.columns:
        if col == store_col:
            continue
        if str(col).lower() in ["genel toplam", "toplam", "total"]:
            continue
        if _parse_date_col(str(col)) is not None:
            date_cols.append(col)

    melted = df[[store_col] + date_cols].melt(
        id_vars=[store_col], var_name="tarih_str", value_name=value_name
    )
    melted["tarih"] = melted["tarih_str"].apply(lambda x: _parse_date_col(str(x)))
    melted = melted.dropna(subset=["tarih"])
    melted["magaza"] = melted[store_col].astype(str).str.strip().str.upper()
    # Sayısal olmayan değerleri NaN'a çevir (boşluk string, vs.)
    melted[value_name] = pd.to_numeric(melted[value_name], errors="coerce")
    # Toplam satırlarını çıkar
    melted = melted[~melted["magaza"].str.contains("GENEL TOPLAM|TOPLAM|TOTAL|GRAND TOTAL", na=False)]
    return melted[["magaza", "tarih", value_name]]


def load_data(file_obj):
    """Excel'i yükle, her sekmeyi wide→long dönüştür. {key: long_df} döndür."""
    xl = pd.ExcelFile(file_obj)
    data = {}
    raw = {}

    for key, candidates in SHEET_MAP.items():
        sheet_name = _find_sheet(xl, candidates)
        if sheet_name is None:
            continue
        df = pd.read_excel(xl, sheet_name=sheet_name)
        raw[key] = df
        data[key] = _wide_to_long(df, key)

    # raw da döndür (önizleme için)
    for k, v in raw.items():
        data[f"_raw_{k}"] = v

    return data


# ─────────────────────────────────────────────
# ANA ANALİZ
# ─────────────────────────────────────────────

def _period_mask(df, start, end):
    return (df["tarih"] >= start) & (df["tarih"] <= end)


def run_analysis(data, periods, thresholds, risk_cfg):
    """Tüm analizleri çalıştır, sonuçları dict olarak döndür."""
    rot = data.get("rotalanan")
    kar = data.get("kargolanan")
    hgo = data.get("hgo")

    if rot is None or kar is None:
        raise ValueError("'oms rotalanan' veya 'oms kargolanan' sekmesi bulunamadı.")

    # Birleştir
    base = rot.merge(kar, on=["magaza", "tarih"], how="outer")
    if hgo is not None:
        base = base.merge(hgo, on=["magaza", "tarih"], how="left")
    else:
        # HGO hesapla
        base["hgo"] = base["kargolanan"] / base["rotalanan"]

    # Diğer metrikler
    for key in ["trafik", "donusum", "ciro"]:
        if key in data:
            base = base.merge(data[key], on=["magaza", "tarih"], how="left")

    base = base.sort_values(["magaza", "tarih"])

    # Gap
    base["gap"] = base["rotalanan"] - base["kargolanan"]
    base["gap"] = base["gap"].fillna(0).clip(lower=0)

    # Hafta günü
    base["hafta_gunu"] = base["tarih"].dt.dayofweek  # 0=Mon, 6=Sun
    base["gun_tipi"] = base["hafta_gunu"].apply(lambda x: "Hafta Sonu" if x >= 5 else "Hafta İçi")
    base["hafta"] = base["tarih"].dt.to_period("W").apply(lambda x: str(x.start_time.date()))

    results = {}
    results["base"] = base

    # ── 1. DÖNEM ÖZETİ ──
    results["summary"] = _compute_summary(base, periods, thresholds, risk_cfg)

    # ── 2. MAĞAZA RİSK LİSTESİ ──
    results["risk_df"] = _compute_risk(base, risk_cfg)

    # ── 3. HAFTALIK TREND ──
    results["weekly_trend"] = _compute_weekly(base)

    # ── 4. GÜNLÜK HGO ──
    results["daily_hgo"] = _compute_daily(base)

    # ── 5. HAFTA İÇİ / SONU ──
    results["weekday_summary"] = _compute_weekday(base)

    # ── 6. KOHORT ──
    kohort_result = _compute_kohort(base, periods, thresholds)
    results["kohort_df"] = kohort_result["kohort_df"]
    results["kohort_timeseries"] = kohort_result["timeseries"]
    results["d_kohort_stores"] = kohort_result["d_stores"]

    return results


def _compute_summary(base, periods, thresholds, risk_cfg):
    total_rot = base["rotalanan"].sum()
    total_kar = base["kargolanan"].sum()
    weighted_hgo = total_kar / total_rot if total_rot > 0 else 0

    target = thresholds["target"]
    period_gap = max(0, (target - weighted_hgo) * total_rot)

    risk_df = _compute_risk(base, risk_cfg)
    n_kritik = (risk_df["risk"] == "Kritik").sum()

    top20_gap = risk_df.head(20)["gap"].sum()
    total_gap = risk_df["gap"].sum()
    top20_share = top20_gap / total_gap if total_gap > 0 else 0

    return {
        "weighted_hgo": weighted_hgo,
        "total_rotalanan": total_rot,
        "total_kargolanan": total_kar,
        "total_gap": total_gap,
        "period_gap": period_gap,
        "n_kritik": n_kritik,
        "top20_gap_share": top20_share,
    }


def _compute_risk(base, risk_cfg):
    store_agg = base.groupby("magaza").agg(
        rotalanan=("rotalanan", "sum"),
        kargolanan=("kargolanan", "sum"),
        gap=("gap", "sum"),
        aktif_gun=("tarih", "count"),
        gun_95_alti=("hgo", lambda x: (x < 0.95).sum()),
    ).reset_index()

    store_agg["hgo_donem"] = store_agg["kargolanan"] / store_agg["rotalanan"]
    store_agg["gap_pay"] = store_agg["gap"] / store_agg["gap"].sum()
    store_agg["kum_gap_pay"] = store_agg.sort_values("gap", ascending=False)["gap_pay"].cumsum()
    store_agg = store_agg.sort_values("gap", ascending=False).reset_index(drop=True)
    store_agg["rank"] = range(1, len(store_agg) + 1)

    # Son 14 gün rota
    max_date = base["tarih"].max()
    last14 = base[base["tarih"] >= max_date - pd.Timedelta(days=13)]
    last14_rota = last14.groupby("magaza")["rotalanan"].sum().rename("son14_rota")
    store_agg = store_agg.merge(last14_rota, on="magaza", how="left")

    # Risk etiketi
    def risk_label(row):
        if row["hgo_donem"] < risk_cfg["kritik_hgo"] and row["gap"] >= risk_cfg["kritik_gap"]:
            return "Kritik"
        if row["hgo_donem"] < risk_cfg["yuksek_hgo"] or row["gap"] >= risk_cfg["yuksek_gap"]:
            return "Yüksek"
        if row["hgo_donem"] < 0.98 or row["gap"] >= 75:
            return "Orta"
        return "İzle"

    store_agg["risk"] = store_agg.apply(risk_label, axis=1)

    return store_agg[["rank","magaza","risk","hgo_donem","gap","rotalanan",
                        "kargolanan","gap_pay","gun_95_alti","son14_rota","aktif_gun"]]


def _compute_weekly(base):
    weekly = base.groupby("hafta").agg(
        rotalanan=("rotalanan", "sum"),
        kargolanan=("kargolanan", "sum"),
        gap=("gap", "sum"),
        magaza=("magaza", "nunique"),
    ).reset_index()
    weekly["hgo"] = weekly["kargolanan"] / weekly["rotalanan"]
    weekly.columns = ["hafta", "rotalanan", "kargolanan", "gap", "aktif_magaza", "hgo"]
    return weekly


def _compute_daily(base):
    daily = base.groupby("tarih").agg(
        rotalanan=("rotalanan", "sum"),
        kargolanan=("kargolanan", "sum"),
        gap=("gap", "sum"),
    ).reset_index()
    daily["hgo"] = daily["kargolanan"] / daily["rotalanan"]
    return daily


def _compute_weekday(base):
    wd = base.groupby("gun_tipi").agg(
        rotalanan=("rotalanan", "sum"),
        kargolanan=("kargolanan", "sum"),
        gap=("gap", "sum"),
        gun_sayisi=("tarih", lambda x: x.dt.date.nunique()),
    ).reset_index()
    total_rot = wd["rotalanan"].sum()
    total_gap = wd["gap"].sum()
    wd["HGO"] = wd["kargolanan"] / wd["rotalanan"]
    wd["Gap Payı"] = wd["gap"] / total_gap
    wd["Rota Payı"] = wd["rotalanan"] / total_rot
    wd["Ort. Günlük Gap"] = wd["gap"] / wd["gun_sayisi"]
    wd = wd.rename(columns={"gun_tipi": "Gün Tipi", "gun_sayisi": "Gün Sayısı"})
    return wd.set_index("Gün Tipi")[["HGO","Gap Payı","Rota Payı","Ort. Günlük Gap","Gün Sayısı"]]


def _compute_kohort(base, periods, thresholds):
    atama_s, atama_e = periods["atama"]
    placebo_s, placebo_e = periods["placebo"]
    takip_s, takip_e = periods["takip"]

    D_thr = thresholds["D"]
    C_thr = thresholds["C"]
    B_thr = thresholds["B"]
    min_rot = thresholds["min_routed"]

    # Atama döneminde yeterli hacim olan mağazalar
    atama = base[_period_mask(base, atama_s, atama_e)]
    atama_agg = atama.groupby("magaza").agg(
        rot=("rotalanan", "sum"),
        kar=("kargolanan", "sum"),
    ).reset_index()
    atama_agg["hgo"] = atama_agg["kar"] / atama_agg["rot"]
    atama_agg = atama_agg[atama_agg["rot"] >= min_rot]

    def assign_kohort(hgo):
        if hgo >= B_thr: return "A ≥%98"
        if hgo >= C_thr: return "B %95-98"
        if hgo >= D_thr: return "C %90-95"
        return "D <%90"

    atama_agg["kohort"] = atama_agg["hgo"].apply(assign_kohort)

    # Placebo
    placebo = base[_period_mask(base, placebo_s, placebo_e)]
    placebo_agg = placebo.groupby("magaza").agg(rot=("rotalanan","sum"), kar=("kargolanan","sum")).reset_index()
    placebo_agg["hgo_p"] = placebo_agg["kar"] / placebo_agg["rot"]

    # Takip
    takip = base[_period_mask(base, takip_s, takip_e)]
    takip_agg = takip.groupby("magaza").agg(rot=("rotalanan","sum"), kar=("kargolanan","sum")).reset_index()
    takip_agg["hgo_t"] = takip_agg["kar"] / takip_agg["rot"]
    takip_agg["takip_rot"] = takip_agg["rot"]

    merged = atama_agg.merge(placebo_agg[["magaza","hgo_p"]], on="magaza", how="left")
    merged = merged.merge(takip_agg[["magaza","hgo_t","takip_rot"]], on="magaza", how="left")

    # RTM hesapla
    placebo_days = (placebo_e - placebo_s).days + 1
    takip_days = (takip_e - takip_s).days + 1
    scale = takip_days / placebo_days

    merged["placebo_degisim"] = (merged["hgo_p"] - merged["hgo"]) * 100
    merged["takip_degisim"] = (merged["hgo_t"] - merged["hgo"]) * 100
    merged["rtm_beklenti"] = merged["placebo_degisim"] * scale
    merged["rtm_net"] = merged["takip_degisim"] - merged["rtm_beklenti"]

    # Kohort özet
    kohort_summary = merged.groupby("kohort").agg(
        magaza_sayisi=("magaza","count"),
        atama_hgo=("hgo","mean"),
        placebo_hgo=("hgo_p","mean"),
        takip_hgo=("hgo_t","mean"),
        placebo_degisim=("placebo_degisim","mean"),
        takip_degisim=("takip_degisim","mean"),
        rtm_beklenti=("rtm_beklenti","mean"),
        rtm_net=("rtm_net","mean"),
        takip_rot=("takip_rot","sum"),
    ).reset_index()

    kohort_order = {"A ≥%98":0,"B %95-98":1,"C %90-95":2,"D <%90":3}
    kohort_summary["_order"] = kohort_summary["kohort"].map(kohort_order)
    kohort_summary = kohort_summary.sort_values("_order").drop("_order",axis=1)

    # Zaman serisi — haftalık kohort HGO
    store_kohort = merged[["magaza","kohort"]]
    ts_base = base.merge(store_kohort, on="magaza", how="inner")
    ts_weekly = ts_base.groupby(["hafta","kohort"]).apply(
        lambda x: x["kargolanan"].sum() / x["rotalanan"].sum()
    ).reset_index(name="hgo_w")
    ts_pivot = ts_weekly.pivot(index="hafta", columns="kohort", values="hgo_w")

    # D kohortu mağaza detayı
    d_stores = merged[merged["kohort"]=="D <%90"].copy()
    d_stores["brut_degisim"] = d_stores["takip_degisim"]
    d_stores = d_stores.sort_values("brut_degisim", ascending=False)
    d_stores = d_stores[["magaza","hgo","hgo_t","brut_degisim","rtm_net","takip_rot"]].copy()
    d_stores.columns = ["magaza","atama_hgo","takip_hgo","brut_degisim","rtm_net","takip_rotalanan"]

    return {
        "kohort_df": kohort_summary,
        "timeseries": ts_pivot,
        "d_stores": d_stores,
        "merged": merged,
    }


# ─────────────────────────────────────────────
# EXCEL EXPORT
# ─────────────────────────────────────────────

def export_excel(results, hgo_target, risk_kritik_hgo, risk_kritik_gap):
    wb = openpyxl.Workbook()

    NAVY = "1A2B4A"
    WHITE = "FFFFFF"
    RED_BG = "FDECEA"
    YEL_BG = "FFF8E7"
    GRN_BG = "EAF7EA"
    LGRAY = "F4F6F9"

    def style(cell, bold=False, size=9, color="1A1A1A", bg=None, align="left"):
        cell.font = Font(name="Arial", bold=bold, size=size, color=color)
        if bg:
            cell.fill = PatternFill("solid", start_color=bg)
        cell.alignment = Alignment(horizontal=align, vertical="center")

    def header_row(ws, row, headers, bg=NAVY):
        for i, h in enumerate(headers, 1):
            c = ws.cell(row=row, column=i, value=h)
            style(c, bold=True, size=9, color=WHITE, bg=bg, align="center")

    # ── Sekme 1: Özet ──
    ws1 = wb.active
    ws1.title = "CEO Özeti"
    s = results["summary"]
    data = [
        ("Ağırlıklı HGO", f"{s['weighted_hgo']:.1%}"),
        ("Toplam Rotalanan", f"{s['total_rotalanan']:,.0f}"),
        ("Toplam Kargolanan", f"{s['total_kargolanan']:,.0f}"),
        ("Toplam Gap", f"{s['total_gap']:,.0f}"),
        ("Hedef Fark (adet)", f"{s['period_gap']:,.0f}"),
        ("Kritik Mağaza Sayısı", str(s["n_kritik"])),
        ("Top-20 Gap Payı", f"{s['top20_gap_share']:.1%}"),
        (f"TL Etkisi Konservatif (650 TL)", f"{s['period_gap']*650:,.0f} TL"),
        (f"TL Etkisi Orta (1500 TL)", f"{s['period_gap']*1500:,.0f} TL"),
    ]
    ws1.column_dimensions["A"].width = 30
    ws1.column_dimensions["B"].width = 20
    for i, (k, v) in enumerate(data, 2):
        c1 = ws1.cell(row=i, column=1, value=k)
        c2 = ws1.cell(row=i, column=2, value=v)
        bg = LGRAY if i % 2 == 0 else WHITE
        style(c1, size=9, bg=bg)
        style(c2, bold=True, size=10, bg=bg, align="center")

    # ── Sekme 2: Risk Listesi ──
    ws2 = wb.create_sheet("Mağaza Risk Listesi")
    risk_df = results["risk_df"]
    cols = ["rank","magaza","risk","hgo_donem","gap","rotalanan","gun_95_alti","son14_rota"]
    headers = ["Sıra","Mağaza","Risk","HGO (%)","Gap","Rotalanan","<95 Gün","Son14 Rota"]
    for w, width in zip("ABCDEFGH", [6,35,10,10,10,12,10,12]):
        ws2.column_dimensions[w].width = width
    header_row(ws2, 1, headers)
    for i, row in enumerate(risk_df[cols].itertuples(index=False), 2):
        bg = WHITE
        if row.risk == "Kritik": bg = RED_BG
        elif row.risk == "Yüksek": bg = YEL_BG
        elif row.risk == "Orta": bg = GRN_BG
        for j, val in enumerate(row, 1):
            c = ws2.cell(row=i, column=j, value=val)
            if j == 4:
                c.value = round(val, 4) if isinstance(val, float) else val
                c.number_format = "0.0%"
            style(c, size=9, bg=bg, align="center" if j != 2 else "left")

    # ── Sekme 3: Haftalık Trend ──
    ws3 = wb.create_sheet("Haftalık Trend")
    weekly = results["weekly_trend"]
    header_row(ws3, 1, list(weekly.columns))
    for i, row in enumerate(weekly.itertuples(index=False), 2):
        for j, val in enumerate(row, 1):
            c = ws3.cell(row=i, column=j, value=val)
            style(c, size=9, bg=LGRAY if i % 2 == 0 else WHITE, align="center")

    # ── Sekme 4: Kohort ──
    ws4 = wb.create_sheet("Kohort Analizi")
    kohort_df = results["kohort_df"]
    header_row(ws4, 1, list(kohort_df.columns))
    for i, row in enumerate(kohort_df.itertuples(index=False), 2):
        for j, val in enumerate(row, 1):
            c = ws4.cell(row=i, column=j, value=round(val, 4) if isinstance(val, float) else val)
            style(c, size=9, bg=LGRAY if i % 2 == 0 else WHITE, align="center")

    # ── Sekme 5: D Kohortu ──
    ws5 = wb.create_sheet("D Kohortu Detay")
    d_df = results["d_kohort_stores"]
    header_row(ws5, 1, list(d_df.columns))
    for i, row in enumerate(d_df.itertuples(index=False), 2):
        for j, val in enumerate(row, 1):
            c = ws5.cell(row=i, column=j, value=round(val, 4) if isinstance(val, float) else val)
            style(c, size=9, bg=LGRAY if i % 2 == 0 else WHITE, align="center")

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

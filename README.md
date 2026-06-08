# HGO Kohort Analiz Uygulaması

Mağaza bazlı e-ticaret HGO (Hızlı Gönderi Oranı) kohort analizi için Streamlit uygulaması.

## Özellikler

- **Excel yükleme** — Wide format (mağaza × tarih) otomatik işlenir
- **Kohort analizi** — A/B/C/D segmentasyonu + RTM düzeltmesi
- **Risk listesi** — Kritik/Yüksek/Orta/İzle otomatik etiketleme
- **CEO Özeti** — KPI'lar, Pareto, TL senaryo
- **Haftalık trend** — HGO + Gap zaman serisi
- **Excel export** — 5 sekmeli CEO raporu

## Kurulum

```bash
git clone https://github.com/HAKAN8080/hgo-cohort-app.git
cd hgo-cohort-app
pip install -r requirements.txt
streamlit run app.py
```

## Veri Formatı

Excel dosyası şu sekmeleri içermelidir:

| Sekme | Açıklama |
|---|---|
| `HGO` | Günlük HGO değerleri (0–1 arası) |
| `oms rotalanan ürün adedi` | Günlük rotalanan adet |
| `oms kargolanan ürün adedi` | Günlük kargolanan adet |
| `mağaza perakende ciro` | Günlük mağaza cirosu |
| `mağaza müşteri girişi` | Günlük trafik |
| `mağ müşteri dönüşüm oranı` | Günlük dönüşüm oranı |

**Format:** İlk sütun mağaza adı, sonraki sütunlar günlük tarihler (`1.04.2026`), son sütun `Genel Toplam` (otomatik dışlanır).

Yeni günler sütun olarak, yeni mağazalar satır olarak eklenebilir.

## Streamlit Cloud'a Deploy

1. Bu repoyu fork et
2. [share.streamlit.io](https://share.streamlit.io) adresine git
3. GitHub repo'yu bağla
4. `app.py` seç, deploy et

## Geliştirici

Thorius Eğitim ve Danışmanlık Ltd. Şti.

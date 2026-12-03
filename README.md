# Stok, Satış ve Maliyet Takibi: örnek Excel çalışma kitabı

Küçük bir işletme için stok, satış ve maliyet takip tablosu. Built by Alper Sancılı with [Claude Code](https://claude.com/claude-code).

**Dosya:** `stok_satis_maliyet_ornek.xlsx` (tüm veriler örnek amaçlı uydurmadır)

- **Ürünler:** fiyat, maliyet ve stok girdileri (mavi hücreler); brüt marj ve minimum stok altına düşünce "SİPARİŞ VER" uyarısı (koşullu biçimlendirme)
- **Satışlar:** 120 satış kaydı; kategori, ciro, maliyet ve kâr INDEX/MATCH ile otomatik hesaplanır; filtreli
- **Özet:** kategori ve ay bazında SUMIFS özetleri, brüt marj, sipariş verilecek ürün sayısı ve aylık ciro/kâr grafiği

Girdileri değiştirdiğinizde tüm sayfalar otomatik güncellenir. `build_workbook.py` dosyayı yeniden üretir.

![Önizleme](excel_preview.png)

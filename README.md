# ÜTS Excel Kontrol Otomasyonu

Bu proje, Excel dosyasındaki katalog/ürün bilgilerini kullanarak ÜTS üzerinde ürün var/yok kontrolü yapar ve sonuçlara göre Excel satırlarını renklendirir.

## Özellikler
- Excel dosyası yolu + Sütün  adı alır
- ÜTS giriş ekranına yönlendirir (e-Devlet / e-İmza)
- Ürün durumuna göre satır renklendirme:
  - Var: Yeşil
  - Yok: Kırmızı
  - Tekil ürün mevcut: Turuncu

## Kurulum
```bash
git clone <repo_url>
cd ÜTS_Otomasyon
python -m venv .venv
# Windows:
.venv\Scripts\activate
pip install -r requirements.txt

# BYS Şifre & Mail Otomasyonu 🔐📩

Milli Eğitim Bakanlığı (MEB) personeli için toplu şifre oluşturma ve bilgilendirme maili gönderme işlemlerini otomatize eden Python tabanlı bir masaüstü uygulamasıdır.

## 🌟 Özellikler

*   **Toplu İşlem:** Excel listesinden yüzlerce kullanıcıyı tek seferde işler.
*   **Akıllı Şablonlar:** Kullanıcı türüne göre (İl, İlçe) otomatik şablon seçer.
*   **Zengin Metin (Rich Text):** Şablonlarda **Kalın**, *İtalik*, Renk ve Hizalama desteği.
*   **Kalıcı Ayarlar:** Şablonlarınız ve biçimlendirmeleriniz program kapansa bile silinmez (`sablonlar.json`).
*   **Loglama:** Gönderim durumu anlık olarak listelenir ve `Belgelerim` klasörüne kaydedilir.
*   **Outlook Entegrasyonu:** Mailleri doğrudan kurulu Outlook hesabınız üzerinden, HTML formatında gönderir.

## 🚀 Kurulum

Bu projeyi çalıştırmak için bilgisayarınızda **Python** yüklü olmalıdır.

1.  Repoyu klonlayın veya indirin.
2.  Gerekli kütüphaneleri yükleyin:
    ```bash
    pip install pandas openpyxl pywin32 pillow
    ```

## 📋 Kullanım

1.  `bys_sifre_otomasyon.py` dosyasını çalıştırın.
2.  **"Excel Yükle"** butonu ile kullanıcı listesini seçin.
    *   *Excel Formatı:* `Kullanıcı Adı`, `Eski Şifre`, `Yeni Şifre`, `Mail` (Sütun sırasına dikkat ediniz veya örnek Excel'i indirin).
3.  **Mail Önizleme** sekmesinden şablonlarınızı düzenleyin.
4.  **Hepsini Yap** butonuna basarak arkanıza yaslanın! ☕

## ⚠️ Gereksinimler

*   Windows İşletim Sistemi
*   Microsoft Outlook (Masaüstü uygulaması yüklü ve oturum açılmış olmalı)

## 📂 Dosya Yapısı

*   `bys_sifre_otomasyon.py`: Ana program dosyası.
*   `sablonlar.json`: Kaydedilen şablonların tutulduğu veri dosyası (İlk kayıttan sonra oluşur).
*   `gecmis/`: Gönderilen raporların yedeklendiği klasör.

## 👤 Geliştirici

PIKTES Projesi kapsamında geliştirilmiştir.

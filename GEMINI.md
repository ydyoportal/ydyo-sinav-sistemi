# Proje Rehberi — YDYO Sınav Sistemi

Bu belge, proje genelinde uyulması gereken kalıcı çalışma, güvenlik, tasarım ve geliştirme kurallarını tanımlar.

## 1. Dil
- Tüm iletişim, uygulama planları, arayüz metinleri ve hata açıklamaları **Türkçe** olmalıdır.

## 2. Güvenlik ve KVKK
- `.streamlit/secrets.toml` dosyasını **asla** okuma, ekrana yazdırma veya GitHub'a ekleme.
- Yerel testlerde gerçek öğrenci bilgileri yerine yalnızca temsili (sahte) veriler kullan.

## 3. Kurumsal Tasarım
- **Ana renk:** `#1A365D` (lacivert)
- **Vurgu rengi:** `#E84C0F` (turuncu)
- **Yazı tipleri:** DM Sans ve Jost
- Hem açık temada hem koyu temada (Dark Mode) yüksek kontrast korunmalıdır.

## 4. İş Kuralları
- Şubede yalnızca `sinif_danismani` yetkisi olan hocalar not girişi yapabilir; diğer şube hocaları **salt okunur (read-only)** kalmalıdır.
- Çift okuma (Speaking/Writing) alt sütunları sınıf hocasından gizli kalmalı, yalnızca **Admin/Testing** sekmesinden girilmelidir.
- Yeni özellik eklerken mevcut çalışan sekmeleri ve veritabanı yapısını bozma.

## 5. Doğrulama ve Git
- Kod değişikliği yaptığında önce Python sözdizimi kontrolü (`py_compile`) yap ve yerelde test et.
- Kullanıcının açık onayı olmadan `git push` çalıştırma.

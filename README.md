# ⚖️ Ceza Kararı Analiz Merkezi

Yargıtay / UYAP karar metinlerini analiz etmek için hazırlanmış Streamlit çalışma alanı.

## Özellikler

- Karar metnini doğrudan yapıştırma
- PDF, DOCX ve TXT yükleme
- Daire / Kurul, Esas No, Karar No ve tarih tespiti
- TCK / CMK madde çıkarımı
- Hukukî kavram tespiti
- Karar sonucu analizi
- Kısa özet
- Hukukî sorun / uyuşmazlık cümlelerinin tespiti
- Karar metninde önemli kavramların vurgulanması
- Word analiz raporu indirme
- TXT indirme

## Yerelde çalıştırma

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Streamlit Community Cloud'a yükleme

1. GitHub'da yeni bir repository oluşturun.
2. Bu klasördeki tüm dosyaları repository kök dizinine yükleyin.
3. Streamlit Community Cloud'da **Create app** seçin.
4. Repository'nizi seçin.
5. Branch: `main`
6. Main file path: `app.py`
7. Deploy'a basın.

## GitHub klasör yapısı

```text
ceza-karari-analiz-merkezi/
├── app.py
├── requirements.txt
├── README.md
├── .gitignore
└── .streamlit/
    └── config.toml
```

## Not

Bu sürüm harici bir yapay zekâ API'si gerektirmez. Analiz ve özetleme yerel kurallarla yapılır.

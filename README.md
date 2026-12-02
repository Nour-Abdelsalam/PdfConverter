# 📄 PDFstudio - Modern & Minimalist Belge Çözümleri

**PDFstudio**, Python ve Streamlit ile geliştirilmiş, minimalist pastel renk paletine sahip, modern ve kullanıcı odaklı bir belge dönüştürme ve birleştirme web uygulamasıdır.

Bu proje, hem yerel geliştirme ortamlarında hem de **Render.com** gibi bulut platformlarında sorunsuz çalışacak şekilde tasarlanmış ve optimize edilmiştir.

---

## ✨ Temel Özellikler (Core Features)

1. **PDF'ten Word'e (.docx) Dönüştürme:**
   - `pdf2docx` altyapısı ile metin, tablo ve sayfa hiyerarşisini koruyarak dönüştürme.
   - Tüm sayfaları veya isteğe bağlı özel sayfa aralığını dönüştürme seçeneği.
2. **Birden Fazla PDF Belgesini Birleştirme:**
   - Çoklu PDF dosyası yükleme ve dinamik kuyruk listesi.
   - `pypdf` / `PyPDF2` ile yüksek hızda, kayıpsız tek bir PDF dokümanında birleştirme.
3. **Farklı Formatları PDF'e Dönüştürme:**
   - **Görsellerden PDF'e:** JPG, JPEG ve PNG formatındaki resimleri (tekli veya çoklu) yüksek çözünürlüklü tek bir PDF belgesine derleme.
   - **Word'den PDF'e:** `.docx` dosyalarını platform bağımsız (`python-docx` + `reportlab`) olarak doğrudan PDF'e dönüştürme.
4. **Çift Dil Desteği (Bilingual UI):**
   - 🇹🇷 Türkçe ve 🇬🇧 İngilizce anlık dil değiştirici.
   - Hata ve bilgilendirme mesajlarında kurumsal, resmi ve profesyonel hitap tarzı.
5. **Modern Minimalist Pastel Tasarım:**
   - Gözü yormayan pastel mavi (Slate), adaçayı yeşili (Sage), yumuşak gül ve krem tonları.
   - Kart tabanlı, akıcı ve mobil uyumlu kullanıcı arayüzü.
6. **Veri Güvenliği ve Temizlik:**
   - Yüklenen geçici dosyalar işlem bitiminde sistemden otomatik olarak silinir.

---

## 📁 Proje Dizin Yapısı

```text
pdf-converter/
├── .streamlit/
│   └── config.toml        # Streamlit pastel tema ve sunucu yapılandırması
├── app.py                 # Ana Streamlit web uygulaması
├── requirements.txt       # Üretime hazır, test edilmiş kütüphane sürümleri
├── render.yaml            # Render.com otomatik dağıtım (Blueprint) dosyası
└── README.md              # Proje belgelendirmesi
```

---

## 🚀 Yerel Kurulum ve Çalıştırma (Local Development)

### 1. Depoyu İndirin veya Klasöre Geçin
```bash
cd c:\Users\PCLAB1\Documents\pdf-converter
```

### 2. Sanal Ortam Oluşturun (Önerilen)
```bash
# Windows
python -m venv venv
venv\Scripts\activate

# macOS / Linux
python3 -m venv venv
source venv/bin/activate
```

### 3. Gerekli Kütüphaneleri Yükleyin
```bash
pip install -r requirements.txt
```

### 4. Uygulamayı Başlatın
```bash
streamlit run app.py
```
Tarayıcınızda otomatik olarak `http://localhost:8501` adresi açılacaktır.

---

## 🌐 Render.com Üzerinde Canlıya Alma (Deployment to Render)

PDFstudio'yu Render'da 2 farklı yöntemle dakikalar içinde ücretsiz canlıya alabilirsiniz:

### Yöntem A: Manuel Web Service Olarak (En Kolay)

1. Projenizi bir **GitHub** veya **GitLab** deposuna yükleyin (`git push`).
2. [Render.com](https://render.com) hesabınıza giriş yapın ve **New +** > **Web Service** seçeneğine tıklayın.
3. GitHub deponuzu bağlayın.
4. Açılan formda aşağıdaki ayarları yapılandırın:
   - **Name:** `pdfstudio` (veya istediğiniz bir ad)
   - **Language / Runtime:** `Python 3`
   - **Region:** Size en yakın bölge (örn. Frankfurt / Oregon)
   - **Branch:** `main` (veya `master`)
   - **Build Command:**
     ```bash
     pip install -r requirements.txt
     ```
   - **Start Command:**
     ```bash
     streamlit run app.py --server.port $PORT --server.address 0.0.0.0
     ```
   - **Instance Type:** `Free`
5. **Environment Variables (Ortam Değişkenleri)** bölümüne ekleyin:
   - `PYTHON_VERSION`: `3.11.9`
6. **Deploy Web Service** butonuna tıklayın. 1-2 dakika içinde uygulamanız `https://pdfstudio-xxxx.onrender.com` adresinde yayına girecektir.

---

### Yöntem B: render.yaml (Blueprint) ile Otomatik Dağıtım

Proje kök dizininde bulunan hazır `render.yaml` dosyası sayesinde:
1. Render panosunda **New +** > **Blueprint** seçin.
2. Deponuzu bağlayın. Render yapılandırmayı otomatik okuyacak ve tek tıkla servisi başlatacaktır.

---

## 📦 Kütüphane Sürümleri (`requirements.txt`)

Render ve Python ortamlarıyla %100 uyumlu sürümler:

```txt
streamlit==1.41.1
pdf2docx==0.5.8
pypdf==4.3.1
PyPDF2==3.0.1
Pillow==10.4.0
python-docx==1.1.2
reportlab==4.2.5
```

---

## 🔒 Lisans ve Telif

PDFstudio, modern açık kaynak araçlar temel alınarak profesyonel ihtiyaçlara uygun biçimde tasarlanmıştır.


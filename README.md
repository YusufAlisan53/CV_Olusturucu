<div align="center">

<img src="docs/hero-banner.svg" alt="CV Oluşturucu — ATS Uyumlu Jake's Resume Word & PDF Motoru" width="100%" />

<br /><br />

![Python](https://img.shields.io/badge/Python_3.9+-3776AB?style=for-the-badge&logo=python&logoColor=white)
![JSON](https://img.shields.io/badge/Veri-JSON-1E293B?style=for-the-badge&logo=json&logoColor=white)
![DOCX & PDF](https://img.shields.io/badge/Çıktı-DOCX_%2B_PDF-F59E0B?style=for-the-badge)
![ATS Friendly](https://img.shields.io/badge/ATS-100%25_Uyumlu-10B981?style=for-the-badge)
![AI Agent Ready](https://img.shields.io/badge/AI_Asistan-Kural_Dahil-6366F1?style=for-the-badge)

<p>
  <strong>Tek bir <code>cv_data.json</code> dosyasından LaTeX kurulumu gerektirmeden, Jake's Resume tasarımında tek sayfalık ATS uyumlu Word ve PDF özgeçmiş üreten Python CLI aracı.</strong>
</p>

<p>
  <a href="#-öne-çıkanlar"><strong>Öne Çıkanlar</strong></a> &nbsp;·&nbsp;
  <a href="#-sistem-mimarisi"><strong>Mimari</strong></a> &nbsp;·&nbsp;
  <a href="#-hızlı-kurulum"><strong>Kurulum &amp; CLI</strong></a> &nbsp;·&nbsp;
  <a href="#-yapay-zekâ-asistan-akışı"><strong>AI Akışı</strong></a>
</p>

<br />

<img src="docs/cv-showcase.svg" alt="JSON'dan Jake's Resume Çıktısına Dönüşüm Önizlemesi" width="100%" />
<sub><strong>Veriden Özgeçmişe Tek Komut</strong> — Yapılandırılmış <code>cv_data.json</code> şeması saniyeler içinde birebir Jake's Resume düzenine dönüşür</sub>

</div>

<br />

## ✨ Öne Çıkanlar

<table>
  <tr>
    <td width="33.3%" valign="top">
      <h3>📄 Birebir Jake's Resume Stili</h3>
      <p>0.5 inç kenar boşlukları, sağa hizalı tarih sekmeleri, yatay bölüm çizgileri ve <strong>Times New Roman</strong> tipografisiyle global teknoloji şirketlerinin tercih ettiği <strong>ATS uyumlu</strong> format.</p>
    </td>
    <td width="33.3%" valign="top">
      <h3>⚡ Sıfır LaTeX, Çift Çıktı</h3>
      <p>Ağır TeX dağıtımları olmadan saf <code>python-docx</code> OOXML motoruyla hem düzenlenebilir <strong><code>.docx</code></strong> hem de Windows Word otomasyonuyla keskin <strong><code>.pdf</code></strong> üretir.</p>
    </td>
    <td width="33.3%" valign="top">
      <h3>🤖 AI Asistan Kuralı Hazır</h3>
      <p><code>.agent/rules/cv-olusturucu.md</code> kuralı sayesinde yapay zekâ kodlama asistanlarıyla doğal sohbet ederek maddelerinizi güçlendirip <code>cv_data.json</code> ve PDF'inizi otomatik güncelleyebilirsiniz.</p>
    </td>
  </tr>
</table>

<br />

## 🏗️ Sistem Mimarisi

<div align="center">
  <img src="docs/architecture.svg" alt="CV Oluşturucu Mimarisi" width="100%" />
</div>

<br />

## ⚡ Hızlı Kurulum

```bash
# 1. Bağımlılıkları yükle
pip install -r requirements.txt

# 2. cv_data.json dosyasını kendi bilgilerinle düzenle ve çalıştır
python generate_cv.py
```

### CLI Seçenekleri

<table>
  <thead>
    <tr>
      <th width="45%" align="left">Komut</th>
      <th width="55%" align="left">Açıklama</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td><code>python generate_cv.py</code></td>
      <td>Varsayılan <code>cv_data.json</code> dosyasından <code>.docx</code> ve <code>.pdf</code> üretir</td>
    </tr>
    <tr>
      <td><code>python generate_cv.py --data benim.json</code></td>
      <td>Belirtilen özel JSON dosyasını kaynak olarak kullanır</td>
    </tr>
    <tr>
      <td><code>python generate_cv.py --output Ad_Soyad_CV</code></td>
      <td>Çıktı dosya adını özelleştirir</td>
    </tr>
    <tr>
      <td><code>python generate_cv.py --no-pdf</code></td>
      <td>Word gerektirmeden tüm işletim sistemlerinde yalnızca <code>.docx</code> üretir</td>
    </tr>
  </tbody>
</table>

<br />

## 🤖 Yapay Zekâ Asistan Akışı

Projeyi AI destekli bir IDE içinde açtığınızda [`.agent/rules/cv-olusturucu.md`](.agent/rules/cv-olusturucu.md) kuralı otomatik devreye girer:
1. Eski CV'nizi, LinkedIn özetinizi veya yaptığınız projeleri sohbete yapıştırın.
2. Asistan maddeleri güçlü mühendislik aksiyon fiilleriyle (TR veya EN) yeniden yazar, `cv_data.json` dosyasını günceller.
3. `generate_cv.py` çalıştırılarak tek sayfalık Word ve PDF çıktısı anında hazırlanır.

<br />

<div align="center">
  <sub>Python 3.9+ · <code>python-docx</code> · Microsoft Word PDF Export (Windows) · Geliştiren: <strong>Yusuf Talha Alişan</strong></sub>
</div>

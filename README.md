# 🔍 Neredeydi

**Windows için Türkçe dosya bulma ve düzenleme uygulaması.**
"O dosyayı nereye kaydetmiştim?" sorusuna saniyeler içinde cevap verir: adında, içinde, hatta fotoğraftaki yazıda arar.

> Her şey yalnızca sizin bilgisayarınızda çalışır. Hiçbir dosya ya da bilgi internete, buluta veya bir yapay zekâ servisine gönderilmez.

---

## ⬇️ İndir ve kullan

1. Sağdaki **[Releases](../../releases/latest)** bölümünden **Neredeydi.zip** dosyasını indirin.
2. Zip'e sağ tıklayıp **Tümünü ayıkla** deyin.
3. **Neredeydi.exe**'ye çift tıklayın. Kurulum gerekmez.

**"Windows bilgisayarınızı korudu" uyarısı çıkarsa:** **Ek bilgi → Yine de çalıştır** deyin. Uygulama dijital olarak imzalanmadığı için bu uyarı normaldir.

**İlk açılışta:** Uygulama diskleri bir kez tarar (genellikle 20–60 saniye) ve belgelerin içini arka planda okur. Bu sırada arama yapabilirsiniz. Sonraki açılışlar çok daha hızlıdır.

**Gereksinim:** Windows 10 veya 11. "E-postayla gönder" özelliği için Outlook kurulu olmalıdır.

---

## ✨ Özellikler

### Arama
- **Konuşur gibi arama:** "geçen ay indirdiğim pdf fatura" gibi yazdıklarınızı tarih, tür ve konum filtresine çevirir.
- **Türkçe karakterden bağımsız:** `sozlesme` yazınca `Sözleşme` de bulunur.
- **"Bunu mu demek istediniz?":** Yazım hatalarını düzeltir.
- **Belgelerin içinde arama:** Word, Excel, PowerPoint, PDF ve metin dosyalarında arar.
- **Resimlerdeki yazıda arama:** Taranmış belgelerde ve ekran görüntülerinde Windows'un yerleşik yazı tanıma özelliğini kullanır.
- **Arama ifadeleri:**

| İfade | Ne yapar |
|---|---|
| `fatura -taslak` | Hariç tutma: "taslak" geçmeyen faturalar |
| `teklif \| sözleşme` | Veya: ikisinden biri geçenler |
| `"proje yönetimi"` | Tam ifade |
| `uz:pdf,docx` | Uzantıya göre süzme |
| `boyut:>10mb` | Boyuta göre süzme |
| `klasör:muhasebe` | Klasör adına göre süzme |

- **Canlı takip:** Yeni indirilen ya da kaydedilen dosyalar birkaç saniyede aranabilir olur.
- **Kayıtlı aramalar, sık açılanlar, son açılanlar, zaman tüneli.**

### Dosyalarla iş görme
- **Belge karşılaştırma:** İki belge (ya da bir belgenin iki sürümü) arasında eklenen, silinen ve değişen yazıyı gösterir.
- **PDF araçları:** PDF birleştirme, sayfa ayırma, fotoğraflardan PDF yapma.
- **Resim küçültme:** WhatsApp ve e-posta için resimleri küçültür.
- **Toplu yeniden adlandırma:** Yeni adları önceden gösterir.
- **ZIP yapma, bir klasörde toplama** (kopyalama ya da taşıma).
- **E-postayla gönderme:** Seçili dosyalar ekli bir Outlook taslağı açar.
- **Yazdırma.**
- **Metni kopyalama:** Belgenin ya da resimdeki yazının tamamını panoya alır.

### Düzen ve temizlik
- **Kopya dosyalar ve benzer fotoğraflar:** Aynı karenin küçültülmüş ya da yeniden kaydedilmiş kopyalarını ve seri çekimleri bulur.
- **Disk alanı analizi:** Hangi klasörün ve hangi dosya türünün ne kadar yer kapladığını gösterir.
- **Temizlik:** Boş klasörleri, bozuk kısayolları ve eski geçici dosyaları bulur.
- **Düşük disk alanı uyarısı.**
- **İndirilenler klasörünü türlere göre, fotoğrafları yıl ve aya göre düzenler.**

### Kayıp dosyalar
- **Silinen dosyalar:** Geri Dönüşüm Kutusu'ndakileri asıl adlarıyla bulur ve asıl yerlerine geri yükler.
- **Kaybolan ve taşınan dosyalar:** Adı değişen ya da başka klasöre taşınan dosyanın yeni yerini bulur.
- **Nereden indirdim?:** Dosyanın indirildiği siteyi gösterir.
- **Klasör karşılaştırma ve yedek tamamlama:** Yedekte eksik olan dosyaları gösterir ve tek tıkla kopyalar.

### Kişisel düzen
- Yıldız, etiket, **dosyaya not** ve **hatırlatma** ("Bu faturayı Pazartesi hatırlat").

### Güvenlik
- Silme işlemleri Geri Dönüşüm Kutusu'na gider; hiçbir dosya kalıcı olarak silinmez.
- Taşıma, yeniden adlandırma ve düzenleme işlemlerinin hepsi **Geri al** ile geri alınabilir.
- Sistem ve program dosyalarına dokunulmaz.

---

## 🔒 Gizlilik

- Dosya listesi, belge içerikleri, notlar ve hatırlatmalar yalnızca `%LOCALAPPDATA%\DosyaBulucu` klasöründe saklanır.
- Uygulama yalnızca bilgisayarın içinden (`127.0.0.1`) erişilebilen, her açılışta rastgele bir anahtarla korunan yerel bir sunucu kullanır.
- İnternete yalnızca siz bir fotoğrafın konumunu "Haritada göster" ile açtığınızda çıkılır.

---

## 🛠️ Kaynak koddan çalıştırma

[Python 3.10+](https://www.python.org/downloads/) gerekir.

```bat
pip install -r requirements.txt
pythonw neredeydi.pyw
```

ya da `Neredeydi.bat` dosyasına çift tıklayın.

### Exe oluşturma

```bat
build.bat
```

Çıktı: `dist\Neredeydi.exe`

### Yapı

| Dosya | Görevi |
|---|---|
| `neredeydi.pyw` | Tarama, dizin (SQLite), arama, belge okuma ve yerel sunucu |
| `arayuz.html` | Arayüz; Edge'in uygulama penceresinde açılır |
| `neredeydi.ico` | Uygulama simgesi |

---

## 📄 Lisans

[MIT](LICENSE): Özgürce kullanabilir, değiştirebilir ve paylaşabilirsiniz.

Geri bildirim ve hata bildirimleri için **[Issues](../../issues)** bölümünü kullanabilirsiniz. 🙏

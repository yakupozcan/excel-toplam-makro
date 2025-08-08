# **Excel \- Otomatik Ara Toplam Raporlama Aracı**

Bu araç, büyük Excel dosyalarındaki tarih bazlı verileri analiz ederek, her günün toplamını otomatik olarak hesaplayan ve kaynak dosyaya yeni satırlar olarak işleyen bir VBA otomasyon aracıdır.

Kullanıcı dostu arayüzü sayesinde, kopyala-yapıştır gibi manuel işlemlere gerek kalmadan, milyonlarca satırlık verilerde bile hızlı ve güvenli bir şekilde günlük ara toplamlar oluşturulabilir.

## **Ekran Görüntüsü**

<img width="650" height="580" alt="image" src="https://github.com/user-attachments/assets/fafe470d-a4a5-4422-a6da-ed99c63ae8e3" />


## **Özellikler**

* Kullanıcı dostu arayüz ile kolay kullanım.  
* Açık olan herhangi bir Excel dosyası ve sayfası üzerinde çalışabilme.  
* Tarih ve Tutar sütunlarını dinamik olarak seçme imkanı.  
* Belirli bir tarih aralığını veya dosyadaki tüm tarihleri işleme seçeneği.  
* Kopyala-yapıştır gerektirmeden, büyük verilerde bile hızlı ve güvenli çalışma.  
* Herhangi bir Excel dosyasında kalıcı olarak kullanmak için **Eklenti (.xlam)** formatı.

* <img width="1074" height="880" alt="image" src="https://github.com/user-attachments/assets/d3be4dba-acb9-4d07-907b-8ecc5f5cd253" />


## **Nasıl Kullanılır?**

Bu projeyi kullanmanın üç yolu vardır:

### **1\. Hızlı Başlangıç (.xlsm Dosyası)**

Projeyi hızlıca denemek için en kolay yöntem budur.

1. **Kitap1Makro Deneme.xlsm** dosyasını indirin.  
2. Dosyayı açın ve üstteki sarı uyarı çubuğunda \*\*"İçeriği Etkinleştir"\*\*e tıklayın.  
3. Sayfadaki "Raporu Başlat" düğmesine tıklayarak test verisi üzerinde deneyin.

### **2\. Kalıcı Kurulum (Tavsiye Edilen Yöntem)**

Aracı kendi Excel'inize kalıcı bir özellik olarak eklemek için bu adımları izleyin.

1. **Eklenti** klasöründeki **makro.xlam** dosyasını indirin.  
2. İndirdiğiniz dosyaya çift tıklayarak Excel'de açın.  
3. Excel'de Dosya \> Seçenekler \> Eklentiler'e gidin.  
4. Alttaki "Yönet:" kısmında "Excel Eklentileri" seçiliyken Git...'e basın.  
5. Açılan listede GunlukRaporlamaEklentisi'nin yanındaki kutucuğu **işaretleyip Tamam deyin.**  
6. **(Önerilir)** Araca hızlı erişmek için, Dosya \> Seçenekler \> Hızlı Erişim Araç Çubuğu'na gidin. "Komutları seçin:" listesinden "Makrolar"ı seçin, RaporUygulamasiniBaslat'ı bulup Ekle \>\> düğmesine basın ve Tamam deyin. Artık Excel'in en tepesinde aracınızı çalıştıracak bir düğmeniz var.

### **3\. Geliştiriciler İçin (Kaynak Koddan Kurulum)**

Projeyi kendi VBA ortamınızda kurmak veya kodları incelemek için:

1. KaynakKodlar klasöründeki .bas ve .frm dosyalarını indirin.  
2. Kendi .xlsm dosyanızda ALT+F11 ile VBA Düzenleyici'yi açın.  
3. File \> Import File... menüsü ile önce **Module1.bas** dosyasını, sonra **frmReportOptions.frm** dosyasını projenize dahil edin.
4. Form dizaynını kendiniz oluşturun, kodlarda kullanılan bileşenler tabloda yer alıyor.

Element Türü	(Name) Özelliği
| Element Türü | (Name) Özelliği |
| :--- | :--- |
| `UserForm` | `frmReportOptions` |
| `ComboBox` | `cmbWorkbook` |
| `ComboBox` | `cmbSheet` |
| `ComboBox` | `cmbDateColumn` |
| `ComboBox` | `cmbAmountColumn` |
| `CheckBox` | `chkAllDates` |
| `TextBox` | `txtStartDate` |
| `TextBox` | `txtEndDate` |
| `CommandButton` | `btnCreateReport` |
| `CommandButton` | `btnClose` |

## **Gereksinimler**

* Microsoft Excel 2010 ve üzeri (Windows)

## **Lisans**

Bu proje MIT Lisansı altında lisanslanmıştır. Kısacası, kodu istediğiniz gibi kullanabilir, değiştirebilir ve dağıtabilirsiniz.

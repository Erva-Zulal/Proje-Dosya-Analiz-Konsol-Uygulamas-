using System;
using Spire.Doc;
using System.IO;
using System.Linq;
using UglyToad.PdfPig;
using System.Windows.Forms;
using UglyToad.PdfPig.Content;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using System.Runtime.Remoting.Messaging;
using DocumentFormat.OpenXml.Wordprocessing;



namespace ConsoleApp2
{
    internal class Program
    {

        [STAThread]  // MUTLAKA GEREKLİ.
        static void Main(string[] args)//WinForms bileşenlerinin çalışması için gerekli.
        #region BAŞLANGIÇ:Dosya Seçme Uyarı Kodu:
        {
            //Dosya seçme ekranı oluşturuluyor
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            OpenFileDialog dialog = new OpenFileDialog();
            dialog.Title = "Bir dosya seçin";//Kullanıcının göreceği başlık.
            dialog.Filter = "Tüm Dosyalar|*.*";

            DialogResult result = dialog.ShowDialog();//Dialog kutusu kullanıcıya gösterilir.

            if (result != DialogResult.OK)
            {
                Console.WriteLine("Herhangi bir dosya seçilmedi, lütfen dosya seçin!");//Kullanıcı dosya seçmeden ekranı kapatır ise gelecek uyarı.
                return;
            }

            string filePath = dialog.FileName;//Seçilen dosyanın tam yolu.
            string fileExtension = Path.GetExtension(filePath).ToLower();


            if (!File.Exists(filePath))//Dosya gerçekten mevcut mu diye kontrol sağlanır.
            {
                Console.WriteLine("HATA! Dosya bulunamadı!");//Bulunamaz veya yok ise bu uyarı gelir.
                return;
            }

            if (fileExtension != ".txt" && fileExtension != ".pdf" && fileExtension != ".docx")
            {
                Console.WriteLine("UYARI: Sadece .txt, .docx, .pdf uzantılı dosyalar geçerlidir!");
                return;
            }


            Console.WriteLine("Dosya başarıyla seçildi: " + filePath);

            string content = FileReader.ReadFile(filePath);//Seçilen dosyanın içeriğini okur.
            FileReader.AnalyzeContent(content);//Dosya analizi başlar.

            Console.ReadLine();//Konsol kapanmasın diye.

        }
        #endregion

        #region Dosya Uzantı Kodları:
        public static class FileReader//.txt, .docx, .pdf dosyalrını okuyan merkezi bir sınıf.
        {
            public static string ReadFile(string path)//Dosya türünü tespit ederek doğru okuma yöntemini çağırır.
            {
                string ext = Path.GetExtension(path).ToLower();//Uzantı büyük harf veya küçük harf ilede olsa ikisinide hatayı engelleyip okumaya yarar.

                if (ext == ".txt")
                {
                    return string.Join(Environment.NewLine, File.ReadLines(path));//Satır satır okur.Okunan satırları tek bir string haline getirir.
                }
                else if (ext == ".docx")
                {
                    Spire.Doc.Document doc = new Spire.Doc.Document();//Docx dosyasını okuyacak Document nesnesi oluşturur.
                    doc.LoadFromFile(path);//Verilen dosya  yolu kullanılarak .docx dosyası yüklenir.
                    return doc.GetText();// Dsoayda ki tüm metni düz yazı olarak alır.
                }
                else if (ext == ".pdf")
                {
                    using (var pdf = PdfDocument.Open(path))//Dosyayı açar ve okur.
                    {
                        string text = "";//Okunan pdf metinlerini tutacak bir string değişkeni oluşturur.
                        foreach (var page in pdf.GetPages())//Tüm pdf sayfalarını sırayla okur.
                        {
                            text += page.Text + Environment.NewLine;//Tüm sayfalarda ki metni ekler, sayfa arasında boşluk bırakmaz.
                        }
                        return text;//Tüm sayfalardan elde edilen metni görür.
                    }
                }
                else
                {
                    return "Desteklenmeyen dosya türü!";
                }
            }
            #endregion

        #region Dosya Okunurken Hata Çıktısı Kodu:
            public static void TryRead(string path)
            {
                try
                {
                    string content = File.ReadAllText(path);//Dosyayı okur sorun oluşur ise mesaj gönderir.
                }
                catch (Exception ex) // ex sadece burada kullanılabilir
                {
                    Console.WriteLine("Dosya okunurken hata oluştu: " + ex.Message);
                }
            }
            #endregion

        #region OpenFileDialog Kodu:
            //Kullanıcıdan dosya seçmesini ister
           //Kullanıcı bir dosya seçip daha sonra ok derse dosyanın ta yolunu görür
          //Seçilmez ise Null döner.
            private static string SelectFileWithDialog()
            {
                using (OpenFileDialog openFileDialog = new OpenFileDialog())
                {
                    openFileDialog.Title = "Dosya Seç";//Pencere başlığı
                    openFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);//vVarsayılan klasör.

                    if (openFileDialog.ShowDialog() == DialogResult.OK)
                        return openFileDialog.FileName;//Seçilen dosyanın yolunu döndürür.
                }
                return null;//Hiçbir şey seçilmediği takdirde null döner.
            }
            #endregion

        #region DOCX Okuyucu:
            static string ReadDocxContent(string filePath) //Verilen .docx dosyasını açar ve içindeki bütün metni düz yazı haline getirir.
            {
                using (WordprocessingDocument doc = WordprocessingDocument.Open(filePath, false))//WordprocessingDocument.Open->.docx dosyasının okuma modunda açar.
                {
                    return doc.MainDocumentPart.Document.Body.InnerText;//Body.InnerText->Dosyanın içinde ki metni toplar.
                }
            }
            #endregion

        #region PDF Okuyucu:
            static string ReadPdfContent(string filePath)//Verilen .pdf dosyasını açar ve içindeki bütün metni düz yazı haline getirir.
            {
                using (WordprocessingDocument pdf = WordprocessingDocument.Open(filePath, false))//WordprocessingDocument.Open->.pdf dosyasının okuma modunda açar.
                {
                    return pdf.MainDocumentPart.Document.Body.InnerText;//Body.InnerText->Dosyanın içinde ki metni toplar.
                }
            }
            #endregion

        #region Kelime Sayısına Dahil Edilmeyecekler:
            static readonly HashSet<string> Conjunctions = new HashSet<string>
            // Analiz sırasında sayılmayacak kelimeleri tutan liste.
           // Bağlaçlar, tek harfler ve rakamlar bu listede yer alır.
          // FilteredWords oluşturulurken bu kelimeler çıkarılır.
            {
                "ve", "veya", "ya", "ya da", "yahut", "ile", "ile de", "hem", "hem de", "ne", "ne de", "ama", "fakat", "lakin", "ancak", "oysa",
                "oysa ki", "halbuki", "yalnız", "yani", "mesela", "örneğin", "zira", "çünkü", "madem", "mademki", "şayet", "şu halde",
                "binaenaleyh", "oysa", "keza", "üzere", "belki", "hatta", "dahi", "gerek", "gerekse", "ister", "isterse", "de", "da", "ki",
                "a", "A", "b", "B", "c", "C", "ç", "Ç", "d", "D", "e", "E", "f", "F", "g", "G", "ğ", "Ğ", "h", "H", "ı", "I", "i", "İ", "j",
                "J", "k", "K", "l", "L", "m", "M", "n", "N", "o", "O", "ö", "Ö", "p", "P", "r", "R", "s", "S", "ş", "Ş", "t", "T", "u", "U",
                "ü", "Ü", "v", "V", "y", "Y", "z", "Z", "q", "Q", "w", "W", "x", "X" ,"1", "2", "3", "4", "5", "6", "7", "8", "9", "10",
                "11", "12", "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23", "24", "25", "26", "27", "28", "29", "30",
                "31", "32", "33", "34", "35", "36", "37", "38", "39", "40", "41", "42", "43", "44", "45", "46", "47", "48", "49", "50",
                "51", "52", "53", "54", "55", "56", "57", "58", "59", "60", "61", "62", "63", "64", "65", "66", "67", "68", "69", "70",
                "71", "72", "73", "74", "75", "76", "77", "78", "79", "80", "81", "82", "83", "84", "85", "86", "87", "88", "89", "90",
                "91", "92", "93", "94", "95", "96", "97", "98", "99", "100"
            };
            #endregion

        #region SON:Kelime Tekrarı Sayaç Oluşturma:
            public static void AnalyzeContent(string content)
            {
                string[] words = Regex.Split(content.ToLower(), @"\W+")//Tüm metni küçük harfe çevirir ve kelimelere ayırır.(harf dışı karakterli ayrı kabul eder.)
                                      .Where(w => !string.IsNullOrEmpty(w))
                                      .ToArray();

                var filteredWords = words.Where(w => !Conjunctions.Contains(w)).ToArray();//Bağlaçlar ve gereksiz kelimeleri çıkarır.

                int uniqueWordCount = filteredWords.Distinct().Count();//Tekrarlanmayan, benzersiz kelime sayısını hesaplar.

                var repeatedWords = filteredWords//Tekrar eden kelimeleri gruplar kaç defa geçtiğini sayar ve azdan çoğ doğru sıralayarak verir.
                    .GroupBy(w => w)
                    .Where(g => g.Count() > 1)
                    .OrderByDescending(g => g.Count())
                    .ToDictionary(g => g.Key, g => g.Count());

                var punctuationMarks = Regex.Matches(content, @"[.,;:!?()""'“”‘’]")//Noktalama işaretlerini bulur ve kaç kez kullanıldığını sayar.
                                            .Cast<Match>()
                                            .GroupBy(m => m.Value)
                                            .ToDictionary(g => g.Key, g => g.Count());

                Console.WriteLine($"Toplam farklı kelime sayısı: {uniqueWordCount}");//Sonuçları ekrana yazdırır.

                Console.WriteLine("\nTekrar eden kelimeler:");
                foreach (var word in repeatedWords)
                    Console.WriteLine($"- {word.Key}: {word.Value} kez");

                Console.WriteLine("\nNoktalama işaretleri:");
                foreach (var p in punctuationMarks)
                    Console.WriteLine($"- '{p.Key}': {p.Value} kez");

                #endregion
            }
        }
    }
}

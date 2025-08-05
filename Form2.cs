using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
// System.Data.OleDb kütüphnaesi
using System.Data.OleDb;
// System.Text.RegularExpressions(Regex) kütüphanesi
using System.Text.RegularExpressions;
// Giriş çıkış işlemleri için gerekli kütüphane
using System.IO;

namespace personel_takip1
{
    public partial class Form2 : Form
    {
        public Form2()
        {
            InitializeComponent();
        }

        // Veri tabanı dosya yolu ve provider nesnesi tanımlanması
        OleDbConnection baglantim = new OleDbConnection
            ("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\\Users\\Vexy\\Desktop\\visual_programming\\projesel_mevzular\\personel_takip1\\bin\\Debug\\personel.accdb");

        private void kullanicilari_goster()
        {
            // Kullanıcıları listeleme
            try
            {
                baglantim.Open(); // Veri tabanına bağlantı açma
                OleDbDataAdapter kullanicilari_listele = new OleDbDataAdapter
                    ("select tcno AS[TC KİMLİK NO], ad AS[ADI], soyad AS[SOYADI],yetki AS[YETKİ], kullaniciadi AS[KULLANICI ADI], parola AS[PAROLA]" +
                    "from kullanicilar Order by ad ASC", baglantim);
                DataSet dshafiza = new DataSet(); // Veri seti oluşturma
                kullanicilari_listele.Fill(dshafiza); // Sorgudan verileri veri setine doldurma                                
                dataGridView1.DataSource = dshafiza.Tables[0]; // DataGridView'e veri setini atama
                baglantim.Close(); // Veri tabanı bağlantısını kapatma
            }
            catch (Exception hatamesaji)
            {
                // Hata mesajı
                MessageBox.Show(hatamesaji.Message,"Personel Takip Sistemi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                baglantim.Close();
                
            }
        }

        private void personelleri_göster()
        {
            // Personelleri listeleme
            try
            {
                baglantim.Open(); // Veri tabanına bağlantı açma
                OleDbDataAdapter personelleri_listele = new OleDbDataAdapter
                    ("select tcno AS[TC KİMLİK NO], ad AS[ADI], soyad AS[SOYADI]," +
                    "cinsiyet AS[CİNSİYETİ], " +
                    "egitim AS[EĞİTİM DURUMU], " +
                    "dogumtarihi AS[DOĞUM TARİHİ], gorevi AS[GÖREVİ], " +
                    "gorevyeri AS[GÖREV YERİ]," +
                    " maasi AS[MAAŞI] from personeller Order By ad ASC", baglantim);
                DataSet dshafiza = new DataSet(); // Veri seti oluşturma
                personelleri_listele.Fill(dshafiza); // Sorgudan verileri veri setine doldurma                                
                dataGridView2.DataSource = dshafiza.Tables[0]; // DataGridView'e veri setini atama
                baglantim.Close(); // Veri tabanı bağlantısını kapatma
            }
            catch (Exception hatamesaji)
            {
                // Hata mesajı
                MessageBox.Show(hatamesaji.Message, "Personel Takip Sistemi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                baglantim.Close();

            }
        }

        private void Form2_Load(object sender, EventArgs e)
        {
            //Form2 ayarları
            pictureBox1.Height = 158;
            pictureBox1.Width = 150;
            pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
            
            try
            {
                pictureBox1.Image = Image.FromFile(Application.StartupPath + "\\kullaniciresimler\\" + Form1.tcno + ".png");



            }
            catch (Exception)
            {
                pictureBox1.Image = Image.FromFile(Application.StartupPath + "\\kullaniciresimler\\none.png");
            }
          // Kullanıcı İşlemleri Sekmesi
          this.Text = "YÖNETİCİ İŞLEMLERİ";
            label12.ForeColor = Color.DarkRed;
            label12.Text = Form1.adi + " " + Form1.soyadi;
            textBox1.MaxLength =11; // TC Kimlik No için maksimum karakter sayısı
            textBox4.MaxLength = 8; // Kullanıcı adı için maksimum karakter sayısı
            toolTip1.SetToolTip(this.textBox1, "TC Kimlik No 11 karakter olmalı!");
            radioButton1.Checked = true; // Default olarak yönetici seçili  

            textBox2.CharacterCasing = CharacterCasing.Upper; // ad için büyük harf
            textBox3.CharacterCasing = CharacterCasing.Upper; // soyad için büyük harf
            textBox5.MaxLength = 10; // Parola için maksimum karakter sayısı
            textBox6.MaxLength = 10;
            progressBar1.Maximum = 100; // ProgressBar maksimum değeri
            progressBar1.Value = 0; // ProgressBar başlangıç değeri
            kullanicilari_goster(); // Kullanıcıları listeleme

            //Personel İşlemleri Sekmesi
            pictureBox2.SizeMode = PictureBoxSizeMode.StretchImage; //Resmi boyutlandırma
            pictureBox2.Width = 100;
            pictureBox2.Height = 100;
            pictureBox2.BorderStyle = BorderStyle.Fixed3D;
            maskedTextBox1.Mask="00000000000"; // TC Kimlik No için maske
            maskedTextBox2.Mask = "LL?????????????????????????";
            maskedTextBox3.Mask = "LL?????????????????????????";
            maskedTextBox4.Mask = "0000";
            maskedTextBox2.Text.ToUpper(); // Ad için büyük harf
            maskedTextBox3.Text.ToUpper(); // Soyad için büyük harf

            comboBox1.Items.Add("İlkokul");
            comboBox1.Items.Add("Lise");
            comboBox1.Items.Add("Önlisans");
            comboBox1.Items.Add("Lisans");
            comboBox1.Items.Add("Yükseklisans");

            comboBox2.Items.Add("Yönetici");
            comboBox2.Items.Add("Memur");
            comboBox2.Items.Add("Şöfor");
            comboBox2.Items.Add("Aşçı");
            comboBox2.Items.Add("Bahçıvan");

            comboBox3.Items.Add("ARGE");
            comboBox3.Items.Add("Bilgi İşlem");
            comboBox3.Items.Add("Düşün Emekçisi");
            comboBox3.Items.Add("Üretim");
            comboBox3.Items.Add("Nakliye");

            DateTime zaman = DateTime.Now; // Şu anki tarih ve saat
            int yil = int.Parse(zaman.ToString("yyyy")); // Yıl
            int ay = int.Parse(zaman.ToString("MM")); // Ay
            int gun = int.Parse(zaman.ToString("dd")); // Gün   

            dateTimePicker1.MinDate = new DateTime(1960, 1, 1); // Doğum tarihiiçin mintarih
            dateTimePicker1.MaxDate = new DateTime(yil-18, ay, gun); // Doğum tarihi için maxtarih

            radioButton3.Checked = true;


        }

        private void tabPage2_Click(object sender, EventArgs e)
        {

        }
    }
}

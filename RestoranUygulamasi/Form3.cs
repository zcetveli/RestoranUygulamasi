using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Reflection.Emit;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Button;

namespace RestoranUygulamasi
{
    public partial class Form3 : Form
    {
        public Form3()
        {
            InitializeComponent();
        }
        SqlConnection baglanti=new SqlConnection("Data Source=DESKTOP-EL49VF8\\ZEYNEP;Initial Catalog=Restoran;Integrated Security=True;TrustServerCertificate=True");
        void listele()//Geriye değer döndürmeyen metot
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da = new SqlDataAdapter("Select * From YemekSiparis", baglanti);
            da.Fill(dt);
            dataGridView1.DataSource = dt;
        }
        private void button1_Click(object sender, EventArgs e)
        {
            listele();
        }

        private void button2_Click(object sender, EventArgs e)
        {
           
            baglanti.Open();
            SqlCommand komut = new SqlCommand("insert into YemekSiparis(MasaNo,Biftek,DanaCarpaccio," +
                "DanaFume,TacoBurger,Burrata,RokaSal,YunanSal,KasikSal,SoganCicegi,Mantar," +
                "BakedPotato,KutuIcecek,Su,Ayran,Toplam) " +
                "values(@p15,@p1,@p2,@p3,@p4,@p5,@p6,@p7,@p8,@p9,@p10,@p11,@p12,@p13,@p14,@p16)",
                baglanti);
            //komut ile ilgili kullandığımız sütunlara eklemeleri yapmak için aşağıdaki şekilde giriş yapıyoruz.
            komut.Parameters.AddWithValue("@p1", Convert.ToDouble(numericUpDown1.Text));
            komut.Parameters.AddWithValue("@p2", Convert.ToDouble(numericUpDown2.Text));
            komut.Parameters.AddWithValue("@p3", Convert.ToDouble(numericUpDown3.Text));
            komut.Parameters.AddWithValue("@p4", Convert.ToDouble(numericUpDown4.Text));
            komut.Parameters.AddWithValue("@p5", Convert.ToDouble(numericUpDown5.Text));
            komut.Parameters.AddWithValue("@p6", Convert.ToDouble(numericUpDown7.Text));
            komut.Parameters.AddWithValue("@p7", Convert.ToDouble(numericUpDown8.Text));
            komut.Parameters.AddWithValue("@p8", Convert.ToDouble(numericUpDown9.Text));
            komut.Parameters.AddWithValue("@p9", Convert.ToDouble(numericUpDown10.Text));
            komut.Parameters.AddWithValue("@p10",Convert.ToDouble(numericUpDown11.Text));
            komut.Parameters.AddWithValue("@p11", Convert.ToDouble(numericUpDown12.Text));
            komut.Parameters.AddWithValue("@p12", Convert.ToDouble(numericUpDown13.Text));
            komut.Parameters.AddWithValue("@p13", Convert.ToDouble(numericUpDown14.Text));
            komut.Parameters.AddWithValue("@p14", Convert.ToDouble(numericUpDown15.Text));
            komut.Parameters.AddWithValue("@p15", Convert.ToInt32(numericUpDown6.Text));
            double toplamTutar = 0;
            toplamTutar += (double)numericUpDown1.Value * 650;
            toplamTutar += (double)numericUpDown2.Value * 1250;
            toplamTutar += (double)numericUpDown3.Value * 800;
            toplamTutar += (double)numericUpDown4.Value * 400;
            toplamTutar += (double)numericUpDown5.Value * 1200;
            toplamTutar += (double)numericUpDown7.Value * 375;
            toplamTutar += (double)numericUpDown8.Value * 600;
            toplamTutar += (double)numericUpDown9.Value * 475;
            toplamTutar += (double)numericUpDown10.Value * 350;
            toplamTutar += (double)numericUpDown11.Value * 400;
            toplamTutar += (double)numericUpDown12.Value * 600;
            toplamTutar += (double)numericUpDown13.Value * 150;
            toplamTutar += (double)numericUpDown14.Value * 75;
            toplamTutar += (double)numericUpDown15.Value * 100;
            label2.Text = toplamTutar.ToString("C"); // "C" = Para formatı (₺ gibi)
            komut.Parameters.AddWithValue("@p16", toplamTutar);
            komut.ExecuteNonQuery();//SQL sorgumuzu çalıştırmak için kullanılır.
            //Kullanılmadığında hata vermez ama sorgunuzda kullandığınız kodları çalıştırmaz.
            baglanti.Close();
            MessageBox.Show("Masanın siparişi listeye eklenmiştir.", "Sipariş", MessageBoxButtons.OK, MessageBoxIcon.Information);
            listele();
        }

        private void dataGridView1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            int secilen = dataGridView1.SelectedCells[0].RowIndex;
            textBox2.Text = dataGridView1.Rows[secilen].Cells[0].Value.ToString();
            numericUpDown6.Text = dataGridView1.Rows[secilen].Cells[1].Value.ToString();
            // Eğer textBox3 yerine numericUpDown1 kullanıyorsanız:
            numericUpDown1.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[2].Value);
            numericUpDown2.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[3].Value);
            numericUpDown3.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[4].Value);
            numericUpDown4.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[5].Value);
            numericUpDown5.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[6].Value);
            numericUpDown7.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[7].Value);
            numericUpDown8.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[8].Value);
            numericUpDown9.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[9].Value);
            numericUpDown10.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[10].Value);
            numericUpDown11.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[11].Value);
            numericUpDown12.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[12].Value);
            numericUpDown13.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[13].Value);
            numericUpDown14.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[14].Value);
            numericUpDown15.Value = Convert.ToDecimal(dataGridView1.Rows[secilen].Cells[15].Value);
            label2.Text = dataGridView1.Rows[secilen].Cells[16].Value.ToString();

        }

        private void button3_Click(object sender, EventArgs e)
        {
            baglanti.Open();
            SqlCommand komutsil = new SqlCommand("delete from YemekSiparis Where Yemek_Id=@k1", baglanti);
            komutsil.Parameters.AddWithValue("@k1", Convert.ToInt32(textBox2.Text));
            komutsil.ExecuteNonQuery();
            baglanti.Close();
            MessageBox.Show("Sipariş silindi", "Sipariş", MessageBoxButtons.OK, MessageBoxIcon.Information);
            listele();
        }

        private void button4_Click(object sender, EventArgs e)
        {
            try
            {
                baglanti.Open();
                SqlCommand komut = new SqlCommand("Update YemekSiparis Set MasaNo=@p15,Biftek=@p1,DanaCarpaccio=@p2,DanaFume=@p3,TacoBurger=@p4,Burrata=@p5,RokaSal=@p6,YunanSal=@p7,KasikSal=@p8,SoganCicegi=@p9,Mantar=@p10,BakedPotato=@p11,KutuIcecek=@p12,Su=@p13,Ayran=@p14,Toplam=@p16 where Yemek_Id=@p17", baglanti);
                komut.Parameters.AddWithValue("@p1", Convert.ToDouble(numericUpDown1.Text));
                komut.Parameters.AddWithValue("@p2", Convert.ToDouble(numericUpDown2.Text));
                komut.Parameters.AddWithValue("@p3", Convert.ToDouble(numericUpDown3.Text));
                komut.Parameters.AddWithValue("@p4", Convert.ToDouble(numericUpDown4.Text));
                komut.Parameters.AddWithValue("@p5", Convert.ToDouble(numericUpDown5.Text));
                komut.Parameters.AddWithValue("@p6", Convert.ToDouble(numericUpDown7.Text));
                komut.Parameters.AddWithValue("@p7", Convert.ToDouble(numericUpDown8.Text));
                komut.Parameters.AddWithValue("@p8", Convert.ToDouble(numericUpDown9.Text));
                komut.Parameters.AddWithValue("@p9", Convert.ToDouble(numericUpDown10.Text));
                komut.Parameters.AddWithValue("@p10", Convert.ToDouble(numericUpDown11.Text));
                komut.Parameters.AddWithValue("@p11", Convert.ToDouble(numericUpDown12.Text));
                komut.Parameters.AddWithValue("@p12", Convert.ToDouble(numericUpDown13.Text));
                komut.Parameters.AddWithValue("@p13", Convert.ToDouble(numericUpDown14.Text));
                komut.Parameters.AddWithValue("@p14", Convert.ToDouble(numericUpDown15.Text));
                if (!string.IsNullOrWhiteSpace(numericUpDown6.Text))
                {
                    komut.Parameters.AddWithValue("@p15", Convert.ToInt32(numericUpDown6.Text));
                }
                else
                {
                    komut.Parameters.AddWithValue("@p15", DBNull.Value); // veya 0
                }

                double toplamTutar = 0;
                toplamTutar += (double)numericUpDown1.Value * 650;
                toplamTutar += (double)numericUpDown2.Value * 1250;
                toplamTutar += (double)numericUpDown3.Value * 800;
                toplamTutar += (double)numericUpDown4.Value * 400;
                toplamTutar += (double)numericUpDown5.Value * 1200;
                toplamTutar += (double)numericUpDown7.Value * 375;
                toplamTutar += (double)numericUpDown8.Value * 600;
                toplamTutar += (double)numericUpDown9.Value * 475;
                toplamTutar += (double)numericUpDown10.Value * 350;
                toplamTutar += (double)numericUpDown11.Value * 400;
                toplamTutar += (double)numericUpDown12.Value * 600;
                toplamTutar += (double)numericUpDown13.Value * 150;
                toplamTutar += (double)numericUpDown14.Value * 75;
                toplamTutar += (double)numericUpDown15.Value * 100;
                label2.Text = toplamTutar.ToString("C"); // "C" = Para formatı (₺ gibi)
                komut.Parameters.AddWithValue("@p16", toplamTutar);
                komut.Parameters.AddWithValue("@p17", Convert.ToInt32(textBox2.Text));
                komut.ExecuteNonQuery();
                baglanti.Close();
                MessageBox.Show("Siparişiniz Güncellendi", "Sipariş", MessageBoxButtons.OK, MessageBoxIcon.Information);
                listele();
            }
            catch(Exception ex)
            {
                MessageBox.Show("Sipariş güncellenirken bir hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);

            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            numericUpDown6.Text = "";
            textBox2.Text = "";
            label2.Text = "";
            foreach (Control ctrl in this.Controls)
            {
                if (ctrl is NumericUpDown nud)
                {
                    nud.Value = 0;
                }
            }


        }
    }
}

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Lab11_OOP_Kravchenko
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void False(object sender, EventArgs e)
        {

        }

        private void Form1_Load(object sender, EventArgs e)
        {
            try
            {

                oleDbConnection1.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + Application.StartupPath + "\\Geo.accdb";

                dataSet11.Clear();
                oleDbDataAdapter1.Fill(dataSet11, "geo_objects");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Помилка завантаження даних: " + ex.Message);
            }
        }

        private void buttonSearch_Click(object sender, EventArgs e)
        {
            try
            {
                string n = textBoxName.Text.Trim();
                string t = textBoxType.Text.Trim();
                string c = textBoxCountry.Text.Trim();
                string d = textBoxDescription.Text.Trim();

                string f = "";
                if (n != "" && n != "Назва") f += string.Format("name LIKE '%{0}%'", n);

                if (t != "" && t != "Тип")
                {
                    if (f != "") f += " AND ";
                    f += string.Format("type LIKE '%{0}%'", t);
                }

                if (c != "" && c != "Країна")
                {
                    if (f != "") f += " AND ";
                    f += string.Format("country LIKE '%{0}%'", c);
                }

                if (d != "" && d != "Опис")
                {
                    if (f != "") f += " AND ";
                    f += string.Format("description LIKE '%{0}%'", d);
                }

                dataSet11.Tables["geo_objects"].DefaultView.RowFilter = f;
                dataGridView1.DataSource = dataSet11.Tables["geo_objects"].DefaultView;

                if (dataGridView1.Rows.Count > 0 && dataGridView1.Rows[0].Cells[5].Value != null)
                {
                    string imgName = dataGridView1.Rows[0].Cells[5].Value.ToString();
                    string path = Application.StartupPath + "\\" + imgName;

                    if (System.IO.File.Exists(path))
                    {
                        if (pictureBox1.Image != null) pictureBox1.Image.Dispose();
                        pictureBox1.Image = Image.FromFile(path);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Помилка: " + ex.Message);
            }
        }

        private void buttonAdd_Click(object sender, EventArgs e)
        {
            DataRow newRow = dataSet11.Tables["geo_objects"].NewRow();

            newRow["name"] = textBoxName.Text;
            newRow["type"] = textBoxType.Text;
            newRow["country"] = textBoxCountry.Text;
            newRow["description"] = textBoxDescription.Text;
            newRow["img"] = textBoxImg.Text;

            dataSet11.Tables["geo_objects"].Rows.Add(newRow);

            try
            {
                oleDbDataAdapter1.Update(dataSet11, "geo_objects");
                MessageBox.Show("Об'єкт додано успішно!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Помилка при збереженні: " + ex.Message);
            }
        }

        private void buttonDelete_Click(object sender, EventArgs e)
        {

            if (dataGridView1.CurrentRow != null)
            {
                DialogResult result = MessageBox.Show("Видалити цей об'єкт?", "Підтвердження", MessageBoxButtons.YesNo);

                if (result == DialogResult.Yes)
                {
                    dataGridView1.Rows.RemoveAt(dataGridView1.CurrentRow.Index);

                    try
                    {
                        oleDbDataAdapter1.Update(dataSet11, "geo_objects");
                        MessageBox.Show("Видалено!");
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Помилка видалення: " + ex.Message);
                    }
                }
            }
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {

            try
            {
                if (dataGridView1.CurrentRow != null)
                {

                    string fileName = dataGridView1.CurrentRow.Cells["img"].Value.ToString();
                    string fullPath = Application.StartupPath + "\\" + fileName;


                    if (System.IO.File.Exists(fullPath))
                    {
                        pictureBox1.Image = Image.FromFile(fullPath);
                    }
                    else
                    {
                        pictureBox1.Image = null; 
                    }
                }
            }
            catch
            {
                pictureBox1.Image = null;
            }
        }

        private void dataGridView1_SelectionChanged(object sender, EventArgs e)
        {
            try
            {
                if (dataGridView1.CurrentRow != null)
                {

                    string photoName = dataGridView1.CurrentRow.Cells["img"].Value.ToString();

                    string path = Application.StartupPath + "\\" + photoName;


                    if (System.IO.File.Exists(path))
                    {
                        if (pictureBox1.Image != null) pictureBox1.Image.Dispose();

                        pictureBox1.Image = Image.FromFile(path);
                    }
                    else
                    {

                        Console.WriteLine("Файл не знайдено за шляхом: " + path);
                        pictureBox1.Image = null;
                    }
                }
            }
            catch (Exception ex)
            {
                pictureBox1.Image = null;
            }
        }

        private void buttonReport1_Click(object sender, EventArgs e)
        {


            string report = "КАТАЛОГ ГЕОГРАФІЧНИХ ОБ'ЄКТІВ\n\n";

            foreach (DataRow row in dataSet11.Tables["geo_objects"].Rows)
            {

                if (row.RowState != DataRowState.Deleted)
                {
                    report += string.Format("📍 {0} — {1} ({2})\n",
                        row["name"], row["type"], row["country"]);
                }
            }

            MessageBox.Show(report, "Звіт №1: Повний список");
        }

        private void button1_Click(object sender, EventArgs e)
        {

            int totalCount = 0;
            int mountains = 0;
            int lakes = 0;

            foreach (DataRow row in dataSet11.Tables["geo_objects"].Rows)
            {
                if (row.RowState != DataRowState.Deleted)
                {
                    totalCount++;
                    string type = row["type"].ToString().ToLower();

                    if (type.Contains("гора") || type.Contains("гори")) mountains++;
                    if (type.Contains("озеро")) lakes++;
                }
            }

            string stats = string.Format(
                "СТАТИСТИКА БАЗИ ДАНИХ:\n\n" +
                "Всього об'єктів: {0}\n" +
                "Гірських вершин: {1}\n" +
                "Озер: {2}",
                totalCount, mountains, lakes);

            MessageBox.Show(stats, "Звіт №2: Статистика");
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }
    }
}




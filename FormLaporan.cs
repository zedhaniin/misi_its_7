using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Drawing.Printing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;

namespace ProjectKI
{
    public partial class FormLaporan : Form
    {
        private PrintDocument printDocument;
        private PrintPreviewDialog printPreviewDialog;

        public FormLaporan()
        {
            InitializeComponent();
            InitializePrintComponents();
        }

        private void InitializePrintComponents()
        {
            printDocument = new PrintDocument();
            printDocument.PrintPage += new PrintPageEventHandler(PrintDocument_PrintPage);

            printPreviewDialog = new PrintPreviewDialog();
            printPreviewDialog.Document = printDocument;
            printPreviewDialog.WindowState = FormWindowState.Maximized;
        }

        private void FormLaporan_Load(object sender, EventArgs e)
        {
            // Set tanggal default (7 hari terakhir)
            dtpDari.Value = DateTime.Now.AddDays(-7);
            dtpSampai.Value = DateTime.Now;

            // Set default tipe laporan
            cmbTipeLaporan.SelectedIndex = 0;

            RefreshData();
        }

        private void RefreshData()
        {
            if (cmbTipeLaporan.SelectedItem?.ToString() == "Harian")
                TampilkanPenjualanPerHari();
            else if (cmbTipeLaporan.SelectedItem?.ToString() == "Kategori")
                TampilkanPenjualanPerKategori();

            HitungTotalPenjualan();
        }

        private void TampilkanPenjualanPerHari()
        {
            try
            {
                chartPenjualan.Series.Clear();
                chartPenjualan.ChartAreas.Clear();
                chartPenjualan.Titles.Clear();
                chartPenjualan.Legends.Clear();

                ChartArea area = new ChartArea("AreaUtama");
                area.AxisX.MajorGrid.Enabled = false;
                area.AxisY.MajorGrid.Enabled = false;
                area.AxisX.LabelStyle.Angle = -45;
                chartPenjualan.ChartAreas.Add(area);

                Series series = new Series("Penjualan Per Hari");
                series.ChartType = SeriesChartType.Column;
                series.XValueType = ChartValueType.String;
                series.Color = Color.SteelBlue;
                series.IsValueShownAsLabel = true;
                series.LabelFormat = "N0";
                chartPenjualan.Series.Add(series);

                using (SqlConnection conn = Koneksi.GetConnection())
                {
                    conn.Open();
                    string query = @"
                        SELECT CAST(Tanggal AS DATE) AS Tgl, SUM(TotalHarga) AS Total
                        FROM Penjualan 
                        WHERE Tanggal BETWEEN @dari AND @sampai
                        GROUP BY CAST(Tanggal AS DATE)
                        ORDER BY Tgl";

                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@dari", dtpDari.Value.Date);
                    cmd.Parameters.AddWithValue("@sampai", dtpSampai.Value.Date.AddDays(1).AddSeconds(-1));

                    SqlDataReader reader = cmd.ExecuteReader();
                    while (reader.Read())
                    {
                        DateTime tanggal = Convert.ToDateTime(reader["Tgl"]);
                        decimal total = Convert.ToDecimal(reader["Total"]);
                        series.Points.AddXY(tanggal.ToString("dd-MM"), total);
                    }
                    reader.Close();
                }

                chartPenjualan.Titles.Add("Grafik Penjualan per Hari");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error menampilkan grafik: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TampilkanPenjualanPerKategori()
        {
            try
            {
                chartPenjualan.Series.Clear();
                chartPenjualan.ChartAreas.Clear();
                chartPenjualan.Titles.Clear();
                chartPenjualan.Legends.Clear();

                ChartArea area = new ChartArea("AreaKategori");
                chartPenjualan.ChartAreas.Add(area);

                Series series = new Series("Penjualan per Kategori");
                series.ChartType = SeriesChartType.Pie;
                series.Label = "#PERCENT{P1}";
                series.LegendText = "#VALX (#PERCENT{P1})";
                series.IsValueShownAsLabel = true;
                chartPenjualan.Series.Add(series);

                using (SqlConnection conn = Koneksi.GetConnection())
                {
                    conn.Open();
                    string query = @"
                        SELECT k.NamaKategori, SUM(pd.Subtotal) AS Total
                        FROM PenjualanDetail pd
                        JOIN Produk p ON p.Id = pd.ProdukId
                        JOIN Kategori k ON k.Id = p.KategoriId
                        JOIN Penjualan pj ON pj.Id = pd.PenjualanId
                        WHERE pj.Tanggal BETWEEN @dari AND @sampai
                        GROUP BY k.NamaKategori";

                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@dari", dtpDari.Value.Date);
                    cmd.Parameters.AddWithValue("@sampai", dtpSampai.Value.Date.AddDays(1).AddSeconds(-1));

                    SqlDataReader reader = cmd.ExecuteReader();
                    while (reader.Read())
                    {
                        string kategori = reader["NamaKategori"].ToString();
                        decimal total = Convert.ToDecimal(reader["Total"]);
                        series.Points.AddXY(kategori, total);
                    }
                    reader.Close();
                }

                chartPenjualan.Titles.Add("Grafik Penjualan per Kategori");

                Legend legend = new Legend();
                legend.Docking = Docking.Right;
                chartPenjualan.Legends.Add(legend);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error menampilkan grafik kategori: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void HitungTotalPenjualan()
        {
            try
            {
                using (SqlConnection conn = Koneksi.GetConnection())
                {
                    conn.Open();
                    string query = @"
                        SELECT SUM(TotalHarga) AS TotalPenjualan
                        FROM Penjualan 
                        WHERE Tanggal BETWEEN @dari AND @sampai";

                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@dari", dtpDari.Value.Date);
                    cmd.Parameters.AddWithValue("@sampai", dtpSampai.Value.Date.AddDays(1).AddSeconds(-1));

                    var result = cmd.ExecuteScalar();

                    decimal totalPenjualan = result != DBNull.Value ? Convert.ToDecimal(result) : 0;
                    lblTotal.Text = $"Total Penjualan: Rp {totalPenjualan:N0}";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error menghitung total penjualan: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void cmbTipeLaporan_SelectedIndexChanged(object sender, EventArgs e)
        {
            RefreshData();
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            if (dtpDari.Value > dtpSampai.Value)
            {
                MessageBox.Show("Tanggal 'Dari' tidak boleh lebih besar dari tanggal 'Sampai'", "Peringatan",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            RefreshData();
        }

        private void btnPrint_Click(object sender, EventArgs e)
        {
            try
            {
                printPreviewDialog.ShowDialog();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saat mencetak: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void PrintDocument_PrintPage(object sender, PrintPageEventArgs e)
        {
            try
            {
                Graphics g = e.Graphics;
                Font titleFont = new Font("Arial", 16, FontStyle.Bold);
                Font normalFont = new Font("Arial", 10);
                Font smallFont = new Font("Arial", 8);

                string title = "LAPORAN PENJUALAN";
                g.DrawString(title, titleFont, Brushes.Black, 100, 50);

                string periode = $"Periode: {dtpDari.Value:dd-MM-yyyy} s/d {dtpSampai.Value:dd-MM-yyyy}";
                g.DrawString(periode, normalFont, Brushes.Black, 100, 90);

                string tipeLaporan = $"Tipe Laporan: {cmbTipeLaporan.SelectedItem}";
                g.DrawString(tipeLaporan, normalFont, Brushes.Black, 100, 110);

                g.DrawString(lblTotal.Text, normalFont, Brushes.Black, 100, 130);

                using (Bitmap chartImage = new Bitmap(chartPenjualan.Width, chartPenjualan.Height))
                {
                    chartPenjualan.DrawToBitmap(chartImage, new Rectangle(0, 0, chartPenjualan.Width, chartPenjualan.Height));
                    g.DrawImage(chartImage, 50, 160, 700, 400);
                }

                string footer = $"Dicetak pada: {DateTime.Now:dd-MM-yyyy HH:mm}";
                g.DrawString(footer, smallFont, Brushes.Black, 300, 580);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saat mencetak: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void dtpDari_ValueChanged(object sender, EventArgs e)
        {
            // Auto refresh ketika tanggal diubah
            if (dtpDari.Value <= dtpSampai.Value)
            {
                RefreshData();
            }
        }

        private void dtpSampai_ValueChanged(object sender, EventArgs e)
        {
            // Auto refresh ketika tanggal diubah
            if (dtpDari.Value <= dtpSampai.Value)
            {
                RefreshData();
            }
        }

        // Hapus method-method kosong yang tidak digunakan
        private void printPreviewDialog1_Load(object sender, EventArgs e) { }
        private void chartPenjualan_Click(object sender, EventArgs e) { }
        private void lblTotal_Click(object sender, EventArgs e) { }
    }
}
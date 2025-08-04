using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.IO;
using System.IO.Ports;
using GMap.NET;
using GMap.NET.MapProviders;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using GMap.NET.WindowsForms;
using GMap.NET.WindowsForms.Markers;
using System.Net;
using System.Net.Sockets;
using System.Threading;
using System.Diagnostics;
using System.Data.SqlClient;
using System.Windows.Forms.DataVisualization.Charting;
using System.Runtime.InteropServices;
using ClosedXML.Excel;
using AForge.Video;
using AForge.Video.DirectShow;
using DocumentFormat.OpenXml.Wordprocessing;
namespace LunaModelUydu.WebFormsUI
{
    public partial class LunaModelUydu : Form
    {
        private TcpListener dinleyici;
        Process unityIslem = new Process();
        PictureBox pb;
        char[] hataK = { '0', '0', '0', '0', '0', '0' };

        int grafikGorunenAraligi = 20;
        int zaman = 0;
        int excelSayac = 2;
        int filtreSayac = 0;
        int filtreSuresi;


        [DllImport("user32.dll")]
        static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        const int SW_HIDE = 0;

        FilterInfoCollection kameralar;
        VideoCaptureDevice kamera;


        public LunaModelUydu()
        {
            InitializeComponent();
            pbxAnimasyon.SizeMode = PictureBoxSizeMode.StretchImage;

            Thread dinleyiciThread = new Thread(GoruntuDinle);
            dinleyiciThread.IsBackground = true;
            dinleyiciThread.Start();
        }

        private void LunaModelUydu_Load(object sender, EventArgs e)
        {
            //kameraları alıyoruz
            kameralar = new FilterInfoCollection(FilterCategory.VideoInputDevice);

            kamera = new VideoCaptureDevice(kameralar[0].MonikerString); // Burada kameranın hangisi olduğu seçilmelidir!
            kamera.NewFrame += new NewFrameEventHandler(KullanılacakKamera_NewFrame);
            kamera.Start();


            //Harita

            GMaps.Instance.Mode = AccessMode.ServerAndCache;
            gMapControl1.CacheLocation = @"C:\Users\MUCAHIT\Desktop\repos\LunaModelUydu\LunaModelUydu.WebFormsUI\Cache";
            gMapControl1.MapProvider = GMapProviders.GoogleMap;
            gMapControl1.DragButton = MouseButtons.Left;
            double enlem = Convert.ToDouble("40,9915144");
            double boylam = Convert.ToDouble("28,8319766");
            gMapControl1.Position = new PointLatLng(enlem, boylam);
            gMapControl1.MaxZoom = 100;
            gMapControl1.MinZoom = 1;
            gMapControl1.Zoom = 16.66;


            //Unity

            try
            {
                unityIslem.StartInfo.FileName = "C:\\Users\\MUCAHIT\\Desktop\\UyduAnimasyon\\LunaUyduAnimasyonu.exe";
                unityIslem.StartInfo.UseShellExecute = true;
                unityIslem.Start();
                Thread.Sleep(1000);
                ShowWindow(unityIslem.MainWindowHandle, SW_HIDE);
            }
            catch ()
            {
                MessageBox.Show("Unity animasyonu github üzerinden yapılan denemelerde çalışmaz!", "HATA", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            PortGetir();
            Zamanlayici.Start();
            cbxFiltreRenk.SelectedIndex = 0;


        }
        private void LunaModelUydu_FormClosing(object sender, FormClosingEventArgs e)
        {
            dinleyici?.Stop();                                 //////// Unity uyg kapatma
            if (unityIslem != null && !unityIslem.HasExited)
            {
                try
                {
                    unityIslem.Kill();
                    unityIslem.WaitForExit();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Unity kapatılamadı: " + ex.Message);
                }
            }

            if (kamera.IsRunning)
            {
                kamera.Stop();
            }


        }

        private void btnManuelAyir_Click(object sender, EventArgs e)
        {
            PortVeriGonder("Ayir"); // Ayırma komutu
        }

        private void btnBaglantiAc_Click(object sender, EventArgs e)
        {
            try
            {
                serialPort1.PortName = cbxCOM.Text;
                serialPort1.BaudRate = Convert.ToInt32(cbxBAUD.Text);
                //serialPort1.Parity = Parity.Even;
                //serialPort1.StopBits = StopBits.One;
                //serialPort1.DataBits = 8;

                if (serialPort1.IsOpen)
                {
                }

                serialPort1.Open();
            }
            catch (Exception ex)
            {
            }
        }

        private void btnBaglantiKapat_Click(object sender, EventArgs e)
        {
            if (serialPort1.IsOpen)
            {
                serialPort1.Close();
            }
        }
        private void btnGönder_Click(object sender, EventArgs e)
        {
            PortVeriGonder(lblFiltreKod.Text);
        }
        private void txtFiltreSüre_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsDigit(e.KeyChar) && e.KeyChar != (char)Keys.Back)
            {
                e.Handled = true;
            }
        }
        private void txtFiltreSüre_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (Convert.ToInt32(txtFiltreSüre.Text) > 15)
                {
                    txtFiltreSüre.Text = "";
                }
            }
            catch { }
        }

        private void cbxFiltreRenk_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (txtFiltreSüre.Text != "")
            {
                if (filtreSayac == 0)
                {

                    switch (cbxFiltreRenk.SelectedIndex)
                    {
                        case 1: lblFiltreKod.Text = txtFiltreSüre.Text + "M"; break;
                        case 2: lblFiltreKod.Text = txtFiltreSüre.Text + "F"; break;
                        case 3: lblFiltreKod.Text = txtFiltreSüre.Text + "N"; break;
                        case 4: lblFiltreKod.Text = txtFiltreSüre.Text + "R"; break;
                        case 5: lblFiltreKod.Text = txtFiltreSüre.Text + "G"; break;
                        case 6: lblFiltreKod.Text = txtFiltreSüre.Text + "B"; break;
                        case 7: lblFiltreKod.Text = txtFiltreSüre.Text + "P"; break;
                        case 8: lblFiltreKod.Text = txtFiltreSüre.Text + "Y"; break;
                        case 9: lblFiltreKod.Text = txtFiltreSüre.Text + "C"; break;
                    }

                    filtreSuresi = Convert.ToInt32(txtFiltreSüre.Text);
                    cbxFiltreRenk.SelectedIndex = 0;
                    txtFiltreSüre.Text = "";
                    filtreSayac++;
                }
                else
                {
                    if ((filtreSuresi + Convert.ToInt32(txtFiltreSüre.Text)) <= 15)
                    {

                        switch (cbxFiltreRenk.SelectedIndex)
                        {
                            case 1: lblFiltreKod.Text += txtFiltreSüre.Text + "M"; break;
                            case 2: lblFiltreKod.Text += txtFiltreSüre.Text + "F"; break;
                            case 3: lblFiltreKod.Text += txtFiltreSüre.Text + "N"; break;
                            case 4: lblFiltreKod.Text += txtFiltreSüre.Text + "R"; break;
                            case 5: lblFiltreKod.Text += txtFiltreSüre.Text + "G"; break;
                            case 6: lblFiltreKod.Text += txtFiltreSüre.Text + "B"; break;
                            case 7: lblFiltreKod.Text += txtFiltreSüre.Text + "P"; break;
                            case 8: lblFiltreKod.Text += txtFiltreSüre.Text + "Y"; break;
                            case 9: lblFiltreKod.Text += txtFiltreSüre.Text + "C"; break;
                        }
                        filtreSayac--;
                        cbxFiltreRenk.SelectedIndex = 0;
                        txtFiltreSüre.Text = "";
                    }
                    else
                    {
                        cbxFiltreRenk.SelectedIndex = 0;
                        txtFiltreSüre.Text = "";
                    }


                }
            }
            else if (cbxFiltreRenk.SelectedIndex == 10)
            {
                cbxFiltreRenk.SelectedIndex = 0;
                lblFiltreKod.Text = "";
                filtreSayac = 0;
            }
            else
            {
                cbxFiltreRenk.SelectedIndex = 0;
            }
        }

        private void Zamanlayici_Tick(object sender, EventArgs e)
        {
            if (serialPort1.IsOpen)
            {
                string gelen = serialPort1.ReadExisting();
                Invoke(new MethodInvoker(delegate
                {
                    string[] veriler = gelen.Split(',');
                    if (veriler.Length >= 21)
                    {


                        dgwTelemetriVeriListesi.Rows.Add(
                            veriler[0], veriler[1], veriler[2], veriler[3], veriler[4],
                            veriler[5], veriler[6], veriler[7], veriler[8], veriler[9],
                            veriler[10], veriler[11], veriler[12], veriler[13], veriler[14],
                            veriler[15], veriler[16], veriler[17], veriler[18], veriler[19],
                            veriler[20], veriler[21]
                        );

                        dgwKonum.Rows.Add("40,991", "28,831", "40");
                        dgwAnimasyon.Rows.Add(veriler[15], veriler[16], veriler[17]);
                        string durus = veriler[15] + "," + veriler[16] + "," + veriler[17] + "," + veriler[6];
                        UyduDurusVerileriniGonder(durus);

                        chrTBasinc.Series[0].Points.AddXY(DateTime.Now, veriler[4]);
                        chrTYukseklik.Series[0].Points.AddXY(DateTime.Now, veriler[6]);
                        chrTInisHizi.Series[0].Points.AddXY(DateTime.Now, veriler[9]);
                        chrTSicaklik.Series[0].Points.AddXY(DateTime.Now, veriler[10]);
                        chrTPilGerilimi.Series[0].Points.AddXY(DateTime.Now, veriler[11]);
                        chrGBasinc.Series[0].Points.AddXY(DateTime.Now, veriler[5]);
                        chrGYukseklik.Series[0].Points.AddXY(DateTime.Now, veriler[7]);
                        chrGInisHizi.Series[0].Points.AddXY(DateTime.Now, 1);
                        chrIoTS1.Series[0].Points.AddXY(DateTime.Now, veriler[19]);
                        chrIoTS2.Series[0].Points.AddXY(DateTime.Now, veriler[20]);


                        /********************************************************************************/

                        chrTBasinc.ChartAreas[0].AxisX.Minimum = 0;
                        chrTBasinc.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrTYukseklik.ChartAreas[0].AxisX.Minimum = 0;
                        chrTYukseklik.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrTInisHizi.ChartAreas[0].AxisX.Minimum = 0;
                        chrTInisHizi.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrTSicaklik.ChartAreas[0].AxisX.Minimum = 0;
                        chrTSicaklik.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrTPilGerilimi.ChartAreas[0].AxisX.Minimum = 0;
                        chrTPilGerilimi.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrGBasinc.ChartAreas[0].AxisX.Minimum = 0;
                        chrGBasinc.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrGYukseklik.ChartAreas[0].AxisX.Minimum = 0;
                        chrGYukseklik.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrGInisHizi.ChartAreas[0].AxisX.Minimum = 0;
                        chrGInisHizi.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrIoTS1.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrIoTS1.ChartAreas[0].AxisX.Minimum = 0;
                        chrIoTS2.ChartAreas[0].AxisX.Maximum = grafikGorunenAraligi;
                        chrIoTS2.ChartAreas[0].AxisX.Minimum = 0;

                        if (zaman > grafikGorunenAraligi)
                        {
                            chrTBasinc.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi;
                            chrTBasinc.ChartAreas[0].AxisX.Maximum = zaman;
                            chrTYukseklik.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi;
                            chrTYukseklik.ChartAreas[0].AxisX.Maximum = zaman;
                            chrTInisHizi.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi;
                            chrTInisHizi.ChartAreas[0].AxisX.Maximum = zaman;
                            chrTSicaklik.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi;
                            chrTSicaklik.ChartAreas[0].AxisX.Maximum = zaman;
                            chrTPilGerilimi.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi;
                            chrTPilGerilimi.ChartAreas[0].AxisX.Maximum = zaman;
                            chrGBasinc.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi;
                            chrGBasinc.ChartAreas[0].AxisX.Maximum = zaman;
                            chrGYukseklik.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi;
                            chrGYukseklik.ChartAreas[0].AxisX.Maximum = zaman;
                            chrGInisHizi.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi;
                            chrGInisHizi.ChartAreas[0].AxisX.Maximum = zaman;
                            chrIoTS1.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi; ;
                            chrIoTS1.ChartAreas[0].AxisX.Maximum = zaman;
                            chrIoTS2.ChartAreas[0].AxisX.Minimum = zaman - grafikGorunenAraligi; ;
                            chrIoTS2.ChartAreas[0].AxisX.Maximum = zaman;

                        }
                        zaman++;
                        /*******************************************************************************/

                        dgwTelemetriVeriListesi.FirstDisplayedScrollingRowIndex = dgwTelemetriVeriListesi.RowCount - 1;
                        dgwKonum.FirstDisplayedScrollingRowIndex = dgwKonum.RowCount - 1;
                        dgwAnimasyon.FirstDisplayedScrollingRowIndex = dgwAnimasyon.RowCount - 1;


                        try
                        {
                            switch (veriler[1])
                            {

                                case "0":
                                    clbxUyduStatusu.SetItemChecked(0, true); clbxUyduStatusu.SelectedIndex = 0; GorevYuzdesi.Value = 5;
                                    GorevYuzdesi.Text = "%" + GorevYuzdesi.Value.ToString(); break;
                                case "1":
                                    clbxUyduStatusu.SetItemChecked(1, true); clbxUyduStatusu.SelectedIndex = 1; GorevYuzdesi.Value += 19;
                                    GorevYuzdesi.Text = "%" + GorevYuzdesi.Value.ToString(); break;
                                case "2":
                                    clbxUyduStatusu.SetItemChecked(2, true); clbxUyduStatusu.SelectedIndex = 2; GorevYuzdesi.Value += 19;
                                    GorevYuzdesi.Text = "%" + GorevYuzdesi.Value.ToString(); break;
                                case "3":
                                    clbxUyduStatusu.SetItemChecked(3, true); clbxUyduStatusu.SelectedIndex = 3; GorevYuzdesi.Value += 19;
                                    GorevYuzdesi.Text = "%" + GorevYuzdesi.Value.ToString(); break;
                                case "4":
                                    clbxUyduStatusu.SetItemChecked(4, true); clbxUyduStatusu.SelectedIndex = 4; GorevYuzdesi.Value += 19;
                                    GorevYuzdesi.Text = "%" + GorevYuzdesi.Value.ToString(); break;
                                case "5":
                                    clbxUyduStatusu.SetItemChecked(5, true); clbxUyduStatusu.SelectedIndex = 5; GorevYuzdesi.Value += 19;
                                    GorevYuzdesi.Text = "%" + GorevYuzdesi.Value.ToString(); break;
                            }
                        }
                        catch { }


                        hataK = veriler[2].ToCharArray(); // Gelen telemetri paketi içindeki "Hata Kodu" bölümü kodumuzda belirli bir diziye aktarılır.
                        for (int i = 0; i < 6; i++) //  "for" döngümüz her bir hata biti için bir kere olmak üzere toplam 6 kez döner.
                        {
                            if (i == 0) // Henüz birinci hata biti değerlendiriliyorsa ekranımızdaki bir önceki "Hata Kodu" temizlenerek yeni "Hata Kodu" yazılmaya başlanır.
                                lblHataKodGosterim.Text = hataK[i].ToString();
                            else // Diğer hata bitlerimiz için bu blokta "Hata Kodu" 6 döngü sonunda tamamlanır.
                                try // Herhangi bir sorun sonucunda arayüzümüzün çalışmasını etkileyecek bir şekilde hata fırlatılmasını engellemek amacıyla "try catch" bloğu açarak kullanıcıyı hata hakkında bilgilendiriyoruz.
                                {
                                    lblHataKodGosterim.Text += hataK[i];
                                }
                                catch
                                {
                                    MessageBox.Show("Hata Kodu oluşturulurken " + i.ToString() + ". bitte bir sorun oluştu!", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error); // Kullanıcı bilgilendirilir.
                                }

                            try // Hata Bitleri sırasıyla aşağıda belirlenip uyarı verilirken herhangi bir sorun çıkması hâlinde arayüzümüzün çalışmasını engelleyecek şekilde hata fırlatılmasını engellemek amacıyla "try catch" bloğu ile kullanıcı sorun hakkında bilgilendiriyoruz.
                            {
                                switch (hataK[i]) // Daha önce dizimize attığımız hata bitlerimizi sırasıyla kontrol ediyoruz ve bir hata tespitinde her bir bit için belirli blokların rengini kırmızı yaparak ve yine her bir bit için farklı uyarı ses tonları ile takımımızı bilgilendiriyoruz.
                                {
                                    case '1': // Hata bitimiz "1" gelirse bu "hata var" demektir.Bloğumuz çalışır.
                                        pb = pnlHataBlok.Controls["pbxHata" + i.ToString()] as PictureBox; // Hata biti ile ilgili kutucuk belirlenir.
                                        pb.BackColor = System.Drawing.Color.Red; // Belirlenen kutucuk rengi kırmızıya dönüştürülür.

                                        switch (i) // Hata bitine göre uyarı ses tonu belirlenir ve sesli ikaz yapılır.
                                        {
                                            case 1: Console.Beep(1000, 500); break;
                                            case 2: Console.Beep(1010, 500); break;
                                            case 3: Console.Beep(1020, 500); break;
                                            case 4: Console.Beep(1030, 500); break;
                                            case 5: Console.Beep(1040, 500); break;
                                            case 6: Console.Beep(1050, 500); break;

                                            default:
                                                break;
                                        }

                                        break;

                                    default: // Hata bitimiz "0" gelirse bu "hata yok" demektir.Bloğumuz çalışır.
                                        pb = pnlHataBlok.Controls["pbxHata" + i.ToString()] as PictureBox; // Bitimiz ile ilgili kutucuk belirlenir.
                                        pb.BackColor = System.Drawing.Color.LimeGreen; // Belirlenen kutucuğun rengi yeşil yapılır.
                                        break;
                                }
                            }
                            catch
                            {
                                MessageBox.Show("Hata bitlerininin kontrolü sırasında " + i.ToString() + ". bitte bir sorun oluştu!", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error); // Yukarıda bildirilen hata iletimiz.

                            }
                        }

                        var dosya = new XLWorkbook("C:\\Users\\MUCAHIT\\Desktop\\EMİRCAN\\repos\\LunaModelUydu\\LunaModelUydu.WebFormsUI\\TelemetriVerileri\\TelemetriVeriler.xlsx");
                        var sayfa = dosya.Worksheet("Sayfa1");
                        sayfa.Cell(excelSayac, 1).Value = veriler[0];
                        sayfa.Cell(excelSayac, 2).Value = veriler[1];
                        sayfa.Cell(excelSayac, 3).Value = veriler[2];
                        sayfa.Cell(excelSayac, 4).Value = veriler[3];
                        sayfa.Cell(excelSayac, 5).Value = veriler[4];
                        sayfa.Cell(excelSayac, 6).Value = veriler[5];
                        sayfa.Cell(excelSayac, 7).Value = veriler[6];
                        sayfa.Cell(excelSayac, 8).Value = veriler[7];
                        sayfa.Cell(excelSayac, 9).Value = veriler[8];
                        sayfa.Cell(excelSayac, 10).Value = veriler[9];
                        sayfa.Cell(excelSayac, 11).Value = veriler[10];
                        sayfa.Cell(excelSayac, 12).Value = veriler[11];
                        sayfa.Cell(excelSayac, 13).Value = veriler[12];
                        sayfa.Cell(excelSayac, 14).Value = veriler[13];
                        sayfa.Cell(excelSayac, 15).Value = veriler[14];
                        sayfa.Cell(excelSayac, 16).Value = veriler[15];
                        sayfa.Cell(excelSayac, 17).Value = veriler[16];
                        sayfa.Cell(excelSayac, 18).Value = veriler[17];
                        sayfa.Cell(excelSayac, 19).Value = veriler[18];
                        sayfa.Cell(excelSayac, 20).Value = veriler[19];
                        sayfa.Cell(excelSayac, 21).Value = veriler[20];
                        sayfa.Cell(excelSayac, 22).Value = veriler[21];

                        excelSayac++;
                        dosya.Save();
                    }
                }));
            }

        }


        /*************************************************************************************************************/

        void PortGetir()
        {
            foreach (var seriPort in SerialPort.GetPortNames())
            {
                cbxCOM.Items.Add(seriPort);
            }

            cbxBAUD.Items.Add("9600");
            cbxBAUD.Items.Add("19200");

            cbxBAUD.Text = "9600";
        }
        void PortVeriGonder(string ileti) // Veri türü olacak
        {
            if (serialPort1.IsOpen)
            {
                serialPort1.WriteLine(ileti);
            }
        }

        void GoruntuDinle()  // Görüntü için dinleme yapıyoruz // Unity
        {
            try
            {
                dinleyici = new TcpListener(IPAddress.Parse("127.0.0.1"), 5555);
                dinleyici.Start();


                while (true)
                {
                    TcpClient client = dinleyici.AcceptTcpClient();
                    NetworkStream stream = client.GetStream();
                    BinaryReader reader = new BinaryReader(stream);

                    while (true)
                    {
                        int length = reader.ReadInt32();
                        byte[] imageData = reader.ReadBytes(length);
                        MemoryStream ms = new MemoryStream(imageData);
                        Image img = Image.FromStream(ms);

                        Invoke((MethodInvoker)(() =>
                        {
                            pbxAnimasyon.Image = img;
                        }));
                    }
                }
            }
            catch { }
        }

        void UyduDurusVerileriniGonder(string message) // Uydunun duruş verilerini göndereceğiz
        {
            try
            {
                TcpClient client = new TcpClient("127.0.0.1", 6666);
                NetworkStream stream = client.GetStream();
                BinaryWriter writer = new BinaryWriter(stream);

                byte[] msgBytes = Encoding.UTF8.GetBytes(message);
                writer.Write(msgBytes.Length);
                writer.Write(msgBytes);

                writer.Close();
                client.Close();
            }
            catch { }
        }

        void KullanılacakKamera_NewFrame(object sender, NewFrameEventArgs eventArgs)
        {
            Bitmap bit = (Bitmap)eventArgs.Frame.Clone();
            bit.RotateFlip(RotateFlipType.RotateNoneFlipX);
            pbxKamera.Image = bit;


        }

        private void cbxCOM_Click(object sender, EventArgs e)
        {
            cbxCOM.Items.Clear();
            PortGetir();
        }
    }
}
